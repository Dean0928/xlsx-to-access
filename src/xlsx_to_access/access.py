"""Access.Application COM + its installed ACE/DAO engine; no Excel automation."""
import gc
import sys
from .core import sheets


def build(source, destination, include_hidden=False, *, rules=None):
    if sys.platform != "win32":
        raise RuntimeError("Conversion requires Windows and installed desktop Microsoft Access")
    import pythoncom
    import win32com.client
    pythoncom.CoInitialize()
    app = db = table = field = record = primary = None
    mapping = []
    try:
        app = win32com.client.DispatchEx("Access.Application")
        app.Visible = False
        # acNewDatabaseFormatAccess12 = 12 (.accdb).
        app.NewCurrentDatabase(str(destination.resolve()), 12)
        db = app.CurrentDb()
        for name, fields, rows, info in sheets(source, include_hidden, rules):
            table = db.CreateTableDef(name)
            for column in fields:
                is_key = column == info["primary_key"]
                field = table.CreateField(column, 10, 255) if is_key else table.CreateField(column, 12)
                field.AllowZeroLength = not is_key
                field.Required = is_key
                table.Fields.Append(field)
                field = None
            if info["primary_key"]:
                primary = table.CreateIndex("PrimaryKey")
                primary.Primary = True
                primary.Unique = True
                primary.Fields.Append(primary.CreateField(info["primary_key"]))
                table.Indexes.Append(primary)
                primary = None
            db.TableDefs.Append(table)
            stored = db.TableDefs.Item(name)
            try:
                if [stored.Fields.Item(i).Name for i in range(len(fields))] != fields:
                    raise ValueError(f"{name}: Access did not retain the exact field names")
            finally:
                stored = None
            table = None
            record = db.OpenRecordset(name, 2)  # dbOpenDynaset
            count = 0
            try:
                for row in rows:
                    record.AddNew()
                    for index, value in enumerate(row):
                        record.Fields.Item(index).Value = value
                    record.Update()
                    count += 1
            finally:
                record.Close()
                record = None
            check = db.OpenRecordset(f"SELECT COUNT(*) FROM [{name}]")
            try:
                if int(check.Fields.Item(0).Value) != count:
                    raise RuntimeError(f"Row-count validation failed: {name}")
            finally:
                check.Close()
                check = None
            info["rows"] = count
            mapping.append(info)
        if not mapping:
            raise ValueError("No eligible worksheets")
        db.Close()
        db = None
        app.CloseCurrentDatabase()
        return mapping
    finally:
        record = field = primary = table = db = None
        try:
            if app is not None:
                app.Quit(2)  # acQuitSaveNone
        finally:
            app = None
            gc.collect()
            pythoncom.CoUninitialize()
