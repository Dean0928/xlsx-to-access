"""Portable parsing and orchestration; Windows dependency is loaded lazily."""
import contextlib
import csv
import hashlib
import json
import logging
import os
from pathlib import Path
import re
import shutil
import tempfile
import time
from datetime import date, datetime, time as daytime
from functools import partial

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from .rules import DATE_FORMATS, Rules

LOG = logging.getLogger(__name__)
SCHEMA_VERSION = 5
SUPPORTED_SUFFIXES = {".xlsx", ".csv"}


def digest(path):
    h = hashlib.sha256()
    with open(path, "rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def exact_headers(names, sheet_name):
    fields, seen = [], set()
    if not names or all(name is None for name in names):
        raise ValueError(f"{sheet_name}: empty sheet or missing first-row headers")
    if len(names) > 255:
        raise ValueError(f"{sheet_name}: more than 255 columns")
    for col, name in enumerate(names, start=1):
        location = f"{sheet_name}!{get_column_letter(col)}1"
        if not isinstance(name, str) or not name or not name.strip():
            raise ValueError(f"{location}: 表头必须是非空文本 / header must be nonblank text")
        if (name != name.strip() or len(name.encode("utf-16-le")) // 2 > 64
                or any(c in ".!`[]" or ord(c) < 32 for c in name)):
            raise ValueError(f"{location}: Access 不支持该列名 / unsupported Access field name: {name!r}")
        folded = name.casefold()
        if folded in seen:
            raise ValueError(f"{location}: 重复列名 / duplicate field name: {name!r}")
        seen.add(folded)
        fields.append(name)
    return fields


def cell_text(cell):
    if cell.data_type == "f":
        raise ValueError(f"Formula at {cell.coordinate}: replace with calculated values first")
    if cell.data_type == "e":
        raise ValueError(f"Excel error at {cell.coordinate}")
    value = cell.value
    if value is None:
        return None
    if isinstance(value, (datetime, date, daytime)):
        return value.isoformat()
    if isinstance(value, bool):
        return "true" if value else "false"
    return str(value)


def header_role(header):
    name = re.sub(r"[^a-z0-9]+", "_", str(header or "").casefold()).strip("_")
    if name.startswith("c_"):
        name = name[2:]
    return name


def date_text(value, location, output_format):
    if value is None or not str(value).strip():
        return None
    if not isinstance(value, (datetime, date)):
        for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%m-%d-%Y", "%m/%d/%Y"):
            try:
                value = datetime.strptime(str(value).strip(), fmt)
                break
            except ValueError:
                pass
        else:
            raise ValueError(f"{location}: 日期无效 / invalid date. Use an Excel date, YYYY-MM-DD, or MM/DD/YYYY.")
    return value.strftime(DATE_FORMATS[output_format])


def table_data(name, number, headers, input_rows, rules):
    fields = exact_headers(headers, name)
    roles = [header_role(field) for field in fields]
    if rules.key_column:
        if rules.key_column not in fields:
            raise ValueError(f"{name}: 找不到主键列 / key column missing: {rules.key_column!r}")
        keys = [fields.index(rules.key_column)]
    else:
        keys = [i for i, role in enumerate(roles) if role == "file_name"]
    if len(keys) > 1:
        raise ValueError(f"{name}: 多个 file-name 列，无法确定主键 / more than one file-name column")
    key_index = keys[0] if keys else None
    key_name = fields[key_index] if key_index is not None else None
    if rules.date_column:
        if rules.date_column not in fields:
            raise ValueError(f"{name}: 找不到日期列 / date column missing: {rules.date_column!r}")
        dates = [fields.index(rules.date_column)]
    else:
        dates = [i for i, role in enumerate(roles) if role == "valid_from_date"]

    def values():
        seen = {}
        for row_number, row in input_rows:
            for i in dates:
                row[i] = date_text(row[i], f"{name}!{get_column_letter(i + 1)}{row_number}", rules.date_format)
            if key_index is not None:
                key = row[key_index]
                if isinstance(key, (datetime, date)):
                    key = key.isoformat()
                location = f"{name}!{get_column_letter(key_index + 1)}{row_number}"
                if key is None or not key.strip():
                    raise ValueError(f"{location}: 主键不能为空 / primary key is blank")
                if len(key.encode("utf-16-le")) // 2 > 255:
                    raise ValueError(f"{location}: 主键超过 255 字符 / primary key is too long")
                normalized = key.rstrip().casefold()
                if normalized in seen:
                    raise ValueError(f"{location}: 主键重复 / duplicate key (first seen on row {seen[normalized]})")
                seen[normalized] = row_number
            yield [value.isoformat() if isinstance(value, (datetime, date)) else value for value in row]

    table = f"{rules.table_prefix}{number}"
    return table, fields, values(), {"sheet": name, "table": table, "primary_key": key_name,
                                    "columns": [(field, field) for field in fields]}


def xlsx_rows(rows, width, sheet_name):
    for row_number, row in enumerate(rows, start=2):
        if all(cell.value is None for cell in row):
            continue
        if any(cell.value is not None for cell in row[width:]):
            raise ValueError(f"{sheet_name}, row {row_number}: 数据列缺少表头 / data has no header")
        result = []
        for cell in row[:width]:
            try:
                text = cell_text(cell)
            except ValueError as exc:
                raise ValueError(f"{sheet_name}: {exc}") from exc
            result.append(cell.value if isinstance(cell.value, (datetime, date)) else text)
        yield row_number, result + [None] * (width - len(result))


def csv_rows(reader, width):
    while True:
        first_line = reader.line_num + 1
        try:
            row = next(reader)
        except StopIteration:
            return
        if not row:
            continue
        if len(row) != width:
            raise ValueError(f"CSV line {first_line}: 预期 {width} 列，实际 {len(row)} 列 / wrong column count")
        if any(value != "" for value in row):
            yield first_line, [value if value != "" else None for value in row]


def sheets(path, include_hidden=False, rules=None):
    rules = rules or Rules()
    if Path(path).suffix.lower() == ".csv":
        try:
            with open(path, encoding=rules.csv_encoding, newline="") as stream:
                reader = csv.reader(stream, delimiter=rules.csv_delimiter, strict=True)
                headers = next(reader, [])
                yield table_data("CSV", 1, headers, csv_rows(reader, len(headers)), rules)
        except UnicodeDecodeError as exc:
            raise ValueError("无法读取 CSV 编码。请在转换规则中选择 UTF-8 或 GB18030。") from exc
        except csv.Error as exc:
            raise ValueError(f"CSV line {reader.line_num}: {exc}") from exc
        return

    book = load_workbook(path, read_only=True, data_only=False, keep_links=False)
    try:
        table_number = 0
        for sheet in book.worksheets:
            if not include_hidden and sheet.sheet_state != "visible":
                continue
            if sheet.max_column is not None and sheet.max_column > 255:
                raise ValueError(f"{sheet.title}: more than 255 columns (including formatted cells)")
            rows = sheet.iter_rows()
            first = list(next(rows, ()))
            while first and first[-1].value is None:
                first.pop()
            headers = [cell_text(cell) if isinstance(cell.value, str) else cell.value for cell in first]
            # Keep dates typed only until the selected date rule has run.
            table_number += 1
            yield table_data(sheet.title, table_number, headers, xlsx_rows(rows, len(headers), sheet.title), rules)
    finally:
        book.close()


def input_files(source, recursive=False):
    if not source.is_dir():
        raise ValueError("输入文件夹不存在 / input folder does not exist")
    entries = source.rglob("*") if recursive else source.iterdir()
    return sorted(path for path in entries if path.suffix.lower() in SUPPORTED_SUFFIXES
                  and not path.name.startswith("~$") and path.is_file())


def preflight(config):
    """Read and validate inputs without using Access, Java or the output directory."""
    source = Path(config["input_dir"])
    rules = Rules.from_dict(config.get("rules", {}))
    passed, failed = 0, 0
    for path in input_files(source, config.get("recursive", False)):
        relative = path.relative_to(source)
        try:
            expected = digest(path)
            tables = []
            for table, fields, rows, info in sheets(path, config.get("include_hidden", False), rules):
                tables.append((table, fields, sum(1 for _ in rows), info["primary_key"]))
            if not tables:
                raise ValueError("没有可导入的工作表 / No eligible worksheets")
            if digest(path) != expected:
                raise ValueError("文件在检查过程中被修改，请重试 / source changed during check")
            for table, fields, count, key in tables:
                LOG.info("%s → %s | %s 行 / rows | 主键 / key: %s | %s",
                         relative, table, count, key or "—", " · ".join(fields))
            passed += 1
        except Exception as exc:
            failed += 1
            LOG.error("%s: %s", relative, exc)
    LOG.info("预检 / Check: %s 通过 / passed, %s 失败 / failed", passed, failed)
    return passed, failed


@contextlib.contextmanager
def run_lock(path):
    # OS lock releases on crash; lock file intentionally persists.
    path.parent.mkdir(parents=True, exist_ok=True)
    with open(path, "a+b") as f:
        f.seek(0)
        f.write(b"0")
        f.flush()
        f.seek(0)
        try:
            if os.name == "nt":
                import msvcrt
                msvcrt.locking(f.fileno(), msvcrt.LK_NBLCK, 1)
            else:
                import fcntl
                fcntl.flock(f, fcntl.LOCK_EX | fcntl.LOCK_NB)
        except OSError as exc:
            raise RuntimeError("Another converter run holds this output directory") from exc
        try:
            yield
        finally:
            f.seek(0)
            if os.name == "nt":
                msvcrt.locking(f.fileno(), msvcrt.LK_UNLCK, 1)
            else:
                fcntl.flock(f, fcntl.LOCK_UN)


def write_json(path, value):
    fd, temp = tempfile.mkstemp(dir=path.parent, suffix=".json.tmp")
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            json.dump(value, f, ensure_ascii=False, indent=2)
            f.flush()
            os.fsync(f.fileno())
        os.replace(temp, path)
    finally:
        Path(temp).unlink(missing_ok=True)


def run(config, builder, force=False):
    source, output = Path(config["input_dir"]), Path(config["output_dir"])
    if not source.is_dir():
        raise ValueError("input_dir does not exist")
    if source.resolve() == output.resolve() or source.resolve() in output.resolve().parents:
        raise ValueError("output_dir must be outside input_dir")
    rules = Rules.from_dict(config.get("rules", {}))
    if rules != Rules():
        builder = partial(builder, rules=rules)
    output.mkdir(parents=True, exist_ok=True)
    failures = 0
    with run_lock(output / ".converter.lock"):
        state_path = output / ".state.json"
        state = json.loads(state_path.read_text(encoding="utf-8")) if state_path.exists() else {}
        paths = input_files(source, config.get("recursive", False))
        if not paths:
            LOG.info("没有找到 Excel 或 CSV 文件 / No Excel or CSV files found")
        for path in paths:
            try:
                if time.time() - path.stat().st_mtime < config.get("settle_seconds", 30):
                    LOG.info("Deferred recent file: %s", path)
                    continue
                relative = path.relative_to(source)
                # Include full filename and suffix; retain folders to prevent collisions.
                target = output / relative.parent / (path.name + ".accdb")
                target.parent.mkdir(parents=True, exist_ok=True)
                key = relative.as_posix()
                signature = {"sha256": digest(path), "hidden": config.get("include_hidden", False),
                             "schema": SCHEMA_VERSION, "rules": rules.to_dict()}
                previous = state.get(key, {})
                if (not force and previous.get("signature") == signature and target.exists()
                        and previous.get("output_sha256") == digest(target)):
                    LOG.info("Unchanged: %s", relative)
                    continue
                # Stage beside destination: atomic replacement stays on the same filesystem.
                with tempfile.TemporaryDirectory(prefix=".xlsx-stage-", dir=target.parent) as directory:
                    stage = Path(directory)
                    snapshot = stage / ("source" + path.suffix.lower())
                    shutil.copyfile(path, snapshot)
                    if digest(snapshot) != signature["sha256"] or digest(path) != signature["sha256"]:
                        raise RuntimeError("Source changed during snapshot; retry next run")
                    temporary = stage / "database.accdb"
                    mapping = builder(snapshot, temporary, config.get("include_hidden", False))
                    if digest(path) != signature["sha256"]:
                        raise RuntimeError("Source changed during import; retry next run")
                    if not temporary.exists() or temporary.stat().st_size == 0:
                        raise RuntimeError("Backend produced no database")
                    output_hash = digest(temporary)
                    os.replace(temporary, target)
                state[key] = {"signature": signature, "output_sha256": output_hash, "mapping": mapping}
                write_json(state_path, state)
                LOG.info("Converted: %s -> %s; mapping=%s", relative, target, mapping)
            except Exception:
                failures += 1
                LOG.exception("Conversion failed: %s", path)
    return 1 if failures else 0
