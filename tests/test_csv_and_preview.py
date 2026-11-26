import logging

from xlsx_to_access.core import preflight, run, sheets
from xlsx_to_access.rules import Rules


def test_preview_uses_template_and_writes_no_database(tmp_path, caplog):
    source = tmp_path / "in"
    source.mkdir()
    data = source / "example.csv"
    data.write_bytes("客户编号;出库日期;备注\r\n0001;2026-01-02;\"逗号,换行\r\n下一行\"\r\n".encode("gb18030"))
    output = tmp_path / "out"
    rules = Rules(key_column="客户编号", date_column="出库日期", table_prefix="Import",
                  date_format="YYYY-MM-DD", csv_encoding="gb18030", csv_delimiter=";")
    config = {"input_dir": str(source), "output_dir": str(output), "rules": rules.to_dict(),
              "settle_seconds": 0}
    caplog.set_level(logging.INFO)
    assert preflight(config) == (1, 0)
    assert "Import1" in caplog.text and "客户编号" in caplog.text
    assert "0001" not in caplog.text
    assert not output.exists()

    result = []
    def builder(snapshot, destination, hidden, *, rules):
        for table, fields, rows, info in sheets(snapshot, hidden, rules):
            result.append((table, fields, list(rows), info["primary_key"]))
        destination.write_bytes(b"test-database")
        return result
    assert run(config, builder) == 0
    assert result == [("Import1", ["客户编号", "出库日期", "备注"],
                       [["0001", "2026-01-02", "逗号,换行\r\n下一行"]], "客户编号")]
    assert (output / "example.csv.accdb").exists()
    assert run(config, builder) == 0
    assert len(result) == 1
    config["rules"]["table_prefix"] = "Updated"
    assert run(config, builder) == 0
    assert result[-1][0] == "Updated1"


def test_preflight_reports_precise_locations(tmp_path, caplog):
    (tmp_path / "duplicate.csv").write_text("c-file-name,amount\na,1\nA,2\n")
    (tmp_path / "width.csv").write_text("id,amount\n1,2,3\n")
    (tmp_path / "bad-date.csv").write_text("c-valid-from-date\n2026-02-31\n")
    assert preflight({"input_dir": tmp_path}) == (0, 3)
    for expected in ["duplicate.csv: CSV!A3", "width.csv: CSV line 2", "bad-date.csv: CSV!A2"]:
        assert expected in caplog.text
