"""Conversion rules shared by the desktop app, CLI and both database backends."""
from dataclasses import asdict, dataclass
import re

DATE_FORMATS = {
    "MM/DD/YYYY": "%m/%d/%Y",
    "YYYY-MM-DD": "%Y-%m-%d",
    "MM-DD-YYYY": "%m-%d-%Y",
}
CSV_ENCODINGS = ("utf-8-sig", "gb18030")
CSV_DELIMITERS = (",", ";", "\t")


@dataclass(frozen=True)
class Rules:
    table_prefix: str = "Table"
    key_column: str = ""
    date_column: str = ""
    date_format: str = "MM/DD/YYYY"
    csv_encoding: str = "utf-8-sig"
    csv_delimiter: str = ","

    def __post_init__(self):
        if not isinstance(self.table_prefix, str) or not re.fullmatch(r"[A-Za-z][A-Za-z0-9_]{0,47}", self.table_prefix):
            raise ValueError("表名前缀须以英文字母开头，最多 48 位，仅限字母、数字、下划线。")
        if not isinstance(self.key_column, str) or not isinstance(self.date_column, str):
            raise ValueError("主键列和日期列必须填写为文本。")
        if self.date_format not in DATE_FORMATS:
            raise ValueError("请选择支持的日期格式。")
        if self.csv_encoding not in CSV_ENCODINGS or self.csv_delimiter not in CSV_DELIMITERS:
            raise ValueError("请选择支持的 CSV 编码和分隔符。")

    @classmethod
    def from_dict(cls, value):
        if not isinstance(value, dict):
            raise ValueError("转换规则必须是一个 JSON 对象。")
        return cls(**value)

    def to_dict(self):
        return asdict(self)
