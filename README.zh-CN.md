# Excel 转 Access

[English](README.md)

把一个文件夹里的 Excel 和 CSV 批量转成 Access。转换前可以先检查，常用规则可以保存。文件在本机处理。

## 怎么用

1. 在 [Releases](https://github.com/Dean0928/xlsx-to-access/releases) 下载 Windows 程序或 Mac 压缩包。
2. Windows 双击 `ExcelToAccess.exe`，电脑要装桌面版 Microsoft Access。Mac 按芯片类型下载，解压后打开 `ExcelToAccess.app`。两种成品都自带运行环境。
3. 选输入文件夹，点 **先检查**，查看表名、行数和错误。再选一个单独的结果文件夹，点 **开始转换**。

点 **展开转换规则** 可调整主键列、日期列和格式、表名前缀、CSV 编码与分隔符。点 **保存模板**，下次可直接载入。

程序也会处理子文件夹。刚保存的文件等 30 秒再转。想定时转换，勾选自动重复并保持窗口打开。

| Excel 内容 | Access 结果 |
| --- | --- |
| 每个 `.xlsx` 或 `.csv` | 一个 `.accdb` |
| 可见工作表，或单个 CSV | `Table1`、`Table2`，依次编号 |
| 第一行表头 | 原样保留，包括中文、空格和连字符 |
| `c-valid-from-date` | 文本日期，例如 `11/26/2026` |
| 存在 `c-file-name` 列时 | 自动设为主键，每个值都要非空且唯一 |

表头空白、重复或不符合 Access 的命名规则时，请先改 Excel。公式请先粘贴为值。导出的字段按文本保存。失败会保留上一次成功的结果。要更新数据库，先关闭已在 Access 里打开的结果文件。

Mac 版用 Jackcess 生成数据库，生成的文件可以发到 Windows 上用 Microsoft Access 打开。除非发布说明另有标明，Mac 版尚未经过 Apple 公证。

[打包、定时和故障处理](docs/OPERATIONS.md) · [市场调研](docs/MARKET.zh-CN.md)
