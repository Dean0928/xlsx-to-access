# Excel to Access

[简体中文](README.zh-CN.md)

Turn a folder of Excel or CSV files into Access databases. Preview what will import and reuse the same rules next time. Files stay on your computer.

## Use it

1. Open [Releases](https://github.com/Dean0928/xlsx-to-access/releases). Download the Windows EXE or the Mac ZIP.
2. On Windows, open `ExcelToAccess.exe` (requires desktop Microsoft Access). On Mac, unzip and open `ExcelToAccess.app` (choose Apple Silicon or Intel as labeled). The Windows and Mac packages include the runtime.
3. Choose the input folder. Click **Check first** (先检查) to see table names, row counts and errors. Choose an output folder and click **Start conversion** (开始转换).

Use **Conversion rules** (展开转换规则) to change the primary key, date format, table prefix, or CSV settings. **Save template** (保存模板) lets you reuse the settings with another folder.

The app processes subfolders and waits 30 seconds after an Excel file was last saved. For repeat runs, turn on the timer and keep the app open.

| Excel input | Access output |
| --- | --- |
| Each `.xlsx` or `.csv` | One `.accdb` |
| Visible worksheets or one CSV | `Table1`, `Table2`, and so on |
| First-row headers | Same names, including spaces and hyphens |
| `c-valid-from-date` | Text like `11/26/2026` |
| `c-file-name`, when present | Primary key. Values must be nonblank and unique. |

Access must accept the original headers. Fix invalid, blank or duplicate headers in Excel. Replace formulas with values first. Data is written as text. A failed conversion keeps the last successful database. Close a generated database in Access before replacing it.

Mac uses Jackcess to create an Access data file. You can open the result in Microsoft Access on Windows. Mac builds are unsigned for public distribution unless the release states otherwise.

[Build, schedule and troubleshoot](docs/OPERATIONS.md) · [Market research (中文)](docs/MARKET.zh-CN.md)
