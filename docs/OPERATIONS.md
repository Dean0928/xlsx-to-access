# Build and operation

## Build downloads

- Windows x64: use Python 3.11 and run `build-windows.bat` on Windows. The result is `dist/ExcelToAccess.exe`. Desktop Microsoft Access is required on end-user machines.
- macOS: use Python 3.11+ and a JDK 17+ of the target architecture. In a virtual environment run `scripts/build-mac.sh`. The app ZIP in `dist` includes a Java runtime and requires no Python or Java installation on user machines. Build separately for each Mac architecture.
- GitHub Actions: run **Build desktop apps** in the Actions tab. Download and test the artifacts, then attach the EXE and Mac ZIPs to a draft Release. Publish the Release after testing. The workflow keeps builds as artifacts.
- Package tests: `python -m pip install -e ".[test]"` and `python -m pytest -q`. Use `python examples/make_sample.py` to create synthetic input.

## Scheduled conversion

For simple repeat runs keep the desktop app and the user session open. For a Windows Task Scheduler job install the CLI using `python -m pip install -e .`, copy `config.example.json` to `config.json`, then point the action at the virtual environment's `Scripts/xlsx-to-access.exe` with `--config "C:/path/config.json"`. Create a repeating daily trigger, select the same account that can open Access, choose **Run only when user is logged on**, and prevent overlapping instances. Relative paths in the config resolve beside the config file. Use a local folder. Office automation is intended for desktop sessions.

On macOS the CLI can use the same config after running `python scripts/prepare_java.py` from the project source with a JDK installed.

## Know what gets imported

- The first row needs text headers. Spaces inside names and hyphens are kept. Blank headings within data, case-insensitive duplicates, Access-forbidden characters, names over 64 UTF-16 units and leading or trailing whitespace fail. No names are silently generated or renamed.
- `file-name` and `valid-from-date` are also detected with a `c-` prefix and with spaces or underscores. The match does not change exported names. The key is Short Text (255). Every other column is Long Text. Dates in the designated column accept real Excel dates or year-first/month-first text with slashes or hyphens. Other dates use ISO text. Hidden worksheets are skipped by default.
- Excel formulas and errors fail the workbook. Numeric display formats are not copied. Use text for IDs with leading zeros, not numeric formatting. No `.xls`, encrypted input, forms, relationships or editable database merging.
- Each workbook is rebuilt as a complete snapshot after a change. The source and output hashes are recorded in `.state.json`. Existing outputs reprocess when the output rules change. Deleted source files leave earlier outputs intact. Access limits each file to about 2 GB and each table to 255 columns.
- Windows configuration and logs are in `%LOCALAPPDATA%/XlsxToAccess`. Mac settings and logs are in `~/Library/Application Support/XlsxToAccess`. Logs can contain names and paths. Use the in-app log button. Close open databases if replacement fails.
- Validate with the synthetic workbook. Check `Table1` has 2 rows, `Table2` has 1, the headers are exact, `c-file-name` is a primary key and `c-valid-from-date` contains `01/02/2026`. Repeat unchanged, then change a value. Introduce an invalid header and check that the previous database survives.

[Microsoft Access naming rules](https://support.microsoft.com/en-us/access/guidelines-for-naming-fields-controls-and-objects) · [Jackcess](https://jackcess.sourceforge.io/) · [Office automation support limits](https://support.microsoft.com/en-us/visio/considerations-for-server-side-automation-of-office)

The bundled desktop launcher also accepts `--config` for a one-shot conversion. On Mac, call `ExcelToAccess.app/Contents/MacOS/ExcelToAccess` with that option. Check the configured log folder when using a windowed executable in a scheduled task.

## Templates and preflight

Click **Check first** (先检查) to validate a folder before converting. It reads all rows, reports table names, headers, row counts and primary keys, and returns the first error for each invalid file. It does not use Access or Java. A successful check still needs a working Access backend and a writable output folder. It does not log cell values. CLI equivalent: `xlsx-to-access --config config.json --check`.

Save reusable rules as a versioned template file. A template contains rules only, with no input data or folder paths. Use the GUI to load it or copy its `rules` object into CLI config. By default the table prefix is `Table`. Leaving the key and date columns empty keeps the automatic matching rules. If you type a specific header, every imported sheet or CSV must contain it exactly. Date output options are MM/DD/YYYY, YYYY-MM-DD and MM-DD-YYYY. The output state tracks rule changes and rebuilds accordingly.

CSV defaults to UTF-8 (with or without BOM) and comma delimiters. The template can choose GB18030, semicolon, or tab. Standard CSV quotes and multiline fields work. The first record is the header. A mismatched row width fails the file. CSV values remain text, including leading zeros. Excel and CSV can share an input folder and produce distinct output filenames.
