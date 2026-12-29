# Excel automation · Generating issue descriptions

This Python script turns setup data, block types and interfaces into issue descriptions. It generates action and review rows in an Excel workbook, including the project name and issue text.

> [!WARNING]
> [The script](main.py) forcibly closes all Excel processes on Windows and overwrites the target workbook. Unsaved work can be lost. Remove the process termination command and work with copies before testing.

## Adapting the script

1. Inspect the local file paths, Excel executable and imports, including the nonstandard `import self as self`.
2. Provide compatible workbooks with the expected sheet names and column layout. The project templates are external.
3. Follow the pandas reads for `Setup`, `Block | Interface` and `Blocks`, then check the openpyxl cell assignments against a sample `Issues` sheet.
4. After adapting the script, run `python main.py` in an isolated Windows test environment and compare the generated rows with the input data.
