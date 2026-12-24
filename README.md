# Excel Compare

A small desktop app that compares Excel workbooks and highlights the changed cells in green.

## Features

- Compare two files, or two folders (files are matched by name)
- Reports new and removed sheets
- Optional: ignore letter case and leading/trailing spaces
- Original files are never modified; results are saved as `name_compared.xlsx`

## Requirements

Python 3.8 or newer (with Tkinter, included in the Windows installer).

```
pip install -r requirements.txt
```

## Run

Double-click `excel_compare.pyw`. No console window opens.

## Build a Windows .exe

Double-click `build_exe.bat` (needs an internet connection). The program is created at `dist\ExcelCompare.exe`.

## Limitations

- Cells are compared by position, so an inserted row shifts everything below it
- Only `.xlsx` and `.xlsm` are supported
- The highlighted copy may lose some objects, such as shapes and slicers

## Credits

Built with the help of Claude Sonnet 5.6.
