# Filter by List

![Filter by List demonstration](docs/filter-by-list-demo.gif)

Filter an Excel column using a list of values. Check which values are missing and optionally open the results in Notepad.

The illustration shows how to copy values into the input box, add a value that is not in the table, review the results, and open them in Notepad. The screens are an illustrative recreation.

## Requirements

- Microsoft Excel for Windows with macros enabled.
- Windows Notepad to open results outside the add-in.
- Excel for the web and Excel for Mac are not supported.

## Install

1. Download the `bin` folder, containing `FilterByList.xlam`, `Install.vbs`, and `Uninstall.vbs`.
2. Right-click `FilterByList.xlam`, select **Properties**, and, if an **Unblock** checkbox is available, select it and apply the change.
3. Save your work and close Excel. Run `Install.vbs` and accept the prompt.
4. Start Excel and open the **Filter by List** ribbon tab. Select **Filter by List** to open the tool.

Alternatively, copy the add-in to `%APPDATA%\Microsoft\AddIns` and register it using Excel's Add-ins settings. The English add-in has a different filename from KoreDeFilter, so it can be installed separately.

## Use

1. Enable AutoFilter on your table, or format the range as an Excel table. Include a header row.
2. Open **Filter by List** from the ribbon.
3. Paste or type one value per line. Optionally select **Remove duplicates and blanks**.
4. Select a cell in the column you want to filter, then select **Filter selected column**.
5. Review **Filter results**. If some values are missing, the result lists both missing and found values and their individual status. Scroll to see all results.
6. To open the result in Notepad, check **Also open results in Notepad** and run the filter again. Use Notepad's Save command if you want to keep a copy.

The active cell at the time of execution determines the workbook, sheet, and column. If no matching rows are visible, the add-in displays a message and clears the filter it applied to that column. A value can be marked found even when another column's filter hides its rows.

## Notes

- Leading and trailing spaces and tabs, duplicates, and blank lines are removed from the input when filtering.
- Notepad output is saved as a UTF-8 text file in the Windows temporary folder. Save a copy elsewhere if needed.
- Input is stored in the add-in's worksheet. Persistence across Excel restarts is not guaranteed unless the add-in is saved.
- To uninstall, close Excel and run `Uninstall.vbs`. It unregisters the add-in but does not delete the installed file.

## Source and build

The English VBA source is in `src/FilterByList.xlam`. `build.ps1` updates the VBA code and ribbon in the included `bin/FilterByList.xlam`; keep a backup before rebuilding. Building requires Excel for Windows and the Trust Center setting **Trust access to the VBA project object model**. Run `powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\build.ps1` from this folder.

Based on KoreDeFilter. Licensed under the MIT License; see `LICENSE`.
