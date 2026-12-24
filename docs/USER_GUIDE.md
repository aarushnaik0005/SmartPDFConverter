# User guide

## Convert a file

Save any edits in Office first. Right-click a document, workbook or presentation and choose **Convert to PDF**. On Windows 11 the command is in **Show more options**. A notice reports progress. Closing the notice hides it while conversion continues. On success, choose **Open PDF** or **Show in folder**. The notice closes automatically.

Each source produces a separate PDF alongside the original. Files with the same base name get numbered copies. This also applies to a Word document and a presentation sharing a name. The converter never merges documents or overwrites an existing PDF.

## Excel workbooks

Use XLS or XLSX. Save changes first. Each workbook produces one PDF containing all visible printable sheets in workbook order. Check File > Print in Excel for print areas, page breaks, scaling and orientation. Hide private sheets before exporting and verify the PDF before sharing. Empty sheets may produce no pages. Excel may reject long paths and square brackets.

The converter opens the workbook read-only, asks Excel to skip workbook link updates and disables VBA during opening. Excel can still prompt about legacy Excel 4.0 macros or protected content. Leave safeguards enabled and decline any unexpected prompts. Use trusted files only.

## Convert several files

For one progress window, open **SmartPDFConverter** from Start or run the portable EXE. Hold Ctrl to pick several files, or Shift to pick a range, then select **Open**. Dragging files onto the EXE also works. The app converts each file in turn. A failed item does not discard earlier successes or stop the rest of the batch.

Explorer can also invoke the command for a selection, with separate jobs per file. The [Windows Document selection model](https://learn.microsoft.com/windows/win32/shell/how-to-employ-the-verb-selection-model) limits classic menu commands, typically to 15 items. For larger selections or mixed types where the menu is hidden, use the app picker.

## Troubleshooting

| Symptom | What to try |
| --- | --- |
| No menu item | Confirm that you installed the setup version in this account. Select one supported file, then check Show more options. |
| Word, Excel or PowerPoint missing | Install and activate the corresponding Microsoft desktop app. Browser editions cannot provide the conversion engine. |
| Office could not start | Open the app once, complete first-run prompts and retry. Repair the Office installation if needed. |
| Export stalls or fails | Check Office for a dialog. Open trusted documents directly to resolve password or activation prompts. Leave Protected View and macro safeguards enabled. |
| PDF cannot be saved | Download cloud placeholders, check storage and folder access, and try a shorter local path. Some Office versions impose their own limits. |
| Unexpected appearance | Check installed fonts and print layout in the desktop app. The result follows its own PDF export settings. |

The app uses Office locally. Normal Office and cloud sync settings still apply. Treat untrusted documents carefully. The app requests VBA macro suppression during automated opening and does not attempt to remove document protections.

Conversion errors are logged under %LOCALAPPDATA%\SmartPDFConverter\Logs\errors.log. The previous log is errors.log.1. Each file rotates at approximately 256 KiB. Entries include UTC time, version, exception types and an error code. They omit filenames, document text, passwords and raw Office messages.

## Automation

Pass paths as separate quoted arguments. Add **--quiet** first to skip the converter's dialogs. Office may still require interaction. The program is intended for a signed-in Windows session. An exit code of 0 indicates success, 1 means at least one conversion failed, and 2 means invalid invocation or startup failure. Cancelling the picker returns 0.
