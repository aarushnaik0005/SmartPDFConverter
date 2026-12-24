# Changelog

## 1.2.0

- Convert XLS and XLSX from Explorer, the picker, drag and drop or the command line using Microsoft Excel.
- Export a single PDF for each workbook using its visible printable sheets and saved print areas.
- Detect Excel in Setup. Add and remove Excel menu entries for the current user.
- Exercise all six file types, multi-sheet printing and ownership checks in the test suite.

## 1.1.0 · Local release candidate

- Added an Inno Setup wizard for the current user, Start shortcut, automatic Explorer commands, version checks, upgrades and removal.
- Added a portable executable, multi-file picker, drag and drop, per-file progress and a quiet command-line mode.
- Added Office detection, setup guidance and size-limited local error logs without document paths.
- Kept read-only Word and PowerPoint conversion, numbered output files and the existing document formats.
- Fixed the small icon lettering. Added wizard artwork, pinned build tools, isolated installer tests, a Windows CI workflow and release checksums.

## 1.0.0 · Original local version

- Converted one DOC, DOCX, PPT or PPTX file using locally installed Microsoft Office.
- Registered a single-file Explorer command through a PowerShell installer that compiled C# on the user's computer.
