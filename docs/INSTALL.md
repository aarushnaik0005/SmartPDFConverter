# Installation

## Before you start

Use a regular Windows 10 or Windows 11 desktop account. Open and activate the relevant desktop app once. Word handles DOC and DOCX. PowerPoint handles PPT and PPTX. Excel handles XLS and XLSX. You can install the converter with only one of them or add Office later.

Windows 10 builds before the Anniversary Update may need a newer [Microsoft .NET Framework](https://learn.microsoft.com/dotnet/framework/install/versions-and-dependencies). The required minimum is 4.6.2. For an older system follow Microsoft's update guidance for that Windows build.

## Choose a package

| File | When to choose it |
| --- | --- |
| SmartPDFConverter_Setup.exe | Install a Start menu shortcut and the File Explorer command for your account. |
| SmartPDFConverter_Portable.exe | Select files or drop them on the executable without installing anything. |

Check the SHA-256 of your chosen executable against a trusted copy of SHA256SUMS.txt. In PowerShell, run **Get-FileHash .\SmartPDFConverter_Setup.exe -Algorithm SHA256** from the download folder. A matching hash verifies file integrity relative to that list. An unsigned binary has no verified publisher. Stop if the source or checksum is uncertain.

## Run Setup

1. Close any ongoing conversions. Run the installer as your normal Windows user.
2. Read the detected Office apps. If one is missing, files for the other apps can still be converted.
3. Select **Install**, then **Finish**. Find **SmartPDFConverter** in Start or use the [right-click command](USER_GUIDE.md).

Setup uses %LOCALAPPDATA%\Programs\SmartPDFConverter. It writes six per-user commands under HKCU\Software\Classes\SystemFileAssociations and one uninstall record. It leaves file defaults and Windows security settings intact. If the menu seems stale, reopen the folder in a new Explorer window.

## Upgrade or remove

Run a newer installer from the same account to upgrade. The installer rejects downgrades and unrecognized menu ownership. If the old Office to PDF 1.0.0 registration and command paths match, setup migrates its menu after installing the new app. A modified legacy installation may remain for manual review. Keep only one of the two installations active.

Choose **Settings > Apps > Installed apps** on Windows 11 or **Apps & features** on Windows 10. Select **SmartPDFConverter > Uninstall**. Finish any running conversions first. Setup removes its files, logs, menu verbs and shortcut. It leaves your documents, PDFs and unrelated data in place.

To remove the portable edition, delete its executable. Its optional error logs are shared with the installed app under %LOCALAPPDATA%\SmartPDFConverter\Logs. No menu entries are created by the portable edition.
