# SmartPDFConverter

Save a Word document, Excel workbook or PowerPoint presentation as a PDF without opening an editor yourself. SmartPDFConverter uses Microsoft Office on your PC. It leaves the original alone and saves the PDF in the same folder.

**Version 1.2.0** · Windows 10 and 11 · Unsigned

[**Download the Windows installer**](https://github.com/aarushnaik0005/SmartPDFConverter/releases/latest/download/SmartPDFConverter_Setup.exe) · [Portable edition](https://github.com/aarushnaik0005/SmartPDFConverter/releases/latest/download/SmartPDFConverter_Portable.exe) · [Checksums and release notes](https://github.com/aarushnaik0005/SmartPDFConverter/releases/latest)

## Get started

1. Check the download against the release checksums. Open **SmartPDFConverter_Setup.exe** and select **Install**.
2. Right-click a DOC, DOCX, XLS, XLSX, PPT or PPTX file in File Explorer. On Windows 11 select **Show more options**.
3. Choose **Convert to PDF**. Use **Open PDF** or **Show in folder** on the confirmation.

If `Report.pdf` already exists, the next copy is `Report (2).pdf`. Select multiple files in Explorer or open SmartPDFConverter from Start for one batch. The portable executable also supports file selection and drag and drop.

| Input | Required desktop app |
| --- | --- |
| .doc, .docx | Microsoft Word |
| .xls, .xlsx | Microsoft Excel |
| .ppt, .pptx | Microsoft PowerPoint |

The installer and portable executable require .NET Framework 4.6.2 or newer. A current Windows 10 or 11 installation usually supplies it. You only need the Office app for the formats you convert. Desktop Office is separate. The converter requires no Python, compiler, developer tools or administrator rights.

Excel creates one PDF per workbook using the saved print areas of its visible printable sheets. Check Print Preview before converting wide sheets. Only open documents you trust.

## Documentation

- [Installation, updates and removal](docs/INSTALL.md)
- [User guide and troubleshooting](docs/USER_GUIDE.md)
- [Architecture and dependency audit](docs/AUDIT.md)
- [Build instructions](docs/BUILD.md)
- [Verification results and manual test plan](docs/TESTING.md)
- [Release checklist](docs/RELEASE_CHECKLIST.md)
- [Changelog](CHANGELOG.md) and [third-party notices](THIRD_PARTY_NOTICES.md)

## Build from source

On x64 Windows with PowerShell 7.2 or later and .NET Framework 4.8 or later, run the following in the project root.

```powershell
pwsh -NoProfile -File .\build.ps1 -TestInstaller
```

The script fetches verified build tools and produces the installer, portable EXE, README, notices and SHA-256 checksums in `release\`. GitHub Actions builds review artifacts only. No publishing step is configured.
