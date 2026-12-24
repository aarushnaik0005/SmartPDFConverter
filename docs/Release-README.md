# SmartPDFConverter 1.2.0

Turn Word documents, Excel workbooks and PowerPoint presentations into PDFs from File Explorer. The converter uses the desktop apps on your PC and sends no files to a conversion service.

## What you need

- Windows 10 or 11 with .NET Framework 4.6.2 or newer. If Setup asks for an update, install [Microsoft .NET Framework 4.8](https://dotnet.microsoft.com/download/dotnet-framework/net48) or use Windows Update.
- Microsoft Word for DOC and DOCX, Excel for XLS and XLSX, or Microsoft PowerPoint for PPT and PPTX. Open and activate the relevant desktop app once before converting. A browser-only subscription is insufficient.
- Write access to the folder containing the originals. Download cloud-only documents first.

## Install

1. Check the installer against the expected SHA-256 from a trusted release. This build is unsigned. If Windows shows an unknown publisher, confirm the source before deciding whether to run it.
2. Run **SmartPDFConverter_Setup.exe** from your normal Windows account. Review the detected apps and select **Install**.
3. In File Explorer, right-click a supported file. On Windows 11 choose **Show more options**, then **Convert to PDF**.

Find the new PDF next to the original. Converting Report.docx again creates Report (2).pdf if Report.pdf already exists. Your original files and earlier PDFs are preserved.

## Excel workbooks

Each workbook produces one PDF. Excel uses the visible printable sheets and saved print areas. Save the workbook first. To change page breaks, scaling or orientation, check Print Preview in Excel. Use short paths without square brackets. Only convert files you trust. Leave Excel security protections enabled and decline any unexpected macro prompts.

## Multiple files and portable use

Select several documents in Explorer and choose **Convert to PDF**. Explorer can send one job per file. If the command is hidden for a mixed or large selection, open **SmartPDFConverter** from Start and select files together. Use Ctrl or Shift to select multiple files.

For portable use, open **SmartPDFConverter_Portable.exe** directly or drop files onto it. It requires the same Office apps. It does not install a menu or shortcut. Remove the portable copy by deleting the executable.

## Help and removal

If conversion fails, open the document in its Office app. Resolve password, activation or access prompts, save your changes and retry. Use a shorter local path if needed. Only open files you trust. Keep Office protection enabled.

Failures are logged locally under `%LOCALAPPDATA%\SmartPDFConverter\Logs`. The converter records error types and codes without document names or contents. The portable version can write these logs too.

Run a newer setup to upgrade. To remove the installed app, open **Settings > Apps**, find **SmartPDFConverter**, and choose **Uninstall**. This removes the menu, shortcut, installed files and converter logs. Documents and PDFs are kept.

The installer uses [Inno Setup](https://jrsoftware.org/inno-setup). See THIRD_PARTY_NOTICES.md for details.
