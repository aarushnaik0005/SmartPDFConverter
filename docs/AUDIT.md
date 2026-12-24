# SmartPDFConverter audit

## Baseline 1.0.0

The Desktop export is the project root. The original OfficeToPdf source folder and the installed copy are separate. All ten original files were reviewed.

| Component | Finding | Release decision |
| --- | --- | --- |
| Converter.cs | Late-bound COM automates Word and PowerPoint in an STA. Word exports with format 17. PowerPoint saves an untitled copy with format 32. Macros are disabled during opening. | Retain both exporters, read-only opens, the cross-process mutex, temporary PDF check and non-overwriting move. |
| OfficeToPdf.cs | A WinForms progress notice accepted exactly one argument and had no diagnostic log. | Add a multi-file picker, batch progress, per-file failure handling and bounded error logging. |
| Setup.ps1, Install.cmd, Uninstall.cmd | End users had to run a script and compile sources with the local Framework compiler. The shell verb explicitly selected Single. | Replace the script installation path with a prebuilt per-user Inno Setup wizard. Retain the old installer only in the original source copy. |
| Pdf.ico, tools/IconMaker.cs | The bundled icon had a cropped F at 16 and 20 px. The generator was a separate entry point. | Fix the small icon and reuse the design on the executable, installer and shortcut. Compile tools separately. |
| tests/Check.cs, tests/Samples.cs | Both are separate console entry points. The sample generator uses fixed names and Office. | Keep them outside release payloads. Use empty, unique test directories. |
| README.md | Instructions described running Install.cmd from source. | Split setup, user, build, verification and release instructions. |

## Dependencies and portability

- The original paths used Windows environment variables and known folders. No developer username or private file path was embedded. The old compiler path, internal OfficeToPdf names, GUID, product version and per-user registry paths were hardcoded. Keep the old identity only where needed to recognize it and to serialize conversions with the old converter.
- The program uses the .NET Framework CLR, WinForms, System.Drawing, Microsoft.CSharp dynamic binding, shell and Office COM. Target AnyCPU and the .NET Framework 4.6.2 API surface for Windows 10/11. Later 4.x releases run this target. The installer checks the Release value. Early Windows 10 systems may need a Framework update.
- The relevant installed desktop Office app must be licensed, activated and able to export PDF. Web apps do not expose these COM servers. Office is not redistributed. There are no Python, Office interop package, Visual Studio, administrator or network requirements for running the converter itself. Cloud placeholders and Office activation can require connectivity.
- The classic per-extension Explorer verb avoids an in-process shell DLL and machine-wide changes. Windows decides where to display classic verbs and which selections qualify. Explorer can launch one process per item. The picker sends one batch and also handles mixed extensions.
- Keep normal document trust restrictions. Do not disable Protected View, alter Trust Center settings, kill Office, change defaults, or upload documents. Password/rights prompts, damaged inputs, cloud sync, Office-specific path limits and blocked COM can prevent export. A blocked Office call can require the user to resolve a dialog.

## Excel support in 1.2.0

A separate Excel COM instance opens XLS and XLSX files read-only with workbook link updates disabled. The workbook exporter respects print areas. Only documents with supported extensions get a menu command. The legacy migration remains limited to the original four extensions.

## Packaging

Compile once using a pinned Roslyn compiler and reference assemblies. Package the same executable for portable use and installation. The installer owns only its per-user folder, shortcut, uninstall entry and six format-specific verbs. Only recognize legacy records with the expected marker and command. Keep logs separate from documents. Build on Windows, run checks, then attach the artifacts manually after approval. No workflow publishes releases.
