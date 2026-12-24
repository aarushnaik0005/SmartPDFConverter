# Verification record · 1.2.0

The portable app converted DOC, DOCX, PPT, PPTX, XLS and XLSX in one batch on Windows 11. Each output had two pages. Both Excel fixtures included a hidden sheet and data outside a saved print area. Unicode paths, numbered copies, partial failure, redacted logs and preservation of original file hashes passed.

Isolated installer tests passed for installation, upgrade, downgrade prevention, repair, conflicts, legacy migration and removal. The test variant checked all six registrations. Clean-machine and actual Explorer checks remain manual.

## Earlier results for 1.1.0

## Performed locally

Host was Windows 11 26H2 x64, build 26300.10251, with .NET Framework 4.8.1 and Microsoft Word and PowerPoint 2024. Tests ran without elevation. No upgrade was applied to the user's working copy.

| Check | Observed result |
| --- | --- |
| Toolchain and release | Two successful application and installer compiles. The portable EXE's SHA-256 matched across both. Setup hashes differed. Final version and checksum checks passed. |
| DOC, DOCX, PPT and PPTX | The portable app converted four generated inputs in one batch. pdfinfo verified two pages per output. |
| Spaces and Unicode | Completed with accented and Japanese characters, brackets, parentheses, an ampersand and spaces in paths. |
| Existing PDFs and originals | DOCX and PPTX repeats created numbered PDFs. Hashes of all four original files and their initial PDFs stayed unchanged. |
| Partial failure and log privacy | A missing path followed by two valid files returned exit code 1, saved both valid outputs and logged a file-not-found type and code without source path. |
| Non-quiet program entry point | Launched with a DOCX and PPTX together. The process exited with 0 and produced two two-page PDFs. No visual assertion about notice layout was made. |
| Missing engine simulation | An unregistered COM product exercised the missing-engine branch. Input and permission guidance checks passed. Both real Office apps were installed. |
| Non-elevated installation | Silent test installers used a unique QA name, current-user install folder, Start shortcut, uninstall entry and redirected registry branch. Inno logged no administrative privileges. |
| Upgrade and removal | Fresh installation, upgrade from simulated 1.0.9 installer metadata, reinstall and uninstall passed. A downgrade and foreign menu ownership were rejected. All four commands, app files, shortcut, test logs and uninstall entry were removed. A sibling key survived. |
| Legacy migration | A disposable 1.0.0 fixture with the previous marker and commands was retired. The real previous installation and the legacy script hash deletion branch were not exercised. |
| Explorer commands | The isolated tests verified four labels, owners, quoted executable and argument strings, and the Document selection model. The original single-file version was previously clicked in Explorer. This release's real Explorer menu still needs the clean-machine checks below. |
| CI definition | actionlint 1.7.12 passed locally. No hosted workflow or publishing job was run. |

Test builds differ from production by their product name, installation and registration locations, and fixture metadata. The QA installer packages the real program. These tests do not reproduce a clean OS or verify the public installer interactively.

## Repeat locally

From the repository root in PowerShell 7 run the following.

```powershell
.\build.ps1 -TestInstaller
.\tests\Verify-Release.ps1
.\tests\Conversion.ps1
```

The conversion script requires activated desktop Office and uses a new temporary folder. It prints that path for manual inspection. It creates sample files, checks PDFs and hashes and intentionally triggers a missing-file log entry. If pdfinfo.exe is on PATH the script also checks page counts. Otherwise it only checks PDF headers and sizes. To supply your own two-page or two-slide fixtures, pass `-Samples` with a directory containing exactly one source of each supported type.

## Manual verification on separate systems

Record the build hash, OS version, Office version and architecture, account type, results and screenshots for each environment.

1. **Clean Windows 10 and 11.** Start from snapshots, including a true standard account. Verify the actual downloaded setup hash. Run the wizard without development tools, Python or a prior installation. Check branding, scaling, keyboard navigation, destination, detected Office apps, finish page and absence of elevation requests. Try dark and light themes. On an older system confirm the Framework prerequisite check.
2. **Missing or partial Office.** With no Office apps installed, check installer guidance, picker guidance and per-format error messages. Test Word-only, Excel-only and PowerPoint-only systems. Each installed engine must remain usable. Add the missing app and retry without reinstalling the converter. Test both 32-bit and 64-bit Office.
3. **Explorer.** Right-click one file of every format. On Windows 11 use Show more options. Check the icon and a single Convert to PDF entry. Click it. Confirm progress, PDF contents and the Open PDF and Show in folder links. The default Open action must still launch the original app. Confirm that PDFs, text files and folders have no converter command.
4. **Batches.** In Explorer select two files of the same type, then a mixed pair. Confirm each eligible job runs once and no output is lost. Also try 16 or more items through the picker. Drop files onto the portable EXE. Check multi-file progress, collision handling, partial failures and worker completion after dismissing a notice.
5. **Content and protection.** Test formatted tables, fonts, images, landscape slides, open unsaved Office sessions, a password-protected file, a restricted folder, an offline cloud placeholder, Unicode and a network share. Resolve prompts through Office. Confirm no unrelated documents are closed and security settings stay unchanged.
6. **Real upgrade.** On a disposable VM install the previous local release if available. Convert a file, run the candidate and verify migration without duplicate menus. Upgrade again using two distinct program versions. Try setup during conversion. Confirm an unrelated sibling entry and unrelated files survive.
7. **Uninstallation.** Use Settings to uninstall. Verify the Start shortcut, uninstall record, converter logs, app files and only the six owned verbs are gone. Confirm source files, generated PDFs, default apps and unrelated registry entries remain. Verify a second Windows account saw no menu changes. Run the portable download independently.
8. **Distribution.** Run the workflow on an approved repository. Verify the artifact checksums and test the exact final signed or unsigned bytes in a clean VM. Record any Windows publisher or reputation prompts without disabling OS protections.
