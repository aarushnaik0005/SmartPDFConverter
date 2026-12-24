# Building SmartPDFConverter

Use the SmartPDFconverter folder as the repository root. Build from reviewed source on x64 Windows with PowerShell 7.2+, .NET Framework 4.8+ and HTTPS access to GitHub and NuGet for the initial download. A normal user account is sufficient. Microsoft Office is only needed for conversion testing.

```powershell
pwsh -NoProfile -File .\build.ps1 -TestInstaller
pwsh -NoProfile -File .\tests\Verify-Release.ps1
```

## Build inputs

| Tool | Version | Purpose |
| --- | --- | --- |
| Microsoft.Net.Compilers.Toolset | 4.14.0 | Roslyn C# compiler |
| Microsoft.NETFramework.ReferenceAssemblies.net462 | 1.0.3 | .NET Framework 4.6.2 reference assemblies |
| Inno Setup x64 | 7.1.1 | Wizard, installer and uninstaller |

`tools/Get-BuildTools.ps1` pins URLs and SHA-256 digests. It checks cached files before each extraction into a new temporary directory. The compiler runs in portable mode. The build does not install a system-wide tool or change file associations. Review [Inno Setup licensing](https://jrsoftware.org/inno-setup/purchase) before commercial distribution.

Use `-Cache D:\BuildCache` to specify another local package cache. The default is `%LOCALAPPDATA%\SmartPDFConverter-BuildCache`. The three verified downloads can be pre-populated for offline builds. For tool updates confirm each publisher, version and digest independently before changing the script.

## Outputs and reproducibility

1. `VERSION` sets the three-part product version. Roslyn generates deterministic AnyCPU IL with an embedded manifest and icon. It compiles the three runtime C# files and the generated version attributes. Tests and icon tooling have separate entry points.
2. Build-time checks exercise validation and missing-engine handling without Office. The installer packages the exact same EXE as the portable download, along with usage and dependency information.
3. With `-TestInstaller` the script also installs test variants for a temporary product name. It verifies upgrade and removal with isolated paths. Use an interactive Windows environment that allows per-user installations. See [testing](TESTING.md).
4. Distribute only the five files listed in `release\` by the [checklist](RELEASE_CHECKLIST.md). `build\` contains intermediates and local diagnostic logs. Both directories are ignored in source control.

Two local builds produced identical portable hashes. The Inno installer differed between builds. Build inputs and steps are pinned, but installer bytes can vary. Verify checksums for the actual release files after building or signing. Never reuse a prior manifest.

## Branding and automation

`Pdf.ico` and the two wizard PNGs are checked-in inputs. To rebuild them on Windows, compile `tools\IconMaker.cs` as a separate .NET Framework console program and pass it the destination icon file and an existing packaging directory. Review generated artwork before committing.

`.github/workflows/windows.yml` uses [checkout](https://github.com/actions/checkout) and [upload-artifact](https://github.com/actions/upload-artifact) pinned to reviewed revisions. It builds on windows-2022 for manual dispatch, pull requests, pushes to main and tags starting with v. It requests read-only repository contents and retains review artifacts for 14 days. It has no GitHub Release publishing step. Treat CI artifacts as visible to people with access to that repository.

## Signing

This build is unsigned. For a signed release configure an approved Windows code-signing service or a code-signing certificate held outside the repository. Sign the application after compilation and before compiling the installer. Configure Inno's signing integration for the uninstaller and final installer. Timestamp and verify all signatures with the approved release identity. Generate the SHA-256 file last and retest the signed package. The supplied unsigned build script does not implement this optional signing pipeline.
