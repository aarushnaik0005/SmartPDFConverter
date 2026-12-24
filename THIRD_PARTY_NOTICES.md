# Third-party notices

## Installed and portable application

SmartPDFConverter uses Windows APIs, Windows Forms, System.Drawing and Microsoft.CSharp provided by the [Microsoft .NET Framework](https://learn.microsoft.com/dotnet/framework/install/versions-and-dependencies). These are platform prerequisites. The application does not include a private runtime, Office interop assemblies or a third-party conversion library.

[Microsoft Word](https://learn.microsoft.com/office/vba/api/word.document.exportasfixedformat), [Microsoft Excel](https://learn.microsoft.com/office/vba/api/excel.workbook.exportasfixedformat) and [Microsoft PowerPoint](https://learn.microsoft.com/office/vba/api/powerpoint.presentation.savecopyas) are separate Microsoft products. The applicable desktop application and a valid license are required for each format. No Office installer, binaries, account or license are included. Microsoft, Windows, Word, Excel and PowerPoint are trademarks of Microsoft. SmartPDFConverter is an independent project.

## Setup executable

Built with [Inno Setup 7.1.1](https://jrsoftware.org/inno-setup), copyright © 1997–2026 Jordan Russell, portions copyright © 2000–2026 Martijn Laan. The setup engine and uninstaller retain the upstream notices. See the [Inno Setup license](https://github.com/jrsoftware/issrc/blob/is-7_1_1/license.txt) and the authors' [request to commercial users](https://jrsoftware.org/inno-setup/purchase).

## Build and verification only

- [Microsoft.Net.Compilers.Toolset 4.14.0](https://www.nuget.org/packages/Microsoft.Net.Compilers.Toolset/4.14.0) supplies Roslyn. Its compiler binaries are excluded from the release.
- [Microsoft.NETFramework.ReferenceAssemblies.net462 1.0.3](https://www.nuget.org/packages/Microsoft.NETFramework.ReferenceAssemblies.net462/1.0.3) supplies compile-time reference assemblies. These are excluded from the release.
- PowerShell, optional PDF inspection tools and GitHub Actions are build or verification tools. No copies are installed by SmartPDFConverter.

These notices identify upstream components. They do not confer a license to publish the project's source code.
