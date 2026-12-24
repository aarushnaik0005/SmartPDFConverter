#ifndef AppVer
  #error Run build.ps1 to set the release version
#endif
#ifdef TestId
  #define Product "SmartPDFConverter.QA." + TestId
  #define Classes "Software\" + Product + "\Classes\SystemFileAssociations\"
  #define LegacyKey "Software\" + Product + "\LegacyUninstall"
  #define LegacyDir Product + ".Legacy"
#else
  #define Product "SmartPDFConverter"
  #define Classes "Software\Classes\SystemFileAssociations\"
  #define LegacyKey "Software\Microsoft\Windows\CurrentVersion\Uninstall\OfficeToPdf"
  #define LegacyDir "OfficeToPdf"
#endif
#define Owner "7a6595e1-3a2b-4e06-8dd1-97180bd533f8"
#define Verb "SmartPDFConverter.Export"

[Setup]
AppId={#Product}.{#Owner}
AppName={#Product}
AppVersion={#AppVer}
AppVerName={#Product} {#AppVer}
AppPublisher=SmartPDFConverter
VersionInfoVersion={#AppVer}.0
VersionInfoProductVersion={#AppVer}.0
VersionInfoDescription=SmartPDFConverter Setup
VersionInfoProductName=SmartPDFConverter
VersionInfoOriginalFileName=SmartPDFConverter_Setup.exe
MinVersion=10.0
PrivilegesRequired=lowest
ArchitecturesInstallIn64BitMode=x64compatible
DefaultDirName={localappdata}\Programs\{#Product}
UsePreviousAppDir=no
DisableDirPage=yes
DisableProgramGroupPage=yes
DisableWelcomePage=no
DisableReadyPage=no
WizardStyle=modern dynamic
WizardImageFile=Wizard.png
WizardImageFileDynamicDark=Wizard.png
WizardSmallImageFile=Badge.png
WizardSmallImageFileDynamicDark=Badge.png
SetupIconFile=..\Pdf.ico
UninstallDisplayIcon={app}\SmartPDFConverter.exe
UninstallDisplayName={#Product}
AppMutex=Local\SmartPDFConverter.Application.7a6595e1
CloseApplications=no
RestartApplications=no
ChangesAssociations=yes
OutputBaseFilename=SmartPDFConverter_Setup
OutputDir=..\build
Compression=lzma2
SolidCompression=yes
SetupLogging=no
AllowCancelDuringInstall=no

[Messages]
WelcomeLabel1=Install SmartPDFConverter
WelcomeLabel2=Convert Word, Excel and PowerPoint files from File Explorer.%n%nSetup adds Convert to PDF for your Windows account. Your default apps stay the same.%n%nThe desktop version of Word, Excel or PowerPoint is required for its corresponding files.
FinishedHeadingLabel=SmartPDFConverter is ready
FinishedLabel=Right-click a Word, Excel or PowerPoint file and choose Convert to PDF. On Windows 11, select Show more options first.%n%nYou can also open SmartPDFConverter from Start to choose several files.

[Files]
Source: "..\build\SmartPDFConverter.exe"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\docs\Release-README.md"; DestDir: "{app}"; DestName: "README.md"; Flags: ignoreversion
Source: "..\THIRD_PARTY_NOTICES.md"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{userprograms}\{#Product}"; Filename: "{app}\SmartPDFConverter.exe"; WorkingDir: "{app}"; Comment: "Choose Word, Excel and PowerPoint files to convert to PDF"

[Registry]
#sub EmitVerb
  #define K Classes + Ext + "\shell\" + Verb
Root: HKCU; Subkey: "{#K}"; ValueType: string; ValueName: "Owner"; ValueData: "{#Owner}"; Flags: uninsdeletekey
Root: HKCU; Subkey: "{#K}"; ValueType: string; ValueName: ""; ValueData: "Convert to PDF"
Root: HKCU; Subkey: "{#K}"; ValueType: string; ValueName: "MUIVerb"; ValueData: "Convert to PDF"
Root: HKCU; Subkey: "{#K}"; ValueType: string; ValueName: "Icon"; ValueData: """{app}\SmartPDFConverter.exe"",0"
Root: HKCU; Subkey: "{#K}"; ValueType: string; ValueName: "Position"; ValueData: "Top"
Root: HKCU; Subkey: "{#K}"; ValueType: string; ValueName: "MultiSelectModel"; ValueData: "Document"
Root: HKCU; Subkey: "{#K}\command"; ValueType: string; ValueName: ""; ValueData: """{app}\SmartPDFConverter.exe"" ""%1"""
#endsub
#define Ext ".doc"
#emit EmitVerb
#expr Ext = ".docx"
#emit EmitVerb
#expr Ext = ".ppt"
#emit EmitVerb
#expr Ext = ".pptx"
#emit EmitVerb
#expr Ext = ".xls"
#emit EmitVerb
#expr Ext = ".xlsx"
#emit EmitVerb

[UninstallDelete]
Type: files; Name: "{localappdata}\{#Product}\Logs\errors.log"
Type: files; Name: "{localappdata}\{#Product}\Logs\errors.log.1"
Type: dirifempty; Name: "{localappdata}\{#Product}\Logs"
Type: dirifempty; Name: "{localappdata}\{#Product}"

[Code]
const
  LegacyId = '407da214-4eb5-4455-9bc1-9f9c912bb595';
  OldKey = '{#LegacyKey}';
  AssociationRoot = '{#Classes}';

function InitializeSetup(): Boolean;
var
  Release: Cardinal;
begin
  Result := RegQueryDWordValue(HKLM, 'SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full', 'Release', Release)
            and (Release >= 394802);
  if not Result then
    SuppressibleMsgBox('Update Windows or install Microsoft .NET Framework 4.8, then run Setup again.', mbError, MB_OK, IDOK);
end;

function Extension(Index: Integer): String;
begin
  case Index of
    0: Result := '.doc';
    1: Result := '.docx';
    2: Result := '.ppt';
    3: Result := '.pptx';
    4: Result := '.xls';
    5: Result := '.xlsx';
  end;
end;

function Matches(Key, Name, Expected: String): Boolean;
var
  S: String;
begin
  Result := RegQueryStringValue(HKCU, Key, Name, S) and (CompareText(S, Expected) = 0);
end;

function PrepareToInstall(var NeedsRestart: Boolean): String;
var
  I: Integer;
  K, Path: String;
  Existing, Incoming: Int64;
begin
  Result := '';
  Path := ExpandConstant('{app}\SmartPDFConverter.exe');
  if CompareText(ExpandConstant('{app}'), ExpandConstant('{localappdata}\Programs\{#Product}')) <> 0 then
  begin
    Result := 'Install in the default folder for this account.';
    Exit;
  end;
  if FileExists(Path) then
  begin
    if not Matches(AssociationRoot + '.docx\shell\{#Verb}', 'Owner', '{#Owner}') then
    begin
      Result := 'The application folder contains an unrecognized executable. Move that file and retry.';
      Exit;
    end;
    if GetPackedVersion(Path, Existing) and StrToVersion('{#AppVer}.0', Incoming)
      and (ComparePackedVersion(Existing, Incoming) > 0) then
    begin
      Result := 'A newer version of SmartPDFConverter is installed.';
      Exit;
    end;
  end;
  for I := 0 to 5 do
  begin
    K := AssociationRoot + Extension(I) + '\shell\{#Verb}';
    if RegKeyExists(HKCU, K) and not Matches(K, 'Owner', '{#Owner}') then
    begin
      Result := 'A different application owns the menu entry for ' + Extension(I) + '. Setup made no changes.';
      Exit;
    end;
  end;
end;

function UpdateReadyMemo(Space, NewLine, UserInfoInfo, DirInfo, TypeInfo,
  ComponentsInfo, GroupInfo, TasksInfo: String): String;
begin
  Result := 'SmartPDFConverter {#AppVer}' + NewLine + ExpandConstant('{app}') + NewLine + NewLine +
    'File Explorer' + NewLine + Space + 'Convert to PDF for DOC, DOCX, PPT, PPTX, XLS and XLSX' +
    NewLine + NewLine + 'Desktop apps' + NewLine;
  if RegKeyExists(HKCR, 'Word.Application\CLSID') then
    Result := Result + Space + 'Word detected'
  else
    Result := Result + Space + 'Install Word to convert documents';
  Result := Result + NewLine;
  if RegKeyExists(HKCR, 'PowerPoint.Application\CLSID') then
    Result := Result + Space + 'PowerPoint detected'
  else
    Result := Result + Space + 'Install PowerPoint to convert presentations';
  Result := Result + NewLine;
  if RegKeyExists(HKCR, 'Excel.Application\CLSID') then
    Result := Result + Space + 'Excel detected'
  else
    Result := Result + Space + 'Install Excel to convert workbooks';
end;

procedure RetireLegacyInstall;
var
  K, Dir, Exe: String;
  I: Integer;
begin
  Dir := ExpandConstant('{localappdata}\Programs\{#LegacyDir}');
  Exe := Dir + '\OfficeToPdf.exe';
  if not (Matches(OldKey, 'OfficeToPdfId', LegacyId)
    and Matches(OldKey, 'InstallLocation', Dir)
    and Matches(OldKey, 'DisplayVersion', '1.0.0')) then Exit;
  for I := 0 to 3 do
  begin
    K := AssociationRoot + Extension(I) + '\shell\OfficeToPdf.Export';
    if RegKeyExists(HKCU, K) and
      not (Matches(K, 'OfficeToPdfId', LegacyId) and Matches(K + '\command', '', '"' + Exe + '" "%1"')) then Exit;
  end;
  if FileExists(Exe) and not DeleteFile(Exe) then
  begin
    SuppressibleMsgBox('Close the old Office to PDF converter and run this installer again to remove its old menu entries.', mbInformation, MB_OK, IDOK);
    Exit;
  end;
  for I := 0 to 3 do
  begin
    K := AssociationRoot + Extension(I) + '\shell\OfficeToPdf.Export';
    if Matches(K, 'OfficeToPdfId', LegacyId) then RegDeleteKeyIncludingSubkeys(HKCU, K);
  end;
  if FileExists(Dir + '\Setup.ps1') and (CompareText(GetSHA256OfFile(Dir + '\Setup.ps1'),
    'ae4ad2c82c75dc8f99c2be276949ca172d9e6b193224acd8e1519ac0932c5623') = 0) then
    DeleteFile(Dir + '\Setup.ps1');
  RemoveDir(Dir);
  RegDeleteKeyIncludingSubkeys(HKCU, OldKey);
end;

procedure CurStepChanged(CurStep: TSetupStep);
begin
  if CurStep = ssPostInstall then RetireLegacyInstall;
end;
