#define AppName "Sablin's FieldNote"
#define AppVersion "1.0.2"
#define AppPublisher "Sablin"
#define AppExeName "Sablin's FieldNote.exe"
#ifndef DistDir
#define DistDir "dist-build"
#endif

[Setup]
AppId={{B26FA43D-54A8-4D1F-BA7D-7EE5A96F7BB1}
AppName={#AppName}
AppVersion={#AppVersion}
AppPublisher={#AppPublisher}
DefaultDirName={autopf}\{#AppName}
DefaultGroupName={#AppName}
OutputDir=installer
OutputBaseFilename=SablinsFieldNote-Setup-{#AppVersion}
SetupIconFile=assets\app.ico
UninstallDisplayIcon={app}\{#AppExeName}
Compression=lzma
SolidCompression=yes
LicenseFile=LICENSE.txt
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
PrivilegesRequired=lowest

[Languages]
Name: "russian"; MessagesFile: "compiler:Languages\Russian.isl"

[Tasks]
Name: "desktopicon"; Description: "Создать ярлык на рабочем столе"; GroupDescription: "Дополнительные ярлыки:"
Name: "cleanprofile"; Description: "Начать с чистой базы данных"; GroupDescription: "Данные:"; Flags: unchecked

[Files]
Source: "{#DistDir}\Sablin's FieldNote\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs

[Icons]
Name: "{autoprograms}\{#AppName}"; Filename: "{app}\{#AppExeName}"; IconFilename: "{app}\{#AppExeName}"
Name: "{autodesktop}\{#AppName}"; Filename: "{app}\{#AppExeName}"; Tasks: desktopicon; IconFilename: "{app}\{#AppExeName}"

[Run]
Filename: "{app}\{#AppExeName}"; Description: "Запустить {#AppName}"; Flags: nowait postinstall skipifsilent

[Code]
procedure CurStepChanged(CurStep: TSetupStep);
var
  DataDir: String;
  BackupDir: String;
  Timestamp: String;
begin
  if (CurStep = ssPostInstall) and WizardIsTaskSelected('cleanprofile') then
  begin
    DataDir := ExpandConstant('{localappdata}\Sablin''s FieldNote');
    Timestamp := GetDateTimeString('yyyymmdd-hhnnss', '-', '-');
    BackupDir := ExpandConstant('{localappdata}\Sablin''s FieldNote-backup-' + Timestamp);

    if DirExists(DataDir) then
    begin
      if not RenameFile(DataDir, BackupDir) then
        RaiseException('Не удалось сохранить текущие данные в резервную папку.');
    end;

    ForceDirectories(DataDir);
  end;
end;
