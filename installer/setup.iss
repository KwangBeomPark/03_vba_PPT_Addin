; Per-user installer for the PL Tools PowerPoint add-in (PL Suite App03).
; Installs the signed .ppam into %APPDATA%\Microsoft\AddIns as
; App03_PLToolsPPTAddin_v<x_y_z>.ppam and registers it for PowerPoint auto-load
; under the same name, so the version shows in the file name and the Add-ins
; list. The App03 prefix is the PL Suite app number: the internal Excel
; installer finds the installed version by it and runs this setup from the
; app share instead of copying a .ppam itself. It writes no company settings
; (SMTP server, email domain): those come from the add-in or the Excel
; installer.
;
; Build: scripts\Build-Installer.ps1 (runs ISCC with the plsign sign tool)
; Input: release\PLToolsPPTAddin-v<version>.ppam (the signed, packaged add-in;
; that name is the Check for Updates channel's asset name and stays as is)

#ifndef MyAppVersion
#define MyAppVersion "1.6.0"
#endif

; v1_5_1: underscores, as PowerPoint mis-parses add-in names with extra dots.
#define MyVersionTag "v" + StringChange(MyAppVersion, ".", "_")

#ifndef MyAddinSource
#define MyAddinSource "..\release\PLToolsPPTAddin-v" + MyAppVersion + ".ppam"
#endif

#define MyAppName "PL Tools PowerPoint Add-in"
#define MyAppPublisher "KwangBeomPark"
#define MyAddinKey "App03_PLToolsPPTAddin_" + MyVersionTag
#define MyAddinFile MyAddinKey + ".ppam"
; 1.5.0 installed under this fixed name, 1.5.1-1.5.2 as PLToolsPPTAddin_v<x_y_z>;
; an upgrade removes both, and every other App03* add-in (older copies the
; Excel installer placed, or older versions of this setup).
#define LegacyFixedKey "PLToolsPPTAddin"
#define PptAddinsKey "Software\Microsoft\Office\16.0\PowerPoint\AddIns"
#define MyAddinSha256 GetSHA256OfFile(MyAddinSource)

[Setup]
AppId={{6F3C2B8E-4D1A-4E7B-9A55-2C8E71D04B93}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
DefaultDirName={userappdata}\Microsoft\AddIns
DisableDirPage=yes
DisableProgramGroupPage=yes
DisableReadyPage=no
PrivilegesRequired=lowest
OutputDir=..\build\installer
OutputBaseFilename=App03_PLToolsPPTAddin_Setup_{#MyVersionTag}
Compression=lzma2/ultra64
SolidCompression=yes
WizardStyle=modern
; Installer and Apps-list icon (design A: slide with title, divider and stamp).
; Source: scripts\make_installer_icon.py -> assets\icons.
SetupIconFile=..\assets\icons\PLToolsPPTAddin.ico
UninstallDisplayIcon={uninstallexe}
UninstallDisplayName={#MyAppName} {#MyAppVersion}
CreateUninstallRegKey=yes
VersionInfoVersion={#MyAppVersion}
VersionInfoProductVersion={#MyAppVersion}
; Signing runs inside the compiler so it also signs the uninstaller and the
; setup engine copy Setup extracts to %TEMP% (is-*.tmp). Signing only the
; finished EXE leaves those unsigned, and Smart App Control blocks the engine
; ("Error 4551"). Build with scripts\Build-Installer.ps1, which defines plsign.
SignTool=plsign
SignedUninstaller=yes

[Languages]
Name: "korean"; MessagesFile: "compiler:Languages\Korean.isl"
Name: "english"; MessagesFile: "compiler:Default.isl"

[Files]
; Versioned name; the previous version's file and registration are removed
; after this one is in place (CleanUpOtherPLToolsAddins).
Source: "{#MyAddinSource}"; DestDir: "{app}"; DestName: "{#MyAddinFile}"; Flags: ignoreversion

[Registry]
; PowerPoint loads add-ins listed here at start-up (Path + AutoLoad = 1).
Root: HKCU; Subkey: "{#PptAddinsKey}\{#MyAddinKey}"; ValueType: string; ValueName: "Path"; ValueData: "{app}\{#MyAddinFile}"; Flags: uninsdeletekey
Root: HKCU; Subkey: "{#PptAddinsKey}\{#MyAddinKey}"; ValueType: dword; ValueName: "AutoLoad"; ValueData: "1"; Flags: uninsdeletekey

[CustomMessages]
korean.PowerPointRunning=PowerPoint가 실행 중입니다. PowerPoint를 모두 닫은 뒤 다시 설치하세요.
english.PowerPointRunning=PowerPoint is running. Close all PowerPoint windows, then run the installer again.

[Code]
function GetCurrentProcessId(): Cardinal;
  external 'GetCurrentProcessId@kernel32.dll stdcall';
function ProcessIdToSessionId(dwProcessId: Cardinal; var pSessionId: Cardinal): BOOL;
  external 'ProcessIdToSessionId@kernel32.dll stdcall';

{ True when POWERPNT.EXE runs in this Windows session. A process check also
  catches PowerPoint started without a window (automation, Office preview);
  other users' sessions on a shared server do not count. If WMI cannot be
  used, the main-window check is the fallback. }
function PowerPointIsRunning(): Boolean;
var
  Locator, Service, Procs, Proc: Variant;
  MySession: Cardinal;
  I: Integer;
begin
  Result := FindWindowByClassName('PPTFrameClass') <> 0;
  if Result then
    Exit;
  try
    if not ProcessIdToSessionId(GetCurrentProcessId(), MySession) then
      Exit;
    Locator := CreateOleObject('WbemScripting.SWbemLocator');
    Service := Locator.ConnectServer('.', 'root\CIMV2');
    Procs := Service.ExecQuery('SELECT SessionId FROM Win32_Process WHERE Name = ''POWERPNT.EXE''');
    for I := 0 to Procs.Count - 1 do
    begin
      Proc := Procs.ItemIndex(I);
      if Cardinal(Proc.SessionId) = MySession then
      begin
        Result := True;
        Exit;
      end;
    end;
  except
    Log('PowerPoint process check skipped: ' + GetExceptionMessage);
  end;
end;

function InitializeSetup(): Boolean;
begin
  Result := True;
  if PowerPointIsRunning() then
  begin
    SuppressibleMsgBox(CustomMessage('PowerPointRunning'), mbError, MB_OK, IDOK);
    Result := False;
  end;
end;

{ Checked again right before files are copied: PowerPoint may have been
  opened while the wizard was showing. }
function PrepareToInstall(var NeedsRestart: Boolean): String;
begin
  Result := '';
  if PowerPointIsRunning() then
    Result := CustomMessage('PowerPointRunning');
end;

function InitializeUninstall(): Boolean;
begin
  Result := True;
  if PowerPointIsRunning() then
  begin
    SuppressibleMsgBox(CustomMessage('PowerPointRunning'), mbError, MB_OK, IDOK);
    Result := False;
  end;
end;

{ True for the versioned names older releases used: PLToolsPPTAddin_v1_4_0
  (registry key) or PLToolsPPTAddin_v1_4_0.ppam (file): exactly three
  number groups joined by '_'. A copy such as PLToolsPPTAddin_v1_4_0_backup
  or PLToolsPPTAddin_v1_4_0_20261122 is left alone. }
function IsVersionedName(const Name, Ext: String): Boolean;
var
  Prefix, Rest: String;
  I, Groups: Integer;
begin
  Result := False;
  Prefix := 'pltoolspptaddin_v';
  Rest := Lowercase(Name);
  if Pos(Prefix, Rest) <> 1 then
    Exit;
  Rest := Copy(Rest, Length(Prefix) + 1, MaxInt);
  if Ext <> '' then
  begin
    if (Length(Rest) <= Length(Ext)) or (Copy(Rest, Length(Rest) - Length(Ext) + 1, MaxInt) <> Ext) then
      Exit;
    Rest := Copy(Rest, 1, Length(Rest) - Length(Ext));
  end;
  { Digits only, with exactly two single '_' separators between groups. }
  Groups := 1;
  for I := 1 to Length(Rest) do
    if Rest[I] = '_' then
    begin
      if (I = 1) or (I = Length(Rest)) or (Rest[I - 1] = '_') then
        Exit;
      Groups := Groups + 1;
    end
    else if (Rest[I] < '0') or (Rest[I] > '9') then
      Exit;
  Result := (Rest <> '') and (Groups = 3);
end;

{ The new add-in is in place: the installed file has exactly the bytes this
  installer carries, and its registration points at it with AutoLoad = 1. A
  copy or registry error the user chose to ignore must not lead to removing
  the old version. }
function NewAddinIsInstalled(): Boolean;
var
  RegPath: String;
  AutoLoad: Cardinal;
begin
  Result := FileExists(ExpandConstant('{app}\{#MyAddinFile}')) and
    (CompareText(GetSHA256OfFile(ExpandConstant('{app}\{#MyAddinFile}')), '{#MyAddinSha256}') = 0) and
    RegQueryStringValue(HKCU, '{#PptAddinsKey}\{#MyAddinKey}', 'Path', RegPath) and
    (CompareText(RegPath, ExpandConstant('{app}\{#MyAddinFile}')) = 0) and
    RegQueryDWordValue(HKCU, '{#PptAddinsKey}\{#MyAddinKey}', 'AutoLoad', AutoLoad) and
    (AutoLoad = 1);
end;

{ Other versions of this add-in were installed as versioned files
  (PLToolsPPTAddin_v1_4_0.ppam ...) under versioned registrations, and 1.5.0
  as PLToolsPPTAddin.ppam under PLToolsPPTAddin. Both are
  removed only after the new file and registration are confirmed in place, so
  a failed upgrade leaves the old version working. Registrations go first
  (that takes them off PowerPoint's Add-ins list), then the files. If the
  registrations cannot be listed or one cannot be removed, the files stay, so
  no registration is left pointing at a deleted file; a file that another
  remaining registration still points at is kept too.
  Since 1.5.3 the internal Excel installer runs this setup instead of copying
  a .ppam, so older App03 copies it placed are removed like any old version:
  two loaded copies would show two PL Tools ribbons. }
{ '|'-separated, lower-case Path values of every add-in registration left. }
function RegisteredAddinPaths(): String;
var
  Names: TArrayOfString;
  I: Integer;
  P: String;
begin
  Result := '|';
  if RegGetSubkeyNames(HKCU, '{#PptAddinsKey}', Names) then
    for I := 0 to GetArrayLength(Names) - 1 do
      if RegQueryStringValue(HKCU, '{#PptAddinsKey}\' + Names[I], 'Path', P) then
        Result := Result + Lowercase(P) + '|';
end;

procedure DeleteOldAddinFile(const Path, StillUsed: String);
begin
  if not FileExists(Path) then
    Exit;
  if (Pos('|' + Lowercase(Path) + '|', StillUsed) > 0) or
     (Pos('|' + Lowercase(ExtractFileName(Path)) + '|', StillUsed) > 0) then
  begin
    Log('Kept old add-in file still registered elsewhere: ' + Path);
    Exit;
  end;
  if not DeleteFile(Path) then
    Log('Could not delete old add-in file: ' + Path);
end;

procedure CleanUpOtherPLToolsAddins();
var
  Names: TArrayOfString;
  I: Integer;
  N, Dir: String;
  FindRec: TFindRec;
  KeysCleared: Boolean;
  StillUsed: String;
begin
  if not NewAddinIsInstalled() then
  begin
    Log('New add-in file or registration missing; older versions are kept.');
    Exit;
  end;

  KeysCleared := RegGetSubkeyNames(HKCU, '{#PptAddinsKey}', Names);
  if KeysCleared then
    for I := 0 to GetArrayLength(Names) - 1 do
    begin
      N := Names[I];
      if CompareText(N, '{#MyAddinKey}') = 0 then
        Continue;
      if IsVersionedName(N, '') or (CompareText(N, '{#LegacyFixedKey}') = 0) or
         (Pos('app03', Lowercase(N)) = 1) then
      begin
        if not RegDeleteKeyIncludingSubkeys(HKCU, '{#PptAddinsKey}\' + N) then
        begin
          Log('Could not remove old add-in registration: ' + N);
          KeysCleared := False;
        end;
      end;
    end;

  if not KeysCleared then
  begin
    Log('Old add-in registrations not fully removed; old files are kept.');
    Exit;
  end;

  StillUsed := RegisteredAddinPaths();
  Dir := ExpandConstant('{app}');
  DeleteOldAddinFile(Dir + '\{#LegacyFixedKey}.ppam', StillUsed);
  if FindFirst(Dir + '\PLToolsPPTAddin_v*.ppam', FindRec) then
  try
    repeat
      if (FindRec.Attributes and FILE_ATTRIBUTE_DIRECTORY = 0) and IsVersionedName(FindRec.Name, '.ppam') and
         (CompareText(FindRec.Name, '{#MyAddinFile}') <> 0) then
        DeleteOldAddinFile(Dir + '\' + FindRec.Name, StillUsed);
    until not FindNext(FindRec);
  finally
    FindClose(FindRec);
  end;
  { Every other App03 add-in file (Excel-installer copies, older setups). }
  if FindFirst(Dir + '\App03*.ppam', FindRec) then
  try
    repeat
      if (FindRec.Attributes and FILE_ATTRIBUTE_DIRECTORY = 0) and
         (CompareText(FindRec.Name, '{#MyAddinFile}') <> 0) then
        DeleteOldAddinFile(Dir + '\' + FindRec.Name, StillUsed);
    until not FindNext(FindRec);
  finally
    FindClose(FindRec);
  end;
end;

procedure CurStepChanged(CurStep: TSetupStep);
begin
  if CurStep = ssPostInstall then
    CleanUpOtherPLToolsAddins();
end;
