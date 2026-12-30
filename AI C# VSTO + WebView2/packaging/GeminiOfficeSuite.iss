; Inno Setup 6 Script for Gemini Office Suite (Word & Excel VSTO Add-ins)
; Compiled automatically by scripts\package_vsto_installer.ps1 via ISCC.exe

#ifndef AppVersion
  #define AppVersion "1.0.0.0"
#endif

#ifndef SourceInstallerDir
  #define SourceInstallerDir "..\dist\installer"
#endif

#ifndef OutputDir
  #define OutputDir "..\dist\installer"
#endif

[Setup]
AppId={{7D9B4C61-8F2E-4A31-9B15-5E2C3A8F1D01}
AppName=Gemini Office Suite
AppVersion={#AppVersion}
VersionInfoVersion={#AppVersion}
VersionInfoProductVersion={#AppVersion}
AppVerName=Gemini Office Suite {#AppVersion}
AppPublisher=Gemini Office Suite
AppSupportURL=https://ai.google.dev/
DefaultDirName={autopf}\Gemini Office Suite
DefaultGroupName=Gemini Office Suite
DisableProgramGroupPage=yes
UninstallDisplayName=Gemini Office Suite (Word & Excel VSTO)
OutputDir={#OutputDir}
OutputBaseFilename=GeminiOfficeSuite_Setup
Compression=lzma2/ultra64
SolidCompression=yes
WizardStyle=modern
PrivilegesRequired=admin
PrivilegesRequiredOverridesAllowed=commandline
ArchitecturesAllowed=x86compatible x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
MinVersion=10.0
CloseApplications=no

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Types]
Name: "full"; Description: "Full installation (Word + Excel Add-ins)"
Name: "custom"; Description: "Custom installation"; Flags: iscustom

[Components]
Name: "word"; Description: "Gemini Add-in for Microsoft Word (AiOffice.WordAddin)"; Types: full custom; Flags: checkablealone
Name: "excel"; Description: "Gemini Add-in for Microsoft Excel (AiOffice.ExcelAddin)"; Types: full custom; Flags: checkablealone

[Tasks]
Name: "trustcert"; Description: "Install self-signed signing certificate (AiOfficeVstoDev.cer) into Trusted Root and Trusted Publishers"; Flags: checkedonce

[Files]
Source: "{#SourceInstallerDir}\Word\*"; DestDir: "{app}\Word"; Components: word; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "{#SourceInstallerDir}\Excel\*"; DestDir: "{app}\Excel"; Components: excel; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "{#SourceInstallerDir}\AiOfficeVstoDev.cer"; DestDir: "{app}"; Flags: ignoreversion
Source: "{#SourceInstallerDir}\install_all.bat"; DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist
Source: "{#SourceInstallerDir}\uninstall_all.bat"; DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist

[Icons]
Name: "{group}\Uninstall Gemini Office Suite"; Filename: "{uninstallexe}"

[Code]
function PrepareToInstall(var NeedsRestart: Boolean): String;
var
  Locator, Services, Processes: Variant;
begin
  Result := '';
  try
    Locator := CreateOleObject('WbemScripting.SWbemLocator');
    Services := Locator.ConnectServer('.', 'root\cimv2');
    Processes := Services.ExecQuery('SELECT ProcessId FROM Win32_Process WHERE Name = ''WINWORD.EXE'' OR Name = ''EXCEL.EXE''');
    if Processes.Count > 0 then
      Result := 'Save your work and close Word and Excel before installing this internal build.';
  except
    Result := 'Setup could not verify that Word and Excel are closed. Check Windows Management Instrumentation and retry.';
  end;
end;

function HasDotNet48(): Boolean;
var
  ReleaseVal: Cardinal;
begin
  Result := False;
  if RegQueryDWordValue(HKLM, 'SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full', 'Release', ReleaseVal) then
  begin
    Result := ReleaseVal >= 528040;
  end;
end;

function HasVstor2010(): Boolean;
var
  VerStr: String;
  Clr40Val: Cardinal;
begin
  Result := False;
  if RegQueryStringValue(HKLM32, 'SOFTWARE\Microsoft\VSTO Runtime Setup\v4R', 'Version', VerStr) and (VerStr <> '') then
    Result := True
  else if RegQueryDWordValue(HKLM32, 'SOFTWARE\Microsoft\VSTO Runtime Setup\v4R', 'VSTORFeature_CLR40', Clr40Val) and (Clr40Val = 1) then
    Result := True
  else if RegQueryStringValue(HKLM32, 'SOFTWARE\Microsoft\VSTO Runtime Setup\v4', 'Version', VerStr) and (VerStr <> '') then
    Result := True
  else if IsWin64 then
  begin
    if RegQueryStringValue(HKLM64, 'SOFTWARE\Microsoft\VSTO Runtime Setup\v4R', 'Version', VerStr) and (VerStr <> '') then
      Result := True
    else if RegQueryStringValue(HKLM64, 'SOFTWARE\Microsoft\VSTO Runtime Setup\v4', 'Version', VerStr) and (VerStr <> '') then
      Result := True;
  end;
end;

function HasWebView2(): Boolean;
var
  PvStr: String;
begin
  Result := False;
  if RegQueryStringValue(HKLM32, 'SOFTWARE\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}', 'pv', PvStr) and (PvStr <> '') then
    Result := True
  else if IsWin64 and RegQueryStringValue(HKLM64, 'SOFTWARE\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}', 'pv', PvStr) and (PvStr <> '') then
    Result := True
  else if RegQueryStringValue(HKCU, 'SOFTWARE\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}', 'pv', PvStr) and (PvStr <> '') then
    Result := True;
end;

function FindVstoInstallerPath(): String;
var
  Candidate: String;
begin
  Result := '';
  Candidate := ExpandConstant('{commonpf32}\Common Files\Microsoft Shared\VSTO\10.0\VSTOInstaller.exe');
  if FileExists(Candidate) then
  begin
    Result := Candidate;
    Exit;
  end;

  if IsWin64 then
  begin
    Candidate := ExpandConstant('{commonpf64}\Common Files\Microsoft Shared\VSTO\10.0\VSTOInstaller.exe');
    if FileExists(Candidate) then
    begin
      Result := Candidate;
      Exit;
    end;
  end;
end;

function BoolStatusText(Ok: Boolean): String;
begin
  if Ok then
    Result := 'OK'
  else
    Result := 'Missing (will run Microsoft bootstrapper)';
end;

function UpdateReadyMemo(Space, NewLine, MemoUserInfoInfo, MemoDirInfo, MemoTypeInfo, MemoComponentsInfo, MemoGroupInfo, MemoTasksInfo: String): String;
var
  S: String;
begin
  S := '';
  if MemoDirInfo <> '' then
    S := S + MemoDirInfo + NewLine + NewLine;
  if MemoComponentsInfo <> '' then
    S := S + MemoComponentsInfo + NewLine + NewLine;
  if MemoTasksInfo <> '' then
    S := S + MemoTasksInfo + NewLine + NewLine;

  S := S + 'Prerequisites Check:' + NewLine;
  S := S + Space + '.NET Framework 4.8+: ' + BoolStatusText(HasDotNet48()) + NewLine;
  S := S + Space + 'VSTO 2010 Runtime: ' + BoolStatusText(HasVstor2010()) + NewLine;
  S := S + Space + 'Edge WebView2 Runtime: ' + BoolStatusText(HasWebView2()) + NewLine + NewLine;
  S := S + 'Note: Please close Microsoft Word and Microsoft Excel before continuing.' + NewLine;
  Result := S;
end;

procedure InstallDevCertificate();
var
  CertPath: String;
  ResultCode: Integer;
begin
  CertPath := ExpandConstant('{app}\AiOfficeVstoDev.cer');
  if not FileExists(CertPath) then
    Exit;

  // Always trust in CurrentUser because Office/VSTO ClickOnce evaluates HKCU trust stores
  Exec('certutil.exe', '-user -addstore Root "' + CertPath + '"', '', SW_HIDE, ewWaitUntilTerminated, ResultCode);
  Exec('certutil.exe', '-user -addstore TrustedPublisher "' + CertPath + '"', '', SW_HIDE, ewWaitUntilTerminated, ResultCode);

  if IsAdmin then
  begin
    Exec('certutil.exe', '-addstore Root "' + CertPath + '"', '', SW_HIDE, ewWaitUntilTerminated, ResultCode);
    Exec('certutil.exe', '-addstore TrustedPublisher "' + CertPath + '"', '', SW_HIDE, ewWaitUntilTerminated, ResultCode);
  end;
end;

function IsOfficeRunning(): Boolean;
begin
  Result := (FindWindowByClassName('OpusApp') <> 0) or (FindWindowByClassName('XLMAIN') <> 0);
end;

function NextButtonClick(CurPageID: Integer): Boolean;
begin
  Result := True;
  if (CurPageID = wpReady) and (not WizardSilent) then
  begin
    while IsOfficeRunning() do
    begin
      if MsgBox('Microsoft Word or Microsoft Excel is currently running.' + #13#10 +
                'Please save your work and close all Word and Excel windows, then click Retry.',
                mbConfirmation, MB_RETRYCANCEL) = IDCANCEL then
      begin
        Result := False;
        Exit;
      end;
    end;
  end;
end;

procedure CleanStaleSolutionMetadata(const AddinName: String);
var
  Subkeys: TArrayOfString;
  I: Integer;
  FoundName: String;
  KeyPath: String;
begin
  if not RegGetSubkeyNames(HKCU, 'Software\Microsoft\VSTO\SolutionMetadata', Subkeys) then
    Exit;

  for I := 0 to GetArrayLength(Subkeys) - 1 do
  begin
    KeyPath := 'Software\Microsoft\VSTO\SolutionMetadata\' + Subkeys[I];
    if RegQueryStringValue(HKCU, KeyPath, 'addInName', FoundName) and SameText(FoundName, AddinName) then
      RegDeleteKeyIncludingSubkeys(HKCU, KeyPath);
  end;
end;

procedure ClearOfficeAddinRegistry(const OfficeApp, AddinName: String);
var
  SubKey: String;
begin
  SubKey := 'Software\Microsoft\Office\' + OfficeApp + '\Addins\' + AddinName;
  RegDeleteKeyIncludingSubkeys(HKCU, SubKey);
  RegDeleteKeyIncludingSubkeys(HKLM, SubKey);
  if IsWin64 then
    RegDeleteKeyIncludingSubkeys(HKLM32, SubKey);
  CleanStaleSolutionMetadata(AddinName);
end;

procedure UninstallSingleAddin(const VstoInstallerPath, VstoFilePath: String);
var
  ResultCode: Integer;
begin
  if (VstoInstallerPath <> '') and FileExists(VstoFilePath) then
    Exec(VstoInstallerPath, '/U "' + VstoFilePath + '" /S', '', SW_HIDE, ewWaitUntilTerminated, ResultCode);
end;

procedure UninstallFromClickOnceRegistry(const VstoInstallerPath, TargetVstoFileName: String);
var
  Subkeys: TArrayOfString;
  I: Integer;
  ResultCode: Integer;
  KeyPath: String;
  UrlUpdateInfo: String;
begin
  if VstoInstallerPath = '' then
    Exit;

  if not RegGetSubkeyNames(HKCU, 'Software\Microsoft\Windows\CurrentVersion\Uninstall', Subkeys) then
    Exit;

  for I := 0 to GetArrayLength(Subkeys) - 1 do
  begin
    KeyPath := 'Software\Microsoft\Windows\CurrentVersion\Uninstall\' + Subkeys[I];
    if RegQueryStringValue(HKCU, KeyPath, 'UrlUpdateInfo', UrlUpdateInfo) then
    begin
      if Pos(Lowercase(TargetVstoFileName), Lowercase(UrlUpdateInfo)) > 0 then
        Exec(VstoInstallerPath, '/U "' + UrlUpdateInfo + '" /S', '', SW_HIDE, ewWaitUntilTerminated, ResultCode);
    end;
  end;
end;

function VerifyAddinRegistration(const OfficeApp, AddinName: String): Boolean;
var
  SubKey: String;
  ManifestVal: String;
  LoadBehaviorVal: Cardinal;
begin
  Result := False;
  SubKey := 'Software\Microsoft\Office\' + OfficeApp + '\Addins\' + AddinName;
  if not RegQueryStringValue(HKCU, SubKey, 'Manifest', ManifestVal) then
    Exit;
  if (ManifestVal = '') or (Pos('|vstolocal', Lowercase(ManifestVal)) > 0) then
    Exit;

  if (not RegQueryDWordValue(HKCU, SubKey, 'LoadBehavior', LoadBehaviorVal)) or (LoadBehaviorVal <> 3) then
    RegWriteDWordValue(HKCU, SubKey, 'LoadBehavior', 3);

  Result := True;
end;

function RegisterSingleAddin(const VstoInstallerPath, OfficeApp, AddinName, TargetVstoFileName, VstoFilePath, SetupExePath: String; var ErrorMsg: String): Boolean;
var
  ResultCode: Integer;
begin
  Result := False;

  UninstallFromClickOnceRegistry(VstoInstallerPath, TargetVstoFileName);
  UninstallSingleAddin(VstoInstallerPath, VstoFilePath);
  ClearOfficeAddinRegistry(OfficeApp, AddinName);

  if (VstoInstallerPath <> '') and FileExists(VstoFilePath) then
  begin
    if Exec(VstoInstallerPath, '/I "' + VstoFilePath + '" /S', '', SW_HIDE, ewWaitUntilTerminated, ResultCode) and (ResultCode = 0) then
    begin
      if VerifyAddinRegistration(OfficeApp, AddinName) then
      begin
        Result := True;
        Exit;
      end;
    end;

  end;

  if FileExists(SetupExePath) then
  begin
    if Exec(SetupExePath, '', ExtractFileDir(SetupExePath), SW_SHOW, ewWaitUntilTerminated, ResultCode) and (ResultCode = 0) then
    begin
      if VerifyAddinRegistration(OfficeApp, AddinName) then
      begin
        Result := True;
        Exit;
      end;
    end;
    ErrorMsg := 'Failed to register ' + VstoFilePath + ' cleanly (exit code ' + IntToStr(ResultCode) + '). Ensure Word/Excel are closed and retry.';
  end
  else
    ErrorMsg := 'Missing VSTO manifest and setup.exe for ' + VstoFilePath;
end;

procedure CurStepChanged(CurStep: TSetupStep);
var
  VstoInstallerPath: String;
  PrereqsOk: Boolean;
  BootstrapSetup: String;
  ErrMsg: String;
  ResultCode: Integer;
begin
  if CurStep = ssInstall then
  begin
    VstoInstallerPath := FindVstoInstallerPath();
    if WizardIsComponentSelected('word') then
    begin
      UninstallFromClickOnceRegistry(VstoInstallerPath, 'AiOffice.WordAddin.vsto');
      UninstallSingleAddin(VstoInstallerPath, ExpandConstant('{app}\Word\AiOffice.WordAddin.vsto'));
      ClearOfficeAddinRegistry('Word', 'AiOffice.WordAddin');
    end;
    if WizardIsComponentSelected('excel') then
    begin
      UninstallFromClickOnceRegistry(VstoInstallerPath, 'AiOffice.ExcelAddin.vsto');
      UninstallSingleAddin(VstoInstallerPath, ExpandConstant('{app}\Excel\AiOffice.ExcelAddin.vsto'));
      ClearOfficeAddinRegistry('Excel', 'AiOffice.ExcelAddin');
    end;
    Exit;
  end;

  if CurStep <> ssPostInstall then
    Exit;

  if WizardIsTaskSelected('trustcert') then
    InstallDevCertificate();

  PrereqsOk := HasDotNet48() and HasVstor2010() and HasWebView2();
  VstoInstallerPath := FindVstoInstallerPath();

  if (not PrereqsOk) or (VstoInstallerPath = '') then
  begin
    BootstrapSetup := '';
    if WizardIsComponentSelected('word') and FileExists(ExpandConstant('{app}\Word\setup.exe')) then
      BootstrapSetup := ExpandConstant('{app}\Word\setup.exe')
    else if WizardIsComponentSelected('excel') and FileExists(ExpandConstant('{app}\Excel\setup.exe')) then
      BootstrapSetup := ExpandConstant('{app}\Excel\setup.exe');

    if BootstrapSetup <> '' then
    begin
      if not WizardSilent then
        MsgBox('One or more prerequisites (.NET 4.8, VSTO 2010 Runtime, WebView2 Runtime) are missing.' + #13#10 +
               'Microsoft ClickOnce Bootstrapper will now install missing components and register the Add-in.', mbInformation, MB_OK);
      Exec(BootstrapSetup, '', ExtractFileDir(BootstrapSetup), SW_SHOW, ewWaitUntilTerminated, ResultCode);
      VstoInstallerPath := FindVstoInstallerPath();

      if WizardIsComponentSelected('word') then
      begin
        if not RegisterSingleAddin(VstoInstallerPath, 'Word', 'AiOffice.WordAddin', 'AiOffice.WordAddin.vsto', ExpandConstant('{app}\Word\AiOffice.WordAddin.vsto'), ExpandConstant('{app}\Word\setup.exe'), ErrMsg) then
        begin
          if not WizardSilent then
            MsgBox(ErrMsg, mbError, MB_OK);
        end;
      end;

      if WizardIsComponentSelected('excel') then
      begin
        if not RegisterSingleAddin(VstoInstallerPath, 'Excel', 'AiOffice.ExcelAddin', 'AiOffice.ExcelAddin.vsto', ExpandConstant('{app}\Excel\AiOffice.ExcelAddin.vsto'), ExpandConstant('{app}\Excel\setup.exe'), ErrMsg) then
        begin
          if not WizardSilent then
            MsgBox(ErrMsg, mbError, MB_OK);
        end;
      end;
      Exit;
    end;
  end;

  if WizardIsComponentSelected('word') then
  begin
    if not RegisterSingleAddin(VstoInstallerPath, 'Word', 'AiOffice.WordAddin', 'AiOffice.WordAddin.vsto', ExpandConstant('{app}\Word\AiOffice.WordAddin.vsto'), ExpandConstant('{app}\Word\setup.exe'), ErrMsg) then
    begin
      if not WizardSilent then
        MsgBox(ErrMsg, mbError, MB_OK);
    end;
  end;

  if WizardIsComponentSelected('excel') then
  begin
    if not RegisterSingleAddin(VstoInstallerPath, 'Excel', 'AiOffice.ExcelAddin', 'AiOffice.ExcelAddin.vsto', ExpandConstant('{app}\Excel\AiOffice.ExcelAddin.vsto'), ExpandConstant('{app}\Excel\setup.exe'), ErrMsg) then
    begin
      if not WizardSilent then
        MsgBox(ErrMsg, mbError, MB_OK);
    end;
  end;
end;

procedure CurUninstallStepChanged(CurUninstallStep: TUninstallStep);
var
  VstoInstallerPath: String;
begin
  if CurUninstallStep = usUninstall then
  begin
    VstoInstallerPath := FindVstoInstallerPath();
    UninstallFromClickOnceRegistry(VstoInstallerPath, 'AiOffice.WordAddin.vsto');
    UninstallSingleAddin(VstoInstallerPath, ExpandConstant('{app}\Word\AiOffice.WordAddin.vsto'));
    ClearOfficeAddinRegistry('Word', 'AiOffice.WordAddin');

    UninstallFromClickOnceRegistry(VstoInstallerPath, 'AiOffice.ExcelAddin.vsto');
    UninstallSingleAddin(VstoInstallerPath, ExpandConstant('{app}\Excel\AiOffice.ExcelAddin.vsto'));
    ClearOfficeAddinRegistry('Excel', 'AiOffice.ExcelAddin');
  end;
end;
