[CmdletBinding()]
param(
    [string]$Configuration = "Release",
    [int]$Revision = -1,
    [switch]$SkipBuild,
    [switch]$SkipInnoSetup
)

$ErrorActionPreference = "Stop"

function Resolve-MsBuildPath {
    $candidates = @(
        "C:\Program Files\Microsoft Visual Studio\18\Community\MSBuild\Current\Bin\MSBuild.exe",
        "C:\Program Files\Microsoft Visual Studio\18\Professional\MSBuild\Current\Bin\MSBuild.exe",
        "C:\Program Files\Microsoft Visual Studio\18\Enterprise\MSBuild\Current\Bin\MSBuild.exe",
        "C:\Program Files\Microsoft Visual Studio\2022\Community\MSBuild\Current\Bin\MSBuild.exe",
        "C:\Program Files\Microsoft Visual Studio\2022\Professional\MSBuild\Current\Bin\MSBuild.exe",
        "C:\Program Files\Microsoft Visual Studio\2022\Enterprise\MSBuild\Current\Bin\MSBuild.exe"
    )
    foreach ($candidate in $candidates) {
        if (Test-Path $candidate) {
            return $candidate
        }
    }

    $vswhere = "${env:ProgramFiles(x86)}\Microsoft Visual Studio\Installer\vswhere.exe"
    if (Test-Path $vswhere) {
        $found = & $vswhere -latest -requires Microsoft.Component.MSBuild -find "MSBuild\**\Bin\MSBuild.exe" | Select-Object -First 1
        if ($found -and (Test-Path $found)) {
            return $found
        }
    }

    $onPath = Get-Command "MSBuild.exe" -ErrorAction SilentlyContinue
    if ($onPath) {
        return $onPath.Source
    }

    throw "MSBuild.exe was not found. Install Visual Studio with Office/VSTO workload or MSBuild."
}

function Resolve-IsccPath {
    $candidates = @(
        (Join-Path $env:LOCALAPPDATA "Programs\Inno Setup 6\ISCC.exe"),
        "${env:ProgramFiles(x86)}\Inno Setup 6\ISCC.exe",
        "${env:ProgramFiles}\Inno Setup 6\ISCC.exe"
    )
    foreach ($candidate in $candidates) {
        if ($candidate -and (Test-Path $candidate)) {
            return $candidate
        }
    }

    $onPath = Get-Command "ISCC.exe" -ErrorAction SilentlyContinue
    if ($onPath) {
        return $onPath.Source
    }

    return $null
}

function Format-MsBuildDirArg([string]$PathValue) {
    $clean = $PathValue.TrimEnd('\')
    if ($PSVersionTable.PSVersion.Major -lt 7) {
        return "$clean\\"
    }
    return "$clean\"
}

function Invoke-MsBuildChecked([string]$MsBuildExe, [string[]]$Arguments, [string]$StepName) {
    Write-Host "==> $StepName" -ForegroundColor Cyan
    & $MsBuildExe @Arguments
    if ($LASTEXITCODE -ne 0) {
        throw "$StepName failed with exit code $LASTEXITCODE."
    }
}

function Assert-ClickOncePayload([string]$PublishRoot, [string]$AddinName, [string]$VersionUnderscored) {
    $appFolder = Join-Path $PublishRoot "Application Files\${AddinName}_${VersionUnderscored}"
    $requiredPaths = @(
        (Join-Path $PublishRoot "setup.exe"),
        (Join-Path $PublishRoot "${AddinName}.vsto"),
        (Join-Path $appFolder "${AddinName}.dll.manifest"),
        (Join-Path $appFolder "${AddinName}.dll.deploy"),
        (Join-Path $appFolder "${AddinName}.vsto"),
        (Join-Path $appFolder "AiOffice.UI\taskpane.html.deploy"),
        (Join-Path $appFolder "System.Security.Cryptography.ProtectedData.dll.deploy"),
        (Join-Path $appFolder "AiOffice.UI\vstoBridge.js.deploy"),
        (Join-Path $appFolder "AiOffice.UI\smartTemplate.js.deploy"),
        (Join-Path $appFolder "AiOffice.UI\wordReview.js.deploy"),
        (Join-Path $appFolder "AiOffice.UI\teacher\index.html.deploy"),
        (Join-Path $appFolder "runtimes\win-x86\native\e_sqlite3.dll.deploy"),
        (Join-Path $appFolder "runtimes\win-x64\native\e_sqlite3.dll.deploy"),
        (Join-Path $appFolder "runtimes\win-x86\native\WebView2Loader.dll.deploy"),
        (Join-Path $appFolder "runtimes\win-x64\native\WebView2Loader.dll.deploy")
    )

    if ($AddinName -eq "AiOffice.WordAddin") {
        $requiredPaths += Join-Path $appFolder "System.IO.Packaging.dll.deploy"
        $requiredPaths += Join-Path $appFolder "AiOffice.WordAddin.dll.config.deploy"
    }
    $missing = @()
    foreach ($req in $requiredPaths) {
        if (-not (Test-Path $req)) {
            $missing += $req
        }
    }

    $uiFiles = Get-ChildItem (Join-Path $appFolder "AiOffice.UI") -Recurse -File -ErrorAction SilentlyContinue
    if (-not $uiFiles -or $uiFiles.Count -lt 10) {
        $missing += (Join-Path $appFolder "AiOffice.UI\* (expected >= 10 UI files)")
    }

    if ($missing.Count -gt 0) {
        throw "ClickOnce verification failed for $AddinName. Missing artifacts:`n - $($missing -join "`n - ")"
    }

    Write-Host "    Verified $AddinName ClickOnce payload ($($uiFiles.Count) UI files + native sqlite/WebView2Loader)." -ForegroundColor Green
}

function New-PublishOfficeTargets([string]$MsBuildExe) {
    $root = (Get-Item -LiteralPath $MsBuildExe).Directory
    while ($root -and $root.Name -ne "MSBuild") { $root = $root.Parent }
    if (!$root) { throw "Cannot find the Visual Studio MSBuild directory." }

    $ideTargets = Join-Path $root.FullName "Microsoft\VisualStudio"
    $officeTargets = Get-ChildItem -LiteralPath $ideTargets -Directory |
        Where-Object { $_.Name -match '^v\d+\.\d+$' } |
        Sort-Object { [version]$_.Name.Substring(1) } -Descending |
        ForEach-Object { Join-Path $_.FullName "OfficeTools\Microsoft.VisualStudio.Tools.Office.targets" } |
        Where-Object { Test-Path -LiteralPath $_ } |
        Select-Object -First 1
    if (!$officeTargets) { throw "The Visual Studio Office publish targets were not found." }

    $scratch = New-Item -ItemType Directory -Path (Join-Path ([IO.Path]::GetTempPath()) ("aioffice-publish-" + [Guid]::NewGuid().ToString("N")))
    $destination = New-Item -ItemType Directory -Path (Join-Path $scratch.FullName "OfficeTools")
    $xml = [xml](Get-Content -Raw -LiteralPath $officeTargets)
    $ns = [Xml.XmlNamespaceManager]::new($xml.NameTable)
    $ns.AddNamespace("msb", "http://schemas.microsoft.com/developer/msbuild/2003")
    # The signing identity is already provisioned. Publish without installing or trusting the Add-in.
    foreach ($task in @("ManageCertificateStore", "SetInclusionListEntry", "SetOffice2007AddInRegistration")) {
        foreach ($node in $xml.SelectNodes("//msb:Target/msb:$task", $ns)) { [void]$node.ParentNode.RemoveChild($node) }
    }
    $xml.Save((Join-Path $destination.FullName "Microsoft.VisualStudio.Tools.Office.targets"))
    Get-ChildItem -LiteralPath (Split-Path -Parent $officeTargets) -Filter "*.dll" -File |
        Copy-Item -Destination $destination.FullName
    return $scratch.FullName
}

$repoRoot = Split-Path -Parent $PSScriptRoot
$solutionPath = Join-Path $repoRoot "AiOfficeVstoAddin.sln"
$wordProj = Join-Path $repoRoot "src\AiOffice.WordAddin\AiOffice.WordAddin.csproj"
$excelProj = Join-Path $repoRoot "src\AiOffice.ExcelAddin\AiOffice.ExcelAddin.csproj"
$pfxPath = Join-Path $repoRoot "src\AiOffice.WordAddin\AiOffice.WordAddin_TemporaryKey.pfx"
$issPath = Join-Path $repoRoot "packaging\GeminiOfficeSuite.iss"

$revFile = Join-Path $repoRoot "packaging\.installer_revision"
if ($Revision -lt 0) {
    $prevRev = 0
    if (Test-Path $revFile) {
        [void][int]::TryParse((Get-Content $revFile -Raw).Trim(), [ref]$prevRev)
    }
    $Revision = ($prevRev + 1)
    if ($Revision -gt 65000 -or $Revision -lt 1) {
        $Revision = 1
    }
    Set-Content -Path $revFile -Value $Revision.ToString() -Encoding Ascii
}

$appVersion = "1.0.0.$Revision"
$versionUnderscored = "1_0_0_$Revision"
$distInstallerDir = Join-Path $repoRoot "dist\installer-$appVersion"
if (Test-Path -LiteralPath $distInstallerDir) {
    throw "Versioned installer folder already exists: $distInstallerDir"
}
$wordPublishDir = Join-Path $distInstallerDir "Word"
$excelPublishDir = Join-Path $distInstallerDir "Excel"
$wordPublishArg = Format-MsBuildDirArg $wordPublishDir
$excelPublishArg = Format-MsBuildDirArg $excelPublishDir
$msbuild = Resolve-MsBuildPath
$publishOfficeTargets = New-PublishOfficeTargets $msbuild

Write-Host "Using MSBuild: $msbuild" -ForegroundColor Gray
Write-Host "Version: $appVersion | Configuration: $Configuration" -ForegroundColor Gray

try {
if (-not $SkipBuild) {
    Invoke-MsBuildChecked -MsBuildExe $msbuild -StepName "Build Solution ($Configuration)" -Arguments @(
        $solutionPath,
        "/t:Restore,Build",
        "/p:VSToolsPath=$publishOfficeTargets",
        "/p:ApplicationRevision=$Revision",
        "/p:Configuration=$Configuration",
        "/m",
        "/v:m"
    )
}

foreach ($dir in @($wordPublishDir, $excelPublishDir)) {
    New-Item -ItemType Directory -Path $dir -ErrorAction Stop | Out-Null
}

Invoke-MsBuildChecked -MsBuildExe $msbuild -StepName "Publish AiOffice.WordAddin" -Arguments @(
    $wordProj,
    "/t:Publish",
    "/p:VSToolsPath=$publishOfficeTargets",
    "/p:Configuration=$Configuration",
    "/p:PublishDir=$wordPublishArg",
    "/p:PublishUrl=$wordPublishArg",
    "/p:IsWebBootstrapper=false",
    "/p:ApplicationRevision=$Revision",
    "/p:ApplicationVersion=$appVersion",
    "/v:m"
)

Invoke-MsBuildChecked -MsBuildExe $msbuild -StepName "Publish AiOffice.ExcelAddin" -Arguments @(
    $excelProj,
    "/t:Publish",
    "/p:VSToolsPath=$publishOfficeTargets",
    "/p:Configuration=$Configuration",
    "/p:PublishDir=$excelPublishArg",
    "/p:PublishUrl=$excelPublishArg",
    "/p:IsWebBootstrapper=false",
    "/p:ApplicationRevision=$Revision",
    "/p:ApplicationVersion=$appVersion",
    "/v:m"
)

} finally {
    $resolvedTargets = (Resolve-Path -LiteralPath $publishOfficeTargets).ProviderPath
    $expectedTemp = (Resolve-Path -LiteralPath ([IO.Path]::GetTempPath())).ProviderPath.TrimEnd('\')
    if ((Split-Path -Parent $resolvedTargets) -eq $expectedTemp -and
        (Split-Path -Leaf $resolvedTargets) -match '^aioffice-publish-[0-9a-f]{32}$') {
        Remove-Item -LiteralPath $resolvedTargets -Recurse -Force
    }
}

Assert-ClickOncePayload -PublishRoot $wordPublishDir -AddinName "AiOffice.WordAddin" -VersionUnderscored $versionUnderscored
Assert-ClickOncePayload -PublishRoot $excelPublishDir -AddinName "AiOffice.ExcelAddin" -VersionUnderscored $versionUnderscored

# Export public certificate for self-signed ClickOnce trust
if (-not (Test-Path $pfxPath)) {
    throw "Signing PFX not found at $pfxPath"
}
$cerOutPath = Join-Path $distInstallerDir "AiOfficeVstoDev.cer"
$cert = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2($pfxPath)
[System.IO.File]::WriteAllBytes($cerOutPath, $cert.Export([System.Security.Cryptography.X509Certificates.X509ContentType]::Cert))
Write-Host "==> Exported signing certificate: $cerOutPath (Thumbprint: $($cert.Thumbprint))" -ForegroundColor Cyan

# Write fallback batch helpers for IT/admin deployment
$installBatPath = Join-Path $distInstallerDir "install_all.bat"
$installBat = @'
@echo off
setlocal
set "HERE=%~dp0"

echo [1/3] Importing development signing certificate...
certutil -user -addstore Root "%HERE%AiOfficeVstoDev.cer" >nul
certutil -user -addstore TrustedPublisher "%HERE%AiOfficeVstoDev.cer" >nul
net session >nul 2>&1
if %errorlevel%==0 (
  certutil -addstore Root "%HERE%AiOfficeVstoDev.cer" >nul
  certutil -addstore TrustedPublisher "%HERE%AiOfficeVstoDev.cer" >nul
)

set "VSTO=%ProgramFiles(x86)%\Common Files\Microsoft Shared\VSTO\10.0\VSTOInstaller.exe"
if not exist "%VSTO%" set "VSTO=%ProgramFiles%\Common Files\Microsoft Shared\VSTO\10.0\VSTOInstaller.exe"

echo [2/3] Installing Word Add-in...
if exist "%VSTO%" (
  "%VSTO%" /U "%HERE%Word\AiOffice.WordAddin.vsto" /S >nul 2>&1
  reg delete "HKCU\Software\Microsoft\Office\Word\Addins\AiOffice.WordAddin" /f >nul 2>&1
  "%VSTO%" /I "%HERE%Word\AiOffice.WordAddin.vsto" /S
) else (
  "%HERE%Word\setup.exe"
)

echo [3/3] Installing Excel Add-in...
if exist "%VSTO%" (
  "%VSTO%" /U "%HERE%Excel\AiOffice.ExcelAddin.vsto" /S >nul 2>&1
  reg delete "HKCU\Software\Microsoft\Office\Excel\Addins\AiOffice.ExcelAddin" /f >nul 2>&1
  "%VSTO%" /I "%HERE%Excel\AiOffice.ExcelAddin.vsto" /S
) else (
  "%HERE%Excel\setup.exe"
)

echo Done. Please restart Microsoft Word and Excel.
endlocal
'@
Set-Content -Path $installBatPath -Value $installBat -Encoding Ascii

$uninstallBatPath = Join-Path $distInstallerDir "uninstall_all.bat"
$uninstallBat = @'
@echo off
setlocal
set "HERE=%~dp0"
set "VSTO=%ProgramFiles(x86)%\Common Files\Microsoft Shared\VSTO\10.0\VSTOInstaller.exe"
if not exist "%VSTO%" set "VSTO=%ProgramFiles%\Common Files\Microsoft Shared\VSTO\10.0\VSTOInstaller.exe"

if not exist "%VSTO%" (
  echo VSTOInstaller.exe not found. Uninstall from Windows Settings - Apps if installed.
  exit /b 1
)

echo Uninstalling Word Add-in...
"%VSTO%" /U "%HERE%Word\AiOffice.WordAddin.vsto" /S
reg delete "HKCU\Software\Microsoft\Office\Word\Addins\AiOffice.WordAddin" /f >nul 2>&1
echo Uninstalling Excel Add-in...
"%VSTO%" /U "%HERE%Excel\AiOffice.ExcelAddin.vsto" /S
reg delete "HKCU\Software\Microsoft\Office\Excel\Addins\AiOffice.ExcelAddin" /f >nul 2>&1
echo Done.
endlocal
'@
Set-Content -Path $uninstallBatPath -Value $uninstallBat -Encoding Ascii

if (-not $SkipInnoSetup) {
    $iscc = Resolve-IsccPath
    if ($iscc) {
        Write-Host "==> Compiling Inno Setup 1-Click Installer via $iscc" -ForegroundColor Cyan
        & $iscc "/DAppVersion=$appVersion" "/DSourceInstallerDir=$distInstallerDir" "/DOutputDir=$distInstallerDir" $issPath
        if ($LASTEXITCODE -ne 0) {
            throw "ISCC.exe failed with exit code $LASTEXITCODE."
        }
        $setupExeOut = Join-Path $distInstallerDir "GeminiOfficeSuite_Setup.exe"
        if (-not (Test-Path $setupExeOut)) {
            throw "Expected Inno Setup output was not created: $setupExeOut"
        }
        Write-Host "==> Built 1-click installer: $setupExeOut" -ForegroundColor Green
    } else {
        Write-Warning "ISCC.exe (Inno Setup 6) not found. ClickOnce Word/Excel packages were generated in $distInstallerDir."
    }
}

Write-Host ""
Write-Host "Packaging completed successfully." -ForegroundColor Green
Write-Host "Output folder: $distInstallerDir" -ForegroundColor Green
