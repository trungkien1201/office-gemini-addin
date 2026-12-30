[CmdletBinding()]
param([int]$Minutes = 30, [string]$SavedFixtureMappings, [switch]$WordReview, [int]$Revision = 35)

$ErrorActionPreference = 'Stop'
$workspace = (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '..')).ProviderPath
$root = New-Item -ItemType Directory -Path (Join-Path ([IO.Path]::GetTempPath()) ('aioffice-smart-docked-' + [guid]::NewGuid().ToString('N')))
$records = @()
$vs = 'C:/Program Files/Microsoft Visual Studio/18/Community/MSBuild'
$officeTools = Join-Path $vs 'Microsoft/VisualStudio/v18.0/OfficeTools'
$ildasm = Join-Path ${env:ProgramFiles(x86)} 'Microsoft SDKs/Windows/v10.0A/bin/NETFX 4.8 Tools/ildasm.exe'
$environment = @{
    OFFICE_GEMINI_CONFIG_DIR = (Join-Path $root.FullName 'Config')
    OFFICE_GEMINI_TEACHER_DIR = (Join-Path $root.FullName 'Teacher')
    WEBVIEW2_USER_DATA_FOLDER = (Join-Path $root.FullName 'Browser')
}
$meter = $null
function Assert-ReleaseAssembly([string]$release, [string]$fixture, [string]$workDir) {
    $fixtureHash = (Get-FileHash -LiteralPath $fixture).Hash
    if ($fixtureHash -ne (Get-FileHash -LiteralPath $release).Hash) {
        $ilHash = foreach ($name in @($release, $fixture)) {
            $il = Join-Path $workDir ([guid]::NewGuid().ToString('N') + '.il')
            & $ildasm $name /TEXT /UTF8 /NOBAR "/OUT=$il" | Out-Null
            if ($LASTEXITCODE -ne 0 -or !(Test-Path -LiteralPath $il)) { throw "Could not inspect $name" }
            $lines = Get-Content -LiteralPath $il | Where-Object { $_ -notmatch '^// (MVID|Image base|WARNING: Created Win32 resource file)' }
            $resource = [IO.Path]::ChangeExtension($il, '.res')
            [IO.File]::WriteAllLines($il, [string[]]$lines)
            (Get-FileHash -LiteralPath $il).Hash + $(if (Test-Path -LiteralPath $resource) { (Get-FileHash -LiteralPath $resource).Hash })
        }
        if ($ilHash[0] -ne $ilHash[1]) { throw "Release IL or native resource mismatch: $fixture" }
    }
    Write-Host "Verified Release IL/resources: $([IO.Path]::GetFileName($fixture)); fixture SHA256=$fixtureHash"
}

try {
    $fixtureArgs = @($root.FullName)
    if ($WordReview) { $fixtureArgs += '--review' }
    & python (Join-Path $PSScriptRoot 'Create-SmartTemplateFixture.py') @fixtureArgs
    if ($LASTEXITCODE) { throw 'Fixture creation failed.' }
    $null = New-Item -ItemType Directory -Path $environment.OFFICE_GEMINI_CONFIG_DIR
    if ($SavedFixtureMappings) {
        $saved = Get-Item -LiteralPath $SavedFixtureMappings
        if ($saved.Name -ne 'smart_template_mappings.json' -or $saved.Directory.Name -ne 'Config' -or
            $saved.Directory.Parent.Name -notmatch '^aioffice-smart-docked-[0-9a-f]{32}$' -or
            $saved.Directory.Parent.Parent.FullName -ne [IO.Path]::GetTempPath().TrimEnd('\')) {
            throw 'Specify a saved mapping from an earlier synthetic docked fixture.'
        }
        Copy-Item -LiteralPath $saved.FullName -Destination $environment.OFFICE_GEMINI_CONFIG_DIR
    }
    $meterCode = @'
from http.server import BaseHTTPRequestHandler, HTTPServer
import pathlib, sys
from urllib.parse import urlsplit
r = pathlib.Path(sys.argv[1])
class Probe(BaseHTTPRequestHandler):
    def do_GET(self):
        self.send_response(200); self.end_headers()
        self.wfile.write(b'{"data":[]}')
    def do_POST(self):
        with (r / "AI-requests.log").open("a") as f: f.write(urlsplit(self.path).path + "\n")
        self.send_response(503); self.end_headers()
    def log_message(self,*args): pass
s = HTTPServer(("127.0.0.1",0), Probe)
(r / "meter-port").write_text(str(s.server_port))
while not (r / "restore").exists():
    s.timeout = 1
    s.handle_request()
'@
    $meterPath = Join-Path $root.FullName 'Meter.py'
    [IO.File]::WriteAllText($meterPath, $meterCode)
    $meter = Start-Process -FilePath (Get-Command python).Source -ArgumentList @($meterPath, $root.FullName) -PassThru -WindowStyle Hidden
    $portFile = Join-Path $root.FullName 'meter-port'
    for ($i=0; $i -lt 50 -and !(Test-Path -LiteralPath $portFile); $i++) { Start-Sleep -Milliseconds 100 }
    $port = (Get-Content -Raw -LiteralPath $portFile).Trim()
    @{provider='9router'; apiKey='synthetic-test'; routerModel='fixture'; routerBaseUrl="http://127.0.0.1:$port/v1"; theme='dark'; optimizeAgentTools=$true} |
        ConvertTo-Json | Set-Content -LiteralPath (Join-Path $environment.OFFICE_GEMINI_CONFIG_DIR 'shared_ai_config.json') -Encoding utf8

    $officeApps = if ($WordReview) { @('Word') } else { @('Excel','Word') }
    foreach ($app in $officeApps) {
        $originalName = "AiOffice.$($app)Addin"
        $identity = "$originalName.SmartDockedSmoke"
        $parent = "HKCU:\Software\Microsoft\Office\$app\Addins"
        $originalKey = Join-Path $parent $originalName
        $testKey = Join-Path $parent $identity
        $current = Get-ItemProperty -LiteralPath $originalKey
        if ((Test-Path -LiteralPath $testKey) -or $current.Manifest -ne "file:///C:/Program Files/Gemini Office Suite/$app/$originalName.vsto") {
            throw "Unexpected $app registration."
        }
        $out = New-Item -ItemType Directory -Path (Join-Path $root.FullName $app)
        $targets = New-Item -ItemType Directory -Path (Join-Path $out.FullName 'OfficeTools')
        $binaries = New-Item -ItemType Directory -Path (Join-Path $out.FullName 'Release')
        $xml = [xml](Get-Content -Raw -LiteralPath (Join-Path $officeTools 'Microsoft.VisualStudio.Tools.Office.targets'))
        $ns = [Xml.XmlNamespaceManager]::new($xml.NameTable)
        $ns.AddNamespace('msb','http://schemas.microsoft.com/developer/msbuild/2003')
        foreach ($tag in @('ManageCertificateStore','SetInclusionListEntry','SetOffice2007AddInRegistration')) {
            foreach ($node in $xml.SelectNodes("//msb:Target/msb:$tag",$ns)) { [void]$node.ParentNode.RemoveChild($node) }
        }
        $xml.SelectSingleNode('//msb:GenerateOfficeAddInManifest',$ns).SetAttribute('KeyName',$identity)
        $xml.SelectSingleNode('//msb:GenerateApplicationManifest',$ns).SetAttribute('AssemblyName',($identity+'.dll'))
        $xml.SelectSingleNode('//msb:GenerateDeploymentManifest',$ns).SetAttribute('AssemblyName',($identity+'.vsto'))
        $xml.Save((Join-Path $targets.FullName 'Microsoft.VisualStudio.Tools.Office.targets'))
        Get-ChildItem -LiteralPath $officeTools -Filter '*.dll' -File | Copy-Item -Destination $targets.FullName
        $project = Join-Path $workspace ("src/$originalName/$originalName.csproj")
        & (Join-Path $vs 'Current/Bin/MSBuild.exe') $project /t:Build /p:Configuration=Release "/p:ApplicationRevision=$Revision" "/p:VSToolsPath=$($out.FullName)" "/p:OutDir=$($binaries.FullName)/" /v:minimal /nologo
        if ($LASTEXITCODE) { throw "$app Release development build failed." }
        $signed = [xml](Get-Content -Raw -LiteralPath (Join-Path $binaries.FullName "$originalName.dll.manifest"))
        $certificate = [Security.Cryptography.X509Certificates.X509Certificate2]::new([Convert]::FromBase64String(
            $signed.SelectSingleNode('//*[local-name()="X509Certificate"]').InnerText))
        foreach ($store in @('Root','TrustedPublisher')) {
            if (!(Test-Path -LiteralPath "Cert:\CurrentUser\$store\$($certificate.Thumbprint)") -and
                !(Test-Path -LiteralPath "Cert:\LocalMachine\$store\$($certificate.Thumbprint)")) {
                throw "$app development certificate is not already trusted."
            }
        }
        $manifest = ([uri](Join-Path $binaries.FullName "$originalName.vsto")).AbsoluteUri + '|vstolocal'
        $standard = Join-Path $workspace "src/$originalName/bin/Release"
        foreach ($assembly in @("$originalName.dll", 'AiOffice.Core.dll', 'AiOffice.VstoCommon.dll')) {
            Assert-ReleaseAssembly (Join-Path $standard $assembly) (Join-Path $binaries.FullName $assembly) $out.FullName
        }
        $assets = @('taskpane.html','taskpane.css','taskpane.js','smartTemplate.js')
        if ($WordReview) { $assets += @('wordReview.js','vstoBridge.js') }
        foreach ($asset in $assets) {
            $copy = Join-Path $binaries.FullName "AiOffice.UI/$asset"
            $digest = (Get-FileHash -LiteralPath $copy).Hash
            if ($digest -ne (Get-FileHash -LiteralPath (Join-Path $standard "AiOffice.UI/$asset")).Hash) { throw "$app UI hash mismatch: $asset" }
            Write-Host "$app $asset SHA256=$digest utcTicks=$((Get-Item -LiteralPath $copy).LastWriteTimeUtc.Ticks)"
        }
        $record = [pscustomobject]@{App=$app; Key=$originalKey; Test=$testKey; Original=$current; Target=$manifest; Created=$false}
        $records += $record
        $null = New-Item -Path $testKey
        $record.Created = $true
        $null = New-ItemProperty -LiteralPath $testKey -Name Manifest -PropertyType String -Value $manifest
        $null = New-ItemProperty -LiteralPath $testKey -Name LoadBehavior -PropertyType DWord -Value 3
        $null = New-ItemProperty -LiteralPath $testKey -Name FriendlyName -PropertyType String -Value 'Smart Template Release fixture'
        Set-ItemProperty -LiteralPath $originalKey -Name LoadBehavior -Value 0
    }
    $excel = (Get-ItemProperty -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe').'(default)'
    $word = (Get-ItemProperty -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\winword.exe').'(default)'
    if (!$WordReview) {
        $a = Start-Process -FilePath $excel -ArgumentList @('/x', ('"' + (Join-Path $root.FullName 'source-a/TwinFixture.xlsx') + '"')) -Environment $environment -PassThru -WindowStyle Normal
        $b = Start-Process -FilePath $excel -ArgumentList @('/x', ('"' + (Join-Path $root.FullName 'source-b/TwinFixture.xlsx') + '"')) -Environment $environment -PassThru -WindowStyle Normal
    }
    $fixture = if ($WordReview) { 'WordReviewFixture-001.docx' } else { 'SmartWordFixture.docx' }
    $w = Start-Process -FilePath $word -ArgumentList @('/w', ('"' + (Join-Path $root.FullName $fixture) + '"')) -Environment $environment -PassThru -WindowStyle Normal
    Write-Host "FixtureRoot=$($root.FullName)"
    if ($WordReview) { Write-Host "FixtureProcesses=Word:$($w.Id)" }
    else { Write-Host "FixtureProcesses=ExcelA:$($a.Id),ExcelB:$($b.Id),Word:$($w.Id)" }
    $until = [DateTime]::UtcNow.AddMinutes($Minutes)
    while (!(Test-Path -LiteralPath (Join-Path $root.FullName 'restore')) -and [DateTime]::UtcNow -lt $until) { Start-Sleep -Seconds 1 }
}
finally {
    foreach ($record in $records) {
        if ($record.Created) {
            $current = Get-ItemProperty -LiteralPath $record.Test -ErrorAction SilentlyContinue
            if ($current.Manifest -eq $record.Target -and !(Get-ChildItem -LiteralPath $record.Test)) { Remove-Item -LiteralPath $record.Test }
        }
        $current = Get-ItemProperty -LiteralPath $record.Key
        if ($current.Manifest -eq $record.Original.Manifest -and $current.LoadBehavior -eq 0) {
            Set-ItemProperty -LiteralPath $record.Key -Name LoadBehavior -Value $record.Original.LoadBehavior
        }
        $current = Get-ItemProperty -LiteralPath $record.Key
        Write-Host "$($record.App) originalRestored=$($current.Manifest -eq $record.Original.Manifest -and $current.LoadBehavior -eq $record.Original.LoadBehavior); developmentRegistrationRemoved=$(!(Test-Path -LiteralPath $record.Test))"
    }
    if (!(Test-Path -LiteralPath (Join-Path $root.FullName 'restore'))) { $null = New-Item -ItemType File -Path (Join-Path $root.FullName 'restore') }
    if ($meter -and !$meter.HasExited) { $null = $meter.WaitForExit(3000) }
}
