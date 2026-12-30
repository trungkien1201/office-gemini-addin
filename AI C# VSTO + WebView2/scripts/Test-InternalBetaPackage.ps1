[CmdletBinding()]
param(
    [string]$NewRoot = (Join-Path $PSScriptRoot '../dist/installer-1.0.0.36'),
    [string]$OldRoot = (Join-Path $PSScriptRoot '../dist/installer-1.0.0.35')
)

$ErrorActionPreference = 'Stop'
$version = '1.0.0.36'
$new = (Resolve-Path -LiteralPath $NewRoot).ProviderPath
$old = (Resolve-Path -LiteralPath $OldRoot).ProviderPath
$setup = Get-Item -LiteralPath (Join-Path $new 'GeminiOfficeSuite_Setup.exe')
if ($setup.VersionInfo.ProductVersion.Trim() -ne $version -or $setup.VersionInfo.FileVersion.Trim() -ne $version) { throw 'Installer version mismatch.' }
if ((Get-FileHash -LiteralPath (Join-Path $old 'GeminiOfficeSuite_Setup.exe')).Hash -ne 'AF3C950CF6BA1F8633215AC0029388A3B1B517BAD9C1EF1BE410482C42CAE91B') {
    throw '1.0.0.35 installer baseline differs.'
}
$mage = Join-Path ${env:ProgramFiles(x86)} 'Microsoft SDKs/Windows/v10.0A/bin/NETFX 4.8 Tools/mage.exe'
$workspace = Split-Path -Parent $PSScriptRoot

function Assert-ManifestHash($node, [string]$path) {
    $hash = $node.SelectSingleNode('./*[local-name()="hash"]')
    if (!$hash -or !$hash.SelectSingleNode('.//*[local-name()="DigestMethod"]').GetAttribute('Algorithm').EndsWith('sha256')) {
        throw "Expected SHA-256 in manifest for $path"
    }
    $bytes = [Convert]::FromHexString((Get-FileHash -Algorithm SHA256 -LiteralPath $path).Hash)
    if ([Convert]::ToBase64String($bytes) -ne $hash.SelectSingleNode('.//*[local-name()="DigestValue"]').InnerText) {
        throw "Manifest payload hash mismatch: $path"
    }
}

function Test-SharedConfigRoundTrip {
    $temporary = New-Item -ItemType Directory -Path (Join-Path ([IO.Path]::GetTempPath()) ('aioffice-beta-config-' + [guid]::NewGuid().ToString('N')))
    try {
        $config = New-Item -ItemType Directory -Path (Join-Path $temporary.FullName 'Config')
        $source = Join-Path $temporary.FullName 'ConfigRoundTrip.cs'
        @'
using System;
using AiOffice.Core.Config;
internal static class ConfigRoundTrip
{
    private static void Main(string[] args)
    {
        var store = new SharedConfigService(args[1]);
        if (args[0] == "old-write")
            store.Save(new SharedConfigPatch { ApiKey = "synthetic-beta-key", RouterModel = "beta-fixture", Theme = "dark", Temperature = 0.3 });
        var state = store.Load();
        if (state.ApiKey != "synthetic-beta-key" || state.RouterModel != "beta-fixture" || Math.Abs(state.Temperature - 0.3) > 0.001 ||
            state.Theme != (args[0] == "old-read" ? "light" : "dark")) throw new InvalidOperationException("Cross-version config differs.");
        if (args[0] == "new-edit") store.Save(new SharedConfigPatch { Theme = "light" });
        Console.WriteLine("PASS packaged configuration stage " + args[0]);
    }
}
'@ | Set-Content -Encoding utf8 -LiteralPath $source
        $compiler = Join-Path $env:WINDIR 'Microsoft.NET/Framework64/v4.0.30319/csc.exe'
        $facade = Join-Path ${env:ProgramFiles(x86)} 'Reference Assemblies/Microsoft/Framework/.NETFramework/v4.8/Facades/netstandard.dll'
        foreach ($stage in @('old-write','new-edit','old-read')) {
            $payloadRoot = $old
            $entryVersion = '1_0_0_35'
            if ($stage -eq 'new-edit') { $payloadRoot = $new; $entryVersion = '1_0_0_36' }
            $payload = Join-Path $payloadRoot "Word/Application Files/AiOffice.WordAddin_$entryVersion"
            $copy = New-Item -ItemType Directory -Path (Join-Path $temporary.FullName $stage)
            foreach ($file in Get-ChildItem -LiteralPath $payload -File -Filter '*.dll.deploy') {
                Copy-Item -LiteralPath $file.FullName -Destination (Join-Path $copy.FullName $file.Name.Substring(0, $file.Name.Length - 7))
            }
            $exe = Join-Path $copy.FullName 'ConfigRoundTrip.exe'
            Copy-Item -LiteralPath (Join-Path $payload 'AiOffice.WordAddin.dll.config.deploy') -Destination ($exe + '.config')
            & $compiler /nologo /target:exe "/r:$facade" "/r:$(Join-Path $copy.FullName 'AiOffice.Core.dll')" "/out:$exe" $source
            if ($LASTEXITCODE) { throw 'Could not compile configuration compatibility smoke test.' }
            & $exe $stage $config.FullName
            if ($LASTEXITCODE) { throw "Configuration compatibility failed in $stage." }
        }
        $raw = Get-Content -Raw -LiteralPath (Join-Path $config.FullName 'shared_ai_config.json')
        if ($raw.Contains('synthetic-beta-key') -or $raw -notmatch 'apiKeyDpapi') { throw 'DPAPI fixture was saved in plaintext.' }
    } finally {
        $resolved = (Resolve-Path -LiteralPath $temporary.FullName).ProviderPath
        $tempRoot = (Resolve-Path -LiteralPath ([IO.Path]::GetTempPath())).ProviderPath.TrimEnd('\')
        if ((Split-Path -Parent $resolved) -eq $tempRoot -and (Split-Path -Leaf $resolved) -match '^aioffice-beta-config-[0-9a-f]{32}$') {
            Remove-Item -LiteralPath $resolved -Recurse -Force
        }
    }
}

foreach ($app in @('Word', 'Excel')) {
    $name = "AiOffice.$($app)Addin"
    $deployPath = Join-Path $new "$app/$name.vsto"
    $deploy = [xml](Get-Content -Raw -LiteralPath $deployPath)
    $identity = $deploy.SelectSingleNode('/*/*[local-name()="assemblyIdentity"]')
    $oldIdentity = ([xml](Get-Content -Raw -LiteralPath (Join-Path $old "$app/$name.vsto"))).SelectSingleNode('/*/*[local-name()="assemblyIdentity"]')
    if ($identity.version -ne $version -or $identity.name -ne $oldIdentity.name -or $identity.publicKeyToken -ne $oldIdentity.publicKeyToken) {
        throw "$app deployment identity or version mismatch."
    }
    if ($deploy.SelectSingleNode('//*[local-name()="deploymentProvider" or local-name()="subscription"]')) {
        throw "$app manifest contains automatic delivery/update metadata."
    }
    $dependency = $deploy.SelectSingleNode('/*/*[local-name()="dependency"]/*[local-name()="dependentAssembly" and @codebase]')
    $relative = "Application Files\${name}_1_0_0_36\${name}.dll.manifest"
    if ($dependency.codebase -ne $relative) { throw "$app payload path differs from the expected versioned folder." }
    $manifestPath = Join-Path (Join-Path $new $app) $relative
    $payload = Split-Path -Parent $manifestPath
    Assert-ManifestHash $dependency $manifestPath
    $manifest = [xml](Get-Content -Raw -LiteralPath $manifestPath)
    if ($manifest.SelectSingleNode('/*/*[local-name()="assemblyIdentity"]').version -ne $version) { throw "$app app manifest version mismatch." }
    foreach ($manifestFile in @($deployPath, $manifestPath)) {
        & $mage -Verify $manifestFile
        if ($LASTEXITCODE) { throw "Manifest signature verification failed: $manifestFile" }
    }
    $declared = @{}
    foreach ($item in $manifest.SelectNodes('/*/*[local-name()="file" and @name] | /*/*[local-name()="dependency"]/*[local-name()="dependentAssembly" and @codebase]')) {
        $rel = if ($item.LocalName -eq 'file') { $item.name } else { $item.codebase }
        $rel = $rel.Replace('/', '\')
        if ([IO.Path]::IsPathRooted($rel) -or $rel -match '(^|\\)\.\.(\\|$)') { throw "$app manifest contains a path outside its payload." }
        $candidate = Join-Path $payload ($rel + '.deploy')
        Assert-ManifestHash $item $candidate
        $declared[$rel] = $true
    }
    foreach ($asset in @('taskpane.html','taskpane.css','taskpane.js','vstoBridge.js','smartTemplate.js','wordReview.js')) {
        if (!$declared.ContainsKey("AiOffice.UI\$asset")) { throw "Missing manifested UI file: $asset" }
        if ((Get-FileHash -LiteralPath (Join-Path $payload "AiOffice.UI/$asset.deploy")).Hash -ne
            (Get-FileHash -LiteralPath (Join-Path $workspace "src/AiOffice.UI/$asset")).Hash) { throw "Stale $app UI asset: $asset" }
    }
    $dll = Get-Item -LiteralPath (Join-Path $payload "$name.dll.deploy")
    if ($dll.VersionInfo.FileVersion -ne $version -or [Reflection.AssemblyName]::GetAssemblyName($dll.FullName).Version.ToString() -ne '1.0.0.0') {
        throw "$app CLR identity or file version mismatch."
    }
    $extras = Get-ChildItem -LiteralPath $payload -Recurse -File | Where-Object {
        $_.Name -match '(?i)\.pfx(\.deploy)?$|\.env(\.deploy)?$|shared_ai_config|webview2cache|api[_-]?key|\.log(\.deploy)?$' -or
        ($_.Name.EndsWith('.deploy') -and !$declared.ContainsKey($_.FullName.Substring($payload.Length + 1, $_.FullName.Length - $payload.Length - 8)))
    }
    if ($extras) { throw "Unexpected credential, log or unmanifested deployment data in $app payload." }
    Write-Host "PASS $app manifests, $($declared.Count) payload hashes, Release WebView2 assets and file version $version."
}
Test-SharedConfigRoundTrip
Write-Host "Installer SHA-256: $((Get-FileHash -LiteralPath $setup.FullName).Hash)"
