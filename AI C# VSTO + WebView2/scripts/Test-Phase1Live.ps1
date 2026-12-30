[CmdletBinding()]
param(
    [Parameter(Mandatory)][ValidateSet('WebView','WebViewNative','Router','Regression','Runtime','QuickEdit','SmartWebView','SmartBenchmark','SmartWordRevision','SmartPipe','SmartWordResult','WordReview','WordReviewWebView','WordReviewRouter','BetaReviewRouter','BetaTestData')][string]$Mode,
    [string]$ExcelPayload = (Join-Path $PSScriptRoot '../src/AiOffice.ExcelAddin/bin/Release'),
    [string]$WordPayload = (Join-Path $PSScriptRoot '../src/AiOffice.WordAddin/bin/Release'),
    [ValidateRange(1, 3)][int]$Repeats = 1,
    [switch]$OptimizedOnly,
    [switch]$SimpleOnly,
    [int[]]$FixtureExcelIds,
    [string]$VerifiedOutput,
    [string]$BetaData = (Join-Path $PSScriptRoot '../TestData_1.0.0.36')
)

$ErrorActionPreference = 'Stop'
$payload = (Resolve-Path -LiteralPath $ExcelPayload).ProviderPath
$scratch = New-Item -ItemType Directory -Path (Join-Path ([IO.Path]::GetTempPath()) ('aioffice-phase1-' + [Guid]::NewGuid().ToString('N')))
$originalProfile = [Environment]::GetEnvironmentVariable('WEBVIEW2_USER_DATA_FOLDER')
$originalTeacher = [Environment]::GetEnvironmentVariable('OFFICE_GEMINI_TEACHER_DIR')
try {
    Get-ChildItem -LiteralPath $payload -File -Filter '*.dll' | Copy-Item -Destination $scratch.FullName
    if ($Mode -in @('SmartWebView','SmartBenchmark','SmartWordRevision','WordReview','WordReviewWebView','BetaTestData')) {
        Copy-Item -LiteralPath (Join-Path (Resolve-Path -LiteralPath $WordPayload).ProviderPath 'AiOffice.WordAddin.dll') -Destination $scratch.FullName
    }
    Copy-Item -LiteralPath (Join-Path $payload 'runtimes') -Destination $scratch.FullName -Recurse
    $loader = Join-Path $payload 'runtimes/win-x64/native/WebView2Loader.dll'
    if (Test-Path -LiteralPath $loader) { Copy-Item -LiteralPath $loader -Destination $scratch.FullName }
    $program = Join-Path $scratch.FullName 'Phase1Live.exe'
    Copy-Item -LiteralPath (Join-Path $payload 'AiOffice.ExcelAddin.dll.config') -Destination ($program + '.config')
    $assemblies = @('AiOffice.Core', 'AiOffice.ExcelAddin', 'AiOffice.VstoCommon', 'Microsoft.Web.WebView2.Core',
        'Microsoft.Web.WebView2.WinForms', 'System.Text.Json', 'System.Memory', 'System.ValueTuple')
    $references = @('/reference:System.Net.Http.dll', '/reference:System.Drawing.dll', '/reference:System.Windows.Forms.dll',
        '/reference:Microsoft.CSharp.dll')
    $references += $assemblies | ForEach-Object { '/reference:' + (Join-Path $scratch.FullName ($_ + '.dll')) }
    $framework = Join-Path $env:WINDIR 'Microsoft.NET/Framework64/v4.0.30319'
    $references += '/reference:' + (Join-Path ${env:ProgramFiles(x86)} 'Reference Assemblies/Microsoft/Framework/.NETFramework/v4.8/Facades/netstandard.dll')
    & (Join-Path $framework 'csc.exe') /nologo /debug:pdbonly /target:exe @references "/out:$program" (Join-Path $PSScriptRoot 'Phase1Live.cs')
    if ($LASTEXITCODE -ne 0) { throw 'Could not compile the Phase 1 harness.' }
    [Environment]::SetEnvironmentVariable('WEBVIEW2_USER_DATA_FOLDER', (Join-Path $scratch.FullName 'Browser'))
    [Environment]::SetEnvironmentVariable('OFFICE_GEMINI_TEACHER_DIR', (Join-Path $scratch.FullName 'Teacher'))
    $existingExcelIds = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object Id)
    if ($Mode -eq 'SmartWordRevision') {
        & python (Join-Path $PSScriptRoot 'Create-SmartTemplateFixture.py') $scratch.FullName
        if ($LASTEXITCODE) { throw 'Could not create Word revision fixture.' }
    }
    if ($Mode -eq 'WordReview') {
        & python (Join-Path $PSScriptRoot 'Create-SmartTemplateFixture.py') $scratch.FullName --review
        if ($LASTEXITCODE) { throw 'Could not create Vietnamese Word Review fixtures.' }
    }
    if ($Mode -eq 'SmartPipe') {
        if ($FixtureExcelIds.Count -ne 3 -or $FixtureExcelIds -contains 0) { throw 'Supply the ALPHA, BETA and closed ALPHA fixture process IDs.' }
        & $program $Mode (Join-Path $payload 'AiOffice.UI') $scratch.FullName @FixtureExcelIds
    } elseif ($Mode -in @('BetaReviewRouter', 'BetaTestData')) {
        & $program $Mode (Join-Path $payload 'AiOffice.UI') (Resolve-Path -LiteralPath $BetaData).ProviderPath
    } elseif ($Mode -eq 'SmartWordResult') {
        if (!$VerifiedOutput) { throw 'Specify the synthetic fixture output folder.' }
        & $program $Mode (Join-Path $payload 'AiOffice.UI') (Resolve-Path -LiteralPath $VerifiedOutput).ProviderPath
    } else {
        & $program $Mode (Join-Path $payload 'AiOffice.UI') $scratch.FullName $Repeats $(if ($OptimizedOnly) { 'optimized' } else { 'both' }) $(if ($SimpleOnly) { 'simple' } else { 'all' })
    }
    if ($LASTEXITCODE -ne 0) { throw "Phase 1 $Mode smoke failed." }
    if ($Mode -like 'WebView*') {
        $restartMode = $Mode + 'Reload'
        $office = Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object Id -NotIn $existingExcelIds
        if ($office) { $office | Wait-Process -Timeout 8 }
        & $program $restartMode (Join-Path $payload 'AiOffice.UI') $scratch.FullName
        if ($LASTEXITCODE -ne 0) { throw 'Phase 1 WebView restart smoke failed.' }
    }
}
finally {
    [Environment]::SetEnvironmentVariable('WEBVIEW2_USER_DATA_FOLDER', $originalProfile)
    [Environment]::SetEnvironmentVariable('OFFICE_GEMINI_TEACHER_DIR', $originalTeacher)
    $root = (Resolve-Path -LiteralPath $scratch.FullName).ProviderPath
    $temp = (Resolve-Path -LiteralPath ([IO.Path]::GetTempPath())).ProviderPath.TrimEnd('\')
    if ((Split-Path -Parent $root) -ne $temp -or $scratch.Name -notmatch '^aioffice-phase1-[0-9a-f]{32}$') {
        throw 'Unexpected Phase 1 test directory.'
    }
    Remove-Item -LiteralPath $root -Recurse -Force -ErrorAction SilentlyContinue
}
