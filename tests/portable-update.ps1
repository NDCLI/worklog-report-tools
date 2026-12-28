# Exercise the actual replacement code on synthetic files in a disposable directory.
# Launch calls are mocked. No test data is executable and no application is run.
param([Parameter(Mandatory=$true)][string]$TestDirectory)
$ErrorActionPreference = 'Stop'
$updater = (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '../src-tauri/src/replace.ps1')).Path
$dir = (Resolve-Path -LiteralPath $TestDirectory).Path
if (@(Get-ChildItem -LiteralPath $dir -Force).Count) { throw 'Expected empty test directory' }

class TestChild {
    [IntPtr]$MainWindowHandle = [IntPtr]::Zero
    [int]$ExitCode
    [string]$Mode
    TestChild([string]$mode) { $this.Mode = $mode }
    [void]Refresh() { $this.MainWindowHandle = [IntPtr]1 }
    [bool]WaitForExit([int]$ms) {
        if ($this.Mode -eq 'early-crash') { $this.ExitCode = 5; return $true }
        if ($this.Mode -eq 'late-crash' -and $ms -eq 10000) { $this.ExitCode = 9; return $true }
        return $this.Mode -eq 'user-close'
    }
}

function Start-Process {
    param([string]$FilePath, [string]$WorkingDirectory, [switch]$PassThru)
    if ($FilePath -ne $env:REPORT_EXE -or $WorkingDirectory -ne $script:caseDir) { throw "Bad launch path $FilePath or $WorkingDirectory (expected $script:caseDir)" }
    $script:launches += [IO.File]::ReadAllText($FilePath)
    if ($PassThru) {
        if ($script:scenario -eq 'launch-error') { throw 'Simulated launch error' }
        return [TestChild]::new($script:scenario)
    }
}
function Start-Sleep { param([int]$Milliseconds) $script:delays++ }

foreach ($scenario in @('healthy','user-close','bad-hash','replace-error','launch-error','early-crash','late-crash')) {
    $caseDir = Join-Path $dir ("case with spaces " + $scenario)
    [void][IO.Directory]::CreateDirectory($caseDir)
    $env:REPORT_PID = '2147483646'
    $env:REPORT_EXE = Join-Path $caseDir 'ReportTools.exe'
    $env:REPORT_TMP = Join-Path $caseDir '.ReportTools-abc123.tmp.exe'
    $env:REPORT_UPDATE_FAILED = $null
    [IO.File]::WriteAllText($env:REPORT_EXE,'old')
    [IO.File]::WriteAllText($env:REPORT_TMP,'new')
    $env:REPORT_SHA = (Get-FileHash -LiteralPath $env:REPORT_TMP).Hash
    if ($scenario -eq 'bad-hash') { $env:REPORT_SHA = 'bad' }
    if ($scenario -eq 'replace-error') {
        # Leave the staged file intact but point the backup into a missing directory.
        function Get-FileHash {
            param([string]$LiteralPath, [string]$Algorithm)
            $result = Microsoft.PowerShell.Utility\Get-FileHash -LiteralPath $LiteralPath -Algorithm $Algorithm
            if ($LiteralPath -ne $env:REPORT_TMP) { throw 'Bad test target' }
            $script:backup = Join-Path $script:caseDir 'absent/backup.old'
            return $result
        }
    }
    $launches = @()
    $delays = 0
    $failure = $null
    # Dot-source so launch doubles and the updater share the same test script scope.
    try { . $updater } catch { $failure = $_ }
    if ($scenario -eq 'replace-error') {
        Remove-Item -LiteralPath Function:\Get-FileHash
        if ($delays -ne 29) { throw "Expected 30 replace attempts, got $delays retry delays. $failure" }
    }
    $ok = $scenario -in @('healthy','user-close')
    $expectedContent = if ($ok) { 'new' } else { 'old' }
    $expectedLaunches = if ($ok) { 'new' } elseif ($scenario -in @('bad-hash','replace-error')) { 'old' } else { 'new,old' }
    if ($ok -ne ($null -eq $failure) -or
        ($launches -join ',') -ne $expectedLaunches -or
        ($env:REPORT_UPDATE_FAILED -eq '1') -eq $ok -or
        [IO.File]::ReadAllText($env:REPORT_EXE) -ne $expectedContent -or
        @(Get-ChildItem -LiteralPath $caseDir -Force).Count -ne 1) {
        throw "Failed $scenario with $launches. $failure"
    }
    Write-Output "PASS $scenario"
}
