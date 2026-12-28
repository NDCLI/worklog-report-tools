$ErrorActionPreference = 'Stop'
$target = [IO.Path]::GetFullPath($env:REPORT_EXE)
$newFile = [IO.Path]::GetFullPath($env:REPORT_TMP)
$folder = [IO.Path]::GetDirectoryName($target)
if ([IO.Path]::GetDirectoryName($newFile) -ne $folder -or
    [IO.Path]::GetFileName($newFile) -notmatch '^\.ReportTools-[a-zA-Z0-9]+\.tmp\.exe$' -or
    $target -eq $newFile) { throw 'Unexpected staging path' }

$backup = $target + '.' + [guid]::NewGuid().ToString('N') + '.old'

function Invoke-PortableReplace([string]$SourcePath, [string]$BackupPath) {
    for ($attempt = 0; $attempt -lt 30; $attempt++) {
        try {
            [IO.File]::Replace($SourcePath, $target, $BackupPath)
            return
        } catch {
            if ($attempt -eq 29) { throw }
            Start-Sleep -Milliseconds 400
        }
    }
}

function Remove-UpdateFile([string]$FilePath) {
    for ($attempt = 0; $attempt -lt 10; $attempt++) {
        try {
            [IO.File]::Delete($FilePath)
            return
        } catch {
            if ($attempt -lt 9) { Start-Sleep -Milliseconds 300 }
        }
    }
    Write-Warning 'Could not remove the temporary update file.'
}

function Test-StartupCrash($Child) {
    # Allow time for endpoint scanning before the first window appears.
    $clock = [Diagnostics.Stopwatch]::StartNew()
    while ($clock.Elapsed.TotalSeconds -lt 300) {
        if ($Child.WaitForExit(500)) { return $Child.ExitCode -ne 0 }
        $Child.Refresh()
        if ($Child.MainWindowHandle -ne [IntPtr]::Zero) {
            # A normal exit (for example, closing the window) is not a crash.
            return ($Child.WaitForExit(10000) -and $Child.ExitCode -ne 0)
        }
    }
    # Do not kill or replace a live process if the desktop is unusually slow.
    return $false
}

$canRestart = $false
$replaced = $false
try {
    $process = Get-Process -Id ([int]$env:REPORT_PID) -ErrorAction SilentlyContinue
    if ($process -and !$process.WaitForExit(60000)) { throw 'Application still running' }
    $canRestart = $true
    if ((Get-FileHash -LiteralPath $newFile -Algorithm SHA256).Hash -ne $env:REPORT_SHA) {
        throw 'Invalid SHA256'
    }
    Invoke-PortableReplace $newFile $backup
    $replaced = $true
    $childProcess = Start-Process -FilePath $target -WorkingDirectory $folder -PassThru
    $canRestart = $false
    if (Test-StartupCrash $childProcess) {
        $canRestart = $true
        throw 'Updated application exited abnormally during startup'
    }
    Remove-UpdateFile $backup
} catch {
    if ($canRestart) {
        if ($replaced) {
            # Preserve the rollback copy if restoration itself fails.
            Invoke-PortableReplace $backup $newFile
        }
        $env:REPORT_UPDATE_FAILED = '1'
        Start-Process -FilePath $target -WorkingDirectory $folder
    }
    throw
} finally {
    Remove-UpdateFile $newFile
}
