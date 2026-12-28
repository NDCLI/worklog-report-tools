$ErrorActionPreference = 'Stop'
$target = $env:REPORT_EXE
$newFile = $env:REPORT_TMP
$backup = $target + '.' + [guid]::NewGuid().ToString('N') + '.old'
$process = Get-Process -Id ([int]$env:REPORT_PID) -ErrorAction SilentlyContinue
if ($process -and !$process.WaitForExit(60000)) { throw 'Application still running' }
if ((Get-FileHash -LiteralPath $newFile -Algorithm SHA256).Hash -ne $env:REPORT_SHA) {
    throw 'Invalid SHA256'
}
for ($n = 0; $n -lt 30; $n++) {
    try {
        [IO.File]::Replace($newFile, $target, $backup)
        break
    } catch {
        if ($n -eq 29) { throw }
        Start-Sleep -Milliseconds 400
    }
}
try {
    Start-Process -FilePath $target -WorkingDirectory (Split-Path -Parent $target)
} catch {
    [IO.File]::Replace($backup, $target, $null)
    Start-Process -FilePath $target
    throw
}
Remove-Item -LiteralPath $backup -ErrorAction SilentlyContinue
