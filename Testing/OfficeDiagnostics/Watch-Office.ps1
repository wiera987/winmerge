[CmdletBinding()]
param(
    [ValidateRange(100, 10000)][int]$IntervalMs = 250,
    [ValidateRange(0, 86400)][int]$Seconds = 0
)
$ErrorActionPreference = 'Stop'
$dir = Join-Path $env:LOCALAPPDATA 'WinMergeOfficeDiagnostics'
[void][IO.Directory]::CreateDirectory($dir)
$path = Join-Path $dir ("processes-{0}-{1}.tsv" -f (Get-Date -Format yyyyMMdd-HHmmss-fff),$PID)
$names = 'EXCEL','WINWORD','POWERPNT','VISIO'
$session = [Diagnostics.Process]::GetCurrentProcess().SessionId
$known = @{}
$clock = [Diagnostics.Stopwatch]::StartNew()
$writer = [IO.StreamWriter]::new($path,$false,[Text.Encoding]::Unicode)
$writer.AutoFlush = $true
function Write-Observation($eventName,$item) {
    $now = [DateTimeOffset]::UtcNow.ToUnixTimeMilliseconds()
    $writer.WriteLine((@($now,$eventName,$item.Name,$item.Id,$item.Start,$item.Hwnd,$item.Memory,$item.Handles) -join "`t"))
}
try {
    $writer.WriteLine("unix_ms`tevent`tname`tpid`tstart_ms`tmain_hwnd`tprivate_bytes`thandles")
    Write-Host "Logging to $path (Ctrl+C to stop)"
    $first = $true
    $nextSample = 0
    do {
        $seen = @{}
        $sample = $clock.ElapsedMilliseconds -ge $nextSample
        if ($sample) { $nextSample = $clock.ElapsedMilliseconds + 1000 }
        foreach ($name in $names) {
            foreach ($proc in [Diagnostics.Process]::GetProcessesByName($name)) {
                try {
                    if ($proc.SessionId -ne $session) { continue }
                    $start = ([DateTimeOffset]$proc.StartTime).ToUnixTimeMilliseconds()
                    $key = "$name-$($proc.Id)-$start"
                    $seen[$key] = $true
                    $item = @{Name=$name; Id=$proc.Id; Start=$start; Hwnd=0; Memory=''; Handles=''}
                    try {
                        $item.Hwnd = $proc.MainWindowHandle.ToInt64()
                        $item.Memory = $proc.PrivateMemorySize64
                        $item.Handles = $proc.HandleCount
                    } catch {}
                    if (!$known.ContainsKey($key)) {
                        if ($first) { Write-Observation 'BASELINE' $item }
                        else { Write-Observation 'NEW' $item }
                    } elseif ($sample) { Write-Observation 'ALIVE' $item }
                    $known[$key] = $item
                } catch [System.ComponentModel.Win32Exception], [System.InvalidOperationException] {
                    Write-Observation 'PROBE_ERROR' @{Name=$name; Id=$proc.Id}
                } finally { $proc.Dispose() }
            }
        }
        foreach ($key in @($known.Keys)) {
            if (!$seen.ContainsKey($key)) {
                Write-Observation 'GONE' $known[$key]
                $known.Remove($key)
            }
        }
        if ($first) { Write-Observation 'READY' @{} }
        $first = $false
        Start-Sleep -Milliseconds $IntervalMs
    } while (!$Seconds -or $clock.Elapsed.TotalSeconds -lt $Seconds)
} finally {
    foreach ($item in $known.Values) { Write-Observation 'LAST_SEEN' $item }
    Write-Observation 'STOP' @{}
    $writer.Dispose()
}
