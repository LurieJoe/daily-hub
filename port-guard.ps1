param(
    [Parameter(Mandatory = $true)]
    [string]$RepoPath,

    [int]$Port = 5050
)

$ErrorActionPreference = "Stop"
$scoutRoot = [IO.Path]::GetFullPath((Join-Path $env:USERPROFILE "DailyHub"))

$listeners = Get-NetTCPConnection -LocalPort $Port -State Listen -ErrorAction SilentlyContinue
if (-not $listeners) {
    exit 0
}

foreach ($processId in @($listeners.OwningProcess | Sort-Object -Unique)) {
    $process = Get-CimInstance Win32_Process -Filter "ProcessId=$processId"
    $commandLine = [string]$process.CommandLine

    $isDailyHub = $process.Name -ieq "python.exe" -and
        $commandLine -match "(^|\s|[\\`"'])main\.py(\s|$|[\\`"'])"

    if ($isDailyHub) {
        Write-Output "Daily Hub already owns port $Port (PID $processId)."
        exit 10
    }

    $isScout = $process.Name -ieq "node.exe" -and
        $commandLine.IndexOf($scoutRoot, [StringComparison]::OrdinalIgnoreCase) -ge 0 -and
        $commandLine -match "(^|\s|[\\`"'])server\.js(\s|$|[\\`"'])"

    if (-not $isScout) {
        [Console]::Error.WriteLine(
            "Port $Port is owned by an unrelated process (PID $processId, $($process.Name)); refusing to stop it."
        )
        exit 20
    }

    Write-Output "Stopping Scout DailyHub on port $Port (PID $processId)."
    Stop-Process -Id $processId -Force
}

$deadline = (Get-Date).AddSeconds(10)
do {
    Start-Sleep -Milliseconds 250
    $remaining = Get-NetTCPConnection -LocalPort $Port -State Listen -ErrorAction SilentlyContinue
} while ($remaining -and (Get-Date) -lt $deadline)

if ($remaining) {
    [Console]::Error.WriteLine(
        "Scout was stopped, but port $Port did not become available within 10 seconds."
    )
    exit 21
}

exit 0
