[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$OperationsRoot,
    [Parameter(Mandatory = $true)][string]$ConfigPath,
    [Parameter(Mandatory = $true)][string]$StateRoot,
    [string]$WeekEnding = "",
    [switch]$Scheduled,
    [switch]$Deliver,
    [switch]$VerifyDelivery,
    [string]$RegisterFromReceipt = ""
)

$ErrorActionPreference = "Stop"
$zone = [TimeZoneInfo]::FindSystemTimeZoneById("Eastern Standard Time")
$eastern = [TimeZoneInfo]::ConvertTime([DateTimeOffset]::Now, $zone)
$operations = (Resolve-Path -LiteralPath $OperationsRoot).Path
$config = (Resolve-Path -LiteralPath $ConfigPath).Path
$state = [IO.Path]::GetFullPath($StateRoot)
$runtime = Join-Path $env:LOCALAPPDATA "RedOnionMetrics"
$python = Join-Path $runtime ".venv\Scripts\python.exe"
$environment = Get-Content -Raw -LiteralPath (Join-Path $runtime "environment-state.json") | ConvertFrom-Json
$lockHash = (Get-FileHash -LiteralPath (Join-Path $PSScriptRoot "requirements.lock") -Algorithm SHA256).Hash
if (!(Test-Path -LiteralPath $python -PathType Leaf) -or $environment.requirements_sha256 -ne $lockHash) {
    throw "Set up the existing Red Onion runtime before starting the Monday pilot."
}

if ($RegisterFromReceipt) {
    if ($Scheduled -or $Deliver -or $VerifyDelivery -or $WeekEnding) { throw "Register the schedule separately from report execution." }
    if ((Get-TimeZone).Id -ne $zone.Id) { throw "Windows must be set to Eastern time before registering this noon schedule." }
    $receipt = Get-Content -Raw -LiteralPath $RegisterFromReceipt | ConvertFrom-Json
    if ($receipt.mode -ne "dry_run" -or $receipt.operations_root -ne $operations -or $receipt.config_path -ne $config -or
        $receipt.readiness.status -notin @("ready", "already_processed") -or $receipt.delivery_destination -ne "aol" -or
        $receipt.delivery_access -ne "verified") {
        throw "Complete a successful dry run with verified AOL access for this workspace before registering."
    }
    $taskName = "Red Onion Monday Pilot"
    $description = "Red Onion weekly pilot: Marketing Vitals intake, validated report publication and owner-only AOL delivery."
    $existing = Get-ScheduledTask -TaskName $taskName -TaskPath "\" -ErrorAction SilentlyContinue
    if ($existing -and $existing.Description -ne $description) { throw "An unrelated task already has the pilot name." }
    $noon = (Get-Date).Date.AddHours(12)
    while ($noon.DayOfWeek -ne [DayOfWeek]::Monday -or $noon -le (Get-Date)) { $noon = $noon.AddDays(1) }
    $trigger = New-ScheduledTaskTrigger -Weekly -WeeksInterval 1 -DaysOfWeek Monday -At $noon
    $principal = New-ScheduledTaskPrincipal -UserId ([Security.Principal.WindowsIdentity]::GetCurrent().Name) `
        -LogonType Interactive -RunLevel Limited
    $settings = New-ScheduledTaskSettingsSet -MultipleInstances IgnoreNew -StartWhenAvailable -WakeToRun `
        -ExecutionTimeLimit (New-TimeSpan -Minutes 45) -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries `
        -RestartCount 3 -RestartInterval (New-TimeSpan -Hours 1)
    $arguments = '-NoLogo -NoProfile -NonInteractive -WindowStyle Hidden -ExecutionPolicy Bypass -File "{0}" -OperationsRoot "{1}" -ConfigPath "{2}" -StateRoot "{3}" -Scheduled -Deliver' -f `
        $PSCommandPath, $operations, $config, $state
    $action = New-ScheduledTaskAction -Execute (Join-Path $env:SystemRoot "System32\WindowsPowerShell\v1.0\powershell.exe") `
        -Argument $arguments -WorkingDirectory $PSScriptRoot
    Register-ScheduledTask -TaskName $taskName -TaskPath "\" -Description $description -Action $action `
        -Principal $principal -Trigger $trigger -Settings $settings -Force | Out-Null
    $info = Get-ScheduledTaskInfo -TaskName $taskName -TaskPath "\"
    if ($info.NextRunTime -ne $noon) {
        Disable-ScheduledTask -TaskName $taskName -TaskPath "\" | Out-Null
        throw "Task Scheduler did not confirm Monday at noon Eastern."
    }
    [pscustomobject]@{ Task = $taskName; NextRunEastern = $info.NextRunTime; EmailDelivery = "AOL" }
    exit 0
}

if ($Scheduled) {
    if ($WeekEnding -or $VerifyDelivery) { throw "A scheduled run always chooses the most recent completed Sunday." }
    if ($eastern.DayOfWeek -ne [DayOfWeek]::Monday -or $eastern.Hour -lt 12 -or $eastern.Hour -ge 17) {
        Write-Output "Red Onion is outside its Monday noon-to-5 p.m. Eastern start window."
        exit 1
    }
    $WeekEnding = $eastern.Date.AddDays(-1).ToString("yyyy-MM-dd")
}
elseif ($Deliver) { throw "Live delivery runs from the registered schedule." }
elseif (!$WeekEnding) {
    $days = [int]$eastern.DayOfWeek
    if ($days -eq 0) { $days = 7 }
    $WeekEnding = $eastern.Date.AddDays(-$days).ToString("yyyy-MM-dd")
}

$run = @("-B", (Join-Path $PSScriptRoot "red_onion_pilot.py"), "--week-ending", $WeekEnding,
    "--operations-root", $operations, "--config", $config, "--state-root", $state)
if ($Scheduled) { $run += "--execute" }
if ($Deliver) { $run += "--deliver" }
if ($Deliver -and $eastern.Hour -ge 15) { $run += "--send-held-status" }
if ($VerifyDelivery) { $run += "--verify-delivery" }
if ($Scheduled) { & $python @run *> (Join-Path $state "last-scheduled-console.log") }
else { & $python @run }
exit $LASTEXITCODE
