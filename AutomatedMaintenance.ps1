#requires -version 5.1
<#
.SYNOPSIS
    Automated Maintenance Script - single entry point launched by Task Scheduler at logon.

.DESCRIPTION
    Everything lives in this one file:
      * logon flow: single-instance lock, logging, config, persistent state + crash recovery,
        AutoHotkey hotkeys (embedded below, written to %LOCALAPPDATA%\AutomatedMaintenance\HotKey.ahk),
        "is maintenance due?" check, notice / maintenance window
      * task runner: each task runs as a separate process = this script started with -Worker <name>
        (per-task state machine, timeouts, retries, Cancel / Ctrl+C / Stop, process-tree termination,
        shutdown / restart after the run)
      * the task workers themselves (EMBEDDED WORKERS section)
    Folder layout: this script + logs\.  Runtime data: %LOCALAPPDATA%\AutomatedMaintenance\
      (state\state.json, state\sessions\, HotKey.ahk).  Optional overrides: config.json next to this
      script (only read if you create it; every setting has a built-in default).

    Dot-sourcing this file (". .\AutomatedMaintenance.ps1") loads the functions without running anything.

.PARAMETER Diagnostic
    Echo every log entry to the console as well as the log file.

.PARAMETER RegisterTask
    (Admin) Create or update the 'Automated Maintenance Script' scheduled task, then exit.

.PARAMETER NoPopup
    Initialize hotkeys and exit without showing any GUI (useful for testing).

.PARAMETER ShowWindow
    Open the full maintenance window even when maintenance is not due.

.PARAMETER TestTasks
    Safe test mode: the window lists mock tasks, state goes to state\test-state.json in the data
    folder (real schedule untouched) and shutdown/restart are only simulated.

.PARAMETER WriteDefaultConfig
    Write a complete config.json (every setting with its default) next to this script, then exit.
    Refuses to overwrite an existing file.

.PARAMETER Worker
    Internal: run as the process of one maintenance task (TempCleanup, DriveOptimization,
    StoreUpdate, WindowsUpdate, QuickHealBooster, Mock). The runner passes the other worker
    parameters. Manual previews:  AutomatedMaintenance.ps1 -Worker TempCleanup -DryRun
#>
[CmdletBinding()]
param(
    [switch]$Diagnostic,
    [switch]$RegisterTask,
    [switch]$NoPopup,
    [switch]$ShowWindow,
    [switch]$TestTasks,
    [switch]$WriteDefaultConfig,
    [string]$HostReadyEvent,      # internal: set by the 5.1 launcher when handing over to PowerShell 7
    # --- worker mode ---
    [string]$Worker,
    [string]$StatusFile,
    [string]$CancelFile,
    [string]$TaskName,
    [ValidateSet('Visible', 'Background')][string]$Mode = 'Visible',
    [string]$WorkDir,
    [string]$SettingsFile,
    [switch]$DryRun,
    [string]$Behavior = 'Succeed',
    [int]$Seconds = 5
)

####################################################################################################
# ARCHITECTURE AND PORTING GUIDE
####################################################################################################
# The script is split into four layers. Only layers 2 and 3 are Windows-specific.
#
#   LAYER 1  CORE (platform-neutral, PowerShell 5.1 and 7)
#            paths, logging (+ rotation), configuration (config.json), persistent state and crash
#            recovery, the "is maintenance due?" schedule, single-instance lock, the task model
#            (New-TaskDefinition), the RUNNER (non-blocking state machine: launch, attach, status,
#            timeouts, retries, cancel, process-tree stop, session outcome, shutdown/restart decision)
#            and the WORKER PROTOCOL (Initialize-WorkerRuntime: status JSONL records, cancel file,
#            start handshake, countdowns, Ctrl+C; Start-WorkerMode dispatch; Invoke-MockWorker).
#   LAYER 2  PLATFORM: WINDOWS - everything the core needs from the operating system:
#              Test-IsAdmin                     is this process elevated?
#              Find-PowerShell7 / Invoke-HostHandover / Send-HostReady
#                                               start on 5.1, hand over to PowerShell 7 (Windows failsafe)
#              Get-PlatformVisibleHost          host for Visible workers (Windows Terminal / console)
#              Get-WorkerHostPath               executable for a worker Runtime (Default / WindowsPowerShell)
#              Invoke-PlatformWorkerLaunch      start a worker process -> @{ Process; Deferred }
#              Stop-OwnedProcessTree            kill a verified process and its descendants
#              Invoke-PlatformShutdown          shut down / restart
#              Register-MaintenanceTask         run this script at logon (Task Scheduler)
#              Initialize-Hotkeys (+ ConvertTo-AhkScript, Sync-HotkeyFile)   hotkeys via AutoHotkey v2
#              Initialize-PlatformUi, Show-StartupPopup, Show-MaintenanceWindow, Show-LogSizePrompt,
#              Show-LogFailureIfNeeded, Show-HotkeyDetails (+ window helpers)  GUI via Windows Forms
#   LAYER 3  TASKS: WINDOWS -  (what the window lists), 
#            (worker name -> function) and one Invoke-<Name>Worker function per task.
#   LAYER 4  ENTRY POINT - logon flow: lock, log, config, state, hotkeys, schedule, GUI, run.
#
# PORTING TO macOS / LINUX (PowerShell 7):
#   1. Keep layer 1 unchanged (it is tested on PowerShell 5.1 and 7).
#   2. Re-implement every layer-2 function with the same name and parameters, e.g.
#        Register-MaintenanceTask -> launchd LaunchAgent (macOS) / systemd user unit (Linux)
#        Initialize-Hotkeys       -> Hammerspoon or skhd (macOS) / desktop shortcuts or sxhkd (Linux)
#        GUI functions            -> a different toolkit (Windows Forms is Windows-only)
#        Invoke-PlatformWorkerLaunch / Stop-OwnedProcessTree / Invoke-PlatformShutdown -> pwsh + ps/kill/shutdown
#        Find-PowerShell7 / Invoke-HostHandover -> not needed (pwsh is the only host); return $null / $false
#   3. Replace layer 3 with that platform's tasks (softwareupdate/brew/mas, apt/dnf/flatpak, fstrim,
#      cache cleanup); keep the worker protocol: Invoke-WorkerBody { ...; Write-Result ... }.
#   4. config.json keeps the same structure; platform-specific keys (Hotkeys, VisibleHost,
#      WindowsTerminalPath, AhkExePath, AhkScript, LegacyAhkScripts, PreferredHost) change meaning
#      or become unused.
#   5. Run the test suite (tests\Run-Tests.ps1) on the new platform; the core tests must pass as-is.
####################################################################################################

Set-StrictMode -Version 2.0

$ErrorActionPreference = 'Stop'

####################################################################################################
# LAYER 1 - CORE (platform-neutral)
####################################################################################################
# Paths, logging, configuration, task model, log rotation, state, schedule, single instance,
# runner and worker protocol. Must not call Windows-only APIs directly: use layer-2 functions.

$script:AppName     = 'Automated Maintenance Script'

$script:ScheduledTaskName = 'Automated Maintenance Script'

$script:Root        = $PSScriptRoot

$script:ConfigPath  = Join-Path $Root 'config.json'

$script:LogDir      = Join-Path $Root 'logs'

$script:LogPath     = Join-Path $LogDir 'maintenance.log'

$script:DataDir     = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'AutomatedMaintenance'

   # runtime data, out of the script folder
$script:FallbackLogDir = Join-Path $DataDir 'logs'

$script:HotkeyFile  = Join-Path $DataDir 'HotKey.ahk'

                      # generated from the embedded hotkeys
$script:LegacyStateDir = Join-Path $Root 'state'

                           # pre-single-file location (migrated)
$script:StateDir    = Join-Path $DataDir 'state'

$script:StatePath   = Join-Path $StateDir 'state.json'

$script:SessionId   = ([guid]::NewGuid().ToString('N')).Substring(0, 8)

$script:LogHealthy  = $true

$script:LogFailureNotified = $false

$script:LogMutex    = $null

$script:InstanceMutex = $null

# Format (one line per event, UTF-8, appended + closed on every write so it is flushed):
# 2026-12-07T13:00:10.123Z | sess=ab12cd34 | pid=1234 | INFO  | Component | Event | message
function Write-Log {
    param(
        [ValidateSet('DEBUG', 'INFO', 'WARN', 'ERROR', 'CRITICAL')][string]$Level = 'INFO',
        [string]$Component = 'Main',
        [string]$EventName = 'Message',
        [string]$Message = '',
        [System.Management.Automation.ErrorRecord]$ErrorRecord
    )

    $ts = [DateTime]::UtcNow.ToString('yyyy-MM-ddTHH:mm:ss.fffZ')
    $msg = $Message -replace "[\r\n]+", ' '
    if ($ErrorRecord) {
        $msg += " | error=$($ErrorRecord.Exception.GetType().Name): $($ErrorRecord.Exception.Message -replace "[\r\n]+", ' ')"
        if ($ErrorRecord.InvocationInfo) { $msg += " @line $($ErrorRecord.InvocationInfo.ScriptLineNumber)" }
    }
    $line = '{0} | sess={1} | pid={2,-6} | {3,-8} | {4} | {5} | {6}' -f $ts, $script:SessionId, $PID, $Level, $Component, $EventName, $msg

    if ($Diagnostic) {
        $color = switch ($Level) { 'WARN' { 'Yellow' } 'ERROR' { 'Red' } 'CRITICAL' { 'Magenta' } 'DEBUG' { 'DarkGray' } default { 'Gray' } }
        Write-Host $line -ForegroundColor $color
    }

    # Cross-process lock: append mode alone lets two processes write at the same offset.
    if (-not $script:LogMutex) { $script:LogMutex = New-Object System.Threading.Mutex($false, 'Local\AutomatedMaintenanceScriptLog') }
    $haveLogLock = $false
    try { $haveLogLock = $script:LogMutex.WaitOne(3000) }
    catch [System.Threading.AbandonedMutexException] { $haveLogLock = $true }   # previous holder died; we own it now
    try {
        Write-LogLine -Line $line
    }
    finally {
        if ($haveLogLock) { $script:LogMutex.ReleaseMutex() }
    }
    if (-not $haveLogLock) { [Console]::Error.WriteLine('Log lock timed out after 3s; line written without lock') }
}

function Write-LogLine {
    param([string]$Line)
    $line = $Line
    $targets = @($script:LogPath, (Join-Path $script:FallbackLogDir 'maintenance.log'))
    foreach ($target in $targets) {
        for ($attempt = 1; $attempt -le 5; $attempt++) {
            try {
                $dir = Split-Path $target -Parent
                if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
                # FileShare.ReadWrite lets other writers/readers coexist; each call opens, writes, closes (= flushed).
                $fs = [System.IO.File]::Open($target, 'Append', 'Write', 'ReadWrite')
                try {
                    $bytes = [System.Text.Encoding]::UTF8.GetBytes($line + [Environment]::NewLine)
                    $fs.Write($bytes, 0, $bytes.Length)
                    $fs.Flush($true)
                }
                finally { $fs.Dispose() }

                if ($target -ne $script:LogPath -and $script:LogHealthy) {
                    $script:LogHealthy = $false
                }
                return
            }
            catch [System.IO.IOException] {
                Start-Sleep -Milliseconds (50 * $attempt)   # transient lock (another writer) - retry
            }
            catch {
                break   # access denied / path invalid - go to fallback target
            }
        }
    }
    # Both destinations failed: never fail silently.
    $script:LogHealthy = $false
    [Console]::Error.WriteLine("LOGGING FAILED: $line")
}

$script:DefaultConfig = [ordered]@{
    AhkExePath                = ''                              # empty = auto-detect AutoHotkey v2
    AhkScript                 = ''                              # empty = generate from Hotkeys below; or a path to your own .ahk file
    Hotkeys                   = @(                              # each: Hotkey (AutoHotkey v2 key spec), Label, Description, Run [, WorkingDir] or Ahk (raw v2 code)
        [pscustomobject]@{ Hotkey = '<#<!t'; Label = 'Win + Left Alt + T'; Description = 'Open Windows Terminal as Administrator'; Run = '*RunAs wt.exe'; WorkingDir = '' }
        [pscustomobject]@{ Hotkey = '<#<!c'; Label = 'Win + Left Alt + C'; Description = 'Open Command Prompt as Administrator'; Run = '*RunAs cmd.exe'; WorkingDir = '%USERPROFILE%' }
        [pscustomobject]@{ Hotkey = '<#<!p'; Label = 'Win + Left Alt + P'; Description = 'Open PowerShell as Administrator'; Run = '*RunAs pwsh.exe'; WorkingDir = '%USERPROFILE%' }
        [pscustomobject]@{ Hotkey = '<^<!e'; Label = 'Left Ctrl + Left Alt + E'; Description = 'Open Windows Environment Variables'; Run = 'rundll32.exe sysdm.cpl,EditEnvironmentVariables'; WorkingDir = '' }
        [pscustomobject]@{ Hotkey = '<^<!n'; Label = 'Left Ctrl + Left Alt + N'; Description = 'Open Notepad++'; Run = 'C:\Program Files\Notepad++\notepad++.exe'; WorkingDir = '' }
        [pscustomobject]@{ Hotkey = '>^!t'; Label = 'Right Ctrl + Right Alt + T'; Description = 'Open Task Scheduler'; Run = 'taskschd.msc'; WorkingDir = '' }
    )
    LegacyAhkScripts          = @('C:\Scripts\HotKey.ahk', (Join-Path $Root 'HotKey.ahk'))   # old copies to close so hotkeys don't fire twice
    HotkeyStartTimeoutSeconds = 5
    PopupCountdownSeconds     = 10
    WindowAutoCloseSeconds    = 30                              # maintenance window closes this long after a run finishes (0 = never)
    MaintenanceIntervalHours  = 24                              # minimum hours between successful runs (0 = always due)
    TaskOrder                 = @('WindowsUpdate', 'StoreUpdate', 'DriveOptimization', 'QuickHealBooster', 'TempCleanup')   # Temp cleanup last
    DefaultExecutionMode      = 'Visible'                       # Visible | Background
    PreferredHost             = 'PowerShell7'                   # PowerShell7 (falls back to 5.1 automatically if it fails) | WindowsPowerShell
    VisibleHost               = 'WindowsTerminal'               # WindowsTerminal (tab, same look as Win+Alt+T) | Console
    WindowsTerminalPath       = ''                              # empty = %LOCALAPPDATA%\Microsoft\WindowsApps\wt.exe
    TerminalStartTimeoutSeconds = 20                            # then fall back to a console window
    ContinueOnFailure         = $true                           # run remaining tasks after a failure
    PostActionPolicy          = 'RequireSuccess'                # RequireSuccess | IgnoreFailures (cancellations always block)
    PostActionCountdownSeconds = 60                             # visible countdown before shutdown/restart
    CancelGraceSeconds        = 15                              # wait after a cancel request before force-terminating
    SessionFolderRetention    = 10                              # keep this many state\sessions\<id> folders
    LogMaxSizeMB              = 10                              # rotate/prompt when maintenance.log exceeds this
    LogArchiveRetention       = 5                               # archives kept in logs\archive (CRITICAL ones protected 30 days)
    LogPostponeDays           = 7                               # 'Postpone' suppresses the prompt this long
    TaskSettings              = @{}                             # per-task overrides: { "WindowsUpdate": { "TimeoutMinutes": 120, "RetryCount": 1, "RetryDelaySeconds": 60 } }
}

# Every operation has the same interface:
#   Id / Name / Description     identity and display
#   RequiresAdmin / Interactive documented elevation and interaction needs (Interactive forces Visible mode)
#   Worker / WorkerArgs         embedded worker name (this script relaunched with -Worker <name>) and extra arguments
#   TimeoutMinutes, RetryCount, RetryDelaySeconds   defaults; config TaskSettings can override
#   Settings                    worker defaults; config TaskSettings.<Id> overrides; passed as a JSON settings file
#   CancelGraceSeconds          how long a cancelled worker may take to stop safely before its process tree is
#                               force-terminated (0 = config CancelGraceSeconds). Long for tasks that must not be
#                               killed mid-install; overridable via TaskSettings.<Id>.CancelGraceSeconds.
#   Runtime                     'Default' = the PowerShell running this script (pwsh 7 when started by the task);
#                               'WindowsPowerShell' = powershell.exe 5.1 (needed for WinRT, e.g. Windows OCR)
#   Preflight                   optional scriptblock; returns $null when OK or @{ Ok=$false; Outcome='Failed'|'Skipped'; Reason='...' }
# Workers report progress and their result through a status file (see Initialize-WorkerRuntime),
# watch a cancel file for cancellation, and are terminated as a process tree only after a grace period.
# QuickHealBooster drives the Quick Heal UI by OCR + posted clicks (no CLI / UI Automation exists);
# see Invoke-QuickHealBoosterWorker for the calibrated screens and controls.
function New-TaskDefinition {
    param(
        [string]$Id, [string]$Name, [string]$Description, [bool]$RequiresAdmin = $false, [bool]$Interactive = $false,
        [string]$Worker, [string[]]$WorkerArgs = @(), [double]$TimeoutMinutes = 30, [int]$RetryCount = 0,
        [int]$RetryDelaySeconds = 30, [scriptblock]$Preflight = $null, [hashtable]$Settings = @{}, [int]$CancelGraceSeconds = 0,
        [ValidateSet('Default', 'WindowsPowerShell')][string]$Runtime = 'Default'
    )
    [pscustomobject]@{
        Id = $Id; Name = $Name; Description = $Description; RequiresAdmin = $RequiresAdmin; Interactive = $Interactive
        Worker = $Worker; WorkerArgs = $WorkerArgs; TimeoutMinutes = $TimeoutMinutes; RetryCount = $RetryCount
        RetryDelaySeconds = $RetryDelaySeconds; Preflight = $Preflight; Settings = $Settings; CancelGraceSeconds = $CancelGraceSeconds
        Runtime = $Runtime
    }
}

function Get-OrderedTasks {
    # Tasks in the configured order. Unknown ids are dropped (logged); catalog tasks missing from
    # TaskOrder are appended so no operation silently disappears from the window.
    param($Config)
    $ordered = New-Object System.Collections.Generic.List[object]
    foreach ($id in @($Config.TaskOrder)) {
        if ($script:TaskCatalog.Contains([string]$id)) {
            if (-not ($ordered | Where-Object Id -eq $id)) { $ordered.Add($script:TaskCatalog[[string]$id]) }
        }
        else { Write-Log -Level WARN -Component 'Config' -EventName 'UnknownTask' -Message "TaskOrder contains unknown task '$id'; ignored" }
    }
    foreach ($id in $script:TaskCatalog.Keys) {
        if (-not ($ordered | Where-Object Id -eq $id)) {
            Write-Log -Level WARN -Component 'Config' -EventName 'TaskOrderIncomplete' -Message "Task '$id' missing from TaskOrder; appended at the end"
            $ordered.Add($script:TaskCatalog[$id])
        }
    }
    return , $ordered.ToArray()
}

function ConvertTo-HotkeyList {
    # Normalises the Hotkeys setting (objects from JSON or defaults); drops invalid entries with a warning.
    param($Items)
    foreach ($h in @($Items)) {
        if ($null -eq $h) { continue }
        $get = { param($n) if ($h -is [System.Collections.IDictionary]) { $h[$n] } elseif ($h.PSObject.Properties[$n]) { $h.$n } else { $null } }
        $key = [string](& $get 'Hotkey'); $run = [string](& $get 'Run'); $ahk = [string](& $get 'Ahk')
        if (-not $key -or (-not $run -and -not $ahk)) {
            Write-Log -Level WARN -Component 'Config' -EventName 'HotkeyInvalid' -Message "Ignoring hotkey entry without Hotkey and Run/Ahk: $($h | ConvertTo-Json -Compress)"
            continue
        }
        $label = [string](& $get 'Label'); if (-not $label) { $label = $key }
        [pscustomobject]@{ Hotkey = $key; Label = $label; Description = [string](& $get 'Description'); Run = $run; WorkingDir = [string](& $get 'WorkingDir'); Ahk = $ahk }
    }
}

function Export-DefaultConfig {
    # Writes every setting with its default (general + hotkeys + per-task) as config.json.
    param([string]$Path = $script:ConfigPath)
    if (Test-Path -LiteralPath $Path) { throw "$Path already exists; not overwriting it." }
    $out = [ordered]@{
        _about = @(
            'Settings for AutomatedMaintenance.ps1. Every key is optional: a missing key uses the built-in default.',
            'Keys starting with _ are comments. Invalid values are replaced by safe defaults and the correction is logged.',
            'Hotkeys: Hotkey = AutoHotkey v2 key spec (# Win, ! Alt, ^ Ctrl, + Shift, < left, > right); Run = what to start',
            '  (*RunAs prefix = as administrator); WorkingDir optional; %VARIABLES% are expanded; or Ahk = raw AutoHotkey v2 code.',
            'TaskSettings.<task>: TimeoutMinutes, RetryCount, RetryDelaySeconds, CancelGraceSeconds, DryRun and task options.')
    }
    foreach ($k in $script:DefaultConfig.Keys) { if ($k -ne 'TaskSettings') { $out[$k] = $script:DefaultConfig[$k] } }
    $ts = [ordered]@{}
    foreach ($def in $script:TaskCatalog.Values) {
        $t = [ordered]@{ TimeoutMinutes = $def.TimeoutMinutes; RetryCount = $def.RetryCount; RetryDelaySeconds = $def.RetryDelaySeconds }
        if ($def.CancelGraceSeconds -gt 0) { $t.CancelGraceSeconds = $def.CancelGraceSeconds }
        foreach ($sk in ($def.Settings.Keys | Sort-Object)) { $t[$sk] = $def.Settings[$sk] }
        $ts[$def.Id] = $t
    }
    $out.TaskSettings = $ts
    [IO.File]::WriteAllText($Path, ($out | ConvertTo-Json -Depth 8), (New-Object System.Text.UTF8Encoding($false)))
}

function Get-Config {
    $cfg = [ordered]@{}
    foreach ($k in $script:DefaultConfig.Keys) { $cfg[$k] = $script:DefaultConfig[$k] }

    if (-not (Test-Path -LiteralPath $script:ConfigPath)) {
        # No file = built-in defaults (config.json is optional; create it next to the script to override).
        $cfg.Hotkeys = @(ConvertTo-HotkeyList -Items $cfg.Hotkeys); return $cfg
    }

    try {
        $loaded = Get-Content -LiteralPath $script:ConfigPath -Raw | ConvertFrom-Json
    }
    catch {
        Write-Log -Level ERROR -Component 'Config' -EventName 'Malformed' -Message 'config.json could not be parsed; using built-in defaults' -ErrorRecord $_
        $cfg.Hotkeys = @(ConvertTo-HotkeyList -Items $cfg.Hotkeys); return $cfg
    }

    foreach ($p in $loaded.PSObject.Properties) {
        if ($p.Name -like '_*') { continue }   # "_comment" style keys are documentation only
        if ($cfg.Contains($p.Name)) { $cfg[$p.Name] = $p.Value }
        else { Write-Log -Level WARN -Component 'Config' -EventName 'UnknownKey' -Message "Ignoring unknown setting '$($p.Name)'" }
    }

    # Validation: correct invalid values to safe defaults and record the correction.
    $numeric = @{
        HotkeyStartTimeoutSeconds = @(1, 60); PopupCountdownSeconds = @(1, 300); MaintenanceIntervalHours = @(1, 8760)
        PostActionCountdownSeconds = @(0, 3600); CancelGraceSeconds = @(1, 300); SessionFolderRetention = @(1, 100)
        TerminalStartTimeoutSeconds = @(3, 120); WindowAutoCloseSeconds = @(0, 3600); LogMaxSizeMB = @(1, 1000); LogArchiveRetention = @(1, 100); LogPostponeDays = @(1, 90)
    }
    foreach ($k in $numeric.Keys) {
        $v = 0
        if (-not [double]::TryParse([string]$cfg[$k], [ref]$v) -or $v -lt $numeric[$k][0] -or $v -gt $numeric[$k][1]) {
            Write-Log -Level WARN -Component 'Config' -EventName 'Corrected' -Message "$k='$($cfg[$k])' is invalid; using default $($script:DefaultConfig[$k])"
            $cfg[$k] = $script:DefaultConfig[$k]
        }
        else { $cfg[$k] = $v }
    }
    $cfg.LegacyAhkScripts = @($cfg.LegacyAhkScripts | Where-Object { $_ })
    $cfg.TaskOrder = @($cfg.TaskOrder | Where-Object { $_ } | ForEach-Object { [string]$_ })
    if ($cfg.DefaultExecutionMode -notin 'Visible', 'Background') {
        Write-Log -Level WARN -Component 'Config' -EventName 'Corrected' -Message "DefaultExecutionMode='$($cfg.DefaultExecutionMode)' is invalid; using Visible"
        $cfg.DefaultExecutionMode = 'Visible'
    }
    if ($cfg.PreferredHost -notin 'PowerShell7', 'WindowsPowerShell') {
        Write-Log -Level WARN -Component 'Config' -EventName 'Corrected' -Message "PreferredHost='$($cfg.PreferredHost)' is invalid; using PowerShell7"
        $cfg.PreferredHost = 'PowerShell7'
    }
    if ($cfg.VisibleHost -notin 'WindowsTerminal', 'Console') {
        Write-Log -Level WARN -Component 'Config' -EventName 'Corrected' -Message "VisibleHost='$($cfg.VisibleHost)' is invalid; using WindowsTerminal"
        $cfg.VisibleHost = 'WindowsTerminal'
    }
    if ($cfg.PostActionPolicy -notin 'RequireSuccess', 'IgnoreFailures') {
        Write-Log -Level WARN -Component 'Config' -EventName 'Corrected' -Message "PostActionPolicy='$($cfg.PostActionPolicy)' is invalid; using RequireSuccess"
        $cfg.PostActionPolicy = 'RequireSuccess'
    }
    if ($cfg.ContinueOnFailure -isnot [bool]) {
        Write-Log -Level WARN -Component 'Config' -EventName 'Corrected' -Message "ContinueOnFailure='$($cfg.ContinueOnFailure)' is not true/false; using true"
        $cfg.ContinueOnFailure = $true
    }
    if ($null -eq $cfg.TaskSettings) { $cfg.TaskSettings = @{} }
    $cfg.Hotkeys = @(ConvertTo-HotkeyList -Items $cfg.Hotkeys)
    return $cfg
}

# Checked once per start (never per write). Over LogMaxSizeMB:
#   interactive  -> dialog: Archive / Compress & clear / Postpone (60 s without an answer = Archive)
#   otherwise    -> automatic Archive
# Archive  = move maintenance.log to logs\archive\maintenance-<utc>[-critical].log
# Compress = same, zipped (.zip). Either way the old log is preserved before a fresh one starts.
# Retention keeps the newest LogArchiveRetention archives; archives holding CRITICAL events are
# never pruned within 30 days, so the only copy of a serious failure is not lost.
function Test-LogRotationDue {
    param($Config, $State, [DateTime]$NowUtc = [DateTime]::UtcNow, [string]$Path = $script:LogPath)
    if (-not (Test-Path -LiteralPath $Path)) { return $false }
    $sizeMB = (Get-Item -LiteralPath $Path).Length / 1MB
    if ($sizeMB -le [double]$Config.LogMaxSizeMB) { return $false }
    $until = if ($State -and $State.Contains('LogPostponedUntilUtc')) { ConvertTo-UtcDate $State.LogPostponedUntilUtc } else { $null }
    if ($until -and $NowUtc -lt $until) { return $false }
    return $true
}

function Invoke-LogRotation {
    # Returns the archive path, or $null if nothing was rotated.
    param([ValidateSet('Archive', 'Compress')][string]$Choice, $Config, [string]$Reason, [string]$Path = $script:LogPath)
    if (-not (Test-Path -LiteralPath $Path)) { return $null }
    $dir = Join-Path (Split-Path $Path -Parent) 'archive'
    New-Item -ItemType Directory -Path $dir -Force | Out-Null
    if (-not $script:LogMutex) { $script:LogMutex = New-Object System.Threading.Mutex($false, 'Local\AutomatedMaintenanceScriptLog') }
    $locked = $false
    try { $locked = $script:LogMutex.WaitOne(10000) } catch [System.Threading.AbandonedMutexException] { $locked = $true }
    $archive = $null; $sizeMB = 0
    try {
        $sizeMB = [math]::Round((Get-Item -LiteralPath $Path).Length / 1MB, 1)
        $critical = [bool](Select-String -LiteralPath $Path -Pattern '\| CRITICAL \|' -SimpleMatch:$false -Quiet)
        $stamp = [DateTime]::UtcNow.ToString('yyyyMMddTHHmmssZ')
        $base = Join-Path $dir ("maintenance-{0}{1}" -f $stamp, $(if ($critical) { '-critical' } else { '' }))
        if ($Choice -eq 'Compress') {
            $archive = "$base.zip"
            Compress-Archive -LiteralPath $Path -DestinationPath $archive -CompressionLevel Optimal
            if (-not (Test-Path -LiteralPath $archive)) { throw 'archive was not created' }
            Remove-Item -LiteralPath $Path -Force
        }
        else {
            $archive = "$base.log"
            Move-Item -LiteralPath $Path -Destination $archive
        }
    }
    catch {
        $archive = $null
        $err = $_
    }
    finally { if ($locked) { $script:LogMutex.ReleaseMutex() } }
    if (-not $archive) {
        Write-Log -Level ERROR -Component 'Log' -EventName 'RotationFailed' -Message "Log rotation ($Choice) failed; log left in place" -ErrorRecord $err
        return $null
    }
    # First lines of the fresh log identify the rotation.
    Write-Log -Component 'Log' -EventName 'LogRotated' -Message ("New log started. Previous log ({0} MB) {1} to {2}. Reason: {3}" -f $sizeMB, $(if ($Choice -eq 'Compress') { 'compressed' } else { 'archived' }), $archive, $Reason)
    Remove-OldLogArchives -Config $Config -Directory $dir
    return $archive
}

function Remove-OldLogArchives {
    param($Config, [string]$Directory)
    $keep = [int]$Config.LogArchiveRetention
    $all = @(Get-ChildItem -LiteralPath $Directory -File -Filter 'maintenance-*' -ErrorAction SilentlyContinue | Sort-Object LastWriteTimeUtc -Descending)
    foreach ($a in @($all | Select-Object -Skip $keep)) {
        if ($a.Name -match '-critical' -and $a.LastWriteTimeUtc -gt [DateTime]::UtcNow.AddDays(-30)) {
            Write-Log -Component 'Log' -EventName 'ArchiveKept' -Message "Keeping $($a.Name) beyond retention: contains CRITICAL events (< 30 days old)"
            continue
        }
        try { Remove-Item -LiteralPath $a.FullName -Force; Write-Log -Component 'Log' -EventName 'ArchiveRemoved' -Message "Retention: removed $($a.Name)" }
        catch { Write-Log -Level WARN -Component 'Log' -EventName 'ArchiveRemoveFailed' -Message $a.Name -ErrorRecord $_ }
    }
}

function Invoke-LogMaintenance {
    # Called once at startup. Never throws (log management must not block hotkeys or maintenance).
    param($Config, $State, [switch]$Interactive)
    try {
        if (-not (Test-LogRotationDue -Config $Config -State $State)) { return }
        $sizeMB = (Get-Item -LiteralPath $script:LogPath).Length / 1MB
        Write-Log -Level WARN -Component 'Log' -EventName 'SizeThreshold' -Message ("maintenance.log is {0:N1} MB (limit {1} MB)" -f $sizeMB, $Config.LogMaxSizeMB)
        $choice = if ($Interactive) { Show-LogSizePrompt -SizeMB $sizeMB -Config $Config } else { 'Archive' }
        Write-Log -Component 'Log' -EventName 'RotationChoice' -Message "$(if ($Interactive) { 'User chose' } else { 'Automatic (non-interactive)' }): $choice"
        if ($choice -eq 'Postpone') {
            $State.LogPostponedUntilUtc = [DateTime]::UtcNow.AddDays([double]$Config.LogPostponeDays).ToString('o')
            [void](Save-State -State $State)
            return
        }
        $State.LogPostponedUntilUtc = $null
        [void](Invoke-LogRotation -Choice $choice -Config $Config -Reason $(if ($Interactive) { "user chose $choice" } else { 'automatic rotation (non-interactive start)' }))
        [void](Save-State -State $State)
    }
    catch { Write-Log -Level ERROR -Component 'Log' -EventName 'LogMaintenanceFailed' -Message 'Log size check failed; continuing' -ErrorRecord $_ }
}

# All timestamps are stored as UTC ISO 8601 strings ("o" format).
# Scheduling uses ONLY LastSuccessUtc. Skips, dismissals, cancellations and failures
# never move it, so an unsuccessful run cannot postpone maintenance by another interval.
#
# Schema (v1):
#   SchemaVersion    1
#   LastSuccessUtc   last fully successful maintenance completion (null = never)
#   LastStartUtc     start of the most recent maintenance session
#   LastAttemptUtc   end (or interruption) of the most recent maintenance session
#   LastStatus       Never | Succeeded | PartiallyCompleted | Cancelled | Failed | Interrupted
#   CurrentSession   non-null only while a maintenance session is running
#                    { SessionId, StartedUtc, Status, SelectedTasks[], Tasks{ id: { Status, ... } } }
#   LastSession      the most recently finished CurrentSession
#   LastPrompt       { Utc, SessionId, Outcome }  e.g. AutoDismissed / Dismissed / Skipped
#   History          last N notable events (recoveries, corruption) - capped
$script:StateHistoryLimit = 25

$script:FutureToleranceMinutes = 5

function New-DefaultState {
    [ordered]@{
        SchemaVersion  = 1
        LastSuccessUtc = $null
        LastStartUtc   = $null
        LastAttemptUtc = $null
        LastStatus     = 'Never'
        CurrentSession = $null
        LastSession    = $null
        LastPrompt     = $null
        LogPostponedUntilUtc = $null
        History        = @()
    }
}

function ConvertTo-UtcDate {
    # Accepts a DateTime (PS 7 auto-converts ISO strings in JSON) or a string (PS 5.1). Returns $null if invalid.
    param($Value)
    if ($null -eq $Value -or ($Value -is [string] -and -not $Value)) { return $null }
    if ($Value -is [DateTime]) {
        if ($Value.Kind -eq [DateTimeKind]::Unspecified) { return [DateTime]::SpecifyKind($Value, 'Utc') }
        return $Value.ToUniversalTime()
    }
    $parsed = [DateTime]::MinValue
    $styles = [Globalization.DateTimeStyles]::AdjustToUniversal -bor [Globalization.DateTimeStyles]::AssumeUniversal
    if ([DateTime]::TryParse([string]$Value, [Globalization.CultureInfo]::InvariantCulture, $styles, [ref]$parsed)) { return $parsed }
    return $null
}

function Format-UtcDate {
    param([Nullable[DateTime]]$Value)
    if ($null -eq $Value) { return $null }
    ([DateTime]$Value).ToUniversalTime().ToString('o')
}

function ConvertTo-OrderedState {
    # Merge a loaded JSON object onto the default shape so missing keys never break callers.
    param($Loaded)
    $state = New-DefaultState
    foreach ($p in $Loaded.PSObject.Properties) { $state[$p.Name] = $p.Value }
    foreach ($k in 'LastSuccessUtc', 'LastStartUtc', 'LastAttemptUtc') {
        if ($null -ne $state[$k]) { $state[$k] = Format-UtcDate (ConvertTo-UtcDate $state[$k]) }
    }
    $state.History = @($state.History | Where-Object { $null -ne $_ })
    return $state
}

function Add-StateHistory {
    param($State, [string]$EventName, [string]$Message)
    $entry = [ordered]@{ Utc = [DateTime]::UtcNow.ToString('o'); SessionId = $script:SessionId; Event = $EventName; Message = $Message }
    $State.History = @(@($State.History) + $entry | Select-Object -Last $script:StateHistoryLimit)
}

function Move-LegacyState {
    # One-time: state used to live in <script folder>\state. Copy it to the data folder if the new one is empty.
    foreach ($name in 'state.json', 'state.json.bak') {
        $old = Join-Path $script:LegacyStateDir $name
        $new = Join-Path $script:StateDir $name
        if ((Test-Path -LiteralPath $old) -and -not (Test-Path -LiteralPath $new)) {
            New-Item -ItemType Directory -Path $script:StateDir -Force | Out-Null
            Copy-Item -LiteralPath $old -Destination $new
            Write-Log -Component 'State' -EventName 'Migrated' -Message "Copied $old to $new"
        }
    }
}

function Read-State {
    param([string]$Path = $script:StatePath)

    if (-not (Test-Path -LiteralPath $Path)) {
        Write-Log -Component 'State' -EventName 'Missing' -Message "No state file at $Path; treating maintenance as never completed"
        return New-DefaultState
    }

    try {
        $raw = [System.IO.File]::ReadAllText($Path, [System.Text.Encoding]::UTF8)
        if (-not $raw.Trim()) { throw 'State file is empty' }
        $loaded = $raw | ConvertFrom-Json
        if ($null -eq $loaded -or $null -eq $loaded.PSObject.Properties['SchemaVersion']) { throw 'State file has no SchemaVersion' }
        return ConvertTo-OrderedState $loaded
    }
    catch {
        $err = $_
        Write-Log -Level ERROR -Component 'State' -EventName 'Corrupt' -Message "State file unreadable or invalid; recovering with defaults (maintenance will be treated as due)" -ErrorRecord $err
        $state = New-DefaultState
        try {
            $copy = '{0}.corrupt-{1}' -f $Path, [DateTime]::UtcNow.ToString('yyyyMMddTHHmmssZ')
            Copy-Item -LiteralPath $Path -Destination $copy -Force
            Write-Log -Level WARN -Component 'State' -EventName 'CorruptPreserved' -Message "Corrupt state preserved as $copy"
            Add-StateHistory $state 'StateRecovered' "Corrupt state file preserved as $(Split-Path $copy -Leaf)"
        }
        catch { Write-Log -Level ERROR -Component 'State' -EventName 'CorruptCopyFailed' -Message 'Could not preserve corrupt state file' -ErrorRecord $_ }
        # A backup from the last good atomic write may exist; use its LastSuccessUtc only if it is valid.
        $bak = "$Path.bak"
        if (Test-Path -LiteralPath $bak) {
            try {
                $fromBak = ConvertTo-OrderedState ([System.IO.File]::ReadAllText($bak, [System.Text.Encoding]::UTF8) | ConvertFrom-Json)
                Write-Log -Level WARN -Component 'State' -EventName 'RestoredFromBackup' -Message "Restored state from $bak (LastSuccessUtc=$($fromBak.LastSuccessUtc))"
                $fromBak.History = $state.History
                Add-StateHistory $fromBak 'StateRestoredFromBackup' 'Primary state file was corrupt; restored previous version'
                return $fromBak
            }
            catch { Write-Log -Level WARN -Component 'State' -EventName 'BackupUnusable' -Message "Backup $bak is also unreadable" -ErrorRecord $_ }
        }
        return $state
    }
}

function Save-State {
    # Atomic: write temp file -> verify it parses -> File.Replace (keeps previous as .bak).
    param($State, [string]$Path = $script:StatePath)
    $tmp = "$Path.tmp"
    try {
        $dir = Split-Path $Path -Parent
        if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }

        $json = $State | ConvertTo-Json -Depth 10
        $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
        $fs = [System.IO.File]::Open($tmp, 'Create', 'Write', 'None')
        try {
            $bytes = $utf8NoBom.GetBytes($json)
            $fs.Write($bytes, 0, $bytes.Length)
            $fs.Flush($true)   # force to disk before swapping
        }
        finally { $fs.Dispose() }

        $check = [System.IO.File]::ReadAllText($tmp, $utf8NoBom) | ConvertFrom-Json
        if ($null -eq $check.PSObject.Properties['SchemaVersion']) { throw 'Verification of temporary state file failed' }

        if (Test-Path -LiteralPath $Path) { [System.IO.File]::Replace($tmp, $Path, "$Path.bak") }
        else { [System.IO.File]::Move($tmp, $Path) }
        return $true
    }
    catch {
        Write-Log -Level ERROR -Component 'State' -EventName 'SaveFailed' -Message "Could not save state to $Path; previous state file left unchanged" -ErrorRecord $_
        if (Test-Path -LiteralPath $tmp) {
            try { Remove-Item -LiteralPath $tmp -Force } catch { Write-Log -Level WARN -Component 'State' -EventName 'TempCleanupFailed' -Message $tmp -ErrorRecord $_ }
        }
        return $false
    }
}

function Repair-InterruptedSession {
    # Called at startup while holding the single-instance lock, so any session still marked
    # running belongs to a process that died (crash, forced kill, power loss, logoff).
    param($State)
    $cs = $State.CurrentSession
    if ($null -eq $cs) { return $false }

    if ($cs -is [System.Collections.IDictionary]) { $cs = [pscustomobject]$cs }
    $getProp = { param($o, $n) if ($o -is [System.Collections.IDictionary]) { $o[$n] } elseif ($o.PSObject.Properties[$n]) { $o.$n } else { $null } }

    $unfinished = @()
    $tasks = & $getProp $cs 'Tasks'
    if ($tasks) {
        $pairs = if ($tasks -is [System.Collections.IDictionary]) { @($tasks.GetEnumerator() | ForEach-Object { @{ Name = $_.Key; Value = $_.Value } }) }
                 else { @($tasks.PSObject.Properties | ForEach-Object { @{ Name = $_.Name; Value = $_.Value } }) }
        foreach ($t in $pairs) {
            $status = & $getProp $t.Value 'Status'
            if ($status -notin 'Succeeded', 'Failed', 'TimedOut', 'Skipped', 'Cancelled') {
                $unfinished += "$($t.Name)=$(if ($status) { $status } else { 'Unknown' })"
                if ($t.Value -is [System.Collections.IDictionary]) { $t.Value['Status'] = 'Interrupted' }
                else { $t.Value | Add-Member -NotePropertyName Status -NotePropertyValue 'Interrupted' -Force }
            }
        }
    }
    $cs | Add-Member -NotePropertyName Status -NotePropertyValue 'Interrupted' -Force
    $State.LastSession = $cs
    $State.CurrentSession = $null
    $State.LastStatus = 'Interrupted'
    $State.LastAttemptUtc = [DateTime]::UtcNow.ToString('o')
    $msg = "Previous maintenance session $(& $getProp $cs 'SessionId') (started $(& $getProp $cs 'StartedUtc')) did not finish. Unfinished tasks: $(if ($unfinished) { $unfinished -join ', ' } else { 'none recorded' }). These will NOT be retried automatically."
    Write-Log -Level WARN -Component 'State' -EventName 'InterruptedSessionRecovered' -Message $msg
    Add-StateHistory $State 'InterruptedSessionRecovered' $msg
    return $true
}

function Get-MaintenanceSchedule {
    param($State, [double]$IntervalHours, [DateTime]$NowUtc = [DateTime]::UtcNow)

    $last = ConvertTo-UtcDate $State.LastSuccessUtc
    $result = [ordered]@{
        Due             = $true
        Reason          = ''
        LastSuccessUtc  = $last
        NextEligibleUtc = $null
        Remaining       = [TimeSpan]::Zero
        IntervalHours   = $IntervalHours
    }

    if ($null -eq $last) {
        $result.Reason = if ($null -ne $State.LastSuccessUtc -and "$($State.LastSuccessUtc)") { 'Last success timestamp is invalid' } else { 'No successful maintenance recorded' }
    }
    elseif ($last -gt $NowUtc.AddMinutes($script:FutureToleranceMinutes)) {
        # Clock moved backwards or the file was edited: don't let a future date suppress maintenance.
        $result.Reason = "Last success timestamp $($last.ToString('o')) is in the future (clock change?)"
    }
    else {
        $next = $last.AddHours($IntervalHours)
        $result.NextEligibleUtc = $next
        if ($NowUtc -ge $next) {
            $result.Reason = "Last success was {0:N1} hours ago (interval {1}h)" -f ($NowUtc - $last).TotalHours, $IntervalHours
        }
        else {
            $result.Due = $false
            $result.Remaining = $next - $NowUtc
            $result.Reason = "Completed {0:N1} hours ago; next due in {1:N1} hours" -f ($NowUtc - $last).TotalHours, $result.Remaining.TotalHours
        }
    }
    return [pscustomobject]$result
}

function Format-LocalTime {
    param([Nullable[DateTime]]$Utc)
    if ($null -eq $Utc) { return 'never' }
    ([DateTime]$Utc).ToLocalTime().ToString('ddd dd MMM yyyy, h:mm tt')
}

function Enter-SingleInstance {
    # Local\ = per logon session, so another user's session cannot block this one.
    $script:InstanceMutex = New-Object System.Threading.Mutex($false, 'Local\AutomatedMaintenanceScript')
    try {
        return $script:InstanceMutex.WaitOne(0)
    }
    catch [System.Threading.AbandonedMutexException] {
        Write-Log -Level WARN -Component 'Startup' -EventName 'AbandonedLock' -Message 'Previous instance exited without releasing the lock; taking it over'
        return $true
    }
}

function Exit-SingleInstance {
    if ($script:InstanceMutex) {
        try { $script:InstanceMutex.ReleaseMutex() } catch { Write-Log -Level DEBUG -Component 'Startup' -EventName 'LockRelease' -Message 'Lock was not held (intentionally ignored)' }
        $script:InstanceMutex.Dispose()
    }
}

# One reusable engine for every task. It is a non-blocking state machine advanced by
# Step-MaintenanceSession (called from a 300 ms GUI timer, or a loop in tests), so the GUI
# stays responsive and cancellation is always possible.
#
# Per-task states:  Pending -> Validating -> Starting -> Running -> [CancellationRequested -> Cancelling]
#                   -> exactly one terminal outcome: Succeeded | Failed | TimedOut | Skipped | Cancelled
#                   (cleanup and finalization are logged as part of reaching the terminal outcome)
# Persisted after every transition in state.json (CurrentSession), so a crash is recoverable.
#
# Session outcome:  Succeeded           every task Succeeded/Skipped and at least one Succeeded
#                   PartiallyCompleted  some succeeded, some failed/timed out/cancelled
#                   Failed              nothing succeeded
#                   Cancelled           user pressed Stop Maintenance
# Only "Succeeded" updates LastSuccessUtc.
#
# Retry: only when the worker marks a failure Retryable, never after cancel/timeout/stop.
# Shutdown/Restart: only after the session is finalized, if PostActionPolicy allows it, never
# after a cancellation or Stop, and only after a visible countdown that can be cancelled.
$script:Run = $null

$script:TerminalStatuses = @('Succeeded', 'Failed', 'TimedOut', 'Skipped', 'Cancelled')

$script:SimulatePostActions = $false

$script:TestMode = $false

$script:ConsoleKeys = $false

$script:CtrlCExitCode = -1073741510

function Get-TaskSetting {
    # Per-task override from config TaskSettings, validated; otherwise the catalog default.
    param($Config, [string]$TaskId, [string]$Name, [double]$Default, [double]$Min, [double]$Max)
    $ts = $Config.TaskSettings
    if (-not $ts) { return $Default }
    $entry = if ($ts -is [System.Collections.IDictionary]) { $ts[$TaskId] } elseif ($ts.PSObject.Properties[$TaskId]) { $ts.$TaskId } else { $null }
    if (-not $entry) { return $Default }
    $raw = if ($entry -is [System.Collections.IDictionary]) { $entry[$Name] } elseif ($entry.PSObject.Properties[$Name]) { $entry.$Name } else { $null }
    if ($null -eq $raw) { return $Default }
    $d = 0
    if ([double]::TryParse([string]$raw, [ref]$d) -and $d -ge $Min -and $d -le $Max) { return $d }
    Write-Log -Level WARN -Component 'Config' -EventName 'Corrected' -Message "TaskSettings.$TaskId.$Name='$raw' is invalid; using $Default"
    return $Default
}

function Get-TaskWorkerSettings {
    # Catalog defaults overlaid with config TaskSettings.<Id> (runner-only keys removed). Workers validate values.
    param($Config, $Definition)
    $merged = [ordered]@{}
    if ($Definition.Settings) { foreach ($k in $Definition.Settings.Keys) { $merged[$k] = $Definition.Settings[$k] } }
    $ts = $Config.TaskSettings
    $entry = $null
    if ($ts -is [System.Collections.IDictionary]) { $entry = $ts[$Definition.Id] }
    elseif ($ts -and $ts.PSObject.Properties[$Definition.Id]) { $entry = $ts.($Definition.Id) }
    if ($entry) {
        $pairs = if ($entry -is [System.Collections.IDictionary]) { $entry.GetEnumerator() | ForEach-Object { @{ Name = $_.Key; Value = $_.Value } } }
                 else { $entry.PSObject.Properties | ForEach-Object { @{ Name = $_.Name; Value = $_.Value } } }
        foreach ($p in $pairs) { if ($p.Name -notin 'TimeoutMinutes', 'RetryCount', 'RetryDelaySeconds') { $merged[$p.Name] = $p.Value } }
    }
    return $merged
}

function Get-SelfPath { if ($PSCommandPath) { $PSCommandPath } else { Join-Path $script:Root 'AutomatedMaintenance.ps1' } }

function Save-RunState { [void](Save-State -State $script:Run.State) }

function Set-TaskStatus {
    param([string]$TaskId, [string]$Status, [string]$Detail)
    $t = $script:Run.Session.Tasks[$TaskId]
    $old = $t.Status
    $t.Status = $Status
    if ($PSBoundParameters.ContainsKey('Detail')) { $t.Detail = $Detail }
    $level = if ($Status -in 'Failed', 'TimedOut') { 'ERROR' } elseif ($Status -in 'Cancelled', 'CancellationRequested', 'Cancelling') { 'WARN' } else { 'INFO' }
    Write-Log -Level $level -Component $TaskId -EventName "State:$Status" -Message ("{0} -> {1}{2}" -f $old, $Status, $(if ($Detail) { ": $Detail" }))
    Save-RunState
}

function Start-MaintenanceSession {
    param([string[]]$TaskIds, [string]$Mode, [string]$Action, $Config, $State, $Catalog)
    $nowIso = [DateTime]::UtcNow.ToString('o')
    $tasks = [ordered]@{}
    foreach ($id in $TaskIds) {
        $tasks[$id] = [ordered]@{
            Name = $Catalog[$id].Name; Status = 'Pending'; Attempts = 0; StartedUtc = $null; EndedUtc = $null
            ExitCode = $null; Detail = ''; RebootRequired = $false; Pid = $null
        }
    }
    $session = [ordered]@{
        SessionId = $script:SessionId; StartedUtc = $nowIso; EndedUtc = $null; Status = 'Running'
        Action = $Action; Mode = $Mode; SelectedTasks = @($TaskIds); Tasks = $tasks
        StopRequested = $false; StopReason = $null; RebootRequired = $false; Summary = ''; PostAction = $null
        TestMode = [bool]$script:TestMode
    }
    $State.CurrentSession = $session
    $State.LastStartUtc = $nowIso

    $sessionDir = Join-Path (Join-Path (Split-Path $script:StatePath -Parent) 'sessions') $script:SessionId
    New-Item -ItemType Directory -Path $sessionDir -Force | Out-Null

    $script:Run = @{
        Session = $session; State = $State; Config = $Config; Catalog = $Catalog
        Queue = @($TaskIds); Index = 0; Current = $null; RetryWait = $null; PostCountdown = $null
        Finalized = $false; Done = $false; SessionDir = $sessionDir
        Grace = [double]$Config.CancelGraceSeconds
    }
    Write-Log -Component 'Runner' -EventName 'SessionStart' -Message "Action=$Action Mode=$Mode Tasks=$($TaskIds -join ',') Dir=$sessionDir$(if ($script:TestMode) { ' [TEST MODE]' })"
    Save-RunState
}

function Step-MaintenanceSession {
    # Advances the session by one step. Returns $true while there is more to do.
    $r = $script:Run
    if ($null -eq $r -or $r.Done) { return $false }
    $now = [DateTime]::UtcNow

    if ($r.Current) { Step-CurrentTask; return $true }

    if ($r.RetryWait) {
        if ($now -lt $r.RetryWait.Until) { return $true }
        $id = $r.RetryWait.TaskId
        $r.RetryWait = $null
        Start-TaskAttempt -TaskId $id
        return $true
    }

    if ($r.Finalized) {
        if ($r.PostCountdown -and $now -ge $r.PostCountdown.Until) {
            $kind = $r.PostCountdown.Kind
            $r.PostCountdown = $null
            Invoke-PostAction -Kind $kind
        }
        if (-not $r.PostCountdown) { $r.Done = $true; return $false }
        return $true
    }

    if ($r.Session.StopRequested -or $r.Index -ge $r.Queue.Count) {
        for ($i = $r.Index; $i -lt $r.Queue.Count; $i++) {
            $id = $r.Queue[$i]
            if ($r.Session.Tasks[$id].Status -eq 'Pending') {
                Set-TaskStatus -TaskId $id -Status 'Skipped' -Detail "Not started: maintenance stopped ($($r.Session.StopReason))"
            }
        }
        $r.Index = $r.Queue.Count
        Complete-MaintenanceSession
        return $true
    }

    Start-MaintenanceTask -TaskId $r.Queue[$r.Index]
    return $true
}

function Test-TaskPreflight {
    param($Definition)
    if (-not $script:WorkerFunctions.Contains([string]$Definition.Worker)) {
        return @{ Ok = $false; Outcome = 'Failed'; Reason = "Unknown worker '$($Definition.Worker)' (this task is not implemented yet)" }
    }
    if ($Definition.RequiresAdmin -and -not (Test-IsAdmin)) {
        return @{ Ok = $false; Outcome = 'Failed'; Reason = 'Requires administrator rights. Run through the scheduled task or an elevated PowerShell.' }
    }
    if ($Definition.Preflight) {
        $res = & $Definition.Preflight
        if ($res -and -not $res.Ok) { return $res }
    }
    return @{ Ok = $true }
}

function Start-MaintenanceTask {
    param([string]$TaskId)
    $r = $script:Run
    $r.Session.Tasks[$TaskId].StartedUtc = [DateTime]::UtcNow.ToString('o')
    Set-TaskStatus -TaskId $TaskId -Status 'Validating'
    try { $pf = Test-TaskPreflight $r.Catalog[$TaskId] }
    catch { $pf = @{ Ok = $false; Outcome = 'Failed'; Reason = "Preflight error: $($_.Exception.Message)" } }
    if (-not $pf.Ok) {
        Complete-MaintenanceTask -TaskId $TaskId -Outcome $pf.Outcome -Detail $pf.Reason
        return
    }
    Start-TaskAttempt -TaskId $TaskId
}

function Start-TaskAttempt {
    param([string]$TaskId)
    $r = $script:Run
    $def = $r.Catalog[$TaskId]
    $t = $r.Session.Tasks[$TaskId]
    $t.Attempts++
    $attempt = $t.Attempts
    $mode = if ($def.Interactive) { 'Visible' } else { $r.Session.Mode }
    $settingsFile = Join-Path $r.SessionDir "$TaskId.settings.json"
    (Get-TaskWorkerSettings -Config $r.Config -Definition $def | ConvertTo-Json -Depth 6) | Set-Content -LiteralPath $settingsFile -Encoding UTF8
    $timeoutMin = Get-TaskSetting -Config $r.Config -TaskId $TaskId -Name 'TimeoutMinutes' -Default $def.TimeoutMinutes -Min 0.1 -Max 1440

    $hostKind = if ($mode -eq 'Visible') { Get-PlatformVisibleHost -Config $r.Config -TaskId $TaskId } else { 'Hidden' }
    Set-TaskStatus -TaskId $TaskId -Status 'Starting' -Detail "Attempt $attempt ($mode, $hostKind)"

    $nowUtc = [DateTime]::UtcNow
    $r.Current = @{
        TaskId = $TaskId; Attempt = $attempt; Mode = $mode; SettingsFile = $settingsFile
        Proc = $null; Pid = $null; ProcStart = $null; Host = $null; Launcher = $null
        AwaitingStart = $false; LaunchDeadline = $null; StartPid = $null; StartUtc = $null
        AttemptStartUtc = $nowUtc; Deadline = $nowUtc.AddMinutes($timeoutMin); TimeoutMinutes = $timeoutMin
        StatusFile = $null; CancelFile = $null; Offset = [long]0; Partial = ''
        Result = $null; LastMessage = ''; Percent = $null
        CancelReason = $null; CancelRequestedUtc = $null; ForceKilled = $false; ForceKilledUtc = $null
        Grace = $(if ($def.CancelGraceSeconds -gt 0) { Get-TaskSetting -Config $r.Config -TaskId $TaskId -Name 'CancelGraceSeconds' -Default $def.CancelGraceSeconds -Min 1 -Max 3600 } else { Get-TaskSetting -Config $r.Config -TaskId $TaskId -Name 'CancelGraceSeconds' -Default $r.Grace -Min 1 -Max 3600 })
    }
    Start-WorkerProcess -HostKind $hostKind
}

function Start-WorkerProcess {
    # Launches the worker for $script:Run.Current on the given host:
    #   Hidden          no window (Background mode); we own the process directly
    #   Console         classic console window; we own the process directly
    #   WindowsTerminal a tab in the "AutomatedMaintenance" Windows Terminal window (same look as
    #                   Win+Alt+T). wt.exe only relays the request and exits, so the worker reports
    #                   its own PID in a "start" record and the runner attaches to that process.
    # Each host attempt gets its own status and cancel files, so a late-starting worker from an
    # abandoned launch can never be confused with the current one (it sees its cancel file and exits).
    param([ValidateSet('Hidden', 'Console', 'WindowsTerminal')][string]$HostKind)
    $r = $script:Run
    $c = $r.Current
    $id = $c.TaskId
    $def = $r.Catalog[$id]
    $suffix = if ($HostKind -eq 'Console' -and $c.Host -eq 'WindowsTerminal') { '.console' } else { '' }
    $c.StatusFile = Join-Path $r.SessionDir "$id.attempt$($c.Attempt)$suffix.status.jsonl"
    $c.CancelFile = Join-Path $r.SessionDir "$id.attempt$($c.Attempt)$suffix.cancel"
    $c.Offset = [long]0; $c.Partial = ''; $c.Result = $null; $c.StartPid = $null
    if (Test-Path -LiteralPath $c.CancelFile) { Remove-Item -LiteralPath $c.CancelFile -Force }
    $c.Host = $HostKind
    # Only a Windows Terminal launch waits for the worker's start record. Any other host is owned
    # directly, so this must be cleared (a stale flag would relaunch the worker on every tick).
    $c.AwaitingStart = $false
    $c.LaunchDeadline = $null

    $argList = @('-File', (Get-SelfPath), '-Worker', $def.Worker,
        '-StatusFile', $c.StatusFile, '-CancelFile', $c.CancelFile, '-TaskName', $def.Name, '-Mode', $c.Mode,
        '-WorkDir', $r.SessionDir, '-SettingsFile', $c.SettingsFile) + @($def.WorkerArgs)

    try {
        $launch = Invoke-PlatformWorkerLaunch -HostKind $HostKind -Runtime $def.Runtime -ArgumentList $argList `
            -WorkingDirectory $r.SessionDir -Title ("Maintenance - " + $def.Name)
        $proc = $launch.Process
    }
    catch {
        Write-Log -Level ERROR -Component $id -EventName 'LaunchFailed' -Message "Could not start worker ($HostKind)" -ErrorRecord $_
        if ($HostKind -eq 'WindowsTerminal') { Start-WorkerProcess -HostKind Console; return }
        $r.Current = $null
        Complete-MaintenanceTask -TaskId $id -Outcome 'Failed' -Detail "Could not start worker: $($_.Exception.Message)"
        return
    }

    if ($launch.Deferred) {
        # The launcher (e.g. wt.exe) only relays the request: wait for the worker's own "start" record.
        $c.Launcher = $proc
        $c.AwaitingStart = $true
        $c.LaunchDeadline = [DateTime]::UtcNow.AddSeconds([double]$r.Config.TerminalStartTimeoutSeconds)
        Write-Log -Component $id -EventName 'Launched' -Message "Requested a $HostKind host (launcher pid $($proc.Id)); waiting for the worker to report its pid"
        return
    }
    $null = $proc.Handle
    $c.Proc = $proc; $c.Pid = $proc.Id
    $c.ProcStart = try { $proc.StartTime } catch { Get-Date }
    $r.Session.Tasks[$id].Pid = $proc.Id
    Set-TaskStatus -TaskId $id -Status 'Running' -Detail "Attempt $($c.Attempt), pid $($proc.Id), $($c.Mode) ($HostKind), timeout $($c.TimeoutMinutes) min"
}

function Connect-WorkerProcess {
    # Windows Terminal host: attach to the worker that reported its pid in the status file.
    $r = $script:Run
    $c = $r.Current
    $c.AwaitingStart = $false
    try {
        $p = [System.Diagnostics.Process]::GetProcessById([int]$c.StartPid)
        $null = $p.Handle
        $st = $p.StartTime
        if ($c.StartUtc -and [Math]::Abs(($st.ToUniversalTime() - $c.StartUtc).TotalSeconds) -gt 2) { throw "pid $($c.StartPid) belongs to a different process" }
        $c.Proc = $p; $c.Pid = $p.Id; $c.ProcStart = $st
    }
    catch {
        # Already finished (very short task) or gone: the status file still carries its result.
        Write-Log -Component $c.TaskId -EventName 'AttachSkipped' -Message "Worker pid $($c.StartPid) not attachable ($($_.Exception.Message)); using its reported result"
        $c.Pid = [int]$c.StartPid
    }
    $r.Session.Tasks[$c.TaskId].Pid = $c.Pid
    Set-TaskStatus -TaskId $c.TaskId -Status 'Running' -Detail "Attempt $($c.Attempt), pid $($c.Pid), Visible (Windows Terminal), timeout $($c.TimeoutMinutes) min"
}

function Read-WorkerStatus {
    $r = $script:Run
    $c = $r.Current
    if (-not $c -or -not (Test-Path -LiteralPath $c.StatusFile)) { return }
    $buffer = $null; $n = 0
    try {
        $fs = [System.IO.File]::Open($c.StatusFile, 'Open', 'Read', 'ReadWrite')
        try {
            if ($fs.Length -le $c.Offset) { return }
            [void]$fs.Seek($c.Offset, 'Begin')
            $buffer = New-Object byte[] ([int]($fs.Length - $c.Offset))
            $n = $fs.Read($buffer, 0, $buffer.Length)
            $c.Offset += $n
        }
        finally { $fs.Dispose() }
    }
    catch {
        Write-Log -Level DEBUG -Component $c.TaskId -EventName 'StatusReadRetry' -Message "Status file busy: $($_.Exception.Message)"
        return
    }
    $text = $c.Partial + [System.Text.Encoding]::UTF8.GetString($buffer, 0, $n)
    $lines = $text -split "`n"
    $c.Partial = $lines[-1]                       # incomplete last line, finished on a later read
    if ($lines.Count -lt 2) { return }
    foreach ($line in $lines[0..($lines.Count - 2)]) {
        if (-not $line.Trim()) { continue }
        try { $m = $line | ConvertFrom-Json }
        catch { Write-Log -Level WARN -Component $c.TaskId -EventName 'BadStatusLine' -Message $line; continue }
        $has = { param($prop) [bool]$m.PSObject.Properties[$prop] }
        switch ([string]$m.Kind) {
            'progress' {
                $c.LastMessage = [string]$m.Message
                if (& $has 'Percent') { $c.Percent = [double]$m.Percent }
                if (-not (& $has 'Log') -or $m.Log) { Write-Log -Component $c.TaskId -EventName 'Progress' -Message $m.Message }
            }
            'log' {
                $lvl = if ((& $has 'Level') -and $m.Level -in 'INFO', 'WARN', 'ERROR') { $m.Level } else { 'INFO' }
                Write-Log -Level $lvl -Component $c.TaskId -EventName 'Worker' -Message $m.Message
            }
            'start' {
                $c.StartPid = [int]$m.Pid
                if (& $has 'StartUtc') { $c.StartUtc = ConvertTo-UtcDate $m.StartUtc }
                Write-Log -Level DEBUG -Component $c.TaskId -EventName 'WorkerStarted' -Message "Worker reports pid $($m.Pid)"
            }
            'result' {
                if ($c.Result) { Write-Log -Level WARN -Component $c.TaskId -EventName 'DuplicateResult' -Message 'Worker reported more than one result; keeping the first' }
                else {
                    $c.Result = $m
                    Write-Log -Component $c.TaskId -EventName 'WorkerResult' -Message ("{0}: {1} (retryable={2}, rebootRequired={3})" -f $m.Outcome, $m.Detail, $m.Retryable, $m.RebootRequired)
                }
            }
            default { Write-Log -Level WARN -Component $c.TaskId -EventName 'UnknownStatusKind' -Message $line }
        }
    }
}

function Step-CurrentTask {
    $r = $script:Run
    $c = $r.Current
    $now = [DateTime]::UtcNow
    Read-WorkerStatus
    if ($c.AwaitingStart) {
        if ($c.StartPid) { Connect-WorkerProcess }
        elseif ($c.CancelReason) {
            # Cancel file already written: if the tab still starts later, the worker exits at once.
            Complete-TaskAttempt -NeverStarted
            return
        }
        elseif ($now -ge $c.LaunchDeadline) {
            Write-Log -Level WARN -Component $c.TaskId -EventName 'TerminalTimeout' -Message "Windows Terminal did not start the worker within $($r.Config.TerminalStartTimeoutSeconds) s; falling back to a console window"
            try { [System.IO.File]::WriteAllText($c.CancelFile, 'Superseded') } catch { Write-Log -Level WARN -Component $c.TaskId -EventName 'CancelSignalFailed' -Message $_.Exception.Message }
            $c.AwaitingStart = $false
            Start-WorkerProcess -HostKind Console
            return
        }
        else { return }
    }
    if (-not $c.Proc -or $c.Proc.HasExited) { Complete-TaskAttempt; return }

    if (-not $c.CancelReason -and $now -ge $c.Deadline) {
        Write-Log -Level ERROR -Component $c.TaskId -EventName 'Timeout' -Message "Not finished after the $($c.TimeoutMinutes)-minute timeout"
        [void](Request-TaskCancel -Reason 'Timeout')
    }
    if ($c.CancelReason -and -not $c.ForceKilled -and $now -ge $c.CancelRequestedUtc.AddSeconds($c.Grace)) {
        Write-Log -Level WARN -Component $c.TaskId -EventName 'ForceStop' -Message "Worker pid $($c.Pid) did not exit within the $($c.Grace) s grace period; terminating its process tree"
        Stop-OwnedProcessTree -RootPid $c.Pid -RootStart $c.ProcStart -Component $c.TaskId
        $c.ForceKilled = $true
        $c.ForceKilledUtc = $now
    }
    elseif ($c.ForceKilled -and $now -ge $c.ForceKilledUtc.AddSeconds(30)) {
        # Could not be terminated (e.g. access denied). Do not hang the whole session on it.
        Write-Log -Level CRITICAL -Component $c.TaskId -EventName 'Abandoned' -Message "Worker pid $($c.Pid) still running 30 s after termination; abandoning it"
        Complete-TaskAttempt -Abandoned
    }
}

function Complete-TaskAttempt {
    param([switch]$Abandoned, [switch]$NeverStarted)
    $r = $script:Run
    $c = $r.Current
    $id = $c.TaskId
    $def = $r.Catalog[$id]
    $t = $r.Session.Tasks[$id]

    Read-WorkerStatus     # drain anything written just before exit
    $exit = $null
    if (-not $Abandoned -and -not $NeverStarted -and $c.Proc) {
        try { [void]$c.Proc.WaitForExit(2000); $exit = $c.Proc.ExitCode }
        catch { Write-Log -Level WARN -Component $id -EventName 'ExitCodeUnavailable' -Message $_.Exception.Message }
    }
    $t.ExitCode = $exit
    $how = if ($NeverStarted) { 'never started' } elseif ($Abandoned) { 'abandoned' } elseif ($c.Proc) { "exited with code $exit" } else { 'finished before it could be attached' }
    Write-Log -Component $id -EventName 'ProcessExit' -Message "Worker pid $($c.Pid) $how"

    $res = $c.Result
    $get = { param($n) if ($res -and $res.PSObject.Properties[$n]) { $res.$n } else { $null } }
    $resOutcome = [string](& $get 'Outcome')
    $resDetail = [string](& $get 'Detail')
    $retryable = [bool](& $get 'Retryable')
    if ([bool](& $get 'RebootRequired')) { $t.RebootRequired = $true }

    $forced = if ($c.ForceKilled) { '; worker was force-terminated' } else { '' }
    if ($resOutcome -eq 'Succeeded') { $outcome = 'Succeeded'; $detail = $resDetail }          # finished before the cancel took effect
    elseif ($c.CancelReason -eq 'Timeout') { $outcome = 'TimedOut'; $detail = "Exceeded the $($c.TimeoutMinutes)-minute timeout$forced" }
    elseif ($c.CancelReason) {
        $outcome = 'Cancelled'
        # Keep the worker's own account (e.g. which updates were installed before it stopped).
        $detail = if ($resOutcome -and $resDetail) { "$resDetail (cancelled: $($c.CancelReason)$forced)" } else { "Cancelled ($($c.CancelReason))$forced" }
    }
    elseif ($resOutcome -in 'Failed', 'Skipped', 'Cancelled') { $outcome = $resOutcome; $detail = $resDetail }
    elseif ($exit -eq $script:CtrlCExitCode) { $outcome = 'Cancelled'; $detail = 'Ctrl+C in the task console' }
    elseif ($exit -eq 0) { $outcome = 'Failed'; $detail = 'Worker exited with code 0 but reported no result (not treated as success)' }
    else { $outcome = 'Failed'; $detail = "Worker exited with code $exit without reporting a result" }

    # Cleanup for this attempt.
    if ($c.Launcher) { try { $c.Launcher.Dispose() } catch { Write-Log -Level DEBUG -Component $id -EventName 'DisposeFailed' -Message $_.Exception.Message } }
    if ($c.Proc) { try { $c.Proc.Dispose() } catch { Write-Log -Level DEBUG -Component $id -EventName 'DisposeFailed' -Message $_.Exception.Message } }
    if (-not $NeverStarted -and (Test-Path -LiteralPath $c.CancelFile)) {
        try { Remove-Item -LiteralPath $c.CancelFile -Force } catch { Write-Log -Level WARN -Component $id -EventName 'CleanupFailed' -Message "Could not remove $($c.CancelFile)" }
    }
    $r.Current = $null

    $maxRetries = [int](Get-TaskSetting -Config $r.Config -TaskId $id -Name 'RetryCount' -Default $def.RetryCount -Min 0 -Max 10)
    $delay = Get-TaskSetting -Config $r.Config -TaskId $id -Name 'RetryDelaySeconds' -Default $def.RetryDelaySeconds -Min 0 -Max 3600
    if ($outcome -eq 'Failed' -and $retryable -and -not $c.CancelReason -and -not $r.Session.StopRequested -and $t.Attempts -le $maxRetries) {
        $r.RetryWait = @{ TaskId = $id; Until = [DateTime]::UtcNow.AddSeconds($delay); Seconds = $delay }
        Write-Log -Level WARN -Component $id -EventName 'RetryScheduled' -Message "Attempt $($t.Attempts) failed ($detail); retry $($t.Attempts) of $maxRetries in $delay s"
        Set-TaskStatus -TaskId $id -Status 'Pending' -Detail "Retrying in $delay s after: $detail"
        return
    }
    Complete-MaintenanceTask -TaskId $id -Outcome $outcome -Detail $detail
}

function Complete-MaintenanceTask {
    # Records the single terminal outcome for the task at the head of the queue.
    param([string]$TaskId, [string]$Outcome, [string]$Detail)
    $r = $script:Run
    $t = $r.Session.Tasks[$TaskId]
    if ($t.Status -in $script:TerminalStatuses) {
        Write-Log -Level ERROR -Component $TaskId -EventName 'DoubleFinalize' -Message "Ignored second outcome '$Outcome' (already $($t.Status))"
        return
    }
    $t.EndedUtc = [DateTime]::UtcNow.ToString('o')
    Set-TaskStatus -TaskId $TaskId -Status $Outcome -Detail $Detail
    Write-Log -Component $TaskId -EventName 'Finalized' -Message "Outcome=$Outcome Attempts=$($t.Attempts) ExitCode=$($t.ExitCode) RebootRequired=$($t.RebootRequired)"
    $r.Index++
    if ($Outcome -in 'Failed', 'TimedOut' -and -not $r.Config.ContinueOnFailure -and -not $r.Session.StopRequested) {
        $r.Session.StopRequested = $true
        $r.Session.StopReason = 'StopOnFailure'
        Write-Log -Level WARN -Component 'Runner' -EventName 'StopOnFailure' -Message "ContinueOnFailure=false: not starting further tasks after $TaskId $Outcome"
        Save-RunState
    }
}

function Request-TaskCancel {
    # Cancel only the current task (Ctrl+C / Cancel Task / timeout / Stop). Returns $true if a request was made.
    param([ValidateSet('User', 'Timeout', 'Stop')][string]$Reason)
    $r = $script:Run
    if (-not $r -or $r.Done -or $r.Finalized) { return $false }
    if ($r.RetryWait) {
        $id = $r.RetryWait.TaskId
        $r.RetryWait = $null
        Write-Log -Level WARN -Component $id -EventName 'CancelRequested' -Message "Cancelled ($Reason) during the retry wait; no further attempts"
        Complete-MaintenanceTask -TaskId $id -Outcome 'Cancelled' -Detail "Cancelled during retry wait ($Reason)"
        return $true
    }
    $c = $r.Current
    if (-not $c -or $c.CancelReason) { return $false }
    $c.CancelReason = $Reason
    $c.CancelRequestedUtc = [DateTime]::UtcNow
    Set-TaskStatus -TaskId $c.TaskId -Status 'CancellationRequested' -Detail "Reason: $Reason"
    try { [System.IO.File]::WriteAllText($c.CancelFile, $Reason) }
    catch { Write-Log -Level ERROR -Component $c.TaskId -EventName 'CancelSignalFailed' -Message 'Could not create cancel file; will force-stop after the grace period' -ErrorRecord $_ }
    Set-TaskStatus -TaskId $c.TaskId -Status 'Cancelling' -Detail "Waiting up to $($c.Grace) s for the worker to stop safely"
    return $true
}

function Request-SessionStop {
    # Stop Maintenance: no new tasks, cancel the current one, cancel any pending shutdown/restart.
    $r = $script:Run
    if (-not $r -or $r.Done) { return }
    if ($r.PostCountdown) {
        $kind = $r.PostCountdown.Kind
        $r.PostCountdown = $null
        $r.Session.PostAction.Cancelled = $true
        Write-Log -Level WARN -Component 'Runner' -EventName 'PostActionCancelled' -Message "$kind cancelled by the user during the countdown"
        Save-RunState
        $r.Done = $true
        return
    }
    if ($r.Session.StopRequested) { return }
    $r.Session.StopRequested = $true
    $r.Session.StopReason = 'User'
    Write-Log -Level WARN -Component 'Runner' -EventName 'StopRequested' -Message 'Stop Maintenance: no further tasks will start; cancelling the current task'
    Save-RunState
    [void](Request-TaskCancel -Reason 'Stop')
}

function Skip-ActiveCountdown {
    # "C": ends a retry wait or the shutdown/restart countdown early. Never skips validation or confirmation.
    $r = $script:Run
    if (-not $r) { return $false }
    if ($r.RetryWait) {
        $r.RetryWait.Until = [DateTime]::UtcNow
        Write-Log -Component $r.RetryWait.TaskId -EventName 'CountdownSkipped' -Message 'Retry wait skipped by user (C)'
        return $true
    }
    if ($r.PostCountdown) {
        $r.PostCountdown.Until = [DateTime]::UtcNow
        Write-Log -Level WARN -Component 'Runner' -EventName 'CountdownSkipped' -Message "$($r.PostCountdown.Kind) countdown skipped by user (C)"
        return $true
    }
    return $false
}

function Complete-MaintenanceSession {
    $r = $script:Run
    $s = $r.Session
    $st = $r.State
    $vals = @($s.Tasks.Values)
    $ok = @($vals | Where-Object { $_.Status -eq 'Succeeded' }).Count
    $skipped = @($vals | Where-Object { $_.Status -eq 'Skipped' }).Count
    $failed = @($vals | Where-Object { $_.Status -in 'Failed', 'TimedOut' }).Count
    $cancelled = @($vals | Where-Object { $_.Status -eq 'Cancelled' }).Count

    $status = if ($s.StopReason -eq 'User') { 'Cancelled' }
              elseif ($failed -eq 0 -and $cancelled -eq 0 -and $ok -gt 0) { 'Succeeded' }
              elseif ($ok -eq 0) { 'Failed' }
              else { 'PartiallyCompleted' }
    $s.Status = $status
    $s.EndedUtc = [DateTime]::UtcNow.ToString('o')
    $s.RebootRequired = @($vals | Where-Object { $_.RebootRequired }).Count -gt 0
    $s.Summary = "$ok succeeded, $failed failed or timed out, $cancelled cancelled, $skipped skipped"

    $st.LastAttemptUtc = $s.EndedUtc
    $st.LastStatus = $status
    if ($status -eq 'Succeeded') { $st.LastSuccessUtc = $s.EndedUtc }
    $st.LastSession = $s
    $st.CurrentSession = $null

    if ($s.Action -ne 'Run') {
        $kind = if ($s.Action -eq 'RunShutdown') { 'Shutdown' } else { 'Restart' }
        $allowed = $true; $why = ''
        if ($s.StopReason -eq 'User') { $allowed = $false; $why = 'maintenance was stopped' }
        elseif ($cancelled -gt 0) { $allowed = $false; $why = "$cancelled task(s) were cancelled" }
        elseif ($failed -gt 0 -and $r.Config.PostActionPolicy -ne 'IgnoreFailures') { $allowed = $false; $why = "$failed task(s) failed (PostActionPolicy=RequireSuccess)" }
        elseif ($ok -eq 0) { $allowed = $false; $why = 'no task succeeded' }
        $s.PostAction = [ordered]@{ Kind = $kind; Allowed = $allowed; Reason = $why; Cancelled = $false; Executed = $false; Simulated = $false }   # Simulated = a test-mode action was reached
        if ($allowed) {
            $secs = [int]$r.Config.PostActionCountdownSeconds
            $r.PostCountdown = @{ Kind = $kind; Until = [DateTime]::UtcNow.AddSeconds($secs); Seconds = $secs }
            Write-Log -Level WARN -Component 'Runner' -EventName 'PostActionCountdown' -Message "$kind in $secs s unless cancelled"
        }
        else { Write-Log -Level WARN -Component 'Runner' -EventName 'PostActionBlocked' -Message "$kind will NOT happen: $why" }
    }

    $level = switch ($status) { 'Succeeded' { 'INFO' } 'PartiallyCompleted' { 'WARN' } default { 'ERROR' } }
    Write-Log -Level $level -Component 'Runner' -EventName 'SessionEnd' -Message ("{0}: {1}. RebootRequired={2}. LastSuccessUtc {3}" -f $status, $s.Summary, $s.RebootRequired, $(if ($status -eq 'Succeeded') { 'updated' } else { 'unchanged' }))
    foreach ($id in $r.Queue) { Write-Log -Component 'Summary' -EventName $id -Message ("{0} - {1}" -f $s.Tasks[$id].Status, $s.Tasks[$id].Detail) }
    Save-RunState
    $r.Finalized = $true
    Remove-OldSessionFolders
}

function Stop-MaintenanceSessionOnError {
    # Emergency path after an unexpected runner exception: stop child, record, never shut down.
    $r = $script:Run
    if (-not $r -or $r.Done) { return }
    $r.PostCountdown = $null
    if ($r.Current) {
        $c = $r.Current
        if ($c.CancelFile) { try { [System.IO.File]::WriteAllText($c.CancelFile, 'Error') } catch { Write-Log -Level WARN -Component $c.TaskId -EventName 'CancelSignalFailed' -Message $_.Exception.Message } }
        if ($c.Pid -and $c.ProcStart) { Stop-OwnedProcessTree -RootPid $c.Pid -RootStart $c.ProcStart -Component $c.TaskId }
        $r.Current = $null
        if ($r.Session.Tasks[$c.TaskId].Status -notin $script:TerminalStatuses) {
            Complete-MaintenanceTask -TaskId $c.TaskId -Outcome 'Failed' -Detail 'Orchestrator error; worker terminated'
        }
    }
    if (-not $r.Finalized) {
        $r.Session.StopRequested = $true
        if (-not $r.Session.StopReason) { $r.Session.StopReason = 'Error' }
        foreach ($id in $r.Queue) {
            if ($r.Session.Tasks[$id].Status -notin $script:TerminalStatuses) {
                $r.Session.Tasks[$id].Status = 'Skipped'; $r.Session.Tasks[$id].Detail = 'Not started: orchestrator error'
            }
        }
        $r.Index = $r.Queue.Count
        Complete-MaintenanceSession
    }
    if ($r.Session.PostAction) { $r.Session.PostAction.Allowed = $false; $r.Session.PostAction.Reason = 'orchestrator error'; $r.PostCountdown = $null }
    Save-RunState
    $r.Done = $true
}

function Invoke-PostAction {
    param([ValidateSet('Shutdown', 'Restart')][string]$Kind)
    $r = $script:Run
    $pa = $r.Session.PostAction
    if ($script:SimulatePostActions) {
        $pa.Simulated = $true
        Write-Log -Level WARN -Component 'Runner' -EventName 'PostActionSimulated' -Message "TEST MODE: $Kind would happen now (not executed)"
        Save-RunState
        return
    }
    try {
        $how = Invoke-PlatformShutdown -Kind $Kind
        $pa.Executed = $true
        Write-Log -Level WARN -Component 'Runner' -EventName 'PostActionExecuted' -Message "$Kind scheduled ($how)"
    }
    catch { Write-Log -Level ERROR -Component 'Runner' -EventName 'PostActionFailed' -Message "$Kind failed" -ErrorRecord $_ }
    Save-RunState
}

function Remove-OldSessionFolders {
    $root = Join-Path (Split-Path $script:StatePath -Parent) 'sessions'
    $keep = [int]$script:Run.Config.SessionFolderRetention
    try {
        $old = @(Get-ChildItem -LiteralPath $root -Directory | Sort-Object LastWriteTime -Descending | Select-Object -Skip $keep)
        foreach ($d in $old) { Remove-Item -LiteralPath $d.FullName -Recurse -Force; Write-Log -Component 'Runner' -EventName 'SessionFolderRemoved' -Message $d.Name }
    }
    catch { Write-Log -Level WARN -Component 'Runner' -EventName 'RetentionFailed' -Message 'Could not prune old session folders' -ErrorRecord $_ }
}

# Each maintenance task runs as its own process: this script started with -Worker <name>.
# Start-WorkerMode loads the shared worker helpers into its scope (dot-sourced functions below)
# and calls the worker. Worker bodies are kept as they were as separate files, so a worker can
# also be run by hand:  powershell -File AutomatedMaintenance.ps1 -Worker TempCleanup -DryRun
function Initialize-WorkerRuntime {
# WorkerCommon.ps1 - shared helpers for maintenance task workers.
#
# A worker is this same script started as its own child process with -Worker <name>:
#   powershell.exe -File AutomatedMaintenance.ps1 -Worker <name> -StatusFile <f> -CancelFile <f> -TaskName <n> -Mode Visible|Background -WorkDir <d> [task args]
#
# Contract with the runner:
#   * Progress and the final result are appended as JSON lines to -StatusFile:
#       {"Kind":"progress","Message":"...","Percent":40,"Log":true}
#       {"Kind":"result","Outcome":"Succeeded|Failed|Skipped|Cancelled","Detail":"...","Retryable":false,"RebootRequired":false}
#     Exactly one result is written. The exit code alone is never taken as proof of success.
#   * Cancellation: the runner creates -CancelFile. Workers call Assert-NotCancelled / Wait-Countdown
#     at safe points; those throw OperationCanceledException, which ends in a "Cancelled" result.
#     If a worker ignores it, the runner force-stops the worker's process tree after a grace period.
#   * Visible mode: Ctrl+C in the worker's own console stops the worker; the finally block records
#     "Cancelled". Pressing C skips a countdown that allows it.
#
# Standalone (diagnostic/preview): run a worker without -StatusFile; it prints to the console only.
#
# Loaded by Start-WorkerMode (dot-sourced into its scope) before the worker function runs.

$ErrorActionPreference = 'Stop'
$script:ResultWritten = $false
$script:LastInPlace = $false
$script:InPlaceRows = 0
try { $Host.UI.RawUI.WindowTitle = "Automated Maintenance - $TaskName" } catch { $null = $_ }   # no console in Background mode

function Write-WorkerRecord {
    param([hashtable]$Record)
    if (-not $StatusFile) { return }    # standalone run: console output only
    $Record.Utc = [DateTime]::UtcNow.ToString('o')
    $json = ($Record | ConvertTo-Json -Compress -Depth 4) + "`n"
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($json)
    for ($i = 1; $i -le 10; $i++) {
        try {
            $fs = [System.IO.File]::Open($StatusFile, 'Append', 'Write', 'ReadWrite')
            try { $fs.Write($bytes, 0, $bytes.Length); $fs.Flush() } finally { $fs.Dispose() }
            return
        }
        catch [System.IO.IOException] { Start-Sleep -Milliseconds (30 * $i) }
    }
    [Console]::Error.WriteLine("Could not write status record: $json")
}

function Write-WorkerConsole {
    param([string]$Message, [string]$Color = 'Gray', [switch]$InPlace)
    if ($Mode -ne 'Visible') { return }
    try {
        $line = '[{0:HH:mm:ss}] {1}: {2}' -f (Get-Date), $TaskName, $Message
        if ($InPlace) {
            # Redraw the live status as a block of WRAPPED rows (never truncated): move back to the
            # block's first row, rewrite every row padded to the width, blank rows left over from a
            # longer previous text. Uses the console cursor API, so it works in Windows Terminal and
            # in a classic console alike. The width is re-read every time (window resizes).
            $width = [Math]::Max(20, [Console]::WindowWidth - 1)
            $rows = New-Object System.Collections.Generic.List[string]
            for ($i = 0; $i -lt $line.Length; $i += $width) { $rows.Add($line.Substring($i, [Math]::Min($width, $line.Length - $i))) }
            if ($rows.Count -eq 0) { $rows.Add('') }
            if ($script:LastInPlace -and $script:InPlaceRows -gt 0) {
                [Console]::SetCursorPosition(0, [Math]::Max(0, [Console]::CursorTop - ($script:InPlaceRows - 1)))
            }
            elseif ([Console]::CursorLeft -gt 0) { Write-Host '' }
            $total = [Math]::Max($rows.Count, $script:InPlaceRows)
            for ($i = 0; $i -lt $total; $i++) {
                $text = if ($i -lt $rows.Count) { $rows[$i] } else { '' }
                if ($i -lt $total - 1) { Write-Host $text.PadRight($width) -ForegroundColor $Color }
                else { Write-Host $text.PadRight($width) -NoNewline -ForegroundColor $Color }
            }
            $script:InPlaceRows = $total
            $script:LastInPlace = $true
        }
        else {
            if ($script:LastInPlace) { Write-Host ''; $script:LastInPlace = $false; $script:InPlaceRows = 0 }
            Write-Host $line -ForegroundColor $Color
        }
    }
    catch { $null = $_ }   # console unavailable: status file is the source of truth
}

function Write-Status {
    # -NoLog: transient updates (countdown ticks) shown in the GUI/console but not written to the main log.
    param([string]$Message, [Nullable[double]]$Percent = $null, [switch]$NoLog)
    $rec = @{ Kind = 'progress'; Message = $Message; Log = (-not $NoLog) }
    if ($null -ne $Percent) { $rec.Percent = [double]$Percent }
    Write-WorkerRecord $rec
    Write-WorkerConsole $Message -InPlace:$NoLog
}

function Write-WorkerLog {
    # Detail line for the main log only (not shown as the task's current status).
    param([ValidateSet('INFO', 'WARN', 'ERROR')][string]$Level = 'INFO', [string]$Message)
    Write-WorkerRecord @{ Kind = 'log'; Level = $Level; Message = $Message }
    Write-WorkerConsole $Message -Color $(switch ($Level) { 'WARN' { 'Yellow' } 'ERROR' { 'Red' } default { 'DarkGray' } })
}

function Write-Result {
    param(
        [Parameter(Mandatory)][ValidateSet('Succeeded', 'Failed', 'Skipped', 'Cancelled')][string]$Outcome,
        [string]$Detail = '', [switch]$Retryable, [switch]$RebootRequired
    )
    if ($script:ResultWritten) { return }
    $script:ResultWritten = $true
    Write-WorkerRecord @{ Kind = 'result'; Outcome = $Outcome; Detail = $Detail; Retryable = [bool]$Retryable; RebootRequired = [bool]$RebootRequired }
    $color = switch ($Outcome) { 'Succeeded' { 'Green' } 'Failed' { 'Red' } default { 'Yellow' } }
    Write-WorkerConsole ("RESULT: {0}{1}{2}" -f $Outcome, $(if ($Detail) { " - $Detail" }), $(if ($RebootRequired) { ' (restart required)' })) -Color $color
}

function Test-CancelRequested { [bool]($CancelFile -and (Test-Path -LiteralPath $CancelFile)) }

function Assert-NotCancelled {
    if (Test-CancelRequested) {
        Write-WorkerConsole 'Cancellation requested; stopping at a safe point' -Color Yellow
        throw (New-Object System.OperationCanceledException 'Cancellation requested')
    }
}

function Test-SkipKey {
    # True if the user pressed C (without Ctrl) in this worker's console.
    if ($Mode -ne 'Visible') { return $false }
    try {
        while ([Console]::KeyAvailable) {
            $k = [Console]::ReadKey($true)
            if ($k.Key -eq 'C' -and -not ($k.Modifiers -band [ConsoleModifiers]::Control)) { return $true }
        }
    }
    catch { $null = $_ }
    return $false
}

function Wait-Countdown {
    # Accurate countdown for a known wait. Checks cancellation every 200 ms; C skips if allowed.
    param([int]$Seconds, [string]$Message, [switch]$AllowSkip)
    $end = (Get-Date).AddSeconds($Seconds)
    Write-Status ('{0} ({1} s{2})' -f $Message, $Seconds, $(if ($AllowSkip) { '; press C to skip' }))
    $lastShown = -1
    while ((Get-Date) -lt $end) {
        Assert-NotCancelled
        if ($AllowSkip -and (Test-SkipKey)) { Write-Status "$Message - countdown skipped by user (C)"; return }
        $left = [int][Math]::Ceiling(($end - (Get-Date)).TotalSeconds)
        if ($left -ne $lastShown) {
            $lastShown = $left
            Write-Status ('{0} - {1} remaining' -f $Message, [TimeSpan]::FromSeconds($left).ToString('mm\:ss')) -NoLog
        }
        Start-Sleep -Milliseconds 200
    }
}

function Invoke-WorkerBody {
    param([Parameter(Mandatory)][scriptblock]$Body)
    try {
        Write-WorkerConsole "Starting (mode: $Mode, pid $PID)" -Color Cyan
        & $Body
        if (-not $script:ResultWritten) { Write-Result Failed 'Worker finished without reporting a result' }
    }
    catch [System.OperationCanceledException] {
        Write-Result Cancelled 'Stopped at a safe point after a cancellation request'
    }
    catch {
        Write-Result Failed ('{0}: {1}' -f $_.Exception.GetType().Name, $_.Exception.Message)
    }
    finally {
        # Also runs when Ctrl+C stops the script in Visible mode.
        if (-not $script:ResultWritten) { Write-Result Cancelled 'Interrupted (Ctrl+C or termination)' }
    }
    if ($Mode -eq 'Visible') {
        try { Wait-Countdown -Seconds 5 -Message 'This window closes' -AllowSkip } catch { $null = $_ }
    }
    # The status-file result is authoritative; exit 0 once it is recorded so a Windows Terminal
    # tab closes by itself (default closeOnExit). Exit 1 only if no result could be recorded.
    exit $(if ($script:ResultWritten) { 0 } else { 1 })
}

# --- Start-up handshake -------------------------------------------------------
# Report our pid/start time first: in Windows Terminal mode the runner did not create this process
# directly and attaches to it using this record.
try {
    $script:WorkerStartUtc = (Get-Process -Id $PID).StartTime.ToUniversalTime().ToString('o')
    Write-WorkerRecord @{ Kind = 'start'; Pid = $PID; StartUtc = $script:WorkerStartUtc; Mode = $Mode }
}
catch { [Console]::Error.WriteLine("Could not write start record: $($_.Exception.Message)") }
# A launch that was already cancelled or superseded (e.g. the runner fell back to a console window
# because Windows Terminal was slow) must not do any work.
if (Test-CancelRequested) {
    Write-Result Cancelled 'Cancelled before the worker started'
    exit 0
}
}

function Invoke-MockWorker {
# SAFE stand-in for real tasks (-TestTasks mode and tests). Touches nothing on the system.
# MockWorker.ps1 - SAFE stand-in for real maintenance tasks. Touches nothing on the system.
# Used by -TestTasks mode and tests\Run-Tests.ps1 to exercise the runner: success, retry, failure,
# reboot-required, hang (ignores cancellation, has a child process), no-result exit, crash.

Invoke-WorkerBody {
    switch ($Behavior) {
        'Succeed' {
            Wait-Countdown -Seconds $Seconds -Message 'Simulated work' -AllowSkip
            Write-Result Succeeded "Simulated success ($Seconds s)"
        }
        'Cooperative' {
            # Long task that honours cancellation within ~200 ms.
            Wait-Countdown -Seconds $Seconds -Message 'Long simulated work'
            Write-Result Succeeded 'Completed without being cancelled'
        }
        'Reboot' {
            Wait-Countdown -Seconds $Seconds -Message 'Simulated update install'
            Write-Result Succeeded 'Simulated update installed' -RebootRequired
        }
        'Fail' {
            Write-Status 'Simulating a permanent failure'
            Start-Sleep -Milliseconds 500
            Write-Result Failed 'Simulated non-retryable failure (e.g. access denied)'
        }
        'RetryOnce' {
            $marker = Join-Path $WorkDir ("{0}.retry-marker" -f ($TaskName -replace '[^\w]', '_'))
            if (-not (Test-Path -LiteralPath $marker)) {
                New-Item -ItemType File -Path $marker -Force | Out-Null
                Write-Status 'Simulating a transient failure (network unavailable)'
                Write-Result Failed 'Simulated transient failure' -Retryable
            }
            else {
                Wait-Countdown -Seconds 2 -Message 'Retry attempt'
                Write-Result Succeeded 'Succeeded on retry'
            }
        }
        'Hang' {
            Write-Status 'Simulating a hung operation that ignores cancellation'
            $child = Start-Process -FilePath (Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe') `
                -ArgumentList @('-NoProfile', '-Command', 'Start-Sleep -Seconds 600') -WindowStyle Hidden -PassThru
            Write-Status "Spawned child process pid=$($child.Id)"
            while ($true) { Start-Sleep -Seconds 1 }   # never checks the cancel file
        }
        'NoResult' {
            Write-Status 'Exiting with code 0 but without reporting a result'
            [Environment]::Exit(0)   # bypasses finally: simulates a tool that "succeeds" silently
        }
        'Crash' {
            Write-Status 'About to throw'
            throw 'Simulated unexpected exception'
        }
    }
}
}

function Start-WorkerMode {
    Set-StrictMode -Off            # worker code is written for normal (non-strict) mode
    $ErrorActionPreference = 'Stop'
    if (-not $TaskName) { $script:TaskName = if ($script:TaskCatalog.Contains($Worker)) { $script:TaskCatalog[$Worker].Name } else { $Worker } }
    . Initialize-WorkerRuntime
    if ($script:WorkerFunctions.Contains($Worker)) { & $script:WorkerFunctions[$Worker] }
    Write-Result Failed "Unknown worker '$Worker'"
    exit 1
}

####################################################################################################
# LAYER 2 - PLATFORM: WINDOWS
####################################################################################################
# Operating-system specific functions used by the core and the entry point (see the porting guide).

function Show-LogFailureIfNeeded {
    if (-not $script:LogHealthy -and -not $script:LogFailureNotified) {
        $script:LogFailureNotified = $true
        try {
            Add-Type -AssemblyName System.Windows.Forms
            [void][System.Windows.Forms.MessageBox]::Show(
                "The primary log could not be written:`n$script:LogPath`n`nLogs are being written to:`n$script:FallbackLogDir",
                $script:AppName, 'OK', 'Warning')
        }
        catch { [Console]::Error.WriteLine("Could not display log-failure warning: $($_.Exception.Message)") }
    }
}

function Show-LogSizePrompt {
    # Returns Archive | Compress | Postpone. 60 s without an answer -> Archive (nothing is deleted).
    param([double]$SizeMB, $Config)
    $form = New-Object System.Windows.Forms.Form
    $form.Text = "$script:AppName - log size"
    $form.FormBorderStyle = 'FixedDialog'; $form.MaximizeBox = $false; $form.MinimizeBox = $false
    $form.StartPosition = 'CenterScreen'; $form.TopMost = $true
    $form.ClientSize = New-Object System.Drawing.Size(470, 170)
    $form.Font = New-Object System.Drawing.Font('Segoe UI', 9)
    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Location = New-Object System.Drawing.Point(16, 14); $lbl.Size = New-Object System.Drawing.Size(440, 80)
    $lbl.Text = ("The maintenance log is {0:N1} MB (limit {1} MB).`n`nArchive: move it to logs\archive and start a new one.`nCompress && clear: zip it into logs\archive and start a new one.`nPostpone: ask again in {2} days." -f $SizeMB, $Config.LogMaxSizeMB, $Config.LogPostponeDays)
    $form.Controls.Add($lbl)
    $count = New-Object System.Windows.Forms.Label
    $count.Location = New-Object System.Drawing.Point(16, 98); $count.Size = New-Object System.Drawing.Size(440, 20); $count.ForeColor = [System.Drawing.Color]::DimGray
    $form.Controls.Add($count)
    $state = @{ Choice = 'Archive'; Left = 60 }
    $mk = { param($t, $x, $choice) $b = New-Object System.Windows.Forms.Button; $b.Text = $t; $b.Location = New-Object System.Drawing.Point($x, 124); $b.Size = New-Object System.Drawing.Size(140, 32); $b.Tag = $choice
            $b.Add_Click({ param($s2) $state.Choice = [string]$s2.Tag; $form.Close() }); $form.Controls.Add($b); $b }
    $archiveBtn = & $mk 'Archive' 16 'Archive'
    [void](& $mk 'Compress && clear' 164 'Compress')
    [void](& $mk 'Postpone' 312 'Postpone')
    $form.AcceptButton = $archiveBtn
    $timer = New-Object System.Windows.Forms.Timer; $timer.Interval = 1000
    $timer.Add_Tick({ $state.Left--; $count.Text = "No answer in $($state.Left) s = Archive."; if ($state.Left -le 0) { $timer.Stop(); $state.Choice = 'Archive'; $form.Close() } })
    $form.Add_Shown({ $count.Text = "No answer in $($state.Left) s = Archive."; $timer.Start(); Show-FormForeground -Form $form -What 'Log size prompt' })
    $form.Add_FormClosed({ $timer.Stop(); $timer.Dispose() })
    [void]$form.ShowDialog()
    $form.Dispose()
    return $state.Choice
}

if (-not $Worker -and -not ('AmWin32' -as [type])) {   # not needed in worker processes (saves a C# compile per task)
    Add-Type -TypeDefinition @'
using System;
using System.Text;
using System.Collections.Generic;
using System.Runtime.InteropServices;

public class AmAhkWindow {
    public IntPtr Handle;
    public uint ProcessId;
    public string Title;
}

public static class AmWin32 {
    delegate bool EnumProc(IntPtr h, IntPtr l);
    [DllImport("user32.dll")] static extern bool EnumWindows(EnumProc cb, IntPtr l);
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr h, uint msg, IntPtr w, IntPtr l);
    [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr h, int cmd);
    [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
    [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
    [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();

    // Every AHK script has a hidden main window of class "AutoHotkey" titled "<script path> - AutoHotkey v2.x".
    // Enumerating windows works across elevation levels, unlike reading another process's command line.
    public static List<AmAhkWindow> GetAhkWindows() {
        var result = new List<AmAhkWindow>();
        EnumWindows(delegate(IntPtr h, IntPtr l) {
            var cls = new StringBuilder(64);
            GetClassName(h, cls, 64);
            if (cls.ToString() == "AutoHotkey") {
                var t = new StringBuilder(1024);
                GetWindowText(h, t, 1024);
                uint pid; GetWindowThreadProcessId(h, out pid);
                result.Add(new AmAhkWindow { Handle = h, ProcessId = pid, Title = t.ToString() });
            }
            return true;
        }, IntPtr.Zero);
        return result;
    }
}
'@
}

function Find-AhkInstance {
    param([Parameter(Mandatory)][string]$ScriptPath)
    $prefix = "$ScriptPath - AutoHotkey"
    [AmWin32]::GetAhkWindows() | Where-Object { $_.Title.StartsWith($prefix, [StringComparison]::OrdinalIgnoreCase) }
}

function Resolve-AhkExe {
    param([string]$Configured)
    $candidates = @()
    if ($Configured) { $candidates += $Configured }
    $candidates += @(
        "$env:ProgramFiles\AutoHotkey\v2\AutoHotkey.exe",
        "$env:ProgramFiles\AutoHotkey\v2\AutoHotkey64.exe",
        "$env:ProgramFiles\AutoHotkey\AutoHotkey.exe",
        "${env:ProgramFiles(x86)}\AutoHotkey\v2\AutoHotkey.exe",
        "$env:LocalAppData\Programs\AutoHotkey\v2\AutoHotkey.exe"
    )
    foreach ($c in $candidates) {
        if (-not (Test-Path -LiteralPath $c -PathType Leaf)) { continue }
        $ver = (Get-Item -LiteralPath $c).VersionInfo.ProductVersion
        if ($ver -match '^2\.') { return [pscustomobject]@{ Path = $c; Version = $ver } }
        Write-Log -Level WARN -Component 'Hotkeys' -EventName 'WrongAhkVersion' -Message "$c is version $ver; HotKey.ahk needs v2"
    }
    return $null
}

function Stop-LegacyAhk {
    param([string[]]$LegacyScripts, [string]$CurrentScript)
    foreach ($legacy in $LegacyScripts) {
        if ($legacy -ieq $CurrentScript) { continue }
        foreach ($w in @(Find-AhkInstance -ScriptPath $legacy)) {
            Write-Log -Component 'Hotkeys' -EventName 'LegacyFound' -Message "Closing old hotkey instance '$($w.Title)' (pid $($w.ProcessId)) so hotkeys do not fire twice"
            # WM_COMMAND 65405 = AutoHotkey's own "Exit" menu command: a graceful exit.
            [void][AmWin32]::PostMessage($w.Handle, 0x0111, [IntPtr]65405, [IntPtr]::Zero)
            $deadline = [DateTime]::UtcNow.AddSeconds(3)
            while ([DateTime]::UtcNow -lt $deadline -and (Get-Process -Id $w.ProcessId -ErrorAction SilentlyContinue)) { Start-Sleep -Milliseconds 100 }

            if (Get-Process -Id $w.ProcessId -ErrorAction SilentlyContinue) {
                # Ownership re-check: only force-stop if that PID still owns the legacy script's window.
                if (@(Find-AhkInstance -ScriptPath $legacy | Where-Object ProcessId -eq $w.ProcessId).Count -gt 0) {
                    try {
                        Stop-Process -Id $w.ProcessId -Force
                        Write-Log -Level WARN -Component 'Hotkeys' -EventName 'LegacyKilled' -Message "Old instance pid $($w.ProcessId) ignored exit request; force-stopped"
                    }
                    catch { Write-Log -Level ERROR -Component 'Hotkeys' -EventName 'LegacyStopFailed' -Message "Could not stop pid $($w.ProcessId) (is it elevated while this script is not?)" -ErrorRecord $_ }
                }
            }
            else { Write-Log -Component 'Hotkeys' -EventName 'LegacyClosed' -Message "Old instance pid $($w.ProcessId) exited" }
        }
    }
}

function ConvertTo-AhkScript {
    param($Hotkeys)
    $lines = New-Object System.Collections.Generic.List[string]
    foreach ($l in '#Requires AutoHotkey v2.0', '#SingleInstance Force', '; Generated by AutomatedMaintenance.ps1 from the "Hotkeys" setting in config.json.', '; Edit config.json, not this file (it is rewritten at every start).', '') { $lines.Add($l) }
    foreach ($h in @($Hotkeys)) {
        $lines.Add("; $($h.Label)$(if ($h.Description) { " - $($h.Description)" })")
        $lines.Add("$($h.Hotkey)::")
        $lines.Add('{')
        if ($h.Ahk) { foreach ($l in ($h.Ahk -split "`r?`n")) { $lines.Add("    $l") } }
        else {
            $quote = { param($s) "'" + ($s -replace "'", "``'") + "'" }   # AHK v2 single-quoted string; ' escaped as `'
            $target = & $quote ([Environment]::ExpandEnvironmentVariables($h.Run))
            $dir = if ($h.WorkingDir) { ', ' + (& $quote ([Environment]::ExpandEnvironmentVariables($h.WorkingDir))) } else { '' }
            $lines.Add("    Run $target$dir")
        }
        $lines.Add('}')
        $lines.Add('')
    }
    ($lines -join "`r`n")
}

function Sync-HotkeyFile {
    # Renders the configured hotkeys to the data folder; returns @{ Path; Changed }.
    param($Config)
    $text = ConvertTo-AhkScript -Hotkeys $Config.Hotkeys
    $dir = Split-Path $script:HotkeyFile -Parent
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    $current = if (Test-Path -LiteralPath $script:HotkeyFile) { [IO.File]::ReadAllText($script:HotkeyFile) } else { $null }
    if ($current -ne $text) {
        [IO.File]::WriteAllText($script:HotkeyFile, $text, (New-Object System.Text.UTF8Encoding($true)))
        Write-Log -Component 'Hotkeys' -EventName 'HotkeyFileWritten' -Message "Hotkeys from config written to $script:HotkeyFile ($(@($Config.Hotkeys).Count) hotkeys)"
        return [pscustomobject]@{ Path = $script:HotkeyFile; Changed = $true }
    }
    return [pscustomobject]@{ Path = $script:HotkeyFile; Changed = $false }
}

function Initialize-Hotkeys {
    param($Config)

    $status = [ordered]@{ Ok = $false; State = 'Failed'; Pid = $null; Message = ''; AhkScript = ''; AhkExe = '' }

    $script:HotkeyList = @($Config.Hotkeys | ForEach-Object { , @($_.Label, $_.Description) })
    $ahkScript = [string]$Config.AhkScript
    $hotkeySync = $null
    if (-not $ahkScript) { $hotkeySync = Sync-HotkeyFile -Config $Config; $ahkScript = $hotkeySync.Path }
    elseif (-not [System.IO.Path]::IsPathRooted($ahkScript)) { $ahkScript = Join-Path $script:Root $ahkScript }
    $ahkScript = [System.IO.Path]::GetFullPath($ahkScript)
    $status.AhkScript = $ahkScript

    if (-not (Test-Path -LiteralPath $ahkScript -PathType Leaf)) {
        $status.Message = "Hotkey script not found: $ahkScript"
        Write-Log -Level ERROR -Component 'Hotkeys' -EventName 'ScriptMissing' -Message $status.Message
        return [pscustomobject]$status
    }

    $ahk = Resolve-AhkExe -Configured $Config.AhkExePath
    if (-not $ahk) {
        $status.Message = 'AutoHotkey v2 was not found. Install it or set AhkExePath in config.json.'
        Write-Log -Level ERROR -Component 'Hotkeys' -EventName 'AhkMissing' -Message $status.Message
        return [pscustomobject]$status
    }
    $status.AhkExe = $ahk.Path
    Write-Log -Component 'Hotkeys' -EventName 'AhkFound' -Message "$($ahk.Path) (v$($ahk.Version))"

    Stop-LegacyAhk -LegacyScripts $Config.LegacyAhkScripts -CurrentScript $ahkScript

    # Liveness check: reuse a running instance instead of killing and restarting it - unless the
    # hotkeys changed, then start it again (#SingleInstance Force replaces the old instance).
    $existing = @(Find-AhkInstance -ScriptPath $ahkScript)
    $oldPids = @($existing | ForEach-Object { $_.ProcessId })
    if ($existing.Count -gt 0 -and $hotkeySync -and $hotkeySync.Changed) {
        Write-Log -Component 'Hotkeys' -EventName 'Reloading' -Message "Hotkeys changed; reloading AutoHotkey (old pid $($oldPids -join ', '))"
        $existing = @()
    }
    if ($existing.Count -gt 0) {
        $status.Ok = $true; $status.State = 'AlreadyRunning'; $status.Pid = $existing[0].ProcessId
        $status.Message = 'Hotkeys were already running.'
        Write-Log -Component 'Hotkeys' -EventName 'AlreadyRunning' -Message "Reusing instance pid $($status.Pid); not restarting"
        if ($existing.Count -gt 1) {
            Write-Log -Level WARN -Component 'Hotkeys' -EventName 'DuplicateInstances' -Message "$($existing.Count) instances found: pids $(($existing.ProcessId) -join ', ')"
        }
        return [pscustomobject]$status
    }

    try {
        $proc = Start-Process -FilePath $ahk.Path -ArgumentList @("`"$ahkScript`"") `
            -WorkingDirectory (Split-Path $ahkScript -Parent) -PassThru
        $null = $proc.Handle   # PS 5.1: keeps ExitCode available if it exits early
        Write-Log -Component 'Hotkeys' -EventName 'Launched' -Message "Started AutoHotkey pid $($proc.Id) for $ahkScript"
    }
    catch {
        $status.Message = "Failed to start AutoHotkey: $($_.Exception.Message)"
        Write-Log -Level ERROR -Component 'Hotkeys' -EventName 'LaunchFailed' -Message 'Start-Process failed' -ErrorRecord $_
        return [pscustomobject]$status
    }

    # Confirm the script actually loaded (its window appears) rather than trusting the launch.
    $deadline = [DateTime]::UtcNow.AddSeconds([double]$Config.HotkeyStartTimeoutSeconds)
    do {
        Start-Sleep -Milliseconds 200
        $running = @(Find-AhkInstance -ScriptPath $ahkScript | Where-Object { $_.ProcessId -notin $oldPids })
        if ($running.Count -gt 0) {
            $status.Ok = $true; $status.State = 'Started'; $status.Pid = $running[0].ProcessId
            $status.Message = 'Your configured keyboard shortcuts are now active.'
            Write-Log -Component 'Hotkeys' -EventName 'Verified' -Message "Hotkey script running as pid $($status.Pid)"
            return [pscustomobject]$status
        }
        if ($proc.HasExited) { break }
    } while ([DateTime]::UtcNow -lt $deadline)

    $exit = if ($proc.HasExited) { "exited with code $($proc.ExitCode)" } else { "no window after $($Config.HotkeyStartTimeoutSeconds)s" }
    $status.Message = "AutoHotkey did not start correctly ($exit). Check HotKey.ahk for errors."
    Write-Log -Level ERROR -Component 'Hotkeys' -EventName 'VerifyFailed' -Message $status.Message
    return [pscustomobject]$status
}

$script:HotkeyList = @()

   # (Label, Description) pairs for the Hotkeys dialog; filled from config by Initialize-Hotkeys
function Find-PowerShell7 {
    # PLATFORM: path of PowerShell 7 (Store alias path first: it survives Store updates), or $null.
    if ($env:AM_PWSH_PATH) { return $env:AM_PWSH_PATH }   # test hook: simulate a missing/broken PowerShell 7
    $alias = Join-Path $env:LOCALAPPDATA 'Microsoft\WindowsApps\pwsh.exe'
    if (Test-Path -LiteralPath $alias) { return $alias }
    $cmd = Get-Command pwsh.exe -ErrorAction SilentlyContinue | Where-Object { $_.Source -notmatch '\\WindowsApps\\Microsoft\.PowerShell_' } | Select-Object -First 1
    if ($cmd) { return $cmd.Source }
    return $null
}

function Invoke-HostHandover {
    # PLATFORM (Windows): this process is Windows PowerShell 5.1. Start the same script under PowerShell 7
    # and wait for its ready signal. $true = PowerShell 7 took over (this process should exit);
    # $false = it is missing, crashed or did not get ready in time -> carry on here in 5.1 (failsafe).
    param([string]$PwshPath, [int]$TimeoutSeconds = 45)
    $eventName = "Local\AutomatedMaintenance-HostReady-$PID"
    $ready = New-Object System.Threading.EventWaitHandle($false, [System.Threading.EventResetMode]::ManualReset, $eventName)
    try {
        $argList = @('-NoProfile', '-STA', '-ExecutionPolicy', 'Bypass', '-File', (Get-SelfPath), '-HostReadyEvent', $eventName)
        foreach ($sw in 'Diagnostic', 'NoPopup', 'ShowWindow', 'TestTasks') { if ((Get-Variable -Name $sw -Scope Script -ValueOnly)) { $argList += "-$sw" } }
        $psi = New-Object System.Diagnostics.ProcessStartInfo
        $psi.FileName = $PwshPath
        $psi.Arguments = ($argList | ForEach-Object { Format-CommandLineArg ([string]$_) }) -join ' '
        $psi.UseShellExecute = $false
        $psi.CreateNoWindow = $true          # no console window: nothing flashes at logon
        $psi.WorkingDirectory = $script:Root
        try { $child = [System.Diagnostics.Process]::Start($psi) }
        catch { Write-Log -Level WARN -Component 'Host' -EventName 'HandoverFailed' -Message "Could not start PowerShell 7 ($PwshPath); continuing in Windows PowerShell 5.1" -ErrorRecord $_; return $false }
        $null = $child.Handle
        $deadline = [DateTime]::UtcNow.AddSeconds($TimeoutSeconds)
        while ([DateTime]::UtcNow -lt $deadline) {
            if ($ready.WaitOne(250)) {
                Write-Log -Component 'Host' -EventName 'HandedOver' -Message "PowerShell 7 (pid $($child.Id)) is running the maintenance script; launcher exits"
                return $true
            }
            if ($child.HasExited) {
                Write-Log -Level WARN -Component 'Host' -EventName 'HandoverFailed' -Message "PowerShell 7 exited early (code $($child.ExitCode)) before it was ready; continuing in Windows PowerShell 5.1"
                return $false
            }
        }
        Write-Log -Level WARN -Component 'Host' -EventName 'HandoverFailed' -Message "PowerShell 7 (pid $($child.Id)) not ready after $TimeoutSeconds s; stopping it and continuing in Windows PowerShell 5.1"
        try { Stop-Process -Id $child.Id -Force -ErrorAction Stop } catch { Write-Log -Level WARN -Component 'Host' -EventName 'HandoverCleanupFailed' -Message $_.Exception.Message }
        return $false
    }
    finally { $ready.Dispose() }
}

function Send-HostReady {
    # Tells the 5.1 launcher that this PowerShell 7 process is up (lock held, hotkeys and GUI loaded).
    if (-not $HostReadyEvent) { return }
    try {
        $ev = [System.Threading.EventWaitHandle]::OpenExisting($HostReadyEvent)
        [void]$ev.Set(); $ev.Dispose()
        Write-Log -Component 'Host' -EventName 'Ready' -Message "Running on PowerShell $($PSVersionTable.PSVersion) (took over from the 5.1 launcher)"
    }
    catch { Write-Log -Level WARN -Component 'Host' -EventName 'ReadySignalFailed' -Message 'Launcher not found (it may have timed out)' -ErrorRecord $_ }
}

function Initialize-PlatformUi {
    # PLATFORM: load the GUI toolkit (Windows Forms) and console key handling.
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
    [System.Windows.Forms.Application]::EnableVisualStyles()
    # If a console is attached (manual/diagnostic run), make Ctrl+C there cancel the current task
    # instead of killing this orchestrator. Harmless when the console is hidden or absent.
    try { if (-not [Console]::IsInputRedirected) { [Console]::TreatControlCAsInput = $true; $script:ConsoleKeys = $true } }
    catch { $script:ConsoleKeys = $false }
}

function Show-HotkeyDetails {
    param($Owner, [string]$AhkScript)
    $font = 'Segoe UI'
    $f = New-Object System.Windows.Forms.Form
    $f.Text = 'Enabled Hotkeys'
    $f.StartPosition = 'CenterParent'
    $f.Size = New-Object System.Drawing.Size(760, 500)
    $f.FormBorderStyle = 'FixedDialog'
    $f.MaximizeBox = $false; $f.MinimizeBox = $false; $f.TopMost = $true

    $title = New-Object System.Windows.Forms.Label
    $title.Location = New-Object System.Drawing.Point(20, 15)
    $title.Size = New-Object System.Drawing.Size(700, 30)
    $title.Font = New-Object System.Drawing.Font($font, 12, [System.Drawing.FontStyle]::Bold)
    $title.Text = 'Currently Enabled Hotkeys'
    $f.Controls.Add($title)

    $grid = New-Object System.Windows.Forms.DataGridView
    $grid.Location = New-Object System.Drawing.Point(20, 55)
    $grid.Size = New-Object System.Drawing.Size(700, 320)
    $grid.AllowUserToAddRows = $false; $grid.AllowUserToDeleteRows = $false; $grid.AllowUserToResizeRows = $false
    $grid.ReadOnly = $true; $grid.MultiSelect = $false; $grid.RowHeadersVisible = $false
    $grid.SelectionMode = 'FullRowSelect'; $grid.AutoSizeRowsMode = 'AllCells'
    $grid.Font = New-Object System.Drawing.Font($font, 9)
    [void]$grid.Columns.Add('Shortcut', 'Shortcut')
    [void]$grid.Columns.Add('Action', 'Description')
    $grid.Columns['Shortcut'].Width = 220
    $grid.Columns['Action'].Width = 455
    $grid.ColumnHeadersDefaultCellStyle.Font = New-Object System.Drawing.Font($font, 9, [System.Drawing.FontStyle]::Bold)
    foreach ($h in $script:HotkeyList) { [void]$grid.Rows.Add($h[0], $h[1]) }
    $f.Controls.Add($grid)

    $path = New-Object System.Windows.Forms.Label
    $path.Location = New-Object System.Drawing.Point(20, 390)
    $path.Size = New-Object System.Drawing.Size(700, 25)
    $path.Font = New-Object System.Drawing.Font($font, 8)
    $path.Text = "Script: $AhkScript"
    $f.Controls.Add($path)

    $close = New-Object System.Windows.Forms.Button
    $close.Text = 'Close'
    $close.Location = New-Object System.Drawing.Point(630, 420)
    $close.Size = New-Object System.Drawing.Size(90, 30)
    $close.Add_Click({ $f.Close() })
    $f.Controls.Add($close)
    $f.AcceptButton = $close

    [void]$f.ShowDialog($Owner)
    $f.Dispose()
}

function Show-FormForeground {
    # If this process was started with a "hidden" show-state (e.g. Start-Process -WindowStyle Hidden),
    # Windows applies it to the first window shown, so a form can be "shown" yet invisible.
    # Explicitly show it again and bring it forward; log if it still is not visible.
    param([System.Windows.Forms.Form]$Form, [string]$What)
    [void][AmWin32]::ShowWindow($Form.Handle, 5)      # SW_SHOW
    $Form.TopMost = $true
    [void][AmWin32]::SetForegroundWindow($Form.Handle)
    $Form.Activate()
    if (-not [AmWin32]::IsWindowVisible($Form.Handle)) {
        Write-Log -Level ERROR -Component 'GUI' -EventName 'NotVisible' -Message "$What could not be made visible"
    }
}

function Open-MaintenanceLog {
    try { Start-Process -FilePath 'notepad.exe' -ArgumentList @("`"$script:LogPath`"") }
    catch { Write-Log -Level WARN -Component 'GUI' -EventName 'OpenLogFailed' -Message 'Could not open log' -ErrorRecord $_ }
}

function Show-StartupPopup {
    # Case B (maintenance not due): small nonmodal-style notice, bottom-left, 10 s countdown.
    # Returns: AutoDismissed | Skipped | RunAnyway
    param($HotkeyStatus, $Schedule, [int]$CountdownSeconds)

    $font = 'Segoe UI'
    $width = 430; $height = 235

    $form = New-Object System.Windows.Forms.Form
    $form.Text = $script:AppName
    $form.FormBorderStyle = 'FixedSingle'
    $form.MaximizeBox = $false; $form.MinimizeBox = $false
    $form.ShowInTaskbar = $false; $form.TopMost = $true
    $form.Size = New-Object System.Drawing.Size($width, $height)
    $wa = [System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea
    $form.StartPosition = 'Manual'
    $form.Location = New-Object System.Drawing.Point(($wa.Left + 15), ($wa.Bottom - $height - 15))

    $title = New-Object System.Windows.Forms.Label
    $title.Location = New-Object System.Drawing.Point(18, 15)
    $title.Size = New-Object System.Drawing.Size(390, 28)
    $title.Font = New-Object System.Drawing.Font($font, 12, [System.Drawing.FontStyle]::Bold)
    if ($HotkeyStatus.Ok) { $title.Text = 'AutoHotkey Hotkeys Enabled' }
    else { $title.Text = 'Hotkeys FAILED to start'; $title.ForeColor = [System.Drawing.Color]::Firebrick }
    $form.Controls.Add($title)

    $msg = New-Object System.Windows.Forms.Label
    $msg.Location = New-Object System.Drawing.Point(18, 48)
    $msg.Size = New-Object System.Drawing.Size(390, 38)
    $msg.Font = New-Object System.Drawing.Font($font, 9)
    $msg.Text = $HotkeyStatus.Message
    $form.Controls.Add($msg)

    $maint = New-Object System.Windows.Forms.Label
    $maint.Location = New-Object System.Drawing.Point(18, 88)
    $maint.Size = New-Object System.Drawing.Size(390, 44)
    $maint.Font = New-Object System.Drawing.Font($font, 9)
    $maint.Text = "Maintenance is up to date. Last run: $(Format-LocalTime $Schedule.LastSuccessUtc)`nNext due: $(Format-LocalTime $Schedule.NextEligibleUtc)"
    $maint.ForeColor = [System.Drawing.Color]::DarkGreen
    $form.Controls.Add($maint)

    $countdown = New-Object System.Windows.Forms.Label
    $countdown.Location = New-Object System.Drawing.Point(18, 137)
    $countdown.Size = New-Object System.Drawing.Size(390, 22)
    $countdown.Font = New-Object System.Drawing.Font($font, 9, [System.Drawing.FontStyle]::Bold)
    $countdown.Text = "Closing in $CountdownSeconds seconds..."
    $form.Controls.Add($countdown)

    $mkButton = {
        param($text, $x, $w)
        $b = New-Object System.Windows.Forms.Button
        $b.Text = $text
        $b.Location = New-Object System.Drawing.Point($x, 162)
        $b.Size = New-Object System.Drawing.Size($w, 32)
        $b.Font = New-Object System.Drawing.Font($font, 9)
        $form.Controls.Add($b)
        $b
    }
    $runBtn     = & $mkButton 'Run Anyway' 18 110
    $skipBtn    = & $mkButton 'Skip' 135 80
    $detailsBtn = & $mkButton 'Hotkeys' 222 80
    $logBtn     = & $mkButton 'Open Log' 309 90
    $runBtn.Font = New-Object System.Drawing.Font($font, 9, [System.Drawing.FontStyle]::Bold)

    $state = @{ Remaining = $CountdownSeconds; Outcome = 'Skipped' }
    $timer = New-Object System.Windows.Forms.Timer
    $timer.Interval = 1000
    $timer.Add_Tick({
        $state.Remaining--
        if ($state.Remaining -le 0) {
            $timer.Stop()
            $state.Outcome = 'AutoDismissed'
            Write-Log -Component 'GUI' -EventName 'AutoDismissed' -Message 'Notice closed by countdown'
            $form.Close()
        }
        else { $countdown.Text = "Closing in $($state.Remaining) seconds..." }
    })

    # A hotkey failure must be read: no auto-dismiss in that case.
    if (-not $HotkeyStatus.Ok) { $countdown.Text = 'Hotkeys need attention - this notice stays open.' }

    $runBtn.Add_Click({
        $timer.Stop()           # cancel the auto-dismiss immediately
        $state.Outcome = 'RunAnyway'
        Write-Log -Component 'GUI' -EventName 'RunAnyway' -Message 'User chose Run Anyway; opening maintenance window'
        $form.Close()
    })
    $skipBtn.Add_Click({
        $timer.Stop()
        $state.Outcome = 'Skipped'
        Write-Log -Component 'GUI' -EventName 'Skipped' -Message 'User skipped maintenance notice'
        $form.Close()
    })
    $detailsBtn.Add_Click({
        $timer.Stop()   # pause countdown while Details is shown
        Write-Log -Component 'GUI' -EventName 'DetailsOpened' -Message 'Hotkey details shown'
        Show-HotkeyDetails -Owner $form -AhkScript $HotkeyStatus.AhkScript
        if ($HotkeyStatus.Ok -and $state.Remaining -gt 0) { $timer.Start() }
    })
    $logBtn.Add_Click({ $timer.Stop(); $countdown.Text = 'Countdown paused.'; Open-MaintenanceLog })

    $form.CancelButton = $skipBtn
    $form.Add_Shown({ Show-FormForeground -Form $form -What 'Notice'; Write-Log -Component 'GUI' -EventName 'NoticeShown' -Message 'Not-due notice displayed'; if ($HotkeyStatus.Ok) { $timer.Start() } })
    $form.Add_FormClosed({ $timer.Stop(); $timer.Dispose() })

    [void]$form.ShowDialog()
    $form.Dispose()
    return $state.Outcome
}

# New-MaintenanceWindow only BUILDS the form and wires events, so tests can drive the
# checkboxes without displaying anything. Show-MaintenanceWindow displays it.
# UI state lives in $script:MaintUi so event handlers can reach it after the builder returns.
# Layout: left column = status, task selection, mode; right column = progress; bottom = actions.
function Get-UiSelection {
    # Snapshot of the current selection, in execution order.
    @($script:MaintUi.TaskBoxes | Where-Object { $_.Checked } | ForEach-Object { [string]$_.Tag })
}

function Update-SelectionSummary {
    $ui = $script:MaintUi
    if ($ui.Running) { return }
    $n = @(Get-UiSelection).Count
    $ui.StatusLabel.ForeColor = [System.Drawing.SystemColors]::ControlText
    $ui.StatusLabel.Text = "$n of $($ui.TaskBoxes.Count) tasks selected."
}

function Sync-MasterCheckbox {
    # Child changed -> master reflects "all checked". Guard flag prevents recursive events.
    $ui = $script:MaintUi
    if ($ui.Syncing) { return }
    $ui.Syncing = $true
    try {
        $all = @($ui.TaskBoxes | Where-Object { -not $_.Checked }).Count -eq 0
        if ($ui.MasterBox.Checked -ne $all) { $ui.MasterBox.Checked = $all }
    }
    finally { $ui.Syncing = $false }
    Update-SelectionSummary
}

function Sync-TaskCheckboxes {
    # Master changed -> every task follows it.
    $ui = $script:MaintUi
    if ($ui.Syncing) { return }
    $ui.Syncing = $true
    try { foreach ($b in $ui.TaskBoxes) { $b.Checked = $ui.MasterBox.Checked } }
    finally { $ui.Syncing = $false }
    Update-SelectionSummary
}

function Invoke-MaintenanceAction {
    # Handler for Run / Run & Shutdown / Run & Restart.
    param([ValidateSet('Run', 'RunShutdown', 'RunRestart')][string]$Action)
    $ui = $script:MaintUi
    if ($ui.Running) { return $false }   # never start a second run
    $selected = @(Get-UiSelection)
    $mode = if ($ui.BackgroundRadio.Checked) { 'Background' } else { 'Visible' }

    if ($selected.Count -eq 0) {
        Write-Log -Level WARN -Component 'GUI' -EventName 'EmptySelection' -Message "$Action rejected: no tasks selected"
        $ui.StatusLabel.ForeColor = [System.Drawing.Color]::Firebrick
        $ui.StatusLabel.Text = 'Select at least one task (or tick Run All Tasks) before running.'
        if (-not $ui.Silent) { [void][System.Windows.Forms.MessageBox]::Show($ui.Form, 'Please select at least one maintenance task to run.', $script:AppName, 'OK', 'Information') }
        return $false
    }

    if ($Action -ne 'Run' -and -not $ui.Silent) {
        $verb = if ($Action -eq 'RunShutdown') { 'SHUT DOWN' } else { 'RESTART' }
        $names = ($selected | ForEach-Object { '  - ' + $script:TaskCatalog[$_].Name }) -join "`n"
        $policyText = if ($ui.Config.PostActionPolicy -eq 'IgnoreFailures') { 'even if some tasks fail' } else { 'only if every task succeeds' }
        $sim = if ($script:SimulatePostActions) { "`n`nTEST MODE: the $($verb.ToLower()) will only be simulated." } else { '' }
        $answer = [System.Windows.Forms.MessageBox]::Show($ui.Form,
            "Run these tasks and then $verb the computer?`n`n$names`n`nThe $($verb.ToLower()) happens $policyText, after a $($ui.Config.PostActionCountdownSeconds)-second countdown, and never if you stop maintenance or cancel a task. Save your work first.$sim",
            $script:AppName, 'YesNo', 'Warning', 'Button2')
        if ($answer -ne 'Yes') {
            Write-Log -Component 'GUI' -EventName 'ConfirmDeclined' -Message "$Action not confirmed by user"
            return $false
        }
    }

    # Snapshot: the selection is frozen from here on.
    $ui.Result.Action = $Action
    $ui.Result.SelectedTaskIds = $selected
    $ui.Result.Mode = $mode
    Write-Log -Component 'GUI' -EventName 'RunRequested' -Message "Action=$Action Mode=$mode Tasks=$($selected -join ',')"
    if ($ui.Silent) { return $true }   # tests: selection logic only, no execution

    Start-MaintenanceSession -TaskIds $selected -Mode $mode -Action $Action -Config $ui.Config -State $ui.State -Catalog $script:TaskCatalog
    Set-UiRunning
    $ui.RunTimer.Start()
    return $true
}

function Invoke-SkipAction {
    # Skip = close without running. Never touches LastSuccessUtc. Disabled while a run is active.
    $ui = $script:MaintUi
    if ($ui.Running) { return }
    if ($ui.Result.Action -eq 'Closed') { $ui.Result.Action = 'Skipped' }
    if (-not $ui.Finished) { Write-Log -Component 'GUI' -EventName 'Skipped' -Message 'User skipped maintenance (last success unchanged)' }
    $ui.Form.Close()
}

function Invoke-UiKey {
    # Keyboard: Ctrl+C = cancel current task; C = skip the active countdown (retry wait / shutdown).
    param([System.Windows.Forms.Keys]$KeyCode, [bool]$Control)
    if ($KeyCode -ne [System.Windows.Forms.Keys]::C -or -not $script:MaintUi.Running) { return $false }
    if ($Control) {
        Write-Log -Level WARN -Component 'GUI' -EventName 'CtrlC' -Message 'Ctrl+C pressed in maintenance window: cancelling current task'
        [void](Request-TaskCancel -Reason 'User')
    }
    else { [void](Skip-ActiveCountdown) }
    Update-RunUi
    return $true
}

function Set-UiRunning {
    $ui = $script:MaintUi
    $ui.Running = $true
    foreach ($c in @($ui.MasterBox) + $ui.TaskBoxes + @($ui.VisibleRadio, $ui.BackgroundRadio)) { $c.Enabled = $false }
    foreach ($k in 'Run', 'RunShutdown', 'RunRestart', 'Skip') { $ui.Buttons[$k].Enabled = $false }
    $ui.Buttons.CancelTask.Enabled = $true
    $ui.Buttons.Stop.Enabled = $true
    $ui.ProgressList.Items.Clear()
    foreach ($id in $script:Run.Queue) {
        $item = New-Object System.Windows.Forms.ListViewItem($script:Run.Catalog[$id].Name)
        $item.Name = $id
        [void]$item.SubItems.Add('Pending'); [void]$item.SubItems.Add(''); [void]$item.SubItems.Add('')
        [void]$ui.ProgressList.Items.Add($item)
    }
    $ui.ProgressBar.Maximum = [Math]::Max(1, $script:Run.Queue.Count)
    $ui.ProgressBar.Value = 0
    Update-RunUi
}

function Format-Elapsed { param([TimeSpan]$Span) if ($Span.TotalHours -ge 1) { $Span.ToString('h\:mm\:ss') } else { $Span.ToString('mm\:ss') } }

function Update-RunUi {
    $ui = $script:MaintUi
    $r = $script:Run
    if (-not $ui -or -not $r -or -not $ui.Running) { return }
    $now = [DateTime]::UtcNow
    $done = 0
    foreach ($item in $ui.ProgressList.Items) {
        $t = $r.Session.Tasks[$item.Name]
        $status = [string]$t.Status
        if ($status -in $script:TerminalStatuses) { $done++ }
        $elapsed = ''
        if ($t.StartedUtc) {
            $end = if ($t.EndedUtc) { ConvertTo-UtcDate $t.EndedUtc } else { $now }
            $elapsed = Format-Elapsed ($end - (ConvertTo-UtcDate $t.StartedUtc))
        }
        $item.SubItems[1].Text = $status
        $item.SubItems[2].Text = $(if ($t.Attempts) { [string]$t.Attempts } else { '' })
        $item.SubItems[3].Text = $elapsed
        $item.ToolTipText = $(if ($t.Detail) { [string]$t.Detail } else { $status })
        $item.ForeColor = switch ($status) {
            'Succeeded' { [System.Drawing.Color]::DarkGreen } { $_ -in 'Failed', 'TimedOut' } { [System.Drawing.Color]::Firebrick }
            { $_ -in 'Cancelled', 'Skipped', 'CancellationRequested', 'Cancelling' } { [System.Drawing.Color]::DarkOrange }
            default { [System.Drawing.SystemColors]::ControlText }
        }
    }
    $ui.ProgressBar.Value = [Math]::Min($ui.ProgressBar.Maximum, $done)

    $text = ''
    if ($r.Current) {
        $c = $r.Current
        $name = $r.Catalog[$c.TaskId].Name
        $el = Format-Elapsed ($now - $c.AttemptStartUtc)
        if ($c.CancelReason) {
            $left = [Math]::Max(0, [int]($c.CancelRequestedUtc.AddSeconds($c.Grace) - $now).TotalSeconds)
            $text = "Cancelling $name ($($c.CancelReason))... " + $(if ($c.ForceKilled) { 'force-stopping its processes.' } else { "force stop in $left s if it does not exit." })
        }
        else {
            $pct = if ($null -ne $c.Percent) { " ($([int]$c.Percent)%)" } else { '' }
            $text = "Running: $name (attempt $($r.Session.Tasks[$c.TaskId].Attempts), $($c.Mode)) - elapsed $el, timeout $(Format-Elapsed ([TimeSpan]::FromMinutes($c.TimeoutMinutes)))$pct`n$($c.LastMessage)"
        }
    }
    elseif ($r.RetryWait) {
        $left = [Math]::Max(0, [int][Math]::Ceiling(($r.RetryWait.Until - $now).TotalSeconds))
        $text = "Retrying $($r.Catalog[$r.RetryWait.TaskId].Name) in $left s. Press C to retry now, Ctrl+C to cancel this task."
    }
    elseif ($r.PostCountdown) {
        $left = [Math]::Max(0, [int][Math]::Ceiling(($r.PostCountdown.Until - $now).TotalSeconds))
        $verb = $r.PostCountdown.Kind.ToLower()
        $sim = if ($script:SimulatePostActions) { ' [TEST MODE: simulated]' } else { '' }
        $text = "Maintenance finished. $($r.PostCountdown.Kind) in $(Format-Elapsed ([TimeSpan]::FromSeconds($left))).$sim`nPress C to $verb now, or Cancel $($r.PostCountdown.Kind) to stay on."
        $ui.Buttons.Stop.Text = "Cancel $($r.PostCountdown.Kind)"
    }
    elseif ($r.Session.StopRequested -and -not $r.Finalized) { $text = 'Stopping maintenance...' }
    $ui.CurrentLabel.Text = $text
}

function Set-UiFinished {
    $ui = $script:MaintUi
    $r = $script:Run
    Update-RunUi
    $ui.Running = $false
    $ui.Finished = $true
    $ui.RunTimer.Stop()
    $ui.Buttons.CancelTask.Enabled = $false
    $ui.Buttons.Stop.Enabled = $false
    $ui.Buttons.Stop.Text = 'Stop Maintenance'
    $ui.Buttons.Skip.Text = 'Close'
    $ui.Buttons.Skip.Enabled = $true
    $s = $r.Session
    $color = switch ($s.Status) { 'Succeeded' { [System.Drawing.Color]::DarkGreen } 'PartiallyCompleted' { [System.Drawing.Color]::DarkOrange } default { [System.Drawing.Color]::Firebrick } }
    $post = ''
    if ($s.PostAction) {
        $pa = $s.PostAction
        $post = if ($pa.Executed) { " $($pa.Kind) started." } elseif ($pa.Simulated -and $pa.Allowed -and -not $pa.Cancelled) { " $($pa.Kind) SIMULATED (test mode)." } elseif ($pa.Cancelled) { " $($pa.Kind) cancelled by user." } elseif (-not $pa.Allowed) { " $($pa.Kind) not performed: $($pa.Reason)." } else { '' }
    }
    $reboot = if ($s.RebootRequired) { ' A restart is required to finish installing updates.' } else { '' }
    $ui.StatusLabel.ForeColor = $color
    $ui.StatusLabel.Text = "Maintenance $($s.Status): $($s.Summary).$reboot$post"
    $ui.CurrentLabel.Text = 'Finished. Hover over a task for details, or open the log.'
    Start-UiAutoClose -Seconds ([int]$ui.Config.WindowAutoCloseSeconds)
}

function Start-UiAutoClose {
    # After a run: visible countdown on the Close button and in the progress panel; Keep Open stops it.
    param([int]$Seconds)
    $ui = $script:MaintUi
    if ($Seconds -le 0) { return }
    $ui.AutoCloseLeft = $Seconds
    $ui.Buttons.CancelTask.Visible = $false
    $ui.Buttons.KeepOpen.Visible = $true
    $ui.Buttons.KeepOpen.Enabled = $true
    Update-UiAutoCloseText
    if (-not $ui.Silent) { $ui.AutoCloseTimer.Start() }
    Write-Log -Component 'GUI' -EventName 'AutoCloseStarted' -Message "Window closes in $Seconds s unless Keep Open is pressed"
}

function Update-UiAutoCloseText {
    $ui = $script:MaintUi
    $ui.Buttons.Skip.Text = "Close ($($ui.AutoCloseLeft))"
    $ui.CurrentLabel.Text = "Finished. This window closes in $($ui.AutoCloseLeft) s - press Keep Open to stay.`nHover over a task for details, or open the log."
}

function Invoke-UiAutoCloseTick {
    # One second of the auto-close countdown. Returns $true when the window was closed.
    $ui = $script:MaintUi
    if ($ui.AutoCloseLeft -le 0) { return $false }
    $ui.AutoCloseLeft--
    if ($ui.AutoCloseLeft -le 0) {
        $ui.AutoCloseTimer.Stop()
        Write-Log -Component 'GUI' -EventName 'AutoClosed' -Message 'Maintenance window closed automatically after the run'
        $ui.AutoClosed = $true
        $ui.Form.Close()
        return $true
    }
    Update-UiAutoCloseText
    return $false
}

function Stop-UiAutoClose {
    $ui = $script:MaintUi
    $ui.AutoCloseTimer.Stop()
    $ui.AutoCloseLeft = 0
    $ui.Buttons.Skip.Text = 'Close'
    $ui.Buttons.KeepOpen.Enabled = $false
    $ui.Buttons.KeepOpen.Text = 'Kept open'
    $ui.CurrentLabel.Text = 'Finished. Window kept open - close it when you are done.'
    Write-Log -Component 'GUI' -EventName 'AutoCloseCancelled' -Message 'User chose Keep Open'
}

function Invoke-RunTimerTick {
    # Drives the runner from the UI thread without blocking it.
    try {
        Read-ConsoleKeys
        [void](Step-MaintenanceSession)
        if ($script:Run.Done) { Set-UiFinished } else { Update-RunUi }
    }
    catch {
        Write-Log -Level CRITICAL -Component 'Runner' -EventName 'TickFailed' -Message 'Unexpected runner error; stopping maintenance' -ErrorRecord $_
        try { Stop-MaintenanceSessionOnError } catch { Write-Log -Level CRITICAL -Component 'Runner' -EventName 'EmergencyStopFailed' -Message 'Emergency stop failed' -ErrorRecord $_ }
        Set-UiFinished
    }
}

function Read-ConsoleKeys {
    # When run from a console (e.g. -Diagnostic), Ctrl+C there cancels the current task instead of
    # killing the orchestrator (TreatControlCAsInput is set in MAIN). No-op without a console.
    if (-not $script:ConsoleKeys) { return }
    try {
        while ([Console]::KeyAvailable) {
            $k = [Console]::ReadKey($true)
            if ($k.Key -eq 'C') {
                $ctrl = [bool]($k.Modifiers -band [ConsoleModifiers]::Control)
                if ($ctrl) { Write-Log -Level WARN -Component 'Console' -EventName 'CtrlC' -Message 'Ctrl+C in orchestrator console: cancelling current task' }
                if ($script:MaintUi -and $script:MaintUi.Running) {
                    if ($ctrl) { [void](Request-TaskCancel -Reason 'User') } else { [void](Skip-ActiveCountdown) }
                }
            }
        }
    }
    catch { $script:ConsoleKeys = $false }
}

function New-MaintenanceWindow {
    param($HotkeyStatus, $Schedule, $State, $Config, [switch]$Silent)

    $font = 'Segoe UI'
    $tasks = Get-OrderedTasks -Config $Config

    $form = New-Object System.Windows.Forms.Form
    $form.Text = $script:AppName + $(if ($script:TestMode) { '  [TEST MODE - mock tasks, simulated shutdown]' } else { '' })
    $form.FormBorderStyle = 'FixedSingle'
    $form.MaximizeBox = $false
    $form.StartPosition = 'CenterScreen'
    $form.Font = New-Object System.Drawing.Font($font, 9)
    $form.KeyPreview = $true

    $script:MaintUi = @{
        Form = $form; Syncing = $false; Silent = [bool]$Silent; HotkeyStatus = $HotkeyStatus
        Config = $Config; State = $State; Running = $false; Finished = $false; AutoCloseLeft = 0; AutoClosed = $false; AutoCloseTimer = $null
        TaskBoxes = @(); MasterBox = $null; StatusLabel = $null; BackgroundRadio = $null; VisibleRadio = $null
        ProgressList = $null; ProgressBar = $null; CurrentLabel = $null; RunTimer = $null
        Buttons = @{}
        Result = [ordered]@{ Action = 'Closed'; SelectedTaskIds = @(); Mode = $null }
    }
    $ui = $script:MaintUi

    # --- Header (full width) -----------------------------------------------
    $title = New-Object System.Windows.Forms.Label
    $title.Location = New-Object System.Drawing.Point(14, 10)
    $title.Size = New-Object System.Drawing.Size(700, 30)
    $title.Font = New-Object System.Drawing.Font($font, 14, [System.Drawing.FontStyle]::Bold)
    $title.Text = $script:AppName + $(if ($script:TestMode) { ' - TEST MODE' } else { '' })
    $form.Controls.Add($title)

    $sched = New-Object System.Windows.Forms.Label
    $sched.Location = New-Object System.Drawing.Point(16, 44)
    $sched.Size = New-Object System.Drawing.Size(950, 52)
    $lastStatus = if ($State) { [string]$State.LastStatus } else { 'Unknown' }
    if ($Schedule.Due) {
        $sched.Text = "Maintenance is DUE - $($Schedule.Reason).`nLast successful run: $(Format-LocalTime $Schedule.LastSuccessUtc)    |    Last result: $lastStatus"
        $sched.ForeColor = [System.Drawing.Color]::DarkOrange
    }
    else {
        $hrs = [math]::Floor($Schedule.Remaining.TotalHours); $mins = $Schedule.Remaining.Minutes
        $sched.Text = "Maintenance is up to date (next due in ${hrs}h ${mins}m, $(Format-LocalTime $Schedule.NextEligibleUtc)).`nLast successful run: $(Format-LocalTime $Schedule.LastSuccessUtc)    |    Last result: $lastStatus"
        $sched.ForeColor = [System.Drawing.Color]::DarkGreen
    }
    if ($lastStatus -eq 'Interrupted') { $sched.Text += "`nThe previous maintenance run was interrupted; see the log for details." }
    $form.Controls.Add($sched)

    $hk = New-Object System.Windows.Forms.Label
    $hk.Location = New-Object System.Drawing.Point(16, 100)
    $hk.Size = New-Object System.Drawing.Size(700, 24)
    $hk.TextAlign = 'MiddleLeft'
    if ($HotkeyStatus.Ok) { $hk.Text = "Hotkeys: active (AutoHotkey pid $($HotkeyStatus.Pid))"; $hk.ForeColor = [System.Drawing.Color]::DarkGreen }
    else { $hk.Text = "Hotkeys: NOT running - $($HotkeyStatus.Message)"; $hk.ForeColor = [System.Drawing.Color]::Firebrick }
    $form.Controls.Add($hk)

    $hkBtn = New-Object System.Windows.Forms.Button
    $hkBtn.Text = 'Hotkeys...'
    $hkBtn.Location = New-Object System.Drawing.Point(740, 98)
    $hkBtn.Size = New-Object System.Drawing.Size(110, 28)
    $hkBtn.Add_Click({ Show-HotkeyDetails -Owner $script:MaintUi.Form -AhkScript $script:MaintUi.HotkeyStatus.AhkScript })
    $form.Controls.Add($hkBtn)

    $logBtn = New-Object System.Windows.Forms.Button
    $logBtn.Text = 'Open Log'
    $logBtn.Location = New-Object System.Drawing.Point(856, 98)
    $logBtn.Size = New-Object System.Drawing.Size(110, 28)
    $logBtn.Add_Click({ Open-MaintenanceLog })
    $form.Controls.Add($logBtn)

    # --- Left: task selection -------------------------------------------------
    $rowHeight = 58
    $grp = New-Object System.Windows.Forms.GroupBox
    $grp.Text = 'Tasks'
    $grp.Location = New-Object System.Drawing.Point(14, 134)
    $grp.Size = New-Object System.Drawing.Size(572, (62 + $rowHeight * $tasks.Count))
    $form.Controls.Add($grp)

    $master = New-Object System.Windows.Forms.CheckBox
    $master.Text = 'Run All Tasks'
    $master.Font = New-Object System.Drawing.Font($font, 10, [System.Drawing.FontStyle]::Bold)
    $master.Location = New-Object System.Drawing.Point(14, 24)
    $master.Size = New-Object System.Drawing.Size(540, 26)
    $master.Checked = $true                       # default for every fresh selection
    $grp.Controls.Add($master)
    $ui.MasterBox = $master

    $y = 56
    $boxes = @()
    foreach ($t in $tasks) {
        $cb = New-Object System.Windows.Forms.CheckBox
        $cb.Text = $t.Name
        $cb.Tag = $t.Id
        $cb.Font = New-Object System.Drawing.Font($font, 10)
        $cb.Location = New-Object System.Drawing.Point(34, $y)
        $cb.Size = New-Object System.Drawing.Size(520, 24)
        $cb.Checked = $true
        $grp.Controls.Add($cb)
        $boxes += $cb

        $d = New-Object System.Windows.Forms.Label
        $d.Text = $t.Description
        $d.ForeColor = [System.Drawing.Color]::DimGray
        $d.Location = New-Object System.Drawing.Point(54, ($y + 24))
        $d.Size = New-Object System.Drawing.Size(500, 30)
        $grp.Controls.Add($d)
        $y += $rowHeight
    }
    $ui.TaskBoxes = $boxes

    # Wire events after initial state is set so construction does not fire them.
    $master.Add_CheckedChanged({ Sync-TaskCheckboxes })
    foreach ($cb in $boxes) { $cb.Add_CheckedChanged({ Sync-MasterCheckbox }) }

    # --- Left: execution mode -------------------------------------------------
    $mg = New-Object System.Windows.Forms.GroupBox
    $mg.Text = 'Execution mode'
    $mg.Location = New-Object System.Drawing.Point(14, ($grp.Bottom + 8))
    $mg.Size = New-Object System.Drawing.Size(572, 94)
    $form.Controls.Add($mg)

    $vis = New-Object System.Windows.Forms.RadioButton
    $vis.Text = if ($Config.VisibleHost -eq 'WindowsTerminal') { 'Visible (Windows Terminal tab per task)' } else { 'Visible (console window per task)' }
    $vis.Location = New-Object System.Drawing.Point(14, 22)
    $vis.Size = New-Object System.Drawing.Size(250, 24)
    $mg.Controls.Add($vis)
    $bg = New-Object System.Windows.Forms.RadioButton
    $bg.Text = 'Background (no console windows)'
    $bg.Location = New-Object System.Drawing.Point(290, 22)
    $bg.Size = New-Object System.Drawing.Size(260, 24)
    $mg.Controls.Add($bg)
    if ($Config.DefaultExecutionMode -eq 'Background') { $bg.Checked = $true } else { $vis.Checked = $true }
    $ui.VisibleRadio = $vis; $ui.BackgroundRadio = $bg

    $note = New-Object System.Windows.Forms.Label
    $note.Text = 'Progress and errors always appear in this window and the log. Tasks that need admin rights or user interaction may show their own windows in either mode.'
    $note.ForeColor = [System.Drawing.Color]::DimGray
    $note.Location = New-Object System.Drawing.Point(14, 48)
    $note.Size = New-Object System.Drawing.Size(545, 38)
    $mg.Controls.Add($note)

    # --- Right: progress ------------------------------------------------------
    $pg = New-Object System.Windows.Forms.GroupBox
    $pg.Text = 'Progress'
    $pg.Location = New-Object System.Drawing.Point(598, 134)
    $pg.Size = New-Object System.Drawing.Size(370, ($mg.Bottom - 134))
    $form.Controls.Add($pg)

    $lv = New-Object System.Windows.Forms.ListView
    $lv.View = 'Details'; $lv.FullRowSelect = $true; $lv.HeaderStyle = 'Nonclickable'; $lv.ShowItemToolTips = $true
    $lv.Location = New-Object System.Drawing.Point(10, 22)
    $lv.Size = New-Object System.Drawing.Size(350, ($pg.Height - 170))
    [void]$lv.Columns.Add('Task', 160); [void]$lv.Columns.Add('Status', 100); [void]$lv.Columns.Add('Try', 32); [void]$lv.Columns.Add('Time', 52)
    $pg.Controls.Add($lv)
    $ui.ProgressList = $lv

    $cur = New-Object System.Windows.Forms.Label
    $cur.Location = New-Object System.Drawing.Point(10, ($lv.Bottom + 6))
    $cur.Size = New-Object System.Drawing.Size(350, 76)
    $cur.Text = 'Not started.'
    $pg.Controls.Add($cur)
    $ui.CurrentLabel = $cur

    $pb = New-Object System.Windows.Forms.ProgressBar
    $pb.Location = New-Object System.Drawing.Point(10, ($cur.Bottom + 4))
    $pb.Size = New-Object System.Drawing.Size(350, 16)
    $pb.Style = 'Continuous'
    $pg.Controls.Add($pb)
    $ui.ProgressBar = $pb

    $keys = New-Object System.Windows.Forms.Label
    $keys.Location = New-Object System.Drawing.Point(10, ($pb.Bottom + 6))
    $keys.Size = New-Object System.Drawing.Size(350, 36)
    $keys.ForeColor = [System.Drawing.Color]::DimGray
    $keys.Text = "Bar = tasks completed (not time remaining).`nKeys: Ctrl+C cancel current task, C skip countdown."
    $pg.Controls.Add($keys)

    # --- Bottom: status line + buttons ----------------------------------------
    $status = New-Object System.Windows.Forms.Label
    $status.Location = New-Object System.Drawing.Point(16, ($mg.Bottom + 8))
    $status.Size = New-Object System.Drawing.Size(950, 34)
    $form.Controls.Add($status)
    $ui.StatusLabel = $status

    $btnTop = $status.Bottom + 4
    $mk = {
        param($text, $x, $w, $bold)
        $b = New-Object System.Windows.Forms.Button
        $b.Text = $text
        $b.Location = New-Object System.Drawing.Point($x, $btnTop)
        $b.Size = New-Object System.Drawing.Size($w, 36)
        if ($bold) { $b.Font = New-Object System.Drawing.Font($font, 9, [System.Drawing.FontStyle]::Bold) }
        $form.Controls.Add($b)
        $b
    }
    $runBtn      = & $mk 'Run' 14 110 $true
    $shutdownBtn = & $mk 'Run && Shutdown' 132 140 $false
    $restartBtn  = & $mk 'Run && Restart' 280 140 $false
    $skipBtn     = & $mk 'Skip' 476 110 $false
    $cancelBtn   = & $mk 'Cancel Task (Ctrl+C)' 598 175 $false
    $stopBtn     = & $mk 'Stop Maintenance' 781 187 $false
    $keepBtn     = & $mk 'Keep Open' 598 175 $true          # replaces Cancel Task after a run (auto-close countdown)
    $keepBtn.Visible = $false
    $cancelBtn.Enabled = $false; $stopBtn.Enabled = $false
    $ui.Buttons = @{ Run = $runBtn; RunShutdown = $shutdownBtn; RunRestart = $restartBtn; Skip = $skipBtn; CancelTask = $cancelBtn; Stop = $stopBtn; KeepOpen = $keepBtn }
    $keepBtn.Add_Click({ Stop-UiAutoClose })
    $acTimer = New-Object System.Windows.Forms.Timer
    $acTimer.Interval = 1000
    $acTimer.Add_Tick({ [void](Invoke-UiAutoCloseTick) })
    $ui.AutoCloseTimer = $acTimer

    $runBtn.Add_Click({ [void](Invoke-MaintenanceAction -Action Run) })
    $shutdownBtn.Add_Click({ [void](Invoke-MaintenanceAction -Action RunShutdown) })
    $restartBtn.Add_Click({ [void](Invoke-MaintenanceAction -Action RunRestart) })
    $skipBtn.Add_Click({ Invoke-SkipAction })
    $cancelBtn.Add_Click({
        Write-Log -Level WARN -Component 'GUI' -EventName 'CancelTaskClicked' -Message 'Cancel Task button pressed'
        [void](Request-TaskCancel -Reason 'User'); Update-RunUi
    })
    $stopBtn.Add_Click({ Request-SessionStop; Update-RunUi })

    $timer = New-Object System.Windows.Forms.Timer
    $timer.Interval = 300
    $timer.Add_Tick({ Invoke-RunTimerTick })
    $ui.RunTimer = $timer

    $form.Add_KeyDown({
        param($src, $e)
        if (Invoke-UiKey -KeyCode $e.KeyCode -Control $e.Control) { $e.Handled = $true; $e.SuppressKeyPress = $true }
    })

    $form.ClientSize = New-Object System.Drawing.Size(982, ($btnTop + 36 + 14))
    $form.Add_Shown({
        Write-Log -Component 'GUI' -EventName 'WindowShown' -Message "Maintenance window displayed (tasks: $((@($script:MaintUi.TaskBoxes) | ForEach-Object Tag) -join ','))"
        # Stays TopMost until the user first activates it (Windows may refuse to bring a background
        # process to the front, and the window must not hide behind other apps at logon).
        Show-FormForeground -Form $script:MaintUi.Form -What 'Maintenance window'
    })
    $form.Add_Activated({
        $f = $script:MaintUi.Form
        if ($f.TopMost -and $f.Visible -and [AmWin32]::GetForegroundWindow() -eq $f.Handle) { $f.TopMost = $false }
    })
    $form.Add_FormClosing({
        param($src, $e)
        $ui = $script:MaintUi
        if ($ui.Running) {
            if ($script:Run -and $script:Run.PostCountdown) {
                Request-SessionStop        # closing during the shutdown countdown cancels the shutdown
                Set-UiFinished
                return
            }
            $e.Cancel = $true
            $ui.StatusLabel.ForeColor = [System.Drawing.Color]::Firebrick
            $ui.StatusLabel.Text = 'Maintenance is running. Use Stop Maintenance first; the window can be closed when it has finished.'
            return
        }
        if ($ui.Result.Action -eq 'Closed') {
            Write-Log -Component 'GUI' -EventName 'WindowClosed' -Message 'Maintenance window closed without choosing an action (treated as Skip)'
        }
    })
    $form.Add_FormClosed({ $script:MaintUi.RunTimer.Stop(); $script:MaintUi.RunTimer.Dispose(); $script:MaintUi.AutoCloseTimer.Stop(); $script:MaintUi.AutoCloseTimer.Dispose() })

    Update-SelectionSummary
    return $ui
}

function Show-MaintenanceWindow {
    # Case A (due) or Run Anyway. Stays open until the user chooses. Returns the Result snapshot.
    param($HotkeyStatus, $Schedule, $State, $Config)
    $ui = New-MaintenanceWindow -HotkeyStatus $HotkeyStatus -Schedule $Schedule -State $State -Config $Config
    [void]$ui.Form.ShowDialog()
    $result = [pscustomobject]$ui.Result
    if ($script:Run) {
        $result | Add-Member -NotePropertyName SessionStatus -NotePropertyValue $script:Run.Session.Status
    }
    $ui.Form.Dispose()
    return $result
}

   # 0xC000013A STATUS_CONTROL_C_EXIT
function Test-IsAdmin {
    ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole(
        [Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Format-CommandLineArg {
    # Quote one argument for a Windows command line (CommandLineToArgvW rules).
    param([string]$Value)
    if ($Value -ne '' -and $Value -notmatch '[\s"]') { return $Value }
    '"' + (($Value -replace '(\\*)"', '$1$1\"') -replace '(\\+)$', '$1$1') + '"'
}

function Resolve-WindowsTerminal {
    $p = [string]$script:Run.Config.WindowsTerminalPath
    if (-not $p) { $p = Join-Path $env:LOCALAPPDATA 'Microsoft\WindowsApps\wt.exe' }
    $p = [Environment]::ExpandEnvironmentVariables($p)
    if (Test-Path -LiteralPath $p) { return $p }
    return $null
}

function Get-PlatformVisibleHost {
    # PLATFORM: which host shows a Visible worker. Windows: a Windows Terminal tab, else a console window.
    param($Config, [string]$TaskId)
    if ($Config.VisibleHost -eq 'WindowsTerminal') {
        if (Resolve-WindowsTerminal) { return 'WindowsTerminal' }
        Write-Log -Level WARN -Component $TaskId -EventName 'TerminalMissing' -Message 'Windows Terminal (wt.exe) not found; using a console window'
    }
    return 'Console'
}

function Get-WorkerHostPath {
    # PLATFORM: executable that runs a worker. 'Default' = the PowerShell running this script;
    # 'WindowsPowerShell' = powershell.exe 5.1 (WinRT-dependent workers such as Quick Heal OCR).
    param([string]$Runtime = 'Default')
    if ($Runtime -eq 'WindowsPowerShell') { return (Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe') }
    return [System.Diagnostics.Process]::GetCurrentProcess().MainModule.FileName
}

function Invoke-PlatformWorkerLaunch {
    # PLATFORM: start this script in worker mode on a host. Returns @{ Process; Deferred }.
    # Deferred = the returned process is only a launcher (Windows Terminal); the runner then attaches
    # to the worker through its "start" record. Throws if the launch fails.
    param([ValidateSet('Hidden', 'Console', 'WindowsTerminal')][string]$HostKind, [string]$Runtime,
        [string[]]$ArgumentList, [string]$WorkingDirectory, [string]$Title)
    $exe = Get-WorkerHostPath -Runtime $Runtime
    $workerArgs = (@('-NoProfile', '-ExecutionPolicy', 'Bypass') + $ArgumentList | ForEach-Object { Format-CommandLineArg ([string]$_) }) -join ' '
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.WorkingDirectory = $WorkingDirectory
    switch ($HostKind) {
        'Hidden' { $psi.FileName = $exe; $psi.Arguments = $workerArgs; $psi.UseShellExecute = $false; $psi.CreateNoWindow = $true }
        'Console' { $psi.FileName = $exe; $psi.Arguments = $workerArgs; $psi.UseShellExecute = $true; $psi.WindowStyle = 'Normal' }
        'WindowsTerminal' {
            $psi.FileName = Resolve-WindowsTerminal
            # ';' separates wt sub-commands, so escape any in the command line.
            $psi.Arguments = ("-w AutomatedMaintenance new-tab --title $(Format-CommandLineArg $Title) -d $(Format-CommandLineArg $WorkingDirectory) $(Format-CommandLineArg $exe) $workerArgs").Replace(';', '\;')
            $psi.UseShellExecute = $true
        }
    }
    $proc = [System.Diagnostics.Process]::Start($psi)
    [pscustomobject]@{ Process = $proc; Deferred = ($HostKind -eq 'WindowsTerminal') }
}

function Stop-OwnedProcessTree {
    # Terminates ONLY the worker we started and its descendants. The root is verified by PID + start
    # time (PID reuse guard); children must have been created after their parent.
    param([int]$RootPid, [DateTime]$RootStart, [string]$Component = 'Runner')
    try {
        $root = Get-Process -Id $RootPid -ErrorAction Stop
        if ([Math]::Abs(($root.StartTime - $RootStart).TotalSeconds) -gt 2) {
            Write-Log -Level WARN -Component $Component -EventName 'PidReused' -Message "pid $RootPid now belongs to another process; not terminating"
            return
        }
    }
    catch { Write-Log -Component $Component -EventName 'AlreadyExited' -Message "pid $RootPid already exited"; return }

    $all = @(Get-CimInstance -ClassName Win32_Process -Property ProcessId, ParentProcessId, CreationDate, Name)
    $tree = New-Object System.Collections.Generic.List[object]
    $queue = New-Object System.Collections.Queue
    $queue.Enqueue(@{ Pid = $RootPid; Start = $RootStart })
    while ($queue.Count -gt 0) {
        $p = $queue.Dequeue()
        foreach ($ch in $all) {
            if ($ch.ParentProcessId -eq $p.Pid -and $ch.ProcessId -ne $p.Pid -and $ch.CreationDate -ge $p.Start.AddSeconds(-1)) {
                $tree.Add($ch)
                $queue.Enqueue(@{ Pid = [int]$ch.ProcessId; Start = $ch.CreationDate })
            }
        }
    }
    for ($i = $tree.Count - 1; $i -ge 0; $i--) {       # deepest descendants first
        $ch = $tree[$i]
        try { Stop-Process -Id $ch.ProcessId -Force -ErrorAction Stop; Write-Log -Level WARN -Component $Component -EventName 'Terminated' -Message "Child $($ch.Name) pid $($ch.ProcessId)" }
        catch { Write-Log -Level WARN -Component $Component -EventName 'TerminateFailed' -Message "Child $($ch.Name) pid $($ch.ProcessId): $($_.Exception.Message)" }
    }
    try { Stop-Process -Id $RootPid -Force -ErrorAction Stop; Write-Log -Level WARN -Component $Component -EventName 'Terminated' -Message "Worker pid $RootPid" }
    catch { Write-Log -Level ERROR -Component $Component -EventName 'TerminateFailed' -Message "Worker pid ${RootPid}: $($_.Exception.Message)" }
}

function Invoke-PlatformShutdown {
    # PLATFORM: shut down / restart the machine shortly. Returns a description; throws on failure.
    param([ValidateSet('Shutdown', 'Restart')][string]$Kind)
    $flag = if ($Kind -eq 'Shutdown') { '/s' } else { '/r' }
    $shutdownExe = Join-Path $env:SystemRoot 'System32\shutdown.exe'
    $out = & $shutdownExe $flag /t 10 /d p:0:0 /c "Automated Maintenance Script: maintenance finished" 2>&1
    if ($LASTEXITCODE -ne 0) { throw "shutdown.exe exited with code ${LASTEXITCODE}: $out" }
    "in 10 s via shutdown.exe $flag"
}

function Register-MaintenanceTask {
    $isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole(
        [Security.Principal.WindowsBuiltInRole]::Administrator)
    if (-not $isAdmin) { throw 'Registering the task requires an elevated (Run as administrator) PowerShell.' }

    $user = "$env:USERDOMAIN\$env:USERNAME"
    $scriptPath = Join-Path $script:Root 'AutomatedMaintenance.ps1'
    # Always launched by Windows PowerShell 5.1 (part of Windows, cannot go missing). At start-up it
    # hands over to PowerShell 7 when PreferredHost = PowerShell7 and falls back to itself if
    # PowerShell 7 is missing or fails - so a broken PowerShell 7 never costs you a logon.
    $psExe = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'

    # conhost --headless gives PowerShell a console that is never shown, so no blue window flashes
    # at logon (-WindowStyle Hidden only hides the console after it has already appeared).
    $conhost = Join-Path $env:SystemRoot 'System32\conhost.exe'
    $action = New-ScheduledTaskAction -Execute $conhost `
        -Argument "--headless `"$psExe`" -NoProfile -STA -ExecutionPolicy Bypass -File `"$scriptPath`"" `
        -WorkingDirectory $script:Root
    $trigger = New-ScheduledTaskTrigger -AtLogOn -User $user
    # Interactive + Highest: runs in the user's desktop session (GUI visible) with admin rights,
    # so AutoHotkey is elevated too and hotkeys work inside admin windows.
    $principal = New-ScheduledTaskPrincipal -UserId $user -LogonType Interactive -RunLevel Highest
    $settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries `
        -MultipleInstances IgnoreNew -ExecutionTimeLimit ([TimeSpan]::Zero) -StartWhenAvailable

    $desc = 'Starts hotkeys (AutoHotkey) at logon and runs the interactive maintenance workflow. Entry point: ' + $scriptPath
    Register-ScheduledTask -TaskName $script:ScheduledTaskName -Action $action -Trigger $trigger -Principal $principal `
        -Settings $settings -Description $desc -Force | Out-Null
    Write-Log -Component 'Setup' -EventName 'TaskRegistered' -Message "Task '$script:ScheduledTaskName' registered for $user -> $psExe $scriptPath"
}

####################################################################################################
# LAYER 3 - TASKS: WINDOWS
####################################################################################################
# Task catalog, worker dispatch table and one worker function per maintenance task.

$script:TaskCatalog = [ordered]@{
    WindowsUpdate = New-TaskDefinition -Id 'WindowsUpdate' -Name 'Windows Updates' `
        -Description 'Search for, download and install Windows updates. Needs admin; may require a restart.' `
        -RequiresAdmin $true -Worker 'WindowsUpdate' -TimeoutMinutes 180 -RetryCount 1 -RetryDelaySeconds 120 -CancelGraceSeconds 900 `
        -Settings @{ DryRun = $false; IncludeDrivers = $false; IncludeOptional = $false; ExcludeKBs = @() }
    StoreUpdate = New-TaskDefinition -Id 'StoreUpdate' -Name 'Microsoft Store Updates' `
        -Description 'Update installed Microsoft Store apps through winget (msstore source).' `
        -Worker 'StoreUpdate' -TimeoutMinutes 60 -RetryCount 1 -RetryDelaySeconds 60 -CancelGraceSeconds 600 `
        -Settings @{ DryRun = $false; WingetPath = ''; ExcludeIds = @() }
    DriveOptimization = New-TaskDefinition -Id 'DriveOptimization' -Name 'Drive Optimization' `
        -Description 'Optimize every fixed volume incl. hidden ones (Recovery, EFI): ReTrim SSDs, defragment HDDs. Needs admin.' `
        -RequiresAdmin $true -Worker 'DriveOptimization' -TimeoutMinutes 180 `
        -Settings @{ IncludeHiddenVolumes = $true; ExcludeVolumes = @(); OnlyVolumes = @(); DryRun = $false }
    TempCleanup = New-TaskDefinition -Id 'TempCleanup' -Name 'Temporary Files Cleanup' `
        -Description 'Delete files older than 3 days from your Temp folder and Windows\Temp. Files in use are skipped.' `
        -Worker 'TempCleanup' -TimeoutMinutes 30 `
        -Settings @{ Locations = @('%TEMP%', '%SystemRoot%\Temp'); MinAgeHours = 72; RemoveEmptyFolders = $true; DryRun = $false }
    QuickHealBooster = New-TaskDefinition -Id 'QuickHealBooster' -Name 'Quick Heal Performance Booster' `
        -Description 'Runs Quick Heal PC Tuner > Performance Booster (disk, registry, traces cleanup; defrag at next reboot). Drives the Quick Heal window; needs admin.' `
        -RequiresAdmin $true -Worker 'QuickHealBooster' -TimeoutMinutes 45 -CancelGraceSeconds 60 -Runtime 'WindowsPowerShell' `
        -Settings @{ Items = @{ DiskCleanup = $true; RegistryCleanup = $true; TracesCleanup = $true; Defragmenter = $true }; DryRun = $false; CloseWindowWhenDone = $true }
}

function Get-TestTaskCatalog {
    # Safe mock tasks for -TestTasks mode and automated tests. Nothing here touches the system.
    $w = 'Mock'
    [ordered]@{
        MockSuccess = New-TaskDefinition -Id 'MockSuccess' -Name 'Mock: succeeds' -Description 'Counts down 8 s (press C in its console to skip), then succeeds.' -Worker $w -WorkerArgs @('-Behavior', 'Succeed', '-Seconds', '8') -TimeoutMinutes 1
        MockRetry   = New-TaskDefinition -Id 'MockRetry' -Name 'Mock: transient failure, then success' -Description 'Fails once with a retryable error, succeeds on the retry (5 s retry countdown).' -Worker $w -WorkerArgs @('-Behavior', 'RetryOnce') -TimeoutMinutes 1 -RetryCount 1 -RetryDelaySeconds 5
        MockFail    = New-TaskDefinition -Id 'MockFail' -Name 'Mock: fails' -Description 'Reports a non-retryable failure.' -Worker $w -WorkerArgs @('-Behavior', 'Fail') -TimeoutMinutes 1
        MockReboot  = New-TaskDefinition -Id 'MockReboot' -Name 'Mock: needs restart' -Description 'Succeeds and reports that a restart is required.' -Worker $w -WorkerArgs @('-Behavior', 'Reboot', '-Seconds', '3') -TimeoutMinutes 1
        MockHang    = New-TaskDefinition -Id 'MockHang' -Name 'Mock: hangs (15 s timeout)' -Description 'Ignores cancellation and spawns a child; must be force-stopped as a process tree after its 15 s timeout.' -Worker $w -WorkerArgs @('-Behavior', 'Hang') -TimeoutMinutes 0.25
    }
}

function Initialize-QuickHealUi {
# QuickHealUi.ps1 - screen-level automation helpers for the Quick Heal Total Security UI.
#
# Why this approach: the Quick Heal UI is rendered by the Sciter engine (window class H-SMILE-FRAME*),
# which exposes NO UI Automation elements and Quick Heal has no command-line interface for PC Tuner.
# So the UI is driven like a person would, but without taking over the mouse:
#   * capture:  PrintWindow (works while the window is covered; not while minimized -> it is restored)
#   * reading:  Windows built-in OCR (Windows.Media.Ocr, Windows PowerShell 5.1 only)
#   * clicking: WM_MOUSEMOVE/LBUTTONDOWN/LBUTTONUP posted to the window (cursor and focus untouched)
#   * every click is verified by re-reading the screen and retried, because Sciter occasionally
#     ignores a first click
# Coordinates are the window's logical pixels; this script must stay DPI-unaware (do not call
# SetProcessDPIAware) so capture, OCR and click coordinates share one coordinate space.
# Requires elevation when Quick Heal's UI is elevated (UIPI blocks messages from a lower level).

Add-Type -AssemblyName System.Drawing, System.Runtime.WindowsRuntime
if (-not ('QhNative' -as [type])) {
    Add-Type -ReferencedAssemblies System.Drawing @"
using System; using System.Text; using System.Threading; using System.Drawing; using System.Collections.Generic; using System.Runtime.InteropServices;
public static class QhNative {
    [DllImport("user32.dll")] public static extern bool IsHungAppWindow(IntPtr h);
    // PrintWindow sends WM_PRINT synchronously and blocks forever if the target UI thread is busy.
    // Run it on a background thread and give up after timeoutMs (returns null).
    public static Bitmap CaptureWithTimeout(IntPtr h, int w, int ht, int timeoutMs) {
        Bitmap result = null;
        var t = new Thread(() => {
            var b = new Bitmap(w, ht);
            using (var g = Graphics.FromImage(b)) { IntPtr dc = g.GetHdc(); try { PrintWindow(h, dc, 2); } finally { g.ReleaseHdc(dc); } }
            result = b;
        });
        t.IsBackground = true; t.Start();
        return t.Join(timeoutMs) ? result : null;
    }
    [StructLayout(LayoutKind.Sequential)] public struct RECT { public int L, T, R, B; }
    [StructLayout(LayoutKind.Sequential)] public struct POINT { public int X, Y; }
    public delegate bool EnumProc(IntPtr h, IntPtr l);
    [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
    [DllImport("user32.dll")] public static extern bool ClientToScreen(IntPtr h, ref POINT p);
    [DllImport("user32.dll")] public static extern bool PrintWindow(IntPtr h, IntPtr dc, uint f);
    [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
    [DllImport("user32.dll")] public static extern bool IsIconic(IntPtr h);
    [DllImport("user32.dll")] public static extern bool IsWindow(IntPtr h);
    [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr h, int cmd);
    [DllImport("user32.dll")] static extern bool EnumWindows(EnumProc cb, IntPtr l);
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
    [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
    public static bool IsWindowVisible2(IntPtr h) { return IsWindow(h) && IsWindowVisible(h); }
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
    public static List<string> VisibleWindows(uint pid) {
        var r = new List<string>();
        EnumWindows((h, l) => {
            uint p; GetWindowThreadProcessId(h, out p);
            if (p == pid && IsWindowVisible(h)) {
                var t = new StringBuilder(256); var c = new StringBuilder(128);
                GetWindowText(h, t, 256); GetClassName(h, c, 128);
                r.Add(h.ToInt64() + "|" + c + "|" + t);
            }
            return true;
        }, IntPtr.Zero);
        return r;
    }
}
"@
}

$null = [Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType = WindowsRuntime]
$null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics, ContentType = WindowsRuntime]
$null = [Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime]
$null = [Windows.Globalization.Language, Windows.Globalization, ContentType = WindowsRuntime]
$script:QhAsTask = [System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
    $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' } | Select-Object -First 1
function Wait-QhWinRt($Operation, [type]$ResultType) {
    $task = $script:QhAsTask.MakeGenericMethod($ResultType).Invoke($null, @($Operation))
    if (-not $task.Wait(15000)) { throw 'Windows OCR call timed out' }
    $task.Result
}
$script:QhOcr = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage((New-Object Windows.Globalization.Language 'en-US'))
if (-not $script:QhOcr) { $script:QhOcr = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages() }

$script:QhTitle = 'Quick Heal Total Security'
$script:QhShotFile = Join-Path ([IO.Path]::GetTempPath()) ("qh-ui-{0}.png" -f $PID)

function Get-QhProcess {
    Get-Process scanner -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowTitle -eq $script:QhTitle } | Select-Object -First 1
}

function Get-QhWindows {
    # All visible top-level windows of the Quick Heal UI process (main window + any popup windows).
    param([int]$ProcessId)
    foreach ($w in [QhNative]::VisibleWindows([uint32]$ProcessId)) {
        $p = $w -split '\|', 3
        [pscustomobject]@{ Handle = [IntPtr][long]$p[0]; Class = $p[1]; Title = $p[2] }
    }
}

$script:QhLastHung = $false
function Save-QhCapture {
    # Returns the PNG path, or $null if Quick Heal is not responding (capture skipped / timed out).
    param([IntPtr]$Handle, [string]$Path = $script:QhShotFile, [int]$TimeoutMs = 3000)
    $r = New-Object QhNative+RECT
    if (-not [QhNative]::GetWindowRect($Handle, [ref]$r)) { throw 'Quick Heal window is gone' }
    if ([QhNative]::IsHungAppWindow($Handle)) { $script:QhLastHung = $true; return $null }
    $bmp = [QhNative]::CaptureWithTimeout($Handle, [Math]::Max(1, $r.R - $r.L), [Math]::Max(1, $r.B - $r.T), $TimeoutMs)
    if (-not $bmp) { $script:QhLastHung = $true; return $null }
    $script:QhLastHung = $false
    try { $bmp.Save($Path, [Drawing.Imaging.ImageFormat]::Png) } finally { $bmp.Dispose() }
    return $Path
}

function Read-QhText {
    # OCR lines of a captured PNG: Text, X, Y, W, H, CX, CY (window logical pixels).
    param([string]$Png)
    $file = Wait-QhWinRt ([Windows.Storage.StorageFile]::GetFileFromPathAsync($Png)) ([Windows.Storage.StorageFile])
    $stream = Wait-QhWinRt ($file.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
    try {
        $dec = Wait-QhWinRt ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
        $sb = Wait-QhWinRt ($dec.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
        $res = Wait-QhWinRt ($script:QhOcr.RecognizeAsync($sb)) ([Windows.Media.Ocr.OcrResult])
    }
    finally { $stream.Dispose() }
    foreach ($ln in $res.Lines) {
        $ws = @($ln.Words)
        $x1 = ($ws | ForEach-Object { $_.BoundingRect.X } | Measure-Object -Minimum).Minimum
        $y1 = ($ws | ForEach-Object { $_.BoundingRect.Y } | Measure-Object -Minimum).Minimum
        $x2 = ($ws | ForEach-Object { $_.BoundingRect.X + $_.BoundingRect.Width } | Measure-Object -Maximum).Maximum
        $y2 = ($ws | ForEach-Object { $_.BoundingRect.Y + $_.BoundingRect.Height } | Measure-Object -Maximum).Maximum
        [pscustomobject]@{ Text = $ln.Text; X = [int]$x1; Y = [int]$y1; W = [int]($x2 - $x1); H = [int]($y2 - $y1); CX = [int](($x1 + $x2) / 2); CY = [int](($y1 + $y2) / 2) }
    }
}

function Get-QhScreen {
    # Snapshot of every visible Quick Heal window: @{ Main; Windows = @(@{Handle; Class; Title; IsMain; Png; Lines}) }
    param([System.Diagnostics.Process]$Process)
    $main = $Process.MainWindowHandle
    if ([QhNative]::IsIconic($main)) { [void][QhNative]::ShowWindow($main, 9); Start-Sleep -Milliseconds 700 }   # SW_RESTORE
    $wins = @()
    $i = 0
    foreach ($w in @(Get-QhWindows -ProcessId $Process.Id)) {
        $i++
        $png = $script:QhShotFile -replace '\.png$', "-$i.png"
        $lines = @()
        try { if (Save-QhCapture -Handle $w.Handle -Path $png) { $lines = @(Read-QhText $png) } else { $png = $null } }
        catch { $lines = @(); $png = $null }
        $wins += [pscustomobject]@{ Handle = $w.Handle; Class = $w.Class; Title = $w.Title; IsMain = ($w.Handle -eq $main); Png = $png; Lines = $lines }
    }
    [pscustomobject]@{ Main = $main; Windows = $wins; Hung = $script:QhLastHung }
}

function Close-QhWindow {
    # Closes the Quick Heal UI like the user would: WM_CLOSE first, then the title-bar "x". Returns $true when gone.
    param([System.Diagnostics.Process]$Process, [int]$TimeoutSeconds = 10)
    $h = $Process.MainWindowHandle
    if (-not [QhNative]::IsWindow($h)) { return $true }
    [void][QhNative]::PostMessage($h, 0x0010, [IntPtr]::Zero, [IntPtr]::Zero)   # WM_CLOSE
    $end = (Get-Date).AddSeconds($TimeoutSeconds)
    while ((Get-Date) -lt $end) { if (-not [QhNative]::IsWindowVisible2($h)) { return $true }; Start-Sleep -Milliseconds 300 }
    # Fallback: click the "x" in the custom title bar (top-right).
    $png = Save-QhCapture -Handle $h
    if ($png) {
        $x = @(Read-QhText $png) | Where-Object { $_.Text -match '^[xX×]$' -and $_.Y -lt 50 } | Sort-Object X -Descending | Select-Object -First 1
        if ($x) {
            Send-QhClick -Handle $h -X $x.CX -Y $x.CY
            $end = (Get-Date).AddSeconds($TimeoutSeconds)
            while ((Get-Date) -lt $end) { if (-not [QhNative]::IsWindowVisible2($h)) { return $true }; Start-Sleep -Milliseconds 300 }
        }
    }
    return $false
}

function Find-QhText {
    # First OCR line matching a regex in any window (main first). MaxLength limits matches to short
    # button-like lines, so "No" does not match a sentence that happens to contain "no".
    param($Screen, [string]$Pattern, [int]$MaxLength = 200, [switch]$PopupOnly)
    $ordered = @($Screen.Windows | Sort-Object { if ($_.IsMain) { 1 } else { 0 } })   # popups first
    foreach ($w in $ordered) {
        if ($PopupOnly -and $w.IsMain) { continue }
        $hit = $w.Lines | Where-Object { $_.Text.Length -le $MaxLength -and $_.Text -match $Pattern } | Select-Object -First 1
        if ($hit) { return [pscustomobject]@{ Handle = $w.Handle; IsMain = $w.IsMain; Line = $hit; Png = $w.Png } }
    }
    return $null
}

function Send-QhClick {
    # Posted mouse click at window-image coordinates (converted to client coordinates).
    param([IntPtr]$Handle, [int]$X, [int]$Y)
    $r = New-Object QhNative+RECT; [void][QhNative]::GetWindowRect($Handle, [ref]$r)
    $pt = New-Object QhNative+POINT; [void][QhNative]::ClientToScreen($Handle, [ref]$pt)
    $cx = $X - ($pt.X - $r.L); $cy = $Y - ($pt.Y - $r.T)
    $lp = [IntPtr](($cy -shl 16) -bor ($cx -band 0xFFFF))
    [void][QhNative]::PostMessage($Handle, 0x0200, [IntPtr]::Zero, $lp)   # WM_MOUSEMOVE
    Start-Sleep -Milliseconds 80
    [void][QhNative]::PostMessage($Handle, 0x0201, [IntPtr]1, $lp)        # WM_LBUTTONDOWN
    Start-Sleep -Milliseconds 60
    [void][QhNative]::PostMessage($Handle, 0x0202, [IntPtr]::Zero, $lp)   # WM_LBUTTONUP
}

function Get-QhDarkCount {
    # Dark pixels in a (2*Radius+1)^2 square: 9x9 inside a checkbox = ~16 when ticked, 0 when empty.
    param([string]$Png, [int]$CX, [int]$CY, [int]$Radius = 4, [int]$Threshold = 140)
    $b = [Drawing.Bitmap]::FromFile($Png)
    try {
        $n = 0
        for ($x = $CX - $Radius; $x -le $CX + $Radius; $x++) { for ($y = $CY - $Radius; $y -le $CY + $Radius; $y++) {
            $c = $b.GetPixel($x, $y); if ((0.299 * $c.R + 0.587 * $c.G + 0.114 * $c.B) -lt $Threshold) { $n++ } } }
        return $n
    }
    finally { $b.Dispose() }
}

function Get-QhGreenCount {
    # Green pixels (completed-item tick) in a square.
    param([string]$Png, [int]$CX, [int]$CY, [int]$Radius = 8)
    $b = [Drawing.Bitmap]::FromFile($Png)
    try {
        $n = 0
        for ($x = $CX - $Radius; $x -le $CX + $Radius; $x++) { for ($y = $CY - $Radius; $y -le $CY + $Radius; $y++) {
            $c = $b.GetPixel($x, $y); if ($c.G -gt 120 -and $c.G -gt $c.R + 50 -and $c.G -gt $c.B + 30) { $n++ } } }
        return $n
    }
    finally { $b.Dispose() }
}

function Find-QhCheckbox {
    # Locates the checkbox left of an item title: the 19x19 square with the darkest border in the
    # band x 405..428 and from the title line down 45 px (multi-line items centre their box lower).
    param([string]$Png, $TitleLine)
    $b = [Drawing.Bitmap]::FromFile($Png)
    try {
        $best = $null; $bestScore = -1
        $dark = { param($x, $y) $c = $b.GetPixel($x, $y); (0.299 * $c.R + 0.587 * $c.G + 0.114 * $c.B) -lt 140 }
        $xMax = [Math]::Min(428, $TitleLine.X - 12)
        for ($cy = $TitleLine.CY - 5; $cy -le $TitleLine.CY + 45; $cy++) {
            for ($cx = $xMax - 23; $cx -le $xMax; $cx++) {
                $s = 0
                foreach ($d in -9, 9) { for ($k = -9; $k -le 9; $k++) { if (& $dark ($cx + $d) ($cy + $k)) { $s++ }; if (& $dark ($cx + $k) ($cy + $d)) { $s++ } } }
                if ($s -gt $bestScore) { $bestScore = $s; $best = @($cx, $cy) }
            }
        }
        [pscustomobject]@{ CX = $best[0]; CY = $best[1]; BorderScore = $bestScore }
    }
    finally { $b.Dispose() }
}

function Remove-QhCaptures { Get-ChildItem ([IO.Path]::GetTempPath()) -Filter ("qh-ui-{0}*.png" -f $PID) -ErrorAction SilentlyContinue | Remove-Item -Force -ErrorAction SilentlyContinue }
}

function Invoke-TempCleanupWorker {
# TempCleanup.ps1 - Temporary Files Cleanup worker (conservative).
#
# Policy
#   * Only folders from the configured Locations list, and only if the folder itself is named
#     "Temp" or "Tmp" (guards against a misconfigured path such as C:\ or C:\Windows).
#   * Only files whose last-write AND creation times are older than MinAgeHours (default 72).
#   * Never follows or deletes junctions/symbolic links (reparse points); never deletes the
#     location folder itself; skips read-only files.
#   * Files in use / access denied are skipped and counted, not treated as failures.
#   * Empty sub-folders are removed only if they were already older than MinAgeHours.
#   * DryRun = preview: nothing is deleted; the list of files that WOULD be deleted is written.
#   * Every deleted (or would-be-deleted) file is listed in TempCleanup-files.txt in -WorkDir.
#
# Settings (state\sessions\<id>\TempCleanup.settings.json, from config TaskSettings.TempCleanup):
#   Locations (array, env vars allowed)  MinAgeHours (1..8760)  RemoveEmptyFolders (bool)  DryRun (bool)
#
# Preview without the GUI (nothing is deleted):
#   powershell -File C:\Scripts\Automation\AutomatedMaintenance.ps1 -Worker TempCleanup -DryRun

function Get-CleanupSettings {
    $s = @{ Locations = @('%TEMP%', '%SystemRoot%\Temp'); MinAgeHours = 72.0; RemoveEmptyFolders = $true; DryRun = $false }
    if ($SettingsFile -and (Test-Path -LiteralPath $SettingsFile)) {
        $loaded = Get-Content -LiteralPath $SettingsFile -Raw | ConvertFrom-Json
        foreach ($p in $loaded.PSObject.Properties) {
            switch ($p.Name) {
                'Locations' { $s.Locations = @($p.Value | Where-Object { $_ } | ForEach-Object { [string]$_ }) }
                'MinAgeHours' {
                    $d = 0.0
                    if ([double]::TryParse([string]$p.Value, [ref]$d) -and $d -ge 1 -and $d -le 8760) { $s.MinAgeHours = $d }
                    else { Write-WorkerLog WARN "MinAgeHours '$($p.Value)' invalid (1..8760); using $($s.MinAgeHours)" }
                }
                'RemoveEmptyFolders' { $s.RemoveEmptyFolders = [bool]$p.Value }
                'DryRun' { $s.DryRun = [bool]$p.Value }
                default { Write-WorkerLog WARN "Unknown setting '$($p.Name)' ignored" }
            }
        }
    }
    if ($DryRun) { $s.DryRun = $true }
    return $s
}

function Test-ApprovedLocation {
    param([string]$Configured)
    $expanded = [Environment]::ExpandEnvironmentVariables($Configured)
    if ($expanded -match '%') { return @{ Ok = $false; Reason = "unresolved variable in '$Configured'" } }
    try { $full = [System.IO.Path]::GetFullPath($expanded) } catch { return @{ Ok = $false; Reason = "invalid path '$expanded'" } }
    $di = New-Object System.IO.DirectoryInfo $full
    if (-not $di.Exists) { return @{ Ok = $false; Reason = "'$full' does not exist" } }
    if ($null -eq $di.Parent) { return @{ Ok = $false; Reason = "'$full' is a drive root" } }
    if ($di.Attributes -band [System.IO.FileAttributes]::ReparsePoint) { return @{ Ok = $false; Reason = "'$full' is a junction/link" } }
    if ($di.Name -notin 'Temp', 'Tmp') { return @{ Ok = $false; Reason = "'$full' is not a folder named Temp or Tmp" } }
    return @{ Ok = $true; Path = $di.FullName.TrimEnd('\'); Dir = $di }
}

$script:Stats = @{ Files = 0; Bytes = [long]0; Dirs = 0; TooRecent = 0; InUse = 0; Denied = 0; ReadOnly = 0; Links = 0; Errors = 0; Seen = 0 }
$script:LastProgress = [DateTime]::MinValue
$script:ListWriter = $null

function Write-CleanupProgress {
    param([string]$Where, [switch]$Force)
    $now = [DateTime]::UtcNow
    if (-not $Force -and ($now - $script:LastProgress).TotalSeconds -lt 2) { return }
    $script:LastProgress = $now
    $verb = if ($script:Settings.DryRun) { 'would delete' } else { 'deleted' }
    Write-Status ("{0}: scanned {1}, {2} {3} files ({4:N1} MB)" -f $Where, $script:Stats.Seen, $verb, $script:Stats.Files, ($script:Stats.Bytes / 1MB)) -NoLog:(-not $Force)
}

function Add-ListEntry {
    param([string]$Action, [long]$Size, [string]$Path)
    if ($script:ListWriter) { $script:ListWriter.WriteLine("$Action`t$Size`t$Path") }
}

function Get-ItemAgeUtc {
    param([System.IO.FileSystemInfo]$Item)
    # Newest of creation and last-write: a file copied in recently keeps an old LastWriteTime.
    if ($Item.CreationTimeUtc -gt $Item.LastWriteTimeUtc) { $Item.CreationTimeUtc } else { $Item.LastWriteTimeUtc }
}

function Invoke-CleanDirectory {
    # Returns $true if anything is left in the directory afterwards.
    param([System.IO.DirectoryInfo]$Dir, [DateTime]$CutoffUtc, [string]$Where)
    try { $entries = @($Dir.EnumerateFileSystemInfos()) }
    catch {
        $script:Stats.Errors++
        Write-WorkerLog WARN "Cannot list '$($Dir.FullName)': $($_.Exception.Message)"
        return $true
    }
    $left = 0
    foreach ($e in $entries) {
        $script:Stats.Seen++
        if ($script:Stats.Seen % 200 -eq 0) { Assert-NotCancelled; Write-CleanupProgress -Where $Where }

        if ($e.Attributes -band [System.IO.FileAttributes]::ReparsePoint) { $script:Stats.Links++; $left++; continue }

        if ($e -is [System.IO.DirectoryInfo]) {
            $dirAge = Get-ItemAgeUtc $e          # captured before its contents change
            $childLeft = Invoke-CleanDirectory -Dir $e -CutoffUtc $CutoffUtc -Where $Where
            if (-not $childLeft -and $script:Settings.RemoveEmptyFolders -and $dirAge -lt $CutoffUtc) {
                if ($script:Settings.DryRun) { $script:Stats.Dirs++; Add-ListEntry 'WOULD-REMOVE-DIR' 0 $e.FullName; continue }
                try { $e.Delete($false); $script:Stats.Dirs++; Add-ListEntry 'REMOVED-DIR' 0 $e.FullName; continue }
                catch { $script:Stats.InUse++ }   # not empty after all / in use
            }
            $left++
            continue
        }

        if ((Get-ItemAgeUtc $e) -ge $CutoffUtc) { $script:Stats.TooRecent++; $left++; continue }
        if ($e.Attributes -band [System.IO.FileAttributes]::ReadOnly) { $script:Stats.ReadOnly++; $left++; continue }
        $size = [long]$e.Length
        if ($script:Settings.DryRun) {
            $script:Stats.Files++; $script:Stats.Bytes += $size; Add-ListEntry 'WOULD-DELETE' $size $e.FullName
            continue
        }
        try {
            $e.Delete()
            $script:Stats.Files++; $script:Stats.Bytes += $size; Add-ListEntry 'DELETED' $size $e.FullName
        }
        catch [System.UnauthorizedAccessException] { $script:Stats.Denied++; $left++ }
        catch [System.IO.IOException] { $script:Stats.InUse++; $left++ }
        catch { $script:Stats.Errors++; $left++; Write-WorkerLog WARN "Could not delete '$($e.FullName)': $($_.Exception.Message)" }
    }
    return ($left -gt 0)
}

Invoke-WorkerBody {
    $script:Settings = Get-CleanupSettings
    $cutoff = [DateTime]::UtcNow.AddHours(-$script:Settings.MinAgeHours)
    $modeText = if ($script:Settings.DryRun) { 'PREVIEW (DryRun) - nothing will be deleted' } else { 'deleting' }
    Write-Status ("{0}; files older than {1} h (before {2:yyyy-MM-dd HH:mm} local)" -f $modeText, $script:Settings.MinAgeHours, $cutoff.ToLocalTime())

    # Validate and de-duplicate locations (also drop locations nested inside another one).
    $approved = @()
    foreach ($loc in $script:Settings.Locations) {
        $v = Test-ApprovedLocation $loc
        if (-not $v.Ok) { Write-WorkerLog WARN "Location rejected: $($v.Reason)"; continue }
        if ($approved | Where-Object { $v.Path -ieq $_.Path -or $v.Path.StartsWith($_.Path + '\', [StringComparison]::OrdinalIgnoreCase) }) {
            Write-WorkerLog INFO "Location '$($v.Path)' already covered; skipped"
            continue
        }
        $approved += $v
    }
    if ($approved.Count -eq 0) { Write-Result Failed 'No approved cleanup location (each must exist and be a folder named Temp or Tmp)'; return }

    if ($WorkDir -and (Test-Path -LiteralPath $WorkDir)) {
        $listPath = Join-Path $WorkDir 'TempCleanup-files.txt'
        $script:ListWriter = New-Object System.IO.StreamWriter($listPath, $false, (New-Object System.Text.UTF8Encoding($false)))
        $script:ListWriter.WriteLine("# $modeText; cutoff $($cutoff.ToString('o')); columns: action, bytes, path")
    }
    try {
        foreach ($a in $approved) {
            Write-Status "Cleaning $($a.Path)"
            $before = @{} + $script:Stats
            [void](Invoke-CleanDirectory -Dir $a.Dir -CutoffUtc $cutoff -Where $a.Path)
            Write-CleanupProgress -Where $a.Path -Force
            Write-WorkerLog INFO ("{0}: files {1}, {2:N1} MB, folders {3}, too recent {4}, in use {5}, access denied {6}, read-only {7}, links skipped {8}, errors {9}" -f $a.Path,
                ($script:Stats.Files - $before.Files), (($script:Stats.Bytes - $before.Bytes) / 1MB), ($script:Stats.Dirs - $before.Dirs), ($script:Stats.TooRecent - $before.TooRecent),
                ($script:Stats.InUse - $before.InUse), ($script:Stats.Denied - $before.Denied), ($script:Stats.ReadOnly - $before.ReadOnly), ($script:Stats.Links - $before.Links), ($script:Stats.Errors - $before.Errors))
        }
    }
    finally { if ($script:ListWriter) { $script:ListWriter.Dispose() } }

    $s = $script:Stats
    $verb = if ($script:Settings.DryRun) { 'PREVIEW: would delete' } else { 'Deleted' }
    $detail = "{0} {1} files ({2:N1} MB) and {3} empty folders in {4} location(s); kept {5} recent, skipped {6} in use, {7} access denied, {8} read-only, {9} links" -f `
        $verb, $s.Files, ($s.Bytes / 1MB), $s.Dirs, $approved.Count, $s.TooRecent, $s.InUse, $s.Denied, $s.ReadOnly, $s.Links
    if ($s.Errors) { $detail += "; $($s.Errors) other errors (see log)" }
    Write-Result Succeeded $detail
}
}

function Invoke-DriveOptimizationWorker {
# DriveOptimization.ps1 - Drive Optimization worker.
#
# Covers every volume the "Optimize Drives" control panel lists with "show hidden drives":
# lettered volumes (C:, D:, E: ...) AND volumes without a drive letter (Recovery, EFI System
# Partition, ...), on fixed disks, with a file system Windows can optimize (NTFS, ReFS, FAT32, FAT).
#
# Operation: defrag.exe <volume> /O  - "perform the proper optimization for each media type",
# the same engine and policy as Optimize Drives: ReTrim on SSDs, defragmentation on HDDs.
# The media type of each volume's physical disk is detected and recorded so the log shows which
# operation was intended. Nothing is formatted, resized or re-partitioned.
#
# Per volume: success / not supported (skipped, not a failure) / failed. One volume failing does
# not stop the others. Cancellation stops the running defrag client and no further volumes start.
#
# Settings (config TaskSettings.DriveOptimization):
#   IncludeHiddenVolumes (bool, default true)   volumes without a drive letter
#   ExcludeVolumes (array)                       e.g. ["E:", "\\?\Volume{...}\"]
#   OnlyVolumes (array)                          if set, only these volumes
#   DryRun (bool)                                list the plan, run nothing
#   DefragPath (string)                          defrag executable (default %SystemRoot%\System32\defrag.exe; tests use a mock)
#
# Preview without the GUI (no changes; run elevated to see hidden system volumes):
#   powershell -File C:\Scripts\Automation\AutomatedMaintenance.ps1 -Worker DriveOptimization -DryRun

$SupportedFileSystems = @('NTFS', 'ReFS', 'FAT32', 'FAT')
$NotSupportedCodes = @('0x8900002A', '0x89000020', '0x89000021')   # hardware / volume / file system does not support the operation

function Get-OptimizeSettings {
    $s = @{ IncludeHiddenVolumes = $true; ExcludeVolumes = @(); OnlyVolumes = @(); DryRun = $false
            DefragPath = (Join-Path $env:SystemRoot 'System32\defrag.exe') }
    if ($SettingsFile -and (Test-Path -LiteralPath $SettingsFile)) {
        $loaded = Get-Content -LiteralPath $SettingsFile -Raw | ConvertFrom-Json
        foreach ($p in $loaded.PSObject.Properties) {
            switch ($p.Name) {
                'IncludeHiddenVolumes' { $s.IncludeHiddenVolumes = [bool]$p.Value }
                'ExcludeVolumes' { $s.ExcludeVolumes = @($p.Value | Where-Object { $_ } | ForEach-Object { [string]$_ }) }
                'OnlyVolumes' { $s.OnlyVolumes = @($p.Value | Where-Object { $_ } | ForEach-Object { [string]$_ }) }
                'DryRun' { $s.DryRun = [bool]$p.Value }
                'DefragPath' { $s.DefragPath = [Environment]::ExpandEnvironmentVariables([string]$p.Value) }
                default { Write-WorkerLog WARN "Unknown setting '$($p.Name)' ignored" }
            }
        }
    }
    if ($DryRun) { $s.DryRun = $true }
    return $s
}

function ConvertTo-VolumeKey {
    # "e", "E:", "E:\" -> "E:"
    param([string]$Text)
    $t = $Text.Trim()
    if ($t -match '^([A-Za-z]):?\\?$') { return ($Matches[1].ToUpper() + ':') }
    # Volume GUID paths: match on the GUID alone, so "\\?\Volume{g}\", "Volume{g}" or a path with
    # mis-escaped backslashes from config.json all identify the same volume.
    if ($t -match 'Volume\{([0-9a-fA-F-]{36})\}') { return ('volume{' + $Matches[1].ToLower() + '}') }
    return $t.ToLower()
}

function Get-OptimizableVolumes {
    $partitions = @(Get-Partition -ErrorAction SilentlyContinue)
    $disks = @{}
    foreach ($pd in @(Get-PhysicalDisk -ErrorAction SilentlyContinue)) { $disks[[string]$pd.DeviceId] = $pd }

    foreach ($v in @(Get-Volume -ErrorAction Stop)) {
        $letter = if ($v.DriveLetter) { "$($v.DriveLetter):" } else { $null }
        $label = if ($letter) { $letter } else { 'hidden volume' }
        $item = [ordered]@{
            Target = $(if ($letter) { $letter } else { $v.Path }); Letter = $letter; Path = $v.Path
            Label = $v.FileSystemLabel; FileSystem = $v.FileSystem; SizeGB = [math]::Round($v.Size / 1GB, 2)
            Disk = $null; DiskName = 'unknown disk'; Media = 'Unspecified'; Operation = ''; Include = $true; Reason = ''
        }
        $part = $partitions | Where-Object { $_.AccessPaths -contains $v.Path } | Select-Object -First 1
        if ($part) {
            $item.Disk = $part.DiskNumber
            $pd = $disks[[string]$part.DiskNumber]
            if ($pd) { $item.DiskName = $pd.FriendlyName; $item.Media = [string]$pd.MediaType }
            if (-not $letter) { $item.Label = if ($v.FileSystemLabel) { $v.FileSystemLabel } else { [string]$part.Type } }
        }
        $item.Operation = switch ($item.Media) { 'SSD' { 'ReTrim (SSD)' } 'HDD' { 'Defragment (HDD)' } default { 'Windows default for this media' } }

        if ($v.DriveType -ne 'Fixed') { $item.Include = $false; $item.Reason = "drive type $($v.DriveType)" }
        elseif (-not $v.FileSystem) { $item.Include = $false; $item.Reason = 'no file system (or not visible without admin rights)' }
        elseif ($v.FileSystem -notin $SupportedFileSystems) { $item.Include = $false; $item.Reason = "file system $($v.FileSystem) cannot be optimized" }
        elseif ($v.OperationalStatus -ne 'OK') { $item.Include = $false; $item.Reason = "status $($v.OperationalStatus)" }
        elseif (-not $letter -and -not $script:Settings.IncludeHiddenVolumes) { $item.Include = $false; $item.Reason = 'hidden volumes excluded by setting' }

        $keys = @((ConvertTo-VolumeKey $v.Path)) + $(if ($letter) { @($letter) } else { @() })
        if ($item.Include -and @($script:Settings.ExcludeVolumes | Where-Object { (ConvertTo-VolumeKey $_) -in $keys }).Count) { $item.Include = $false; $item.Reason = 'excluded by setting' }
        if ($item.Include -and $script:Settings.OnlyVolumes.Count -and -not @($script:Settings.OnlyVolumes | Where-Object { (ConvertTo-VolumeKey $_) -in $keys }).Count) { $item.Include = $false; $item.Reason = 'not in OnlyVolumes' }
        [pscustomobject]$item
    }
}

function Stop-OwnedTree {
    # Stop a process we started, children first.
    param([int]$ProcessId)
    $all = @(Get-CimInstance Win32_Process -Property ProcessId, ParentProcessId -ErrorAction SilentlyContinue)
    $kids = @($all | Where-Object { $_.ParentProcessId -eq $ProcessId -and $_.ProcessId -ne $ProcessId })
    foreach ($k in $kids) { Stop-OwnedTree -ProcessId $k.ProcessId }
    try { Stop-Process -Id $ProcessId -Force -ErrorAction Stop } catch { $null = $_ }   # already exited
}

function Invoke-VolumeOptimization {
    param($Vol, [int]$Index, [int]$Count)
    $name = if ($Vol.Letter) { $Vol.Letter } else { "$($Vol.Label) ($($Vol.Path))" }
    $outFile = if ($WorkDir) { Join-Path $WorkDir ("defrag-{0}.txt" -f ($Vol.Target -replace '[^\w]', '_')) } else { [IO.Path]::GetTempFileName() }
    Write-Status ("[{0}/{1}] {2}: {3} on {4} ({5}, {6} GB)" -f $Index, $Count, $name, $Vol.Operation, $Vol.DiskName, $Vol.FileSystem, $Vol.SizeGB)

    # Targets ("C:" or "\\?\Volume{guid}\") never contain spaces; quoting would turn the trailing \" into an escaped quote.
    $proc = Start-Process -FilePath $script:Settings.DefragPath -ArgumentList @($Vol.Target, '/O', '/U', '/V') `
        -RedirectStandardOutput $outFile -NoNewWindow -PassThru
    $null = $proc.Handle   # PS 5.1: without touching Handle now, ExitCode is $null after exit
    $started = Get-Date
    $lastShown = ''
    while (-not $proc.HasExited) {
            if (Test-CancelRequested) {
                Write-WorkerLog WARN "Cancellation requested; stopping defrag pid $($proc.Id) for $name"
                Stop-OwnedTree -ProcessId $proc.Id
                throw (New-Object System.OperationCanceledException 'Cancellation requested')
            }
            $line = ''
            try {
                $tail = [IO.File]::ReadAllText($outFile) -split "[\r\n]+" | Where-Object { $_ -match '\d+%' } | Select-Object -Last 1
                if ($tail) { $line = $tail.Trim() }
            }
            catch { $null = $_ }   # file still being written
            $elapsed = (Get-Date) - $started
            $msg = "{0}: {1} (elapsed {2:mm\:ss})" -f $name, $(if ($line) { $line } else { 'working...' }), $elapsed
            if ($msg -ne $lastShown) {
                $pct = $null
                if ($line -match '(\d+)%') { $pct = [double]$Matches[1] }
                Write-Status $msg -Percent $pct -NoLog
                $lastShown = $msg
            }
            Start-Sleep -Milliseconds 500
    }
    $proc.WaitForExit()

    $code = $proc.ExitCode
    if ($null -eq $code) { $code = -1; Write-WorkerLog WARN "$($Vol.Target): exit code unavailable; treating as failure" }
    $text = try { [IO.File]::ReadAllText($outFile) } catch { '' }
    if (-not $WorkDir) { Remove-Item -LiteralPath $outFile -ErrorAction SilentlyContinue }
    $codeHex = '0x{0:X8}' -f $code
    $outcome = if ($code -eq 0) { 'Optimized' }
               elseif ($codeHex -in $NotSupportedCodes -or $text -match 'not supported') { 'NotSupported' }
               else { 'Failed' }
    $lastLines = (($text -split "[\r\n]+" | Where-Object { $_.Trim() -and $_ -notmatch '\d+%' }) | Select-Object -Last 2) -join ' | '
    $level = switch ($outcome) { 'Failed' { 'ERROR' } 'NotSupported' { 'WARN' } default { 'INFO' } }
    Write-WorkerLog $level ("{0}: {1}, exit {2} ({3}), {4:N0} s. {5}" -f $name, $outcome, $code, $codeHex, ((Get-Date) - $started).TotalSeconds, $lastLines)
    return [pscustomobject]@{ Name = $name; Outcome = $outcome; Code = $codeHex; Detail = $lastLines }
}

Invoke-WorkerBody {
    $script:Settings = Get-OptimizeSettings
    if (-not (Test-Path -LiteralPath $script:Settings.DefragPath -PathType Leaf)) {
        Write-Result Failed "Optimizer not found: $($script:Settings.DefragPath)"; return
    }
    $isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
    if (-not $isAdmin) { Write-WorkerLog WARN 'Not elevated: hidden system volumes may be missing and optimization will be refused' }

    $all = @(Get-OptimizableVolumes)
    $selected = @($all | Where-Object Include | Sort-Object @{ e = { if ($_.Letter) { 0 } else { 1 } } }, Target)
    foreach ($v in $all) {
        $n = if ($v.Letter) { $v.Letter } else { "$($v.Label) $($v.Path)" }
        if ($v.Include) { Write-WorkerLog INFO ("PLAN {0}: {1}, {2}, {3} GB on disk {4} {5} ({6})" -f $n, $v.Operation, $v.FileSystem, $v.SizeGB, $v.Disk, $v.DiskName, $v.Media) }
        else { Write-WorkerLog INFO ("SKIP {0}: {1}" -f $n, $v.Reason) }
    }
    if ($selected.Count -eq 0) { Write-Result Failed 'No volumes eligible for optimization (see log)'; return }

    if ($script:Settings.DryRun) {
        $plan = ($selected | ForEach-Object { if ($_.Letter) { "$($_.Letter) $($_.Operation)" } else { "$($_.Label) $($_.Operation)" } }) -join '; '
        Write-Result Succeeded "PREVIEW: would optimize $($selected.Count) volume(s): $plan"
        return
    }
    $realDefrag = [IO.Path]::GetFullPath($script:Settings.DefragPath) -ieq [IO.Path]::GetFullPath((Join-Path $env:SystemRoot 'System32\defrag.exe'))
    if (-not $isAdmin -and $realDefrag) { Write-Result Failed 'Administrator rights are required to optimize volumes'; return }

    $results = @()
    $i = 0
    foreach ($v in $selected) {
        $i++
        Assert-NotCancelled
        $results += Invoke-VolumeOptimization -Vol $v -Index $i -Count $selected.Count
    }

    $ok = @($results | Where-Object Outcome -eq 'Optimized')
    $ns = @($results | Where-Object Outcome -eq 'NotSupported')
    $bad = @($results | Where-Object Outcome -eq 'Failed')
    $detail = "Optimized $($ok.Count) of $($results.Count) volume(s)"
    if ($ns.Count) { $detail += "; not supported: $(($ns.Name) -join ', ')" }
    if ($bad.Count) { $detail += "; FAILED: $(($bad | ForEach-Object { "$($_.Name) ($($_.Code))" }) -join ', ')" }
    if ($bad.Count) { Write-Result Failed $detail } else { Write-Result Succeeded $detail }
}
}

function Invoke-StoreUpdateWorker {
# StoreUpdate.ps1 - Microsoft Store Updates worker.
#
# Mechanism: winget (App Installer) with the "msstore" source:
#   winget upgrade --all --source msstore --silent --accept-source-agreements
#                  --accept-package-agreements --disable-interactivity
# Limitations (reported, not hidden):
#   * Only Store apps that winget can match to an msstore id are updated. Built-in inbox apps are
#     normally updated by the Microsoft Store's own automatic updates, which this does not replace.
#   * If winget / App Installer is missing or the msstore source is unavailable, the task reports
#     "Skipped" with the reason instead of pretending to succeed.
#   * Cancelling while listing stops winget at once. Cancelling during an app install lets THAT app finish
#     (an install killed half-way can leave the app broken), then stops before the next one.
#
# Settings (config TaskSettings.StoreUpdate):
#   DryRun (bool)          list available updates only
#   WingetPath (string)    default: %LOCALAPPDATA%\Microsoft\WindowsApps\winget.exe (tests use a mock)
#   ExcludeIds (array)     msstore ids to skip, e.g. ["XP89DCGQ3K6VLD"]
#
# Preview without the GUI (installs nothing):
#   powershell -File C:\Scripts\Automation\AutomatedMaintenance.ps1 -Worker StoreUpdate -DryRun

# winget HRESULTs (APPINSTALLER_CLI_ERROR_*), as signed 32-bit exit codes
$NoApplicableUpdate = @(-1978335189, -1978335212)   # 0x8A15002B update not applicable, 0x8A150014 no packages found
$Retryable = @{
    -1978335217 = 'source data could not be opened (0x8A15000F)'
    -1978335221 = 'source failed to update (0x8A15000B)'
    -2147012889 = 'network name not resolved (0x80072EE7)'
    -2147012867 = 'cannot connect to server (0x80072EFD)'
    -2147012894 = 'network operation timed out (0x80072EE2)'
}

function Get-StoreSettings {
    $s = @{ DryRun = $false; WingetPath = ''; ExcludeIds = @() }
    if ($SettingsFile -and (Test-Path -LiteralPath $SettingsFile)) {
        $loaded = Get-Content -LiteralPath $SettingsFile -Raw | ConvertFrom-Json
        foreach ($p in $loaded.PSObject.Properties) {
            switch ($p.Name) {
                'DryRun' { $s.DryRun = [bool]$p.Value }
                'WingetPath' { $s.WingetPath = [Environment]::ExpandEnvironmentVariables([string]$p.Value) }
                'ExcludeIds' { $s.ExcludeIds = @($p.Value | Where-Object { $_ } | ForEach-Object { [string]$_ }) }
                default { Write-WorkerLog WARN "Unknown setting '$($p.Name)' ignored" }
            }
        }
    }
    if ($DryRun) { $s.DryRun = $true }
    return $s
}

function Resolve-Winget {
    param([string]$Configured)
    if ($Configured) {
        # An explicit path is used as-is: never silently substitute a different winget.
        if (Test-Path -LiteralPath $Configured) { return $Configured }
        Write-WorkerLog WARN "Configured WingetPath '$Configured' does not exist"
        return $null
    }
    $default = Join-Path $env:LOCALAPPDATA 'Microsoft\WindowsApps\winget.exe'
    if (Test-Path -LiteralPath $default) { return $default }
    $cmd = Get-Command winget.exe -ErrorAction SilentlyContinue
    if ($cmd) { return $cmd.Source }
    return $null
}

function Invoke-Winget {
    # Runs winget with output captured to a file; reports progress; honours cancellation.
    # -FinishOnCancel: a cancel request does not kill winget (an app install interrupted half-way can be
    # left broken); the current command finishes and the worker stops afterwards.
    param([string]$Exe, [string[]]$Arguments, [string]$Label, [switch]$FinishOnCancel)
    $out = if ($WorkDir) { Join-Path $WorkDir ("winget-{0}.txt" -f $Label) } else { [IO.Path]::GetTempFileName() }
    Write-WorkerLog INFO ("winget {0}" -f ($Arguments -join ' '))
    $proc = Start-Process -FilePath $Exe -ArgumentList $Arguments -RedirectStandardOutput $out -NoNewWindow -PassThru
    $null = $proc.Handle   # PS 5.1: keep ExitCode available
    $started = Get-Date; $last = ''; $deferred = $false
    while (-not $proc.HasExited) {
        if ($FinishOnCancel -and -not $deferred -and (Test-CancelRequested)) {
            $deferred = $true
            Write-WorkerLog WARN 'Cancellation requested: letting the current app finish installing, then stopping'
        }
        if (-not $FinishOnCancel -and (Test-CancelRequested)) {
            Write-WorkerLog WARN "Cancellation requested; stopping winget pid $($proc.Id)"
            Get-CimInstance Win32_Process -Filter "ParentProcessId=$($proc.Id)" -ErrorAction SilentlyContinue | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
            Stop-Process -Id $proc.Id -Force -ErrorAction SilentlyContinue
            throw (New-Object System.OperationCanceledException 'Cancellation requested')
        }
        $line = ''
        try {
            $line = ([IO.File]::ReadAllText($out) -split "[\r\n]+" | ForEach-Object { ($_ -replace '[^\x20-\x7E]', '').Trim() } |
                Where-Object { $_ -and $_ -notmatch '^[-\\|/]$' -and $_ -notmatch '^-+$' } | Select-Object -Last 1)
        }
        catch { $null = $_ }   # file busy
        $msg = '{0}{1} (elapsed {2:mm\:ss})' -f $(if ($deferred) { '[stopping after this app] ' } else { '' }), $(if ($line) { $line } else { 'working...' }), ((Get-Date) - $started)
        if ($msg -ne $last) { Write-Status $msg -NoLog; $last = $msg }
        Start-Sleep -Milliseconds 500
    }
    $proc.WaitForExit()
    $code = $proc.ExitCode
    $text = try { [IO.File]::ReadAllText($out) } catch { '' }
    if (-not $WorkDir) { Remove-Item -LiteralPath $out -ErrorAction SilentlyContinue }
    $clean = ($text -split "[\r\n]+" | ForEach-Object { ($_ -replace '[^\x20-\x7E]', '').TrimEnd() } | Where-Object { $_.Trim() })
    return [pscustomobject]@{ Code = $code; Hex = ('0x{0:X8}' -f $code); Lines = @($clean) }
}

function ConvertFrom-WingetTable {
    # Parses the "Name Id Version Available Source" table using the header's column positions.
    param([string[]]$Lines)
    $hi = -1
    for ($i = 0; $i -lt $Lines.Count; $i++) { if ($Lines[$i] -match '^Name\s+Id\s+Version') { $hi = $i; break } }
    if ($hi -lt 0) { return @() }
    $h = $Lines[$hi]
    $cols = @('Id', 'Version', 'Available') | ForEach-Object { $h.IndexOf($_) }
    $rows = @()
    for ($i = $hi + 1; $i -lt $Lines.Count; $i++) {
        $l = $Lines[$i]
        if ($l -match '^-+$') { continue }
        if ($l -match 'upgrades? available|package\(s\) have|^\d+ package') { break }
        if ($l.Length -le $cols[1]) { continue }
        $rows += [pscustomobject]@{
            Name = $l.Substring(0, $cols[0]).Trim()
            Id = $l.Substring($cols[0], $cols[1] - $cols[0]).Trim()
            Version = $l.Substring($cols[1], [Math]::Min($cols[2], $l.Length) - $cols[1]).Trim()
            Available = $(if ($l.Length -gt $cols[2]) { ($l.Substring($cols[2]).Trim() -split '\s+')[0] } else { '' })
        }
    }
    return $rows
}

Invoke-WorkerBody {
    $s = Get-StoreSettings
    $winget = Resolve-Winget $s.WingetPath
    if (-not $winget) { Write-Result Skipped 'winget (App Installer) is not available (or WingetPath is wrong); Store apps were not checked'; return }
    $common = @('--source', 'msstore', '--accept-source-agreements', '--disable-interactivity')

    Write-Status 'Checking the Microsoft Store for app updates'
    $list = Invoke-Winget -Exe $winget -Arguments (@('upgrade') + $common) -Label 'list'
    if ($Retryable.ContainsKey($list.Code)) { Write-Result Failed "Store source unavailable: $($Retryable[$list.Code])" -Retryable; return }
    $pending = @(ConvertFrom-WingetTable $list.Lines)
    if ($list.Code -ne 0 -and $list.Code -notin $NoApplicableUpdate -and $pending.Count -eq 0) {
        Write-Result Failed ("winget could not list Store updates (exit {0}): {1}" -f $list.Hex, (($list.Lines | Select-Object -Last 2) -join ' | ')); return
    }
    $excluded = @($pending | Where-Object { $_.Id -in $s.ExcludeIds })
    $todo = @($pending | Where-Object { $_.Id -notin $s.ExcludeIds })
    foreach ($p in $pending) { Write-WorkerLog INFO ("{0}: {1} ({2}) {3} -> {4}" -f $(if ($p.Id -in $s.ExcludeIds) { 'EXCLUDED' } else { 'UPDATE' }), $p.Name, $p.Id, $p.Version, $p.Available) }
    if ($todo.Count -eq 0) {
        Write-Result Succeeded ("No Store app updates available{0}" -f $(if ($excluded.Count) { " ($($excluded.Count) excluded)" } else { '' })); return
    }
    $names = ($todo | ForEach-Object { "$($_.Name) $($_.Version)->$($_.Available)" }) -join '; '
    if ($s.DryRun) { Write-Result Succeeded "PREVIEW: $($todo.Count) update(s) available: $names"; return }

    $ok = @(); $bad = @()
    $i = 0
    foreach ($p in $todo) {
        $i++
        Assert-NotCancelled
        Write-Status ("[{0}/{1}] Updating {2} ({3} -> {4})" -f $i, $todo.Count, $p.Name, $p.Version, $p.Available)
        $r = Invoke-Winget -Exe $winget -Arguments (@('upgrade', '--id', $p.Id, '--exact', '--silent', '--accept-package-agreements') + $common) -Label ("install-{0}" -f ($p.Id -replace '[^\w]', '_')) -FinishOnCancel
        $tail = (($r.Lines | Where-Object { $_ -match 'install|fail|error|success' }) | Select-Object -Last 2) -join ' | '
        if ($r.Code -eq 0) { $ok += $p.Name; Write-WorkerLog INFO "$($p.Name): updated. $tail" }
        elseif ($r.Code -in $NoApplicableUpdate) { $ok += $p.Name; Write-WorkerLog INFO "$($p.Name): already up to date ($($r.Hex))" }
        else { $bad += "$($p.Name) ($($r.Hex))"; Write-WorkerLog ERROR "$($p.Name): update failed, exit $($r.Hex). $tail" }
        if (Test-CancelRequested) {
            Write-WorkerLog WARN ("Stopped after {0}; {1} app(s) not updated" -f $p.Name, ($todo.Count - $i))
            Write-Result Cancelled ("Cancelled after {0} of {1} app(s); updated: {2}" -f $i, $todo.Count, $(if ($ok.Count) { $ok -join ', ' } else { 'none' }))
            return
        }
    }
    $detail = "Updated $($ok.Count) of $($todo.Count) Store app(s)"
    if ($ok.Count) { $detail += ": $($ok -join ', ')" }
    if ($bad.Count) { $detail += "; FAILED: $($bad -join ', ')" }
    if ($excluded.Count) { $detail += "; $($excluded.Count) excluded" }
    if ($bad.Count) { Write-Result Failed $detail } else { Write-Result Succeeded $detail }
}
}

function Get-WuEngineScript {
    # Returned as a scriptblock; its source text runs in a background STA runspace.
    {
# WindowsUpdateEngine.ps1 - runs INSIDE a background runspace started by WindowsUpdate.ps1.
#
# Uses the built-in Windows Update Agent API (Microsoft.Update.Session). The WUA calls are
# synchronous and can take minutes, which is why they run here, off the worker's main thread.
#
# Contract (variables provided by the caller):
#   $sync  synchronized hashtable
#          in : Cancel (bool)  -> checked between updates; the current download/install is never interrupted
#          out: Stage ('search'|'download'|'install'|'idle'; only 'install' must never be abandoned),
#               Installed (ArrayList of titles installed so far), Phase (string), Log (ConcurrentQueue[string] of "LEVEL|message"),
#               Result = @{ Kind = 'Preview'|'None'|'Done'; Items = @(...); RebootRequired; Cancelled }
#               Error  = @{ HResult; Message; Stage }
#   $cfg   @{ DryRun; IncludeDrivers; IncludeOptional; ExcludeKBs = @() }
#
# Item: @{ Title; KB; SizeMB; Outcome = 'Installed'|'Failed'|'NotStarted'; ResultCode; HResult }

function Add-EngineLog([string]$Level, [string]$Message) { $sync.Log.Enqueue("$Level|$Message") }

# WUA OperationResultCode
$rcText = @{ 0 = 'NotStarted'; 1 = 'InProgress'; 2 = 'Succeeded'; 3 = 'SucceededWithErrors'; 4 = 'Failed'; 5 = 'Aborted' }

try {
    $sync.Stage = 'search'
    $sync.Phase = 'Checking for Windows updates (this can take several minutes)'
    $session = New-Object -ComObject Microsoft.Update.Session
    $session.ClientApplicationID = 'Automated Maintenance Script'
    $searcher = $session.CreateUpdateSearcher()
    $criteria = 'IsInstalled=0 and IsHidden=0'
    if (-not $cfg.IncludeDrivers) { $criteria += " and Type='Software'" }
    Add-EngineLog INFO "Search criteria: $criteria"
    $found = $searcher.Search($criteria)
}
catch {
    $sync.Error = @{ HResult = $_.Exception.HResult; Message = $_.Exception.Message; Stage = 'search' }
    return
}

$selected = @()
foreach ($u in $found.Updates) {
    $kbs = @($u.KBArticleIDs | ForEach-Object { "KB$_" })
    $kb = if ($kbs.Count) { $kbs -join ',' } else { '' }
    $sizeMB = [math]::Round($u.MaxDownloadSize / 1MB, 1)
    if ($u.BrowseOnly -and -not $cfg.IncludeOptional) { Add-EngineLog INFO "SKIP (optional update): $($u.Title)"; continue }
    if ($u.InstallationBehavior.CanRequestUserInput) { Add-EngineLog WARN "SKIP (needs user input; install it from Settings > Windows Update): $($u.Title)"; continue }
    if (@($kbs | Where-Object { $_ -in $cfg.ExcludeKBs }).Count) { Add-EngineLog INFO "SKIP (excluded by settings): $($u.Title)"; continue }
    Add-EngineLog INFO ("FOUND: {0} (max download {1} MB)" -f $u.Title, $sizeMB)
    $selected += [pscustomobject]@{ Update = $u; Title = $u.Title; KB = $kb; SizeMB = $sizeMB }
}

$items = @($selected | ForEach-Object { @{ Title = $_.Title; KB = $_.KB; SizeMB = $_.SizeMB; Outcome = 'NotStarted'; ResultCode = $null; HResult = $null } })
if ($selected.Count -eq 0) { $sync.Result = @{ Kind = 'None'; Items = @(); RebootRequired = $false; Cancelled = $false }; return }
if ($cfg.DryRun) { $sync.Result = @{ Kind = 'Preview'; Items = $items; RebootRequired = $false; Cancelled = $false }; return }

$reboot = $false
$cancelled = $false
for ($i = 0; $i -lt $selected.Count; $i++) {
    if ($sync.Cancel) { $cancelled = $true; Add-EngineLog WARN "Cancellation requested: not starting the remaining $($selected.Count - $i) update(s)"; break }
    $s = $selected[$i]; $u = $s.Update; $item = $items[$i]
    $tag = "[{0}/{1}]" -f ($i + 1), $selected.Count
    try {
        if (-not $u.EulaAccepted) { $u.AcceptEula(); Add-EngineLog INFO "Accepted licence terms: $($s.Title)" }
        $coll = New-Object -ComObject Microsoft.Update.UpdateColl
        [void]$coll.Add($u)
        if (-not $u.IsDownloaded) {
            $sync.Stage = 'download'
            $sync.Phase = "$tag Downloading $($s.Title)"
            $dl = $session.CreateUpdateDownloader(); $dl.Updates = $coll
            $dr = $dl.Download()
            if ($dr.ResultCode -notin 2, 3) {
                $item.Outcome = 'Failed'; $item.ResultCode = $rcText[[int]$dr.ResultCode]; $item.HResult = $dr.HResult
                Add-EngineLog ERROR ("{0} download failed: {1} (0x{2:X8})" -f $s.Title, $item.ResultCode, $dr.HResult)
                continue
            }
        }
        if ($sync.Cancel) { $cancelled = $true; $sync.Stage = 'idle'; Add-EngineLog WARN "Cancellation requested: not installing $($s.Title)"; break }
        $sync.Stage = 'install'
        $sync.Phase = "$tag Installing $($s.Title)"
        $inst = $session.CreateUpdateInstaller(); $inst.Updates = $coll
        try { $inst.ForceQuiet = $true } catch { Add-EngineLog INFO 'ForceQuiet not available' }
        $inst.AllowSourcePrompts = $false
        $ir = $inst.Install()
        $sync.Stage = 'idle'
        $ur = $ir.GetUpdateResult(0)
        $item.ResultCode = $rcText[[int]$ur.ResultCode]; $item.HResult = $ur.HResult
        if ($ur.ResultCode -in 2, 3) {
            $item.Outcome = 'Installed'
            [void]$sync.Installed.Add($(if ($s.KB) { $s.KB } else { $s.Title }))
            if ($ur.RebootRequired -or $ir.RebootRequired) { $reboot = $true }
            Add-EngineLog INFO ("{0} installed ({1}){2}" -f $s.Title, $item.ResultCode, $(if ($ur.RebootRequired) { '; restart required' } else { '' }))
        }
        else {
            $item.Outcome = 'Failed'
            Add-EngineLog ERROR ("{0} install failed: {1} (0x{2:X8})" -f $s.Title, $item.ResultCode, $ur.HResult)
        }
    }
    catch {
        $item.Outcome = 'Failed'; $item.HResult = $_.Exception.HResult
        $sync.Stage = 'idle'
        Add-EngineLog ERROR ("{0}: {1} (0x{2:X8})" -f $s.Title, $_.Exception.Message, $_.Exception.HResult)
    }
}
$sync.Stage = 'idle'
try { if ((New-Object -ComObject Microsoft.Update.SystemInfo).RebootRequired) { $reboot = $true } } catch { Add-EngineLog INFO 'Could not query pending-restart state' }
$sync.Result = @{ Kind = 'Done'; Items = $items; RebootRequired = $reboot; Cancelled = $cancelled }
    }
}

function Invoke-WindowsUpdateWorker {
# WindowsUpdate.ps1 - Windows Updates worker.
#
# Mechanism: Windows Update Agent API (Microsoft.Update.Session), built into Windows; no extra
# module needed. The engine (Get-WuEngineScript) runs in a background runspace so this
# worker keeps reporting progress and reacting to cancellation while WUA calls block.
#
# Behaviour
#   * Software updates only by default (drivers and optional "browse-only" updates are opt-in).
#   * Updates that need user input are skipped and named, licence terms are accepted.
#   * One update at a time. A cancel (Cancel Task / Stop / Ctrl+C in the tab) stops IMMEDIATELY while
#     searching or downloading (nothing is being changed). While an update is INSTALLING it waits for
#     that update to finish, then stops (the runner allows 15 minutes before force-stopping).
#   * Never restarts the PC. "Restart required" is reported; Run & Restart in the GUI handles it.
#   * Network / service-busy errors are marked retryable (the runner retries once).
#
# Settings (config TaskSettings.WindowsUpdate):
#   DryRun (bool)  IncludeDrivers (bool)  IncludeOptional (bool)  ExcludeKBs (array, e.g. ["KB5034441"])
#   EngineScript   test hook: path of an alternative engine file (tests use tests\MockWuEngine.ps1)
#
# Preview without the GUI (searches only, installs nothing; run elevated):
#   powershell -File C:\Scripts\Automation\AutomatedMaintenance.ps1 -Worker WindowsUpdate -DryRun

$RetryableHResults = @{
    0x8024402C = 'proxy/host name could not be resolved'
    0x80072EE7 = 'server name could not be resolved'
    0x80072EFD = 'cannot connect to the update server'
    0x80072EE2 = 'connection timed out'
    0x8024401C = 'update server request timed out'
    0x80244022 = 'update service unavailable (HTTP 503)'
    0x8024001E = 'Windows Update service is shutting down / busy'
    0x80240438 = 'no route to the update service'
}
# Hex literals such as 0x8024402C are NEGATIVE Int32 in PowerShell; normalise every HRESULT the same way.
function Get-HResultKey([int64]$h) { if ($h -gt [int]::MaxValue) { $h -= 4294967296 }; [int]$h }

function Get-WuSettings {
    $s = @{ DryRun = $false; IncludeDrivers = $false; IncludeOptional = $false; ExcludeKBs = @(); EngineScript = '' }
    if ($SettingsFile -and (Test-Path -LiteralPath $SettingsFile)) {
        $loaded = Get-Content -LiteralPath $SettingsFile -Raw | ConvertFrom-Json
        foreach ($p in $loaded.PSObject.Properties) {
            switch ($p.Name) {
                'DryRun' { $s.DryRun = [bool]$p.Value }
                'IncludeDrivers' { $s.IncludeDrivers = [bool]$p.Value }
                'IncludeOptional' { $s.IncludeOptional = [bool]$p.Value }
                'ExcludeKBs' { $s.ExcludeKBs = @($p.Value | Where-Object { $_ } | ForEach-Object { ([string]$_).ToUpper() -replace '^(\d)', 'KB$1' }) }
                'EngineScript' { if ($p.Value) { $s.EngineScript = [Environment]::ExpandEnvironmentVariables([string]$p.Value) } }
                default { Write-WorkerLog WARN "Unknown setting '$($p.Name)' ignored" }
            }
        }
    }
    if ($DryRun) { $s.DryRun = $true }
    return $s
}

# Ctrl+C in a Visible tab = graceful "stop after the current update" (never kill an install).
$script:KeysEnabled = $false
if ($Mode -eq 'Visible') { try { [Console]::TreatControlCAsInput = $true; $script:KeysEnabled = $true } catch { $script:KeysEnabled = $false } }
function Test-CtrlC {
    if (-not $script:KeysEnabled) { return $false }
    try { while ([Console]::KeyAvailable) { $k = [Console]::ReadKey($true); if ($k.Key -eq 'C' -and ($k.Modifiers -band [ConsoleModifiers]::Control)) { return $true } } }
    catch { $script:KeysEnabled = $false }
    return $false
}

Invoke-WorkerBody {
    $s = Get-WuSettings
    if ($s.EngineScript -and -not (Test-Path -LiteralPath $s.EngineScript)) { Write-Result Failed "Windows Update engine not found: $($s.EngineScript)"; return }
    $engineSource = if ($s.EngineScript) { [IO.File]::ReadAllText($s.EngineScript) } else { (Get-WuEngineScript).ToString() }

    $sync = [hashtable]::Synchronized(@{ Cancel = $false; Stage = 'starting'; Installed = (New-Object System.Collections.ArrayList); Phase = 'Starting'; Log = New-Object 'System.Collections.Concurrent.ConcurrentQueue[string]'; Result = $null; Error = $null })
    $cfg = @{ DryRun = $s.DryRun; IncludeDrivers = $s.IncludeDrivers; IncludeOptional = $s.IncludeOptional; ExcludeKBs = $s.ExcludeKBs }
    $rs = [runspacefactory]::CreateRunspace()
    $rs.ApartmentState = 'STA'
    $rs.Open()
    $rs.SessionStateProxy.SetVariable('sync', $sync)
    $rs.SessionStateProxy.SetVariable('cfg', $cfg)
    $ps = [powershell]::Create()
    $ps.Runspace = $rs
    [void]$ps.AddScript($engineSource)
    $handle = $ps.BeginInvoke()

    $started = Get-Date; $phaseStart = Get-Date; $lastPhase = ''; $lastShown = ''; $abandoned = $false
    $hint = if ($script:KeysEnabled) { '   (Ctrl+C to cancel)' } else { '' }
    try {
        while (-not $handle.IsCompleted) {
            $msg = $null
            while ($sync.Log.TryDequeue([ref]$msg)) { $parts = $msg -split '\|', 2; Write-WorkerLog $parts[0] $parts[1] }
            if (-not $sync.Cancel -and ((Test-CancelRequested) -or (Test-CtrlC))) {
                $sync.Cancel = $true
                if ($sync.Stage -eq 'install') {
                    # Never abandon an install: Windows must be left consistent.
                    Write-WorkerLog WARN 'Cancellation requested: an update is installing; stopping as soon as it finishes (no further updates)'
                }
                else {
                    # Searching / downloading / between updates: nothing is being changed, stop now.
                    Write-WorkerLog WARN "Cancellation requested while $($sync.Stage): stopping now (no update is being installed)"
                    $abandoned = $true
                    break
                }
            }
            if ($sync.Phase -ne $lastPhase) { $lastPhase = $sync.Phase; $phaseStart = Get-Date; Write-Status $lastPhase }
            $prefix = if ($sync.Cancel) { '[STOPPING after this update finishes installing] ' } else { '' }
            $shown = '{0}{1} - elapsed {2:mm\:ss}{3}' -f $prefix, $lastPhase, ((Get-Date) - $phaseStart), $(if ($sync.Cancel) { '' } else { $hint })
            if ($shown -ne $lastShown) { Write-Status $shown -NoLog; $lastShown = $shown }
            Start-Sleep -Milliseconds 500
        }
        if (-not $abandoned) {
            [void]$ps.EndInvoke($handle)
            foreach ($e in $ps.Streams.Error) { Write-WorkerLog ERROR "Engine error: $e" }
        }
    }
    finally {
        $msg = $null
        while ($sync.Log.TryDequeue([ref]$msg)) { $parts = $msg -split '\|', 2; Write-WorkerLog $parts[0] $parts[1] }
        # An abandoned engine is still inside a blocking WUA call: do not wait for it (Dispose would);
        # the thread ends with this process, and Windows Update discards the abandoned search/download.
        if (-not $abandoned) { $ps.Dispose(); $rs.Dispose() }
        if ($script:KeysEnabled) { try { [Console]::TreatControlCAsInput = $false } catch { $null = $_ } }
    }
    if ($abandoned) {
        $done = @($sync.Installed)
        Write-Result Cancelled ("Cancelled while {0}; installed before cancelling: {1}" -f $sync.Stage, $(if ($done.Count) { $done -join ', ' } else { 'none' }))
        if ($Mode -eq 'Visible') { try { Wait-Countdown -Seconds 5 -Message 'This window closes' -AllowSkip } catch { $null = $_ } }
        # The engine thread is still blocked in Windows Update; end the process explicitly.
        [Environment]::Exit(0)
    }

    if ($sync.Error) {
        $key = Get-HResultKey $sync.Error.HResult
        $hex = '0x{0:X8}' -f $key
        if ($RetryableHResults.ContainsKey($key)) { Write-Result Failed ("Windows Update {0} failed: {1} ({2})" -f $sync.Error.Stage, $RetryableHResults[$key], $hex) -Retryable; return }
        if ($key -eq 0x80070005) { Write-Result Failed "Access denied ($hex): administrator rights are required"; return }
        Write-Result Failed ("Windows Update {0} failed: {1} ({2})" -f $sync.Error.Stage, $sync.Error.Message, $hex); return
    }
    $r = $sync.Result
    if (-not $r) { Write-Result Failed 'Windows Update engine ended without a result'; return }
    $items = @($r.Items)
    switch ($r.Kind) {
        'None' { Write-Result Succeeded 'No applicable Windows updates found'; return }
        'Preview' {
            $list = ($items | ForEach-Object { if ($_.KB) { "$($_.KB) $($_.Title)" } else { $_.Title } }) -join '; '
            Write-Result Succeeded ("PREVIEW: {0} update(s) available (max download {1:N0} MB; usually far less is downloaded): {2}" -f $items.Count, [Math]::Round((($items | ForEach-Object { [double]$_.SizeMB } | Measure-Object -Sum).Sum), [MidpointRounding]::AwayFromZero), $list); return   # same result on .NET Framework and .NET (Core)
        }
    }
    $ok = @($items | Where-Object { $_.Outcome -eq 'Installed' })
    $bad = @($items | Where-Object { $_.Outcome -eq 'Failed' })
    $left = @($items | Where-Object { $_.Outcome -eq 'NotStarted' })
    $name = { param($i) if ($i.KB) { $i.KB } else { $i.Title } }
    $detail = "Installed $($ok.Count) of $($items.Count) update(s)"
    if ($ok.Count) { $detail += ': ' + (($ok | ForEach-Object { & $name $_ }) -join ', ') }
    if ($bad.Count) { $detail += '; FAILED: ' + (($bad | ForEach-Object { '{0} ({1})' -f (& $name $_), $(if ($null -ne $_.HResult) { '0x{0:X8}' -f (Get-HResultKey $_.HResult) } else { $_.ResultCode }) }) -join ', ') }
    if ($left.Count) { $detail += "; $($left.Count) not started" }
    if ($r.RebootRequired) { $detail += '; RESTART REQUIRED' }
    if ($r.Cancelled) { Write-Result Cancelled $detail -RebootRequired:([bool]$r.RebootRequired); return }
    if ($bad.Count) { Write-Result Failed $detail -RebootRequired:([bool]$r.RebootRequired); return }
    Write-Result Succeeded $detail -RebootRequired:([bool]$r.RebootRequired)
}
}

function Invoke-QuickHealBoosterWorker {
# QuickHealBooster.ps1 - Quick Heal Performance Booster worker (screen-level UI automation).
#
# Quick Heal has no command line for PC Tuner and its UI exposes no UI Automation elements, so
# this drives the UI like a person (see QuickHealUi.ps1): OCR to find text, posted clicks, and a
# verify-and-retry after every click. Calibrated against Quick Heal Total Security 27.x:
#   Navigation   PERFORMANCE (left bar) -> "PC Tuner" -> ">" arrow on the "Performance Booster" row
#   Booster page "Boost Performance" button; items Disk / Registry / Traces Cleanup, Defragmenter
#   Running      "<n>%", "Searching items to clean..." / "Cleanup in progress...", "Pause", "Cancel"
#   Paused       the Pause button becomes "Resume" at the same place
#   Cancel       in-window popup "Do you want to stop this process?"  Yes / No
#   After Yes    popup "Scanning Interrupted !" with "OK" (OCR often reads it as "0K")
#   Finished     "Good Job!" with a green tick on each processed item
# Note: Defragmenter only SCHEDULES a defragmentation for the next reboot.
#
# Controls while running (Visible mode, in this task's terminal tab):
#   P       pause / resume the boost in Quick Heal
#   Ctrl+C  cancel the boost (Cancel -> Yes -> OK) and stop this task
# Cancel Task / Stop Maintenance in the maintenance window do the same Cancel -> Yes -> OK.
# If YOU press Cancel in Quick Heal: "No" -> monitoring continues; "Yes" -> OK is clicked and the
# task is reported as Cancelled.
#
# Settings (config TaskSettings.QuickHealBooster):
#   Items      { "DiskCleanup": true, "RegistryCleanup": true, "TracesCleanup": true, "Defragmenter": true }
#   DryRun     open the Booster page and set the checkboxes, but do not click Boost Performance
#   ScannerPath  default C:\Program Files\Quick Heal\Quick Heal Total Security\scanner.exe (the Start-menu target)
#   LaunchTimeoutSeconds  default 60
#   CloseWindowWhenDone   default true: close the Quick Heal window after the boost finishes or is
#                         cancelled (left open after a failure, so the screen can be inspected)

try { . Initialize-QuickHealUi }
catch {
    # Report instead of dying silently (e.g. Windows OCR / WinRT unavailable).
    Write-Result Failed ("Could not load the Quick Heal UI helpers: {0}" -f $_.Exception.Message)
    exit 0
}

$ItemTitles = [ordered]@{ DiskCleanup = 'Disk Cleanup'; RegistryCleanup = 'Registry Cleanup'; TracesCleanup = 'Traces Cleanup'; Defragmenter = 'Defragmenter' }
$Rx = @{
    BoostButton = '^Boost Performance$'
    Pause       = '\bPause$'
    Resume      = '\bResume$'
    Cancel      = '\bCancel$'
    StopAsk     = 'want to stop this process'
    Yes         = '^\W{0,2}Yes\W{0,2}$'
    No          = '^\W{0,2}No\W{0,2}$'
    Interrupted = 'Scanning Interrupted'
    Ok          = '^\W{0,2}[0O][Kk]\W{0,2}$'
    Done        = 'Good Job'
    Percent     = '^(\d{1,3})\s?%$'
    Phase       = '(Searching items|Cleanup in progress|Scanning|Cleaning)'
    NavPerf     = '^PERFORMANCE$'
    PcTuner     = '^pc Tuner$'
    BoosterRow  = '^Performance Booster$'
}

function Get-BoosterSettings {
    $s = @{ Items = [ordered]@{ DiskCleanup = $true; RegistryCleanup = $true; TracesCleanup = $true; Defragmenter = $true }
            DryRun = $false; ScannerPath = 'C:\Program Files\Quick Heal\Quick Heal Total Security\scanner.exe'; LaunchTimeoutSeconds = 60
            CloseWindowWhenDone = $true }
    if ($SettingsFile -and (Test-Path -LiteralPath $SettingsFile)) {
        $loaded = Get-Content -LiteralPath $SettingsFile -Raw | ConvertFrom-Json
        foreach ($p in $loaded.PSObject.Properties) {
            switch ($p.Name) {
                'Items' { foreach ($i in $p.Value.PSObject.Properties) { if ($s.Items.Contains($i.Name)) { $s.Items[$i.Name] = [bool]$i.Value } else { Write-WorkerLog WARN "Unknown item '$($i.Name)' ignored" } } }
                'DryRun' { $s.DryRun = [bool]$p.Value }
                'ScannerPath' { $s.ScannerPath = [Environment]::ExpandEnvironmentVariables([string]$p.Value) }
                'LaunchTimeoutSeconds' { $s.LaunchTimeoutSeconds = [Math]::Max(10, [int]$p.Value) }
                'CloseWindowWhenDone' { $s.CloseWindowWhenDone = [bool]$p.Value }
                default { Write-WorkerLog WARN "Unknown setting '$($p.Name)' ignored" }
            }
        }
    }
    if ($DryRun) { $s.DryRun = $true }
    return $s
}

# ------------------------------------------------------------------ screen helpers
$script:Proc = $null
function Get-Screen {
    if (-not $script:Proc -or $script:Proc.HasExited -or -not [QhNative]::IsWindow($script:Proc.MainWindowHandle)) {
        $script:Proc = Get-QhProcess
        if (-not $script:Proc) { throw 'The Quick Heal window was closed' }
    }
    Get-QhScreen -Process $script:Proc
}

function Wait-Screen {
    # Polls until $Condition (scriptblock receiving the screen) returns a truthy value; returns it.
    param([scriptblock]$Condition, [int]$Seconds = 10, [switch]$NoCancelCheck)
    $end = (Get-Date).AddSeconds($Seconds)
    do {
        if (-not $NoCancelCheck) { Assert-NotCancelledOrKey }
        $scr = Get-Screen
        $v = & $Condition $scr
        if ($v) { return $v }
        Start-Sleep -Milliseconds 400
    } while ((Get-Date) -lt $end)
    return $null
}

function Invoke-ClickVerified {
    # Clicks $X,$Y and waits for $Expect (scriptblock on the screen). Retries; Sciter sometimes drops a first click.
    # -Target: pattern of the clicked control. Before a retry the screen is re-read and the click is
    # repeated only if that control is still shown; otherwise the earlier click may simply be slow
    # (e.g. Boost Performance and Pause share one spot: a blind re-click would PAUSE the boost).
    param([string]$What, [IntPtr]$Handle, [int]$X, [int]$Y, [scriptblock]$Expect, [int]$Tries = 3, [int]$WaitSeconds = 5,
        [string]$Target, [int]$TargetMaxLength = 40, [switch]$NoCancelCheck)
    for ($i = 1; $i -le $Tries; $i++) {
        if ($i -gt 1 -and $Target) {
            $scr = Get-Screen
            $now = & $Expect $scr
            if ($now) { return $now }
            $t = Find-QhText $scr $Target -MaxLength $TargetMaxLength
            if (-not $t) {
                $late = Wait-Screen -Condition $Expect -Seconds $WaitSeconds -NoCancelCheck:$NoCancelCheck
                if ($late) { return $late }
                throw "'$What' is no longer shown but the expected screen did not appear"
            }
            $X = $t.Line.CX; $Y = $t.Line.CY
        }
        Write-WorkerLog INFO ("Click '{0}' at {1},{2} (try {3})" -f $What, $X, $Y, $i)
        Send-QhClick -Handle $Handle -X $X -Y $Y
        $ok = Wait-Screen -Condition $Expect -Seconds $WaitSeconds -NoCancelCheck:$NoCancelCheck
        if ($ok) { return $ok }
    }
    throw "Quick Heal did not respond to '$What' after $Tries clicks"
}

# ------------------------------------------------------------------ keys / cancellation
$script:Cancelling = $false
$script:KeysEnabled = $false
if ($Mode -eq 'Visible') { try { [Console]::TreatControlCAsInput = $true; $script:KeysEnabled = $true } catch { $script:KeysEnabled = $false } }
$script:PauseRequested = $false
$script:CtrlC = $false

function Read-Keys {
    if (-not $script:KeysEnabled) { return }
    try {
        while ([Console]::KeyAvailable) {
            $k = [Console]::ReadKey($true)
            if ($k.Key -eq 'C' -and ($k.Modifiers -band [ConsoleModifiers]::Control)) { $script:CtrlC = $true }
            elseif ($k.Key -eq 'P') { $script:PauseRequested = $true }
        }
    }
    catch { $script:KeysEnabled = $false }
}

function Assert-NotCancelledOrKey {
    Read-Keys
    if ($script:Cancelling) { return }
    if ($script:CtrlC) { Write-WorkerLog WARN 'Ctrl+C pressed in the task tab'; throw (New-Object System.OperationCanceledException 'Ctrl+C') }
    Assert-NotCancelled
}

function Close-QuickHealIfConfigured {
    param([string]$After)
    if (-not $script:Settings.CloseWindowWhenDone) { return }
    $p = Get-QhProcess
    if (-not $p) { return }
    Start-Sleep -Seconds 2   # let the final screen render (and be seen) before closing
    if (Close-QhWindow -Process $p) { Write-WorkerLog INFO "Quick Heal window closed ($After)" }
    else { Write-WorkerLog WARN "Could not close the Quick Heal window ($After); left open" }
}

function Stop-Boost {
    # Cancel -> "Do you want to stop this process?" Yes -> "Scanning Interrupted !" OK.
    param([string]$Why)
    $script:Cancelling = $true
    Write-Status "Cancelling the boost in Quick Heal ($Why)"
    $scr = Get-Screen
    $ask = Find-QhText $scr $Rx.StopAsk
    if (-not $ask) {
        # Just after Boost was clicked the Cancel button may not be drawn yet: wait for it (or for an end state).
        $cancel = Wait-Screen -Seconds 8 -NoCancelCheck -Condition { param($s2)
            $x = Find-QhText $s2 $Rx.Cancel -MaxLength 14
            if ($x) { $x } elseif ((Find-QhText $s2 $Rx.Done) -or (Find-QhText $s2 $Rx.Interrupted) -or (Find-QhText $s2 $Rx.StopAsk)) { 'end' } }
        if ($cancel -eq 'end') { $cancel = $null; $ask = Find-QhText (Get-Screen) $Rx.StopAsk }
        if (-not $cancel -and -not $ask) { Write-WorkerLog WARN 'No Cancel button appeared; the boost has already ended or never started'; return $false }
    }
    if (-not $ask) {
        [void](Invoke-ClickVerified -What 'Cancel' -Handle $cancel.Handle -X $cancel.Line.CX -Y $cancel.Line.CY -NoCancelCheck -Target $Rx.Cancel -TargetMaxLength 14 `
            -Expect { param($s) Find-QhText $s $Rx.StopAsk })
    }
    $scr = Get-Screen
    $yes = Find-QhText $scr $Rx.Yes -MaxLength 8
    if (-not $yes) { throw 'Stop confirmation shown but no Yes button found' }
    [void](Invoke-ClickVerified -What 'Yes (stop the process)' -Handle $yes.Handle -X $yes.Line.CX -Y $yes.Line.CY -NoCancelCheck -Target $Rx.Yes -TargetMaxLength 8 `
        -Expect { param($s) (Find-QhText $s $Rx.Interrupted) -or (Find-QhText $s $Rx.BoostButton) })
    $ok = Wait-Screen -Seconds 5 -NoCancelCheck -Condition { param($s) if (Find-QhText $s $Rx.Interrupted) { Find-QhText $s $Rx.Ok -MaxLength 6 } }
    if ($ok) {
        [void](Invoke-ClickVerified -What 'OK (Scanning Interrupted)' -Handle $ok.Handle -X $ok.Line.CX -Y $ok.Line.CY -NoCancelCheck -Target $Rx.Ok -TargetMaxLength 6 `
            -Expect { param($s) -not (Find-QhText $s $Rx.Interrupted) })
    }
    Write-WorkerLog WARN 'Boost stopped in Quick Heal'
    Close-QuickHealIfConfigured -After 'cancelled'
    return $true
}

# ------------------------------------------------------------------ steps
function Open-QuickHeal {
    param($Settings)
    $script:Proc = Get-QhProcess
    if ($script:Proc) { Write-WorkerLog INFO "Quick Heal window found (pid $($script:Proc.Id))"; return }
    if (-not (Test-Path -LiteralPath $Settings.ScannerPath)) { throw "Quick Heal UI not found: $($Settings.ScannerPath)" }
    Write-Status 'Opening Quick Heal'
    Start-Process -FilePath $Settings.ScannerPath -WorkingDirectory (Split-Path $Settings.ScannerPath -Parent) | Out-Null
    $end = (Get-Date).AddSeconds($Settings.LaunchTimeoutSeconds)
    while (-not ($script:Proc = Get-QhProcess)) {
        Assert-NotCancelledOrKey
        if ((Get-Date) -gt $end) { throw "Quick Heal window did not appear within $($Settings.LaunchTimeoutSeconds) s" }
        Start-Sleep -Milliseconds 500
    }
    Start-Sleep 3   # let the UI finish its first render
    Write-WorkerLog INFO "Quick Heal opened (pid $($script:Proc.Id))"
}

function Open-BoosterPage {
    $scr = Get-Screen
    if (Find-QhText $scr $Rx.BoostButton) { return $scr }
    if ((Find-QhText $scr $Rx.Pause -MaxLength 14) -or (Find-QhText $scr $Rx.Resume -MaxLength 14)) { return $scr }   # already running
    Write-Status 'Navigating to Performance > PC Tuner > Performance Booster'
    $nav = Find-QhText $scr $Rx.NavPerf -MaxLength 14
    if (-not $nav) { throw 'PERFORMANCE tab not found in Quick Heal (is a dialog open?)' }
    $pt = Invoke-ClickVerified -What 'PERFORMANCE' -Handle $nav.Handle -X $nav.Line.CX -Y $nav.Line.CY -Expect { param($s) Find-QhText $s $Rx.PcTuner -MaxLength 12 }
    $row = Invoke-ClickVerified -What 'PC Tuner' -Handle $pt.Handle -X $pt.Line.CX -Y $pt.Line.CY `
        -Expect { param($s) $s.Windows | Where-Object IsMain | ForEach-Object { $_.Lines } | Where-Object { $_.Text -match $Rx.BoosterRow -and $_.X -gt 450 } | Select-Object -First 1 }
    $r = New-Object QhNative+RECT; [void][QhNative]::GetWindowRect($pt.Handle, [ref]$r)
    $arrowX = ($r.R - $r.L) - 60     # the row's ">" arrow, 60 px from the window's right edge
    [void](Invoke-ClickVerified -What 'Performance Booster >' -Handle $pt.Handle -X $arrowX -Y ($row.CY + 12) -Expect { param($s) Find-QhText $s $Rx.BoostButton })
    return (Get-Screen)
}

function Set-BoosterItems {
    param($Settings)
    foreach ($key in $ItemTitles.Keys) {
        $want = [bool]$Settings.Items[$key]
        for ($try = 1; $try -le 3; $try++) {
            $scr = Get-Screen
            $main = $scr.Windows | Where-Object IsMain | Select-Object -First 1
            if (-not $main -or -not $main.Png) { Write-WorkerLog WARN 'Quick Heal not responding while reading checkboxes; retrying'; Start-Sleep -Seconds 2; continue }
            $title = $main.Lines | Where-Object { $_.Text -eq $ItemTitles[$key] -and $_.X -gt 400 } | Select-Object -First 1
            if (-not $title) { throw "Item '$($ItemTitles[$key])' not found on the Booster page" }
            $box = Find-QhCheckbox -Png $main.Png -TitleLine $title
            $inner = Get-QhDarkCount -Png $main.Png -CX $box.CX -CY $box.CY
            $state = if ($inner -ge 8) { $true } elseif ($inner -le 2) { $false } else { $null }
            if ($state -eq $want) { Write-WorkerLog INFO ("{0}: {1}" -f $ItemTitles[$key], $(if ($want) { 'checked' } else { 'unchecked' })); break }
            if ($try -eq 3) { throw "Could not set '$($ItemTitles[$key])' to $want (checkbox reading $inner)" }
            Write-WorkerLog INFO ("{0}: {1} -> clicking checkbox at {2},{3}" -f $ItemTitles[$key], $(if ($null -eq $state) { 'unclear' } elseif ($state) { 'checked' } else { 'unchecked' }), $box.CX, $box.CY)
            Send-QhClick -Handle $main.Handle -X $box.CX -Y $box.CY
            Start-Sleep -Milliseconds 900
        }
    }
}

function Test-ItemTicks {
    # On "Good Job!": a green tick left of each processed item title.
    param($Screen, [string[]]$Keys)
    $main = $Screen.Windows | Where-Object IsMain | Select-Object -First 1
    $missing = @()
    foreach ($k in $Keys) {
        $t = $main.Lines | Where-Object { $_.Text -eq $ItemTitles[$k] -and $_.X -gt 400 } | Select-Object -First 1
        $green = 0
        if ($t) { for ($dy = -6; $dy -le 36 -and $green -lt 40; $dy += 6) { $green = [Math]::Max($green, (Get-QhGreenCount -Png $main.Png -CX ($t.X - 26) -CY ($t.CY + $dy))) } }
        if ($green -lt 40) { $missing += $ItemTitles[$k] }
    }
    return $missing
}

function Watch-Boost {
    param([string[]]$Keys)
    Watch-BoostLoop -Keys $Keys
}

function Watch-BoostLoop {
    param([string[]]$Keys)
    $lastPhase = ''; $paused = $false; $askNoted = $false; $lastPct = -1; $hungNoted = $false
    while ($true) {
        Assert-NotCancelledOrKey
        $scr = Get-Screen
        if ($scr.Hung) {
            if (-not $hungNoted) { Write-Status 'Quick Heal is not responding; waiting for it'; $hungNoted = $true }
            Start-Sleep -Seconds 1; continue
        }
        if ($hungNoted) { Write-WorkerLog INFO 'Quick Heal is responding again'; $hungNoted = $false }

        if (Find-QhText $scr $Rx.Done) {
            $missing = @(Test-ItemTicks -Screen $scr -Keys $Keys)
            $names = ($Keys | ForEach-Object { $ItemTitles[$_] }) -join ', '
            if ($missing.Count) { Write-Result Failed "Quick Heal reported 'Good Job!' but no completion tick for: $($missing -join ', ')"; return }
            $extra = if ($Keys -contains 'Defragmenter') { ' (defragmentation scheduled for the next reboot)' } else { '' }
            Write-Result Succeeded "Performance Booster completed: $names$extra"
            Close-QuickHealIfConfigured -After 'boost completed'
            return
        }
        if (Find-QhText $scr $Rx.Interrupted) {
            # The user answered Yes to Quick Heal's own Cancel popup.
            $ok = Find-QhText $scr $Rx.Ok -MaxLength 6
            if ($ok) { [void](Invoke-ClickVerified -What 'OK (Scanning Interrupted)' -Handle $ok.Handle -X $ok.Line.CX -Y $ok.Line.CY -NoCancelCheck -Target $Rx.Ok -TargetMaxLength 6 -Expect { param($s) -not (Find-QhText $s $Rx.Interrupted) }) }
            Write-Result Cancelled 'The boost was cancelled in Quick Heal'
            Close-QuickHealIfConfigured -After 'cancelled in Quick Heal'
            return
        }
        if (Find-QhText $scr $Rx.StopAsk) {
            if (-not $askNoted) { Write-Status 'Quick Heal is asking "Do you want to stop this process?" - waiting for your Yes/No'; $askNoted = $true }
            Start-Sleep -Milliseconds 700; continue
        }
        if ($askNoted) { Write-WorkerLog INFO 'Stop question answered No; boost continues'; $askNoted = $false }

        $pauseBtn = Find-QhText $scr $Rx.Pause -MaxLength 14
        $resumeBtn = Find-QhText $scr $Rx.Resume -MaxLength 14
        if ($script:PauseRequested) {
            $script:PauseRequested = $false
            $btn = if ($resumeBtn) { $resumeBtn } else { $pauseBtn }
            if ($btn) {
                $target = if ($resumeBtn) { $Rx.Pause } else { $Rx.Resume }
                $current = if ($resumeBtn) { $Rx.Resume } else { $Rx.Pause }
                [void](Invoke-ClickVerified -What $(if ($resumeBtn) { 'Resume' } else { 'Pause' }) -Handle $btn.Handle -X $btn.Line.CX -Y $btn.Line.CY `
                    -Target $current -TargetMaxLength 14 -Expect { param($s) Find-QhText $s $target -MaxLength 14 })
                continue
            }
        }
        if ($resumeBtn -and -not $paused) { $paused = $true; Write-Status 'PAUSED in Quick Heal (press P in this tab, or Resume in Quick Heal, to continue)' }
        elseif ($pauseBtn -and $paused) { $paused = $false; Write-Status 'Resumed' }

        if (-not $pauseBtn -and -not $resumeBtn -and (Find-QhText $scr $Rx.BoostButton)) {
            # At 100% Quick Heal briefly shows the idle page (with green ticks) before "Good Job!".
            $done = Wait-Screen -Seconds 15 -Condition { param($s2) if ((Find-QhText $s2 $Rx.Done) -or (Find-QhText $s2 $Rx.Pause -MaxLength 14)) { $s2 } }
            if ($done) { continue }
            $names = ($Keys | ForEach-Object { $ItemTitles[$_] }) -join ', '
            $missing = @(Test-ItemTicks -Screen (Get-Screen) -Keys $Keys)
            if ($missing.Count -eq 0) {
                $extra = if ($Keys -contains 'Defragmenter') { ' (defragmentation scheduled for the next reboot)' } else { '' }
                Write-Result Succeeded "Performance Booster completed: $names$extra (all items ticked; 'Good Job!' not shown)"
                Close-QuickHealIfConfigured -After 'boost completed'
                return
            }
            Write-Result Failed "The boost stopped before finishing (back on the Booster page; not completed: $($missing -join ', '))"
            return
        }
        $pctLine = Find-QhText $scr $Rx.Percent -MaxLength 5
        $phaseLine = Find-QhText $scr $Rx.Phase -MaxLength 40
        $phase = if ($phaseLine) { ($phaseLine.Line.Text -replace '\.+$', '') } else { 'Working' }
        $pct = if ($pctLine) { [int]([regex]::Match($pctLine.Line.Text, '\d+').Value) } else { $null }
        if ($phase -ne $lastPhase) { Write-WorkerLog INFO "Phase: $phase"; $lastPhase = $phase }
        if (-not $paused -and $null -ne $pct -and $pct -ne $lastPct) {
            $lastPct = $pct
            Write-Status ("{0}... {1}%{2}" -f $phase, $pct, $(if ($script:KeysEnabled) { '   (P pause/resume, Ctrl+C cancel)' } else { '' })) -Percent $pct -NoLog
        }
        Start-Sleep -Milliseconds 600
    }
}

Invoke-WorkerBody {
    $s = Get-BoosterSettings
    $script:Settings = $s
    $isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
    if (-not $isAdmin) { Write-Result Failed 'Administrator rights are required to control the (elevated) Quick Heal window'; return }
    if (-not $script:QhOcr) { Write-Result Failed 'Windows OCR (English) is not available, so the Quick Heal screen cannot be read'; return }
    $keys = @($ItemTitles.Keys | Where-Object { $s.Items[$_] })
    if ($keys.Count -eq 0) { Write-Result Skipped 'No Performance Booster items selected in settings'; return }

    try {
        Open-QuickHeal -Settings $s
        $scr = Open-BoosterPage
        $running = (Find-QhText $scr $Rx.Pause -MaxLength 14) -or (Find-QhText $scr $Rx.Resume -MaxLength 14)
        if ($running) {
            Write-Status 'A boost is already running in Quick Heal; monitoring it'
        }
        else {
            Write-Status ("Selecting: {0}" -f (($keys | ForEach-Object { $ItemTitles[$_] }) -join ', '))
            Set-BoosterItems -Settings $s
            if ($s.DryRun) { Write-Result Succeeded ("PREVIEW: Booster page open, selected {0}; Boost Performance NOT clicked" -f (($keys | ForEach-Object { $ItemTitles[$_] }) -join ', ')); return }
        }
        try {
            # Everything from here on can leave a boost running in Quick Heal, so any cancellation
            # (Cancel Task, Stop Maintenance, timeout, Ctrl+C) goes through Cancel -> Yes -> OK.
            if (-not $running) {
                $btn = Find-QhText (Get-Screen) $Rx.BoostButton
                Write-Status 'Starting Boost Performance'
                [void](Invoke-ClickVerified -What 'Boost Performance' -Handle $btn.Handle -X $btn.Line.CX -Y $btn.Line.CY -Tries 3 -WaitSeconds 6 `
                    -Target $Rx.BoostButton -Expect { param($s2) (Find-QhText $s2 $Rx.Pause -MaxLength 14) -or (Find-QhText $s2 $Rx.Resume -MaxLength 14) -or (Find-QhText $s2 $Rx.Done) })
            }
            Watch-Boost -Keys $keys
        }
        catch [System.OperationCanceledException] {
            [void](Stop-Boost -Why $(if ($script:CtrlC) { 'Ctrl+C' } else { 'cancel requested by the maintenance script' }))
            throw
        }
    }
    finally {
        if ($script:KeysEnabled) { try { [Console]::TreatControlCAsInput = $false } catch { $null = $_ } }
        Remove-QhCaptures
    }
}
}

# Worker name -> function. To add a task: write Invoke-<Name>Worker, add it here, add a catalog entry.
$script:WorkerFunctions = [ordered]@{
    TempCleanup       = 'Invoke-TempCleanupWorker'
    DriveOptimization = 'Invoke-DriveOptimizationWorker'
    StoreUpdate       = 'Invoke-StoreUpdateWorker'
    WindowsUpdate     = 'Invoke-WindowsUpdateWorker'
    QuickHealBooster  = 'Invoke-QuickHealBoosterWorker'
    Mock              = 'Invoke-MockWorker'
}

####################################################################################################
# LAYER 4 - ENTRY POINT
####################################################################################################

# Dot-sourced (tests): load functions only.
if ($MyInvocation.InvocationName -eq '.') { return }

# Worker process: run one task and exit.
if ($Worker) { Start-WorkerMode }

$exitCode = 0

$haveLock = $false

try {
    Write-Log -Component 'Main' -EventName 'Startup' -Message ("Starting. PS {0}, user {1}, elevated={2}, args='{3}'" -f
        $PSVersionTable.PSVersion, [Environment]::UserName,
        ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator),
        (($PSBoundParameters.Keys | ForEach-Object { "-$_" }) -join ' '))

    if ($WriteDefaultConfig) {
        Export-DefaultConfig
        Write-Host "Wrote $script:ConfigPath"
        return
    }
    if ($RegisterTask) {
        Register-MaintenanceTask
        Write-Host "Task '$script:ScheduledTaskName' registered."
        return
    }

    # 0. Host: on Windows PowerShell 5.1 hand over to PowerShell 7 if preferred; if that fails, stay here.
    if (-not $HostReadyEvent -and $PSVersionTable.PSEdition -eq 'Desktop') {
        $preferred = (Get-Config).PreferredHost
        if ($preferred -eq 'PowerShell7') {
            $pwsh = Find-PowerShell7
            if (-not $pwsh) { Write-Log -Level WARN -Component 'Host' -EventName 'PowerShell7Missing' -Message 'PowerShell 7 not found; running in Windows PowerShell 5.1' }
            elseif (Invoke-HostHandover -PwshPath $pwsh) { return }
        }
    }

    # 1. Single-instance lock
    $haveLock = Enter-SingleInstance
    if (-not $haveLock) {
        Write-Log -Level WARN -Component 'Startup' -EventName 'DuplicateInstance' -Message 'Another instance is already running in this session; exiting'
        return
    }

    # 2-3. Configuration, persistent state, recovery of an interrupted previous run
    $config = Get-Config
    Move-LegacyState
    if ($TestTasks) {
        $script:TestMode = $true
        $script:SimulatePostActions = $true
        $script:StatePath = Join-Path $script:StateDir 'test-state.json'
        $script:TaskCatalog = Get-TestTaskCatalog
        $config.TaskOrder = @($script:TaskCatalog.Keys)
        $ShowWindow = $true
        Write-Log -Level WARN -Component 'Main' -EventName 'TestMode' -Message "TEST MODE: mock tasks, state in $script:StatePath, post-actions simulated"
    }
    $state = Read-State
    if (Repair-InterruptedSession -State $state) { [void](Save-State -State $state) }

    # 4-5. Hotkeys (always, regardless of maintenance)
    $hotkeys = Initialize-Hotkeys -Config $config
    if (-not $hotkeys.Ok) { $exitCode = 2 }

    # 6-7. Is maintenance due? (based only on the last SUCCESSFUL completion)
    $schedule = Get-MaintenanceSchedule -State $state -IntervalHours ([double]$config.MaintenanceIntervalHours)
    Write-Log -Component 'Schedule' -EventName $(if ($schedule.Due) { 'Due' } else { 'NotDue' }) -Message (
        "{0}. LastSuccessUtc={1}, NextEligibleUtc={2}" -f $schedule.Reason,
        (Format-UtcDate $schedule.LastSuccessUtc), (Format-UtcDate $schedule.NextEligibleUtc))

    Initialize-PlatformUi
    Send-HostReady
    Show-LogFailureIfNeeded
    Invoke-LogMaintenance -Config $config -State $state -Interactive:(-not $NoPopup)

    # 8-9. GUI: due (or -ShowWindow) -> maintenance window; not due -> notice with Run Anyway.
    if (-not $NoPopup) {
        $notice = $null
        $window = $null
        $openWindow = $schedule.Due -or $ShowWindow
        if (-not $openWindow) {
            $notice = 'Failed'
            try { $notice = Show-StartupPopup -HotkeyStatus $hotkeys -Schedule $schedule -CountdownSeconds ([int]$config.PopupCountdownSeconds) }
            catch { Write-Log -Level ERROR -Component 'GUI' -EventName 'NoticeFailed' -Message 'Notice failed; hotkeys are unaffected' -ErrorRecord $_ }
            $openWindow = ($notice -eq 'RunAnyway')
        }
        if ($openWindow) {
            try { $window = Show-MaintenanceWindow -HotkeyStatus $hotkeys -Schedule $schedule -State $state -Config $config }
            catch {
                $window = [pscustomobject]@{ Action = 'Failed'; SelectedTaskIds = @(); Mode = $null }
                Write-Log -Level ERROR -Component 'GUI' -EventName 'WindowFailed' -Message 'Maintenance window failed; hotkeys are unaffected' -ErrorRecord $_
            }
        }

        # 10. Record how the prompt ended. This never touches LastSuccessUtc.
        $state.LastPrompt = [ordered]@{
            Utc             = [DateTime]::UtcNow.ToString('o')
            SessionId       = $script:SessionId
            WasDue          = [bool]$schedule.Due
            Notice          = $notice
            WindowAction    = $(if ($window) { $window.Action } else { $null })
            SelectedTaskIds = $(if ($window) { @($window.SelectedTaskIds) } else { @() })
            Mode            = $(if ($window) { $window.Mode } else { $null })
            SessionStatus   = $(if ($window -and $window.PSObject.Properties['SessionStatus']) { $window.SessionStatus } else { $null })
        }
        if (Save-State -State $state) {
            Write-Log -Component 'State' -EventName 'PromptRecorded' -Message "Notice=$notice Window=$($state.LastPrompt.WindowAction) saved (last success unchanged)"
        }
    }
}
catch {
    $exitCode = 1
    Write-Log -Level CRITICAL -Component 'Main' -EventName 'UnhandledException' -Message 'Unexpected failure' -ErrorRecord $_
    if ($RegisterTask) { throw }
}
finally {
    if ($script:Run -and -not $script:Run.Done) {
        # Unexpected exit while a session is active: stop the worker, record, never shut down.
        try { Stop-MaintenanceSessionOnError }
        catch { Write-Log -Level CRITICAL -Component 'Main' -EventName 'EmergencyStopFailed' -Message 'Could not finalize active session' -ErrorRecord $_ }
    }
    if ($haveLock) { Exit-SingleInstance }
    Write-Log -Component 'Main' -EventName 'Shutdown' -Message "Exiting with code $exitCode (hotkey process is left running)"
}

exit $exitCode
