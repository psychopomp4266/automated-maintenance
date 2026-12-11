# Automated Maintenance Script

One PowerShell script that, at every Windows logon:

1. starts your **AutoHotkey hotkeys** (defined in `config.json`),
2. checks whether **maintenance is due** (default: every 24 h, based on the last *successful* run),
3. shows a **maintenance window** where you pick tasks and run them, optionally followed by a shutdown or restart.

Tasks, in order: **Windows Updates → Microsoft Store Updates → Drive Optimization → Quick Heal Performance Booster → Temporary Files Cleanup**.

Everything is logged, every task can be cancelled safely, and an interrupted run is detected at the next start.
For the full story of how it was designed, built and tested, see [HISTORY.md](HISTORY.md).

---

## Files

| File | Purpose |
|---|---|
| `AutomatedMaintenance.ps1` | the whole program (one file) |
| `config.json` | all user settings, including hotkeys (optional: missing keys use built-in defaults) |
| `logs\` | created next to the script: `maintenance.log` (+ `archive\` after rotation) |

Runtime data lives in `%LOCALAPPDATA%\AutomatedMaintenance\` (schedule history `state\state.json`, per-run task output `state\sessions\`, the generated `HotKey.ahk`). You never need to touch it.

## Requirements

- Windows 10/11, Windows PowerShell 5.1 (built in)
- **PowerShell 7** recommended (used automatically; the script falls back to 5.1 if 7 is missing or fails)
- **AutoHotkey v2** for the hotkeys
- Optional: Windows Terminal (task consoles open as tabs), winget (Store updates), Quick Heal Total Security (Performance Booster task)

## Install

1. Put `AutomatedMaintenance.ps1` and `config.json` in a folder, e.g. `C:\Scripts\Automation`.
2. In an **elevated** PowerShell:
   ```powershell
   powershell -ExecutionPolicy Bypass -File C:\Scripts\Automation\AutomatedMaintenance.ps1 -RegisterTask
   ```
   This creates the scheduled task **Automated Maintenance Script**: at logon, as you, with highest privileges, started headless (no console window flashes).
3. Log off and on (or run the task once from Task Scheduler).

## Daily use

- **Maintenance due** → the maintenance window opens and stays open.
  **Not due** → a small notice with a 10 s countdown, **Run Anyway** and **Skip**.
- In the window: tick tasks (**Run All Tasks** toggles all), choose **Visible** (a Windows Terminal tab per task) or **Background**, then **Run**, **Run & Shutdown**, **Run & Restart** or **Skip**.
- While running: **Cancel Task (Ctrl+C)** cancels only the current task, **Stop Maintenance** stops the run, **C** skips a retry / shutdown countdown.
- In a task's Terminal tab: **C** skips its countdown, **Ctrl+C** cancels the task; in the Quick Heal task **P** pauses/resumes the boost.
- Shutdown/restart only happen after a 60 s countdown (cancellable) and only if every task succeeded (configurable) - never after a cancel.
- After a run the window closes by itself after 30 s (**Keep Open** stops that).

## config.json

Every key is optional; keys starting with `_` are comments; invalid values are replaced by safe defaults (and logged). To get a complete file with every default: delete/rename `config.json` and run the script with `-WriteDefaultConfig`.

### General

| Key | Default | Meaning |
|---|---|---|
| `MaintenanceIntervalHours` | 24 | maintenance is due this long after the last **successful** run |
| `PopupCountdownSeconds` | 10 | "not due" notice auto-closes after this |
| `WindowAutoCloseSeconds` | 30 | window closes this long after a run (0 = never) |
| `TaskOrder` | WU, Store, Drives, Quick Heal, Temp | run order (also the window order) |
| `DefaultExecutionMode` | `Visible` | `Visible` or `Background` |
| `PreferredHost` | `PowerShell7` | `PowerShell7` (auto-fallback to 5.1) or `WindowsPowerShell` |
| `VisibleHost` | `WindowsTerminal` | `WindowsTerminal` or `Console` |
| `ContinueOnFailure` | true | keep running the remaining tasks after a failure |
| `PostActionPolicy` | `RequireSuccess` | `IgnoreFailures` allows shutdown/restart after a failed task |
| `PostActionCountdownSeconds` | 60 | countdown before shutdown/restart |
| `CancelGraceSeconds` | 15 | how long a cancelled task may take to stop before it is force-stopped |
| `LogMaxSizeMB` / `LogArchiveRetention` / `LogPostponeDays` | 10 / 5 / 7 | log rotation prompt and archive retention |

### Hotkeys

```json
"Hotkeys": [
  { "Hotkey": "<#<!t", "Label": "Win + Left Alt + T", "Description": "Open Windows Terminal as Administrator", "Run": "*RunAs wt.exe" },
  { "Hotkey": "<#<!c", "Label": "Win + Left Alt + C", "Description": "Open Command Prompt as Administrator", "Run": "*RunAs cmd.exe", "WorkingDir": "%USERPROFILE%" }
]
```

- `Hotkey`: AutoHotkey v2 key spec (`#` Win, `!` Alt, `^` Ctrl, `+` Shift, `<` left, `>` right)
- `Run`: what to start (`*RunAs ` prefix = as administrator); `WorkingDir` optional; `%VARIABLES%` are expanded
- or `Ahk`: raw AutoHotkey v2 code for anything more complex
- Changes apply at the next start; AutoHotkey is reloaded automatically when the hotkeys changed.

### Per task: `TaskSettings.<Task>`

Common: `TimeoutMinutes`, `RetryCount`, `RetryDelaySeconds`, `CancelGraceSeconds`, `DryRun` (preview, changes nothing).

| Task | Options |
|---|---|
| `WindowsUpdate` | `IncludeDrivers`, `IncludeOptional`, `ExcludeKBs` |
| `StoreUpdate` | `ExcludeIds` (msstore ids), `WingetPath` |
| `DriveOptimization` | `IncludeHiddenVolumes`, `ExcludeVolumes`, `OnlyVolumes` (e.g. `"D:"` or `"Volume{guid}"`) |
| `QuickHealBooster` | `Items` (DiskCleanup, RegistryCleanup, TracesCleanup, Defragmenter), `CloseWindowWhenDone` |
| `TempCleanup` | `Locations` (only folders named Temp/Tmp), `MinAgeHours`, `RemoveEmptyFolders` |

## Command line

```powershell
AutomatedMaintenance.ps1 -ShowWindow            # open the maintenance window even if not due
AutomatedMaintenance.ps1 -TestTasks             # safe rehearsal: mock tasks, simulated shutdown, separate state
AutomatedMaintenance.ps1 -Diagnostic            # also print the log to the console
AutomatedMaintenance.ps1 -NoPopup               # hotkeys + schedule check only, no window
AutomatedMaintenance.ps1 -RegisterTask          # (elevated) create/update the logon task
AutomatedMaintenance.ps1 -WriteDefaultConfig    # write a complete config.json with all defaults
AutomatedMaintenance.ps1 -Worker TempCleanup -DryRun   # preview one task (also DriveOptimization, StoreUpdate, WindowsUpdate)
```

## Logs and troubleshooting

- `logs\maintenance.log`: one line per event - UTC time, session id, pid, level, component, event, message. A run is identified by its `sess=` id.
- Hotkeys missing → look for `Hotkeys |` lines; `AhkFound`, `Verified` or `AlreadyRunning` mean they are running.
- Started on 5.1 instead of 7 → `Host | HandoverFailed` explains why (missing, crashed or not ready in 45 s).
- A run cut off by a crash or power loss is recorded as *Interrupted* at the next start; its unfinished tasks are not re-run automatically.

## Code layout / porting

The script is organised in four layers (see the porting guide at the top of the file):
**1 CORE** (platform-neutral: logging, config, state, schedule, runner, worker protocol) ·
**2 PLATFORM: WINDOWS** (process launch, shutdown, scheduler, hotkeys, GUI) ·
**3 TASKS: WINDOWS** ·
**4 ENTRY POINT**.
A macOS/Linux version keeps layer 1 and re-implements layers 2-3 under PowerShell 7.
