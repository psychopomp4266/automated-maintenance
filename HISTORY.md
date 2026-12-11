# Automated Maintenance Script - Project History

The complete story of this project: where it started, the plan, every stage of the build, the tests (with numbers), the bugs found along the way and how they were fixed, the decisions that shaped the current version, and what is still unverified.

Built 7-11 December 2026 in a series of sessions, working directly on the target Windows 11 machine.

---

## Contents

1. [Starting point](#1-starting-point)
2. [The specification and the plan](#2-the-specification-and-the-plan)
3. [Build timeline](#3-build-timeline)
4. [Testing: approach and numbers](#4-testing-approach-and-numbers)
5. [Bugs found and how](#5-bugs-found-and-how)
6. [Key decisions](#6-key-decisions)
7. [Architecture of the final version](#7-architecture-of-the-final-version)
8. [Quick Heal automation: how it was reverse-engineered](#8-quick-heal-automation-how-it-was-reverse-engineered)
9. [Incidents and side effects](#9-incidents-and-side-effects)
10. [Known limitations and what is not verified](#10-known-limitations-and-what-is-not-verified)
11. [Porting to macOS / Linux](#11-porting-to-macos--linux)

---

## 1. Starting point

The machine had a small hotkey setup:

| Item | State found |
|---|---|
| Scheduled task `AutoHotKeys` | at logon, highest privileges, `powershell.exe -NoExit -WindowStyle Hidden -File "C:\Scripts\AutoHotKey.ps1"` |
| `AutoHotKey.ps1` (≈490 lines) | found AutoHotkey v2, **killed and restarted** any running HotKey.ahk, showed a 10 s "Hotkeys enabled" popup with a Details table |
| `HotKey.ahk` (AutoHotkey v2) | 6 hotkeys: Win+LAlt+T/C/P (admin Terminal / cmd / PowerShell), LCtrl+LAlt+E (environment variables), LCtrl+LAlt+N (Notepad++), RCtrl+RAlt+T (Task Scheduler) |

Problems found during the first inspection:

1. The task pointed to `C:\Scripts\AutoHotKey.ps1`, but the files had moved to `C:\Scripts\Automation\` - the next logon would have failed (the running AutoHotkey was a leftover in memory).
2. `AutoHotKey.ps1` began and ended with markdown code fences (```` ```powershell ````) pasted in by mistake.
3. `$ScriptDir` was hard-coded to the old folder.
4. `-NoExit` left a PowerShell process running forever; the task's **72 h time limit** could kill it.
5. `DisallowStartIfOnBatteries = True` - on battery, the hotkeys would never start.
6. The script force-killed AutoHotkey on every run instead of reusing it.

## 2. The specification and the plan

The owner wrote a detailed specification (≈970 lines) for a unified **Automated Maintenance Script**: one Task Scheduler entry point; hotkeys at every logon; a persistent 24 h schedule based on the last *successful* completion; a GUI with a "Run All Tasks" master checkbox and five tasks (Windows Updates, Microsoft Store Updates, Drive Optimization, Temporary Files Cleanup, Quick Heal Performance Booster); Run / Run & Shutdown / Run & Restart / Skip; visible or background execution; a task state machine with timeouts, retries and safe cancellation (`C` skips countdowns, Ctrl+C cancels the current task, a separate Stop); first-class logging with rotation; crash recovery; and a 50-scenario test plan.

**Plan:** the owner asked for "baby steps", so the work was split into stages, each verified (tests + a real run through Task Scheduler) before the next:

1. New script + new task, hotkeys working → remove the old script and task
2. Persistent state and the "is it due?" check
3. Maintenance window (no execution yet)
4. Task runner with **fake (mock) tasks**
5. Real tasks one at a time, previews first
6. Log rotation, documentation

The original files were backed up before anything changed (scripts + exported task XML).

## 3. Build timeline

### Day 1 - 7 Dec: foundations

**Stage 1 - entry point, logging, hotkeys, task.** New `AutomatedMaintenance.ps1`: structured log (`UTC time | session | pid | level | component | event | message`), single-instance mutex, AutoHotkey detection via the hidden window AutoHotkey creates per script (works across elevation levels, unlike reading process command lines), reuse of a running instance, closing the legacy copy gracefully (`WM_COMMAND 65405` = AutoHotkey's own Exit). New task: Interactive + Highest, runs on battery, no time limit. Verified: old instance closed, new one started (pid 1636), second run reused it. The owner confirmed the hotkeys worked; the old script and task were removed.

**Stage 2 - state and schedule.** `state.json` with atomic writes (temp file → verify → `File.Replace`, `.bak` kept), corruption recovery (corrupt copy preserved, `.bak` restored), interrupted-session recovery, "due" computed only from `LastSuccessUtc` (exactly 24 h = due; future timestamps = due). 24 tests; the first run found 2 real bugs (§5 #1, #2).

**Stage 3 - maintenance window.** Due → full window stays open; not due → small notice with 10 s countdown, Run Anyway, Skip. Master checkbox kept in sync with a guard flag. Found and fixed: an empty selection crashed the click handler; a window launched from a hidden process was invisible; Windows refused to bring it to the front (§5 #3-5). The owner click-tested it.

**Stage 4 - task runner.** Each task runs as a **separate child process**; the GUI drives a non-blocking state machine from a 300 ms timer. Workers report through a JSON-lines status file and watch a cancel file; timeouts → cancel → grace period → kill of the *verified* process tree only. 19 runner tests with real processes; a driven GUI run showed live progress, retry countdown and a hung mock task force-stopped together with its child.

**Stage 5a - Temporary Files Cleanup.** Only folders literally named `Temp`/`Tmp`, files older than 72 h, skips locked/read-only files, never follows junctions, writes an audit list. A fixture with a junction to a "victim" folder proved the junction is not followed. Real preview: **1 file older than 3 days (0.1 MB), 749 recent files kept**; `C:\Windows\Temp` needs admin.

### Day 2-3 - 8-10 Dec: real tasks

**Stage 5b - Drive Optimization.** The owner asked for *all* volumes including hidden ones (as in Optimize Drives' advanced view). Inventory: C: (NVMe SSD), D: and E: (SATA SSD), plus two hidden volumes - Recovery (NTFS, 0.8 GB) and EFI System (FAT32, 0.2 GB): **5 volumes, all SSD → ReTrim**. Uses `defrag.exe <volume> /O` (same engine and policy as Optimize Drives). Verified for real: both hidden volumes optimized (exit 0); cancelling a ReTrim of C: after 5 s left nothing running (`defrag C: /T` → "no operation in progress").

**Visible tasks in Windows Terminal.** The owner preferred their Win+Alt+T look over the classic blue console. `wt.exe` only relays the request and exits, so workers now report their own PID in a "start" record and the runner attaches to it; if Terminal does not start the worker within 20 s, it falls back to a console window (the first version of that fallback relaunched every 3 s - §5 #8).

**Stage 5c - Microsoft Store Updates** via `winget upgrade --source msstore`. Preview found **1 update: PowerToys (Preview) 0.102.2933 → 0.102.3101**. The real run was stopped on the owner's request mid-install, which left PowerToys half-updated (§9) - that led to **per-task cancel grace periods** and "let the current app finish" on cancel.

**Stage 5d - Quick Heal Performance Booster** - no command line, no accessibility interface; automated with OCR + window messages (§8). Four live tests passed (preview, script cancel, user cancel, full boost) after three rounds of fixes. At the owner's request Quick Heal's window now closes itself when done.

**Stage 5e - Windows Updates** via the Windows Update Agent COM API in a background STA runspace, one update at a time. Real preview: **KB5143579 (2026-12 Security Update)**, "max download 92,832 MB" (the API's maximum for all payload variants; the real download is much smaller - the label says so).

**Log rotation.** Over 10 MB → Archive / Compress & clear / Postpone 7 days (60 s without an answer = Archive); archives with CRITICAL events are protected for 30 days.

### Day 4 - 11 Dec: feedback, simplification, portability

**End-to-end run by the owner** surfaced three issues: long progress lines did not wrap in the terminal (they were truncated to the window width), C / Ctrl+C seemed not to work in Windows Updates (Ctrl+C waited for the minutes-long search to finish), and the window did not close by itself after a run. Fixed: wrapped redraw, immediate cancel during search/download (only an *install* is waited for), 30 s auto-close with Keep Open. A key-injection helper was written so C and Ctrl+C could be tested as real keystrokes.

**Single file.** The owner asked whether everything could live in one file. Workers became functions in the same script (each task process = the script started with `-Worker <name>`), the Windows Update engine and the mock worker were embedded, runtime data moved to `%LOCALAPPDATA%\AutomatedMaintenance`, the hotkeys were embedded and generated to that folder. The folder shrank to the script + `logs\`; development files went into a zip.

**Order and no console flash.** Temp cleanup moved to the end. The blue PowerShell window at logon came from `-WindowStyle Hidden` (it hides the console *after* it appeared); the task now starts PowerShell through `conhost.exe --headless`. Measured: across the first 8 s of a real task start, **0 console windows**; the script's window appeared at **3.0 s**.

**PowerShell 7 updated** from 7.7.0 to 7.7.1 (the update popups). Side effect: the long-running tool shell of the session was the old 7.7.0 binary from a versioned Store folder that the update removed - every later PowerShell call failed, and the rest of the work went through Git Bash → Windows PowerShell 5.1. That is also why the task uses the *stable* `WindowsApps\pwsh.exe` alias path.

**config.json + layers.** The owner wanted user settings separated from code and the code organised for a future macOS/Linux port:
- every setting - including the **hotkeys as data** - is in `config.json`; the AutoHotkey file is generated from it and AutoHotkey reloads when it changes; `-WriteDefaultConfig` writes a complete file;
- the script was reorganised into **4 layers** with a porting guide; the move was verified mechanically (**140 top-level statements byte-identical** before and after);
- **PowerShell 7 as main host with a 5.1 failsafe** (the owner's refinement): the task always starts Windows PowerShell 5.1, which hands over to PowerShell 7 and waits for a "ready" signal; if PowerShell 7 is missing, crashes or is not ready within 45 s, 5.1 carries on. Quick Heal declares `Runtime = WindowsPowerShell` because its OCR needs WinRT.

Real verification through the scheduled task: normal start → handed over to **PowerShell 7.7.1**, notice after **4.5 s**; simulated broken PowerShell 7 → failsafe to 5.1, hotkeys reloaded from config (old pid → new pid), notice after **6.9 s**; **0 console windows** in both. The owner also tested **Run & Restart** for real: the PC rebooted (06:32 UTC), ≈27 s after the countdown was skipped.

**Repository.** Script and config pushed to a private GitHub repository with this history and a README; the local folder keeps only `AutomatedMaintenance.ps1`, `config.json` and `logs\`.

## 4. Testing: approach and numbers

**Approach.** A self-contained test script (no Pester - the built-in Pester 3.4 is too old) that dot-sources the main script (a guard makes dot-sourcing load functions without running anything), redirects state/log/config to a temp folder, and uses **mock workers, mock `defrag`, mock `winget` and a mock Windows Update engine**, so no test changes the system. Visible-mode tests (opt-in) open real Windows Terminal tabs; keystroke tests type real C / Ctrl+C into a task's console (`WriteConsoleInput` / `GenerateConsoleCtrlEvent` from a helper process). Every stage was additionally checked through the real scheduled task and, where safe, with real previews.

**Growth of the suite** (passing tests; 5.1 / 7 where they differ):

| Stage | Tests |
|---|---|
| State + schedule | 24 |
| Maintenance window | 36 |
| Task runner | 55 |
| Temp cleanup | 59 |
| Drive optimization | 66 → 67 |
| Windows Terminal tabs (+3 visible) | 71 |
| Store updates | 75 |
| Windows Updates + grace | 82 |
| Log rotation | 88 |
| Auto-close + keystroke tests | 97 / 90 |
| Single file (after merge) | 97 / 90 |
| config.json, hotkeys-as-data, runtimes, failsafe, entry-point guard | **105 / 99** (final) |

**Selected measurements**

| What | Result |
|---|---|
| Concurrent logging before the fix | 22 of 600 lines lost (4 processes × 150) → 0 after |
| Key tests | C skipped a 30 s countdown in 6.1 s; Ctrl+C during a 90 s blocking update search stopped in ≈1 s (12 s incl. setup and the tab's 5 s close countdown) |
| Window | 1248×904 px at 125 % scaling on a 1080p screen (fits); 5 task rows |
| Startup (scheduled task) | window at 3.0 s (5.1 only), 4.5 s (hand-over to 7), 6.9 s (failsafe after a crashed 7) |
| Quick Heal boost | first full boost ≈3.5 min; later boosts 83-123 s; cancel sequence 17 s |
| Worker start (single file) | ≈1.3 s per task process |
| Keystroke tests after final fix | 3 consecutive runs × 4 tests, 12/12 passing |

**Final state of the code:** 4,515 lines, 244 KB, 102 top-level functions (158 including nested), 23 settings + 5 task sections + 6 hotkeys in `config.json`.

## 5. Bugs found and how

| # | Bug | Found by | Fix |
|---|---|---|---|
| 1 | Every saved state was read back as **corrupt**: `$Value.Value` on a `[Nullable[DateTime]]` parameter (PowerShell unwraps it) | first state tests | cast instead of `.Value` |
| 2 | Concurrent log writes lost 4 % of lines (append mode is not atomic across processes) | concurrency test | named mutex around each write |
| 3 | Run with nothing selected crashed the click handler (empty pipeline → `$null.Count`) | GUI test | `@(...)` wrapping |
| 4 | Window "shown" but **invisible**: a process started hidden applies SW_HIDE to its first window | screenshot check | explicit ShowWindow on Shown |
| 5 | Window could open **behind** other apps (background processes may not take focus) | screenshot showed another app on top | stay TopMost until truly foreground |
| 6 | **Every real `defrag` run reported failed**: `Start-Process -PassThru` in PS 5.1 loses ExitCode unless `.Handle` is read early | mock-defrag test | read `.Handle` right after start (also fixed in two other places) |
| 7 | Selecting a hidden volume by GUID silently matched nothing when backslashes were mis-escaped | real elevated run | match on the `Volume{GUID}` part only |
| 8 | Windows Terminal fallback **relaunched the task every 3 s** (stale "awaiting start" flag) | visible test + reproduction | clear the flag for every non-Terminal launch; test requires exactly one fallback |
| 9 | Retryable Windows Update errors never matched: `0x8024402C` is a **negative Int32** in PowerShell | review + test | normalise all HRESULTs the same way |
| 10 | A real Windows Update preview would crash: `Measure-Object -Property` on hashtables | mock-engine test | sum values explicitly |
| 11 | After a cancel the worker's own summary was replaced by "Cancelled (User)" | cancel test | keep the worker's detail, append the reason |
| 12 | Quick Heal worker died at load: WinRT `Windows.Globalization.Language` type not loaded; load errors produced no result | live test | load the type; report load failures as a result |
| 13 | Cancel just after "Boost" left Quick Heal **running**; a blind re-click on "Boost" would have hit **Pause** (same spot) | live test | re-read the screen before any retry; cancel handling from the Boost click on |
| 14 | A finished boost was reported **failed**: Quick Heal briefly shows the idle page before "Good Job!" | live test + screenshot | wait for "Good Job!" or accept per-item green ticks |
| 15 | Worker **hung** for minutes: `PrintWindow` blocks if the target UI thread is busy | live test timestamps | capture on a thread with a 3 s timeout; skip if not responding |
| 16 | Long progress lines were **truncated** (looked like "no wrap until resize") | owner's run | redraw as a block of wrapped rows |
| 17 | Ctrl+C in Windows Updates waited for the whole search | owner's run | immediate stop during search/download |
| 18 | With **no config.json**, hotkeys were returned before normalisation → AHK generation would crash | new test | normalise on every return path |
| 19 | .NET (Core) rounds 592.5 → 592, .NET Framework → 593 (workers now run on both) | PS 7 test run | explicit `MidpointRounding.AwayFromZero` |
| 20 | **Every start exited as "duplicate instance"**: a patch glued `$haveLock = Enter-SingleInstance` onto the end of a comment line | real scheduled-task run (tests do not execute the entry point) | fixed + new static test asserting the entry point really calls each step |

Tooling pitfalls hit along the way (not bugs in the product, but they cost time): a helper named `R` is PowerShell's alias for `Invoke-History`; variable names are case-insensitive (`$Old` clobbered `$old`, `$root` clobbered `$Root`); `-not [IntPtr]::Zero` is `$false`; literal `` `n `` written instead of a newline twice; `Select-String -Path` on a missing file is a *terminating* error in 5.1; `powershell -Command -` silently drops lines after a multi-line block; Git Bash starts programs with Ctrl+C ignored and children inherit it (made one keystroke test fail until the suite cleared the flag); the `WindowsApps\pwsh.exe` alias launches the real process under a different PID.

## 6. Key decisions

| Decision | Alternatives considered | Why |
|---|---|---|
| One task processes = separate child processes, GUI timer drives a state machine | run tasks in-process / in runspaces | killable, isolatable, Visible terminals possible, GUI never blocks |
| Status via JSON-lines file + cancel file | named pipes, stdout parsing | survives Terminal hosting, trivially debuggable, works for any host |
| "Due" only from the last **successful** run | last run / last prompt | a failed or skipped run must not postpone maintenance |
| Mock tasks first, real tasks one by one with previews | build everything at once | every real task touches the system; previews and mocks made each step safe |
| Windows Terminal tabs for Visible tasks, console fallback | classic console only | the owner's preferred look; fallback keeps it robust |
| Per-task cancel grace (WU 15 min, Store 10 min, Quick Heal 60 s) | one global 15 s | an install must never be killed half-way (learned from the PowerToys incident) |
| Quick Heal via OCR + posted clicks with verify/retry | fixed coordinates, real mouse | the UI exposes nothing else; OCR survives layout shifts; posted clicks do not steal the mouse |
| Single file, workers as functions, `-Worker` relaunch | separate worker files | the owner wanted the cleanest folder; behaviour unchanged |
| `conhost --headless` launch | `-WindowStyle Hidden`, VBS/mshta wrappers | the only clean way to have no console flash, no extra files |
| config.json with everything, hotkeys as data | settings at the top of the script | separates user data from code; also removed the duplicated hotkey table |
| 4 layers + porting guide | separate modules | keeps one file while making a macOS/Linux port a matter of rewriting two layers |
| PowerShell 7 main host, **5.1 launcher with failsafe** | 7 only / registration-time choice | cross-platform runtime, but a broken PowerShell 7 must never cost a logon (the owner's call) |
| Private GitHub repo; docs only on GitHub | docs in the folder | folder stays minimal |

## 7. Architecture of the final version

```
Logon → Task Scheduler → conhost --headless → Windows PowerShell 5.1 (launcher)
          └─ PreferredHost=PowerShell7 → start pwsh 7 → wait for "ready" (≤45 s)
                ├─ ready  → launcher exits, pwsh 7 continues
                └─ failed → launcher continues itself (failsafe)
Main flow: lock → log → config → state (+ crash recovery) → hotkeys (generate AHK, reuse/reload)
           → due? → notice or maintenance window → runner → state → exit (hotkeys keep running)
Runner:   per task: Validating → Starting → Running → [CancellationRequested → Cancelling]
          → exactly one of Succeeded | Failed | TimedOut | Skipped | Cancelled
          each task = this script with -Worker <name> (Windows Terminal tab, console or hidden)
```

Layers in `AutomatedMaintenance.ps1`: **1 CORE** (logging, config, state, schedule, single instance, runner, worker protocol, mock worker) · **2 PLATFORM: WINDOWS** (admin check, host hand-over, worker launch, process-tree stop, shutdown, Task Scheduler registration, AutoHotkey, Windows Forms GUI) · **3 TASKS: WINDOWS** (catalog, dispatch table, five workers) · **4 ENTRY POINT**.

## 8. Quick Heal automation: how it was reverse-engineered

- No CLI: PC Tuner is a set of DLLs loaded by the UI process `scanner.exe`; the only standalone tool is a defragmenter.
- The UI is rendered by the **Sciter** engine (window class `H-SMILE-FRAME-DC`); UI Automation sees **0 elements**, even elevated.
- Method: `PrintWindow` capture → **Windows OCR** (`Windows.Media.Ocr`, Windows PowerShell 5.1 only) → posted `WM_LBUTTONDOWN/UP` messages, everything in the window's logical 950×655 coordinate space.
- Calibration runs (real boosts, approved by the owner) established: navigation PERFORMANCE → "pc Tuner" (OCR lowercases it) → the **›** arrow of the Performance Booster row (clicking the text does nothing); checkbox state from the dark pixels inside the box (≈16 ticked, 0 empty); buttons OCR as "00 Pause" / "X Cancel"; Pause turns into Resume at the same spot; Cancel asks "Do you want to stop this process?" (Yes/No); Yes shows "Scanning Interrupted !" with an OK that OCR reads as **"0K"** (it closes itself after ≈20 s); completion = "Good Job!" with a green tick per item, preceded by a brief flash of the idle page.
- Sciter occasionally ignores a first click, so every click is verified and retried - but only after re-reading the screen, because Boost and Pause occupy the same spot.

## 9. Incidents and side effects

- **Real Quick Heal boosts during calibration** (approved by the owner): disk, registry and browsing-traces cleanup ran several times; a defragmentation was scheduled for the next reboot. One checkbox (Traces Cleanup) was toggled off by a test and immediately restored.
- **PowerToys (Preview) half-updated**: the real Store update was cancelled on request during the install. Files stayed at 0.102.2933 with an extra 0.102.3101 uninstall entry; PowerToys was closed. The owner finishes it manually. Consequence: installs are now never interrupted by a cancel.
- **Console windows flashed** during one test run because of bug #8 (harmless mock tasks).
- **One UAC prompt went unanswered** while the owner was away; the checks were redone through the scheduled task (which already runs elevated) instead.
- The development archive (tests, calibration screenshots, original scripts) was later deleted by the owner; it remained in the Recycle Bin and was copied out temporarily to re-run the tests.

## 10. Known limitations and what is not verified

- Quick Heal: depends on its current UI; a redesign needs a new calibration. Needs English Windows OCR and admin. Its Defragmenter only schedules a defrag at the next reboot.
- Store updates: only apps winget can match to an msstore id; inbox apps update through the Store itself.
- Windows Update preview shows the maximum download size, which overstates the real download.
- Pausing a Quick Heal boost does not pause the task's 45 min timeout.
- A forced kill or power loss can lose at most the in-progress step; state is written atomically after every transition.
- **Not verified end-to-end:** a full real Windows Update install; a completed real Store update; **Run & Shutdown** for real (Run & Restart was verified); a genuine logon (all checks used Task Scheduler's "run now", which is the same action). The final test suite is not stored in the repository.

## 11. Porting to macOS / Linux

PowerShell 7 runs on both, so **layer 1 stays as it is** (its tests already pass on PowerShell 7). Re-implement the layer-2 functions with the same names: Task Scheduler → launchd LaunchAgent / systemd user unit; AutoHotkey → Hammerspoon or skhd / desktop shortcuts or sxhkd; Windows Forms → another toolkit or a local web page; process launch / kill / shutdown → `pwsh`, `ps`/`kill`, `shutdown`; the 5.1 hand-over is not needed. Replace layer 3 with that platform's tasks (`softwareupdate`, `brew`/`mas`, `apt`/`dnf`/`flatpak`, `fstrim`, cache cleanup) using the same worker protocol. `config.json` keeps its structure; the Windows-specific keys change meaning or become unused.
