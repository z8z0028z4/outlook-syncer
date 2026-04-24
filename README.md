# Outlook Multi-Sync

Windows desktop utility for backing up Outlook folders into Markdown files, with both event-driven monitoring and deep folder mirroring for Obsidian or other local vaults.

The app has two modes:

- `Simple Monitor`: export new mail from a selected PST/store into Markdown files
- `Dynamic Mirror`: periodically deep-sync an Outlook account folder tree into a local mirror

This repository now includes health probes and durability tools for diagnosing Outlook COM/MAPI stability during long-running sync sessions.

## Features

- Tkinter GUI with tray support
- One-off sync and scheduled/background sync
- Real-time mailbox monitoring for new items
- Deep folder mirroring for an Outlook account root
- Attachment export into local `attachments/` folders
- MAPI health checks before Dynamic Mirror sync cycles
- Resource logging per sync cycle: handles, memory, and thread count
- Read-only diagnostics for account/folder access and repeated MAPI probe runs

## Requirements

- Windows
- Installed Outlook desktop application with an accessible profile
- Python 3.10+ recommended

Install dependencies:

```bash
pip install -r requirements.txt
```

## Main Files

- `outlook_monitor.py`: main GUI app
- `run.bat`: launches the GUI with `pythonw`
- `quick_test.py`: quick MAPI health check
- `mirror_account_probe.py`: read-only probe for the configured Dynamic Mirror account
- `mapi_durability_probe.py`: repeated MAPI health checks with CSV output
- `test_mirror_core_lifecycle.py`: regression tests for Dynamic Mirror lifecycle and health-gating logic
- `test_resource_usage.py`: live resource diagnostic script for Outlook COM access

## Usage

Launch the app:

```bash
python outlook_monitor.py
```

Or double-click `run.bat`.

### Simple Monitor

1. Choose an output directory.
2. Optionally choose a PST file.
3. Select mode:
   - `realtime`: monitor for new items
   - `daily`: run one export pass at a configured time
4. Start monitoring.

### Dynamic Mirror

1. Open the `Dynamic Mirror` tab.
2. Set `Local Mirror Root Path`.
3. Set `Outlook Account Email` to the Outlook root folder/store name, for example `you@company.com`.
4. Click `Sync Now (Once)` for a one-off sync.
5. Click `Start Auto-Sync (Every 5 mins)` for periodic sync.

Dynamic Mirror protections added in this repo:

- only one sync can run at a time
- auto-sync start is idempotent
- stop waits for the current cycle to unwind
- MAPI health is checked before each cycle
- Windows probe subprocesses are launched hidden, so the health check should not flash a cmd window

## Diagnostics

### Quick MAPI health check

```bash
python quick_test.py
```

Expected healthy result:

```text
MAPI connection OK - Outlook is healthy!
```

### Read-only account probe

Validates that the configured Outlook account root, child folders, and item counts are readable without modifying the local mirror:

```bash
python mirror_account_probe.py --max-folders 10
```

### Durability probe

Runs repeated `quick_test.py` checks and writes a CSV for trend analysis:

```bash
python mapi_durability_probe.py --cycles 12 --interval 300 --timeout 20
```

Example output:

```text
[1/12] exit=0 elapsed=0.84s handles=181 memory=22.2MB threads=4 :: MAPI connection OK - Outlook is healthy!
```

CSV output is ignored by git via `.gitignore`.

### Dynamic Mirror resource logs

Dynamic Mirror emits per-cycle logs such as:

```text
[Mirror] Resource snapshot [before sync] cycle=28: handles=303, memory=46.2MB, threads=4
[Mirror] MAPI health check OK in 1.0s: MAPI connection OK - Outlook is healthy!
[Mirror] Sync completed.
[Mirror] Resource snapshot [after release] cycle=28: handles=309, memory=46.3MB, threads=6
[Mirror] Resource delta cycle=28: handles=+6, memory=+0.1MB, threads=+2
```

The most important number is the trend in the `before sync` snapshots across many cycles. If those baseline values stay roughly flat, the app is releasing resources normally.

## Tests

Run regression tests:

```bash
python -m unittest discover
```

Syntax check:

```bash
python -m py_compile outlook_monitor.py test_mirror_core_lifecycle.py mapi_durability_probe.py mirror_account_probe.py
```

## Notes

- `config.json` is local-only and ignored by git.
- `.omx/`, probe CSV files, and other machine-local artifacts are ignored by git.
- This project is Windows/Outlook specific because it depends on `pywin32` COM access.
