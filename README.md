# Outlook long-running session scanner

This folder contains a small Windows-friendly Python script that connects to Outlook and scans a folder named "Long Running Active Sessions" (or a custom path) for mail items, then exports the results to CSV.

## Requirements

- Windows with Outlook installed
- Python 3.9+
- `pywin32`

## Install

```powershell
cd C:\Users\muni.tharun\Documents\outlook_long_running_agent
py -m pip install -r requirements.txt
```

## Run

```powershell
py scan_long_running_sessions.py
```

You can also target a different folder name or a specific path:

```powershell
py scan_long_running_sessions.py --folder "Long Running Active Sessions" --output sessions.csv
py scan_long_running_sessions.py --folder-path "Personal Folders\My Folder\Long Running Active Sessions"
```

## Notes

- Outlook may prompt for permission the first time the script connects.
- The script exports the following fields to CSV: subject, sender name, sender email, received time, conversation topic, categories, entry ID, and a body preview.
