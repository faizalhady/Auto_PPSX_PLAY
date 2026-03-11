# Production Slide Kiosk Watcher

A simple Windows kiosk watcher that monitors a folder (local or network share) for `.ppsx` files. When a new or updated `.ppsx` file is detected, it automatically launches it (preferably in fullscreen slideshow mode) and replaces the previous slideshow.

## Usage

From a Windows machine with Python installed:

```powershell
python watch_ppsx_kiosk.py --watch-dir "\\server\share\slides" --interval 5
```

### Optional arguments

- `--powerpnt "C:\Program Files\Microsoft Office\root\Office16\POWERPNT.EXE"`
  - Use a specific PowerPoint executable to launch the slideshow in `/s` (slideshow) mode.
- `--interval <seconds>`
  - Polling interval (default: 5 seconds).
- `--no-kill`
  - Do not kill existing PowerPoint processes when a new file is found.
- `--log <path>`
  - Write log messages to a file.
- `--verbose`
  - Enable debug logging.

## Notes

- If PowerPoint is not installed or cannot be found, the script falls back to opening the `.ppsx` file with the default registered handler.
- The script detects the newest `.ppsx` based on filesystem modification time.

---

✅ **Tip:** Run this script as a startup task or Windows Scheduled Task to keep it running on your kiosk.
