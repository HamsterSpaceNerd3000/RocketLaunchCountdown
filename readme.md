# RocketLaunchCountdown — CustomTkinter rewrite

A single-process replacement for the DearPyGui application. Countdown, status, and concerns popouts are managed by the main application, with no separate scripts or frame-by-frame JSON state export.

## Install and run

Python 3.10+ required.

```bash
pip install -r requirements.txt
python main.py
```

The app reads/writes `~/Documents/RocketLaunchCountdown/config.json`, compatible with the original configuration keys. Google Sheets CSV export requires a sheet accessible via its export URL (public or otherwise authorized without an interactive login).

## Behavior

- Start accepts HH:MM:SS; hold pauses and resumes the timer. Holds below the configured minimum recycle the remaining countdown to that minimum.
- Auto-hold triggers once per countdown when the remaining time reaches the configured threshold.
- Scrub before T0 displays SCRUB; at/after T0 displays RUD.
- Status buttons cycle NO-GO → GO → N/A. Spreadsheet sync overrides manual status when enabled.
- Weather values of 60% or above are green; 45–59.999% amber; below 45% red.
- Use **Open Countdown**, **Open Status**, and **Open Concerns** for independent OBS-capturable windows. Closing them does not stop the countdown.
- All Tk widgets update on the GUI thread. A single background worker fetches sheet data and hands results back through a queue.

## Notes

CustomTkinter does not natively provide transparent window backgrounds for OBS; use window capture and OBS chroma key if needed. The original application's `countdown_state.json` is no longer generated because all windows share state directly. This project has been syntax-checked but not visually tested in a desktop environment.
