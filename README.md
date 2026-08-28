# Work Activity Tracker

A desktop app for logging work activity by category and getting monthly counts — with local-AI assists that turn a day's **sent Outlook mail** or a **voice memo** into draft activity records, and a one-click **DMP-format weekly report**. Everything runs **entirely on your own machine**.

## Features

- **Fast manual logging** — pick an activity type, jot a note, save.
- **Monthly summary** — counts per activity type with at-a-glance bars.
- **Sent-mail ingest** — pull a chosen day's *sent* Outlook mail; a local model proposes activity records you review before saving.
- **Voice memos** — click record, describe what you did, click stop: the memo is transcribed locally (Whisper) and classified into proposed records for review. Audio never touches disk.
- **Weekly report** — one click builds the standard DMP weekly report (.xlsx) from the week's records: header, activity summary, Highlights auto-filled and grouped by type, Mon–Fri daily breakdown, and the remaining sections laid out for manual completion. Opens straight into Excel.
- **Managed Ollama** — the app starts the Ollama server and downloads the model automatically, with progress shown in the UI. Install Ollama once; never touch it again.
- **Custom activity types, CSV export/import, editable records, dark mode.** No accounts, no cloud.

## Privacy design

- Sent mail is read through Outlook's **local object model** (the same mechanism a VBA macro uses) — no AI connector is attached to the mailbox.
- The language model (Ollama) and the speech-to-text model (faster-whisper) both run **offline on your machine**. Voice audio is processed in memory and never written to disk.
- Every AI-proposed record goes through a **review step** before it's saved.

This design is meant to respect environments that prohibit AI email connectors — but **confirm it against your own organization's policy** before relying on it.

## For end users (packaged app)

1. Install [Ollama](https://ollama.com) once (normal installer, next-next-finish).
2. Download the latest release zip from this repo's **Releases** page and unzip it.
3. Run `WorkActivityTracker.exe` (from a normal, non-elevated session, with Classic Outlook open if you'll use the ingest).

**Full step-by-step for a fresh machine** — SmartScreen, first-run downloads, mic permission, shortcuts — is in **[INSTALL.md](INSTALL.md)**.

First launch downloads the language model automatically (progress is shown in the app). The first voice memo also downloads the speech model. After that, everything is instant and offline.

## For developers (from source)

Requirements: **Windows**, **Classic Outlook** (not "New Outlook"), **Python 3.9+**, [Ollama](https://ollama.com) installed.

```
pip install -r requirements.txt
python tracker_app.py
```

The app supervises Ollama itself (starts the server, pulls `gemma4:12b` if missing). Launch from a **non-elevated** terminal so COM can reach Outlook.

### Building the distributable

```
build.bat
```

This runs PyInstaller with `WorkActivityTracker.spec` and produces `dist\WorkActivityTracker\WorkActivityTracker.exe`. Zip the whole `dist\WorkActivityTracker` folder and attach it to a GitHub Release (works on private repos; collaborators can download release assets).

## Usage

- **Log an activity** — *Log entry* tab: choose a type, add a note, save.
- **Pull sent mail** — *Import* tab: pick a date, click *Run ingest*, review the proposals, import.
- **Voice memo** — *Import* tab: click *Record voice memo*, talk, click again to stop. The transcript is shown and the proposed records land in the same review list.
- **Weekly report** — *Monthly summary* tab: pick any day in the target week and click *Generate report*. The first time, you'll be asked for the name to show in the report header (remembered afterward). The .xlsx saves to `~/activity-reports/` and opens in Excel.
- **Records / types / CSV** — edit anything inline on *Records*; manage categories with *Manage types*; *Export CSV* and the *Import* tab round-trip your data.

## Files

| File | Purpose |
|------|---------|
| `tracker_app.py` | Desktop launcher and Python services (ingest, memo, report, Ollama supervisor). Main entry point. |
| `work-activity-tracker.html` | The app UI and all its logic. |
| `sent_activity_ingest.py` | Reads Outlook Sent Items and classifies them with the local model. Also runnable standalone as a CLI. |
| `weekly_report.py` | Generates the DMP-format weekly report (.xlsx). |
| `WorkActivityTracker.spec`, `build.bat` | PyInstaller packaging. |
| `tracker_server.py` | Legacy browser-mode launcher (ingest only; no memo/report/supervisor). |

## Configuration

Top of `sent_activity_ingest.py`: `MODEL` (default `gemma4:12b`), `BATCH_SIZE`, `BODY_MAX_CHARS`. Top of `tracker_app.py`: `WHISPER_MODEL` (default `small`; use `base` for faster/lighter transcription). Activity types are managed in the app UI and passed to the model automatically.

## Troubleshooting

- **"Ollama isn't running and couldn't be started"** — install Ollama from ollama.com, then restart the app. The supervisor finds it on PATH or in `%LOCALAPPDATA%\Programs\Ollama`.
- **COM / "Server execution failed" on ingest** — run from a non-elevated session with Classic Outlook open and loaded. New Outlook has no scripting access.
- **"Couldn't open the microphone"** — check Windows microphone privacy settings and that a mic is present; voice memos also require the `sounddevice` and `faster-whisper` packages (bundled in the packaged app).
- **First memo is slow** — it's downloading the speech model (one time). If your network blocks Hugging Face, run one memo from a network that doesn't, or pre-seed the model cache.
- **Model download stalls at launch** — corporate proxies can block Ollama's registry; pull once from a permitted network (`ollama pull gemma4:12b`).
- **App window never appears** — install Microsoft's Evergreen WebView2 Runtime.

## License

[MIT](LICENSE)
