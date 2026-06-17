# Work Activity Tracker

A lightweight desktop app for logging work activity by category and getting monthly counts — with an optional local-AI assist that turns a day's sent Outlook mail into draft activity records, **entirely on your own machine**.

Built for people who track recurring categories of work (support issues, sales assists, recurring calls, webinars, and so on) and need to report how many of each they handled per month.

## Features

- **Fast manual logging** — pick an activity type, jot a note, save.
- **Monthly summary** — counts per activity type with at-a-glance bars.
- **Editable records** — update any entry as ongoing issues evolve.
- **Custom activity types** — manage the category list from the UI.
- **CSV export / import** — round-trip your data; import doubles as a restore tool.
- **Local-AI ingest (optional)** — pull a chosen day's *sent* Outlook mail and have a local model propose activity records, which you review before saving.
- **Dark mode**, persistent local storage, no accounts, no cloud.

## How the AI ingest works (and why it's private)

The ingest reads your **Sent Items** for a day directly through Outlook's local object model — the same mechanism a VBA macro uses — and passes that text to a **local** language model running via [Ollama](https://ollama.com).

- No AI connector is attached to your mailbox.
- The email content never leaves your computer.
- The model runs offline on your own GPU/CPU.
- You always review the proposed records before anything is saved.

This design is meant to respect environments that prohibit AI email connectors — but **confirm it against your own organization's policy** before relying on it. Reading your own mailbox with a local script is different from an AI service integrating with your account, but only you can judge what your policy allows.

## Requirements

- **Windows** with **Classic Outlook** (the Win32 desktop app — *not* "New Outlook", which has no scripting access).
- **Python 3.9+**
- **[Ollama](https://ollama.com)** running, with a model pulled (default `gemma4:12b`):
  ```
  ollama pull gemma4:12b
  ```
- Python packages:
  ```
  pip install -r requirements.txt
  ```
- The desktop window uses the Edge **WebView2** runtime — preinstalled on current Windows 10/11. If the window never appears, install Microsoft's Evergreen WebView2 Runtime.

> The manual tracker (logging, summaries, import/export, dark mode) works on any OS by opening `work-activity-tracker.html` in a browser. The **AI ingest** features are Windows + Classic Outlook specific.

## Quick start

```
pip install -r requirements.txt
ollama pull gemma4:12b
python tracker_app.py
```

A native window opens. To pull sent mail, go to the **Import** tab, pick a date, and click **Run ingest** — review the proposed records, then import. Launch it from a **normal (non-elevated) terminal** with Classic Outlook open.

## Usage

- **Log an activity** — on the *Log entry* tab, choose a type, add a note, and save.
- **Review & edit** — the *Records* tab lists everything by day; edit or delete any entry inline. Filter by type or search notes.
- **Monthly counts** — the *Monthly summary* tab shows instances per type for the selected month.
- **Manage types** — the *Manage types* button adds or removes activity categories.
- **Import / export** — *Export CSV* saves your data; the *Import* tab loads a CSV for review. The ingest's `proposed-DATE.csv` files import cleanly, with the date read from the filename and duplicates flagged automatically.
- **Run ingest** — on the *Import* tab, pick a date and click *Run ingest* to pull and classify that day's sent mail.

## Files

| File | Purpose |
|------|---------|
| `tracker_app.py` | Desktop launcher (pywebview). The main entry point. |
| `work-activity-tracker.html` | The app UI and all its logic. Runs standalone in a browser for manual use. |
| `sent_activity_ingest.py` | Reads Outlook Sent Items and classifies them with the local model. Also runnable on its own as a CLI. |
| `tracker_server.py` | Alternative launcher that serves the app in your browser instead of a native window (no WebView2 needed). |

## Configuration

Edit the top of `sent_activity_ingest.py`:

- `MODEL` — the Ollama model (default `gemma4:12b`).
- `BATCH_SIZE` — emails per model call (default `10`).
- `BODY_MAX_CHARS` — how much of each email body is sent to the model.
- `ACTIVITY_TYPES` — used only when running the script standalone; the desktop app passes its own live type list automatically.

## Running the ingest standalone (CLI)

```
python sent_activity_ingest.py             # today
python sent_activity_ingest.py 2026-06-10  # a specific day (backfill)
```

This writes a digest plus a `proposed-DATE.csv` (to `~/activity-ingest/`) that you can import via the app's Import tab.

## Alternative: browser mode

If WebView2 isn't available, run the server launcher instead of the desktop app:

```
python tracker_server.py
```

It serves the app at `http://localhost:8765` and opens your browser. The Run button works there too.

## Troubleshooting

- **"Server execution failed" / COM errors on startup** — run from a non-elevated terminal (not "Run as administrator") with Classic Outlook open. COM can't bridge an elevated process to a normal-integrity Outlook.
- **New vs Classic Outlook** — the ingest needs Classic Outlook; New Outlook has no COM/VBA scripting.
- **Model returns empty / `done_reason: length`** — the prompt exceeded the model's context window. Batching (10 emails per call) handles this; lower `BATCH_SIZE` further if needed.
- **Wrong or empty results with multiple accounts** — the script reads the *default* account's Sent Items.
- **App window never appears** — install Microsoft's Evergreen WebView2 Runtime.

## License

[MIT](LICENSE)
