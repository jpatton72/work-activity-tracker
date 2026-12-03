# Work Activity Tracker

A desktop app for logging work activity by category and getting monthly counts — with local-AI assists that turn a day's **sent Outlook mail** or a **voice memo** into draft activity records, an Outlook-based **interaction dashboard**, and an AI-drafted **FSE Weekly Status Report**. Everything runs **entirely on your own machine**.

## Features

- **Interaction dashboard** — reads your Inbox (and subfolders), Sent Items, and Calendar for a calendar week or month and charts who you worked with: one stacked bar per customer company, one per person you choose (e.g. your RSMs), one for all other DMP staff, and one for manually entered "Other Tasks". Each bar is split by the status report's Types — **Demo, Design Review, Discovery, Dealer Training, POC, Internal, Other** — categorized by the local model. Hover for counts; click any bar to see every interaction behind it and fix categories, quantities, descriptions, or add items by hand.
- **AI meeting notes** — if an AI notetaker emails your meeting notes into an Inbox subfolder (default **Meeting Notes**), the app reads them: each note is matched to its calendar meeting and supplies that meeting's category and summary, calls that weren't on your calendar are added from their notes, and action items and follow-ups feed the status report and Log entry ingest.
- **Fast manual logging** — pick an activity type, jot a note, save.
- **Monthly summary** — counts per activity type with at-a-glance bars.
- **Sent-mail ingest** — pull a chosen day's *sent* Outlook mail; a local model proposes activity records you review before saving.
- **Voice memos** — click record, describe what you did, click stop: the memo is transcribed locally (Whisper) and classified into proposed records for review. Audio never touches disk.
- **FSE Weekly Status Report** — the local model drafts every section of the report from the week's mail, meetings and notes (recap rows, a one-sentence summary, next week and two weeks out from your calendar, suggested risks/follow-ups). You review and edit, then it's written into your copy of the official template — dropdowns, tables and the gray Numbers formulas intact — saved with the standard file name, and opened in Excel.
- **Managed Ollama** — the app starts the Ollama server and downloads the model automatically, with progress shown in the UI. Install Ollama once; never touch it again.
- **Custom activity types, CSV export/import, editable records, dark mode.** No accounts, no cloud.

## Privacy design

- Mail, calendar and meeting notes are read through Outlook's **local object model** (the same mechanism a VBA macro uses) — no AI connector is attached to the mailbox. The dashboard reads received mail and meetings as well as sent mail; only short message excerpts (quoted history stripped) are kept, in a local cache file.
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

### Dashboard

Opens by default. Pick **Week** (calendar week, Monday–Sunday) or **Month** (calendar month); it opens on the current one and the arrows step back one period at a time. Meetings that haven't started yet aren't counted. The first time you view a period in a session, the app reads Outlook in the background — click **Refresh from Outlook** to re-read. Results are cached, so later refreshes only process new or changed items.

**What counts as one interaction**

| Source | Counted as | Included when |
|---|---|---|
| Email | One per **message** in the period — a 6-message thread is 6 interactions | You sent it, or someone sent it to you with you on the **To** line (not just CC), and it isn't bulk/automated |
| Meeting | One per occurrence (recurring series expanded) | You didn't decline it and it wasn't canceled; all-day events and attendee-less appointments are skipped |
| Meeting notes | Not counted on their own — they describe the meeting they belong to. A note that matches no calendar meeting (an ad hoc call) becomes **one meeting** | The note is in the meeting notes folder and is actually notes from a meeting (digests and account mail are ignored) |

**Which bars an interaction counts toward**

- **Customers** — every external person on From/To/CC or the invite, grouped by email domain (`mail.acme.com` and `acme.com` are the same company; Gmail-style addresses are per person). Threads or meetings touching more than 4 companies (mass mail, webinars) aren't credited per company.
- **Tracked people and Other – Internal** — internal people count only when **directly addressed**:
  - mail you sent → people on the **To** line (not CC/BCC)
  - mail you received → the sender, if you were on the **To** line
  - meetings → organizer and **required** attendees (not optional), and only for meetings of 10 people or fewer
  - distribution lists never count as a person
- One interaction can count on several bars (e.g. an email to a dealer with Jim on To counts for both).
- The model categorizes each email **thread** once and every message in it inherits that category (cheaper and more consistent); you can override any single message.
- Anything included but not tied to anyone (mail only to a DL, a 30-person all-hands) is listed under **"not tied to anyone — review"**, where you can assign it.

Automated senders (`noreply@`, `notifications@`…), mail with newsletter headers, auto-replies, and anything the model judges isn't a real interaction are left out or hidden (hidden items can be restored).

**Editing (click any bar)**

- Change an item's category, quantity, or description; **Move to…** another bar; **Hide** it. **Reset** undoes your edits to that item.
- Change a category's count directly — this adds a visible "count adjustment" entry rather than silently overwriting numbers.
- **Add** items by hand (e.g. phone calls). For **Other Tasks**, this is how you enter task quantities.
- Customer bars: **Rename / merge** (give two companies the same name to combine them) or **Ignore this company**.
- All edits are saved immediately to `~/.work-activity-tracker/dashboard.json` and survive refreshes.

**Settings** — tracked people (add an email if someone's Outlook name differs, e.g. "James" vs "Jim"), internal domains (default `dmp.com`), ignored domains/addresses, the meeting-size and companies-per-interaction limits, whether to include Inbox subfolders, and the meeting notes folder.

### Meeting notes (AI notetaker)

Set **Settings → Meeting notes folder** to the Inbox subfolder your notetaker's emails go into (default `Meeting Notes`; found at any depth under the Inbox — use a path like `Clients/Notes` only if the name isn't unique; leave blank to turn it off). On each refresh the app reads that folder for the period (plus one day, since notes for a late meeting arrive the next morning):

1. **Reads each note with the local model** — meeting title, date/time, attendees and their organizations, Type, a one-line summary, the outcome, action items (owner, task, due date) and dated follow-ups. The note's text comes from the email body or a `.docx`, `.txt`, `.md`, `.vtt`/`.srt` or `.pdf` attachment; long transcripts after the summary are dropped. Without the model, headings and bullets ("Summary", "Action items", "- Rob: send quote by 12/5") are parsed instead.
2. **Matches it to a calendar meeting** — by the start time the note states, the meeting title, and who attended. A note with no usable title goes to the meeting that ended just before it arrived.
3. **Uses it:**
   - The meeting's **category and summary come from its notes** (tagged "AI notes" in the drill-down, with the outcome and action items shown).
   - If the invite only lists DMP people (the customer joined by link), the **organizations named in the notes** become the meeting's customer.
   - A note that matches no meeting is added as **"Meeting from notes · not on calendar"**, dated when the note arrived.
   - **Status report:** the recap uses the notes' outcomes; action items become suggested **Risks / Follow-ups** (yours, or "ask" rows for someone else's), and dated follow-ups become suggested **Next Week / 2 Weeks Out** rows — all unticked until you tick them.
   - **Import → Pull sent mail and meeting notes** also proposes Log entry records from that day's notes.

Mail in the notes folder is never counted as email interactions, and notetaker bots on invites (Fireflies, Otter, Read.ai, Fathom, tl;dv and similar) never count as attendees or customers.

### Status report

Writes the **FSE Weekly Status Report** for a week (Monday–Sunday; it opens on the current week, ‹ goes back).

**First time:** open **Report settings** and set your name (used in the header and file name), your region, the report **template file** (the official `.xlsx` — it isn't part of this repo, and it's never modified), and the folder to **save reports in**. When a new template version comes out, just choose the new file.

**Each week:** click **Draft with AI**. The app reads Outlook for that week and your calendar for the two weeks after, then fills:

| Section | Where it comes from |
|---|---|
| This Week's Recap | The week's dashboard interactions (with your edits), meetings and their AI meeting notes, manual items and Log entry notes. The model merges duplicates, skips trivia, and keeps it to about 12 rows. **Dealer / Account** is the organization's actual name (dealer or end user). **Sales contact** is the tracked person on it (your RSMs), otherwise any other DMP person involved. |
| Summary | One sentence written by the model. |
| Numbers | Calculated by the template's own formulas from the recap rows; the tab shows the same counts live. **SE requests open** is typed by you. |
| Next Week / 2 Weeks Out | Meetings booked in those weeks, plus dated follow-ups from meeting notes (unticked). **Travel**: a street address or "City, ST" → Y; Teams/Zoom/Webex → N; anything else → TBD. |
| Risks / Follow-ups | Suggested from meeting-note action items, and from threads waiting on you (unanswered for a day) or on someone else (your question unanswered for two days). **Off until you tick them.** |

Edit anything — rows can be unticked, deleted or added — and edits save automatically. **Create report** writes `FSEStatusReport_<Name>_Week-<Monday>_v1_<today>.xlsx` into a year subfolder of your save folder (the version number goes up if that week already has a report), then opens it in Excel. Recap rows beyond the template's space are inserted with the same formatting, and everything below shifts down to match.

Without the local model (not installed or still downloading) the draft is built with keyword rules instead.

### Other tabs

- **Log an activity** — *Log entry* tab: choose a type, add a note, save.
- **Pull sent mail and meeting notes** — *Import* tab: pick a date, click *Run ingest*, review the proposals, import.
- **Voice memo** — *Import* tab: click *Record voice memo*, talk, click again to stop. The transcript is shown and the proposed records land in the same review list.
- **Records / types / CSV** — edit anything inline on *Records*; manage categories with *Manage types*; *Export CSV* and the *Import* tab round-trip your data.

## Files

| File | Purpose |
|------|---------|
| `tracker_app.py` | Desktop launcher and Python services (ingest, memo, report, dashboard bridge, Ollama supervisor). Main entry point. |
| `dashboard.py` | Dashboard engine: reads Inbox/Sent/Calendar and the meeting notes folder, groups and attributes interactions, links notes to meetings, categorizes them, stores edits. |
| `meeting_notes.py` | Meeting-note helpers: notetaker detection, text/attachment extraction, title cleanup, keyword parsing of summaries and action items. |
| `work-activity-tracker.html` | The app UI and all its logic. |
| `tests/` | Unit tests for the dashboard, meeting notes and status report with a fake Outlook object model (`python -m unittest discover -s tests`) — runs on any OS. |
| `sent_activity_ingest.py` | Reads Outlook Sent Items and classifies them with the local model. Also runnable standalone as a CLI. |
| `status_report.py` | FSE Weekly Status Report: drafts sections with the local model and writes them into the template. |
| `WorkActivityTracker.spec`, `build.bat` | PyInstaller packaging. |
| `tracker_server.py` | Legacy browser-mode launcher (ingest only; no memo/report/supervisor). |

## Configuration

Top of `sent_activity_ingest.py`: `MODEL` (default `gemma4:12b`), `BATCH_SIZE`, `BODY_MAX_CHARS`. Top of `tracker_app.py`: `WHISPER_MODEL` (default `small`; use `base` for faster/lighter transcription). Activity types are managed in the app UI and passed to the model automatically.

Dashboard options live in its **Settings** dialog. Lower-level knobs are at the top of `dashboard.py`: `DEFAULT_SETTINGS`, `CLASSIFY_BATCH` (interactions per model call), `MAX_RECIPIENTS` (messages with more recipients are treated as mass mail), `FREEMAIL` (domains keyed per person instead of per company).

Dashboard data lives in `~/.work-activity-tracker/`: `dashboard.json` holds your settings and edits (back this up); `dashboard-cache.json` holds extracted Outlook metadata and model results and can be deleted safely — the next refresh rebuilds it.

## Troubleshooting

- **"Ollama isn't running and couldn't be started"** — install Ollama from ollama.com, then restart the app. The supervisor finds it on PATH or in `%LOCALAPPDATA%\Programs\Ollama`.
- **COM / "Server execution failed" on ingest** — run from a non-elevated session with Classic Outlook open and loaded. New Outlook has no scripting access.
- **"Couldn't open the microphone"** — check Windows microphone privacy settings and that a mic is present; voice memos also require the `sounddevice` and `faster-whisper` packages (bundled in the packaged app).
- **First memo is slow** — it's downloading the speech model (one time). If your network blocks Hugging Face, run one memo from a network that doesn't, or pre-seed the model cache.
- **Model download stalls at launch** — corporate proxies can block Ollama's registry; pull once from a permitted network (`ollama pull gemma4:12b`).
- **App window never appears** — install Microsoft's Evergreen WebView2 Runtime.
- **Dashboard shows no meetings** — Outlook's calendar filter expects dates in the system's locale; the app sends US format (`MM/DD/YYYY`). On a non-US Windows locale, change `_ol_date()` in `dashboard.py` to match.
- **First month refresh is slow** — the first read of a period extracts every message; after that only new or changed items are read. Categorization speed depends on the model (CPU-only machines are much slower). Until the model is ready, categories are keyword guesses (tagged "keywords" in the drill-down) and are upgraded on the next refresh.
- **A colleague isn't getting their own bar** — add them in dashboard **Settings** (no one is tracked by default). If they still don't appear, their Outlook display name probably differs from what you typed (e.g. "James" vs "Jim"); add their email address too.
- **Template logo missing from created reports** — install Pillow (`pip install pillow`; it's in requirements.txt and bundled in the packaged app). Without it, openpyxl drops images when it saves.
- **"Couldn't write the file"** when creating a report — a report with that name is open in Excel. Close it, or create again (a new version number is used).
- **"Meeting notes folder … wasn't found"** — the name in dashboard **Settings** must match a folder under your Inbox (case doesn't matter; a plain name is found at any depth). If two folders share the name, give the path, e.g. `Clients/Meeting Notes`.
- **A note is attached to the wrong meeting, or shows up as "not on calendar"** — matching relies on the note's stated time, title and attendees. Use **Move to…**/**Hide** on the item; if your notetaker's subjects are just "Meeting notes", make sure it sends them soon after the meeting ends (that's how title-less notes are matched).
- **Company names look like "Acmesecurity"** — that's the domain-based fallback before the model suggests a proper name. Click the bar → **Rename / merge** to fix it permanently.

## License

[MIT](LICENSE)
