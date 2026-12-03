# Installing the Work Activity Tracker

This guide is for a **completely fresh Windows machine**. You do **not** need Python, pip, a command line, or any model commands — two installers and a double-click.

**What you need:** Windows 10 or 11, about 10 GB of free disk space (for the AI models), a network connection for the one-time downloads, Classic Outlook if you'll use the email ingest, and a microphone if you'll use voice memos.

---

## 1. Install Ollama (one time)

Go to [ollama.com](https://ollama.com), click **Download for Windows**, and run `OllamaSetup.exe`. It installs per-user — no admin rights needed, just next-next-finish. When it's done, Ollama sits in the system tray and starts automatically at login from then on.

Do this **first** so the app finds it on launch. (If you forget, the app will tell you "Ollama isn't installed" — install it and relaunch. No harm done.)

## 2. Download the app

Sign in to GitHub with an account that has access to this repository, open the repo's **Releases** page, and download the latest `WorkActivityTracker` zip.

## 3. Extract the zip — actually extract it

Right-click the zip → **Extract All** → choose a permanent folder (for example `C:\Users\<you>\WorkActivityTracker`).

This step matters: double-clicking the exe **inside the zip preview window will fail** in confusing ways. The exe must live in its extracted folder alongside its files.

## 4. Run WorkActivityTracker.exe

Double-click it. Do **not** right-click → "Run as administrator" — elevation breaks the connection to Outlook.

On the very first launch, Windows SmartScreen will likely show *"Windows protected your PC"* because the exe is unsigned. Click **More info → Run anyway**. That's a one-time prompt.

Tip for daily use: right-click the exe → **Send to → Desktop (create shortcut)**, or pin it to the taskbar.

## 5. Let the first launch finish setting up

Watch the status line on the **Import** tab. It will progress through:

> Ollama: starting… → downloading gemma4:12b (X%) → **Ollama: ready**

The model download is roughly **7–8 GB, one time only** — leave the app open and let it finish. If your corporate network blocks the download, run this first launch from a network that allows it (home, hotspot); after that, everything runs fully offline.

## 6. For the dashboard and email ingest: have Classic Outlook open

Open Outlook (the classic desktop app — not "New Outlook"), signed in and fully loaded, before launching the app (the Dashboard reads Outlook as soon as it opens) or clicking **Run ingest**. If Outlook shows a *"a program is trying to access…"* security prompt, allow it.

The first dashboard refresh for a period reads every message and meeting in it, so a 30-day refresh can take a few minutes the first time; after that it only reads what's new.

## 7. One-time setup inside the app

- **Dashboard → Settings:** add the people who should get their own bar (e.g. your RSMs). Check that the internal domain is right. If an AI notetaker emails your meeting notes into an Inbox subfolder, check that **Meeting notes folder** matches its name (default `Meeting Notes`).
- **Status report → Report settings:** set your name and region, choose the **FSE Weekly Status Report template** (.xlsx — get it from the team share; it isn't included with the app), and choose the folder to save reports in.

## 8. For the first voice memo: allow the microphone

If Windows asks, permit it (**Settings → Privacy & security → Microphone → "Let desktop apps access your microphone"**). The first memo also downloads the speech model (a few hundred MB, once) — so the first memo is slow, and every one after is quick.

---

## Daily use

Double-click the exe (Outlook open if you're ingesting email). That's it.

One expectation to set: on a machine without a decent GPU, the AI runs on CPU — everything works, but email ingest and memo classification take noticeably longer.

## If something goes wrong

See the **Troubleshooting** section of [README.md](README.md) — it covers the common cases (Ollama not found, Outlook/COM errors, microphone access, blocked model downloads, and the app window not appearing).
