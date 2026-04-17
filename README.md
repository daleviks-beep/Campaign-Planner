# Sarthi Campaign Intake — Setup Guide

Streamlit app that collects campaign submissions from Bigul campaign managers and emails them to `growth@bigul.co` using the **locally installed Outlook** on the Windows machine.

## What it does

1. Campaign manager opens the app in a browser.
2. Fills a form: manager email, campaign name, channel, vendor, topic, objective, send date/time, priority, target segment, remarks.
3. Uploads the vendor report (CSV / XLSX).
4. Previews the exact email that will go out.
5. On confirm:
   - A local backup folder is saved at `./submissions/<submission_id>/` (metadata.json + original file).
   - Outlook composes and sends an email to `growth@bigul.co` with the file attached and a machine-readable JSON metadata block in the body.

The email subject follows a strict pattern: `[SARTHI-INTAKE] CS-YYYYMMDD-HHMMSS-XXX | <channel> | <date>` — so the downstream ingestion script can filter the inbox reliably.

## Prerequisites

- Windows machine (pywin32 is Windows-only).
- Microsoft Outlook installed and configured with the campaign manager's email account.
- Python 3.9 or later.
- Network access to the Bigul mail server from this machine.

## Install

Open **Command Prompt** in the `sarthi_intake` folder and run:

```
pip install -r requirements.txt
```

If `pip` is not recognised, use:

```
python -m pip install -r requirements.txt
```

## Configure

Open `app.py` in any text editor and edit the lists near the top:

- `CAMPAIGN_MANAGERS` — add every campaign manager in the format `"Display Name | email@bigul.co"`.
- `TOPICS` — add / remove topics.
- `OBJECTIVES` — add / remove objectives.
- `CHANNELS` — usually no edits needed.

**Important:** Keep topic and objective names in `snake_case` (lowercase with underscores). They become database values later, so consistency matters.

## Run

From the `sarthi_intake` folder:

```
streamlit run app.py
```

This opens the app at `http://localhost:8501`.

### Share with other managers on the same office network

When the app starts, Streamlit prints two URLs — a `Local` one and a `Network` one like `http://192.168.x.x:8501`. Share the Network URL with other managers on the same office network. They can open it in any browser on their own PC.

Caveat: the app will send email from the Outlook on the machine **where the app is running**, not the manager's own machine. For multi-machine use, each manager should run the app on their own Windows PC.

## How email sending works

The app uses `win32com.client` to talk to Outlook via COM automation. When the manager clicks Confirm & Send:

1. App loops over all Outlook accounts configured on the machine.
2. If one of them matches the `manager_email` entered in the form, Outlook sends **from that account**.
3. If none match, Outlook sends from the **default account** (a warning is shown).

Outlook sends asynchronously — once the app says "handed to Outlook for send", the mail is in Outlook's outbox. It will go out on Outlook's next send/receive cycle (usually seconds). Check the Outlook Sent folder to confirm.

## Local backup

Every submission is saved to `./submissions/<submission_id>/` on the machine where the app runs, regardless of whether the email send succeeds. This folder contains:

- `metadata.json` — the full form data
- The original uploaded file with its original name

If the email fails, the manager can manually forward the backup contents to `growth@bigul.co` later.

## Troubleshooting

**"pywin32 not installed"**
Run `pip install pywin32` and restart the app.

**"Outlook error: The operation failed"**
Usually means Outlook isn't running. Open Outlook first, keep it running in the background, then retry.

**Mail goes out from wrong account**
The email address entered in the form doesn't exactly match any account configured in Outlook on this machine. In Outlook go to `File → Account Settings → Account Settings` and check the SMTP address shown — it must match character-for-character.

**"A programmatic send warning" popup in Outlook**
Some locked-down corporate Outlook installations show a warning when a script tries to send email. Click Allow. If this is a persistent annoyance, IT admin can adjust the Programmatic Access settings in Trust Center, or whitelist this app via `ClickYes` / Outlook Security Policy.

**Row count shows -1**
The file isn't a standard CSV/XLSX or has unusual formatting. The file still gets sent — the ingestion job on growth@bigul.co will re-parse it. Only the preview count is affected.

**Streamlit says "address already in use"**
Another Streamlit app is running on port 8501. Run with a different port:
```
streamlit run app.py --server.port 8502
```

## Roadmap (what comes next)

This is **Step 3** of a 10-step Sarthi Communication Ledger build. Next steps once data starts flowing:

- Step 4: Formalize the vendor format registry (map each vendor's columns to a standard schema).
- Step 5: Build an email ingestion job on `growth@bigul.co` that reads `[SARTHI-INTAKE]` emails, extracts the JSON metadata block, pulls the attachment, and writes to the `comm_intake_staging` table in `sarthi_cdp`.
- Step 6 onwards: Normalization, event log, client summary, dashboards, gatekeeper.

## File structure

```
sarthi_intake/
├── app.py              # main Streamlit app
├── requirements.txt    # Python deps
├── README.md           # this file
└── submissions/        # auto-created; local backups land here
    └── CS-YYYYMMDD-HHMMSS-XXX/
        ├── metadata.json
        └── <original_vendor_file>
```
