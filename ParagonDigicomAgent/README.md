# ParagonDigicom — Email Sending Agent

A web app that sends your proposal to recipients **one by one** from your own
**Outlook** account, with a visual dashboard: recipient **groups**, **drag-and-drop
Excel/CSV import**, live preview, per-recipient status, paced (spam-safe) sending,
pause/resume/stop, and a manual one-at-a-time mode.

It is a sibling of the `ProposalSendingAgent`, with three additions:

1. **Groups** — create groups and organise recipients into them; send a campaign to
   *All recipients* or to *one group*.
2. **Drag-and-drop import** — drop an Excel/CSV file with columns
   **Name, Service, Email, Contact** to import recipients into a group.
3. **Outlook sending** — emails go out from your Outlook / Office 365 mailbox.

> Defaults chosen (change if needed): Outlook is used via **SMTP + app password**
> (simplest, works for outlook.com and SMTP-AUTH-enabled M365 tenants). Each
> recipient belongs to **one group**. If your M365 tenant has SMTP AUTH disabled,
> you'll need the Microsoft Graph OAuth route instead — ask and I'll add it.

---

## 1. One-time setup — create an Outlook App Password

Outlook won't let an app log in with your normal password when 2FA is on. Create a
16-character **app password** (free):

1. Go to <https://account.microsoft.com/security> and turn on **Two-step verification**.
2. Open **Advanced security options → App passwords → Create a new app password**.
3. Copy the code it shows.

You'll paste that into the app's **App password** field (or set `SMTP_PASS` in `.env`).

> Business Microsoft 365 accounts: an admin may need to enable **Authenticated SMTP**
> (`SMTP AUTH`) for your mailbox in the Microsoft 365 admin center.

---

## 2. Run the app

This project is **fully self-contained** — it has its own virtual environment
(`.venv`) and does not depend on any other project.

**Easiest:** double-click **`run.bat`**. On first run it creates `.venv`, installs
the dependencies, and starts the app. Every run after that just starts it.

**Or from a terminal**, in the **`ParagonDigicomAgent`** folder:

```powershell
python -m venv .venv                      # first time only
.venv\Scripts\python -m pip install -r requirements.txt   # first time only
.venv\Scripts\python app.py
```

Then open **<http://127.0.0.1:5000>**.

> Requires Python 3.10+ installed and on your PATH (`python --version`). Nothing
> else is installed globally — all packages live inside this folder's `.venv`.

On first run it creates a local database (`outreach.db`).

### Login (fixed)

| Username | Password |
|----------|----------|
| `admin`  | `Paragon@2026` |

The password is stored **only as an irreversible, salted `scrypt` hash** — never in
plaintext. To change it, set `ADMIN_USERNAME` / `ADMIN_PASSWORD` (or
`ADMIN_PASSWORD_HASH`) in `.env`, or replace the hash in `app.py` (generate a new one
with `python -c "from werkzeug.security import generate_password_hash as g; print(g('NEW_PASS'))"`).

---

## 3. Use it

1. **Sidebar → Outlook account:** your Outlook email + app password (host/port are
   pre-filled for Office 365). Optionally set a Reply-To.
2. **Your details:** name, title, company — these fill the `[Your Name]`, `[Title]`,
   `[Company]` placeholders and the signature.
3. **Groups & import tab:**
   - **Create a group** (e.g. "Islamabad Clients").
   - **Drag & drop** your `.xlsx`/`.csv` file onto the drop zone (or click to browse).
     A group is **required** — pick an existing group or type a new group name first;
     the import is blocked until you do. The file must have columns
     **Name, Service, Email, Contact** (header row auto-detected; a headerless file is
     read positionally in that order). Duplicate emails are moved into the chosen group.
   - **Bulk delete:** in the Recipients tab, tick the checkboxes (or the header
     "select all") and click **🗑 Delete selected (N)** to remove many at once.
4. **Compose tab:** paste your subject + body (placeholders `[Name]`, `[Service]`,
   `[Contact]`, `[Your Name]`, `[Title]`, `[Company]`). Don't type a greeting — the
   agent prepends a formal one using the recipient name. Click **Save proposal**.
5. **Send to:** in *Campaign controls*, choose **All recipients** or a specific group.
6. Click **Send test email** to send one to yourself first.
7. Press **▶ Start auto-send.** Emails go out one at a time with a gap (default 20s)
   up to the daily cap (default 300/day). Use **Pause / Resume / Stop**, **Send next
   (manual)**, or the per-row **✉** at any time.

Progress, counts, and an activity log update live. Status is saved to `outreach.db`,
so **no recipient is ever emailed twice** — you can close the app and resume later.
Failed sends can be retried with **Reset failed → pending**.

---

## Sending limits & deliverability

- Outlook.com allows roughly **300 recipients/day**; Microsoft 365 up to ~**10,000/day**
  but with a **30 messages/minute** rate limit. The defaults (20s gap, 300/day cap)
  stay well clear. Adjust in the sidebar.
- Cold outreach has real spam risk. Keep the gap, send yourself a test first, and
  warm up with a smaller daily cap.
- Replies go to the **Reply-To** address if set, otherwise to your Outlook mailbox.

## Files

| File | Purpose |
|------|---------|
| `app.py` | Flask server, database, groups, Excel import, Outlook SMTP sender, API |
| `proposals.py` | Proposal renderer: greeting, formatting, placeholder substitution, HTML shell |
| `templates/index.html` | The web dashboard (recipients, groups & import, compose, preview, log) |
| `templates/login.html` | Admin login page |
| `outreach.db` | Auto-created local state (recipients, groups, status, settings, log) |
| `run.bat` | Double-click launcher (Windows) |

To start over from scratch, delete `outreach.db` and run again.
