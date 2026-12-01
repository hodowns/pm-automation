# F51119 Status Report — Getting Your Edits to Save (Jonathan's Guide)

**Account:** City of Houston LCS — F51119
**Live report (edit here):** https://wwwin-github.cisco.com/pages/cx-usps-auto/status-report-presentation/

> **Status:** This guide covers the most likely reasons edits "don't save" on the live report. It is based on how the page is built; it has not yet been confirmed against your browser. Step 2 tells you exactly which cause you have.

---

## How saving works (30 seconds)

- The report is one web page. All the text lives in a single file, `data/F51119_state.json`, in the GitHub repo `cx-usps-auto/status-report-presentation`.
- When you edit, the page waits ~1 second, then **saves that file to GitHub using your personal token**. Without a valid token, nothing is saved anywhere.
- Every 30 seconds the page checks GitHub for changes made by someone else. If it finds some, a **refresh banner** appears.

## Step 1 — Use the right copy

Edit **only** the live link above.

| Copy | Does it save to GitHub? |
|---|---|
| Live link (`wwwin-github.cisco.com/pages/...`) | **Yes**, with a token |
| A `.html` file on your computer (`file:///...`) | **No.** Edits stay in your browser only |
| The PowerPoint backup | No (separate file; edit in PowerPoint) |

If you've been editing a downloaded or local `.html` copy, that is why nothing is showing up for anyone else.

## Step 2 — Check the sync indicator

On the live page, look at the small **status dot / label** in the top bar:

| Label | Meaning | What to do |
|---|---|---|
| **Synced** | Saved to GitHub | Nothing |
| **Saving…** | Save in progress | Wait a few seconds |
| **Unsaved** | Edit not saved yet | Wait; if it never changes, see "Error" |
| **Error** | The save was rejected | Go to Step 3 |
| **Conflict** | Someone saved at the same moment | Go to Step 5 |

If the page never shows **Synced** after you edit, your edits are not saving.

## Step 3 — Add your GitHub token (one time per browser)

A token popup ("GitHub Access Token") appears when none is saved or it was rejected. You can also open it from the page's token/settings button.

1. Go to **https://wwwin-github.cisco.com/settings/tokens**
   (or: wwwin-github.cisco.com → your profile picture → **Settings** → **Developer settings** → **Personal access tokens**).
2. Click **Generate new token (classic)**.
3. Name it (e.g. `status-report`), set an expiry, and tick the scope **`repo`**.
4. Click **Generate**, then **copy the token** (it starts with `ghp_`; it is shown only once).
5. On the live report, paste it into **Personal Access Token** and click **Save Token**.
6. Make one small edit and watch for **Synced**.

Notes:
- The token is stored **only in your browser**. Don't paste it into chat or email.
- If your Cisco GitHub requires it, click **Configure SSO → Authorize** next to the token.
- If the popup says **"Token rejected (401)"**, the token is wrong or expired; make a new one.

## Step 4 — Make sure you have write access to the repo

A valid token still can't save if your account can't write to the repo. If you stay on **Error** after Step 3:

- Ask Houston to confirm you are a collaborator with **Write** access on
  `cx-usps-auto/status-report-presentation`.
- Quick check: open https://wwwin-github.cisco.com/cx-usps-auto/status-report-presentation — you should see edit/upload options if you have write access.

## Step 5 — Editing at the same time as someone else

The whole report is saved as **one file**, so two people can overwrite each other.

- If you see a **Conflict** banner, someone else saved first. Click **Refresh/Apply** to load their version, then redo your last edit.
- If a **refresh banner** appears ("newer version available"), click it **before** you keep typing.
- Best practice when you're both in: **split the slides** (one person per initiative) and pause ~5 seconds after each edit until it shows **Synced**.
- If you need true simultaneous editing, use the **PowerPoint backup** on OneDrive (co-authoring) and have Houston bring changes back into the report afterward.

## Step 6 — If you see strange symbols (like `â` or `Ã¢`)

This was fixed on 12/1. If you still see them:

1. Hard refresh the page: **Ctrl + F5**.
2. If it persists, open the page in an **InPrivate/Incognito** window and tell Houston which line shows it.
3. Don't use "clear all site data" — that also deletes your saved GitHub token.

## Quick checklist

- [ ] I'm on the **live link**, not a local file
- [ ] I pasted my **token** (scope `repo`) and clicked **Save Token**
- [ ] The label shows **Synced** after an edit
- [ ] I have **write access** to the repo
- [ ] If **Conflict** / refresh banner → I refreshed before continuing

**Still not saving?** Tell Houston: (1) which label the sync indicator shows, (2) any popup text, (3) the exact time you made the edit.
