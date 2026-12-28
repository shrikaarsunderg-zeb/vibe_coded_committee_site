# Committee Hub

A free, mobile-friendly committee task and meeting hub for 5 student squads (**Social Media**, **Academic**, **Sports**, **CR**, **Cultural**) and one **mentor**.

- **Front end:** Plain HTML, CSS, and JavaScript (no build step), hosted on GitHub Pages.
- **Back end:** Google Apps Script Web App bound to your private Google Sheet.
- **Database:** Google Sheet ID `1H7FbwGMJrqcPS6g6Rw3YycN6CiViERL4kivT90knhJk` (keep the Sheet **private**).
- **AI Parser:** Groq API (`https://api.groq.com/openai/v1/chat/completions`), defaulting to **`openai/gpt-oss-120b`** (because `llama-3.3-70b-versatile` was deprecated June 17, 2026 and shut down August 16, 2026 on Groq's free/developer tier).

---

## Setup Guide

### 1. Open Apps Script from your Google Sheet
1. Open your Google Sheet (`1H7FbwGMJrqcPS6g6Rw3YycN6CiViERL4kivT90knhJk`).
2. Click **Extensions → Apps Script**.

### 2. Paste `Code.gs`
1. Delete the starter code inside the Apps Script editor's `Code.gs`.
2. Paste the full contents of [Code.gs](Code.gs) and save (`Cmd+S` / `Ctrl+S`).

### 3. Add `GROQ_API_KEY` in Script Properties
1. Click the gear icon (**Project Settings**) on the left sidebar of Apps Script.
2. Under **Script Properties**, click **Add script property**:
   - **Property:** `GROQ_API_KEY`
   - **Value:** your Groq API key (never paste it into `app.js`, `Code.gs`, or git).
3. *(Optional)* Add `GROQ_MODEL` if you ever want to switch models (defaults to `openai/gpt-oss-120b`).
4. *(Optional)* Add `MEMBER_EMAILS_JSON` as a JSON map (e.g. `{"Aarav Mehta":"aarav@college.edu"}`) so daily reminders email individuals directly; otherwise a single digest goes to the script owner.
5. Click **Save script properties**.

### 4. Create Sheet tabs & seed accounts once
1. Return to the **Editor** view in Apps Script.
2. Select **`setupSheet`** from the function dropdown and click **Run** (approve permissions on first run). This creates all 8 tabs with bold Row-1 headers: `Accounts`, `Members`, `Meetings`, `Tasks`, `Announcements`, `Events`, `Notes`, `Log`.
3. Temporarily replace the 6 `'<PASTE_PASSWORD>'` placeholders inside `SEED_ACCOUNTS` **in the Apps Script editor only** (never commit plain-text passwords to git), save, select **`seedAccounts`**, and click **Run**.
4. Confirm the execution log prints only: `Seed complete`.
5. **Immediately delete** the entire `var SEED_ACCOUNTS = [ ... ];` constant from the Apps Script editor and save.
6. *(Optional)* Select **`installDailyReminderTrigger`** and click **Run** to enable daily email reminders for tasks due in the next 2 days.

### 5. Deploy the Web App
1. Click **Deploy → New deployment**.
2. Click the gear icon next to "Select type" and choose **Web app**.
3. Set:
   - **Execute as:** `Me`
   - **Who has access:** `Anyone` *(your Google Sheet stays private; login & token checks run inside `Code.gs`)*
4. Click **Deploy** and copy the Web App URL ending in `/exec`.

### 6. Connect `app.js`
1. Open [app.js](app.js) and verify `API_URL` at the top matches your deployed `/exec` URL.
2. Note: if you edit `Code.gs` later, create a new deployment version (**Deploy → Manage deployments → Edit → New version**) so changes go live.

### 7. Host on GitHub Pages
1. Create a GitHub repository and push **only** `index.html`, `styles.css`, `app.js`, `README.md`, and optionally `sample-notes/` (never push passwords or API keys).
2. On GitHub, open **Settings → Pages**.
3. Under **Build and deployment**, set **Source** to **Deploy from a branch**, pick `main` and `/ (root)`, then click **Save**.
4. Your app will be live at `https://<your-username>.github.io/<repo-name>/`.

---

## Testing the AI Parser
Five sample meeting notes are included in `sample-notes/`:
1. `01-general-committee-sync.txt` — tasks across all 5 squads, pinned announcement, events.
2. `02-relative-date.txt` — relative dates (`next Friday`, `tomorrow`, `in 3 days`, `this Wednesday`).
3. `03-ambiguous-date.txt` — ambiguous meeting date triggering the **Confirm date** prompt (nothing saved until confirmed).
4. `04-unmatched-name.txt` — unknown names routed to the **Unassigned** queue.
5. `05-questions-and-handovers.txt` — open questions (`question_flag = true`) and `name_variants` matching.

Run the local backend unit tests anytime with:
```bash
node test_backend.js
```
