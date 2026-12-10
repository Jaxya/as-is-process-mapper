# Builder Tracker: setup and use

Builder Tracker helps learners plan an AI build (scenarios, use case, process map, AI brainstorm prompt, three build levels) and send checkpoint updates. The trainer sees everyone on one board, with help requests and Red first.

It is one web page (GitHub Pages) plus one Google Sheet with an Apps Script backend. One backend serves every training you run. Each training gets its own tab in the Sheet.

## One-time setup (about 5 minutes)

1. Open **sheets.new** to create a blank Google Sheet. Name it "Builder Tracker".
2. Go to **Extensions → Apps Script**. Delete what's there and paste in everything from `Code.gs`.
3. Change `CHANGE_ME` to your trainer password. Change it **only in the Apps Script editor**, never on GitHub. Press **Save**.
4. Click **Deploy → New deployment**, then the gear icon → **Web app**. Set **Execute as: Me** and **Who has access: Anyone**. Click **Deploy** and approve the Google permissions (Advanced → Go to project).
5. Copy the **Web app URL** (it ends in `/exec`). In `index.html`, replace `PASTE_WEB_APP_URL_HERE` with it.

After any later change to `Code.gs`: **Deploy → Manage deployments → pencil (Edit) → Version: New version → Deploy.** The URL stays the same.

## For each new training (about 2 minutes)

1. Open the page and click **Trainer**. Sign in with your password.
2. Press **New training** and fill in:
   - **Title**, shown as the page heading for learners.
   - **Training code**, which goes in the learner link (for example `ai-builder-mar27`). It can't be changed later.
   - **Organisation type**, used in the AI brainstorm prompt (for example school, bank or hospital).
   - **Grouping** (for example Department) and the list of groups learners choose from.
   - **Level 1 time**, whether to **ask for names**, whether to allow **teams**, and an optional **process-mapping tool link**.
   - **Checkpoints**, one per line: `Day | date (optional) | time | goal`. For example:
     ```
     Day 1 | 2027-03-15 | 10:30 | Use case picked and mapped
     Day 1 | 2027-03-15 | 16:00 | Level 1 working
     Day 2 | 2027-03-16 | 11:00 | Level 2 working
     Day 2 | 2027-03-16 | 15:30 | Demo ready
     ```
     With dates, learners see today's checkpoint selected automatically.
3. Press **Save training**, then **Copy learner link** and share it.

Learners need no login. Each learner gets a resume code for moving to another device. You can change the settings at any time with **Edit settings**. Every save also lands as a readable row on the training's tab (`T_<code>`) in your Sheet.
