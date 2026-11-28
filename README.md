# Drawn to Scale

A 100-question get-to-know-you quiz. `index.html` is the whole site. Answers, photos and voice memos are saved to a Google Sheet you own through the script in `apps-script/Code.gs`.

## Setup

### 1. Answer storage (Google Sheet)
1. Use a **personal Gmail** account. School or work Google accounts often block public web apps.
2. Create a new Google Sheet (any name, e.g. "Drawn to Scale answers").
3. In the Sheet, open **Extensions → Apps Script**, delete the sample code, paste all of `apps-script/Code.gs`, and save.
4. Pick `setup` in the function menu, click **Run**, and approve the permissions. Google warns that the app isn't verified because it's your own script: click **Advanced → Go to (project)**.
5. Click **Deploy → New deployment**, choose the type **Web app**, set *Execute as* to **Me** and *Who has access* to **Anyone**, then click **Deploy**. Copy the **Web app URL**, which ends in `/exec`.
6. In `index.html`, replace `PASTE_YOUR_WEB_APP_URL_HERE` with that URL.

If you change `Code.gs` later, use **Deploy → Manage deployments → Edit → Version: New version**, so the URL stays the same.

### 2. Public link (GitHub Pages)
1. On GitHub, go to repo **Settings → General → Danger zone → Change visibility → Public**. Free GitHub Pages needs a public repo. The questions and code become visible, but answers stay in your Sheet.
2. Go to **Settings → Pages → Build and deployment**, choose *Deploy from a branch*, pick the branch that has `index.html` and the `/ (root)` folder, and click **Save**.
3. After a minute the quiz is live at `https://<your-username>.github.io/taiya-quiz/`.

## Where answers show up
- **Answers** tab: one row per person, one column per question.
- **Attachments** tab: one row per photo or memo, with a Google Drive link. The files are in the Drive folder "Drawn to Scale uploads".
- **State** tab: bookkeeping for resuming. Don't edit it. To reset someone, delete their row in all three tabs.
