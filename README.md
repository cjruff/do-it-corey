# Do It, Corey

The Ruff family honey-do list. Anyone with the link (and the Family PIN, if you set one) can add jobs. Corey checks them off.

Code: © Corey J Ruff

## How it works

- **Add a job** with the box at the bottom. New jobs go to the bottom of the list. Tap **⬆ TOP** first to drop one straight in at #1.
- **Drag the ☰ handle** (left side, with the rank number) up or down to change priority. Works with a finger or a mouse. The list scrolls on its own when you drag near the top or bottom.
- **Tap a job** to edit it, add notes or a due date, **Move to top / Move to bottom**, or delete it.
- **Tap the box** to mark it done (with an Undo). Finished jobs go to the **Done** section. **Clear done** deletes them from the Sheet.
- Each phone picks a name once (**Who are you?**) so the list shows who added and who finished each job.
- Changes save right away. If a phone is offline, changes wait and save when it's back. Phones check for the other person's changes every minute and whenever the app is reopened.

## Files

| File | What it is |
|---|---|
| `index.html` | The app |
| `config.js` | Holds your Apps Script `/exec` link (`API_URL`) |
| `manifest.webmanifest`, `icons/` | Home Screen name and the turkey icon |
| `apps-script/Code.gs` | The Google Sheet back end. It goes in Apps Script, not GitHub (keeping a copy here is fine). |

## The Sheet

| Tab | Columns |
|---|---|
| **Tasks** | ID (hidden), Order, Task, Notes, Due, Added By, Added, Done ☐, Done By, Done On, Updated |
| **Settings** | Family PIN (B2), People (B3, names separated by commas) |

You can work in the Sheet directly. A job typed into a new row on the Tasks tab (just fill in Task) shows up at the bottom of the app the next time it syncs. You can add your own columns at the end and the script will leave them alone.

## Setup

1. Make a Google Sheet named **Do It, Corey** on your personal account, then **Extensions → Apps Script**. Replace everything in Code.gs with `apps-script/Code.gs`, then Save.
2. Choose **setup** in the function dropdown, click **Run**, and approve the permissions. That creates the Tasks and Settings tabs.
3. (Optional) Put a Family PIN in **Settings!B2**.
4. **Deploy → New deployment → Web app**. Set Execute as to **Me** and Who has access to **Anyone**, then copy the `/exec` link.
5. In `config.js`, paste the `/exec` link between the quotes after `API_URL:`.
6. Make a public repo named `do-it-corey`. Upload the **contents** of this folder to the root of the repo (not the folder itself), then go to **Settings → Pages → Deploy from a branch → main / root**. The site is `https://cjruff.github.io/do-it-corey/`. If you use a different address, change `SITE_URL` in Code.gs and redeploy.
7. Open the site in Safari, pick your name, add a test job, and check that it shows up on the Tasks tab. Then use **Share → Add to Home Screen** to get the turkey icon. Send Lori the link (and PIN).

To update Code.gs later: **Deploy → Manage deployments → pencil → Version: New version → Deploy**. That keeps the same `/exec` link.

Until `config.js` has the link, the app runs in **Demo** mode with sample jobs and saves only on that one device.
