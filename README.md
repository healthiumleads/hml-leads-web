# Healthium Leads (web)

Mobile lead capture for the Healthium team, with a **Surgeons / Trade fair** switch.

**Open it:** https://syedbme-design.github.io/hml-leads-web/

## How data is kept
- Every lead is saved on the phone first, so the app keeps working without internet.
- When **team sync** is set up, leads also go to a Google Sheet you own. Every phone picks up the others' leads every 15 seconds, so 5–6 people can capture at the same time from different places.
- Phones that are offline queue their leads and send them when the connection returns.
- Only people with the **team access code** can read or add leads on the server.

## One-time setup of team sync (about 10 minutes)
1. Go to sheets.google.com and create a blank sheet named **Healthium Leads**.
2. In the sheet, open **Extensions → Apps Script**.
3. Delete everything in `Code.gs` and paste in the contents of [`backend/Code.gs`](backend/Code.gs).
4. On the line `const ACCESS_CODE = 'CHANGE-ME';`, replace `CHANGE-ME` with your team code (for example `HLM-Expo-2027`). Click **Save**.
5. Choose the function **authorize** in the toolbar and click **Run**, then allow access when Google asks. Under "Google hasn't verified this app", choose **Advanced → Go to project**. The script is yours, so this is safe.
6. Click **Deploy → New deployment**, choose the type **Web app**, and set **Execute as: Me** and **Who has access: Anyone**. Click **Deploy**.
7. Copy the **Web app URL** (it ends in `/exec`).
8. In the app, open **Settings**, paste the URL into **Server link**, enter the access code, and tap **Save**. Each team member enters the same two things once.

To change the access code later, edit it in `Code.gs`, then go to **Deploy → Manage deployments → Edit (pencil) → Version: New version → Deploy**.

## Changing the forms
The form fields are defined in `SCHEMAS` near the top of the script in `index.html`. Each field has a key, a label, a type and, for choice fields, its options.
