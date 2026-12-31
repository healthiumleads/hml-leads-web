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

## Microsoft 365 setup (SharePoint sync)

Leads and events are saved to two SharePoint lists, "Healthium Leads" and "Healthium Events". Each person signs in with their own Office 365 account, so there is no shared password or access code. The lists have readable columns (name, mobile, organisation, temperature, status, event, captured by), so you can also open them in SharePoint or Excel.

### 1. A SharePoint site
Use an existing site or create one (for example a team site called "Sales Leads"). Add the sales team as **members**, because they need edit access. Copy the site link, which looks like `https://yourcompany.sharepoint.com/sites/SalesLeads`.

### 2. Register the app in Microsoft Entra
1. Go to https://entra.microsoft.com and open **App registrations**, then **New registration**.
2. Name: `Healthium Leads`. Supported account types: **Accounts in this organizational directory only**.
3. Redirect URI: choose the platform **Single-page application (SPA)** and enter `https://syedbme-design.github.io/hml-leads-web/`.
4. After it is created, open **Authentication** and add a second SPA redirect URI: `https://syedbme-design.github.io/hml-leads-web/dashboard.html`.
5. Open **API permissions**, then **Add a permission**, **Microsoft Graph**, **Delegated**. Add `Sites.ReadWrite.All` and `Sites.Manage.All`. `User.Read` is already there.
6. Click **Grant admin consent for <your organisation>**. Only this step needs a Microsoft 365 admin (Global, Cloud Application or Application Administrator).
7. On the **Overview** page, copy the **Application (client) ID** and the **Directory (tenant) ID**.

No client secret is needed. The app uses the standard sign-in flow for web apps (PKCE).

### 3. Put the three values in the app
Fill in `DEFAULTS` at the top of `m365.js` (tenant, clientId, site) and push. Every phone then just shows **Sign in with Microsoft**.
You can also type the values on each phone, under My Profile → Team sync → Microsoft 365 details.

### 4. Create the lists (once)
A site owner opens the app, goes to My Profile → Team sync → Microsoft 365, signs in, and taps **Set up SharePoint lists**. After that, everyone else only needs to sign in.

### Notes
- Leads already on a phone are uploaded the first time that phone signs in.
- If a phone is offline, leads wait on the phone and upload when it's back online.
- To limit the app to one site instead of all sites, IT can use `Sites.Selected` instead. Ask for this if your security team prefers it.
