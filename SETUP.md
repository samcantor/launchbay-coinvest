# Launchbay co-invest desk: one-time setup

Three parts, about 20 minutes in total. Do them on a computer.

---

## Part 1: Cloudflare (hosting, database, file storage)

1. Go to **dash.cloudflare.com** and sign in (the same account as the KSL app is fine).
2. **Workers & Pages → Create → Pages → Connect to Git.** Choose the repository **launchbay-coinvest**.
3. Build settings:
   - Project name: `launchbay-coinvest`
   - Framework preset: **None**
   - Build command: *(leave blank)*
   - Build output directory: **`public`**
   - Click **Save and Deploy**.
   Your address will be **https://launchbay-coinvest.pages.dev** (if Cloudflare gives a different one, tell Claude).
4. **Database:** left menu **Storage & Databases → D1 → Create database**, name it **`coinvest`**, Create.
5. **File storage:** left menu **R2 Object Storage → Create bucket**, name it **`coinvest-files`**, Create.
   (R2 asks you to enable it once; the free allowance of 10 GB is far more than needed.)
6. Connect them to the site: **Workers & Pages → launchbay-coinvest → Settings → Bindings → Add**
   - **D1 database:** Variable name **`DB`**, database **coinvest** → Save
   - **R2 bucket:** Variable name **`FILES`**, bucket **coinvest-files** → Save
7. **Deployments → (latest) → ⋯ → Retry deployment**, so the site picks up the bindings.

---

## Part 2: Microsoft (lets the site sign you in and send from your Outlook)

This needs someone who can register apps in Launchbay's Microsoft 365 (often the IT admin). You can forward this part as it is.

1. Go to **entra.microsoft.com** → **Identity → Applications → App registrations → New registration**.
2. Fill in:
   - Name: **Launchbay Co-invest Desk**
   - Supported account types: **Accounts in this organizational directory only (Single tenant)**
   - Redirect URI: platform **Single-page application (SPA)**, URI **`https://launchbay-coinvest.pages.dev/`**
   - Click **Register**.
3. On the app's **Overview** page, copy two values and send them to Sam / Claude:
   - **Application (client) ID**
   - **Directory (tenant) ID**
4. **API permissions → Add a permission → Microsoft Graph → Delegated permissions**, tick:
   - `Mail.Send`
   - `Mail.ReadWrite`
   - (`User.Read` is already there)
   → **Add permissions**, then click **Grant admin consent for Launchbay** and confirm.

What this allows: each person who signs in can send and read **their own** mail through the site, only while they are signed in. The site cannot touch anyone else's mailbox, and nothing runs without someone signed in.

---

## Part 3: Claude finishes it

Send the two IDs from Part 2 to Claude. Claude adds them to the site, and it goes live at the address from Part 1.
Then:

- Open the address, click **Sign in with Microsoft**, accept the permissions.
- Investors → **Import → Load FundTrack export** (one time) to load the 1,160 investors.
- Your signature is copied automatically from your recent sent emails (check it under **My email signature**).

Adding colleagues: nothing to do. Anyone with a Launchbay Microsoft account can sign in.

---

## Later: your own address (optional)

To use e.g. `coinvest.launchbaycapital.com`: in Cloudflare, launchbay-coinvest → **Custom domains → Set up a domain**, and follow the DNS instruction it gives (whoever manages launchbaycapital.com adds one record). Then add the new address as a second **Redirect URI** in the Microsoft app registration (Authentication → Add URI).
