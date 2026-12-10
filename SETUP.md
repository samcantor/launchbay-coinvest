# Launchbay co-invest desk: one-time setup

Three parts, about 20 minutes in total. Do them on a computer.

---

## Part 1: Cloudflare (hosting, database, file storage)

1. **dash.cloudflare.com → Workers & Pages → Create application → From Git repository → GitHub →** choose **launchbay-coinvest**. Leave the deploy command as `npx wrangler deploy` and click **Deploy** (the first attempt may fail; that's expected).
2. **Database:** **Storage & Databases → D1 SQL Database → Create**, name **`coinvest`**. Copy its **Database ID** and send it to Claude.
3. **File storage:** **R2 Object Storage → Create bucket**, name **`coinvest-files`**.
4. Claude adds the Database ID to the site's settings file; Cloudflare then redeploys automatically.
   The site's address will be **https://launchbay-coinvest.samcantor.workers.dev**.

---

## Part 2: Microsoft (lets the site sign you in and send from your Outlook)

This needs someone who can register apps in Launchbay's Microsoft 365 (often the IT admin). You can forward this part as it is.

1. Go to **entra.microsoft.com** → **Identity → Applications → App registrations → New registration**.
2. Fill in:
   - Name: **Launchbay Co-invest Desk**
   - Supported account types: **Accounts in this organizational directory only (Single tenant)**
   - Redirect URI: platform **Single-page application (SPA)**, URI **`https://launchbay-coinvest.samcantor.workers.dev/`**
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
