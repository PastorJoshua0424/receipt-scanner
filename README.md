# Receipt Scanner → OneDrive

A small web app for your phone. Take photos of a receipt, add the date, merchant and amount, and tap **Save to OneDrive**. It creates a file like

```
OneDrive/Receipts/2026/12/2026-12-01 - Corner Market - 10.73.pdf
```

- **Bank deposit slips** too: switch to *🏦 Deposit slip* at the top. Deposit slips go to their own folder (default `Deposits`) and are named by date, bank account, memo and amount:
  `OneDrive/Deposits/2026/12/2026-12-01 - Deposit - Business Checking 1234 - Rent - Unit 2 - 1250.00.pdf`
  You can add the deposited checks and the bank's receipt as extra pages in the same PDF. Set up your account names, the deposit folder, and how deposits are sorted (year, year/month or **by account**) in ⚙ Settings → *Deposit slips*.
- Long receipts can have several photos, which become a multi-page PDF (or separate JPEGs, if you prefer).
- An "Enhance" option turns faded receipt photos into sharp black-and-white pages.
- You can rotate or remove each page before saving.
- You pick the destination folder, either by typing it or browsing your OneDrive. It can sort receipts into year, year/month or category sub-folders, and creates any folders that don't exist yet.
- A file with the same name is never overwritten. OneDrive adds a number to the new one instead.
- It runs entirely in your browser. Photos go straight from your phone to your OneDrive, and no other server is involved.
- You can install it to your home screen so it works like a regular app.

---

## Two ways to save

| | **Save to phone** (default) | **Directly into a OneDrive folder** |
|---|---|---|
| Setup | Step 1 only (about 5 minutes) | Steps 1–3 (about 10–15 minutes) |
| When you tap Save | Your phone's share menu opens. Choose **Save to Files** or **Downloads** to keep it on the phone, or pick **OneDrive** (if the OneDrive app is installed) and choose a folder. | The file goes straight into your chosen folder, with no extra taps. |
| Folder | You choose it each time, or move the file later. The app shows a suggested folder. | Automatic, including year/month/account sub-folders. |

You can switch any time in ⚙ **Settings → Where to save**.

---

## Setup

### 1. Put the app online (free). Needed for both options.
The app has to be served over **https**. The simplest free option is **GitHub Pages**:
1. Create a new GitHub repository (for example `receipt-scanner`) and upload every file in this folder, including the `vendor` folder.
2. In the repository, go to **Settings → Pages → Source: Deploy from a branch → `main` / root**, then **Save**.
3. Your app address will look like `https://YOURNAME.github.io/receipt-scanner/`. Copy it, including the final `/`.

(Azure Static Web Apps, Netlify and Cloudflare Pages work just as well.)

Then open that address on your phone and add it to your home screen:
- **iPhone:** in Safari, tap Share → *Add to Home Screen*.
- **Android:** in Chrome, tap ⋮ → *Install app*.

**If you're using "Save to phone", you're done.** The rest of this section is only for saving directly into OneDrive.

### 2. Register the app with Microsoft (direct OneDrive only)
Before an app is allowed to save directly to your OneDrive, Microsoft requires a free "app registration". This also means only you control access.
1. Go to **https://entra.microsoft.com** (or portal.azure.com) and sign in with your Microsoft account.
   If you're asked to create a free Azure account or directory, do so. App registrations cost nothing.
2. Go to **App registrations → New registration**.
   - **Name:** `Receipt Scanner`
   - **Supported account types:** *Accounts in any organizational directory and personal Microsoft accounts*. You need this option for outlook.com and hotmail accounts.
   - **Redirect URI:** platform **Single-page application (SPA)**, with the address from step 1 (e.g. `https://YOURNAME.github.io/receipt-scanner/`). It has to match exactly, including the trailing slash.
3. Click **Register**, then copy the **Application (client) ID**.
4. (Optional, but it saves a prompt) Under **API permissions**, check that **Microsoft Graph → Files.ReadWrite** and **User.Read** (delegated) are listed. If not, add them. You'll be asked to approve them the first time you sign in either way.

### 3. Connect the app (direct OneDrive only)
1. Open the app on your phone and tap ⚙ **Settings**.
2. Set **Where to save** to *Directly into a OneDrive folder*.
3. Paste the **Client ID**, choose your folders (e.g. `Receipts` and `Deposits`), and tap **Save**.
4. Tap **Sign in with Microsoft**.

That's it. From now on you just open it, tap **Scan receipt**, and save.

---

## Daily use
1. Tap **📷 Scan receipt** and take the photo. Fill the frame with the receipt on a contrasting surface.
2. For a long receipt, tap **Scan receipt** again to add more pages.
3. Fill in the date, merchant and amount (all optional; they're used to name the file), then pick a category.
4. Tap **Save to OneDrive**. A link to each saved file appears under *Saved this session*.

## Files
| File | Purpose |
|---|---|
| `index.html`, `style.css`, `app.js` | The app |
| `sw.js`, `manifest.json`, `icon.svg` | Lets it install to the home screen and open offline |
| `vendor/msal-browser.min.js` | Microsoft's official sign-in library (v3.30.0) |
| `vendor/jspdf.umd.min.js` | PDF creation (v2.5.2) |

## Privacy and permissions
The app asks for `Files.ReadWrite` (to save files and browse folders) and `User.Read` (to show which account you're signed in with). Your sign-in is kept in your browser's storage on your device. To revoke access at any time, go to https://account.live.com/consent/Manage.

## Troubleshooting
- **"redirect URI mismatch" (AADSTS50011):** the Redirect URI in the app registration must exactly match the address in your browser bar, including `https://` and the trailing `/`.
- **"unauthorized_client" or "not enabled for consumers":** the registration's *Supported account types* must include personal Microsoft accounts.
- **Testing on a computer:** run `python3 -m http.server 8080` in this folder, then add `http://localhost:8080/` as a second SPA redirect URI.
