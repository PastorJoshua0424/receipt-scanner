# Receipt Scanner → OneDrive

A small web app for your phone. Take photos of a receipt, add the store, date and amount, and tap **Save to OneDrive**. It creates a file like

```
OneDrive/Receipts/2026/December/Corner Market - 12-01-2026 - $10.73.pdf
```

- **Bank deposit slips** too: switch to *🏦 Deposit slip* at the top. Deposit slips go to their own folder (default `Deposits`) and are named *Deposit Slip - date - amount* (the account and memo are saved inside the PDF):
  `OneDrive/Deposits/2026/December/Deposit Slip - 12-01-2026 - $1,250.00.pdf`
  You can add the deposited checks and the bank's receipt as extra pages in the same PDF. Set up your account names, the deposit folder, and how deposits are sorted (year, year/month or **by account**) in ⚙ Settings → *Deposit slips*.
- Long receipts can have several photos, which become a multi-page PDF (or separate JPEGs, if you prefer).
- Crop screen with automatic edge detection and straightening, plus optional *Clean scan* and *black & white* looks for faded print. PDFs open at real size: receipts about 3¼" wide, deposit slips 6" wide.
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
Before an app can save directly to OneDrive, Microsoft requires a free "app registration". It costs nothing, and only your account can use it.

**Sign in with the same account that owns the OneDrive you save to.** For a church Microsoft 365 account (OneDrive shows as "Name – Compassion Church"), use that work email, not a personal outlook.com address.

1. Go to **https://entra.microsoft.com** and sign in with that account.
2. In the left menu, open **Applications → App registrations**, then click **+ New registration**.
   - **Name:** `Receipt Scanner`
   - **Supported account types:** *Accounts in this organizational directory only* (single tenant).
   - **Redirect URI:** choose platform **Single-page application (SPA)** and enter `https://pastorjoshua0424.github.io/receipt-scanner/`. It has to match exactly, including the trailing `/`.
3. Click **Register**. On the page that opens, copy two values:
   - **Application (client) ID**
   - **Directory (tenant) ID**
4. Open **API permissions → + Add a permission → Microsoft Graph → Delegated permissions**. Tick **Files.ReadWrite.All**, then click **Add permissions**. (**User.Read** is already listed.)
5. If you're an admin of the church's Microsoft 365, click **Grant admin consent for Compassion Church** and confirm. If you're not, the first sign-in may say "Need admin approval"; ask whoever manages the church's Microsoft 365 to do this step.

*Personal outlook.com OneDrive instead?* Choose *Accounts in any organizational directory and personal Microsoft accounts* in step 2, skip step 5, and leave the tenant ID blank in the app.

### 3. Connect the app (direct OneDrive only)
> **Compassion Church:** the Client ID, tenant ID and both church folders are already built into the app. Just open it and tap **Sign in with Microsoft**. The steps below are for any other setup.

1. Open the app on your phone and tap ⚙ **Settings**.
2. Set **Where to save** to *Directly into a OneDrive folder*.
3. Paste the **Client ID** and the **Directory (tenant) ID**, then tap **Save**.
4. Tap **Sign in with Microsoft** and accept the permissions.
5. Open ⚙ **Settings** again and set the folders. The easiest way is to tap **Browse** and tap through to the folder, then tap **✓ Use**:
   - **Receipts:** `Compassion Church/Church Finances/Receipts`. Set **Sub-folders** to *By year/month name*.
   - **Deposit slips:** `Compassion Church/Church Finances/Deposit Slips`. Set **Sub-folders** to *By year/month name*.
6. Tap **Save**.

Receipts now go to `…/Receipts/2026/December/Home Depot - 12-01-2026 - $84.12.pdf`. A new month or year folder is created automatically the first time it's needed. Folders shown with 🔗 in Browse are shortcuts to shared church libraries; saving into them works.

---

## Daily use
1. Tap **📷 Scan receipt** and take the photo. Lay the receipt flat on a darker surface, so the app can find its edges.
2. The crop screen opens with the corners already placed on the receipt. Drag any corner to adjust it (a magnifier shows where your finger is), then tap **Done**. Photos taken at an angle are straightened automatically. Tap a page, or its ✂ button, to crop it again later.
3. For a long receipt, tap **Scan receipt** again to add more pages.
4. Under **Look**, *Photo* (the default) keeps the natural photo. *Clean scan* removes shadows and darkens faded print, and *High-contrast black & white* is for very faded receipts. The app remembers your choice.
5. Fill in the store, date and amount (all optional; they're used to name the file), and optionally pick a category (add your own categories in ⚙ Settings).
6. Tap **Save to OneDrive**. A link to each saved file appears under *Saved this session*.

## Files
| File | Purpose |
|---|---|
| `index.html`, `style.css`, `app.js` | The app |
| `imaging.js` | Edge detection, straightening and the scan filter |
| `cropper.js` | The crop screen |
| `.nojekyll` | Tells GitHub Pages to publish the files as they are |
| `sw.js`, `manifest.json`, `icon.svg` | Lets it install to the home screen and open offline |
| `vendor/msal-browser.min.js` | Microsoft's official sign-in library (v3.30.0) |
| `vendor/jspdf.umd.min.js` | PDF creation (v2.5.2) |

## Privacy and permissions
The app asks for `Files.ReadWrite.All` (to save files and browse folders, including folders shared with you and shortcuts to church libraries) and `User.Read` (to show which account you're signed in with). Your sign-in is kept in your browser's storage on your device. To revoke access, go to https://myapps.microsoft.com (work accounts) or https://account.live.com/consent/Manage (personal accounts).

## Troubleshooting
- **"redirect URI mismatch" (AADSTS50011):** the Redirect URI in the app registration must exactly match the address in your browser bar, including `https://` and the trailing `/`.
- **"unauthorized_client" or "not enabled for consumers":** you signed in with a personal account, but the app is registered for the church only (or the other way round). Sign in with the account you registered with.
- **AADSTS50194 / "not configured as a multi-tenant application":** paste the **Directory (tenant) ID** into Settings.
- **"Need admin approval":** a Microsoft 365 admin must click *Grant admin consent* under API permissions (step 2.5).
- **"Access denied" when saving:** your account can view that folder but not add files to it. Ask whoever shared it to give you *Edit* access.
- **Testing on a computer:** run `python3 -m http.server 8080` in this folder, then add `http://localhost:8080/` as a second SPA redirect URI.
