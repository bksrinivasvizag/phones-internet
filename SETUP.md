# Phones & Internet: setup for Windows, Android and iPad

The app keeps the organization's mobile numbers, broadband connections, monthly bills and plan renewals in
`Phone and Internet Bills/Phones and Internet.xlsx` in your OneDrive. It works offline and saves changes back to
OneDrive when there is internet. It is built like the Hormony House Ledger app and uses the same Microsoft
sign-in registration (HH Ledger). It is also listed in the Harmony House hub.

The workbook was made on 18 Dec 2026 from `Airtel Corporate Plan/Airtel Corporate Plan.xlsx` (Sheet1 and Sheet2)
and `Broadband.xlsx` (ACT and Airtel tabs). Those two files were not changed and the app does not use them.

---

## Step 1. Give the app a web address (GitHub Pages)

1. Sign in at https://github.com (account bksrinivasvizag) and click **New repository**.
2. Name it `phones-internet`. Choose **Public** (free Pages needs public). Click **Create repository**.
   - Only the app's code becomes public. It contains no passwords, numbers or bills;
     the workbook stays private in OneDrive.
3. Upload everything in this folder except `tests` and `.claude`: `index.html`, `config.js`, `xlsx.js`,
   `manifest.webmanifest`, `sw.js`, `SETUP.md` and the `icons` folder. Click **Commit changes**.
4. **Settings → Pages**: *Deploy from a branch*, branch **main**, folder **/ (root)**, **Save**.
5. The address will be `https://bksrinivasvizag.github.io/phones-internet/` (with the final `/`).

## Step 2. Microsoft sign-in

The app uses the **HH Ledger** registration (client ID `1f7292cb-c413-48e3-b150-31ebd576ad28`, already in
`config.js`), the same way as the hub and HH Notes & Works. That registration must allow this app's address:

1. Go to https://entra.microsoft.com → **App registrations** → **All applications** → **HH Ledger**.
2. **Authentication** → **Single-page application** → **Add URI**:
   `https://bksrinivasvizag.github.io/phones-internet/` (exactly, with the final `/`). Click **Save**.

## Step 3. Install on each device

Open `https://bksrinivasvizag.github.io/phones-internet/` and tap **Sign in with Microsoft** with the account whose
OneDrive has the folder `Phone and Internet Bills`.

| Device | How to install |
|---|---|
| **Windows** (Chrome or Edge) | Click the **Install** icon at the right of the address bar (Edge: **… → Apps → Install this site as an app**). |
| **Android** (Chrome) | Menu **⋮ → Add to Home screen → Install**. |
| **iPad** (Safari) | **Share → Add to Home Screen**, then open the app **from the new icon** and sign in there. |

Open the installed app once while online; after that it also opens without internet.

## Step 4. The link in the Harmony House hub

The hub's starting list now includes **Phones and internet**. If the hub was already set up before this,
add it once as an admin: **Admin → Add app**, name `Phones and internet`, address
`https://bksrinivasvizag.github.io/phones-internet/`, group `Harmony House`, icon **phone**.
Then tick who may open it under **Admin → Access**.

---

## Using it

- **Home → Needs attention** lists, most urgent first:
  - a monthly bill that is **not paid**: red when the last date has passed, orange in the last 7 days;
  - this month's bill **not entered yet**, with the usual last date (the day of the month from the last bills);
  - the **next bill** once this month's is paid;
  - a **plan ending** (broadband 12+3, 1 year…): orange from 45 days before the end, red once it has ended;
  - a **prepaid recharge** ending within 10 days (for numbers marked *Prepaid recharge* with a *Valid till* date);
  - connections where **Connection on name** (whose KYC) is empty.
- **Record a payment → Monthly bill**: bill, month, amount, number of connections, last date, paid on.
  Leave *Paid on* empty if it is not paid yet; **Mark as paid** later fills in today's date.
  Choosing a month that is already entered opens that bill instead of adding a second one.
- **Record a payment → Plan payment / renewal**: pick the **Plan** from the list, or **Custom…** to type your own
  (for example `12+4`). The new period starts the day after the current plan ends if you renew early, otherwise on
  the day paid. Change *Plan from* and *Plan to* follows, or the other way round. **Paid by** has a list too, with
  **Other…** for anything else. What you type is offered again next time.
- On a connection's tab in Excel, *Plan* and *Paid by* have drop-down lists (you can still type something else). In
  the empty rows, *Months*, *Plan from* and *Plan to* work themselves out from *Paid on* and *Plan*.
- **Connections**: every number and line, with filters (Mobiles, Broadband, Name missing, Closed) and search.
  Tap one to change it. When a number is given up, set **Status → Closed** instead of deleting it; its history stays.
  The list is grouped, **Broadband** first; that group shows each line’s last payment and renewal month instead of *Used by*.
- The badge at the top shows the sync state, as in the ledger app: **Saved to OneDrive**, **N changes not synced**,
  **Offline · N changes waiting**, or **Not signed in**.
- **Two devices at once:** if another device saved first, the app gets the newer file and applies your changes on
  top of it. If both changed *the same field of the same row*, the other device's value is kept and the app says so.
- **Daily backup:** before the first save of each day, a copy goes to `Phone and Internet Bills/Backups`.

## The Excel file

You can open and edit `Phones and Internet.xlsx` in Excel too. The app reads it at the next sync.

- **Connections** and **Monthly bills**, then one tab for each broadband connection (for example `ACT Fiber`).
  Keep their names.
- **A connection's own tab is where its details and payments are kept.** Type a new payment in the first empty
  row under the last one; change or delete rows there too. Payments are listed oldest first. For these connections
  the row on **Connections** is only a copy, so change their details on their own tab.
- **Plan payments** is not offered in Excel once every payment is on a connection's tab. It stays in the file as a
  spare copy and isn't read for those connections.
- A tab you hide in Excel (other than **Connections**) stays hidden when the app saves.
- Row 1 holds the column names. The app finds columns by name, so you can move them. Columns you add are kept.
- **How it is paid** is typed freely. The app's reminders follow the words in it: `corporate` (part of the
  corporate bill), `prepaid` or `recharge`, `monthly` or `postpaid` (its own monthly bill), and `plan`, `year`,
  `month` or `12+3` (a plan paid ahead). Anything else is kept and shown, without those reminders.
- **Status** is `Active` or `Closed`.
- On a connection's tab, keep the headings (**Details**, **Plan payments**) and the column names under them.
- **Monthly bills → Bill** groups the bills, for example `Airtel corporate plan`. A connection with its own monthly
  bill uses its connection name or number here.
- Dates can be typed as `15/12/2026` (day first) or as Excel dates. A month can be `Jan 2027`.
- The hidden last column, **ID**, lets the app find a row again. Leave it as it is; rows typed in Excel get one at
  the next save.
- When the app saves, it writes the file fresh: colours and other formatting you add in Excel are not kept, and
  **neither are tabs you add yourself** (the app warns you if it finds one).
- **Close the file in Excel** before using the app. While it is open for editing, OneDrive may report it as locked;
  the app keeps your changes and tries again.

## If something goes wrong

| Message | Fix |
|---|---|
| Microsoft says **redirect URI** doesn't match (AADSTS50011) | Step 2 isn't done yet, or the address there differs. It must be exactly `https://bksrinivasvizag.github.io/phones-internet/`. |
| **Setup needed** | `CLIENT_ID` in `config.js` is empty. |
| The app shows an empty list | It opened a different file. Check `FILE_PATH` in `config.js`; if the file isn't there, the app makes an empty one. |
| **Not applied, because it was changed or removed on another device** | That change was skipped on purpose. Check the row and make the change again if it is still needed. |

---

## Testing (for changes to the app)

`tests/mock_onedrive.py` stands in for Microsoft sign-in and OneDrive. It serves the app on
`http://localhost:8795/` and `http://127.0.0.1:8796/`, two separate "devices" sharing one pretend OneDrive folder.
Use a test folder with a **copy** of the workbook, never the real OneDrive folder, because the server writes to it:

```
python tests/mock_onedrive.py "D:/Projects/Phones and Internet" C:/Temp/pi-test-drive
```

In Claude Code the server is the launch entry `mock-onedrive` in `.claude/launch.json`
(point its folder at your test folder).
