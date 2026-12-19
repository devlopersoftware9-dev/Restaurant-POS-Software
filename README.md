# Restaurant POS & ERP (v3)

Google Apps Script web app with Google Sheets as the database. Multi-branch restaurant POS with
raw-material inventory, recipes (BOM), vendors, vendor ledger, payments, expenses and reports.

![POS](docs/screenshots/09-pos.png)

## Modules

| Module | What it does |
|---|---|
| **POS / New Order** | Item and deal tiles by category, search, Dine-In / Takeaway / Delivery, table, customer, kitchen note. "Send to Cashier" or "Pay Now". Tiles show how many portions the current stock can make (OUT / "3 left"). |
| **Cashier** | Pending orders of the branch, discount (Rs or %), tax, payment method (Cash / Card / Online / Credit), received amount and change, receipt print (80 / 58 mm, Android print bridge supported). |
| **Cash Drawer** | Cashier opens the shift by counting notes (5000, 1000, 500 … + coins), records Pay In / Pay Out (expense, vendor, other) and closes by counting again. **Blind closing**: the cashier never sees sales or the expected amount. |
| **Cash Sessions** | Managers see every shift: opening, cash sales, pay in/out, expected, counted, short/excess, fine and the note breakdown; can close a forgotten drawer. |
| **Cashier Accounts / My Account** | Short is fined 100%, excess 50% (both % in Settings; excess cash is still handed over). Fines go to the cashier's account; admin records recoveries or waivers. Each cashier sees their own account. |
| **Orders History** | Date / status filter, view, reprint, **Void** a paid order (stock comes back). |
| **Stock / Raw Material** | Per-branch stock, average cost, value, low-stock alert by reorder level. Wastage, physical stock count, opening stock, **branch-to-branch transfer**. |
| **Purchases (Stock In)** | Purchase bills with many lines. Buy in KG / L / DZN, stock is kept in GRM / ML / PCS. Weighted average cost. Optional "paid now" amount goes into the vendor ledger. Edit / delete reverse the stock safely. |
| **Stock Movements** | Every stock change (purchase, sale, wastage, count, opening, transfer) with rate, value and user. |
| **Menu & Recipes** | Items with recipe lines in any compatible unit (e.g. 0.2 KG chicken). Recipe cost and margin per branch. Deals made of items. Copy an item to make a variant. |
| **Standard Recipe Library** | 29 ready recipes (burgers, shawarma, pizza S/M/L, biryani, karahi, BBQ, naan, chai, drinks, sides) + 3 deals. One click import creates the missing raw materials; then change quantities / prices to your own. |
| **Vendors & Ledger** | Vendor master with opening balance. Ledger with bills (credit), payments (debit) and running balance, date range, print. |
| **Vendor Payments** | Cash / bank / cheque payments with reference. |
| **Expenses** | Branch expenses by category. |
| **Sales Report** | Net sales, discount, tax, payment methods, order types, item-wise and day-wise sales. Per branch or **All Branches**. |
| **Profit & Loss** | Revenue, recipe cost (COGS, weighted average), gross profit and margin, expenses by category, wastage, net profit and net margin, for any dates, per branch or all branches. |
| **Balance Sheet** | Whole business as on a date: cash, bank, customer receivable, inventory; vendor payables, tax payable; opening equity, owner capital and drawings, retained profit. Shows Balanced / Not balanced. |
| **Help & User Guide** | Built into the app for every user: getting started, branches, users and roles, daily workflow, the weighted average cost formula, recipes, accounts, reports, where to change what, mobile use. |
| **Stock Report** | Opening, purchased, transfer in, sold (by recipes), wastage, count adjustment, transfer out, closing and value for any date range. |
| **Settings** | Business name, currency, tax %, receipt footer, opening cash and bank balance, order types, payment methods, expense categories, allow negative stock; Branches; Users; Units; import from the old v2 sheet. |

### Weighted average cost
New average cost = (current stock × current average cost + purchased qty × purchase rate) ÷ (current stock + purchased qty).
Each branch keeps its own average. Sales, wastage and transfers leave at the current average and do not change it.

### How stock works
* Every raw material has a **stock unit** (GRM, ML, PCS …). Purchases can be in bigger units (KG, L, DZN, or your own like TRAY = 30 PCS).
* When an order is **paid**, the recipe of every item (and every item inside a deal) is deducted from **that branch's** stock, and the order stores its real cost.
* Orders cannot make stock negative (unless *Allow negative stock* is turned on). Pending orders reserve stock, so two cashiers cannot sell the same last bun.
* All stock changes are written to `Stock_Moves`, so reports for any past date range are exact.

### Roles
| Role | Access |
|---|---|
| Admin | Everything, all branches |
| Manager | POS, cashier, orders, stock, purchases, accounts, reports (own branch, or all if no branch set) |
| Cashier | Cash drawer, POS, cashier, orders, own account (own branch; no sales totals) |
| Order Taker | POS only (own branch) |

Passwords are stored as SHA-256 hashes. Each login gets a session token (6 hours, renewed on use) and every server call checks the token and the role.

## Web version (recommended): Firebase + GitHub Pages, free and fast

No Google Sheets. The same business logic runs in the browser, data is saved in **Firebase Firestore** (free Spark plan)
and a copy is kept on every device, so screens open instantly and all branches sync live.

* Live app: `https://devlopersoftware9-dev.github.io/Restaurant-POS-Software/` (GitHub Pages, folder `docs/`).
* Without a Firebase config it runs in **demo mode** (data only in that browser, login admin / admin123).

**Connect your database (one time)**
1. console.firebase.google.com → Add project (Analytics off).
2. Build → Authentication → Email/Password → Enable.
3. Build → Firestore Database → Create (asia-south1, production mode). Rules tab → paste `firestore.rules` → Publish.
4. Project settings → Your apps → Web `</>` → copy the `firebaseConfig` into `docs/js/firebase-config.js` as `window.FIREBASE_CONFIG = {...}`.
5. Open the link. The first username + password typed on the login page becomes the **Admin** (password 6+ characters).

**How data is stored**: tables are kept in "chunk" documents of ~48 KB (`chunks/{Table~date~n}`); busy tables start new
chunks every day, so a save uploads only a small piece. Each save is one transaction on `meta/seq`; if another device saved
first, the device downloads the change and runs the action again, so stock and order numbers never clash.
Logins are Firebase accounts (`logins/{username}` → e-mail, `members/{uid}` → role/active, enforced by the rules).

**After changing Code.gs or Index.html**: `node tools/build-web.js` (rebuilds `docs/`), commit and push.
Tests against the Firebase emulator live in the PR description.

## Install (Google Apps Script version)

1. Create a **new** Google Sheet → *Extensions → Apps Script*.
2. **Easiest:** delete everything in `Code.gs` and paste the whole of `dist/Code.gs` (one file, the screens are built in). No HTML file is needed.
   *Or* paste this repo's `Code.gs`, add an HTML file named **`Index`** and paste `Index.html`.
3. (Optional) *Project settings → Show appsscript.json* and paste `appsscript.json` (sets time zone Asia/Karachi).
4. Select `setup` in the toolbar and press **Run** once. Accept the permissions. All sheets are created.
5. *Deploy → New deployment → Web app*: Execute as **Me**, Who has access **Anyone**. Open the URL.
6. Login **admin / admin123** and change the password (key button at the bottom left).
7. *Settings → General*: business name, tax, etc. *Settings → Branches*: rename "Main Branch", add more branches. *Settings → Users*: add cashiers / order takers.
8. *Menu & Recipes → Standard Recipe Library*: import the recipes you sell, then edit quantities and prices.
9. *Vendors* → add vendors, then *Purchases → New Purchase Bill* to bring stock in (or *Stock → Opening Stock*).

`dist/Code.gs` is generated with `node tools/build-single.js` after any change to `Code.gs` or `Index.html`.

After changing the code later: *Deploy → Manage deployments → Edit → New version → Deploy*.

### Moving data from the old v2 system
*Settings → Import old data* → paste the old spreadsheet ID. Units, raw materials (current stock becomes opening stock of the selected branch), menu items, recipes, deals, users and vendor names are copied. The old sheet is not changed. Old orders and bills stay in the old sheet.

## Sheets (database)
`Settings, Branches, Users, Units, Materials, Branch_Stock, Stock_Moves, Menu_Items, Recipes, Deals, Deal_Items, Orders, Order_Details, Vendors, Purchase_Bills, Purchase_Lines, Vendor_Payments, Expenses`

New columns are added automatically by `setup()`; columns are matched by header name, so you can reorder them.

## Tests (no Google account needed)
```
node test/backend.test.js                 # 80+ checks: stock, units, recipes, orders, void, transfer, ledger, reports, roles
node test/build-harness.js test/harness.html   # whole app in one HTML file on an in-memory Sheets mock
```
Open `test/harness.html` through any local web server to click through the full app offline-from-Google (data is kept in the browser's localStorage).

## Screenshots
| | |
|---|---|
| ![Recipe library](docs/screenshots/03-library.png) | ![Recipe editor](docs/screenshots/05-item-modal.png) |
| ![Purchase bill](docs/screenshots/06-bill-modal.png) | ![Payment](docs/screenshots/11-pay-modal.png) |
| ![Vendor ledger](docs/screenshots/12-vendors-ledger.png) | ![Sales & profit](docs/screenshots/13-report.png) |
| ![Stock report](docs/screenshots/14-stockreport.png) | ![Mobile POS](docs/screenshots/19-mobile-out.png) |
