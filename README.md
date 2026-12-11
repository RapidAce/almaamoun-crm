# Al-Maamoun CRM

A phone-and-laptop CRM for the BD, Sales & Trading department of Al Maamoun Al Khalijia (Trading, HVAC, Sheet Metal & Welding).
The data lives in **one Excel file in your OneDrive**. This page holds no data and sends nothing anywhere except to your own OneDrive.

App: https://rapidace.github.io/almaamoun-crm/

## What's inside the Excel file

| Sheet | What it holds |
|---|---|
| Dashboard | Live pipeline and contract totals by department and stage (Excel formulas) |
| Accounts | Clients, contractors, consultants, competitors |
| Contacts | People at those accounts |
| Interactions | Visits, calls, meetings, each with a next action |
| Opportunities | RFQs, tenders, enquiries, project leads (one row each) |
| Items | Line items under an opportunity: principal, cost, markup, sell |
| SupplierQuotes | Every enquiry sent to a principal, and its reply |
| Principals | Manufacturers / suppliers, agency status, approvals |
| Contracts | Won orders: client PO, principal PO, delivery, invoice, payment |
| Prequal | Vendor registrations (KOC, KNPC, KIPIC, KJO, MEW, CAPT…) |
| References | Track record of completed projects (for prequalification) |
| MarketIntel | Public tenders and awards: who won what |
| FX | KWD rates used to convert principal prices |
| Lists | Dropdown values (edit here or in the app) |
| Log | Automatic history of every change |

Rules: keep sheet names and header cells as they are. IDs (ACC-0001, OPP-0001…) link records together.

## Status (11 Dec 2026): live
- App: https://rapidace.github.io/almaamoun-crm/ (repo RapidAce/almaamoun-crm, GitHub Pages from main)
- Azure app "Al-Maamoun CRM": client ID `25c9cc85-d754-4324-a288-fac26b8636d0`, Default Directory of aa.selim@outlook.com, SPA redirect = app URL
- Data: OneDrive (aa.selim@outlook.com) → `Al-Maamoun CRM/AlMaamoun_CRM.xlsx`
- New device: open the app link → Sign in with Microsoft (aa.selim@outlook.com) → Add to Home Screen. The app ID is built in.

## One-time setup (reference)

### 1. Create the Microsoft app ID (free)
1. Go to https://portal.azure.com and sign in with your personal Microsoft account.
   If it asks you to create an Azure account or directory, do it (it may ask for a card to verify you; this app costs nothing).
2. Search **App registrations** → **New registration**.
   - Name: `Al-Maamoun CRM`
   - Supported account types: **Accounts in any organizational directory and personal Microsoft accounts**
   - Redirect URI: platform **Single-page application (SPA)**, URI `https://rapidace.github.io/almaamoun-crm/`
3. Click **Register** and copy the **Application (client) ID**.
4. **API permissions** → Add a permission → Microsoft Graph → Delegated → tick **Files.ReadWrite** (User.Read is already there) → Add.

### 2. Connect the app
1. Open the app → **Settings** → paste the client ID → **Save settings**.
2. **Open a local .xlsx** → pick `AlMaamoun_CRM.xlsx` → **Move this file to OneDrive**.
   The app signs you in and creates `Al-Maamoun CRM/AlMaamoun_CRM.xlsx` in your OneDrive.
3. From now on it syncs automatically on every change. On your phone, open the link and "Add to Home Screen".

Tip: don't keep the file open in desktop Excel while using the app. If both edit at once, the app stops and asks you to reload rather than overwrite. OneDrive keeps version history for every save.

## Brain dump
Paste messy notes to Claude in the Al-Maamoun project. Claude returns a `crm_changeset` JSON block.
In the app: **Brain Dump** → paste → **Preview** → **Apply selected**. Use **Copy CRM snapshot** first for exact matching with existing records.

Changeset format: `{"crm_changeset":1,"source":"...","ops":[{"op":"insert|update|upsert","table":"...","key":"k1","match":{...},"data":{...}}]}`.
`"@k1"` refers to the record created or matched by the op with `"key":"k1"`. `"Notes+"` appends a dated line.
