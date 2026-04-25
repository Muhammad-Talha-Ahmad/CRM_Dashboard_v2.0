# ZMT Command Center - Pro Business Dashboard_v2.0

React + Google Sheets based business dashboard. Custom backend server ki zaroorat nahi.

## Pro features

- Elegant light/dark premium dashboard design
- Client 360 view: client history, total sales, paid, due, WhatsApp/email quick actions
- Products + optional inventory stock tracking
- Auto low-stock alerts
- Orders with delivery date, expiry date, source, priority, status
- 30-day renewal engine with auto renewal follow-up
- Payments ledger and automatic order balance recalculation
- Expenses/spending records with categories and payment methods
- Follow-up board for calls, WhatsApp, payment, delivery and renewal tasks
- Command center with KPIs, cashflow trend, top products, top clients, urgent actions
- Executive monthly reports, product performance, outstanding payment ledger
- Print invoice and print monthly report
- Excel + JSON backup import/export
- Google Sheets sync through Apps Script

## Run locally

```bash
npm install
cp .env.example .env
npm run dev
```

Default password:

```text
admin123
```

Change `.env`:

```env
VITE_APP_NAME=ZMT Command Center
VITE_APP_PASSWORD=YourStrongPasswordHere
VITE_APPS_SCRIPT_URL=https://script.google.com/macros/s/YOUR_DEPLOYMENT_ID/exec
VITE_APPS_SCRIPT_TOKEN=same-token-as-APP_TOKEN
```

## Strong password hash

Plain password ke bajaye hash use karna better hai:

```bash
node -e "const crypto=require('crypto'); console.log(crypto.createHash('sha256').update(process.argv[1]).digest('hex'))" "YourStrongPasswordHere"
```

`.env` me:

```env
VITE_APP_PASSWORD=
VITE_APP_PASSWORD_HASH=PASTE_HASH_HERE
```

Dev server restart karna zaroori hai.

## Google Sheets setup / upgrade

Agar tum old version use kar rahe ho, `apps-script/Code.gs` ka **new code** Apps Script me replace karo.

1. Google Sheet open karo.
2. `Extensions > Apps Script`
3. `apps-script/Code.gs` ka sara code paste karo.
4. Project Settings > Script properties:
   - `APP_TOKEN = same-token-as-.env`
   - `SPREADSHEET_ID = optional` agar script bound sheet ke andar nahi hai
5. `Deploy > Manage deployments`
6. Existing Web App deployment edit karo.
7. Version: `New version`
8. Deploy / Update
9. React app ke Settings tab me `Create/Update Google Sheet tabs` click karo.

New version Google Sheet me ye tabs use karega:

- clients
- products
- orders
- payments
- expenses
- followups

Old data migrate ho jayega; new columns empty rahenge until you fill them.

## Sync behavior

- App open hote hi Google Sheet se latest data load hota hai.
- Save/delete ke baad Google Sheet update hoti hai.
- Har 30 seconds me background sync hota hai.
- Manual `Sync now` button bhi hai.
- Agar URL/token missing ho, app local browser storage mode me chalegi.

## Deployment

Vercel/Netlify par:

- Build command: `npm run build`
- Output folder: `dist`
- Environment variables:
  - `VITE_APP_NAME`
  - `VITE_APP_PASSWORD` or `VITE_APP_PASSWORD_HASH`
  - `VITE_APPS_SCRIPT_URL`
  - `VITE_APPS_SCRIPT_TOKEN`

## Important security note

Frontend-only password basic protection hai. Public internet par strong protection ke liye Cloudflare Access, Netlify/Vercel auth protection, Firebase Auth ya Supabase Auth use karna better hai. Google Sheet private rakho, Apps Script token strong rakho, aur `.env` public repo me upload na karo.
