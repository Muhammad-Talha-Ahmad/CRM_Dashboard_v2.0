# Security notes

This dashboard is frontend-first and uses Google Apps Script + Google Sheets.

## Important

- React frontend password is basic protection, not bank-grade auth.
- VITE_ environment variables are embedded in frontend build.
- Keep Google Sheet private.
- Keep APP_TOKEN long/random.
- Do not commit `.env` to a public GitHub repo.
- For public deployment, add Cloudflare Access, Netlify/Vercel protection, Firebase Auth, or Supabase Auth.

## Strong password

Generate SHA-256 hash:

```bash
node -e "const crypto=require('crypto'); console.log(crypto.createHash('sha256').update(process.argv[1]).digest('hex'))" "YourStrongPasswordHere"
```

Use:

```env
VITE_APP_PASSWORD=
VITE_APP_PASSWORD_HASH=PASTE_HASH_HERE
```

## Apps Script

Deploy as:
- Execute as: Me
- Who has access: Anyone

The app token controls access. Anyone with the token can call the Apps Script endpoint, so keep token private.
