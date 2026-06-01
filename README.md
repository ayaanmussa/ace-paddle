# ACE Padel Club — Booking System

## URLs
- **Customer booking:** `https://your-site.vercel.app/`  
- **Admin portal:** `https://your-site.vercel.app/#/admin`  
  *(Staff bookmark this — customers never see it)*

## Admin Password
`ace2024` — change this in `src/App.jsx` line 27 before going live.

---

## Deploy to Vercel (Step-by-step)

### Prerequisites
- A computer with [Node.js](https://nodejs.org) installed (v16 or higher)
- A free [GitHub](https://github.com) account
- A free [Vercel](https://vercel.com) account

---

### Step 1 — Install and test locally

Open Terminal (Mac) or Command Prompt (Windows) in this folder:

```bash
npm install
npm start
```

This opens the app at `http://localhost:3000` on your computer.  
Test it works, then stop it with Ctrl+C.

---

### Step 2 — Push to GitHub

1. Go to [github.com](https://github.com) → click **New repository**
2. Name it `ace-padel` → click **Create repository**
3. Run these commands in your project folder:

```bash
git init
git add .
git commit -m "ACE Padel booking system"
git branch -M main
git remote add origin https://github.com/YOUR_USERNAME/ace-padel.git
git push -u origin main
```

Replace `YOUR_USERNAME` with your GitHub username.

---

### Step 3 — Deploy on Vercel

1. Go to [vercel.com](https://vercel.com) → **Sign up with GitHub**
2. Click **Add New Project**
3. Select your `ace-padel` repository → click **Import**
4. Leave all settings as default → click **Deploy**
5. Done — Vercel gives you a live URL in about 60 seconds

Your site is live at something like `ace-padel.vercel.app`

---

### Step 4 — Share with staff

- **Customer URL:** `https://ace-padel.vercel.app`
- **Admin URL:** `https://ace-padel.vercel.app/#/admin`

Tell your reception staff to **bookmark** the admin URL.

---

## Change the admin password

Open `src/App.jsx` and find line 27:
```js
const ADMIN_PASS = "ace2024";
```
Change `ace2024` to whatever you want. Then push to GitHub:
```bash
git add .
git commit -m "Update admin password"
git push
```
Vercel redeploys automatically in ~30 seconds.

---

## Important note on data

Bookings are currently stored in the browser's local storage.  
This means bookings made on one device are not visible on another.  
**A Supabase database connection is needed before taking real customer bookings.**  
Contact your developer to set this up.
