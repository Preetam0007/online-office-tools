# Online Office Tools

Ek **free software portal** — jahan software upload karke uski poori jaankari dikhayi jaati hai (kya karta hai, kis platform par chalta hai, kitna bada hai, kaise download karein).

- **Hosting:** Cloudflare Pages (free plan — koi credit card nahi)
- **Storage:** GitHub Releases (public repo — free, file limit 2 GB per file)
- **Kharcha:** ₹0 / $0. Koi payment, ads, signup ya subscription nahi.
- **Languages:** Hindi + English toggle
- **Backend:** ek chhota Cloudflare Pages Function jo GitHub ko proxy karta hai aur response 5 minute cache karta hai

---

## Kaise kaam karta hai

```
Aap GitHub par Release banate hain (file + description)
                    │
                    ▼
        /api/software  (Cloudflare Function, 5 min cache)
                    │
                    ▼
   Website cards / search / modal par sab dikh jaata hai
```

Jab tak `public/config.js` mein repo set nahi hai, site **demo data** dikhati hai — design aur features turant test kar sakte hain.

---

## Folder structure

```
online-office-tools/
├─ public/
│  ├─ index.html          # page
│  ├─ styles.css          # design (light + dark)
│  ├─ app.js              # search, filters, modal, i18n
│  ├─ config.js           # 👈 sirf yahan repo ka naam daalna hai
│  ├─ i18n.js             # Hindi + English strings
│  ├─ demo-data.js        # sample software (demo mode)
│  └─ favicon.svg
├─ functions/
│  └─ api/software.js     # GitHub Releases proxy (Cloudflare)
├─ docs/
│  └─ release-template.md # 👈 naya software add karne ka template
├─ wrangler.toml
├─ package.json
└─ README.md
```

---

## Setup (5 steps)

### 1. GitHub repo banayein

Ek **public** repo banayein, jaise `online-office-tools`.

### 2. Config update karein

`public/config.js` kholkar apna username aur repo daalein:

```js
window.OOT_CONFIG = {
  github: {
    owner: "preetsingh",
    repo: "online-office-tools",
  },
};
```

### 3. Pehla software add karein

Repo → **Releases** → **Draft a new release** → tag, title, description aur file attach karein.

Description ka format yahan se copy karein: **[docs/release-template.md](docs/release-template.md)**

### 4. Cloudflare Pages par deploy karein

**Dashboard se (aasan):**

1. [dash.cloudflare.com](https://dash.cloudflare.com) → **Workers & Pages** → **Create** → **Pages** → **Connect to Git**.
2. Apna GitHub repo choose karein.
3. Settings:
   - **Framework preset:** None
   - **Build command:** khaali chhod dein
   - **Build output directory:** `public`
4. **Save and Deploy**.

Site live ho jayegi, jaise `https://online-office-tools.pages.dev`.
`functions/` folder automatically deploy ho jaata hai — alag se kuch nahi karna.

**CLI se (optional):**

```bash
npm install
npx wrangler login
npm run deploy
```

### 5. (Recommended) GitHub token add karein

Bina token ke GitHub API ki limit **60 requests/hour** hai. Site 5 minute cache karti hai, phir bhi bheed mein limit aa sakti hai. Ek read-only token se limit **5000/hour** ho jaati hai.

1. GitHub → **Settings** → **Developer settings** → **Personal access tokens** → **Fine-grained tokens** → **Generate new token**.
2. Repository access: sirf apna portal repo. Permissions: **Contents → Read-only**.
3. Cloudflare dashboard → Pages project → **Settings** → **Environment variables** → **Add**:
   - Name: `GITHUB_TOKEN`
   - Value: aapka token
   - **Encrypt** tick karein → Save → re-deploy.

CLI se:

```bash
npx wrangler pages secret put GITHUB_TOKEN --project-name online-office-tools
```

---

## Local par chalana

```bash
npm install
npm run dev
```

Phir `http://localhost:8788` kholein. Isse `/api/software` function bhi chalta hai.

Sirf static files dekhni hain? `public/index.html` direct khol sakte hain — tab Worker nahi chalega, par site direct GitHub API se data le legi (ya demo data dikhayegi).

---

## Features

- **Search** — naam, description, file name, category se (Hindi + English dono)
- **Filters** — category chips + platform dropdown
- **Sort** — newest, most downloaded, name
- **Detail modal** — kya karta hai, requirements, version, size, license, files, download buttons
- **Bilingual** — 🌐 button se Hindi/English, choice localStorage mein yaad rehti hai
- **Dark mode** — system preference follow karta hai, toggle bhi hai
- **Demo mode** — repo set na ho to sample data, taaki site khaali na lage
- **Responsive** — mobile, tablet, desktop
- **Accessible** — keyboard focus, `aria` labels, reduced motion support

---

## Naya software add karna

Har software ke liye **ek naya GitHub Release** banayein. Purane release ko edit na karein — naya tag banayein (jaise `v2.5.0`).

Zaroori baat:

- Release **draft** na rakhein, warna site par nahi dikhega.
- File attach karna na bhoolein — download button usi se banta hai.
- Description mein front matter + `<!-- en -->` / `<!-- hi -->` sections use karein.

Poora guide aur copy-paste template: **[docs/release-template.md](docs/release-template.md)**

---

## Free kyun hai (aur kya limits hain)

| Cheez | Free plan | Note |
| --- | --- | --- |
| Cloudflare Pages | 500 builds/month, unlimited requests/bandwidth | Koi card nahi chahiye |
| Pages Functions | 100,000 requests/day | Is site ke liye bahut zyada |
| GitHub public repo | Unlimited releases/assets | Per file max 2 GB |
| GitHub API | 60 req/hour (token ke bina), 5000/hour (token ke saath) | Site 5 min cache karti hai |

Domain bhi free: `*.pages.dev`. Custom domain lagana ho to Cloudflare par free hai (domain ki cost alag).

---

## Troubleshooting

**Site par demo data dikh raha hai**
→ `public/config.js` mein `owner`/`repo` abhi bhi placeholder hain. Apna username daalein aur redeploy karein.

**"Could not load software" error**
→ GitHub repo ka naam check karein, repo public hona chahiye. Browser console (`F12`) mein exact error dekhein.

**Rate limit error**
→ `GITHUB_TOKEN` environment variable add karein (upar step 5).

**Release site par nahi dikh raha**
→ Release draft to nahi? Tag unique hai? Page refresh karein (cache 5 min tak purana data de sakta hai).

**Bade file upload nahi ho raha**
→ GitHub ki per-file limit 2 GB hai. Bade software ko `.zip` ke multiple parts mein todna padega.

**Hindi text boxes mein dikh raha hai par description English mein**
→ Description mein `<!-- hi -->` section add karein, ya `description_hi` / `tagline_hi` fields bharein. Missing hone par English fallback dikhta hai.

---

## License

Ye project proprietary hai — **© 2026 Preetam Sahu, All rights reserved**. Dekhna/fork karna personal evaluation ke liye theek hai, par public deploy, redistribution ya selling ke liye likhit permission chahiye. Details: [`LICENSE`](LICENSE).

Uploaded software ka license uska apna hota hai — release mein `license` field bharein.

## Legal

Site par ye legal documents live hain: [`public/legal.html`](public/legal.html)

- Terms of Use
- Disclaimer (software "as is", no warranty, download at your own risk)
- Limitation of Liability
- Copyright & Intellectual Property
- Privacy Policy (no accounts, no payments, local storage only)
- Contact / takedown process

> Note: Ye standard legal text hai, koi lawyer-drafted advice nahi. Bada commercial launch karne se pehle ek Indian lawyer se review karwana behtar hai. Developer-side checklist: [`docs/legal-checklist.md`](docs/legal-checklist.md) — ismein license (AGPL/GPL), evidence records, IT Rules aur code-signing jaise practical points hain.

---

**Developed by Preetam Sahu**
