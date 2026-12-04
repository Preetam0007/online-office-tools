# Release template — naya software add karna

Portal GitHub **Releases** se chalta hai. Har software = ek release.

## Steps

1. Apne GitHub repo par jaayein → **Releases** → **Draft a new release**.
2. **Choose a tag** mein version wala tag likhein, jaise `pdf-merge-v2.4.0`.
   (Har naye version par naya tag banega — purana release delete na karein.)
3. **Release title** mein software ka naam likhein, jaise `PDF Merge & Split`.
4. Neeche diya gaya template **description** box mein paste karein aur apne hisaab se badlein.
5. **Attach binaries** mein apni file(s) upload karein (`.exe`, `.zip`, `.apk`, `.dmg`).
6. **Publish release** dabayein. Site par 5 minute ke andar (ya page refresh par) dikh jayega.

> File limit: GitHub par ek file max **2 GB**. Public repo ke liye storage free hai.

---

## Copy-paste template

```markdown
---
name: PDF Merge & Split
category: PDF
platform: Windows
version: 2.4.0
icon: 📄
size: 12.4 MB
license: Freeware
requirements: Windows 10 or 11 · 200 MB free space
requirements_hi: Windows 10 या 11 · 200 MB खाली जगह
tagline_en: Merge, split and reorder PDF pages in seconds.
tagline_hi: PDF के पेज जोड़ें, अलग करें और क्रम बदलें — सेकंडों में।
website: https://example.com
---

<!-- en -->
A small desktop app for the boring PDF jobs, without any subscription.

- Merge many PDFs into one file
- Split a PDF by page range
- Drag to reorder pages
- Works fully offline

Best for office staff who handle scanned documents, invoices and reports every day.

<!-- hi -->
बिना किसी सब्सक्रिप्शन के PDF के झंझट वाले काम करने वाला छोटा डेस्कटॉप ऐप।

- कई PDF को एक फ़ाइल में जोड़ें
- पेज रेंज से PDF अलग करें
- पेजों का क्रम ड्रैग करके बदलें
- पूरी तरह ऑफ़लाइन काम करता है

उन लोगों के लिए बेहतर जो रोज़ स्कैन किए दस्तावेज़, इनवॉइस और रिपोर्ट संभालते हैं।
```

---

## Fields (front matter)

| Field | Zaroori? | Kya likhein |
| --- | --- | --- |
| `name` | Haan | Software ka display naam |
| `category` | Haan | `PDF`, `Documents`, `Spreadsheets`, `Images`, `Utilities`, `Security`, `Media`, `Developer`, `Other` |
| `platform` | Haan | `Windows`, `macOS`, `Linux`, `Web`, `Android`, `All` — ya comma se: `Windows, macOS` |
| `version` | Haan | Sirf number, jaise `2.4.0` (`v` khud lag jayega) |
| `icon` | Nahi | Ek emoji, jaise `📄`. Na ho to category se auto icon aata hai |
| `size` | Nahi | Jaise `12.4 MB`. Na ho to attached files se auto calculate hoga |
| `license` | Nahi | Jaise `Freeware`, `MIT`, `GPL-3.0` |
| `requirements` | Nahi | English mein system requirements |
| `requirements_hi` | Nahi | Hindi mein system requirements |
| `tagline_en` | Nahi | Card par dikhne wali 1-line English summary |
| `tagline_hi` | Nahi | Card par dikhne wali 1-line Hindi summary |
| `website` | Nahi | Software ki official site (optional) |

## Description (front matter ke baad)

- `<!-- en -->` ke neeche English description likhein.
- `<!-- hi -->` ke neeche Hindi description likhein.
- Agar sirf ek hi description likhein, to wahi dono languages ke liye dikhegi.
- Simple Markdown chalta hai: `- bullet`, `**bold**`, `[link](https://...)`, `### heading`.

## Achhe results ke tips

- **Tag** hamesha unique rakhein (version ke saath), warna GitHub purana tag reuse kar dega.
- **Draft** releases site par nahi dikhte — publish karna zaroori hai.
- **Pre-release** checkbox tick karne par site par "Pre-release" badge dikhta hai.
- Ek release mein multiple files attach kar sakte hain (Windows + macOS build, etc.).
- Description mein pehli 2–3 lines sabse important hain — card aur search result unhi se bante hain.
