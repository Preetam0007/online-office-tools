/**
 * Demo data — sirf tab dikhta hai jab config.js mein
 * owner/repo placeholder ho ya GitHub se data na aaye.
 *
 * Ye exactly wahi shape hai jo GitHub Releases API deta hai,
 * isliye ise dekh kar aap release body ka format samajh sakte hain.
 * Real software add karne ka tarika: docs/release-template.md
 */
window.OOT_DEMO = [
  {
    id: "demo-pdf-merge",
    tag_name: "pdf-merge-v2.4.0",
    name: "PDF Merge & Split",
    published_at: "2026-11-18T09:30:00Z",
    html_url: "",
    prerelease: false,
    body: `---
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
`,
    assets: [
      {
        name: "PDFMergeSplit-2.4.0-win64.exe",
        size: 13002342,
        download_count: 18432,
        browser_download_url: "",
        content_type: "application/octet-stream",
      },
    ],
  },

  {
    id: "demo-image-compressor",
    tag_name: "image-compressor-v1.9.2",
    name: "Image Compressor",
    published_at: "2026-10-27T12:00:00Z",
    html_url: "",
    prerelease: false,
    body: `---
name: Image Compressor
category: Images
platform: Windows, macOS
version: 1.9.2
icon: 🖼️
size: 6.1 MB
license: Freeware
requirements: Windows 10+ / macOS 12+ · 100 MB free space
requirements_hi: Windows 10+ / macOS 12+ · 100 MB खाली जगह
tagline_en: Shrink photos to a target size without visible quality loss.
tagline_hi: फ़ोटो का साइज़ कम करें, क्वालिटी बनी रहे।
---

<!-- en -->
Compress JPG, PNG and WebP images in bulk. Perfect before emailing files or uploading forms.

- Set a target size in KB
- Drag and drop hundreds of files
- Keep the original folder structure
- No watermark, no upload to a server

Great for job applications, government portals and email attachments with size limits.

<!-- hi -->
JPG, PNG और WebP इमेज एक साथ कम्प्रेस करें। ईमेल या फ़ॉर्म भेजने से पहले बहुत काम आता है।

- KB में टारगेट साइज़ तय करें
- सैकड़ों फ़ाइलें ड्रैग एंड ड्रॉप करें
- मूल फ़ोल्डर संरचना बनी रहती है
- कोई वॉटरमार्क नहीं, कहीं अपलोड नहीं होता

जॉब अप्लीकेशन, सरकारी पोर्टल और साइज़ लिमिट वाले ईमेल अटैचमेंट के लिए बेहतरीन।
`,
    assets: [
      {
        name: "ImageCompressor-1.9.2-setup.exe",
        size: 6396321,
        download_count: 9210,
        browser_download_url: "",
        content_type: "application/octet-stream",
      },
    ],
  },

  {
    id: "demo-sheet-cleaner",
    tag_name: "sheet-cleaner-v3.1.0",
    name: "Excel Sheet Cleaner",
    published_at: "2026-11-02T07:15:00Z",
    html_url: "",
    prerelease: false,
    body: `---
name: Excel Sheet Cleaner
category: Spreadsheets
platform: Windows
version: 3.1.0
icon: 📊
size: 4.8 MB
license: Freeware
requirements: Windows 10 or 11 · Microsoft Excel 2016+
requirements_hi: Windows 10 या 11 · Microsoft Excel 2016+
tagline_en: Remove duplicates, fix spacing and standardise messy sheets.
tagline_hi: डुप्लीकेट हटाएँ, स्पेसिंग ठीक करें और गंदी शीट साफ़ करें।
---

<!-- en -->
If you receive spreadsheets from many people, this add-in saves hours of manual cleanup.

- Remove duplicate rows in one click
- Trim extra spaces and fix capitalisation
- Split full names into first and last name
- Highlight empty or invalid cells

Made for accounts, HR and operations teams who live in Excel.

<!-- hi -->
अगर आपको कई लोगों से स्प्रेडशीट मिलती हैं, तो यह ऐड-इन घंटों का मैन्युअल काम बचाता है।

- एक क्लिक में डुप्लीकेट पंक्तियाँ हटाएँ
- अतिरिक्त स्पेस हटाएँ और केस ठीक करें
- पूरा नाम, पहले और अंतिम नाम में बाँटें
- खाली या गलत सेल हाइलाइट करें

अकाउंट्स, HR और ऑपरेशंस टीम के लिए बनाया गया है।
`,
    assets: [
      {
        name: "SheetCleaner-3.1.0.xlsm",
        size: 5033165,
        download_count: 7640,
        browser_download_url: "",
        content_type: "application/vnd.ms-excel.sheet.macroEnabled.12",
      },
    ],
  },

  {
    id: "demo-file-renamer",
    tag_name: "file-renamer-v5.0.1",
    name: "Batch File Renamer",
    published_at: "2026-09-14T10:45:00Z",
    html_url: "",
    prerelease: false,
    body: `---
name: Batch File Renamer
category: Utilities
platform: Windows
version: 5.0.1
icon: 🗂️
size: 2.2 MB
license: MIT
requirements: Windows 7 or newer
requirements_hi: Windows 7 या नया
tagline_en: Rename hundreds of files with rules and live preview.
tagline_hi: सैकड़ों फ़ाइलों का नाम नियमों से बदलें, पहले प्रीव्यू देखें।
---

<!-- en -->
A tiny, fast utility for renaming files in bulk. See the result before applying it.

- Add prefix, suffix, numbering or dates
- Find and replace text in names
- Change letter case
- Undo the last rename

Useful for photo archives, invoices, scanned documents and download folders.

<!-- hi -->
फ़ाइलों का नाम एक साथ बदलने वाला छोटा और तेज़ टूल। लगाने से पहले परिणाम दिखता है।

- प्रीफ़िक्स, सफ़िक्स, नंबर या तारीख जोड़ें
- नाम में टेक्स्ट खोजें और बदलें
- अक्षरों का केस बदलें
- पिछला रीनेम वापस करें

फ़ोटो आर्काइव, इनवॉइस, स्कैन किए दस्तावेज़ और डाउनलोड फ़ोल्डर के लिए उपयोगी।
`,
    assets: [
      {
        name: "BatchRenamer-5.0.1-portable.zip",
        size: 2306867,
        download_count: 12890,
        browser_download_url: "",
        content_type: "application/zip",
      },
    ],
  },

  {
    id: "demo-qr-studio",
    tag_name: "qr-studio-v1.4.0",
    name: "QR Code Studio",
    published_at: "2026-08-30T06:20:00Z",
    html_url: "",
    prerelease: false,
    body: `---
name: QR Code Studio
category: Utilities
platform: Windows, Web
version: 1.4.0
icon: 🔳
size: 3.3 MB
license: Freeware
requirements: Any modern browser for the web version
requirements_hi: वेब वर्ज़न के लिए कोई भी आधुनिक ब्राउज़र
tagline_en: Create QR codes for links, WiFi, UPI and plain text.
tagline_hi: लिंक, WiFi, UPI और टेक्स्ट के लिए QR कोड बनाएँ।
---

<!-- en -->
Generate clean QR codes and export them as PNG or SVG. No signup, no tracking.

- Link, text, WiFi and UPI templates
- Choose colours and logo
- Export at print-ready resolution
- Batch generate from a CSV file

Handy for shop counters, event badges, invoices and office notices.

<!-- hi -->
साफ़ QR कोड बनाएँ और PNG या SVG में सेव करें। कोई साइनअप नहीं, कोई ट्रैकिंग नहीं।

- लिंक, टेक्स्ट, WiFi और UPI टेम्पलेट
- रंग और लोगो चुनें
- प्रिंट-रेडी रेज़ोल्यूशन में एक्सपोर्ट
- CSV से एक साथ कई QR बनाएँ

दुकान के काउंटर, इवेंट बैज, इनवॉइस और ऑफिस नोटिस के लिए काम आता है।
`,
    assets: [
      {
        name: "QRCodeStudio-1.4.0.zip",
        size: 3460301,
        download_count: 15200,
        browser_download_url: "",
        content_type: "application/zip",
      },
    ],
  },

  {
    id: "demo-doc-scanner",
    tag_name: "doc-scanner-v2.0.3",
    name: "Doc Scanner",
    published_at: "2026-10-08T15:10:00Z",
    html_url: "",
    prerelease: false,
    body: `---
name: Doc Scanner
category: Images
platform: Android
version: 2.0.3
icon: 📷
size: 9.6 MB
license: Freeware
requirements: Android 8.0 or newer · Camera
requirements_hi: Android 8.0 या नया · कैमरा
tagline_en: Scan documents to clean PDFs right from your phone.
tagline_hi: फ़ोन से ही दस्तावेज़ स्कैन करके साफ़ PDF बनाएँ।
---

<!-- en -->
Turn paper into tidy, shareable PDFs. Everything stays on your device.

- Auto edge detection and straightening
- Black and white, grayscale or colour
- Combine pages into one PDF
- No ads, no cloud upload

Best for bills, ID copies, signed forms and quick office paperwork.

<!-- hi -->
कागज़ को साफ़, शेयर करने लायक PDF में बदलें। सब कुछ आपके फ़ोन में ही रहता है।

- किनारे अपने आप पकड़े और सीधा करे
- ब्लैक एंड व्हाइट, ग्रेस्केल या रंगीन
- कई पेज एक PDF में जोड़ें
- कोई विज्ञापन नहीं, क्लाउड अपलोड नहीं

बिल, ID कॉपी, साइन किए फ़ॉर्म और जल्दी के ऑफिस काम के लिए बेहतर।
`,
    assets: [
      {
        name: "DocScanner-2.0.3.apk",
        size: 10066330,
        download_count: 6740,
        browser_download_url: "",
        content_type: "application/vnd.android.package-archive",
      },
    ],
  },

  {
    id: "demo-passguard",
    tag_name: "passguard-v4.2.1",
    name: "PassGuard Password Manager",
    published_at: "2026-07-21T08:00:00Z",
    html_url: "",
    prerelease: false,
    body: `---
name: PassGuard Password Manager
category: Security
platform: Windows, macOS, Linux
version: 4.2.1
icon: 🔐
size: 18.7 MB
license: Open source (GPL-3.0)
requirements: 4 GB RAM · 150 MB free space
requirements_hi: 4 GB RAM · 150 MB खाली जगह
tagline_en: Keep work passwords in one encrypted vault.
tagline_hi: ऑफिस के सारे पासवर्ड एक एन्क्रिप्टेड वॉल्ट में रखें।
---

<!-- en -->
A local-first password vault. Your data is encrypted on your device, not in someone else's cloud.

- Strong password generator
- Auto-fill for desktop browsers
- Encrypted backup file
- Import from CSV

Recommended for small teams that share office accounts and need a safe record.

<!-- hi -->
लोकल-फ़र्स्ट पासवर्ड वॉल्ट। आपका डेटा आपके डिवाइस पर एन्क्रिप्ट होता है, किसी और के क्लाउड में नहीं।

- मज़बूत पासवर्ड जेनरेटर
- डेस्कटॉप ब्राउज़र में ऑटो-फ़िल
- एन्क्रिप्टेड बैकअप फ़ाइल
- CSV से इम्पोर्ट

छोटी टीमों के लिए अच्छा जो ऑफिस अकाउंट साझा करती हैं और सुरक्षित रिकॉर्ड चाहती हैं।
`,
    assets: [
      {
        name: "PassGuard-4.2.1-win64.zip",
        size: 19608371,
        download_count: 4310,
        browser_download_url: "",
        content_type: "application/zip",
      },
    ],
  },

  {
    id: "demo-video-trimmer",
    tag_name: "video-trimmer-v2.0.0",
    name: "Quick Video Trimmer",
    published_at: "2026-11-10T11:40:00Z",
    html_url: "",
    prerelease: false,
    body: `---
name: Quick Video Trimmer
category: Media
platform: Windows
version: 2.0.0
icon: 🎬
size: 32.5 MB
license: Freeware
requirements: Windows 10 or 11 · 2 GB RAM
requirements_hi: Windows 10 या 11 · 2 GB RAM
tagline_en: Cut and join video clips without re-encoding.
tagline_hi: वीडियो काटें और जोड़ें, बिना री-एन्कोडिंग।
---

<!-- en -->
Trim meeting recordings, demos and presentations in seconds. Quality stays exactly the same.

- Cut by timeline or timestamps
- Join multiple clips
- Export without quality loss
- Supports MP4, MOV, MKV and WebM

Handy for training videos, screen recordings and sharing short clips on WhatsApp.

<!-- hi -->
मीटिंग रिकॉर्डिंग, डेमो और प्रेज़ेंटेशन सेकंडों में काटें। क्वालिटी बिल्कुल वैसी ही रहती है।

- टाइमलाइन या टाइमस्टैम्प से काटें
- कई क्लिप जोड़ें
- बिना क्वालिटी लॉस के एक्सपोर्ट
- MP4, MOV, MKV और WebM सपोर्ट

ट्रेनिंग वीडियो, स्क्रीन रिकॉर्डिंग और WhatsApp पर छोटे क्लिप भेजने के लिए उपयोगी।
`,
    assets: [
      {
        name: "QuickTrimmer-2.0.0-win64.exe",
        size: 34078720,
        download_count: 2870,
        browser_download_url: "",
        content_type: "application/octet-stream",
      },
    ],
  },

  {
    id: "demo-resume-builder",
    tag_name: "resume-builder-v1.6.3",
    name: "Resume Builder Pro",
    published_at: "2026-10-05T13:25:00Z",
    html_url: "",
    prerelease: false,
    body: `---
name: Resume Builder Pro
category: Documents
platform: Windows, Web
version: 1.6.3
icon: 📝
size: 3.3 MB
license: Freeware
requirements: Any modern browser for the web version
requirements_hi: वेब वर्ज़न के लिए कोई भी आधुनिक ब्राउज़र
tagline_en: Build a clean, ATS-friendly resume in minutes.
tagline_hi: कुछ मिनटों में साफ़, ATS-फ़्रेंडली रिज़्यूमे बनाएँ।
---

<!-- en -->
Fill simple fields and get a professional resume as PDF. No account needed.

- 6 clean templates
- ATS-friendly layout
- Live preview while typing
- Export to PDF with one click

Made for freshers and working professionals who need a quick update before applying.

<!-- hi -->
आसान फ़ील्ड भरें और प्रोफ़ेशनल रिज़्यूमे PDF में पाएँ। कोई अकाउंट नहीं चाहिए।

- 6 साफ़ टेम्पलेट
- ATS-फ़्रेंडली लेआउट
- टाइप करते समय लाइव प्रीव्यू
- एक क्लिक में PDF एक्सपोर्ट

फ्रेशर्स और काम करने वाले लोगों के लिए, जिन्हें अप्लाई करने से पहले जल्दी अपडेट चाहिए।
`,
    assets: [
      {
        name: "ResumeBuilder-1.6.3.zip",
        size: 3460301,
        download_count: 15200,
        browser_download_url: "",
        content_type: "application/zip",
      },
    ],
  },
];
