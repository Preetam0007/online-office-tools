# Developer Protection Checklist

Ye checklist batati hai ki ek free software portal chalane wale developer ke liye kaunsi cheezein
asli bachav karti hain — aur kaunsi sirf dikhawe ke liye hain.

> Important: koi bhi legal text 100% guarantee nahi deta ki koi case hi na kare. Ye documents risk
> kam karte hain, khatam nahi. Bada launch karne se pehle ek Indian lawyer se review karayein.

## 1. Sabse bada risk: galat software host karna

Sabse zyada legal trouble in cheezon se hota hai:

- pirated / cracked / keygen / activator software
- kisi aur ka software bina permission distribute karna
- malware / spyware / bundled adware

**Rule:** sirf wahi software list karein jiske aap khud author hain, ya jiska license redistribution
allow karta hai (MIT, Apache-2.0, BSD, etc.). "Free download" ka matlab redistribution ka right nahi
hota.

## 2. Apne installer ke andar ke libraries ke license check karein

Ye sabse common chhoota hua risk hai. Agar aapka installer kisi **AGPL / GPL** library ko bundle
karta hai, to uske terms poore binary par lag sakte hain:

- **AGPL** (jaise PyMuPDF/MuPDF, Ghostscript) — network use par bhi source disclosure maangta hai;
  closed-source .exe distribute karna license violation ho sakta hai.
- **GPL** — distributed binary ke saath source + license text chahiye.
- **LGPL** — dynamic linking + notices ke saath usually theek.
- **MIT / BSD / Apache-2.0** — generally safe, bas copyright notice aur (Apache) NOTICE file rakhein.

**Action:** apne PDF Studio ke `requirements.txt` / bundled libraries ki list banayein, har ek ka
license note karein, aur installer ke saath `THIRD-PARTY-LICENSES.txt` ship karein. AGPL wali
library ho to ya (a) source release karein, ya (b) commercial license lein, ya (c) us library ko
hatayein.

## 3. Proof rakhein (evidence)

Kisi complaint ke waqt ye cheezein bachati hain:

- har release ka source/tag, publish date aur SHA-256 hash
- software ka apna license + aapki ownership ka proof
- third-party software ke liye: author ki permission / license ka screenshot ya email
- takedown requests ka record aur action ka date

`docs/releases/` mein release body + checksum already saved hai — isi tarah har naye tool ka record
rakhein.

## 4. Site par jo legal documents hone chahiye

`public/legal.html` mein ye sab live hain:

- [x] Terms of Use
- [x] Disclaimer — software "as is", no warranty
- [x] Limitation of Liability
- [x] Copyright & IP (© 2026 Preetam Sahu, All rights reserved)
- [x] Privacy Policy — no accounts/payments, local storage only
- [x] Prohibited content & malware policy
- [x] Takedown & grievance process (24h acknowledge / 15 days resolve)
- [x] Indemnity — user aur software publisher ke liye

Repo root mein `LICENSE` bhi hai (proprietary, all rights reserved).

## 5. India-specific baatein

- **IT Act / Intermediary Rules 2021:** agar aap doosron ka content host karte hain, to safe harbour
  ke liye terms + privacy policy publish karna, grievance officer ka naam/contact dena, aur
  court/sarkari notice par 36 hours ke andar content hatana expected hai. Abhi aap khud ka software
  host kar rahe hain, isliye risk kam hai — par portal par doosron ka software aane se pehle ye
  process ready rakhein.
- **DPDP Act 2023:** kyunki site koi personal data collect nahi karti (sirf browser localStorage),
  exposure bahut kam hai. Kabhi email/newsletter/analytics add karein to privacy policy update karein.
- **Copyright:** apne software ka copyright notice source aur installer dono mein rakhein
  (`© 2026 Preetam Sahu`). Registration optional hai, par proof ke liye accha hai.
- **Consumer law:** free service hone se liability kam hoti hai, par apni negligence ya fraud ki
  liability contract se poori tarah nahi hata sakte. Isliye malware-free files aur working checksum
  sabse zaroori hai.

## 6. Practical safety (legal se zyada kaam ki)

- Installer ko **code-sign** karein (OV/EV certificate). Isse SmartScreen warning aur "virus"
  complaints kam hoti hain — legal risk bhi kam.
- Har release ke saath **SHA-256 checksum** publish karein (already ho raha hai).
- Public contact ke liye sirf GitHub use karein; personal address/phone site par na rakhein.
- Domain WHOIS privacy on rakhein.
- "Urgent malware" ke liye ek clear contact route rakhein (legal page par hai).
- Kisi bhi suspicious file ko turant delist karein — delay hi sabse bada risk hai.

## 7. Kya nahi karna

- ❌ "No one can sue me" type claims likhna — court ise ignore karta hai.
- ❌ Doosron ka paid software "free" mein daalna.
- ❌ Software ka naam/logo kisi aur ke product se milte-julte use karna.
- ❌ Fake download counts ya fake reviews lagana.
- ❌ Bina permission kisi ka installer re-upload karna.
