# 🌿 Daily Bio-monitoring Report — PWA + Word Export

**Endemic Environmental Services**

---

## What This Is

A mobile-friendly Progressive Web App (PWA) for filling out daily bio-monitoring reports in the field — including offline. When back in reception, export a fully formatted **Word document** that matches the Endemic Environmental Services master template, ready to send to contractors, Caltrans, or CDFW.

---

## One-Time Setup (Do This Once Per Computer)

### Requirements
- **Node.js** (free): https://nodejs.org — download and install the LTS version
- The `docx` npm package (install by running the command below)

### Steps

1. **Install the docx package** — open Terminal (Mac) or Command Prompt (Windows) and run:
   ```
   npm install -g docx
   ```

2. **Start the local server** — in Terminal, navigate to this folder and run:
   ```
   node server.js
   ```
   The app will open automatically in your browser at http://localhost:3000

3. **Add to phone home screen** (for field use):
   - On iPhone: tap the Share button → "Add to Home Screen"
   - On Android: tap the browser menu → "Add to Home Screen" or "Install App"
   - The app will then work **fully offline** after first load

---

## Daily Use

1. Start the server on your office computer: `node server.js`
2. Open the app on your phone (from home screen shortcut or http://localhost:3000 if on the same WiFi)
3. Fill out the form in the field — it **auto-saves every 90 seconds** and works offline
4. When back at the office, tap **📝 Word** to download the formatted `.docx`
5. Tap **📄 PDF** to print or save a PDF directly from the browser

---

## File Structure

```
bioreport/
├── index.html        ← The app (open this in a browser)
├── server.js         ← Local server (run with: node server.js)
├── generate_docx.js  ← Word document generator
├── logo.png          ← Endemic Environmental Services logo
├── logo_b64.js       ← Logo embedded for offline use
├── manifest.json     ← PWA install config
├── sw.js             ← Service worker (enables offline)
└── README.md         ← This file
```

---

## Word Document Output

The exported `.docx` matches the master template:
- ✅ Endemic Environmental Services logo + header on every page
- ✅ Maroon rule under header
- ✅ Cambria section headings (centered, bold, underlined)
- ✅ Calibri body text with bold-underline field labels
- ✅ Two-column layout for Date/Day and Start/End times
- ✅ Bullet points for notes and activity lists
- ✅ All repeatable sections (nests, roosts, species, etc.)
- ✅ Photos at 4.75" × 3.8" with Figure captions

---

## Offline Notes

- **Form data** auto-saves to the phone's local storage every 90 seconds (tap 💾 to save manually)
- **Photos** are stored in memory during the session — they do NOT persist if you close the app
  - Recommendation: take photos, fill captions, export Word doc, then close
- The Word export requires the local server to be running on a computer with internet/WiFi access
- PDF export works fully offline from the browser's print dialog

---

## Troubleshooting

**"Cannot reach local server"** when clicking Word export:
- Make sure `node server.js` is running
- Make sure your phone is on the same WiFi as the computer running the server
- Access the app via the computer's IP address (e.g. http://192.168.1.x:3000) instead of localhost

**App not loading offline:**
- Open the app once while online to cache it, then it works offline

**Node.js not found:**
- Download from https://nodejs.org and install the LTS version, then restart Terminal
