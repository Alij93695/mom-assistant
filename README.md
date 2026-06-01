# AI Note-Taker & M.O.M. Creator (MS Teams Extension)

A standalone Single Page Application (SPA) designed to act as an MS Teams extension/companion. It provides active live note-taking, voice dictation, and automated Minutes of Meeting (M.O.M.) generation with rich interactive checkboxes and dedicated copy features.

---

## Features
1. **Teams Styling:** Built using MS Teams dark and light themes, including Microsoft's Fluent UI color palettes.
2. **Active Live Note-taking:** Dynamic markdown editor to quickly capture bullets, headers, and comments.
3. **Voice Dictation:** Built-in Web Speech API dictation support allowing voice-to-text input in real time.
4. **AI Generation:**
   - **Gemini API:** Configure an API Key in settings to send your notes to `gemini-1.5-flash` for high-quality M.O.M. reports.
   - **Local NLP Fallback:** Works fully offline with a local regex analyzer that parses action items, dates, and assignees.
5. **Copy & Export Hub:** Copy raw markdown, plain text, or highly formatted MS Teams-ready chat messages in one click.

---

## Local Development & Setup

1. **Serve Files Locally:**
   Teams requires secure content loading (`https`). For local testing, you can spin up a secure dev server or simple HTTP server.
   
   - If using **Python** (built-in):
     ```bash
     python -m http.server 8080
     ```
   - If using **Node.js** (`http-server`):
     ```bash
     npx http-server -p 8080
     ```

2. **Open in Browser:**
   Visit `http://localhost:8080` (or the respective port) to load the page directly in your browser.

---

## Sideloading into Microsoft Teams

To load this note-taker directly inside Microsoft Teams as a custom personal tab:

### 1. Build the Manifest Package
Microsoft Teams requires custom apps to be uploaded as a `.zip` file containing:
- `manifest.json` (Included in this project folder)
- `color.png` (App icon in color, must be 192x192 pixels)
- `outline.png` (App icon outline, must be 32x32 pixels, transparent white/gray)

We have provided placeholder icons or you can create your own PNG images with the filenames `color.png` and `outline.png`.

### 2. Zip the Files
Select `manifest.json`, `color.png`, and `outline.png` and compress them into a zip file named `app-package.zip`. Make sure the files are at the root level of the zip (not inside a subfolder).

### 3. Upload to Microsoft Teams
1. Open **Microsoft Teams** (web or desktop client).
2. Click on **Apps** in the bottom-left sidebar.
3. Click on **Manage your apps** (link at the bottom).
4. Click **Upload an app** -> **Upload a custom app**.
5. Select your `app-package.zip` file.
6. Click **Add** to install the app as a personal tab.

*Note: Custom app upload (sideloading) must be enabled by your MS Teams administrator in the Teams Admin Center under Teams apps -> Setup policies.*

---

## API Configuration (Optional)
To use real AI synthesis:
1. Navigate to the **Settings** view in the application.
2. Enter your **Gemini API Key** (obtainable from [Google AI Studio](https://aistudio.google.com/)).
3. (Optional) Customize the target system prompt instructions.
4. Click save; the app will now communicate directly with Google's Gemini LLM to synthesize meetings.
