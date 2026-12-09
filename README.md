# VB6-Google-TTS

A Visual Basic 6 client for the Google Cloud Text-to-Speech REST API (`v1/voices` and `v1/text:synthesize`) with no external OCX dependencies.

Updated from the original VBForums example to drop all third-party controls (`MSINET.Ocx`, `wmp.dll`, `mci32.Ocx`, `mscomctl.OCX`, `VBCCR18.OCX`) and `JsonBag` in favor of WinHTTP 5.1, WinMM, `JSonFast`, and `JSonWrite`.

## Features

- **No External OCXs:** Built with intrinsic VB6 controls and standard Windows DLLs (`winhttpcom.dll`, `winmm.dll`, `crypt32.dll`, `comdlg32.dll`, `kernel32.dll`).
- **Fast JSON:** Uses `JSonFast.cls` and `JSonWrite.cls` for UTF-8 parsing and serialization instead of string templates or `JsonBag`.
- **Async WinHTTP & Auth Recovery:** Streams synthesis responses into a byte buffer, skips slow Windows auto-proxy lookups, retries once on HTTP 401 with a fresh token, and refreshes OAuth tokens every 50 minutes.
- **Native Playback & File Export:** Decodes Base64 audio straight to bytes via `CryptStringToBinaryW`, plays WAV and MP3 via `winmm.dll`, and saves WAV, MP3, or OGG Opus files to disk.
- **Silent `gcloud` Capture:** Captures `gcloud auth print-access-token` output via `CreateProcessW` with no flashing console window.
- **Read README Button:** Loads `README.txt` and speaks it aloud right inside the app.

## Google Cloud Setup

Google Cloud TTS includes a free monthly tier, but your project needs billing linked and both an API key and a service account configured on the same project.

1. Sign in to [Google Cloud Console](https://console.cloud.google.com/) and create or select a project.
2. Link a billing account to that project (required by Google even for free tier usage).
3. Enable the **Cloud Text-to-Speech API** (`texttospeech.googleapis.com`).
4. Create an **API Key** under **APIs & Services -> Credentials -> Create Credentials -> API Key** (used to fetch the voice list).
5. Create a **Service Account** under **IAM & Admin -> Service Accounts -> Create Service Account**.
6. Grant that service account the **Service Usage Consumer** role (or **Editor** while testing). Without a role, synthesis calls fail with `Permission Denied`.
7. Open the service account -> **Keys -> Add Key -> Create new key -> JSON**, and save it next to the EXE (or project folder in the IDE) as:
   `application_default_credentials.json`
8. Install the [Google Cloud SDK](https://cloud.google.com/sdk/docs/install) (`gcloud` CLI), then activate the service account once from a command prompt:
   ```bat
   gcloud auth activate-service-account --key-file="C:\path\to\application_default_credentials.json"
   gcloud config set project YOUR_PROJECT_ID
   ```
9. Verify token output before running the app:
   ```bat
   gcloud auth list
   gcloud auth print-access-token
   ```

> **Note:** Keep `application_default_credentials.json` and your API key private. `.gitignore` excludes `*.json` so credentials stay out of git.

## Usage

1. Open `GoogleCloudTTS.vbp` in VB6 (or run the compiled EXE).
2. Paste your API Key and click **Fetch Voices** to download the current Google voice list into `voices.dat`.
3. Select a **Locale**, **Gender**, and **Voice Name**, and adjust Speed, Pitch, or Gain if needed.
4. Pick **WAV (LINEAR16)**, **MP3**, or **OGG Opus**, enter text, and click **Speak** (or **Save Audio...**).
5. Click **Read README** to load `README.txt` and hear it read aloud.

## Voice Speed & Model Notes

- **Standard, WaveNet, and Neural2** voices typically respond in **0.3 to 0.7 seconds**.
- **Chirp3-HD** voices respond in around **2 seconds**.
- **Bare voice names** with no hyphen (such as `Achernar` or `Aoede`) route to Gemini LLM TTS models (`gemini-2.5-flash-tts`), take around **20 to 30 seconds** per request, and require your **Project ID** in the Project ID field.
- Google caps synthesis requests at **5,000 characters**; for longer text, split into ~1,000-char chunks.
- **OGG Opus** is supported for saving to disk (WinMM plays WAV and MP3 directly).

## Project Files

| File | Purpose |
| :--- | :--- |
| `GoogleCloudTTS.vbp` | VB6 project file |
| `frmMain.frm` / `frmMain.frx` | Main form and UI logic |
| `modMain.bas` | Startup, byte file helpers, and native Save dialog |
| `modCommandPipe.bas` | Hidden Unicode process capture for `gcloud` |
| `cGoogleTTS.cls` | TTS REST client, token refresh, and voice cache |
| `cAudioPlayer.cls` | Native WinMM WAV/MP3 playback |
| `JSonFast.cls` | Fast UTF-8 JSON parser |
| `JSonWrite.cls` | Streaming UTF-8 JSON writer |
| `README.txt` | Plain-text guide (used by **Read README**) |
