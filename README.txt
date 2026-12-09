Google Cloud Text-to-Speech (VB6 Example v2)
============================================

Overview
--------
This VB6 sample app calls the Google Cloud Text-to-Speech REST API (v1 voices and text:synthesize) to convert text into WAV, MP3, or OGG Opus audio. It uses standard VB6 controls and built-in Windows DLLs, with no external OCX controls to register.

What Is New in v2
-----------------
- No OCXs: replaces Inet, Windows Media Player, MCI32, and MSComCtl with WinHTTP 5.1, WinMM, and standard VB6 controls.
- Fast JSON: replaces JsonBag and manual string templates with JSonFast and JSonWrite for UTF-8 parsing and serialization.
- Reliable HTTP and Auth: streams synthesis replies async into a byte buffer, bypasses slow Windows auto-proxy lookups, retries once on HTTP 401, and refreshes OAuth tokens every 50 minutes.
- Native Audio Playback: decodes Base64 audio straight to bytes and plays WAV and MP3 files via winmm.dll, or saves WAV, MP3, and OGG files to disk.
- Unicode Console Capture: runs gcloud silently in the background without flashing a command window.

Google Cloud Setup (Required Before First Run)
----------------------------------------------
Google Cloud TTS has a free monthly tier, but you must set up a project, billing, an API key, and a service account on the same project.

1. Sign in to Google Cloud Console (console.cloud.google.com) and create or select a project.
2. Link a billing account to that project (required by Google even for free tier usage).
3. Enable the "Cloud Text-to-Speech API" (texttospeech.googleapis.com) on that project.
4. Create an API Key under "APIs & Services -> Credentials -> Create Credentials -> API Key". Save this key to paste into the app so it can download the voice list.
5. Create a Service Account under "IAM & Admin -> Service Accounts -> Create Service Account".
6. Grant that service account the "Service Usage Consumer" role (or Editor while testing). Without a role, synthesis calls fail with Permission Denied.
7. Open the service account, go to the Keys tab, choose "Add Key -> Create new key -> JSON", and save the file next to the EXE (or project folder in the IDE) as:
   application_default_credentials.json
8. Download and install the Google Cloud SDK (gcloud CLI), then open a command prompt and activate the service account once:
   gcloud auth activate-service-account --key-file="C:\path\to\application_default_credentials.json"
   gcloud config set project YOUR_PROJECT_ID
9. Verify your setup in the command prompt before running the app:
   gcloud auth list
   gcloud auth print-access-token

Note: Keep your API key and application_default_credentials.json private. Never upload or share them.

Using the App
-------------
1. Open GoogleCloudTTS.vbp in VB6 (or run the compiled EXE). The app grabs an OAuth access token at startup via gcloud and loads cached voices (or fetches fresh ones if you have an API key saved).
2. Paste your API Key and click "Fetch Voices" to download the current Google voice list into voices.dat.
3. Choose a Locale, Gender, and Voice Name, then adjust Speed, Pitch, and Gain if needed.
4. Pick WAV (LINEAR16), MP3, or OGG Opus, type your text, and click "Speak" (or "Save Audio..." to export a file).
5. Click "Read README" anytime to load this file and hear it read aloud.

Voice Speed and Model Notes
---------------------------
- Standard, WaveNet, and Neural2 voices are fast (usually 0.3 to 0.7 seconds).
- Chirp3-HD voices offer natural quality in about 2 seconds.
- Bare voice names without a hyphen (such as Achernar or Aoede) use Gemini LLM TTS models. They take around 20 to 30 seconds to synthesize and require your Google Cloud Project ID in the Project ID box.
- Google limits synthesis requests to 5,000 characters. For longer text, split it into chunks of about 1,000 characters.
- OGG Opus is supported for saving to disk (WinMM plays WAV and MP3 directly).

Project Files
-------------
- GoogleCloudTTS.vbp : VB6 project file
- frmMain.frm        : Main form and UI logic
- modMain.bas        : Startup, byte file helpers, and Save dialog
- modCommandPipe.bas : Hidden Unicode process capture for gcloud
- cGoogleTTS.cls     : TTS REST client, token refresh, and voice cache
- cAudioPlayer.cls   : Native WinMM audio player
- JSonFast.cls       : High-speed JSON parser
- JSonWrite.cls      : Streaming UTF-8 JSON writer
- README.txt         : Setup and usage guide
