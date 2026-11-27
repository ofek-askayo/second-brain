# Second Brain – voice capture app

A minimal phone web app (PWA): opens straight into recording, with huge pause and stop buttons,
discard, and Bluetooth media-button control. Saved recordings are converted to 16 kHz WAV,
queued on the phone (IndexedDB) and uploaded to a Google Apps Script backend that stores them
in Drive and transcribes them with Gemini.

- `app/` – the phone app (installable PWA, offline queue, background sync)
- `apps-script/Code.gs` – the backend; all settings live in Script Properties, none in code
- `app/prototype/` – the first recording prototype
