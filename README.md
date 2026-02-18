# SharePoint Whisper Transcription Demo

Local Python 3.11 watcher that polls a SharePoint library, converts any audio/video via ffmpeg, transcribes with Whisper (CPU by default), creates an AI bullet-summary, uploads a .docx transcript into `Transcription Conversions`, and emails the docx to the person who uploaded the file. Core logic lives in a single file: `run_watcher.py`.

## Prerequisites
- Python 3.11
- ffmpeg (and ffprobe for duration; install via Homebrew: `brew install ffmpeg`)
- SharePoint app registration with client credentials and Sites.ReadWrite.All/Files.ReadWrite.All Graph permissions
- (Optional) GPU/CUDA/Metal if you want faster Whisper

## Setup
1) Create and activate a virtualenv (recommended)
   ```bash
   python3.11 -m venv .venv
   source .venv/bin/activate
   ```
2) Install dependencies
   ```bash
   pip install -r requirements.txt
   ```
3) Create `.env` from the template
   ```bash
   cp .env.example .env
   # fill in TENANT_ID, CLIENT_ID, CLIENT_SECRET, SHAREPOINT_SITE_URL, LIBRARY_NAME, etc.
   ```
4) Ensure ffmpeg is on your PATH or set `FFMPEG_PATH` in `.env`.
5) Set OpenAI + email settings:
   - `OPENAI_API_KEY` (required for the executive summary; `OPENAI_MODEL` defaults to `gpt-3.5-turbo`)
   - Gmail SMTP: create an App Password (Google Account → Security → 2FA → App Passwords) and set `SMTP_USERNAME` (your Gmail) + `SMTP_PASSWORD` (app password). `SMTP_HOST=smtp.gmail.com`, `SMTP_PORT=587`, `SMTP_FROM` can match your Gmail.

## Discover site/drive IDs and validate folders
Use the helper script to confirm your SharePoint config before running the watcher:
```bash
python scripts/discover_sharepoint_ids.py
```
It prints `site_id`, `drive_id`, and whether `INCOMING_FOLDER_PATH` and `OUTPUT_FOLDER_PATH` are reachable. Fix library or folder names if you see access errors.

## Run the watcher
```bash
python run_watcher.py
```
- Poll interval: `POLL_SECONDS` (default 15s)
- Idempotent: skips items whose `eTag` already processed; reprocesses when `eTag` changes
- Size guard: skips files larger than `MAX_FILE_MB`
- Temp files live under `temp/` (removed unless `KEEP_TEMP_FILES=true`)
- State DB: `data.sqlite3`
- Logs: `logs/app.log` plus console
- Outputs:
  - Uploads transcript `.docx` to SharePoint `OUTPUT_FOLDER_PATH`
  - Emails the `.docx` to the file uploader (via SMTP). Summary is inside the docx, not in the email body.

## How it works
- Polls `INCOMING_FOLDER_PATH` in the specified SharePoint library
- Downloads each new/changed file, converts to 16kHz mono WAV via ffmpeg
- Transcribes with faster-whisper (fallback to openai-whisper)
- Builds a .docx titled with the normalized original name; includes an executive-summary bullet list, full transcript, and segments
- Uploads the docx to `OUTPUT_FOLDER_PATH` (created if missing) and emails it to the uploader

## Testing the flow
1) Drop any audio/video file into the configured incoming folder in SharePoint.
2) Wait for the watcher loop (or restart to force immediate run).
3) Check `Transcription Conversions` for the generated `.docx`.

## Configuration reference
Environment variables (from `.env`):
- `TENANT_ID`, `CLIENT_ID`, `CLIENT_SECRET` (app-only Graph credentials)
- `SHAREPOINT_SITE_URL` (e.g., `https://tenant.sharepoint.com/sites/TranscriptionTests`)
- `LIBRARY_NAME` (e.g., `Transcriptions`)
- `INCOMING_FOLDER_PATH`, `OUTPUT_FOLDER_PATH`
- `POLL_SECONDS`, `MAX_CONCURRENT`, `MAX_FILE_MB`
- Whisper: `WHISPER_MODEL_SIZE` (default `small`), `WHISPER_DEVICE` (`cpu`), `WHISPER_COMPUTE_TYPE` (`int8`)
- `FFMPEG_PATH`, `KEEP_TEMP_FILES`
- OpenAI summary: `OPENAI_API_KEY`, `OPENAI_MODEL` (default `gpt-3.5-turbo`)
- Email (Gmail): `SMTP_HOST` (smtp.gmail.com), `SMTP_PORT` (587), `SMTP_USERNAME`, `SMTP_PASSWORD` (app password), `SMTP_FROM`

## Troubleshooting
- **Auth/permission errors**: Ensure the app registration has Sites.ReadWrite.All and Files.ReadWrite.All delegated to application permissions; re-consent. Double-check TENANT_ID/CLIENT_ID/CLIENT_SECRET.
- **Library not found**: Verify `LIBRARY_NAME` matches exactly what SharePoint shows (case-insensitive). Use `scripts/discover_sharepoint_ids.py` to list drives and confirm.
- **Folder missing**: Confirm `INCOMING_FOLDER_PATH` exists. The output folder is auto-created; incoming is not.
- **ffmpeg not found**: Install ffmpeg or point `FFMPEG_PATH` to the binary.
- **Whisper performance**: Use `WHISPER_DEVICE=gpu` (if supported) and adjust `WHISPER_COMPUTE_TYPE=float16` for faster decoding.
- **Email issues**: For Gmail, use an App Password (requires 2FA). Ensure `SMTP_USERNAME/PASSWORD` are set; we send via STARTTLS on port 587. Summary lives in the docx, not the email body.

## Notes
- The watcher is polling-based (no webhooks) and CPU-friendly by default.
- All processing is local; no paid API usage.
- For large backlogs, increase `MAX_CONCURRENT`, but CPU-bound Whisper may limit throughput.
