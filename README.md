# Sarvam Meeting Notetaker (India Voice Studio)

Turn Tanglish (Tamil + English) and 22 Indian-language meeting recordings into structured English `.docx` notes with speaker diarization and real-time ₹ credit tracking.

## Features
- **Batch Speech-to-Text (`saaras:v4`):** Supports Tamil/Tanglish, Hindi/Hinglish, Telugu, Kannada, Malayalam, Marathi, Bengali, Gujarati, English (India), and auto-detection.
- **Speaker Diarization:** Labels speakers (`Speaker 0`, `Speaker 1`, etc.) with timestamps.
- **Executive `.docx` Notes (`sarvam-105b`):** Generates Executive Summary, Key Discussion Points, Decisions Made, Action Items, Open Questions, and Full Speaker-Labeled Transcript.
- **Credits & Usage Tracker:** Tracks estimated ₹ spent per meeting and remaining audio minutes out of your ₹100 Sarvam free credits.

## Run Locally
```bash
npm install
# Add SARVAM_API_KEY=... to .env
npm start
```
Open http://localhost:3000.

## Deploy Live (Render.com Free Tier)
1. Push this repository to GitHub.
2. Go to [render.com](https://render.com) -> **New +** -> **Blueprint** (or **Web Service**) and connect your GitHub repo.
3. Add environment variable `SARVAM_API_KEY` with your Sarvam API key.
4. Click **Deploy** — you will get a live `https://...onrender.com` URL.
