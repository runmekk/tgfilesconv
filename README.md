# Telegram File Converter, Translator & OCR Bot

A Python Telegram bot that converts **PDF, Word (`.docx`/`.doc`), Excel (`.xlsx`/`.xls`), and Images/Photos (`.jpg`, `.png`, `.webp`, `.bmp`, `.tiff`)** into **PDF, Word (`.docx`), Excel (`.xlsx`), or JPG (`.jpg`)** — with **exact 1:1 page-count preservation**, **Tamil & English OCR** (printed & handwritten), and **Gemini Free API** powered translation & handwriting recognition.

## Features

- **Output formats:** `PDF (.pdf)`, `Word (.docx)`, `Excel (.xlsx)`, **`JPG (.jpg)`**
  - Multi-page documents exported to JPG send every page in order (`page1.jpg`, `page2.jpg`, ...; zipped automatically if > 10 pages).
- **Exact Same Page Count (1:1 Page Preservation):**
  - Automatically measures the uploaded document's page count and tightens fonts/spacing/margins when translated Tamil text expands so **N input pages → N output pages**!
  - Works across PDF, Word, Excel (1 page per standard sheet), Images (1 page), and Scanned PDFs.
- **Gemini Free API Integration (Translation + Handwriting OCR):**
  - Set `GEMINI_API_KEY` (free key from [Google AI Studio](https://aistudio.google.com/apikey)) in `.env`.
  - Uses `gemini-2.5-flash` as the primary backend for natural Tamil/multilingual JSON-batch translation AND high-accuracy handwritten/printed OCR.
  - Automatically falls back to **Google GTX translation** + **offline Tesseract OCR (`tam+eng`)** if `GEMINI_API_KEY` is missing or hits a temporary rate limit.
- **Cloud-Ready 24/7 Hosting:**
  - Includes `Dockerfile`, `docker-compose.yml`, `render.yaml`, and a built-in `/health` HTTP endpoint (auto-enabled whenever `PORT` env var is set).

## 24/7 Cloud Deployment from GitHub

### Option A: Render (Easy 1-Click Docker Blueprint)
1. Push this repo to GitHub.
2. Go to [Render](https://render.com) → **New** → **Blueprint** → select this GitHub repo.
3. Render automatically reads `render.yaml` (`Dockerfile` + `/health`).
4. Enter your secrets:
   - `TELEGRAM_BOT_TOKEN` (from [@BotFather](https://t.me/BotFather))
   - `GEMINI_API_KEY` (free key from [Google AI Studio](https://aistudio.google.com/apikey))
5. Click **Apply** — deployed! *(On Render's free tier, the service sleeps after 15 min idle; ping `https://<your-service>.onrender.com/health` every 10 min using UptimeRobot/cron-job.org to keep it awake, or use Starter plan.)*

### Option B: Oracle Cloud Always Free VM (True 24/7 Free Forever)
1. SSH into your Ubuntu VM with Docker installed.
2. Clone your repo, create `.env` from `.env.example`, and run:
   ```bash
   docker compose up -d --build
   ```

### Option C: Local Run (Linux / Ubuntu)
```bash
sudo apt-get update && sudo apt-get install -y \
  libreoffice-writer libreoffice-calc \
  tesseract-ocr tesseract-ocr-tam tesseract-ocr-eng \
  fonts-noto-core fonts-lohit-taml poppler-utils python3-venv

cp .env.example .env
# Edit .env with TELEGRAM_BOT_TOKEN and GEMINI_API_KEY
chmod +x run.sh
./run.sh
```

## Bot Commands
- `/start` — Welcome message & Gemini/OCR status
- `/help` — Usage guide for documents, JPG export & handwritten OCR
- `/languages` — List all supported languages
- `/cancel` — Cancel a pending upload
