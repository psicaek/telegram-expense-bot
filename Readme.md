# Expense Tracker & Receipt Scanner

Self-hosted FastAPI service that automatically tracks personal expenses from **iPhone receipt photos** and **ING bank notifications**, extracts structured data using **Google Gemini AI**, logs everything into yearly **Excel spreadsheets**, and syncs all files to **Nextcloud** via WebDAV.

## Features

- **AI Receipt Scanning (`/upload-receipt`)**: Send a receipt photo via iOS Shortcuts. The server compresses and auto-rotates the image, extracts date, store, category, and total amount using Gemini AI, and saves the receipt.
- **Supermarket Item Breakdown**: Automatically detects major German supermarkets (`REWE`, `LIDL`, `DM`, `ALDI`, `EDEKA`) and logs individual line items (name, quantity, price, item category) into a separate `supermarket_YYYY.xlsx` file.
- **ING Bank Webhook (`/ing-webhook`)**: Receives card payment notifications and logs them automatically.
- **Duplicate Detection**: Prevents double-counting when both an ING notification and a receipt photo are submitted for the same purchase.
- **Resilient AI Handling**: Built-in image compression, automatic retries with backoff, and model fallback (`gemini-2.5-flash` → `gemini-2.5-flash-lite` → `gemini-2.0-flash`) to handle API overloads.
- **Nextcloud Sync**: Automatically uploads updated Excel files and receipt images to Nextcloud.
- **Auto-Start with Docker**: Runs via Docker Compose with `restart: unless-stopped`.

## API Endpoints

| Method | Endpoint | Auth Header | Description |
| :--- | :--- | :--- | :--- |
| `GET` | `/health` | None | Health check (`{"status": "ok"}`) |
| `POST` | `/upload-receipt` | `x-secret` | Multipart form upload (`file`) for receipt photos |
| `POST` | `/ing-webhook` | `x-secret` | JSON webhook (`store`, `amount`, optional `date`, `category`) |

## Setup

1. Create a `.env` file with your credentials:
   ```env
   GEMINI_API_KEY=your_gemini_api_key
   GEMINI_MODEL=gemini-2.5-flash
   WEBHOOK_SECRET=your_webhook_secret
   NEXTCLOUD_URL=http://your-nextcloud-url
   NEXTCLOUD_USER=your_username
   NEXTCLOUD_PASS=your_app_password
   NAS_DIR=/app/data
   ```

2. Build and start the container:
   ```bash
   docker compose up -d --build
   ```

3. Verify the service is running:
   ```bash
   curl http://localhost:8085/health
   ```