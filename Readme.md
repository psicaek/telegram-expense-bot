# Expense Tracker & Receipt Scanner

Self-hosted FastAPI service that automatically tracks personal expenses from **iPhone receipt photos** and **bank push notifications** (ING, Revolut, Commerzbank, N26), extracts and classifies data using **Google Gemini AI**, converts foreign currencies to **EUR**, logs everything into yearly **Excel spreadsheets**, and syncs all files to **Nextcloud** via WebDAV.

## Features

- **AI Receipt Scanning (`/upload-receipt`)**: Upload receipt photos via iOS Shortcuts. The server compresses and auto-rotates the image, extracts date, store, currency, category, and total amount, and archives the receipt.
- **Automatic Currency Conversion**: Detects foreign currencies (`CZK`, `PLN`, `CHF`, `GBP`, `USD`, etc.) and converts amounts to **EUR** using the historical ECB rate for the receipt date via the Frankfurter API.
- **Dynamic AI Classification**: Automatically classifies merchants and expenses worldwide (`Supermarket`, `Fuel`, `Dining`, `Transport`, `Utilities`, `Health`, `Shopping`, `Other`) with no hardcoded store lists.
- **Supermarket Item Tracking & Yearly Counter (`supermarket_YYYY.xlsx`)**: Logs individual line items under an `Items` sheet with normalized product names (e.g., `Milk`, `Eggs`, `Flour`, `Sugar`) and automatically updates a `Yearly Summary` sheet showing purchase count, total quantity, and total EUR spent per product.
- **Fuel Tracking (`fuel_YYYY.xlsx`)**: Automatically detects gas station receipts and logs station, fuel type, liters, EUR/liter, total EUR, and original currency.
- **Universal Bank Notification Webhook (`/ing-webhook`)**: Accepts raw push notifications (`title` + `body`) from ING, Revolut, Commerzbank, N26, etc. Uses Gemini AI to filter out non-expense alerts, extract merchant/amount/currency/category, and logs raw notifications to `notifications.log`.
- **Duplicate Detection**: Prevents double-counting when both a bank notification and a receipt photo are submitted for the same purchase.
- **Resilient AI Handling**: Built-in image compression, automatic retries with backoff, and model fallback (`gemini-2.5-flash` → `gemini-2.5-flash-lite` → `gemini-2.0-flash`).
- **Nextcloud Sync & Auto-Start**: Syncs Excel files and receipt images to Nextcloud automatically and runs via Docker Compose with `restart: unless-stopped`.

## Output Files (Synced to Nextcloud)

| File                     | Description                                                                  |
| :----------------------- | :--------------------------------------------------------------------------- |
| `expenses_YYYY.xlsx`     | Master expense log (all categories, normalized to EUR)                       |
| `supermarket_YYYY.xlsx`  | `Items` sheet (line items) + `Yearly Summary` sheet (annual product counter) |
| `fuel_YYYY.xlsx`         | Dedicated fuel log (liters, fuel type, EUR/L, total EUR)                     |
| `receipts/receipt_*.jpg` | Archived receipt photos                                                      |
| `notifications.log`      | Raw incoming bank notification log for debugging                             |

## API Endpoints

| Method | Endpoint          | Auth Header | Description                                                                                                       |
| :----- | :---------------- | :---------- | :---------------------------------------------------------------------------------------------------------------- |
| `GET`  | `/health`         | None        | Health check (`{"status": "ok"}`)                                                                                 |
| `POST` | `/upload-receipt` | `x-secret`  | Multipart form upload (`file`) for receipt photos                                                                 |
| `POST` | `/ing-webhook`    | `x-secret`  | JSON webhook accepting either raw `{"title", "body"}` or structured `{"store", "amount", "currency", "category"}` |

## Setup

1. Create a `.env` file:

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
