import asyncio
import base64
import json
import os
from datetime import datetime
from pathlib import Path

import uvicorn
from dotenv import load_dotenv
from fastapi import FastAPI, Header, HTTPException
from openai import OpenAI
from pydantic import BaseModel
from telegram import Update
from telegram.ext import ApplicationBuilder, ContextTypes, MessageHandler, filters

from excel_manager import add_expense, add_supermarket_items, detect_supermarket
from nextcloud_sync import ensure_nextcloud_folders, upload_to_nextcloud

load_dotenv()

TELEGRAM_TOKEN = os.environ["TELEGRAM_TOKEN"]
OPENAI_API_KEY = os.environ["OPENAI_API_KEY"]
ALLOWED_USER_ID = int(os.environ["ALLOWED_USER_ID"])
WEBHOOK_SECRET = os.environ.get("WEBHOOK_SECRET", "change-me-secret")
NAS_DIR = Path(os.environ.get("NAS_DIR", "/app/data"))
RECEIPTS_DIR = NAS_DIR / "receipts"
RECEIPTS_DIR.mkdir(parents=True, exist_ok=True)

client = OpenAI(api_key=OPENAI_API_KEY)
api = FastAPI()
tg_app = ApplicationBuilder().token(TELEGRAM_TOKEN).build()


class IngNotification(BaseModel):
    date: str | None = None
    store: str
    amount: float
    category: str = "Other"


def analyze_receipt(image_path: Path) -> dict:
    with open(image_path, "rb") as f:
        b64 = base64.b64encode(f.read()).decode("utf-8")

    prompt = (
        "Extract receipt data as JSON with keys: "
        "date (YYYY-MM-DD), store (string), category "
        "(Supermarket, Dining, Transport, Utilities, Health, Shopping, Other), "
        "total_amount (number). "
        "If the store is REWE, LIDL, DM, ALDI, or EDEKA, also include 'items': "
        "a list of objects with keys: name (string), qty (number), price (number), "
        "item_category (Dairy, Produce, Meat, Bakery, Pantry, Beverages, Household, Other)."
    )

    resp = client.chat.completions.create(
        model="gpt-4o-mini",
        response_format={"type": "json_object"},
        messages=[
            {
                "role": "user",
                "content": [
                    {"type": "text", "text": prompt},
                    {
                        "type": "image_url",
                        "image_url": {"url": f"data:image/jpeg;base64,{b64}"},
                    },
                ],
            }
        ],
    )
    return json.loads(resp.choices[0].message.content)


async def handle_photo(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    if update.effective_user.id != ALLOWED_USER_ID:
        return

    await update.message.reply_text("Αναλύω την απόδειξη...")
    photo = update.message.photo[-1]
    tg_file = await photo.get_file()

    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    img_name = f"receipt_{ts}.jpg"
    img_path = RECEIPTS_DIR / img_name
    await tg_file.download_to_drive(custom_path=str(img_path))

    try:
        data = analyze_receipt(img_path)
        date_str = data.get("date") or datetime.now().strftime("%Y-%m-%d")
        year = date_str[:4]
        store = data.get("store", "Unknown")
        amount = float(data.get("total_amount", 0.0))
        sm_match = detect_supermarket(store)
        category = "Supermarket" if sm_match else data.get("category", "Other")

        status = add_expense(
            NAS_DIR, date_str, sm_match or store, category, amount, "Photo", img_name
        )
        upload_to_nextcloud(NAS_DIR / f"expenses_{year}.xlsx", f"expenses_{year}.xlsx")
        upload_to_nextcloud(img_path, f"receipts/{img_name}")

        msg = (
            f"Καταχώρηση ({status}):\n"
            f"Ημερομηνία: {date_str}\n"
            f"Κατάστημα: {sm_match or store}\n"
            f"Κατηγορία: {category}\n"
            f"Σύνολο: {amount:.2f} €"
        )

        if sm_match and data.get("items"):
            count = add_supermarket_items(NAS_DIR, date_str, sm_match, data["items"])
            upload_to_nextcloud(
                NAS_DIR / f"supermarket_{year}.xlsx", f"supermarket_{year}.xlsx"
            )
            msg += f"\nΠεράστηκαν {count} προϊόντα στο supermarket_{year}.xlsx"

        await update.message.reply_text(msg)
    except Exception as e:
        await update.message.reply_text(f"Σφάλμα: {e}")


@api.post("/ing-webhook")
async def ing_webhook(payload: IngNotification, x_secret: str = Header(default="")):
    if x_secret != WEBHOOK_SECRET:
        raise HTTPException(status_code=401, detail="Unauthorized")

    date_str = payload.date or datetime.now().strftime("%Y-%m-%d")
    year = date_str[:4]
    sm_match = detect_supermarket(payload.store)
    category = "Supermarket" if sm_match else payload.category
    status = add_expense(
        NAS_DIR, date_str, sm_match or payload.store, category, payload.amount, "ING"
    )
    upload_to_nextcloud(NAS_DIR / f"expenses_{year}.xlsx", f"expenses_{year}.xlsx")

    await tg_app.bot.send_message(
        chat_id=ALLOWED_USER_ID,
        text=f"ING Auto ({status}): {date_str} | {payload.store} | {payload.amount:.2f} €",
    )
    return {"status": status}


async def main() -> None:
    ensure_nextcloud_folders()
    tg_app.add_handler(MessageHandler(filters.PHOTO, handle_photo))
    await tg_app.initialize()
    await tg_app.start()
    await tg_app.updater.start_polling()

    config = uvicorn.Config(api, host="0.0.0.0", port=8085, log_level="info")
    server = uvicorn.Server(config)
    await server.serve()


if __name__ == "__main__":
    asyncio.run(main())