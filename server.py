import base64
import json
import os
from datetime import datetime
from pathlib import Path

import uvicorn
from dotenv import load_dotenv
from fastapi import FastAPI, File, Header, HTTPException, UploadFile
from openai import OpenAI
from pydantic import BaseModel

from excel_manager import add_expense, add_supermarket_items, detect_supermarket
from nextcloud_sync import ensure_nextcloud_folders, upload_to_nextcloud

load_dotenv()

OPENAI_API_KEY = os.environ["OPENAI_API_KEY"]
WEBHOOK_SECRET = os.environ.get("WEBHOOK_SECRET", "change-me-secret")
NAS_DIR = Path(os.environ.get("NAS_DIR", "/app/data"))
RECEIPTS_DIR = NAS_DIR / "receipts"
RECEIPTS_DIR.mkdir(parents=True, exist_ok=True)

client = OpenAI(api_key=OPENAI_API_KEY)
api = FastAPI()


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


@api.on_event("startup")
def startup() -> None:
    ensure_nextcloud_folders()


@api.get("/health")
def health():
    return {"status": "ok"}


@api.post("/upload-receipt")
async def upload_receipt(
    file: UploadFile = File(...),
    x_secret: str = Header(default=""),
):
    if x_secret != WEBHOOK_SECRET:
        raise HTTPException(status_code=401, detail="Unauthorized")

    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    img_name = f"receipt_{ts}.jpg"
    img_path = RECEIPTS_DIR / img_name

    content = await file.read()
    with open(img_path, "wb") as f:
        f.write(content)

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

    summary = f"{sm_match or store} | {amount:.2f} € ({category})"
    if sm_match and data.get("items"):
        count = add_supermarket_items(NAS_DIR, date_str, sm_match, data["items"])
        upload_to_nextcloud(
            NAS_DIR / f"supermarket_{year}.xlsx", f"supermarket_{year}.xlsx"
        )
        summary += f" | {count} προϊόντα"

    return {"status": status, "message": summary}


@api.post("/ing-webhook")
async def ing_webhook(payload: IngNotification, x_secret: str = Header(default="")):
    if x_secret != WEBHOOK_SECRET:
        raise HTTPException(status_code=401, detail="Unauthorized")

    date_str = payload.date or datetime.now().strftime("%Y-%m-%d")
    year