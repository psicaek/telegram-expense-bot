import io
import json
import os
import time
from datetime import datetime
from pathlib import Path

import uvicorn
from dotenv import load_dotenv
from fastapi import FastAPI, File, Header, HTTPException, UploadFile
from google import genai
from google.genai import types
from PIL import Image, ImageOps
from pydantic import BaseModel

from excel_manager import add_expense, add_supermarket_items, detect_supermarket
from nextcloud_sync import ensure_nextcloud_folders, upload_to_nextcloud

load_dotenv()

GEMINI_API_KEY = os.environ["GEMINI_API_KEY"]
GEMINI_MODEL = os.environ.get("GEMINI_MODEL", "gemini-2.5-flash")
WEBHOOK_SECRET = os.environ.get("WEBHOOK_SECRET", "change-me-secret")
NAS_DIR = Path(os.environ.get("NAS_DIR", "/app/data"))
RECEIPTS_DIR = NAS_DIR / "receipts"
RECEIPTS_DIR.mkdir(parents=True, exist_ok=True)

MODELS_FALLBACK = list(
    dict.fromkeys(
        [
            GEMINI_MODEL,
            "gemini-2.5-flash",
            "gemini-2.5-flash-lite",
            "gemini-2.0-flash",
        ]
    )
)

client = genai.Client(api_key=GEMINI_API_KEY)
api = FastAPI()


class IngNotification(BaseModel):
    date: str | None = None
    store: str
    amount: float
    category: str = "Other"


def compress_image(image_bytes: bytes, max_size: int = 1400) -> bytes:
    try:
        img = Image.open(io.BytesIO(image_bytes))
        img = ImageOps.exif_transpose(img)
        if img.mode != "RGB":
            img = img.convert("RGB")
        img.thumbnail((max_size, max_size))
        out = io.BytesIO()
        img.save(out, format="JPEG", quality=82, optimize=True)
        return out.getvalue()
    except Exception as e:
        print(f"[IMG] Compression skipped: {e}")
        return image_bytes


def analyze_receipt(image_path: Path) -> dict:
    with open(image_path, "rb") as f:
        img_bytes = compress_image(f.read())

    prompt = (
        "Extract receipt data as JSON with keys: "
        "date (YYYY-MM-DD), store (string), category "
        "(Supermarket, Dining, Transport, Utilities, Health, Shopping, Other), "
        "total_amount (number). "
        "If the store is REWE, LIDL, DM, ALDI, or EDEKA, also include 'items': "
        "a list of objects with keys: name (string), qty (number), price (number), "
        "item_category (Dairy, Produce, Meat, Bakery, Pantry, Beverages, Household, Other)."
    )

    last_error = None
    for model_name in MODELS_FALLBACK:
        for attempt in range(1, 3):
            try:
                resp = client.models.generate_content(
                    model=model_name,
                    contents=[
                        types.Part.from_bytes(data=img_bytes, mime_type="image/jpeg"),
                        prompt,
                    ],
                    config=types.GenerateContentConfig(
                        response_mime_type="application/json",
                    ),
                )
                return json.loads(resp.text)
            except Exception as e:
                last_error = e
                err = str(e).lower()
                if any(
                    k in err
                    for k in (
                        "503",
                        "429",
                        "overloaded",
                        "unavailable",
                        "resource_exhausted",
                        "timeout",
                    )
                ):
                    wait = 2 * attempt
                    print(
                        f"[AI] {model_name} busy (attempt {attempt}), retrying in {wait}s..."
                    )
                    time.sleep(wait)
                else:
                    print(f"[AI] {model_name} failed: {e}")
                    break

    raise HTTPException(
        status_code=503,
        detail=f"AI temporarily unavailable across all fallback models: {last_error}",
    )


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
    year = date_str[:4]
    sm_match = detect_supermarket(payload.store)
    category = "Supermarket" if sm_match else payload.category
    status = add_expense(
        NAS_DIR, date_str, sm_match or payload.store, category, payload.amount, "ING"
    )
    upload_to_nextcloud(NAS_DIR / f"expenses_{year}.xlsx", f"expenses_{year}.xlsx")

    return {
        "status": status,
        "message": f"ING: {payload.store} | {payload.amount:.2f} €",
    }


if __name__ == "__main__":
    uvicorn.run(api, host="0.0.0.0", port=8085)
