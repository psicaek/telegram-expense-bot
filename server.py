import io
import json
import os
import time
from datetime import datetime
from pathlib import Path

import requests
import uvicorn
from dotenv import load_dotenv
from fastapi import FastAPI, File, Header, HTTPException, UploadFile
from google import genai
from google.genai import types
from PIL import Image, ImageOps
from pydantic import BaseModel

from excel_manager import (
    add_expense,
    add_fuel_entry,
    add_supermarket_items,
    detect_supermarket,
)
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
    store: str | None = None
    amount: float | None = None
    currency: str = "EUR"
    category: str = "Other"
    title: str | None = None
    body: str | None = None
    text: str | None = None


def convert_to_eur(amount: float, currency: str, date_str: str) -> tuple[float, float]:
    """Returns (amount_in_eur, fx_rate)."""
    curr = (currency or "EUR").strip().upper()
    if curr in ("EUR", "€", ""):
        return round(amount, 2), 1.0

    for endpoint in (
        f"https://api.frankfurter.app/{date_str}",
        "https://api.frankfurter.app/latest",
    ):
        try:
            r = requests.get(endpoint, params={"from": curr, "to": "EUR"}, timeout=8)
            if r.ok:
                rate = float(r.json()["rates"]["EUR"])
                return round(amount * rate, 2), rate
        except Exception as e:
            print(f"[FX] Lookup failed ({endpoint}): {e}")

    print(f"[FX] Could not convert {curr} -> EUR, keeping raw amount")
    return round(amount, 2), 1.0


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
        "Analyze the receipt (store name, address, country, and purchased items) and return JSON with keys: "
        "date (YYYY-MM-DD), store (clean store name), "
        "currency (3-letter ISO 4217 code, e.g. EUR, CZK, PLN, CHF, GBP, USD; Kč=CZK, zł=PLN), "
        "category (choose the best match: Supermarket, Fuel, Dining, Transport, Utilities, Health, Shopping, Other), "
        "total_amount (number in original currency). "
        "Determine the category yourself from the merchant, address, and items. "
        "If category is 'Fuel' (any gas/petrol station worldwide), include 'fuel': "
        "{fuel_type (string), liters (number), price_per_liter (number in original currency)}. "
        "If category is 'Supermarket' (any grocery store, supermarket, or drugstore worldwide), include 'items': "
        "list of {name (exact receipt text), "
        "product (normalized generic singular/common name in English, e.g. Milk, Eggs, Flour, Sugar, Bread, Tomatoes, Potatoes, Cheese, Chicken, Beer, Coffee), "
        "qty (number), price (number in original currency), "
        "item_category (Dairy, Produce, Meat, Bakery, Pantry, Beverages, Household, Other)}."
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


VALID_CATEGORIES = {
    "Supermarket",
    "Fuel",
    "Dining",
    "Transport",
    "Utilities",
    "Health",
    "Shopping",
    "Other",
}


def classify_merchant(store_text: str) -> str:
    prompt = (
        "Classify this bank transaction merchant/location into ONE category "
        "(Supermarket, Fuel, Dining, Transport, Utilities, Health, Shopping, Other). "
        f"Reply with ONLY the single category word. Merchant: {store_text}"
    )
    for model_name in MODELS_FALLBACK:
        try:
            resp = client.models.generate_content(model=model_name, contents=prompt)
            cat = resp.text.strip().split()[0].strip(".,:")
            if cat in VALID_CATEGORIES:
                return cat
        except Exception:
            continue
    return "Other"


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
    currency = (data.get("currency") or "EUR").upper()
    raw_amount = float(data.get("total_amount", 0.0))
    amount_eur, fx_rate = convert_to_eur(raw_amount, currency, date_str)

    sm_match = detect_supermarket(store)
    fuel_info = data.get("fuel")
    if fuel_info:
        category = "Fuel"
    elif sm_match:
        category = "Supermarket"
    else:
        category = data.get("category", "Other")

    status = add_expense(
        NAS_DIR, date_str, sm_match or store, category, amount_eur, "Photo", img_name
    )
    if status == "duplicate":
        img_path.unlink(missing_ok=True)
        return {
            "status": "duplicate",
            "message": f"Ήδη καταχωρημένη: {sm_match or store} ({amount_eur:.2f} €)",
        }

    fx_note = f" [{raw_amount:.2f} {currency}]" if currency != "EUR" else ""
    summary = f"{sm_match or store} | {amount_eur:.2f} €{fx_note} ({category})"

    if fuel_info:
        liters = float(fuel_info.get("liters", 0.0))
        ppl_raw = float(fuel_info.get("price_per_liter", 0.0))
        ppl_eur = (
            round(ppl_raw * fx_rate, 3)
            if ppl_raw > 0
            else (round(amount_eur / liters, 3) if liters > 0 else 0.0)
        )
        fuel_type = fuel_info.get("fuel_type", "Fuel")
        add_fuel_entry(
            NAS_DIR,
            date_str,
            store,
            fuel_type,
            liters,
            ppl_eur,
            amount_eur,
            currency,
            raw_amount,
        )
        upload_to_nextcloud(NAS_DIR / f"fuel_{year}.xlsx", f"fuel_{year}.xlsx")
        summary += f" | {liters:.2f} L {fuel_type} ({ppl_eur:.3f} €/L)"

    if category == "Supermarket" and data.get("items"):
        items_eur = [
            {
                "name": item.get("name", "Unknown"),
                "normalized_name": item.get("product") or item.get("name", "Unknown"),
                "qty": float(item.get("qty", 1) or 1),
                "price": round(float(item.get("price", 0.0) or 0.0) * fx_rate, 2),
                "category": item.get("item_category")
                or item.get("category")
                or "Other",
            }
            for item in data["items"]
        ]
        count = add_supermarket_items(NAS_DIR, date_str, sm_match or store, items_eur)
        upload_to_nextcloud(
            NAS_DIR / f"supermarket_{year}.xlsx", f"supermarket_{year}.xlsx"
        )
        summary += f" | {count} προϊόντα"
    upload_to_nextcloud(NAS_DIR / f"expenses_{year}.xlsx", f"expenses_{year}.xlsx")
    upload_to_nextcloud(img_path, f"receipts/{img_name}")

    return {
        "status": status,
        "message": summary,
    }


def log_raw_notification(title: str, body: str) -> None:
    log_path = NAS_DIR / "notifications.log"
    ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with open(log_path, "a", encoding="utf-8") as f:
        f.write(f"[{ts}] TITLE: {title!r} | BODY: {body!r}\n")


def parse_notification_with_ai(title: str, body: str) -> dict:
    prompt = (
        "You receive a mobile banking push notification (ING, Revolut, Commerzbank, N26, etc.). "
        "Return JSON with keys: "
        "is_expense (boolean: true ONLY for outgoing card payments/purchases; false for incoming money, promos, OTP, login alerts), "
        "store (clean merchant name, string), "
        "amount (positive number in original currency, 0 if not an expense), "
        "currency (3-letter ISO 4217 code, e.g. EUR, CZK, PLN, CHF, GBP, USD), "
        "category (Supermarket, Fuel, Dining, Transport, Utilities, Health, Shopping, Other).\n"
        f"Title: {title}\nBody: {body}"
    )
    for model_name in MODELS_FALLBACK:
        try:
            resp = client.models.generate_content(
                model=model_name,
                contents=prompt,
                config=types.GenerateContentConfig(
                    response_mime_type="application/json",
                ),
            )
            return json.loads(resp.text)
        except Exception as e:
            print(f"[AI-NOTIF] {model_name} failed: {e}")
            continue
    raise HTTPException(status_code=503, detail="AI failed to parse notification")


@api.post("/ing-webhook")
async def ing_webhook(payload: IngNotification, x_secret: str = Header(default="")):
    if x_secret != WEBHOOK_SECRET:
        raise HTTPException(status_code=401, detail="Unauthorized")

    date_str = payload.date or datetime.now().strftime("%Y-%m-%d")
    year = date_str[:4]

    if payload.title or payload.body or payload.text:
        title = payload.title or ""
        body = payload.body or payload.text or ""
        log_raw_notification(title, body)
        parsed = parse_notification_with_ai(title, body)

        if not parsed.get("is_expense") or float(parsed.get("amount") or 0) <= 0:
            return {"status": "ignored", "message": "Not an expense notification"}

        store = parsed.get("store") or "Unknown"
        raw_amount = float(parsed["amount"])
        currency = (parsed.get("currency") or "EUR").upper()
        category = parsed.get("category") or "Other"
    else:
        if not payload.store or payload.amount is None:
            raise HTTPException(
                status_code=422, detail="Provide either title/body or store/amount"
            )
        store = payload.store
        raw_amount = float(payload.amount)
        currency = (payload.currency or "EUR").upper()
        category = (
            payload.category
            if payload.category != "Other"
            else classify_merchant(store)
        )

    amount_eur, _ = convert_to_eur(raw_amount, currency, date_str)
    status = add_expense(NAS_DIR, date_str, store, category, amount_eur, "Bank")
    upload_to_nextcloud(NAS_DIR / f"expenses_{year}.xlsx", f"expenses_{year}.xlsx")

    fx_note = f" [{raw_amount:.2f} {currency}]" if currency != "EUR" else ""
    return {
        "status": status,
        "message": f"Bank: {store} | {amount_eur:.2f} €{fx_note} ({category})",
    }


if __name__ == "__main__":
    uvicorn.run(api, host="0.0.0.0", port=8085)
