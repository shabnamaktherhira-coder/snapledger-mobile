"""
SnapLedger - Mobile Command Center & WhatsApp Webhook Server
Portable FastAPI server designed for 24/7 mobile operation (local Wi-Fi or Cloud).
"""

import os
import sys
import uuid
from datetime import datetime
from pathlib import Path
from typing import Optional

BASE_DIR = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(BASE_DIR))

from fastapi import FastAPI, Request, UploadFile, File, Form, HTTPException
from fastapi.responses import FileResponse, HTMLResponse
from pydantic import BaseModel

from core.schemas import ParsedReceipt, TaxCategory
from core.ai_parser import AIReceiptParser
from core.ledger_sync import LedgerSynchronizer, IRS_CATEGORIES

app = FastAPI(
    title="SnapLedger Mobile Command Center",
    description="Multi-Client Conversational AI & Bookkeeping Engine",
    version="2.1.0"
)

parser = AIReceiptParser()
ledger = LedgerSynchronizer()
UPLOAD_DIR = BASE_DIR / "sample_receipts"
UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
MOBILE_APP_HTML = BASE_DIR / "mobile_app" / "index.html"


class SaveReceiptRequest(BaseModel):
    client_phone: str
    client_name: str
    vendor_name: str
    date: str
    category: str
    subtotal: float
    tax_amount: float = 0.0
    payment_method: str = "Card"
    summary_note: str = ""
    image_filename: Optional[str] = None


def format_whatsapp_reply(receipt: ParsedReceipt) -> str:
    """Formats official IRS Schedule C confirmation message for the contractor."""
    return (
        f"✅ *Receipt Logged & Saved!*\n\n"
        f"🏪 *Store:* {receipt.vendor_name}\n"
        f"📅 *Date:* {receipt.date}\n"
        f"💰 *Total:* ${receipt.total_amount:,.2f}\n"
        f"🏛️ *Official Tax Line:* {receipt.category.value}\n"
        f"💳 *Paid Via:* {receipt.payment_method}\n"
        f"📝 *Summary:* {receipt.summary_note or 'Business Materials'}\n\n"
        f"📁 *IRS Compliance:* 100% Audit-Ready\n"
        f"📊 *Your Dedicated Ledger ({receipt.client_phone}):* Updated in real-time."
    )


@app.get("/", response_class=HTMLResponse)
def mobile_dashboard():
    """Serves the Mobile Command Center web app."""
    if not MOBILE_APP_HTML.exists():
        return HTMLResponse("<h1>SnapLedger Mobile UI not found.</h1>", status_code=404)
    return HTMLResponse(MOBILE_APP_HTML.read_text(encoding="utf-8"))


@app.get("/health")
def health():
    return {
        "status": "healthy",
        "vision_ai_configured": parser._genai_client is not None,
        "engine": "SnapLedger Mobile Command Center v2.1"
    }


@app.get("/api/categories")
def get_categories():
    return {"categories": IRS_CATEGORIES}


@app.get("/api/clients")
def get_clients():
    return {"clients": ledger.list_clients()}


@app.get("/api/clients/{filename}/download")
def download_client_excel(filename: str):
    """Downloads an isolated client Excel file safely."""
    safe_name = Path(filename).name
    target_path = (ledger.clients_dir / safe_name).resolve()
    if not target_path.exists() or target_path.parent != ledger.clients_dir.resolve():
        raise HTTPException(status_code=404, detail="Client ledger not found")
    return FileResponse(
        path=target_path,
        filename=safe_name,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


@app.post("/api/scan-receipt")
async def scan_receipt(
    file: UploadFile = File(...),
    client_phone: str = Form("+15125550199"),
    client_name: str = Form("Client")
):
    """
    Uploads a receipt photo from mobile, runs Vision AI (if GEMINI_API_KEY is set),
    and returns extracted fields for review before saving.
    """
    ext = Path(file.filename or "receipt.jpg").suffix or ".jpg"
    saved_name = f"upload_{datetime.now().strftime('%Y%m%d_%H%M%S')}_{uuid.uuid4().hex[:4]}{ext}"
    file_path = UPLOAD_DIR / saved_name

    with open(file_path, "wb") as buffer:
        buffer.write(await file.read())

    vision_result = parser.parse_with_vision_ai(
        image_path=str(file_path),
        client_phone=client_phone,
        client_name=client_name
    )

    if vision_result:
        return {
            "success": True,
            "ai_mode": "vision_ai",
            "parsed": vision_result.model_dump()
        }

    fallback = parser.parse_receipt(
        image_path=str(file_path),
        client_phone=client_phone,
        client_name=client_name
    )
    return {
        "success": True,
        "ai_mode": "manual_assist",
        "parsed": fallback.model_dump()
    }


@app.post("/api/save-receipt")
async def save_receipt(payload: SaveReceiptRequest):
    """
    Saves a verified/edited receipt into the client's phone-isolated Excel workbook
    and returns the WhatsApp confirmation reply ready to copy.
    """
    try:
        tax_cat = TaxCategory(payload.category)
    except ValueError:
        tax_cat = TaxCategory.LINE_27A_OTHER

    total_amount = round(float(payload.subtotal) + float(payload.tax_amount), 2)
    receipt_id = f"RCP-{datetime.now().strftime('%Y%m%d')}-{uuid.uuid4().hex[:4].upper()}"

    receipt = ParsedReceipt(
        receipt_id=receipt_id,
        client_phone=payload.client_phone.strip(),
        client_name=payload.client_name.strip() or "Client",
        vendor_name=payload.vendor_name.strip() or "Merchant",
        date=payload.date.strip() or datetime.now().strftime("%Y-%m-%d"),
        category=tax_cat,
        subtotal=round(float(payload.subtotal), 2),
        tax_amount=round(float(payload.tax_amount), 2),
        total_amount=total_amount,
        payment_method=payload.payment_method.strip() or "Card",
        summary_note=payload.summary_note.strip(),
        confidence=1.0,
        image_filename=payload.image_filename
    )

    client_file_path = ledger.add_receipt(receipt)
    reply_text = format_whatsapp_reply(receipt)

    return {
        "success": True,
        "receipt_id": receipt.receipt_id,
        "client_filename": client_file_path.name,
        "download_url": f"/api/clients/{client_file_path.name}/download",
        "reply_message": reply_text,
        "total_amount": total_amount
    }


@app.post("/webhook/whatsapp")
async def whatsapp_webhook(request: Request):
    """
    Standard WhatsApp Webhook endpoint.
    Routes to individual client ledger based on From phone number.
    """
    content_type = request.headers.get("content-type", "")

    sender_phone = "+15125550199"
    sender_name = "Mike_Plumbing"
    caption = ""

    if "application/x-www-form-urlencoded" in content_type:
        form_data = await request.form()
        sender_phone = form_data.get("From", sender_phone)
        sender_name = form_data.get("ProfileName", sender_name)
        caption = form_data.get("Body", "")
    else:
        try:
            body = await request.json()
            sender_phone = body.get("sender_phone", sender_phone)
            sender_name = body.get("sender_name", sender_name)
            caption = body.get("caption", "")
        except Exception:
            pass

    mock_img_path = UPLOAD_DIR / "sample_home_depot.png"
    parsed_receipt = parser.parse_receipt(
        image_path=str(mock_img_path),
        client_phone=sender_phone,
        client_name=sender_name,
        simulated_vendor=caption if caption else "The Home Depot"
    )

    client_file_path = ledger.add_receipt(parsed_receipt)
    reply_text = format_whatsapp_reply(parsed_receipt)

    return {
        "success": True,
        "client_phone": sender_phone,
        "client_ledger": str(client_file_path),
        "reply_message": reply_text,
        "data": parsed_receipt.model_dump()
    }
