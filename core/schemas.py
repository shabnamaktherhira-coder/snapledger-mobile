"""
SnapLedger - Core Schemas (Official IRS Form 1040 Schedule C)
Strictly adheres to official IRS Schedule C line items for US small businesses.
"""

from enum import Enum
from typing import List, Optional
from pydantic import BaseModel, Field


class TaxCategory(str, Enum):
    # Official IRS Schedule C (Form 1040) Line Items
    LINE_22_SUPPLIES = "Line 22: Supplies & Materials"
    LINE_9_VEHICLE_FUEL = "Line 9: Car & Truck Expenses (Fuel/Maintenance)"
    LINE_21_REPAIRS = "Line 21: Repairs & Maintenance"
    LINE_20A_EQUIPMENT_RENTAL = "Line 20a: Rent/Lease (Vehicles & Machinery)"
    LINE_18_OFFICE_EXPENSE = "Line 18: Office Expenses"
    LINE_8_ADVERTISING = "Line 8: Advertising & Marketing"
    LINE_17_LEGAL_PROFESSIONAL = "Line 17: Legal & Professional Services"
    LINE_24B_MEALS = "Line 24b: Business Meals (50% Deductible)"
    LINE_25_UTILITIES = "Line 25: Utilities & Phone"
    LINE_11_CONTRACT_LABOR = "Line 11: Contract Labor"
    LINE_23_TAXES_LICENSES = "Line 23: Taxes, Permits & Licenses"
    LINE_27A_OTHER = "Line 27a: Other Business Expenses"


class ReceiptLineItem(BaseModel):
    description: str = Field(description="Name or description of the purchased item")
    quantity: Optional[float] = Field(default=1.0, description="Quantity purchased")
    unit_price: Optional[float] = Field(default=None, description="Price per unit")
    total_price: Optional[float] = Field(default=None, description="Total price for this line")


class ParsedReceipt(BaseModel):
    receipt_id: str = Field(description="Unique receipt tracking ID, e.g. RCP-2026-001")
    client_phone: str = Field(default="+10000000000", description="Client WhatsApp phone number")
    client_name: Optional[str] = Field(default="Client", description="Client business or personal name")
    vendor_name: str = Field(description="Store or vendor name, e.g. The Home Depot, Shell, Lowe's")
    vendor_address: Optional[str] = Field(default=None, description="Address or store number if visible")
    date: str = Field(description="Date of purchase in YYYY-MM-DD format")
    time: Optional[str] = Field(default=None, description="Time of purchase if visible")
    category: TaxCategory = Field(description="Official IRS Schedule C line category")
    subtotal: Optional[float] = Field(default=0.0, description="Subtotal before taxes")
    tax_amount: Optional[float] = Field(default=0.0, description="Sales tax amount")
    tip_amount: Optional[float] = Field(default=0.0, description="Tip amount if applicable")
    total_amount: float = Field(description="Final total charged amount in USD")
    payment_method: Optional[str] = Field(default="Card", description="Payment method, e.g. Visa 4921, Cash")
    items: List[ReceiptLineItem] = Field(default_factory=list, description="Itemized list of purchased goods")
    summary_note: Optional[str] = Field(default=None, description="Short summary of what was bought")
    confidence: float = Field(default=0.98, description="Confidence score")
    image_filename: Optional[str] = Field(default=None, description="Local or cloud image reference")


class WhatsAppIncomingMessage(BaseModel):
    sender_phone: str = Field(description="Client WhatsApp phone number, e.g. +15125550199")
    sender_name: Optional[str] = Field(default="Client", description="Display name of contractor")
    message_id: str = Field(description="Unique WhatsApp message ID")
    image_url: Optional[str] = Field(default=None, description="URL of receipt image")
    caption: Optional[str] = Field(default=None, description="Optional caption")
    timestamp: Optional[str] = Field(default=None, description="ISO timestamp")
