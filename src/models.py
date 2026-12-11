"""Pydantic schemas for AI extraction and Excel stock entries."""

from __future__ import annotations

from typing import Literal, Optional
from pydantic import BaseModel, Field


SheetTarget = Literal["1-WH-SC", "2-WH-SSC"]
TransactionDirection = Literal["OUT", "IN"]


class CatalogItem(BaseModel):
    """One product row from the warehouse Excel workbook."""

    row_index: int
    category: str
    item_name: str
    system_code: Optional[str] = None
    pcs_per_ctn: Optional[float] = None


class ExtractedLineItem(BaseModel):
    """One product line extracted by the AI agent from a PDF invoice/DN."""

    pdf_item_text: str = Field(
        description="Exact item name or code as printed on the PDF document."
    )
    matched_row: Optional[int] = Field(
        default=None,
        description="Matched Excel row number from the provided catalog, or null if not found.",
    )
    matched_item_name: Optional[str] = Field(
        default=None,
        description="Exact item name from the Excel catalog corresponding to matched_row.",
    )
    matched_system_code: Optional[str] = Field(
        default=None,
        description="Matched System Code from the Excel catalog (e.g. CR-006), if available.",
    )
    quantity_raw: float = Field(
        description="Numeric quantity in the 'ចំនួន (Qty)' column as shown on the PDF (positive number)."
    )
    unit_raw: str = Field(
        default="Ctn",
        description="Exact unit in the 'ខ្នាត (UoM)' column on the PDF, e.g. 'CTN', 'បាវ', 'Pcs', 'ដុំ', 'ថង់តូច', 'ថង់ធំ', 'Bag', 'Pack', 'Box'.",
    )
    total_bag_pdf: Optional[float] = Field(
        default=None,
        description="Numeric value in the 'សរុបជារាយ (Total Bag)' column on the PDF if that column exists, else null.",
    )
    quantity_ctn: float = Field(
        description=(
            "Final quantity to enter into Excel. "
            "For Diaper items (Pcs/Ctn > 1): enter in Cartons/បាវ (if unit is Pcs/Pack/ដុំ, divide by Pcs/Ctn). "
            "For Ponyra sanitary pads (Rows 60-64): Excel stores individual Pcs/ដុំ — "
            "1 ថង់តូច (small bag) = 10 Pcs (multiply by 10), 1 ថង់ធំ (big bag / CTN / Carton / កេស / បាវ) = 60 Pcs (multiply by 60), 1 Pcs/ដុំ = 1 Pcs. "
            "For other items with Pcs/Ctn = 1 (Gifts, Skin Care, Bottles, Wet Wipes): keep quantity_raw."
        )
    )
    direction: TransactionDirection = Field(
        default="OUT",
        description="Whether this line is stock leaving warehouse ('OUT', e.g. delivery/sale) or entering warehouse ('IN', e.g. return/goods receipt).",
    )
    confidence: float = Field(
        default=0.9,
        ge=0.0,
        le=1.0,
        description="Confidence score between 0.0 and 1.0 for this line item match.",
    )
    note: Optional[str] = Field(
        default=None,
        description="Optional short note if unit was converted, free gift, or match is uncertain.",
    )


class ExtractedDocument(BaseModel):
    """Structured data extracted from one PDF delivery note / commercial invoice."""

    document_type: Literal["DELIVERY_NOTE", "INVOICE", "GOODS_RECEIPT", "RETURN", "UNKNOWN"] = Field(
        default="DELIVERY_NOTE",
        description="Type of document detected in the PDF.",
    )
    target_sheet: SheetTarget = Field(
        default="1-WH-SC",
        description=(
            "'1-WH-SC' for ឃ្លាំងស្តុកឆៅ (actual dispatched/received goods at warehouse — default). "
            "'2-WH-SSC' for ឃ្លាំងស្តុកឆ្អិន (ប៉ុងមិនទាន់ដឹកចេញក្នុងថ្ងៃ / pending delivery invoices)."
        ),
    )
    direction: TransactionDirection = Field(
        default="OUT",
        description="Overall document direction: 'OUT' for delivery/invoice to shop, 'IN' for stock receipt/return to warehouse.",
    )
    date: Optional[str] = Field(
        default=None,
        description="Document date formatted as YYYY-MM-DD if visible on the document.",
    )
    shop_name: str = Field(
        default="",
        description="Shop or customer name (ឈ្មោះ ហាង) to write into Row 7.",
    )
    dn_number: str = Field(
        default="",
        description="Delivery Note number (DN-ដឹក) to write into Row 8, empty string if none.",
    )
    invoice_ci_number: str = Field(
        default="",
        description="Commercial Invoice / CI number (INVOICE-CI) to write into Row 9, empty string if none.",
    )
    items: list[ExtractedLineItem] = Field(
        default_factory=list,
        description="List of all product line items extracted from the document.",
    )
    warnings: list[str] = Field(
        default_factory=list,
        description="Any ambiguities, illegible text, or unmatched items the user should verify.",
    )
    summary_kh: str = Field(
        default="",
        description="One concise Khmer sentence summarizing the document (shop, total cartons, purpose).",
    )


class WriteResult(BaseModel):
    """Result returned after writing an invoice slot into Excel."""

    sheet_name: SheetTarget
    slot_number: int
    in_col_letter: str
    out_col_letter: str
    shop_name: str
    dn_number: str
    invoice_ci_number: str
    written_rows: int
    skipped_rows: list[str] = Field(default_factory=list)
    backup_path: Optional[str] = None
