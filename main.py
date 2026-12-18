import socket
import urllib3.util.connection

# Force IPv4 — fix for Railway IPv6 routing failures to Dropbox
urllib3.util.connection.HAS_IPV6 = False

def _forced_ipv4():
    return socket.AF_INET

urllib3.util.connection.allowed_gai_family = _forced_ipv4

from fastapi import FastAPI
from pydantic import BaseModel, Field
from typing import List
from openpyxl import load_workbook
from io import BytesIO
from dotenv import load_dotenv
from pathlib import Path
import dropbox
import os

BASE_DIR = Path(__file__).resolve().parent
ENV_FILE = BASE_DIR / ".env"
load_dotenv(ENV_FILE)

app = FastAPI()


class SubjectProperty(BaseModel):
    address: str
    sqft: int | float | None = None
    beds: int | float | None = None
    baths: int | float | None = None
    year_built: int | None = None
    redfin_url: str | None = None


class Comp(BaseModel):
    address: str
    sqft: int | float | None = None
    beds: int | float | None = None
    baths: int | float | None = None
    year_built: int | None = None
    sold_date: str | None = None
    sold_price: int | float | None = None
    notes: str | None = None
    redfin_url: str | None = None


class ProformaRequest(BaseModel):
    dropbox_path: str
    subject_property: SubjectProperty
    comps: List[Comp] = Field(default_factory=list)
    pending_comps: List[Comp] = Field(default_factory=list)
    # Weighted ARV from the deal-analysis MCP's calculate_arv. Optional so
    # existing callers are unaffected; when omitted, B9/H7 keep the template values.
    weighted_arv: int | float | None = None
    # The model ARV for H7, the fixed copy. Sent by the deal-analysis MCP so
    # H7 only changes when the ARV was recalculated from new information
    # (subject or comp specs, condition, exclusions, a fresh calculation) —
    # not when a recalculation only undid earlier corrections. B9 always gets
    # weighted_arv.
    #   omitted        → H7 = weighted_arv (old behaviour, for older callers)
    #   a number       → H7 = model_arv
    #   null           → H7 left as it is
    model_arv: int | float | None = None


# Same cells as the proforma app (app/services/dropbox_client.py).
WEIGHTED_ARV_CELL = "B9"
MODEL_ARV_CELL = "H7"  # fixed copy of the model's ARV; stays put if a rep edits B9


def get_dropbox_client():
    app_key = os.getenv("DROPBOX_APP_KEY")
    app_secret = os.getenv("DROPBOX_APP_SECRET")
    refresh_token = os.getenv("DROPBOX_REFRESH_TOKEN")

    if not app_key or not app_secret or not refresh_token:
        raise ValueError("Missing Dropbox credentials in environment variables")

    return dropbox.Dropbox(
        oauth2_refresh_token=refresh_token,
        app_key=app_key,
        app_secret=app_secret
    )


def format_bed_bath_year(beds, baths, year_built):
    bed_text = "" if beds is None else str(beds)
    bath_text = "" if baths is None else str(baths)
    year_text = "" if year_built is None else str(year_built)
    return f"{bed_text}/{bath_text}/{year_text}"


@app.get("/")
async def root():
    return {"message": "API is running"}


@app.get("/health")
async def health():
    return {"status": "ok"}


@app.post("/populate-proforma")
async def populate_proforma(data: ProformaRequest):
    try:
        dbx = get_dropbox_client()
    except Exception as e:
        return {"success": False, "error": str(e)}

    # Download file from Dropbox
    try:
        metadata, response = dbx.files_download(data.dropbox_path)
        file_bytes = response.content
    except Exception as e:
        return {"success": False, "error": f"Download failed: {str(e)}"}

    try:
        workbook = load_workbook(BytesIO(file_bytes))
        sheet = workbook.active

        # Weighted ARV — written exactly as the proforma app does: whole
        # dollars into B9 and a fixed copy into H7. Left untouched when not
        # provided (the template has a placeholder in B9).
        if data.weighted_arv is not None:
            sheet[WEIGHTED_ARV_CELL] = int(round(data.weighted_arv))

        # H7 — see model_arv above. "Was model_arv sent at all" is told apart
        # from "sent as null" (pydantic v2: model_fields_set; v1: __fields_set__).
        fields_sent = getattr(data, "model_fields_set", None) or getattr(data, "__fields_set__", set())
        if "model_arv" in fields_sent:
            if data.model_arv is not None:
                sheet[MODEL_ARV_CELL] = int(round(data.model_arv))
        elif data.weighted_arv is not None:
            sheet[MODEL_ARV_CELL] = int(round(data.weighted_arv))

        # Subject property
        sheet["B16"] = data.subject_property.address
        sheet["C16"] = data.subject_property.sqft
        sheet["D16"] = format_bed_bath_year(
            data.subject_property.beds,
            data.subject_property.baths,
            data.subject_property.year_built
        )
        sheet["B17"] = data.subject_property.redfin_url

        # Comps (rows 23-28) — capped at 6 to reserve rows 29-30 for the
        # two best pending comps (see below). Previously this ran 23-29 (7
        # rows); dropped to 6 so pending comps have dedicated rows and never
        # collide with a regular comp.
        start_row = 23
        max_regular_comps = 6
        # Notes now live in a separate block, B34-B39 (6 rows)
        notes_start_row = 34
        notes_row_count = 6

        for i, comp in enumerate(data.comps[:max_regular_comps]):
            row = start_row + i
            sheet[f"B{row}"] = comp.address
            sheet[f"C{row}"] = comp.sqft
            sheet[f"D{row}"] = format_bed_bath_year(
                comp.beds,
                comp.baths,
                comp.year_built
            )
            sheet[f"E{row}"] = comp.sold_date
            sheet[f"F{row}"] = comp.sold_price
            sheet[f"H{row}"] = comp.redfin_url

            if i < notes_row_count:
                notes_row = notes_start_row + i
                sheet[f"B{notes_row}"] = comp.notes

        # Pending comps (rows 29-30) — best 2 pending comps, mapped the same
        # way as regular comps. Notes go to B40/B41, NOT the shared B34-39
        # notes block used by regular comps.
        pending_start_row = 29
        pending_notes_start_row = 40
        max_pending_comps = 2

        for i, comp in enumerate(data.pending_comps[:max_pending_comps]):
            row = pending_start_row + i
            sheet[f"B{row}"] = comp.address
            sheet[f"C{row}"] = comp.sqft
            sheet[f"D{row}"] = format_bed_bath_year(
                comp.beds,
                comp.baths,
                comp.year_built
            )
            sheet[f"E{row}"] = comp.sold_date
            sheet[f"F{row}"] = comp.sold_price
            sheet[f"H{row}"] = comp.redfin_url

            notes_row = pending_notes_start_row + i
            sheet[f"B{notes_row}"] = comp.notes

        # Save to memory
        output = BytesIO()
        workbook.save(output)
        output.seek(0)

    except Exception as e:
        return {"success": False, "error": f"Processing failed: {str(e)}"}

    # Upload back to Dropbox
    try:
        dbx.files_upload(
            output.read(),
            data.dropbox_path,
            mode=dropbox.files.WriteMode.overwrite
        )
    except Exception as e:
        return {"success": False, "error": f"Upload failed: {str(e)}"}

    return {
        "success": True,
        "message": "Proforma populated successfully"
    }