"""FastAPI backend for Lakshmi Sahasra Tyre Zone Job Card & EOD app."""

from __future__ import annotations

import datetime as dt
import re
import threading
from pathlib import Path
from typing import Any

from fastapi import FastAPI, HTTPException, Query, Request
from fastapi.responses import FileResponse, Response
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel, Field

from db import ShopDatabase
from excel_service import BaseSheetService, ExcelService, normalize_phone
from export_service import (
    compute_quotation_totals,
    generate_jobcard_excel,
    generate_jobcard_pdf,
    generate_quotation_pdf,
)
from sheets_service import GoogleSheetService

BASE_DIR = Path(__file__).resolve().parent
DEFAULT_EXCEL_PATH = BASE_DIR / "PCR_CUSTOMER_LIST_MERGED_SORTED.xlsx"
DEFAULT_GSHEET_URL = "https://script.google.com/macros/s/AKfycbwjuGa2DdCjQPtQYr23rybUdSj30sLMhlMjK_LPQO96A5qpj4ZCXabJVp08KnwhsLlYPw/exec"
APPS_SCRIPT_PATH = BASE_DIR / "google_sheets_apps_script.gs"
DB_PATH = BASE_DIR / "shop.db"
STATIC_DIR = BASE_DIR / "static"

db = ShopDatabase(DB_PATH)
if db.get_setting("gsheet_url", "__UNSET__") == "__UNSET__":
    db.set_setting("gsheet_url", DEFAULT_GSHEET_URL)

excel = ExcelService(DEFAULT_EXCEL_PATH, backup_dir=BASE_DIR / "backups")
gsheet = GoogleSheetService(
    db.get_setting("gsheet_url"),
    db.get_setting("gsheet_token"),
    cache_path=BASE_DIR / "gsheet_cache.json",
    outbox_db=db,
)


def _warmup_gsheet_cache() -> None:
    if is_gsheet_mode() and gsheet._cache is None:
        try:
            gsheet._ensure_loaded(force=False)
        except Exception:
            pass


def is_gsheet_mode() -> bool:
    return bool(db.get_setting("gsheet_url").strip())


def get_data_source() -> BaseSheetService:
    if is_gsheet_mode():
        return gsheet
    return excel

app = FastAPI(title="Lakshmi Sahasra Tyre Zone - Job Card")
STATIC_DIR.mkdir(parents=True, exist_ok=True)
app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")
threading.Thread(target=_warmup_gsheet_cache, daemon=True).start()


@app.middleware("http")
async def disable_static_cache(request: Request, call_next):
    response = await call_next(request)
    if request.url.path == "/" or request.url.path.startswith("/static/"):
        response.headers["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0"
        response.headers["Pragma"] = "no-cache"
    return response


_ALLOWED_FONT_FILES: dict[str, str] = {
    "arialn": "ARIALN.TTF",
    "arialnb": "ARIALNB.TTF",
    "arial": "arial.ttf",
    "arialbd": "arialbd.ttf",
    "impact": "impact.ttf",
    "comicbd": "comicbd.ttf",
    "cambria": "cambria.ttc",
    "cambriab": "cambriab.ttf",
}


@app.get("/api/fonts/{font_key}")
def get_letterhead_font(font_key: str) -> FileResponse:
    fname = _ALLOWED_FONT_FILES.get(font_key.lower())
    if not fname:
        raise HTTPException(status_code=404, detail="Font not found")
    fpath = Path(r"C:\Windows\Fonts") / fname
    if not fpath.exists():
        raise HTTPException(status_code=404, detail="Font file missing")
    return FileResponse(
        path=str(fpath),
        media_type="font/ttf",
        headers={"Cache-Control": "public, max-age=86400"},
    )


class JobCardPayload(BaseModel):
    id: int | None = None
    j_no: str = ""
    date_iso: str = ""
    time_in: str = ""
    time_out: str = ""
    name: str = ""
    address: str = ""
    email: str = ""
    mobile: str = ""
    vehicle_make_model: str = ""
    company: str = ""
    vehicle: str = ""
    regn_no: str = ""
    odometer_reading: str = ""
    avg_kms_day: str = ""
    tyres: str = ""
    vehicle_purchase_date: str = ""
    current_tyre_size: str = ""
    current_fitted_brand: str = ""
    current_fitment_date: str = ""
    odometer_at_fitment: str = ""
    kms_covered: str = ""
    new_fitment_date: str = ""
    new_tyre_size: str = ""
    new_brand_fitted: str = ""
    fuel_level: str = ""
    other_observations: str = ""
    checklist: dict[str, Any] = Field(default_factory=dict)
    services: dict[str, Any] = Field(default_factory=dict)
    internal: dict[str, Any] = Field(default_factory=dict)
    status: str = "OPEN"
    sync_excel: bool = False


class EodPayload(BaseModel):
    id: int | None = None
    excel_row: int | None = None
    j_no: str = ""
    date_iso: str = ""
    time_in: str = ""
    time_out: str = ""
    name: str = ""
    address: str = ""
    email: str = ""
    mobile: str = ""
    vehicle_make_model: str = ""
    company: str = ""
    vehicle: str = ""
    regn_no: str = ""
    odometer_reading: str = ""
    avg_kms_day: str = ""
    tyres: str = ""
    vehicle_purchase_date: str = ""
    current_tyre_size: str = ""
    current_fitted_brand: str = ""
    current_fitment_date: str = ""
    odometer_at_fitment: str = ""
    kms_covered: str = ""
    new_fitment_date: str = ""
    new_tyre_size: str = ""
    new_brand_fitted: str = ""
    services: dict[str, Any] = Field(default_factory=dict)
    technician_name: str = ""
    remarks: str = ""


class DeleteExcelPayload(BaseModel):
    row_num: int
    sheet: str = "Sheet1"
    regn_no: str = ""
    j_no: str = ""
    date_iso: str = ""
    card_id: int | None = None


class GsheetConfigPayload(BaseModel):
    webapp_url: str = ""
    token: str = ""


class QuotationItemPayload(BaseModel):
    description: str = ""
    variant: str = "TYRE"
    qty: float | int = 0
    rate_incl_gst: float | int = 0
    gst_pct: float | None = None


class QuotationPayload(BaseModel):
    id: int | None = None
    quotation_no: str = ""
    date_iso: str = ""
    name: str = ""
    vehicle_no: str = ""
    address: str = ""
    care_of: str = ""
    gst_pct: float = 18.0
    items: list[QuotationItemPayload] = Field(default_factory=list)
    terms: list[str] = Field(default_factory=lambda: [
        "Delivery against Payment only at Anakapalli",
        "Validity for 7 days only",
        "",
    ])
    action_type: str = "PRINT"
    include_stamp: bool = False


@app.get("/")
def serve_index() -> FileResponse:
    return FileResponse(STATIC_DIR / "index.html")


@app.get("/api/health")
def health_check() -> dict[str, bool]:
    """Instant non-blocking health probe for the desktop launcher."""
    return {"ok": True}


@app.get("/api/download/start-app")
def download_start_app() -> Response:
    bat_path = BASE_DIR / "start_app.bat"
    if not bat_path.exists():
        raise HTTPException(status_code=404, detail="start_app.bat not found")
    return Response(
        content=bat_path.read_bytes(),
        media_type="application/octet-stream",
        headers={"Content-Disposition": 'attachment; filename="start_app.bat"'},
    )


@app.get("/api/download/workbook")
def download_workbook() -> FileResponse:
    if not excel.excel_path.exists():
        raise HTTPException(status_code=404, detail="Excel workbook not found")
    return FileResponse(
        path=excel.excel_path,
        filename=excel.excel_path.name,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.get("/api/gsheet/config")
def get_gsheet_config() -> dict[str, Any]:
    url = db.get_setting("gsheet_url").strip()
    token = db.get_setting("gsheet_token").strip()
    return {
        "connected": bool(url),
        "webapp_url": url,
        "has_token": bool(token),
        "sheet_name": gsheet.sheet_name if url else "",
        "sheet_url": gsheet.sheet_url if url else "",
        "last_sync_iso": gsheet.last_sync_iso if url else "",
    }


@app.get("/api/gsheet/script")
def get_gsheet_script() -> dict[str, str]:
    if not APPS_SCRIPT_PATH.exists():
        raise HTTPException(status_code=404, detail="Apps Script file not found")
    return {"script": APPS_SCRIPT_PATH.read_text(encoding="utf-8")}


@app.post("/api/gsheet/config")
def save_gsheet_config(payload: GsheetConfigPayload) -> dict[str, Any]:
    url = payload.webapp_url.strip()
    token = payload.token.strip()
    if not url:
        db.set_setting("gsheet_url", "")
        db.set_setting("gsheet_token", "")
        gsheet.configure("", "")
        return {"ok": True, "connected": False, "message": "Switched back to local Excel file."}

    if not url.startswith("https://"):
        raise HTTPException(status_code=400, detail="Web App URL must start with https://")

    test_client = GoogleSheetService(url, token)
    try:
        info = test_client.sync_now()
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"Could not connect to Google Sheet: {exc}") from exc

    db.set_setting("gsheet_url", url)
    db.set_setting("gsheet_token", token)
    gsheet.adopt_synced_state(test_client)

    return {
        "ok": True,
        "connected": True,
        "message": f"Connected to Google Sheet '{gsheet.sheet_name}' ({info['total_visits']} visits).",
        **info,
    }


@app.post("/api/gsheet/sync")
def sync_gsheet_now() -> dict[str, Any]:
    try:
        if is_gsheet_mode():
            info = gsheet.sync_now()
            for q in db.list_unsynced_quotations():
                calc = compute_quotation_totals(q)
                res = gsheet.save_quotation({
                    **q,
                    "gst_pct_summary": calc["gst_summary"],
                    "description_summary": calc["description_summary"],
                    "package_summary": calc["package_summary"],
                    "rate_incl_summary": calc["rate_incl_summary"],
                    "rate_excl_summary": calc["rate_excl_summary"],
                    "items_breakdown": calc["items_breakdown"],
                })
                if res.get("row_num"):
                    db.update_quotation_gsheet_row(q["quotation_no"], int(res["row_num"]))
                elif res.get("needs_script_update"):
                    break
            return {"ok": True, "source_mode": "gsheet", **info}
        excel._ensure_loaded(force=True)
        return {"ok": True, "source_mode": "excel", **excel.get_status()}
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Sync failed: {exc}") from exc


def _resolve_next_j_no(sheet_status: dict[str, Any]) -> str:
    candidate = str(sheet_status.get("suggested_next_j_no") or "1")
    prefix, sep, number = candidate.rpartition("-")
    while db.has_pending_jobcard_jno(candidate):
        number = str(int(number or 0) + 1)
        candidate = prefix + sep + number
    return candidate


def _fetch_live_sheet_status(force: bool = False) -> tuple[dict[str, Any], bool]:
    ds = get_data_source()
    gs_mode = is_gsheet_mode()
    if force:
        if gs_mode:
            sheet_status = gsheet.sync_now()
        else:
            sheet_status = ds.get_status(force=True)
    else:
        sheet_status = ds.get_status()
    return sheet_status, gs_mode


@app.get("/api/status")
def get_status(refresh: bool = False) -> dict[str, Any]:
    ds = get_data_source()
    gs_mode = is_gsheet_mode()
    try:
        sheet_status, gs_mode = _fetch_live_sheet_status(force=refresh)
    except Exception as exc:
        sheet_status = {
            "excel_path": ds._source_label() or str(excel.excel_path),
            "error": str(exc),
            "total_visits": 0,
            "unique_phones": 0,
            "last_j_no": 0,
            "suggested_next_j_no": "1",
        }
    counts = db.get_counts()
    sheet_status["suggested_next_j_no"] = _resolve_next_j_no(sheet_status)
    sheet_status["source_mode"] = "gsheet" if gs_mode else "excel"
    sheet_status["gsheet_connected"] = gs_mode
    sheet_status["sheet_url"] = gsheet.sheet_url if gs_mode else ""
    sheet_status["last_sync_iso"] = gsheet.last_sync_iso if gs_mode else ""
    sheet_status["outbox_pending"] = gsheet.get_pending_outbox_count() if gs_mode else 0
    sheet_status["cache_loading"] = bool(gs_mode and sheet_status.get("loading"))
    return {**sheet_status, **counts}


@app.get("/api/next-jno")
def get_next_j_no() -> dict[str, Any]:
    """Fetch the latest next Job ID directly from the live sheet (fast path)."""
    gs_mode = is_gsheet_mode()
    try:
        if gs_mode:
            sheet_status = gsheet.get_fast_next_j_no()
        else:
            sheet_status = get_data_source().get_status(force=True)
    except Exception as exc:
        raise HTTPException(status_code=502, detail=f"Could not fetch latest sheet data: {exc}") from exc

    next_j_no = _resolve_next_j_no(sheet_status)
    return {
        "ok": True,
        "next_j_no": next_j_no,
        "last_j_no": sheet_status.get("last_j_no", ""),
        "source_mode": "gsheet" if gs_mode else "excel",
        "total_visits": sheet_status.get("total_visits", 0),
        "last_sync_iso": gsheet.last_sync_iso if gs_mode else "",
        "apps_script_outdated": bool(sheet_status.get("apps_script_outdated", False)),
    }


def _compute_kms_covered(current_odo: str, fitment_odo: str) -> str:
    try:
        cur = float(str(current_odo or "").strip())
        fit = float(str(fitment_odo or "").strip())
        diff = cur - fit
        return str(int(diff) if diff.is_integer() else diff)
    except (TypeError, ValueError):
        return ""


def _excel_visit_to_jobcard(xl: dict[str, Any], fallback_jno: str = "") -> dict[str, Any]:
    company = xl.get("company", "")
    vehicle = xl.get("vehicle", "")
    mobile = xl.get("mobile", "")
    email = db.get_customer_email(mobile) if mobile else ""
    return {
        "id": None,
        "j_no": xl.get("j_no") or fallback_jno,
        "date_iso": xl.get("date_iso") or dt.date.today().isoformat(),
        "time_in": "",
        "time_out": "",
        "name": xl.get("name", ""),
        "address": xl.get("area", ""),
        "email": email,
        "mobile": mobile,
        "vehicle_make_model": xl.get("vehicle_full", ""),
        "company": company,
        "vehicle": vehicle,
        "regn_no": xl.get("regn_no", ""),
        "odometer_reading": str(xl["kms"]) if xl.get("kms") is not None else "",
        "avg_kms_day": "",
        "tyres": xl.get("tyres", ""),
        "vehicle_purchase_date": xl.get("vehicle_purchase_date", ""),
        "current_tyre_size": xl.get("current_tyre_size", ""),
        "current_fitted_brand": xl.get("current_fitted_brand", ""),
        "current_fitment_date": xl.get("current_fitment_date", ""),
        "odometer_at_fitment": str(xl["odometer_at_fitment"]) if xl.get("odometer_at_fitment") is not None else "",
        "kms_covered": str(xl["kms_covered"]) if xl.get("kms_covered") is not None else "",
        "new_fitment_date": xl.get("new_fitment_date", ""),
        "new_tyre_size": xl.get("new_tyre_size", ""),
        "new_brand_fitted": xl.get("new_brand_fitted", ""),
        "fuel_level": "",
        "other_observations": "",
        "checklist": {},
        "services": {},
        "internal": {},
        "status": "COMPLETED",
        "excel_row": xl.get("row_num"),
        "sr_no": xl.get("sr_no", ""),
        "sheet": xl.get("sheet", ""),
        "source": "excel",
    }


def _norm_reg(val: Any) -> str:
    return re.sub(r"[^A-Z0-9]", "", str(val or "").upper())


def _find_last_visit(
    mobile: str,
    exclude_j_no: str = "",
    regn_no: str = "",
    current_date_iso: str = "",
    exclude_excel_row: int | None = None,
) -> dict[str, Any] | None:
    if not mobile:
        return None
    try:
        phone_res = get_data_source().lookup_phone(mobile)
    except Exception:
        return None
    clean_reg = _norm_reg(regn_no)
    ex_jno = str(exclude_j_no or "").strip()
    cur_date = str(current_date_iso or "").strip()
    for v in phone_res.get("visits", []):
        if v.get("kms") is None or v.get("kms") == "":
            continue
        if clean_reg and _norm_reg(v.get("regn_no")) != clean_reg:
            continue
        if exclude_excel_row and v.get("sheet") == "Sheet1" and v.get("row_num") == exclude_excel_row:
            continue
        vj = str(v.get("j_no") or "").strip()
        if ex_jno and vj == ex_jno:
            continue
        vdate = str(v.get("date_iso") or "").strip()
        if cur_date and vdate and vdate > cur_date:
            continue
        if cur_date and vdate == cur_date and not ex_jno:
            # Skip same-day entry when current card has no J.No yet to avoid showing itself
            continue
        return v
    return None


@app.get("/api/lookup/phone")
def lookup_phone(q: str = Query(..., min_length=1)) -> dict[str, Any]:
    cleaned = q.strip()
    if not cleaned:
        return {"query": "", "mode": "phone", "phone": "", "regn_no": "", "email": "", "visits": [], "vehicles": []}

    try:
        result = get_data_source().lookup_query(cleaned)
    except FileNotFoundError as exc:
        raise HTTPException(
            status_code=503,
            detail="No sheet connected yet. Click 'Google Sheet' in the top bar to connect your Google Sheet URL, or place PCR_CUSTOMER_LIST_MERGED_SORTED.xlsx in the shop folder.",
        ) from exc
    except Exception as exc:
        raise HTTPException(
            status_code=502,
            detail=f"Could not read customer sheet: {exc}",
        ) from exc

    phone_key = result.get("phone") or normalize_phone(cleaned)
    saved_email = db.get_customer_email(phone_key) if phone_key else ""
    local_cards = db.get_jobcards_by_mobile(phone_key) if phone_key else []
    if not saved_email:
        for card in local_cards:
            if card.get("email"):
                saved_email = card["email"]
                break

    result["email"] = saved_email
    result["open_cards"] = [c for c in local_cards if c.get("status") == "OPEN"]
    return result


@app.get("/api/lookup/jobcard")
def lookup_jobcard(j_no: str = Query(..., min_length=1)) -> dict[str, Any]:
    key = j_no.strip()
    local = db.get_jobcard_by_jno(key)
    xl = None
    try:
        xl = get_data_source().lookup_j_no(key)
    except Exception:
        xl = None

    if not local and not xl:
        return {"found": False, "j_no": key, "source": None, "jobcard": None}

    if local:
        last_visit = _find_last_visit(
            local.get("mobile", ""),
            exclude_j_no=key,
            regn_no=local.get("regn_no", ""),
            current_date_iso=local.get("date_iso", ""),
            exclude_excel_row=local.get("excel_row"),
        )
        return {
            "found": True,
            "j_no": key,
            "source": "app_and_excel" if xl else "app",
            "jobcard": local,
            "last_visit": last_visit,
        }

    # Build jobcard shape from Excel row
    card = _excel_visit_to_jobcard(xl, fallback_jno=key)
    last_visit = _find_last_visit(
        card.get("mobile", ""),
        exclude_j_no=key,
        regn_no=card.get("regn_no", ""),
        current_date_iso=card.get("date_iso", ""),
        exclude_excel_row=card.get("excel_row"),
    )
    return {
        "found": True,
        "j_no": key,
        "source": "excel",
        "jobcard": card,
        "last_visit": last_visit,
    }


@app.get("/api/jobcards")
def list_jobcards(
    status: str = "ALL",
    date_iso: str = "",
    include_excel: bool = True,
    refresh: bool = False,
    limit: int = 500,
) -> dict[str, Any]:
    if refresh:
        try:
            _fetch_live_sheet_status(force=True)
        except Exception:
            pass
    clean_date = date_iso.strip()
    db_items = db.list_jobcards(status=status, date_iso=clean_date, limit=limit)
    for item in db_items:
        item["source"] = "app_and_excel" if item.get("excel_row") else "app"

    items = list(db_items)
    if include_excel and status.upper() in ("ALL", "COMPLETED"):
        if is_gsheet_mode() and not refresh and not gsheet.is_cache_ready():
            gsheet.trigger_background_load()
            xl_visits = []
        else:
            try:
                ds = get_data_source()
                xl_visits = ds.lookup_date(clean_date) if clean_date else ds.lookup_recent(limit=120)
            except Exception:
                xl_visits = []

        seen_rows = {
            int(c["excel_row"])
            for c in db_items
            if c.get("excel_row") is not None
        }
        seen_jnos = {
            str(c.get("j_no") or "").strip()
            for c in db_items
            if str(c.get("j_no") or "").strip()
        }
        seen_regns = {
            (str(c.get("date_iso") or "").strip(), _norm_reg(c.get("regn_no")), str(c.get("mobile") or "").strip())
            for c in db_items
            if _norm_reg(c.get("regn_no"))
        }

        for v in xl_visits:
            vrow = v.get("row_num")
            if vrow is not None and int(vrow) in seen_rows:
                continue
            vj = str(v.get("j_no") or "").strip()
            vr = _norm_reg(v.get("regn_no"))
            vm = str(v.get("mobile") or "").strip()
            vd = str(v.get("date_iso") or "").strip()
            if vj and vj in seen_jnos:
                continue
            if vr and (vd, vr, vm) in seen_regns:
                continue
            items.append(_excel_visit_to_jobcard(v))

    # Keep OPEN (pending) cards first, then newest date/id/row
    items.sort(
        key=lambda c: (
            0 if c.get("status") == "OPEN" else 1,
            str(c.get("date_iso") or ""),
            int(c.get("id") or 0),
            int(c.get("excel_row") or 0),
        ),
        reverse=False,
    )
    # Sort within OPEN vs COMPLETED newest-first
    open_items = sorted(
        [c for c in items if c.get("status") == "OPEN"],
        key=lambda c: (str(c.get("date_iso") or ""), int(c.get("id") or 0)),
        reverse=True,
    )
    done_items = sorted(
        [c for c in items if c.get("status") != "OPEN"],
        key=lambda c: (str(c.get("date_iso") or ""), int(c.get("id") or 0), int(c.get("excel_row") or 0)),
        reverse=True,
    )
    return {"items": open_items + done_items}


@app.get("/api/jobcards/{card_id}")
def get_jobcard(card_id: int) -> dict[str, Any]:
    card = db.get_jobcard_by_id(card_id)
    if not card:
        raise HTTPException(status_code=404, detail="Job card not found")
    last_visit = _find_last_visit(
        card.get("mobile", ""),
        exclude_j_no=card.get("j_no", ""),
        regn_no=card.get("regn_no", ""),
        current_date_iso=card.get("date_iso", ""),
        exclude_excel_row=card.get("excel_row"),
    )
    return {"found": True, "jobcard": card, "last_visit": last_visit}


@app.delete("/api/jobcards/{card_id}")
def delete_jobcard(card_id: int) -> dict[str, Any]:
    if not db.delete_jobcard(card_id):
        raise HTTPException(status_code=404, detail="Job card not found")
    return {"ok": True, "deleted_id": card_id}


@app.post("/api/excel/delete")
def delete_excel_listing(payload: DeleteExcelPayload) -> dict[str, Any]:
    ds = get_data_source()
    try:
        res = ds.delete_visit(
            row_num=payload.row_num,
            regn_no=payload.regn_no,
            j_no=payload.j_no,
            date_iso=payload.date_iso,
            sheet=payload.sheet or "Sheet1",
        )
    except PermissionError as exc:
        raise HTTPException(status_code=423, detail=str(exc)) from exc
    except ValueError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Sheet delete failed: {exc}") from exc

    deleted_row = int(res.get("deleted_row") or payload.row_num)
    if (res.get("sheet") or payload.sheet or "Sheet1") == "Sheet1":
        db.sync_deleted_excel_row(deleted_row, j_no=payload.j_no, regn_no=payload.regn_no)
    if payload.card_id is not None:
        db.delete_jobcard(payload.card_id)

    return {
        "ok": True,
        "message": f"Deleted {res['sheet']} row {res['deleted_row']} from {Path(res['excel_path']).name if res.get('excel_path') else 'Sheet'}",
        **res,
    }


@app.post("/api/jobcards")
def save_jobcard(payload: JobCardPayload) -> dict[str, Any]:
    data = payload.model_dump()
    if data["j_no"].strip() == "2-":
        data["j_no"] = ""
    if not data["date_iso"]:
        data["date_iso"] = dt.date.today().isoformat()
    norm_mobile = normalize_phone(data["mobile"])
    if norm_mobile:
        data["mobile"] = norm_mobile

    ds = get_data_source()
    comp, veh = ds.split_make_and_model(
        data.get("vehicle_make_model", ""),
        data.get("company", ""),
        data.get("vehicle", ""),
    )
    data["company"] = comp
    data["vehicle"] = veh

    excel_result = None
    if payload.sync_excel:
        try:
            excel_result = ds.upsert_visit(
                {
                    "j_no": data["j_no"],
                    "date_iso": data["date_iso"],
                    "vehicle_make_model": data["vehicle_make_model"],
                    "company": comp,
                    "vehicle": veh,
                    "regn_no": data["regn_no"],
                    "name": data["name"],
                    "mobile": data["mobile"],
                    "area": data["address"],
                    "kms": data["odometer_reading"],
                    "tyres": data["tyres"],
                }
            )
            data["excel_row"] = excel_result["row_num"]
        except PermissionError as exc:
            raise HTTPException(status_code=423, detail=str(exc)) from exc
        except Exception as exc:
            raise HTTPException(status_code=500, detail=f"Excel update failed: {exc}") from exc

    saved = db.save_jobcard(data)
    return {"ok": True, "jobcard": saved, "excel_result": excel_result}


@app.post("/api/eod")
def submit_eod(payload: EodPayload) -> dict[str, Any]:
    j_no = payload.j_no.strip()
    if not j_no or j_no == "2-":
        raise HTTPException(status_code=400, detail="Enter Job ID (J.NO) after 2- to update Excel")

    existing = (
        (db.get_jobcard_by_id(payload.id) if payload.id is not None else None)
        or db.get_jobcard_by_jno(j_no)
        or {}
    )
    date_iso = payload.date_iso.strip() or existing.get("date_iso") or dt.date.today().isoformat()
    norm_mobile = normalize_phone(payload.mobile) or existing.get("mobile", "")

    ds = get_data_source()
    make_model = payload.vehicle_make_model.strip() or existing.get("vehicle_make_model", "")
    comp, veh = ds.split_make_and_model(
        make_model,
        payload.company.strip() or existing.get("company", ""),
        payload.vehicle.strip() or existing.get("vehicle", ""),
    )

    merged_services = dict(existing.get("services") or {})
    merged_services.update(payload.services or {})

    merged_internal = dict(existing.get("internal") or {})
    if payload.technician_name.strip():
        merged_internal["technician_name"] = payload.technician_name.strip()
    if payload.remarks.strip():
        merged_internal["remarks"] = payload.remarks.strip()

    cur_odo = payload.odometer_reading.strip() or existing.get("odometer_reading", "")
    fit_odo = payload.odometer_at_fitment.strip() or existing.get("odometer_at_fitment", "")
    kms_cov = payload.kms_covered.strip() or _compute_kms_covered(cur_odo, fit_odo) or existing.get("kms_covered", "")

    record = {
        "id": existing.get("id"),
        "j_no": j_no,
        "date_iso": date_iso,
        "time_in": payload.time_in.strip() or existing.get("time_in", ""),
        "time_out": payload.time_out.strip() or existing.get("time_out", ""),
        "name": payload.name.strip() or existing.get("name", ""),
        "address": payload.address.strip() or existing.get("address", ""),
        "email": payload.email.strip() or existing.get("email", ""),
        "mobile": norm_mobile,
        "vehicle_make_model": make_model or " ".join(p for p in (comp, veh) if p),
        "company": comp,
        "vehicle": veh,
        "regn_no": (payload.regn_no.strip() or existing.get("regn_no", "")).upper(),
        "odometer_reading": cur_odo,
        "avg_kms_day": payload.avg_kms_day.strip() or existing.get("avg_kms_day", ""),
        "tyres": payload.tyres.strip() or existing.get("tyres", ""),
        "vehicle_purchase_date": payload.vehicle_purchase_date.strip() or existing.get("vehicle_purchase_date", ""),
        "current_tyre_size": (payload.current_tyre_size.strip() or existing.get("current_tyre_size", "")).upper(),
        "current_fitted_brand": (payload.current_fitted_brand.strip() or existing.get("current_fitted_brand", "")).upper(),
        "current_fitment_date": payload.current_fitment_date.strip() or existing.get("current_fitment_date", ""),
        "odometer_at_fitment": fit_odo,
        "kms_covered": kms_cov,
        "new_fitment_date": payload.new_fitment_date.strip() or existing.get("new_fitment_date", ""),
        "new_tyre_size": (payload.new_tyre_size.strip() or existing.get("new_tyre_size", "")).upper(),
        "new_brand_fitted": (payload.new_brand_fitted.strip() or existing.get("new_brand_fitted", "")).upper(),
        "fuel_level": existing.get("fuel_level", ""),
        "other_observations": existing.get("other_observations", ""),
        "checklist": existing.get("checklist") or {},
        "services": merged_services,
        "internal": merged_internal,
        "status": "COMPLETED",
    }

    try:
        excel_result = ds.upsert_visit(
            {
                "excel_row": payload.excel_row or existing.get("excel_row"),
                "j_no": record["j_no"],
                "date_iso": record["date_iso"],
                "vehicle_make_model": record["vehicle_make_model"],
                "company": comp,
                "vehicle": veh,
                "regn_no": record["regn_no"],
                "name": record["name"],
                "mobile": record["mobile"],
                "area": record["address"],
                "kms": record["odometer_reading"],
                "tyres": record["tyres"],
                "vehicle_purchase_date": record["vehicle_purchase_date"],
                "current_tyre_size": record["current_tyre_size"],
                "current_fitted_brand": record["current_fitted_brand"],
                "current_fitment_date": record["current_fitment_date"],
                "odometer_at_fitment": record["odometer_at_fitment"],
                "kms_covered": record["kms_covered"],
                "new_fitment_date": record["new_fitment_date"],
                "new_tyre_size": record["new_tyre_size"],
                "new_brand_fitted": record["new_brand_fitted"],
            }
        )
    except PermissionError as exc:
        raise HTTPException(status_code=423, detail=str(exc)) from exc
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Excel update failed: {exc}") from exc

    record["excel_row"] = excel_result.get("row_num")
    saved = db.save_jobcard(record)

    sheet_label = Path(excel_result["excel_path"]).name if excel_result.get("excel_path") else "Sheet"
    if excel_result.get("row_num"):
        msg = f"Updated {sheet_label} (Sheet1 row {excel_result['row_num']}, J.NO {excel_result['j_no']})"
    else:
        msg = f"Saved locally & queued for {sheet_label} sync (J.NO {excel_result['j_no']})"

    return {
        "ok": True,
        "message": msg,
        "excel_result": excel_result,
        "jobcard": saved,
    }


@app.post("/api/export/pdf")
def export_pdf(payload: JobCardPayload) -> Response:
    data = payload.model_dump()
    if not data["date_iso"]:
        data["date_iso"] = dt.date.today().isoformat()
    pdf_bytes = generate_jobcard_pdf(data)
    safe_jno = "".join(c for c in data["j_no"] if c.isalnum() or c in ("-", "_")) or "jobcard"
    return Response(
        content=pdf_bytes,
        media_type="application/pdf",
        headers={"Content-Disposition": f'attachment; filename="JobCard_{safe_jno}.pdf"'},
    )


@app.post("/api/export/excel")
def export_excel(payload: JobCardPayload) -> Response:
    data = payload.model_dump()
    if not data["date_iso"]:
        data["date_iso"] = dt.date.today().isoformat()
    comp, veh = get_data_source().split_make_and_model(
        data.get("vehicle_make_model", ""),
        data.get("company", ""),
        data.get("vehicle", ""),
    )
    xlsx_bytes = generate_jobcard_excel(data, comp, veh)
    safe_jno = "".join(c for c in data["j_no"] if c.isalnum() or c in ("-", "_")) or "jobcard"
    return Response(
        content=xlsx_bytes,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="JobCard_{safe_jno}.xlsx"'},
    )


@app.get("/api/quotations")
def list_quotations(check_sheet: bool = True) -> dict[str, Any]:
    local_items = db.list_quotations(limit=200)
    sheet_qnos: list[str] = []
    if check_sheet and is_gsheet_mode():
        try:
            q_info = gsheet.get_fast_next_quotation_no()
            sheet_qnos = q_info.get("quotation_nos") or []
        except Exception:
            sheet_qnos = []
    last_qno, next_qno = _resolve_next_quotation_no(sheet_qnos, local_items)
    return {
        "items": local_items[:100],
        "last_quotation_no": last_qno,
        "next_quotation_no": next_qno,
        "warning": gsheet.quotation_sync_warning if is_gsheet_mode() else "",
    }


def _split_num_series(val: str) -> tuple[str, int] | None:
    s = str(val or "").strip()
    if not s:
        return None
    m = re.fullmatch(r"^(.*?)(\d+)$", s)
    if not m:
        return None
    return m.group(1), int(m.group(2))


def _resolve_next_quotation_no(
    sheet_qnos: list[str] | None = None,
    local_items: list[dict[str, Any]] | None = None,
) -> tuple[str, str]:
    items = local_items if local_items is not None else db.list_quotations(limit=500)
    combined: list[str] = list(sheet_qnos or [])
    for it in items:
        qno = str(it.get("quotation_no") or "").strip()
        if qno:
            combined.append(qno)

    if not combined:
        return "", "Q-1"

    known = set(combined)
    series = "Q-"
    for val in reversed(combined):
        parsed = _split_num_series(val)
        if parsed:
            series = parsed[0] or "Q-"
            break

    nums = []
    for val in known:
        parsed = _split_num_series(val)
        if parsed and parsed[0].upper() == series.upper():
            nums.append(parsed[1])
            # Preserve exact case of series found in sheet/DB
            if parsed[0]:
                series = parsed[0]

    last_num = max(nums) if nums else 0
    last_qno = f"{series}{last_num}" if last_num else combined[-1]
    next_num = last_num + 1
    while any(k.upper() == f"{series}{next_num}".upper() for k in known):
        next_num += 1
    return last_qno, f"{series}{next_num}"


@app.get("/api/next-quotation-no")
def get_next_quotation_no() -> dict[str, Any]:
    """Fetch the latest next Quotation No directly from the live Google Sheet Qotations tab."""
    sheet_qnos: list[str] = []
    apps_script_outdated = False
    if is_gsheet_mode():
        try:
            q_info = gsheet.get_fast_next_quotation_no()
            sheet_qnos = q_info.get("quotation_nos") or []
            apps_script_outdated = bool(q_info.get("apps_script_outdated"))
        except Exception as exc:
            raise HTTPException(status_code=502, detail=f"Could not read Qotations sheet: {exc}") from exc
    last_qno, next_qno = _resolve_next_quotation_no(sheet_qnos)
    return {
        "last_quotation_no": last_qno,
        "next_quotation_no": next_qno,
        "sheet_count": len(sheet_qnos),
        "apps_script_outdated": apps_script_outdated,
    }


@app.post("/api/quotations")
def save_quotation(payload: QuotationPayload) -> dict[str, Any]:
    raw = payload.model_dump()
    if not raw["date_iso"]:
        raw["date_iso"] = dt.date.today().isoformat()
    calc = compute_quotation_totals(raw)
    if not calc["items"]:
        raise HTTPException(status_code=400, detail="Enter at least one quotation product item before saving.")

    q_no = str(raw.get("quotation_no") or "").strip() or db.get_next_quotation_no()
    addr_val = str(raw.get("address") or raw.get("care_of") or "").strip().upper()
    record = {
        "id": raw.get("id"),
        "quotation_no": q_no,
        "date_iso": raw["date_iso"],
        "name": str(raw.get("name") or "").strip().upper(),
        "vehicle_no": str(raw.get("vehicle_no") or "").strip().upper(),
        "care_of": addr_val,
        "address": addr_val,
        "gst_pct": calc["gst_pct"],
        "items": calc["items"],
        "total_qty": calc["total_qty"],
        "subtotal_amount": calc["subtotal_amount"],
        "sgst_total": calc["sgst_total"],
        "cgst_total": calc["cgst_total"],
        "rounded": calc["rounded"],
        "grand_total": calc["grand_total"],
        "amount_words": calc["amount_words"],
        "terms": raw.get("terms") or [],
        "action_type": str(raw.get("action_type") or "PRINT").strip().upper(),
    }

    sheet_res = None
    warning = ""
    if is_gsheet_mode():
        sheet_payload = {
            **record,
            "gst_pct_summary": calc["gst_summary"],
            "description_summary": calc["description_summary"],
            "package_summary": calc["package_summary"],
            "rate_incl_summary": calc["rate_incl_summary"],
            "rate_excl_summary": calc["rate_excl_summary"],
            "items_breakdown": calc["items_breakdown"],
        }
        try:
            sheet_res = gsheet.save_quotation(sheet_payload)
            if sheet_res.get("row_num"):
                record["gsheet_row"] = sheet_res["row_num"]
            elif sheet_res.get("warning"):
                warning = str(sheet_res["warning"])
        except Exception as exc:
            warning = f"Saved locally, Google Sheet sync failed: {exc}"
        if not warning and gsheet.quotation_sync_warning:
            warning = gsheet.quotation_sync_warning

    saved = db.save_quotation(record)
    msg = (
        f"Saved Quotation {saved['quotation_no']} ({saved['action_type']}) to Qotations row {saved['gsheet_row']}."
        if saved.get("gsheet_row")
        else f"Saved Quotation {saved['quotation_no']} locally."
    )
    local_next = _resolve_next_quotation_no()[1]
    return {
        "ok": True,
        "quotation": saved,
        "next_quotation_no": local_next,
        "sheet_result": sheet_res,
        "warning": warning,
        "message": msg,
    }


@app.delete("/api/quotations/{qid}")
def delete_quotation(qid: int) -> dict[str, Any]:
    existing = db.get_quotation_by_id(qid)
    if not existing:
        raise HTTPException(status_code=404, detail="Quotation not found")

    deleted_row: int | None = None
    warning = ""
    if is_gsheet_mode():
        try:
            sheet_res = gsheet.delete_quotation(
                existing.get("quotation_no", ""),
                row_num=existing.get("gsheet_row"),
            )
            if sheet_res.get("deleted_row"):
                deleted_row = int(sheet_res["deleted_row"])
                db.sync_deleted_quotation_row(deleted_row)
            elif sheet_res.get("warning"):
                warning = str(sheet_res["warning"])
        except Exception as exc:
            raise HTTPException(status_code=500, detail=f"Google Sheet delete failed: {exc}") from exc

    db.delete_quotation(qid)
    qno = existing.get("quotation_no") or f"#{qid}"
    if deleted_row:
        msg = f"Deleted Quotation {qno} (Qotations row {deleted_row})."
    elif warning:
        msg = f"Deleted Quotation {qno} locally."
    else:
        msg = f"Deleted Quotation {qno}."
    return {
        "ok": True,
        "deleted_id": qid,
        "quotation_no": qno,
        "deleted_row": deleted_row,
        "next_quotation_no": db.get_next_quotation_no(),
        "warning": warning,
        "message": msg,
    }


@app.post("/api/quotations/pdf")
def export_quotation_pdf(payload: QuotationPayload) -> Response:
    data = payload.model_dump()
    if not data["date_iso"]:
        data["date_iso"] = dt.date.today().isoformat()
    pdf_bytes = generate_quotation_pdf(data, include_stamp=bool(payload.include_stamp))
    safe_qno = "".join(c for c in (data.get("quotation_no") or "quotation") if c.isalnum() or c in ("-", "_")) or "quotation"
    return Response(
        content=pdf_bytes,
        media_type="application/pdf",
        headers={"Content-Disposition": f'attachment; filename="Quotation_{safe_qno}.pdf"'},
    )
