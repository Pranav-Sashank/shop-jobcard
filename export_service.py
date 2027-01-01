"""PDF and Excel export generators matching jobcard.pdf layout and full-page A4 proportions."""

from __future__ import annotations

import datetime as dt
import io
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas

from excel_service import MONTH_NAMES

ASSETS_DIR = Path(__file__).resolve().parent / "static" / "assets"
MRF_LOGO_PATH = ASSETS_DIR / "mrf_logo.png"
MRF_LETTERHEAD_LOGO_PATH = ASSETS_DIR / "mrf_logo_letterhead.png"
CAR_DIAGRAM_PATH = ASSETS_DIR / "car_diagram.png"
MANAGER_STAMP_PATH = ASSETS_DIR / "manager_stamp_sig.png"

FONTS_DIR = Path(r"C:\Windows\Fonts")
FONT_REG = "Helvetica"
FONT_BOLD = "Helvetica-Bold"
FONT_COND_BOLD = "Helvetica-Bold"
FONT_LH_TITLE = "Helvetica-Bold"
FONT_LH_SUB = "Helvetica-Bold"
FONT_LH_ADDR = "Helvetica"
FONT_LH_CONT = "Helvetica"
FONT_LH_CONT_BOLD = "Helvetica-Bold"
FONT_QUOT_SERIF = "Times-Roman"
FONT_QUOT_SERIF_BOLD = "Times-Bold"
FONT_QUOT_COMIC = "Helvetica"
FONT_QUOT_COMIC_BOLD = "Helvetica-Bold"


def _reg_ttf(name: str, filename: str, subfont_index: int | None = None) -> str | None:
    p = FONTS_DIR / filename
    if not p.exists():
        return None
    try:
        kw = {"subfontIndex": subfont_index} if subfont_index is not None else {}
        pdfmetrics.registerFont(TTFont(name, str(p), **kw))
        return name
    except Exception:
        return None


try:
    calibri_reg = FONTS_DIR / "calibri.ttf"
    calibri_bold = FONTS_DIR / "calibrib.ttf"
    arial_nb = FONTS_DIR / "ARIALNB.TTF"
    if calibri_reg.exists() and calibri_bold.exists():
        pdfmetrics.registerFont(TTFont("Calibri", str(calibri_reg)))
        pdfmetrics.registerFont(TTFont("Calibri-Bold", str(calibri_bold)))
        FONT_REG = "Calibri"
        FONT_BOLD = "Calibri-Bold"
    if arial_nb.exists():
        pdfmetrics.registerFont(TTFont("ArialNarrow-Bold", str(arial_nb)))
        FONT_COND_BOLD = "ArialNarrow-Bold"
    else:
        FONT_COND_BOLD = FONT_BOLD

    FONT_LH_TITLE = FONT_COND_BOLD
    FONT_LH_SUB = _reg_ttf("Impact", "impact.ttf") or FONT_BOLD
    FONT_LH_ADDR = _reg_ttf("ArialNarrow", "ARIALN.TTF") or FONT_REG
    FONT_LH_CONT = _reg_ttf("Arial", "arial.ttf") or FONT_REG
    FONT_LH_CONT_BOLD = _reg_ttf("Arial-Bold", "arialbd.ttf") or FONT_BOLD
    FONT_QUOT_SERIF = _reg_ttf("Cambria", "cambria.ttc", subfont_index=0) or _reg_ttf("TimesNewRoman", "times.ttf") or "Times-Roman"
    FONT_QUOT_SERIF_BOLD = _reg_ttf("Cambria-Bold", "cambriab.ttf") or _reg_ttf("TimesNewRoman-Bold", "timesbd.ttf") or "Times-Bold"
    FONT_QUOT_COMIC = _reg_ttf("ComicSans", "comic.ttf") or FONT_REG
    FONT_QUOT_COMIC_BOLD = _reg_ttf("ComicSans-Bold", "comicbd.ttf") or FONT_BOLD
except Exception:
    pass


def _fmt_date(date_iso: str) -> str:
    if not date_iso:
        return ""
    try:
        d = dt.date.fromisoformat(date_iso)
        return d.strftime("%d-%b-%Y")
    except ValueError:
        return date_iso


def _draw_checkbox(c: canvas.Canvas, x: float, y: float, checked: bool, size: float = 3.5 * mm) -> None:
    c.setLineWidth(0.75)
    c.setStrokeColor(colors.black)
    c.rect(x, y, size, size, stroke=1, fill=0)
    if checked:
        c.setLineWidth(1.15)
        c.line(x + 0.7 * mm, y + size * 0.45, x + size * 0.42, y + 0.7 * mm)
        c.line(x + size * 0.42, y + 0.7 * mm, x + size - 0.6 * mm, y + size - 0.6 * mm)
        c.setLineWidth(0.75)


def generate_jobcard_pdf(data: dict[str, Any]) -> bytes:
    """Generate a single-page A4 PDF filling the full page with Calibri fonts matching jobcard.pdf."""
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=A4)
    w, h = A4  # 210mm x 297mm
    margin = 5 * mm
    left = 18 * mm
    right = w - 4 * mm
    cw = right - left

    maroon = colors.HexColor("#8b1313")

    # Top Header (y: 289mm -> 264mm)
    y = h - 8 * mm
    if MRF_LOGO_PATH.exists():
        c.drawImage(
            str(MRF_LOGO_PATH),
            left + 1 * mm,
            y - 23.5 * mm,
            width=14.5 * mm,
            height=25 * mm,
            preserveAspectRatio=True,
            mask="auto",
        )
    else:
        c.setFillColor(maroon)
        c.roundRect(left, y - 20 * mm, 15 * mm, 20 * mm, 1.5 * mm, stroke=0, fill=1)
        c.setFillColor(colors.white)
        c.setFont(FONT_BOLD, 11)
        c.drawCentredString(left + 7.5 * mm, y - 9 * mm, "MRF")
        c.setFont(FONT_BOLD, 9)
        c.drawCentredString(left + 7.5 * mm, y - 14.5 * mm, "T&S")

    c.setFillColor(colors.black)
    c.setFont(FONT_BOLD, 15.5)
    c.drawCentredString(left + 64 * mm, y - 16.5 * mm, "JOB CARD")
    c.setFont(FONT_BOLD, 7.2)
    c.drawCentredString(left + 64 * mm, y - 20.8 * mm, "VEHICLE ACKNOWLEDGEMENT - DELIVERY AUTHORISATION SLIP")
    c.setLineWidth(0.85)
    c.line(left + 21 * mm, y - 22.3 * mm, left + 107 * mm, y - 22.3 * mm)

    c.setFont(FONT_BOLD, 12.5)
    c.drawRightString(right, y - 2 * mm, "LAKSHMI SAHASRA TYRE ZONE")
    c.setFont(FONT_COND_BOLD, 9.2)
    c.drawRightString(right, y - 6.2 * mm, "MRF TYRES AND SERVICE FRANCHISE")
    c.setFont(FONT_REG, 8)
    c.drawRightString(right, y - 10.2 * mm, "# 12-4-102/2, Pudimadaka Road,")
    c.drawRightString(right, y - 13.8 * mm, "Near Visakha Dairy Zonal Office, ANAKAPALLI .")
    c.setFont(FONT_BOLD, 8)
    c.drawRightString(right, y - 17.4 * mm, "Cell : 92470 26666 / 92466 46606")
    c.setFont(FONT_REG, 8)
    c.drawRightString(right, y - 21 * mm, "email : mrfakp@gmail.com")

    # Customer Box (Left) & Job Card / Date / Time Box (Right)
    box_top = y - 24.5 * mm
    box_h = 25 * mm
    cust_w = 115 * mm
    meta_x = left + cust_w + 2 * mm
    meta_w = right - meta_x

    c.setStrokeColor(colors.black)
    c.setLineWidth(0.85)
    c.roundRect(left, box_top - box_h, cust_w, box_h, 2 * mm, stroke=1, fill=0)
    c.roundRect(meta_x, box_top - box_h, meta_w, box_h, 2 * mm, stroke=1, fill=0)

    c.setFont(FONT_BOLD, 8.2)
    c.drawString(left + 2.5 * mm, box_top - 6.2 * mm, "NAME")
    c.setFont(FONT_BOLD, 12.5)
    c.drawString(left + 15 * mm, box_top - 6.2 * mm, str(data.get("name") or "")[:55])
    c.line(left + 14 * mm, box_top - 7.3 * mm, left + cust_w - 3 * mm, box_top - 7.3 * mm)

    c.setFont(FONT_BOLD, 8.2)
    c.drawString(left + 2.5 * mm, box_top - 13.8 * mm, "ADDRESS")
    c.setFont(FONT_BOLD, 11.8)
    c.drawString(left + 19 * mm, box_top - 13.8 * mm, str(data.get("address") or "")[:28])
    c.line(left + 18 * mm, box_top - 14.9 * mm, left + 65 * mm, box_top - 14.9 * mm)

    c.setFont(FONT_BOLD, 8.2)
    c.drawString(left + 67 * mm, box_top - 13.8 * mm, "EMAIL")
    c.setFont(FONT_BOLD, 11.5)
    c.drawString(left + 78 * mm, box_top - 13.8 * mm, str(data.get("email") or "")[:24])
    c.line(left + 77 * mm, box_top - 14.9 * mm, left + cust_w - 3 * mm, box_top - 14.9 * mm)

    c.setFont(FONT_BOLD, 8.2)
    c.drawString(left + 2.5 * mm, box_top - 21.4 * mm, "CONTACT No.")
    c.setFont(FONT_BOLD, 12.5)
    c.drawString(left + 24 * mm, box_top - 21.4 * mm, str(data.get("mobile") or ""))
    c.line(left + 23 * mm, box_top - 22.5 * mm, left + cust_w - 3 * mm, box_top - 22.5 * mm)

    mid_mx = meta_x + meta_w / 2
    mid_my = box_top - box_h / 2
    c.line(mid_mx, box_top, mid_mx, box_top - box_h)
    c.line(meta_x, mid_my, right, mid_my)

    c.setFont(FONT_BOLD, 7.5)
    c.drawString(meta_x + 2 * mm, box_top - 4.5 * mm, "JOB CARD No.")
    c.drawString(mid_mx + 2 * mm, box_top - 4.5 * mm, "DATE")
    c.drawString(meta_x + 2 * mm, mid_my - 4.5 * mm, "TIME IN :")
    c.drawString(mid_mx + 2 * mm, mid_my - 4.5 * mm, "TIME OUT :")

    c.setFont(FONT_BOLD, 12.8)
    c.drawString(meta_x + 2 * mm, box_top - 10 * mm, str(data.get("j_no") or "2-"))
    c.setFont(FONT_BOLD, 12)
    c.drawString(mid_mx + 2 * mm, box_top - 10 * mm, _fmt_date(str(data.get("date_iso") or "")))
    c.drawString(meta_x + 2 * mm, mid_my - 10 * mm, str(data.get("time_in") or ""))
    c.drawString(mid_mx + 2 * mm, mid_my - 10 * mm, str(data.get("time_out") or ""))

    # Vehicle Row
    veh_top = box_top - box_h - 2.5 * mm
    veh_h = 15 * mm
    c.roundRect(left, veh_top - veh_h, cw, veh_h, 2 * mm, stroke=1, fill=0)
    col_x = [left, left + 53 * mm, left + 98 * mm, left + 144 * mm, right]
    for x_pos in col_x[1:-1]:
        c.line(x_pos, veh_top, x_pos, veh_top - veh_h)
    c.line(left, veh_top - 6 * mm, right, veh_top - 6 * mm)

    headers = ["VEHICLE MAKE & MODEL", "REGN No.", "ODOMETER READING", "AVG KMS RUN / DAY"]
    vals = [
        str(data.get("vehicle_make_model") or "")[:28],
        str(data.get("regn_no") or ""),
        str(data.get("odometer_reading") or ""),
        str(data.get("avg_kms_day") or ""),
    ]
    for i, hdr in enumerate(headers):
        cx = (col_x[i] + col_x[i + 1]) / 2
        c.setFont(FONT_BOLD, 7.5)
        c.drawCentredString(cx, veh_top - 4.4 * mm, hdr)
        c.setFont(FONT_BOLD, 12.5)
        c.drawCentredString(cx, veh_top - 12 * mm, vals[i])

    # Checklist & Fuel Level Row
    chk_top = veh_top - veh_h - 2.5 * mm
    chk_h = 22.5 * mm
    c.roundRect(left, chk_top - chk_h, cw, chk_h, 2 * mm, stroke=1, fill=0)
    c.line(left + 31 * mm, chk_top, left + 31 * mm, chk_top - chk_h)
    c.line(left + 148 * mm, chk_top, left + 148 * mm, chk_top - chk_h)

    checklist = data.get("checklist") or {}
    if CAR_DIAGRAM_PATH.exists():
        c.drawImage(
            str(CAR_DIAGRAM_PATH),
            left + 3.5 * mm,
            chk_top - 15 * mm,
            width=24 * mm,
            height=13.5 * mm,
            preserveAspectRatio=True,
            mask="auto",
        )

    c.setFont(FONT_BOLD, 6.2)
    c.drawString(left + 1.5 * mm, chk_top - 20.2 * mm, "SCRATCH")
    _draw_checkbox(c, left + 12.2 * mm, chk_top - 20.8 * mm, bool(checklist.get("scratch")), 2.7 * mm)
    c.drawString(left + 17 * mm, chk_top - 20.2 * mm, "DENT")
    _draw_checkbox(c, left + 25.2 * mm, chk_top - 20.8 * mm, bool(checklist.get("dent")), 2.7 * mm)

    items = [
        [("VEHICLE DOCUMENT BOOK", "vehicle_document_book"), ("STEREO SPEAKER", "stereo_speaker"), ("AIR FRESHNER", "air_freshner")],
        [("IDOL", "idol"), ("FLOOR MATS", "floor_mats"), ("TOOK KIT", "tool_kit")],
        [("MOBILE CHARGER", "mobile_charger"), ("WHEEL CAPS", "wheel_caps"), ("SPARE WHEEL", "spare_wheel")],
    ]
    col_starts = [left + 33 * mm, left + 79 * mm, left + 114 * mm]
    box_xs = [left + 72.5 * mm, left + 107.5 * mm, left + 142 * mm]
    c.setStrokeColor(colors.black)
    c.setLineWidth(0.8)
    c.setFont(FONT_REG, 7)
    for col_idx, col_items in enumerate(items):
        for row_idx, (label, key) in enumerate(col_items):
            iy = chk_top - (6 + row_idx * 6.8) * mm
            c.drawString(col_starts[col_idx], iy, label)
            _draw_checkbox(c, box_xs[col_idx], iy - 0.8 * mm, bool(checklist.get(key)), 3.1 * mm)

    obs_x = left + 150 * mm
    c.setFont(FONT_BOLD, 6.8)
    c.drawString(obs_x, chk_top - 4.2 * mm, "OTHER OBSERVATIONS")
    c.setFont(FONT_BOLD, 9.5)
    obs_text = str(data.get("other_observations") or "")
    c.drawString(obs_x, chk_top - 8.8 * mm, obs_text[:28])
    if len(obs_text) > 28:
        c.drawString(obs_x, chk_top - 12.2 * mm, obs_text[28:56])

    c.setFont(FONT_BOLD, 6.8)
    c.drawString(obs_x, chk_top - 19 * mm, f"FUEL LEVEL: {str(data.get('fuel_level') or '')}")
    gx = right - 9 * mm
    gy = chk_top - 17 * mm
    c.setFont(FONT_BOLD, 6.5)
    c.drawString(gx - 3.2 * mm, gy + 2.2 * mm, "F")
    c.drawString(gx - 3.2 * mm, gy - 4.2 * mm, "E")
    c.arc(gx - 1 * mm, gy - 3.2 * mm, gx + 5.2 * mm, gy + 3.2 * mm, startAng=-90, extent=180)
    c.circle(gx + 5.2 * mm, gy, 0.75 * mm, stroke=1, fill=1)

    # SERVICES SELECTED
    srv_title_y = chk_top - chk_h - 5 * mm
    c.setFont(FONT_BOLD, 9.5)
    c.drawCentredString(left + cw / 2, srv_title_y, "SERVICES SELECTED")

    srv_top = srv_title_y - 1.8 * mm
    srv_h = 13.5 * mm
    c.roundRect(left, srv_top - srv_h, cw, srv_h, 2 * mm, stroke=1, fill=0)
    c.line(left, srv_top - srv_h / 2, right, srv_top - srv_h / 2)
    sx = [left, left + 47 * mm, left + 63 * mm, left + 111 * mm, left + 127 * mm, left + 176 * mm, right]
    for x_pos in sx[1:-1]:
        c.line(x_pos, srv_top, x_pos, srv_top - srv_h)

    services = data.get("services") or {}
    srv_defs = [
        (0, 0, "TYRE FITMENT", "tyre_fitment"),
        (0, 1, "TUBELESS REPAIR", "tubeless_repair"),
        (1, 0, "WHEEL BALANCING", "wheel_balancing"),
        (1, 1, "WHEEL ALIGNMENT", "wheel_alignment"),
        (2, 0, "NITROGENISING", "nitrogenising"),
        (2, 1, "A/C. RECOVERY & RECHARGE", "ac_recovery_recharge"),
    ]
    c.setFont(FONT_BOLD, 7.5)
    for col_i, row_i, lbl, key in srv_defs:
        lx = sx[col_i * 2] + 2 * mm
        bx = sx[col_i * 2 + 1] + 6 * mm
        ty = srv_top - (4.7 if row_i == 0 else 11.4) * mm
        c.drawString(lx, ty, lbl)
        _draw_checkbox(c, bx, ty - 0.8 * mm, bool(services.get(key)), 3.3 * mm)

    # Terms & Customer Signature
    sig1_y = srv_top - srv_h - 9.5 * mm
    c.setFont(FONT_BOLD, 7.5)
    c.drawString(left + 4 * mm, sig1_y, "FOR TERMS & CONDITIONS SEE OVERLEAF")
    c.drawRightString(right - 4 * mm, sig1_y, "(CUSTOMER SIGNATURE)")

    # Tear dashed line + INTERNAL USE ONLY
    dash_y = sig1_y - 3.5 * mm
    c.setDash(3, 2)
    c.line(left, dash_y, right, dash_y)
    c.setDash()
    c.setFont(FONT_BOLD, 9.5)
    c.drawCentredString(left + cw / 2, dash_y - 5 * mm, "INTERNAL USE ONLY")

    # TYRE DETAILS Table (10 rows x 6.3mm = 63mm)
    internal = data.get("internal") or {}
    tyre_details = internal.get("tyre_details") or {}
    td_top = dash_y - 6.5 * mm
    td_row_h = 6.3 * mm
    td_rows = [
        ("TYRE DETAILS", "header"),
        ("MAKE **", "make"),
        ("MODEL / PATTERN", "model"),
        ("SIZE", "size"),
        ("SL.No.", "sl_no"),
        ("SKID DEPTH (mm)", "skid_depth"),
        ("INNER SHOULDER WEAR (Y/N)", "inner_wear"),
        ("OUTER SHOULDER WEAR (Y/N)", "outer_wear"),
        ("UNEVEN WEAR (Y/N)", "uneven_wear"),
        ("AIR PRESSURE (PSI) INIT/REC", "air_pressure"),
    ]
    td_h = len(td_rows) * td_row_h
    td_cols = [left, left + 53 * mm, left + 80.8 * mm, left + 108.6 * mm, left + 136.4 * mm, left + 164.2 * mm, right]
    td_keys = ["lf", "rf", "lr", "rr", "stp"]
    td_labels = ["L/F", "R/F", "L/R", "R/R", "STP"]

    c.setFillColor(maroon)
    c.rect(td_cols[1], td_top - td_row_h, right - td_cols[1], td_row_h, stroke=0, fill=1)
    c.setFillColor(colors.black)
    c.rect(left, td_top - td_h, cw, td_h, stroke=1, fill=0)

    for i in range(1, len(td_rows)):
        ry = td_top - i * td_row_h
        c.line(left, ry, right, ry)
    for cx in td_cols[1:-1]:
        c.line(cx, td_top, cx, td_top - td_h)

    last_row_top = td_top - (len(td_rows) - 1) * td_row_h
    last_row_bot = td_top - td_h
    for c_i in range(5):
        mid_c = (td_cols[c_i + 1] + td_cols[c_i + 2]) / 2
        c.line(mid_c, last_row_top, mid_c, last_row_bot)

    for r_idx, (label, r_key) in enumerate(td_rows):
        ty = td_top - (r_idx + 1) * td_row_h + 2.2 * mm
        if r_idx == 0:
            c.setFont(FONT_BOLD, 8)
            c.setFillColor(colors.black)
            c.drawString(left + 2.5 * mm, ty, label)
            c.setFillColor(colors.white)
            for c_i, lbl in enumerate(td_labels):
                c.drawCentredString((td_cols[c_i + 1] + td_cols[c_i + 2]) / 2, ty, lbl)
            c.setFillColor(colors.black)
        elif r_key == "air_pressure":
            c.setFont(FONT_BOLD, 6.8)
            c.drawString(left + 2.5 * mm, ty + 1.2 * mm, "AIR PRESSURE (PSI)")
            c.setFont(FONT_BOLD, 6.2)
            c.drawString(left + 2.5 * mm, ty - 1.3 * mm, "INITIAL/RECOMMENDED")
            row_map = tyre_details.get(r_key) or {}
            c.setFont(FONT_BOLD, 9.8)
            for c_i, k in enumerate(td_keys):
                x0 = td_cols[c_i + 1]
                x1 = td_cols[c_i + 2]
                xm = (x0 + x1) / 2
                c.drawCentredString((x0 + xm) / 2, ty, str(row_map.get(f"{k}_init") or "")[:6])
                c.drawCentredString((xm + x1) / 2, ty, str(row_map.get(f"{k}_rec") or "")[:6])
        else:
            c.setFont(FONT_BOLD, 7.2)
            c.drawString(left + 2.5 * mm, ty, label)
            row_map = tyre_details.get(r_key) or {}
            c.setFont(FONT_BOLD, 10.2)
            for c_i, k in enumerate(td_keys):
                val = str(row_map.get(k) or "")[:14]
                c.drawCentredString((td_cols[c_i + 1] + td_cols[c_i + 2]) / 2, ty, val)

    note_y = td_top - td_h - 3.8 * mm
    c.setFont(FONT_REG, 6.8)
    c.drawString(left, note_y, "** when writing make of tyre, mention (N) by the side in the corresponding boxes if new tyre is fitted")

    # WHEEL BALANCING Table (13mm tall)
    wb_top = note_y - 2 * mm
    wb_h = 13 * mm
    c.setFillColor(maroon)
    c.rect(td_cols[1], wb_top - 5.5 * mm, right - td_cols[1], 5.5 * mm, stroke=0, fill=1)
    c.setFillColor(colors.black)
    c.rect(left, wb_top - wb_h, cw, wb_h, stroke=1, fill=0)
    c.line(td_cols[1], wb_top - 5.5 * mm, right, wb_top - 5.5 * mm)
    for cx in td_cols[1:-1]:
        c.line(cx, wb_top, cx, wb_top - wb_h)

    c.setFont(FONT_BOLD, 8.2)
    c.drawCentredString((left + td_cols[1]) / 2, wb_top - 5.2 * mm, "WHEEL BALANCING")
    c.setFont(FONT_BOLD, 6.8)
    c.drawCentredString((left + td_cols[1]) / 2, wb_top - 10 * mm, "(WEIGHTS USEN IN GRAMS)")

    c.setFillColor(colors.white)
    c.setFont(FONT_BOLD, 8)
    for c_i, lbl in enumerate(td_labels):
        c.drawCentredString((td_cols[c_i + 1] + td_cols[c_i + 2]) / 2, wb_top - 4 * mm, lbl)
    c.setFillColor(colors.black)
    c.setFont(FONT_BOLD, 10.4)
    wb_data = internal.get("wheel_balancing") or {}
    for c_i, k in enumerate(td_keys):
        c.drawCentredString((td_cols[c_i + 1] + td_cols[c_i + 2]) / 2, wb_top - 10.8 * mm, str(wb_data.get(k) or "")[:10])

    # WHEEL ALIGNMENT Table (fills down to footer with roomy 2-line bottom cells)
    wa_title_y = wb_top - wb_h - 4.2 * mm
    c.setFont(FONT_BOLD, 8.2)
    c.drawCentredString(left + cw / 2, wa_title_y, "WHEEL ALIGNMENT")

    wa_top = wa_title_y - 1.8 * mm
    foot_space = 12 * mm
    wa_h = max(46 * mm, wa_top - (margin + foot_space))
    hdr_h = 12 * mm
    row_h = 5.8 * mm
    bot_y = wa_top - (hdr_h + 3 * row_h)

    wa_cols = [left, left + 23 * mm] + [left + 23 * mm + i * ((cw - 23 * mm) / 8) for i in range(1, 9)]
    c.setFillColor(maroon)
    c.rect(wa_cols[1], wa_top - hdr_h, right - wa_cols[1], hdr_h - 4.5 * mm, stroke=0, fill=1)
    c.setFillColor(colors.black)
    c.rect(left, wa_top - wa_h, cw, wa_h, stroke=1, fill=0)

    c.line(wa_cols[1], wa_top - 4.5 * mm, right, wa_top - 4.5 * mm)
    c.line(left, wa_top - hdr_h, right, wa_top - hdr_h)
    for r_i in range(1, 4):
        c.line(left, wa_top - (hdr_h + r_i * row_h), right, wa_top - (hdr_h + r_i * row_h))

    bot_mid_y = (bot_y + (wa_top - wa_h)) / 2
    c.line(left, bot_mid_y, wa_cols[3], bot_mid_y)
    c.line(wa_cols[1], wa_top, wa_cols[1], wa_top - wa_h)
    c.line(wa_cols[5], wa_top, wa_cols[5], bot_y)
    for idx in [2, 3, 4, 6, 7, 8]:
        c.line(wa_cols[idx], wa_top - 4.5 * mm if idx in (3, 7) else wa_top - 8.5 * mm, wa_cols[idx], bot_y)
    c.line(wa_cols[3], bot_y, wa_cols[3], wa_top - wa_h)

    c.setFont(FONT_BOLD, 7.2)
    c.drawCentredString((wa_cols[1] + wa_cols[5]) / 2, wa_top - 3.3 * mm, "FRONT AXLE")
    c.drawCentredString((wa_cols[5] + right) / 2, wa_top - 3.3 * mm, "REAR AXLE")
    c.setFillColor(colors.white)
    c.setFont(FONT_BOLD, 6.5)
    c.drawCentredString((wa_cols[1] + wa_cols[3]) / 2, wa_top - 7.3 * mm, "EXISTING READING")
    c.drawCentredString((wa_cols[3] + wa_cols[5]) / 2, wa_top - 7.3 * mm, "CORRECTED READING")
    c.drawCentredString((wa_cols[5] + wa_cols[7]) / 2, wa_top - 7.3 * mm, "EXISTING READING")
    c.drawCentredString((wa_cols[7] + right) / 2, wa_top - 7.3 * mm, "CORRECTED READING")
    for idx, lbl in enumerate(["LF", "RF", "LF", "RF", "LR", "RR", "LR", "RR"]):
        c.drawCentredString((wa_cols[idx + 1] + wa_cols[idx + 2]) / 2, wa_top - 11.2 * mm, lbl)
    c.setFillColor(colors.black)
    c.setFont(FONT_BOLD, 7.2)
    c.drawString(left + 2.5 * mm, wa_top - 11 * mm, "DETAILS")

    wa_data = internal.get("wheel_alignment") or {}
    wa_keys = ["f_ex_lf", "f_ex_rf", "f_co_lf", "f_co_rf", "r_ex_lr", "r_ex_rr", "r_co_lr", "r_co_rr"]
    for r_i, (lbl, r_k) in enumerate([("CASTER", "caster"), ("CAMBER", "camber"), ("TOE", "toe")]):
        ry = wa_top - (hdr_h + (r_i + 1) * row_h) + 1.8 * mm
        c.setFont(FONT_BOLD, 7.2)
        c.drawString(left + 2.5 * mm, ry, lbl)
        rmap = wa_data.get(r_k) or {}
        c.setFont(FONT_BOLD, 10)
        for c_i, wk in enumerate(wa_keys):
            c.drawCentredString((wa_cols[c_i + 1] + wa_cols[c_i + 2]) / 2, ry, str(rmap.get(wk) or "")[:8])

    c.setFont(FONT_BOLD, 6.2)
    bot_sub_h = bot_y - bot_mid_y
    top_line_1 = bot_y - bot_sub_h * 0.42
    top_line_2 = bot_y - bot_sub_h * 0.80
    bot_line_1 = bot_mid_y - bot_sub_h * 0.42
    bot_line_2 = bot_mid_y - bot_sub_h * 0.80

    c.drawString(left + 2 * mm, top_line_1, "TYRE")
    c.drawString(left + 2 * mm, top_line_2, "FITMENT")
    c.drawString(left + 2 * mm, bot_line_1, "TUBELESS")
    c.drawString(left + 2 * mm, bot_line_2, "REPAIR")
    c.drawString(wa_cols[1] + 2 * mm, top_line_1, "A/C RECOVERY")
    c.drawString(wa_cols[1] + 2 * mm, top_line_2, "& RECHARGE")
    c.drawString(wa_cols[1] + 2 * mm, bot_line_1, "INTROGENISING")
    c.drawString(wa_cols[1] + 2 * mm, bot_line_2, "NEW FILL/TOP UP")
    c.drawString(wa_cols[3] + 2 * mm, bot_y - 4 * mm, "REMARKS")
    remarks = str(internal.get("remarks") or "").strip()
    if len(remarks) <= 26:
        c.setFont(FONT_BOLD, 20)
        c.drawString(wa_cols[3] + 2 * mm, bot_y - 13 * mm, remarks)
    else:
        c.setFont(FONT_BOLD, 17)
        c.drawString(wa_cols[3] + 2 * mm, bot_y - 10.5 * mm, remarks[:34])
        c.drawString(wa_cols[3] + 2 * mm, bot_y - 16.5 * mm, remarks[34:68])

    foot_y = wa_top - wa_h - 4.5 * mm
    c.setFont(FONT_BOLD, 8.2)
    c.drawString(left + 1 * mm, foot_y, "TECHNICIAN NAME:")
    c.setFont(FONT_BOLD, 10.8)
    c.drawString(left + 29 * mm, foot_y, str(internal.get("technician_name") or ""))
    c.setFont(FONT_BOLD, 8.2)
    c.drawRightString(right - 2 * mm, foot_y - 5.5 * mm, "CUSTOMER SIGNATURE")

    c.showPage()
    c.save()
    return buf.getvalue()


def generate_jobcard_excel(data: dict[str, Any], company: str, vehicle: str) -> bytes:
    """Generate a downloadable .xlsx file with JOBCARD summary and Sheet1 import row."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "JOBCARD"

    bold = Font(bold=True, size=11)
    title_font = Font(bold=True, size=14)
    header_fill = PatternFill("solid", fgColor="EFEFEF")
    thin = Side(style="thin", color="333333")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws["A1"] = "LAKSHMI SAHASRA TYRE ZONE - JOB CARD"
    ws["A1"].font = title_font
    ws["A2"] = "MRF TYRES AND SERVICE FRANCHISE | ANAKAPALLI"

    pairs = [
        ("Job Card No.", data.get("j_no", ""), "Date", _fmt_date(str(data.get("date_iso", "")))),
        ("Time In", data.get("time_in", ""), "Time Out", data.get("time_out", "")),
        ("Customer Name", data.get("name", ""), "Contact No.", data.get("mobile", "")),
        ("Address / Area", data.get("address", ""), "Email", data.get("email", "")),
        ("Vehicle Make & Model", data.get("vehicle_make_model", ""), "Regn No.", data.get("regn_no", "")),
        ("Odometer Reading", data.get("odometer_reading", ""), "Avg Kms / Day", data.get("avg_kms_day", "")),
        ("Tyres", data.get("tyres", ""), "Fuel Level", data.get("fuel_level", "")),
    ]

    r = 4
    for l1, v1, l2, v2 in pairs:
        ws.cell(r, 1, l1).font = bold
        ws.cell(r, 1).fill = header_fill
        ws.cell(r, 2, v1)
        ws.cell(r, 3, l2).font = bold
        ws.cell(r, 3).fill = header_fill
        ws.cell(r, 4, v2)
        for c in range(1, 5):
            ws.cell(r, c).border = border
        r += 1

    services = data.get("services") or {}
    selected_services = []
    for lbl, k in [
        ("TYRE FITMENT", "tyre_fitment"),
        ("TUBELESS REPAIR", "tubeless_repair"),
        ("WHEEL BALANCING", "wheel_balancing"),
        ("WHEEL ALIGNMENT", "wheel_alignment"),
        ("NITROGENISING", "nitrogenising"),
        ("A/C RECOVERY & RECHARGE", "ac_recovery_recharge"),
    ]:
        val = services.get(k)
        if val:
            if isinstance(val, int) and not isinstance(val, bool) and val > 1:
                selected_services.append(f"{lbl} ({val})")
            else:
                selected_services.append(lbl)
    r += 1
    ws.cell(r, 1, "Services Selected").font = bold
    ws.cell(r, 1).fill = header_fill
    ws.cell(r, 2, ", ".join(selected_services) or "None")
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)

    checklist = data.get("checklist") or {}
    checked_items = [k.replace("_", " ").upper() for k, val in checklist.items() if val]
    r += 1
    ws.cell(r, 1, "Vehicle Items").font = bold
    ws.cell(r, 1).fill = header_fill
    ws.cell(r, 2, ", ".join(checked_items) or "None")
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)

    internal = data.get("internal") or {}
    r += 1
    ws.cell(r, 1, "Technician Name").font = bold
    ws.cell(r, 2, internal.get("technician_name", ""))
    ws.cell(r, 3, "Remarks").font = bold
    ws.cell(r, 4, internal.get("remarks", ""))

    for col_letter, width in [("A", 22), ("B", 28), ("C", 20), ("D", 28)]:
        ws.column_dimensions[col_letter].width = width

    ws_jan = wb.create_sheet("Sheet1 Row")
    jan_headers = ["Sr. No.", "Date of Visit", "Customer Name", "Mobile Number", "Vehicle Model",
                   "Registration Number", "Vehicle Purchase Date", "Tyre Size", "Current Fitted Brand",
                   "Date of Fitment", "Odometer Reading at Fitment", "Current Odometer Reading",
                   "Kms Covered", "Date of Fitment", "Tyre Size", "Brand Fitted", "No. of Tyres",
                   "J.No", "Make", "Area"]
    ws_jan.append(jan_headers)
    for c in range(1, len(jan_headers) + 1):
        ws_jan.cell(1, c).font = bold
        ws_jan.cell(1, c).fill = header_fill
        ws_jan.cell(1, c).alignment = Alignment(horizontal="center")

    date_iso = str(data.get("date_iso") or "")
    try:
        d = dt.date.fromisoformat(date_iso) if date_iso else dt.date.today()
    except ValueError:
        d = dt.date.today()
    d_dt = dt.datetime(d.year, d.month, d.day)

    def _opt_dt(val: Any) -> Any:
        s = str(val or "").strip()
        if not s:
            return None
        try:
            parsed = dt.date.fromisoformat(s)
            return dt.datetime(parsed.year, parsed.month, parsed.day)
        except ValueError:
            return s

    ws_jan.append([
        None,
        d_dt,
        data.get("name"),
        data.get("mobile"),
        vehicle,
        data.get("regn_no"),
        _opt_dt(data.get("vehicle_purchase_date")),
        data.get("current_tyre_size") or None,
        data.get("current_fitted_brand") or None,
        _opt_dt(data.get("current_fitment_date")),
        data.get("odometer_at_fitment") or None,
        data.get("odometer_reading"),
        None,
        _opt_dt(data.get("new_fitment_date")),
        data.get("new_tyre_size") or None,
        data.get("new_brand_fitted") or None,
        data.get("tyres"),
        data.get("j_no"),
        company,
        data.get("address"),
    ])
    for date_col in (2, 7, 10, 14):
        c_cell = ws_jan.cell(2, date_col)
        if isinstance(c_cell.value, (dt.date, dt.datetime)):
            c_cell.number_format = "dd-mmm-yyyy"

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


_ONES = [
    "", "One", "Two", "Three", "Four", "Five", "Six", "Seven", "Eight", "Nine",
    "Ten", "Eleven", "Twelve", "Thirteen", "Fourteen", "Fifteen", "Sixteen",
    "Seventeen", "Eighteen", "Nineteen",
]
_TENS = ["", "", "Twenty", "Thirty", "Forty", "Fifty", "Sixty", "Seventy", "Eighty", "Ninety"]


def _two_digits_words(n: int) -> str:
    if n < 20:
        return _ONES[n]
    return (_TENS[n // 10] + (" " + _ONES[n % 10] if n % 10 else "")).strip()


def _three_digits_words(n: int) -> str:
    if n < 100:
        return _two_digits_words(n)
    rem = n % 100
    head = f"{_ONES[n // 100]} Hundred"
    return f"{head} {_two_digits_words(rem)}".strip() if rem else head


def number_to_indian_words(amount: float | int) -> str:
    """Convert numeric INR amount into Indian English words with Rupees and exact Paise."""
    total_paise = int(round(abs(float(amount or 0)) * 100))
    rupees = total_paise // 100
    paise = total_paise % 100
    if rupees == 0:
        rupee_words = "Zero"
    else:
        parts = []
        crore = rupees // 10_000_000
        rupees %= 10_000_000
        lakh = rupees // 100_000
        rupees %= 100_000
        thousand = rupees // 1_000
        rest = rupees % 1_000
        if crore:
            parts.append(f"{_three_digits_words(crore)} Crore")
        if lakh:
            parts.append(f"{_two_digits_words(lakh)} Lakh")
        if thousand:
            parts.append(f"{_two_digits_words(thousand)} Thousand")
        if rest:
            parts.append(_three_digits_words(rest))
        rupee_words = " ".join(parts)
    paise_words = "No Paise" if paise == 0 else f"{_two_digits_words(paise)} Paise"
    return f"{rupee_words} Rupees and {paise_words}"


def _group_indian_int(n: int) -> str:
    s = str(abs(n))
    if len(s) <= 3:
        return s
    last3 = s[-3:]
    rest = s[:-3]
    groups = []
    while len(rest) > 2:
        groups.append(rest[-2:])
        rest = rest[:-2]
    if rest:
        groups.append(rest)
    return ",".join(reversed(groups)) + "," + last3


def format_indian_number(value: float | int, decimals: int = 0) -> str:
    val = float(value or 0)
    neg = val < 0
    if decimals > 0:
        scaled = round(abs(val), decimals)
        if scaled == 0:
            neg = False
        fixed = f"{scaled:.{decimals}f}"
        int_part, dec_part = fixed.split(".")
        out = f"{_group_indian_int(int(int_part))}.{dec_part}"
        return f"-{out}" if neg else out
    n = int(round(val))
    out = _group_indian_int(abs(n))
    return f"-{out}" if n < 0 else out


def format_indian_decimal(value: float | int) -> str:
    return format_indian_number(value, decimals=2)


def format_quotation_variant(variant: str, qty: float | int) -> str:
    v = str(variant or "").strip().upper()
    if not v:
        return ""
    plural = float(qty or 0) > 1
    mapping = {
        "TYRE": "(TYRES)" if plural else "(TYRE)",
        "TYRES": "(TYRES)" if plural else "(TYRE)",
        "TYRE+TUBE": "(TYRES+TUBES)" if plural else "(TYRE+TUBE)",
        "TYRES+TUBES": "(TYRES+TUBES)" if plural else "(TYRE+TUBE)",
        "TYRE+TUBE+FLAP": "(TYRES+TUBES+FLAPS)" if plural else "(TYRE+TUBE+FLAP)",
        "TYRES+TUBES+FLAPS": "(TYRES+TUBES+FLAPS)" if plural else "(TYRE+TUBE+FLAP)",
    }
    if v in mapping:
        return mapping[v]
    return f"({v})" if not v.startswith("(") else v


def compute_quotation_totals(data: dict[str, Any]) -> dict[str, Any]:
    """Compute per-item tax breakdown from GST-inclusive unit rates matching Quotation format."""
    default_gst = float(data.get("gst_pct") if data.get("gst_pct") not in (None, "") else 18)

    computed_items: list[dict[str, Any]] = []
    subtotal_amount = 0.0
    sgst_total = 0.0
    cgst_total = 0.0
    total_qty = 0.0
    expected_incl_sum = 0.0

    for raw in data.get("items") or []:
        desc = str(raw.get("description") or "").strip().upper()
        variant = str(raw.get("variant") or "").strip().upper()
        qty_raw = raw.get("qty")
        rate_incl_raw = raw.get("rate_incl_gst")
        item_gst_raw = raw.get("gst_pct")
        try:
            qty = float(qty_raw) if qty_raw not in (None, "") else 0.0
        except (TypeError, ValueError):
            qty = 0.0
        try:
            rate_incl = float(rate_incl_raw) if rate_incl_raw not in (None, "") else 0.0
        except (TypeError, ValueError):
            rate_incl = 0.0
        try:
            item_gst = float(item_gst_raw) if item_gst_raw not in (None, "") else default_gst
        except (TypeError, ValueError):
            item_gst = default_gst

        if not desc and qty == 0 and rate_incl == 0:
            continue

        item_gst_clean = int(item_gst) if float(item_gst).is_integer() else round(item_gst, 2)
        item_half = round(item_gst / 2.0, 2)
        item_half_clean = int(item_half) if float(item_half).is_integer() else item_half
        factor = 1.0 + (item_gst / 100.0)

        qty_val = int(qty) if qty.is_integer() else round(qty, 2)
        rate_excl = round(rate_incl / factor, 2) if factor > 0 else round(rate_incl, 2)
        amount = round(rate_excl * qty, 2)
        sgst = round(amount * (item_half / 100.0), 2)
        cgst = round(amount * (item_half / 100.0), 2)
        line_total = round(amount + sgst + cgst, 2)

        total_qty += qty
        subtotal_amount = round(subtotal_amount + amount, 2)
        sgst_total = round(sgst_total + sgst, 2)
        cgst_total = round(cgst_total + cgst, 2)
        expected_incl_sum += rate_incl * qty

        computed_items.append({
            "description": desc,
            "variant": variant,
            "variant_display": format_quotation_variant(variant, qty),
            "qty": qty_val,
            "gst_pct": item_gst_clean,
            "half_pct": item_half_clean,
            "rate_incl_gst": round(rate_incl, 2),
            "rate_excl_gst": rate_excl,
            "amount": amount,
            "sgst": sgst,
            "cgst": cgst,
            "line_total": line_total,
        })

    distinct_gsts = sorted({it["gst_pct"] for it in computed_items})
    mixed_gst = len(distinct_gsts) > 1
    eff_gst = distinct_gsts[0] if len(distinct_gsts) == 1 else (
        int(default_gst) if float(default_gst).is_integer() else round(default_gst, 2)
    )
    eff_half = round(eff_gst / 2.0, 2)
    eff_half_clean = int(eff_half) if float(eff_half).is_integer() else eff_half

    sum_totals = round(subtotal_amount + sgst_total + cgst_total, 2)
    target_incl_total = round(expected_incl_sum, 2)
    rounded_diff = round(target_incl_total - sum_totals, 2) if computed_items else 0.0
    if abs(rounded_diff) < 0.005:
        rounded_diff = 0.0
    grand_total = round(sum_totals + rounded_diff, 2)
    amount_words = number_to_indian_words(grand_total)

    desc_summary = "; ".join(it["description"] for it in computed_items if it["description"])
    pkg_summary = "; ".join(it["variant_display"].strip("()") for it in computed_items if it["variant_display"])
    incl_summary = "; ".join(f"{it['rate_incl_gst']:.2f}" for it in computed_items) if len(computed_items) > 1 else (computed_items[0]["rate_incl_gst"] if computed_items else 0)
    excl_summary = "; ".join(f"{it['rate_excl_gst']:.2f}" for it in computed_items) if len(computed_items) > 1 else (computed_items[0]["rate_excl_gst"] if computed_items else 0)
    gst_summary = "; ".join(f"{it['gst_pct']}%" for it in computed_items) if mixed_gst else f"{eff_gst}%"
    breakdown = " | ".join(
        f"{it['description']} {it['variant_display']} x{it['qty']} @{it['rate_incl_gst']:.2f} ({it['gst_pct']}% GST)"
        for it in computed_items
    )

    return {
        "gst_pct": eff_gst,
        "half_pct": eff_half_clean,
        "mixed_gst": mixed_gst,
        "gst_summary": gst_summary,
        "items": computed_items,
        "total_qty": int(total_qty) if total_qty.is_integer() else total_qty,
        "subtotal_amount": subtotal_amount,
        "sgst_total": sgst_total,
        "cgst_total": cgst_total,
        "rounded": rounded_diff,
        "grand_total": grand_total,
        "amount_words": amount_words,
        "description_summary": desc_summary,
        "package_summary": pkg_summary,
        "rate_incl_summary": incl_summary,
        "rate_excl_summary": excl_summary,
        "items_breakdown": breakdown,
    }


def _fmt_quot_date(date_iso: str) -> str:
    if not date_iso:
        return dt.date.today().strftime("%d-%m-%Y")
    try:
        return dt.date.fromisoformat(str(date_iso).strip()).strftime("%d-%m-%Y")
    except ValueError:
        return str(date_iso).strip()


def generate_quotation_pdf(data: dict[str, Any], include_stamp: bool = False) -> bytes:
    """Generate A4 Quotation PDF matching the store's Quotation letterhead & typography, optionally stamped."""
    calc = compute_quotation_totals(data)
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=A4)
    w, h = A4  # 210mm x 297mm

    left = 17 * mm
    right = w - 13 * mm
    cw = right - left  # 180mm
    crimson = colors.HexColor("#cc2424")
    grey_rule = colors.HexColor("#7a7a7a")
    serif = FONT_QUOT_SERIF
    serif_bold = FONT_QUOT_SERIF_BOLD

    # Top Letterhead Header matching scanned MRF T&S letterhead:
    # Full-width red + grey double horizontal rule passing behind the MRF T&S logo with small white clearance.
    logo_x = 12 * mm
    logo_w = 18.5 * mm
    logo_h = 28.6 * mm
    logo_top = h - 7.5 * mm
    logo_bot = logo_top - logo_h
    rule_y = logo_top - logo_h * 0.57  # aligns cleanly in gap between "MRF" and "T&S"

    c.setStrokeColor(crimson)
    c.setLineWidth(1.35)
    c.line(0, rule_y, w, rule_y)
    c.setStrokeColor(grey_rule)
    c.setLineWidth(0.55)
    c.line(0, rule_y - 0.75 * mm, w, rule_y - 0.75 * mm)

    # White knock-out behind logo so the double line stops cleanly at ~1.4mm each side
    c.setFillColor(colors.white)
    c.rect(logo_x - 1.4 * mm, logo_bot - 0.5 * mm, logo_w + 2.8 * mm, logo_h + 1.0 * mm, stroke=0, fill=1)

    lh_logo = MRF_LETTERHEAD_LOGO_PATH if MRF_LETTERHEAD_LOGO_PATH.exists() else MRF_LOGO_PATH
    if lh_logo.exists():
        c.drawImage(
            str(lh_logo),
            logo_x,
            logo_bot,
            width=logo_w,
            height=logo_h,
            preserveAspectRatio=True,
            mask="auto",
        )

    c.setFillColor(crimson)
    c.setFont(FONT_LH_TITLE, 19.0)
    c.drawRightString(right, rule_y + 1.8 * mm, "LAKSHMI SAHASRA TYRE ZONE")

    c.setFillColor(colors.black)
    c.setFont(FONT_LH_ADDR, 12.5)
    c.drawRightString(right, rule_y - 5.2 * mm, "MRF TYRES AND SERVICE FRANCHISE")

    c.setFont(FONT_LH_ADDR, 11.7)
    c.drawRightString(
        right,
        rule_y - 9.8 * mm,
        "12-4-102/2,Pudimadaka Road, Near Visakha Dairy Zonal Office, Anakapalli - 531 001",
    )

    # Mixed bold / regular contact line right-aligned cleanly
    contact_parts = [
        (FONT_LH_CONT_BOLD, "GSTIN : 37DOXPK8524R1ZL Mobile : "),
        (FONT_LH_CONT, "92470 26666, "),
        (FONT_LH_CONT_BOLD, "Email : "),
        (FONT_LH_CONT, "mrfakp@gmail.com"),
    ]
    total_cw = sum(c.stringWidth(txt, fnt, 10.9) for fnt, txt in contact_parts)
    cx_pos = right - total_cw
    cy_pos = rule_y - 14.3 * mm
    for fnt, txt in contact_parts:
        c.setFont(fnt, 10.9)
        c.drawString(cx_pos, cy_pos, txt)
        cx_pos += c.stringWidth(txt, fnt, 10.9)

    # QUOTATION title, Quotation No (left) & Date (right)
    y = h - 55 * mm
    c.setFont(FONT_QUOT_COMIC_BOLD, 13.5)
    c.drawCentredString(left + cw / 2.0, y, "QUOTATION")
    y -= 6.5 * mm

    qno_val = str(data.get("quotation_no") or "").strip().upper()
    if qno_val:
        qno_lbl = "Quotation No:  "
        c.setFont(FONT_QUOT_COMIC_BOLD, 10.0)
        c.drawString(left + 2 * mm, y, qno_lbl)
        qno_lbl_w = c.stringWidth(qno_lbl, FONT_QUOT_COMIC_BOLD, 10.0)
        c.setFont(serif, 10.2)
        c.drawString(left + 2 * mm + qno_lbl_w, y, qno_val)

    date_txt = _fmt_quot_date(str(data.get("date_iso") or ""))
    date_val_w = c.stringWidth(date_txt, serif, 10.2)
    lbl_txt = "Date:   "
    lbl_w = c.stringWidth(lbl_txt, FONT_QUOT_COMIC_BOLD, 10.0)
    date_right = right - 2 * mm
    c.setFont(FONT_QUOT_COMIC_BOLD, 10.0)
    c.drawString(date_right - date_val_w - lbl_w, y, lbl_txt)
    c.setFont(serif, 10.2)
    c.drawRightString(date_right, y, date_txt)

    # Centered customer details
    y -= 11 * mm
    center_x = left + cw / 2.0
    name = str(data.get("name") or "").strip().upper()
    vehicle_no = str(data.get("vehicle_no") or "").strip().upper()
    address = str(data.get("address") or data.get("care_of") or "").strip().upper()

    c.setFont(serif, 13.0)
    c.drawCentredString(center_x, y, name)
    y -= 5.6 * mm
    c.setFont(serif, 11.2)
    if vehicle_no:
        c.drawCentredString(center_x, y, vehicle_no)
        y -= 5.3 * mm
    if address:
        c.drawCentredString(center_x, y, address)
        y -= 5.3 * mm
    else:
        y -= 3 * mm

    # Quotation Table (9 columns: No, Description, Qty, Rate, GST%, Amount, SGST, CGST, Total)
    table_top = y - 2 * mm
    col_w = [8 * mm, 54 * mm, 9 * mm, 18 * mm, 11 * mm, 20.5 * mm, 19.5 * mm, 19.5 * mm, 20.5 * mm]
    col_x = [left]
    for w_col in col_w:
        col_x.append(col_x[-1] + w_col)

    if calc.get("mixed_gst"):
        sgst_hdr = "SGST"
        cgst_hdr = "CGST"
    else:
        half_str = f"{calc['half_pct']}%"
        sgst_hdr = f"SGST@{half_str}"
        cgst_hdr = f"CGST@{half_str}"
    headers = ["No", "Description", "Qty", "Rate", "GST%", "Amount", sgst_hdr, cgst_hdr, "Total"]

    hdr_h = 6.2 * mm
    row_a_h = 5.4 * mm
    row_b_h = 5.0 * mm
    slot_h = row_a_h + row_b_h
    rounded_h = 5.6 * mm
    items = calc["items"]
    slots = max(4, len(items))

    # Header row
    c.setStrokeColor(colors.black)
    c.setLineWidth(0.9)
    c.rect(left, table_top - hdr_h, cw, hdr_h, stroke=1, fill=0)
    # Double bottom line under header
    c.setLineWidth(0.6)
    c.line(left, table_top - hdr_h - 0.9 * mm, right, table_top - hdr_h - 0.9 * mm)

    c.setFont(serif, 9.8)
    for i, htxt in enumerate(headers):
        cx = (col_x[i] + col_x[i + 1]) / 2.0
        c.drawCentredString(cx, table_top - 4.4 * mm, htxt)
        if i in (6, 7):
            tw = c.stringWidth(htxt, serif, 9.8)
            c.line(cx - tw / 2.0, table_top - 4.9 * mm, cx + tw / 2.0, table_top - 4.9 * mm)

    # Item slots + Rounded row
    body_top = table_top - hdr_h - 0.9 * mm
    cur_y = body_top
    for idx in range(slots):
        item = items[idx] if idx < len(items) else None
        # Row A (main)
        c.setLineWidth(0.45)
        c.line(left, cur_y - row_a_h, right, cur_y - row_a_h)
        # Row B (sub-description / spacer)
        c.setLineWidth(0.75)
        c.line(left, cur_y - slot_h, right, cur_y - slot_h)

        c.setFont(serif, 9.5)
        slot_no = str(idx + 1) if (item is not None or idx < 3) else ""
        if slot_no:
            c.drawCentredString((col_x[0] + col_x[1]) / 2.0, cur_y - 4.0 * mm, slot_no)
        if item is not None:
            c.drawString(col_x[1] + 1.6 * mm, cur_y - 4.0 * mm, item["description"][:36])
            sub_txt = item["variant_display"]
            if sub_txt:
                c.drawCentredString((col_x[1] + col_x[2]) / 2.0, cur_y - row_a_h - 3.7 * mm, sub_txt)
            c.drawCentredString((col_x[2] + col_x[3]) / 2.0, cur_y - 4.0 * mm, str(item["qty"]))
            c.drawRightString(col_x[4] - 1.2 * mm, cur_y - 4.0 * mm, format_indian_decimal(item["rate_excl_gst"]))
            c.drawCentredString((col_x[4] + col_x[5]) / 2.0, cur_y - 4.0 * mm, f"{item['gst_pct']}%")
            c.drawRightString(col_x[6] - 1.2 * mm, cur_y - 4.0 * mm, format_indian_decimal(item["amount"]))
            c.drawRightString(col_x[7] - 1.2 * mm, cur_y - 4.0 * mm, format_indian_decimal(item["sgst"]))
            c.drawRightString(col_x[8] - 1.2 * mm, cur_y - 4.0 * mm, format_indian_decimal(item["cgst"]))
            c.drawRightString(col_x[9] - 1.2 * mm, cur_y - 4.0 * mm, format_indian_decimal(item["line_total"]))
        cur_y -= slot_h

    # Rounded row
    c.setLineWidth(0.85)
    c.line(left, cur_y - rounded_h, right, cur_y - rounded_h)
    c.setFont(serif, 9.8)
    c.drawCentredString((col_x[1] + col_x[2]) / 2.0, cur_y - 4.1 * mm, "Rounded")
    if calc["rounded"] != 0:
        c.drawRightString(col_x[9] - 1.2 * mm, cur_y - 4.1 * mm, format_indian_decimal(calc["rounded"]))
    cur_y -= rounded_h

    # Vertical grid lines across header + body
    c.setLineWidth(0.75)
    for cx in col_x:
        c.line(cx, table_top, cx, cur_y)

    # Bottom Total row (only Total label & boxed Grand Total on right)
    tot_h = 6.2 * mm
    c.setLineWidth(1.1)
    c.rect(col_x[8], cur_y - tot_h, col_w[8], tot_h, stroke=1, fill=0)
    c.setFont(serif, 10.2)
    c.drawCentredString((col_x[6] + col_x[8]) / 2.0, cur_y - 4.4 * mm, "Total")
    c.setFont(serif_bold, 10.2)
    c.drawRightString(col_x[9] - 1.4 * mm, cur_y - 4.4 * mm, format_indian_decimal(calc["grand_total"]))
    cur_y -= tot_h

    # In words
    cur_y -= 6.5 * mm
    c.setFont(serif, 10.5)
    c.drawString(left + 5 * mm, cur_y, "In words")
    c.drawString(left + 28 * mm, cur_y, calc["amount_words"])

    # Terms & Conditions
    cur_y -= 11 * mm
    c.setFont(serif_bold, 10.8)
    c.drawString(left + 2 * mm, cur_y, "Terms & Conditions")
    terms = data.get("terms") or [
        "Delivery against Payment only at Anakapalli",
        "Validity for 7 days only",
        "",
    ]
    c.setFont(serif, 10.5)
    for idx in range(3):
        t_text = str(terms[idx] if idx < len(terms) else "").strip()
        cur_y -= 5.2 * mm
        c.drawString(left + 2 * mm, cur_y, str(idx + 1))
        if t_text:
            c.drawString(left + 9 * mm, cur_y, t_text)

    # Bottom Bank Details (Left) & Signatory + Optional Stamp (Right)
    bank_y = cur_y - 18 * mm
    c.setFont(FONT_QUOT_COMIC_BOLD, 10.2)
    for line in (
        "LAKSHMI SAHASRA TYRE ZONE",
        "STATE BANK OF INDIA",
        "A/C NO . 35583365208",
        "IFSC-SBIN0000805",
    ):
        c.drawString(left + 8 * mm, bank_y, line)
        bank_y -= 5.3 * mm

    sig_top = cur_y - 34 * mm
    c.setFont(serif, 10.5)
    c.drawRightString(right - 2 * mm, sig_top, "For LAKSHMI SAHASRA TYRE ZONE")
    c.drawCentredString(right - 26 * mm, sig_top - 12.5 * mm, "MANAGER / PROPRIETOR")

    if include_stamp and MANAGER_STAMP_PATH.exists():
        c.drawImage(
            str(MANAGER_STAMP_PATH),
            right - 56 * mm,
            sig_top - 33.8 * mm,
            width=56 * mm,
            height=35 * mm,
            preserveAspectRatio=True,
            mask="auto",
        )

    c.showPage()
    c.save()
    return buf.getvalue()
