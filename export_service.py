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
CAR_DIAGRAM_PATH = ASSETS_DIR / "car_diagram.png"

FONTS_DIR = Path(r"C:\Windows\Fonts")
FONT_REG = "Helvetica"
FONT_BOLD = "Helvetica-Bold"
FONT_COND_BOLD = "Helvetica-Bold"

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
