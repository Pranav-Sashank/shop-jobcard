"""Two-sheet PCR customer history and job card updates."""

from __future__ import annotations

import datetime as dt
import os
import re
import shutil
import threading
from copy import copy
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any
import openpyxl

MONTH_NAMES = [
    "",
    "JAN",
    "FEB",
    "MAR",
    "APR",
    "MAY",
    "JUN",
    "JUL",
    "AUG",
    "SEP",
    "OCT",
    "NOV",
    "DEC",
]

PRIMARY = "Sheet1"
MATCHED = "JAN-15 Visits (Matched)"


DEFAULT_COMPANIES = (
    "MARUTI SUZUKI",
    "MARUTI",
    "HYUNDAI",
    "TATA",
    "MAHINDRA",
    "HONDA",
    "TOYOTA",
    "KIA",
    "FORD",
    "VOLKSWAGEN",
    "SKODA",
    "RENAULT",
    "NISSAN",
    "MG",
    "JEEP",
    "CHEVROLET",
    "FIAT",
    "BMW",
    "AUDI",
    "MERCEDES",
)


def normalize_phone(value: Any) -> str:
    """Normalize phone input to digits (last 10 digits if >=10)."""
    if value is None:
        return ""
    digits = re.sub(r"\D", "", str(value))
    if len(digits) >= 10:
        return digits[-10:]
    return digits


def _clean_str(value: Any) -> str:
    if value is None:
        return ""
    s = str(value).strip()
    return s


def _parse_int_or_str(val: Any) -> str:
    if val is None:
        return ""
    if isinstance(val, bool):
        return ""
    if isinstance(val, int):
        return str(val)
    if isinstance(val, float):
        if val.is_integer():
            return str(int(val))
        return str(val)
    return str(val).strip()


def _parse_num_or_none(val: Any) -> float | int | None:
    if val is None or isinstance(val, bool) or val == "":
        return None
    try:
        num = float(val)
        return int(num) if num.is_integer() else num
    except (TypeError, ValueError):
        return None


def _parse_num_or_str(raw: Any) -> Any:
    text = _clean_str(raw)
    if not text:
        return ""
    num = _parse_num_or_none(text)
    return num if num is not None else text.upper()


def _format_sheet_date(val: Any) -> str:
    if isinstance(val, dt.datetime):
        return val.date().isoformat()
    if isinstance(val, dt.date):
        return val.isoformat()
    text = _clean_str(val)
    if not text:
        return ""
    parsed = _parse_date_or_str(text)
    if isinstance(parsed, dt.datetime):
        return parsed.date().isoformat()
    if isinstance(parsed, dt.date):
        return parsed.isoformat()
    return text


DATE_EXCEL_FORMAT = "dd-mmm-yyyy"


def _parse_date_or_str(raw: Any) -> Any:
    if isinstance(raw, dt.datetime):
        return raw.replace(hour=0, minute=0, second=0, microsecond=0)
    if isinstance(raw, dt.date):
        return dt.datetime(raw.year, raw.month, raw.day)
    text = _clean_str(raw)
    if not text:
        return ""
    # Fast path for ISO YYYY-MM-DD (used across Apps Script payloads & forms)
    if len(text) == 10 and text[4] == "-" and text[7] == "-":
        try:
            d = dt.date.fromisoformat(text)
            return dt.datetime(d.year, d.month, d.day)
        except ValueError:
            pass
    for fmt in ("%d-%b-%Y", "%d-%B-%Y", "%d-%m-%Y", "%d/%m/%Y"):
        try:
            return dt.datetime.strptime(text, fmt)
        except ValueError:
            pass
    return text.upper()


@dataclass
class VisitRecord:
    row_num: int
    day: int | None
    month: str
    month_num: int
    year: int | None
    company: str
    vehicle: str
    regn_no: str
    name: str
    mobile: str
    area: str
    j_no: str
    kms: float | int | None
    tyres: str
    sheet: str
    matched_row: int | None = None
    sr_no: str = ""
    vehicle_purchase_date: str = ""
    current_tyre_size: str = ""
    current_fitted_brand: str = ""
    current_fitment_date: str = ""
    odometer_at_fitment: float | int | None = None
    kms_covered: float | int | None = None
    new_fitment_date: str = ""
    new_tyre_size: str = ""
    new_brand_fitted: str = ""

    @property
    def date_display(self) -> str:
        if self.day and self.month and self.year:
            return f"{self.day:02d}-{self.month.title()}-{self.year}"
        parts = []
        if self.day:
            parts.append(f"{self.day:02d}")
        if self.month:
            parts.append(self.month.title())
        if self.year:
            parts.append(str(self.year))
        return "-".join(parts)

    @property
    def date_iso(self) -> str:
        if self.year and self.month_num and self.day:
            try:
                return dt.date(self.year, self.month_num, self.day).isoformat()
            except ValueError:
                pass
        return ""

    @property
    def vehicle_full(self) -> str:
        return " ".join(p for p in (self.company, self.vehicle) if p).strip()

    def to_dict(self) -> dict[str, Any]:
        return {
            "row_num": self.row_num, "sheet": self.sheet,
            "sr_no": self.sr_no,
            "day": self.day,
            "month": self.month,
            "year": self.year,
            "date_display": self.date_display,
            "date_iso": self.date_iso,
            "company": self.company,
            "vehicle": self.vehicle,
            "vehicle_full": self.vehicle_full,
            "regn_no": self.regn_no,
            "vehicle_purchase_date": self.vehicle_purchase_date,
            "current_tyre_size": self.current_tyre_size,
            "current_fitted_brand": self.current_fitted_brand,
            "current_fitment_date": self.current_fitment_date,
            "odometer_at_fitment": self.odometer_at_fitment,
            "name": self.name,
            "mobile": self.mobile,
            "area": self.area,
            "j_no": self.j_no,
            "kms": self.kms,
            "kms_covered": self.kms_covered,
            "new_fitment_date": self.new_fitment_date,
            "new_tyre_size": self.new_tyre_size,
            "new_brand_fitted": self.new_brand_fitted,
            "tyres": self.tyres,
        }


@dataclass
class ExcelCache:
    mtime: float = 0.0
    visits: list[VisitRecord] = field(default_factory=list)
    by_phone: dict[str, list[VisitRecord]] = field(default_factory=dict)
    by_regn: dict[str, list[VisitRecord]] = field(default_factory=dict)
    by_j_no: dict[str, list[VisitRecord]] = field(default_factory=dict)
    by_date: dict[str, list[VisitRecord]] = field(default_factory=dict)
    extra_by_phone: dict[str, list[VisitRecord]] = field(default_factory=dict)
    last_filled_row: int = 1
    last_j_no: str = ""
    known_companies: list[str] = field(default_factory=list)


class BaseSheetService:
    """Shared indexing, lookup, and make/model splitting across Excel and Google Sheets."""

    def __init__(self) -> None:
        self._lock = threading.RLock()
        self._cache: ExcelCache | None = None

    def _source_label(self) -> str:
        return ""

    def _ensure_loaded(self, force: bool = False) -> ExcelCache:
        raise NotImplementedError

    @staticmethod
    def _coerce_visit_date(val: Any) -> dt.date | None:
        if isinstance(val, dt.datetime):
            return val.date()
        if isinstance(val, dt.date):
            return val
        parsed = _parse_date_or_str(val)
        if isinstance(parsed, dt.datetime):
            return parsed.date()
        if isinstance(parsed, dt.date):
            return parsed
        return None

    def _build_cache(
        self,
        sheets_data: list[tuple[str, int, tuple[int, ...], Any]],
        mtime: float = 0.0,
    ) -> ExcelCache:
        cache = ExcelCache(mtime=mtime)
        primary: dict[tuple[str, str, str], VisitRecord] = {}
        for sheet, start, columns, rows_iter in sheets_data:
            rows = iter(rows_iter)
            header = next(rows, None)
            if not header or len(header) <= max(columns):
                raise ValueError(f"Unexpected columns in {sheet}")
            if header[columns[6]] != "J.No" or header[columns[4]] != "Registration Number":
                raise ValueError(f"Unexpected columns in {sheet}")
            for idx, row in enumerate(rows, start):
                if sheet == PRIMARY:
                    cache.last_filled_row = idx
                padded = list(row) + [""] * max(0, 20 - len(row))
                date, name, phone, model, reg, kms, job, make, area = (padded[i] for i in columns)
                if not any((name, phone, reg, job, date)):
                    continue
                coerced_date = self._coerce_visit_date(date)
                kms_val = _parse_num_or_none(kms)
                month = coerced_date.month if coerced_date else 0
                if sheet == PRIMARY:
                    sr_no = _parse_int_or_str(padded[0])
                    veh_purchase = _format_sheet_date(padded[6])
                    cur_size = _clean_str(padded[7]).upper()
                    cur_brand = _clean_str(padded[8]).upper()
                    cur_fit_date = _format_sheet_date(padded[9])
                    odo_fit = _parse_num_or_none(padded[10])
                    kms_cov = _parse_num_or_none(padded[12])
                    if kms_cov is None and kms_val is not None and odo_fit is not None:
                        diff = kms_val - odo_fit
                        kms_cov = int(diff) if isinstance(diff, float) and diff.is_integer() else diff
                    new_fit_date = _format_sheet_date(padded[13])
                    new_size = _clean_str(padded[14]).upper()
                    new_brand = _clean_str(padded[15]).upper()
                    tyres_str = _parse_int_or_str(padded[16])
                else:
                    sr_no = ""
                    veh_purchase = cur_size = cur_brand = cur_fit_date = ""
                    odo_fit = kms_cov = None
                    new_fit_date = new_size = new_brand = tyres_str = ""
                rec = VisitRecord(
                    idx, coerced_date.day if coerced_date else None, MONTH_NAMES[month],
                    month, coerced_date.year if coerced_date else None, _clean_str(make).upper(),
                    _clean_str(model).upper(), _clean_str(reg).upper(), _clean_str(name),
                    normalize_phone(_parse_int_or_str(phone)), _clean_str(area),
                    _parse_int_or_str(job), kms_val, tyres_str, sheet,
                    sr_no=sr_no,
                    vehicle_purchase_date=veh_purchase,
                    current_tyre_size=cur_size,
                    current_fitted_brand=cur_brand,
                    current_fitment_date=cur_fit_date,
                    odometer_at_fitment=odo_fit,
                    kms_covered=kms_cov,
                    new_fitment_date=new_fit_date,
                    new_tyre_size=new_size,
                    new_brand_fitted=new_brand,
                )
                key = (re.sub(r"[^A-Z0-9]", "", rec.regn_no), rec.date_iso, rec.j_no)
                if all(key):
                    if sheet == PRIMARY:
                        primary[key] = rec
                    elif key in primary:
                        base = primary[key]
                        base.matched_row = idx
                        for field_name in ("company", "vehicle", "name", "mobile", "area", "kms"):
                            if getattr(base, field_name) in ("", None):
                                setattr(base, field_name, getattr(rec, field_name))
                        if rec.mobile and rec.mobile != base.mobile:
                            cache.extra_by_phone.setdefault(rec.mobile, []).append(base)
                        continue
                cache.visits.append(rec)

        self._rebuild_cache_indexes(cache)
        return cache

    @staticmethod
    def _rebuild_cache_indexes(
        cache: ExcelCache,
        exact_last_row: bool = False,
    ) -> None:
        companies: set[str] = set()
        by_phone: dict[str, list[VisitRecord]] = {}
        for k, recs in cache.extra_by_phone.items():
            if len(k) >= 7:
                by_phone[k] = list(recs)
        by_regn: dict[str, list[VisitRecord]] = {}
        by_j_no: dict[str, list[VisitRecord]] = {}
        by_date: dict[str, list[VisitRecord]] = {}
        last_filled_row = 2
        last_j_no = ""

        cache.visits.sort(key=lambda v: (v.date_iso, v.sheet == PRIMARY, v.row_num))
        for rec in cache.visits:
            if rec.sheet == PRIMARY and rec.row_num > last_filled_row:
                last_filled_row = rec.row_num
            if rec.company:
                companies.add(rec.company)
            if len(rec.mobile) >= 7:
                by_phone.setdefault(rec.mobile, []).append(rec)
            reg_key = re.sub(r"[^A-Z0-9]", "", rec.regn_no.upper())
            if reg_key:
                by_regn.setdefault(reg_key, []).append(rec)
            if rec.j_no:
                by_j_no.setdefault(rec.j_no, []).append(rec)
                if re.fullmatch(r"(?:[0-9]+-)?[0-9]+", rec.j_no):
                    last_j_no = rec.j_no
            if rec.date_iso:
                by_date.setdefault(rec.date_iso, []).append(rec)

        prefix, sep, _ = last_j_no.rpartition("-")
        series = prefix + sep
        numbers = [
            int(k[len(series):])
            for k in by_j_no
            if k.startswith(series) and k[len(series):].isascii() and k[len(series):].isdigit()
        ]
        if numbers:
            last_j_no = series + str(max(numbers))

        for records in by_phone.values():
            records.sort(key=lambda v: (v.date_iso, v.row_num), reverse=True)
        for records in by_regn.values():
            records.sort(key=lambda v: (v.date_iso, v.row_num), reverse=True)

        cache.by_phone = by_phone
        cache.by_regn = by_regn
        cache.by_j_no = by_j_no
        cache.by_date = by_date
        if exact_last_row:
            cache.last_filled_row = last_filled_row
        elif last_filled_row > cache.last_filled_row:
            cache.last_filled_row = last_filled_row
        cache.last_j_no = last_j_no
        cache.known_companies = sorted(companies, key=len, reverse=True)

    def get_status(self, force: bool = False) -> dict[str, Any]:
        cache = self._ensure_loaded(force=force)
        prefix, sep, number = cache.last_j_no.rpartition("-")
        next_number = int(number or 0) + 1
        while f"{prefix}{sep}{next_number}" in cache.by_j_no:
            next_number += 1
        return dict(
            excel_path=self._source_label(),
            total_visits=len(cache.visits),
            unique_phones=len(cache.by_phone),
            last_filled_row=cache.last_filled_row,
            last_j_no=cache.last_j_no,
            suggested_next_j_no=f"{prefix}{sep}{next_number}",
        )

    @staticmethod
    def _summarize_vehicles(visits: list[VisitRecord]) -> list[dict[str, Any]]:
        vehicles_map: dict[tuple[str, str], dict[str, Any]] = {}
        for v in visits:
            key = (v.regn_no, v.vehicle_full)
            if key not in vehicles_map:
                vehicles_map[key] = {
                    "regn_no": v.regn_no,
                    "company": v.company,
                    "vehicle": v.vehicle,
                    "vehicle_full": v.vehicle_full,
                    "name": v.name,
                    "area": v.area,
                    "mobile": v.mobile,
                    "last_kms": v.kms,
                    "last_date_display": v.date_display,
                    "last_date_iso": v.date_iso,
                    "last_j_no": v.j_no,
                    "visit_count": 0,
                }
            vehicles_map[key]["visit_count"] += 1
        return list(vehicles_map.values())

    def lookup_phone(self, phone: str) -> dict[str, Any]:
        cache = self._ensure_loaded()
        norm = normalize_phone(phone)
        if not norm:
            return {"phone": "", "visits": [], "vehicles": []}

        visits = cache.by_phone.get(norm, [])
        return {
            "phone": norm,
            "visits": [v.to_dict() for v in visits],
            "vehicles": self._summarize_vehicles(visits),
        }

    def lookup_query(self, query: str) -> dict[str, Any]:
        """Lookup visits by phone number OR vehicle registration number."""
        cache = self._ensure_loaded()
        raw = _clean_str(query)
        if not raw:
            return {"query": "", "mode": "phone", "phone": "", "regn_no": "", "visits": [], "vehicles": []}

        has_letters = any(c.isalpha() for c in raw)
        digits = re.sub(r"\D", "", raw)
        clean_reg = re.sub(r"[^A-Z0-9]", "", raw.upper())

        if not has_letters and len(digits) >= 7:
            norm = normalize_phone(digits)
            visits = cache.by_phone.get(norm, [])
            return {
                "query": norm,
                "mode": "phone",
                "phone": norm,
                "regn_no": "",
                "visits": [v.to_dict() for v in visits],
                "vehicles": self._summarize_vehicles(visits),
            }

        # Vehicle registration number lookup (exact first, then suffix/substring for >=4 chars)
        visits: list[VisitRecord] = list(cache.by_regn.get(clean_reg, []))
        if not visits and len(clean_reg) >= 4:
            suffix_hits: list[VisitRecord] = []
            partial_hits: list[VisitRecord] = []
            for reg_key, recs in cache.by_regn.items():
                if reg_key.endswith(clean_reg):
                    suffix_hits.extend(recs)
                elif clean_reg in reg_key:
                    partial_hits.extend(recs)
            visits = suffix_hits or partial_hits
            visits.sort(key=lambda v: (v.date_iso, v.row_num), reverse=True)
            visits = visits[:100]

        found_phone = next((v.mobile for v in visits if v.mobile), "")
        return {
            "query": clean_reg,
            "mode": "regn",
            "phone": found_phone,
            "regn_no": clean_reg,
            "visits": [v.to_dict() for v in visits],
            "vehicles": self._summarize_vehicles(visits),
        }

    def lookup_j_no(self, j_no: str) -> dict[str, Any] | None:
        cache = self._ensure_loaded()
        key = str(j_no).strip()
        if not key:
            return None
        matches = cache.by_j_no.get(key)
        if not matches:
            return None
        return matches[-1].to_dict()

    def lookup_date(self, date_iso: str) -> list[dict[str, Any]]:
        key = str(date_iso or "").strip()
        if not key:
            return []
        cache = self._ensure_loaded()
        return [v.to_dict() for v in cache.by_date.get(key, [])]

    def lookup_recent(self, limit: int = 100) -> list[dict[str, Any]]:
        cache = self._ensure_loaded()
        primary_rows = [v for v in cache.visits if v.sheet == PRIMARY]
        primary_rows.sort(key=lambda v: (v.date_iso or "", v.row_num), reverse=True)
        return [v.to_dict() for v in primary_rows[:limit]]

    def _get_known_companies(self) -> list[str]:
        if self._cache is not None:
            return self._cache.known_companies
        try:
            return self._ensure_loaded().known_companies
        except (FileNotFoundError, OSError, ValueError):
            return list(DEFAULT_COMPANIES)

    def split_make_and_model(
        self, make_model: str, explicit_company: str = "", explicit_vehicle: str = ""
    ) -> tuple[str, str]:
        if explicit_company.strip() or explicit_vehicle.strip():
            return explicit_company.strip().upper(), explicit_vehicle.strip().upper()
        text = " ".join(make_model.strip().upper().split())
        if not text:
            return "", ""
        for comp in self._get_known_companies():
            if text == comp:
                return comp, ""
            if text.startswith(comp + " "):
                return comp, text[len(comp) + 1:].strip()
        parts = text.split(" ", 1)
        if len(parts) == 1:
            return parts[0], ""
        return parts[0], parts[1]


class ExcelService(BaseSheetService):
    def __init__(self, excel_path: Path, backup_dir: Path | None = None) -> None:
        super().__init__()
        self.excel_path = Path(excel_path)
        self.backup_dir = Path(backup_dir) if backup_dir else self.excel_path.parent / "backups"

    def _source_label(self) -> str:
        return str(self.excel_path)

    def set_path(self, new_path: Path) -> None:
        with self._lock:
            self.excel_path = Path(new_path)
            self._cache = None

    def _ensure_loaded(self, force: bool = False) -> ExcelCache:
        with self._lock:
            if not self.excel_path.exists():
                raise FileNotFoundError(f"Excel workbook not found: {self.excel_path}")
            mtime = self.excel_path.stat().st_mtime
            if not force and self._cache is not None and self._cache.mtime == mtime:
                return self._cache

            wb = openpyxl.load_workbook(self.excel_path, read_only=True, data_only=True)
            try:
                sheets_data = [
                    (PRIMARY, 3, (1, 2, 3, 4, 5, 11, 17, 18, 19), wb[PRIMARY].iter_rows(min_row=2, values_only=True)),
                    (MATCHED, 2, (6, 1, 2, 4, 0, 8, 7, 3, 5), wb[MATCHED].iter_rows(min_row=1, values_only=True)),
                ]
                cache = self._build_cache(sheets_data, mtime=mtime)
                self._cache = cache
                return cache
            finally:
                wb.close()

    def _make_backup(self) -> Path:
        self.backup_dir.mkdir(parents=True, exist_ok=True)
        stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_path = self.backup_dir / f"{self.excel_path.stem}_{stamp}{self.excel_path.suffix}"
        shutil.copy2(self.excel_path, backup_path)
        backups = sorted(self.backup_dir.glob(f"{self.excel_path.stem}_*{self.excel_path.suffix}"))
        for old in backups[:-20]:
            try:
                old.unlink()
            except OSError:
                pass
        return backup_path

    def upsert_visit(self, payload: dict[str, Any]) -> dict[str, Any]:
        with self._lock:
            cache = self._ensure_loaded()

            j_no = _parse_int_or_str(payload.get("j_no"))
            if not j_no:
                raise ValueError("Job Card No. (J.NO) is required to update Excel")

            parsed_visit_date = _parse_date_or_str(payload.get("date_iso"))
            if isinstance(parsed_visit_date, dt.datetime):
                date = parsed_visit_date
            else:
                today = dt.date.today()
                date = dt.datetime(today.year, today.month, today.day)
            date_iso_str = date.date().isoformat()
            company, vehicle = self.split_make_and_model(
                _clean_str(payload.get("vehicle_make_model")),
                _clean_str(payload.get("company")),
                _clean_str(payload.get("vehicle")),
            )
            regn_no = _clean_str(payload.get("regn_no")).upper()
            name = _clean_str(payload.get("name")).upper()
            mobile_norm = normalize_phone(payload.get("mobile"))
            mobile_val: Any = int(mobile_norm) if mobile_norm.isdigit() and len(mobile_norm) == 10 else _clean_str(payload.get("mobile"))
            area = _clean_str(payload.get("area")).upper()

            kms_val = _parse_num_or_str(payload.get("kms"))
            tyres_val = _parse_num_or_str(payload.get("tyres"))
            veh_purchase_val = _parse_date_or_str(payload.get("vehicle_purchase_date"))
            cur_size_val = _clean_str(payload.get("current_tyre_size")).upper()
            cur_brand_val = _clean_str(payload.get("current_fitted_brand")).upper()
            cur_fit_date_val = _parse_date_or_str(payload.get("current_fitment_date"))
            odo_fit_val = _parse_num_or_str(payload.get("odometer_at_fitment"))
            new_fit_date_val = _parse_date_or_str(payload.get("new_fitment_date"))
            new_size_val = _clean_str(payload.get("new_tyre_size")).upper()
            new_brand_val = _clean_str(payload.get("new_brand_fitted")).upper()

            j_no_val: Any = int(j_no) if j_no.isdigit() else j_no

            matches = [v for v in cache.by_j_no.get(j_no, []) if v.date_iso == date_iso_str]
            if len(matches) > 1:
                matches = [v for v in matches if v.regn_no == regn_no]
                if len(matches) != 1:
                    raise ValueError("Ambiguous job number and date")
            old = matches[0] if matches else None
            if old and old.regn_no and regn_no and old.regn_no != regn_no:
                raise ValueError("Job number already belongs to another vehicle on this date")

            explicit_row = payload.get("excel_row")
            target_row: int
            if old and old.sheet == PRIMARY:
                target_row = old.row_num
            elif explicit_row and isinstance(explicit_row, int) and 3 <= explicit_row <= cache.last_filled_row:
                row_matches = [
                    v for v in cache.visits
                    if v.sheet == PRIMARY and v.row_num == explicit_row
                    and (not v.j_no or v.j_no == j_no)
                    and (not v.regn_no or not regn_no or v.regn_no == regn_no)
                ]
                if row_matches:
                    old = row_matches[0]
                    target_row = explicit_row
                else:
                    target_row = cache.last_filled_row + 1
            else:
                target_row = cache.last_filled_row + 1

            tmp = self.excel_path.with_suffix(".tmp.xlsx")
            wb = openpyxl.load_workbook(self.excel_path)
            try:
                ws = wb[PRIMARY]
                def write(sheet, index, fields):
                    for col, value in fields.items():
                        if value is None or value == "":
                            continue
                        cell = sheet.cell(index, col)
                        cell.value = value
                        if isinstance(value, (dt.date, dt.datetime)):
                            cell.number_format = DATE_EXCEL_FORMAT
                        elif isinstance(value, str):
                            cell.data_type = "s"
                if target_row > cache.last_filled_row:
                    for col in range(1, 21):
                        ws.cell(target_row, col)._style = copy(ws.cell(target_row-1, col)._style)
                    ws.cell(target_row, 1).value = target_row - 2
                kms_cov_val = _parse_num_or_str(payload.get("kms_covered"))
                if kms_cov_val != "" and (
                    odo_fit_val == ""
                    or (
                        isinstance(kms_val, (int, float))
                        and isinstance(odo_fit_val, (int, float))
                        and isinstance(kms_cov_val, (int, float))
                        and kms_cov_val != (kms_val - odo_fit_val)
                    )
                ):
                    ws.cell(target_row, 13).value = kms_cov_val
                else:
                    ws.cell(target_row, 13).value = f'=IF(AND(ISNUMBER(L{target_row}),ISNUMBER(K{target_row})),L{target_row}-K{target_row},"")'
                write(ws, target_row, {
                    2: date,
                    3: name,
                    4: mobile_val,
                    5: vehicle,
                    6: regn_no,
                    7: veh_purchase_val,
                    8: cur_size_val,
                    9: cur_brand_val,
                    10: cur_fit_date_val,
                    11: odo_fit_val,
                    12: kms_val,
                    14: new_fit_date_val,
                    15: new_size_val,
                    16: new_brand_val,
                    17: tyres_val,
                    18: j_no_val,
                    19: company,
                    20: area,
                })
                matched = (old.row_num if old.sheet == MATCHED else old.matched_row) if old else None
                if matched:
                    write(wb[MATCHED], matched, dict(enumerate(
                        [regn_no,name,mobile_val,company,vehicle,area,date,j_no_val,kms_val],1)))
                wb.save(tmp)
                if self.excel_path.stat().st_mtime != cache.mtime:
                    raise RuntimeError("Workbook changed during save. Please retry.")
                self._make_backup()
                os.replace(tmp, self.excel_path)
                self._cache = None
            finally:
                wb.close()
                tmp.unlink(missing_ok=True)
            return dict(ok=True, action="updated_existing" if old else "appended",
                        row_num=target_row, j_no=j_no, excel_path=str(self.excel_path))

    def _save_workbook_atomic(self, wb: openpyxl.Workbook, expected_mtime: float) -> None:
        tmp = self.excel_path.with_suffix(".tmp.xlsx")
        try:
            wb.save(tmp)
            if self.excel_path.stat().st_mtime != expected_mtime:
                raise RuntimeError("Workbook changed during save. Please retry.")
            self._make_backup()
            os.replace(tmp, self.excel_path)
            self._cache = None
        finally:
            tmp.unlink(missing_ok=True)

    def delete_visit(
        self,
        row_num: int,
        regn_no: str = "",
        j_no: str = "",
        date_iso: str = "",
        sheet: str = PRIMARY,
    ) -> dict[str, Any]:
        with self._lock:
            cache = self._ensure_loaded()
            target_sheet = sheet or PRIMARY
            matches = [
                v for v in cache.visits
                if v.sheet == target_sheet and v.row_num == row_num
            ]
            if not matches:
                raise ValueError(f"Row {row_num} not found in {target_sheet}")
            old = matches[0]
            if regn_no and old.regn_no and old.regn_no != regn_no.strip().upper():
                raise ValueError("Excel row mismatch (registration number changed). Please refresh.")
            if j_no and old.j_no and old.j_no != str(j_no).strip():
                raise ValueError("Excel row mismatch (J.No changed). Please refresh.")
            if date_iso and old.date_iso and old.date_iso != date_iso.strip():
                raise ValueError("Excel row mismatch (date changed). Please refresh.")

            wb = openpyxl.load_workbook(self.excel_path)
            try:
                ws = wb[target_sheet]
                ws.delete_rows(row_num, 1)
                if target_sheet == PRIMARY:
                    for r in range(row_num, ws.max_row + 1):
                        if any(ws.cell(r, c).value not in (None, "") for c in range(2, 21)):
                            ws.cell(r, 1).value = r - 2
                            ws.cell(r, 13).value = (
                                f'=IF(AND(ISNUMBER(L{r}),ISNUMBER(K{r})),L{r}-K{r},"")'
                            )
                    if old.matched_row and MATCHED in wb.sheetnames:
                        wb[MATCHED].delete_rows(old.matched_row, 1)
                self._save_workbook_atomic(wb, cache.mtime)
            finally:
                wb.close()

            return {
                "ok": True,
                "deleted_row": row_num,
                "sheet": target_sheet,
                "excel_path": str(self.excel_path),
            }
