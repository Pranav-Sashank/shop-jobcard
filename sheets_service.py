"""Live Google Sheets bridge via Apps Script Web App with disk & stale-while-revalidate caching."""

from __future__ import annotations

import datetime as dt
import json
import os
import re
import threading
import time
from pathlib import Path
from typing import Any

import httpx

from excel_service import (
    MATCHED,
    MONTH_NAMES,
    PRIMARY,
    BaseSheetService,
    ExcelCache,
    VisitRecord,
    _clean_str,
    _parse_num_or_none,
    normalize_phone,
)

DEFAULT_KNOWN_COMPANIES = (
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


class GoogleSheetService(BaseSheetService):
    """Reads and writes customer visit data from a Google Sheet Web App."""

    def __init__(
        self,
        webapp_url: str,
        token: str = "",
        cache_ttl_seconds: int = 300,
        cache_path: Path | None = None,
        outbox_db: Any = None,
    ) -> None:
        super().__init__()
        self.webapp_url = webapp_url.strip()
        self.token = token.strip()
        self.cache_ttl_seconds = cache_ttl_seconds
        self.cache_path = Path(cache_path) if cache_path else None
        self._outbox_db = outbox_db
        self.sheet_name = "Google Sheet"
        self.sheet_url = ""
        self.last_sync_iso = ""
        self._last_loaded_mono = 0.0
        self._sync_lock = threading.Lock()
        self._write_lock = threading.Lock()
        self._outbox_run_lock = threading.Lock()
        self._http_lock = threading.Lock()
        self._tail_http_lock = threading.Lock()
        self._disk_lock = threading.Lock()
        self._outbox_event = threading.Event()
        self._stop_worker = False
        self._refreshing = False
        self._refresh_epoch = 0
        self.quotation_sync_warning = ""
        self._http = httpx.Client(follow_redirects=True, timeout=httpx.Timeout(60.0, connect=15.0))
        self._tail_http = httpx.Client(follow_redirects=True, timeout=httpx.Timeout(60.0, connect=15.0))
        if self.webapp_url and self.cache_path:
            self._load_disk_cache()
        if self._outbox_db is not None:
            threading.Thread(target=self._outbox_worker_loop, daemon=True).start()
            if self.webapp_url and self._outbox_db.count_outbox() > 0:
                self._outbox_event.set()

    def configure(self, webapp_url: str, token: str = "") -> None:
        new_url = webapp_url.strip()
        new_token = token.strip()
        with self._lock:
            url_changed = new_url != self.webapp_url
            self.webapp_url = new_url
            self.token = new_token
            self._refresh_epoch += 1
            if not new_url or url_changed:
                self._cache = None
                self._last_loaded_mono = 0.0
                if not new_url:
                    self.sheet_name = "Google Sheet"
                    self.sheet_url = ""
                    self.last_sync_iso = ""
        if (not new_url or url_changed):
            if self.cache_path:
                self._clear_disk_cache()
            if self._outbox_db is not None:
                self._outbox_db.clear_outbox()
        elif new_url and self._outbox_db is not None and self._outbox_db.count_outbox() > 0:
            self._outbox_event.set()

    def adopt_synced_state(self, other: GoogleSheetService) -> None:
        """Adopt cache and metadata from a verified test client and save to disk."""
        with self._lock, other._lock:
            self.webapp_url = other.webapp_url
            self.token = other.token
            self._cache = other._cache
            self._last_loaded_mono = other._last_loaded_mono
            self.sheet_name = other.sheet_name
            self.sheet_url = other.sheet_url
            self.last_sync_iso = other.last_sync_iso
            self._refresh_epoch += 1
        self._save_disk_cache_async()
        if self._outbox_db is not None and self._outbox_db.count_outbox() > 0:
            self._outbox_event.set()

    def get_pending_outbox_count(self) -> int:
        if self._outbox_db is None:
            return 0
        return int(self._outbox_db.count_outbox())

    def _source_label(self) -> str:
        return self.sheet_name or "Google Sheet"

    def _get_known_companies(self) -> list[str]:
        with self._lock:
            if self._cache is not None and self._cache.known_companies:
                return self._cache.known_companies
        return list(DEFAULT_KNOWN_COMPANIES)

    def _clear_disk_cache(self) -> None:
        if not self.cache_path:
            return
        with self._disk_lock:
            try:
                self.cache_path.unlink(missing_ok=True)
            except OSError:
                pass

    def _load_disk_cache(self) -> bool:
        if not self.cache_path or not self.cache_path.exists():
            return False
        try:
            with self._disk_lock:
                raw = self.cache_path.read_text(encoding="utf-8")
            payload = json.loads(raw)
            if not isinstance(payload, dict) or payload.get("format") != "visits_v1":
                return False
            if str(payload.get("webapp_url") or "").strip() != self.webapp_url:
                return False

            visits: list[VisitRecord] = []
            by_sheet_row: dict[tuple[str, int], VisitRecord] = {}
            for item in payload.get("visits") or []:
                rec = VisitRecord(
                    row_num=int(item[0]),
                    day=item[1],
                    month=item[2],
                    month_num=int(item[3]),
                    year=item[4],
                    company=item[5],
                    vehicle=item[6],
                    regn_no=item[7],
                    name=item[8],
                    mobile=item[9],
                    area=item[10],
                    j_no=item[11],
                    kms=item[12],
                    tyres=item[13],
                    sheet=item[14],
                    matched_row=item[15],
                    sr_no=item[16],
                    vehicle_purchase_date=item[17],
                    current_tyre_size=item[18],
                    current_fitted_brand=item[19],
                    current_fitment_date=item[20],
                    odometer_at_fitment=item[21],
                    kms_covered=item[22],
                    new_fitment_date=item[23],
                    new_tyre_size=item[24],
                    new_brand_fitted=item[25],
                )
                visits.append(rec)
                by_sheet_row[(rec.sheet, rec.row_num)] = rec

            extra_by_phone: dict[str, list[VisitRecord]] = {}
            for phone_key, ref_sheet, ref_row in payload.get("extra_by_phone") or []:
                base = by_sheet_row.get((ref_sheet, int(ref_row)))
                if base is not None and phone_key:
                    extra_by_phone.setdefault(phone_key, []).append(base)

            cache = ExcelCache(
                mtime=time.monotonic(),
                visits=visits,
                extra_by_phone=extra_by_phone,
                last_filled_row=int(payload.get("last_filled_row") or 2),
            )
            self._rebuild_cache_indexes(cache)

            saved_epoch = float(payload.get("saved_epoch") or 0.0)
            age = max(0.0, time.time() - saved_epoch) if saved_epoch > 0 else self.cache_ttl_seconds
            loaded_mono = (
                time.monotonic() - age
                if age < self.cache_ttl_seconds
                else time.monotonic() - self.cache_ttl_seconds
            )

            with self._lock:
                if self._cache is None and self.webapp_url == str(payload.get("webapp_url") or "").strip():
                    self._cache = cache
                    self.sheet_name = str(payload.get("sheet_name") or self.sheet_name)
                    self.sheet_url = str(payload.get("sheet_url") or "")
                    self.last_sync_iso = str(payload.get("last_sync_iso") or "")
                    self._last_loaded_mono = loaded_mono
            return True
        except Exception:
            return False

    def _save_disk_cache_sync(self) -> None:
        if not self.cache_path:
            return
        with self._lock:
            cache = self._cache
            url = self.webapp_url
            sheet_name = self.sheet_name
            sheet_url = self.sheet_url
            last_sync_iso = self.last_sync_iso
        if not cache or not url:
            return

        visits_rows = [
            [
                v.row_num, v.day, v.month, v.month_num, v.year,
                v.company, v.vehicle, v.regn_no, v.name, v.mobile,
                v.area, v.j_no, v.kms, v.tyres, v.sheet, v.matched_row,
                v.sr_no, v.vehicle_purchase_date, v.current_tyre_size,
                v.current_fitted_brand, v.current_fitment_date,
                v.odometer_at_fitment, v.kms_covered, v.new_fitment_date,
                v.new_tyre_size, v.new_brand_fitted,
            ]
            for v in cache.visits
        ]
        extra_refs = [
            [phone_key, base.sheet, base.row_num]
            for phone_key, bases in cache.extra_by_phone.items()
            for base in bases
        ]
        doc = {
            "format": "visits_v1",
            "webapp_url": url,
            "sheet_name": sheet_name,
            "sheet_url": sheet_url,
            "last_sync_iso": last_sync_iso,
            "last_filled_row": cache.last_filled_row,
            "last_j_no": cache.last_j_no,
            "saved_epoch": time.time(),
            "visits": visits_rows,
            "extra_by_phone": extra_refs,
        }
        tmp = self.cache_path.with_suffix(".tmp.json")
        with self._disk_lock:
            try:
                self.cache_path.parent.mkdir(parents=True, exist_ok=True)
                tmp.write_text(json.dumps(doc, separators=(",", ":")), encoding="utf-8")
                os.replace(tmp, self.cache_path)
            except OSError:
                pass
            finally:
                tmp.unlink(missing_ok=True)

    def _save_disk_cache_async(self) -> None:
        if not self.cache_path:
            return
        threading.Thread(target=self._save_disk_cache_sync, daemon=True).start()

    def is_cache_ready(self) -> bool:
        with self._lock:
            return self._cache is not None

    def trigger_background_load(self) -> None:
        with self._lock:
            if self._cache is not None or self._refreshing or not self.webapp_url:
                return
            self._refreshing = True

        def _worker() -> None:
            try:
                self._fetch_and_build_cache(force=False)
            except Exception:
                pass
            finally:
                with self._lock:
                    self._refreshing = False

        threading.Thread(target=_worker, daemon=True).start()

    def _http_get_with_retry(self, use_tail: bool, url: str, params: dict[str, Any]) -> httpx.Response:
        lock = self._tail_http_lock if use_tail else self._http_lock
        attr = "_tail_http" if use_tail else "_http"
        timeout = httpx.Timeout(60.0, connect=15.0)
        with lock:
            client = getattr(self, attr)
            try:
                return client.get(url, params=params)
            except httpx.TransportError:
                try:
                    client.close()
                except Exception:
                    pass
                fresh = httpx.Client(follow_redirects=True, timeout=timeout)
                setattr(self, attr, fresh)
                return fresh.get(url, params=params)

    def get_status(self, force: bool = False) -> dict[str, Any]:
        if not force and not self.is_cache_ready():
            if not self.webapp_url:
                raise RuntimeError("Google Sheet Web App URL is not configured.")
            self.trigger_background_load()
            return {
                "excel_path": self._source_label(),
                "total_visits": 0,
                "unique_phones": 0,
                "last_filled_row": 1,
                "last_j_no": "",
                "suggested_next_j_no": "1",
                "loading": True,
            }
        return super().get_status(force=force)

    def _trigger_background_refresh(self) -> None:
        if self._outbox_db is not None and self._outbox_db.count_outbox() > 0:
            self._outbox_event.set()
            return
        with self._lock:
            if self._refreshing or not self.webapp_url:
                return
            self._refreshing = True

        def _worker() -> None:
            try:
                if self._outbox_db is not None and self._outbox_db.count_outbox() > 0:
                    return
                self._fetch_and_build_cache(force=True)
            except Exception:
                pass
            finally:
                with self._lock:
                    self._refreshing = False

        threading.Thread(target=_worker, daemon=True).start()

    def _ingest_readall_body(self, url: str, epoch: int, body: dict[str, Any]) -> ExcelCache:
        sheet_name = str(body.get("sheet_name") or "Google Sheet")
        sheet_url = str(body.get("sheet_url") or "")
        s1_rows = body.get("sheet1") or []
        matched_rows = body.get("matched") or []

        for i in range(1, len(s1_rows)):
            if len(s1_rows[i]) > 17:
                s1_rows[i][17] = self._normalize_auto_date_jno(s1_rows[i][17])
        for i in range(1, len(matched_rows)):
            if len(matched_rows[i]) > 7:
                matched_rows[i][7] = self._normalize_auto_date_jno(matched_rows[i][7])

        now_mono = time.monotonic()
        sheets_data = [
            (PRIMARY, 3, (1, 2, 3, 4, 5, 11, 17, 18, 19), s1_rows),
        ]
        if matched_rows:
            sheets_data.append(
                (MATCHED, 2, (6, 1, 2, 4, 0, 8, 7, 3, 5), matched_rows)
            )

        cache = self._build_cache(sheets_data, mtime=now_mono)
        sync_iso = dt.datetime.now().isoformat(timespec="seconds")

        with self._lock:
            if self._refresh_epoch != epoch or self.webapp_url != url:
                if self._cache is not None:
                    return self._cache
            self.sheet_name = sheet_name
            self.sheet_url = sheet_url
            self._cache = cache
            self._last_loaded_mono = now_mono
            self.last_sync_iso = sync_iso

        self._save_disk_cache_async()
        return cache

    def _fetch_and_build_cache(self, force: bool = False) -> ExcelCache:
        request_mono = time.monotonic()
        with self._sync_lock:
            with self._lock:
                url = self.webapp_url
                token = self.token
                epoch = self._refresh_epoch
                current_cache = self._cache
                last_loaded = self._last_loaded_mono

            if not url:
                raise RuntimeError("Google Sheet Web App URL is not configured.")

            if not force and current_cache is not None:
                return current_cache
            if force and current_cache is not None and last_loaded >= request_mono:
                return current_cache

            params = {"action": "readAll"}
            if token:
                params["token"] = token

            resp = self._http_get_with_retry(False, url, params)
            if resp.status_code in (401, 403) or "accounts.google.com" in str(resp.url):
                raise RuntimeError(
                    "Apps Script denied access (403). In your Google Sheet open Extensions -> Apps Script -> Deploy -> Manage deployments -> Edit (pencil), set 'Execute as' to 'Me' and 'Who has access' to 'Anyone', then click Deploy."
                )
            resp.raise_for_status()
            body = resp.json()

            if not isinstance(body, dict) or not body.get("ok"):
                raise RuntimeError(
                    body.get("error") if isinstance(body, dict) else "Invalid response from Google Sheet Web App"
                )

            return self._ingest_readall_body(url, epoch, body)

    def _ensure_loaded(self, force: bool = False) -> ExcelCache:
        with self._lock:
            if not self.webapp_url:
                raise RuntimeError("Google Sheet Web App URL is not configured.")
            cache = self._cache
            last_loaded = self._last_loaded_mono

        if not force and cache is not None:
            if (time.monotonic() - last_loaded) >= self.cache_ttl_seconds:
                self._trigger_background_refresh()
            return cache

        return self._fetch_and_build_cache(force=force)

    def sync_now(self) -> dict[str, Any]:
        if self._outbox_db is not None and self._outbox_db.count_outbox() > 0:
            self.flush_outbox()
        self._ensure_loaded(force=True)
        return {
            **self.get_status(),
            "sheet_name": self.sheet_name,
            "sheet_url": self.sheet_url,
            "last_sync_iso": self.last_sync_iso,
        }

    def _pending_outbox_jno_delta(self) -> tuple[set[str], set[str]]:
        if self._outbox_db is None or not hasattr(self._outbox_db, "list_outbox"):
            return set(), set()
        upserts: set[str] = set()
        deletes: set[str] = set()
        for item in self._outbox_db.list_outbox():
            op = item.get("op")
            payload = item.get("payload") or {}
            if op == "upsert":
                j_no = _clean_str((payload.get("enriched") or {}).get("j_no"))
                if j_no:
                    upserts.add(j_no)
                    deletes.discard(j_no)
            elif op == "delete":
                j_no = _clean_str(payload.get("j_no"))
                if j_no:
                    upserts.discard(j_no)
                    deletes.add(j_no)
        return upserts, deletes

    def get_fast_next_j_no(self) -> dict[str, Any]:
        """Fetch latest J.No from Google Sheet fast using tail/last_jno endpoint."""
        with self._lock:
            url = self.webapp_url
            token = self.token
            epoch = self._refresh_epoch
        if not url:
            raise RuntimeError("Google Sheet Web App URL is not configured.")

        if self._outbox_db is not None and self._outbox_db.count_outbox() > 0:
            try:
                self.flush_outbox()
            except Exception:
                pass

        params = {"action": "tail", "fields": "jno", "rows": "150"}
        if token:
            params["token"] = token

        resp = self._http_get_with_retry(True, url, params)
        if resp.status_code in (401, 403) or "accounts.google.com" in str(resp.url):
            raise RuntimeError("Apps Script denied access (403).")
        resp.raise_for_status()
        body = resp.json()
        if not isinstance(body, dict) or not body.get("ok"):
            raise RuntimeError(
                body.get("error") if isinstance(body, dict) else "Invalid response from Google Sheet Web App"
            )

        mode = body.get("mode")
        apps_script_outdated = mode not in ("last_jno", "tail")
        body_sheet_name = str(body.get("sheet_name") or "").strip()
        body_sheet_url = str(body.get("sheet_url") or "").strip()
        if body_sheet_name or body_sheet_url:
            with self._lock:
                if body_sheet_name:
                    self.sheet_name = body_sheet_name
                if body_sheet_url:
                    self.sheet_url = body_sheet_url
        tail_jnos: list[str] = []
        tail_by_row: dict[int, str] = {}
        start_row = 2
        last_row = 2

        if mode == "last_jno":
            start_row = int(body.get("start_row") or 2)
            last_row = int(body.get("last_row") or start_row)
            raw_jnos = body.get("jnos") or []
            for offset, raw_val in enumerate(raw_jnos):
                jval = _clean_str(self._normalize_auto_date_jno(raw_val))
                tail_by_row[start_row + offset] = jval
                if jval:
                    tail_jnos.append(jval)
        elif mode == "tail":
            raw_rows = body.get("tail") or []
            start_row = int(body.get("start_row") or 2)
            last_row = int(body.get("last_row") or (start_row + len(raw_rows) - 1))
            for offset, r in enumerate(raw_rows):
                jval = _clean_str(self._normalize_auto_date_jno(r[17])) if len(r) > 17 else ""
                tail_by_row[start_row + offset] = jval
                if jval:
                    tail_jnos.append(jval)
        else:
            # Fallback if old Apps Script (without action=tail) is still deployed:
            # Extract J.No column immediately, then ingest the already-downloaded payload in background.
            s1_rows = body.get("sheet1") or []
            for r in s1_rows[1:]:
                if len(r) > 17 and r[17] not in ("", None):
                    jval = _clean_str(self._normalize_auto_date_jno(r[17]))
                    if jval:
                        tail_jnos.append(jval)
            if self._outbox_db is None or self._outbox_db.count_outbox() == 0:
                threading.Thread(
                    target=self._ingest_readall_body,
                    args=(url, epoch, body),
                    daemon=True,
                ).start()

        pending_upserts, pending_deletes = self._pending_outbox_jno_delta()

        with self._lock:
            cache = self._cache
            if not apps_script_outdated:
                # Reconcile cached Sheet1 rows covered by [start_row..last_row] (and prune deleted > last_row)
                if cache is not None:
                    live_tail_set = set(tail_jnos)
                    cache_changed = False
                    new_visits: list[VisitRecord] = []
                    for v in cache.visits:
                        if v.sheet == PRIMARY and v.row_num > last_row:
                            cache_changed = True
                            continue
                        if v.sheet == PRIMARY and v.row_num >= start_row:
                            sheet_j = tail_by_row.get(v.row_num, "")
                            if v.j_no and v.j_no not in live_tail_set and v.j_no != sheet_j:
                                cache_changed = True
                                if not sheet_j:
                                    # Row was deleted/shifted or J.No cleared in Google Sheet
                                    continue
                                v.j_no = sheet_j
                        new_visits.append(v)
                    if cache_changed:
                        cache.visits = new_visits
                        cache.last_filled_row = last_row
                        self._rebuild_cache_indexes(cache, exact_last_row=True)
                        self._save_disk_cache_async()
                        self._trigger_background_refresh()
                    elif last_row != cache.last_filled_row:
                        self._trigger_background_refresh()

                known_jnos = (
                    {
                        v.j_no
                        for v in cache.visits
                        if v.j_no and not (v.sheet == PRIMARY and v.row_num >= start_row)
                    }
                    if cache is not None
                    else set()
                )
                known_jnos.update(tail_jnos)
            else:
                known_jnos = set(tail_jnos)

            known_jnos.update(pending_upserts)
            known_jnos.difference_update(pending_deletes)

            base_last = ""
            for jv in tail_jnos:
                if re.fullmatch(r"(?:[0-9]+-)?[0-9]+", jv):
                    base_last = jv
            if not base_last and cache is not None and cache.last_j_no in known_jnos:
                base_last = cache.last_j_no

            total_visits = len(cache.visits) if cache is not None else len(tail_jnos)

        prefix, sep, _ = base_last.rpartition("-")
        series = prefix + sep
        nums = [
            int(k[len(series):])
            for k in known_jnos
            if k.startswith(series) and k[len(series):].isascii() and k[len(series):].isdigit()
        ]
        last_j_no = series + str(max(nums)) if nums else base_last
        _, _, num_part = last_j_no.rpartition("-")
        next_num = int(num_part or 0) + 1
        while f"{series}{next_num}" in known_jnos:
            next_num += 1

        if not apps_script_outdated and cache is not None:
            with self._lock:
                if self._cache is cache:
                    cache.last_j_no = last_j_no

        return {
            "last_j_no": last_j_no,
            "suggested_next_j_no": f"{series}{next_num}",
            "total_visits": total_visits,
            "apps_script_outdated": apps_script_outdated,
        }

    def get_fast_next_quotation_no(self) -> dict[str, Any]:
        """Fetch quotation numbers from the Google Sheet Qotations tab to find the latest one."""
        with self._lock:
            url = self.webapp_url
            token = self.token
        if not url:
            raise RuntimeError("Google Sheet Web App URL is not configured.")

        params = {"action": "quotationsTail"}
        if token:
            params["token"] = token

        resp = self._http_get_with_retry(True, url, params)
        if resp.status_code in (401, 403) or "accounts.google.com" in str(resp.url):
            raise RuntimeError("Apps Script denied access (403).")
        resp.raise_for_status()
        body = resp.json()
        if not isinstance(body, dict) or not body.get("ok"):
            raise RuntimeError(
                body.get("error") if isinstance(body, dict) else "Invalid response from Google Sheet Web App"
            )
        if body.get("mode") != "quotations_tail":
            return {"quotation_nos": [], "apps_script_outdated": True}
        q_nos = [str(v).strip() for v in (body.get("quotation_nos") or []) if str(v).strip()]
        return {
            "quotation_nos": q_nos,
            "last_row": int(body.get("last_row") or 1),
            "sheet": str(body.get("sheet") or "Qotations"),
            "apps_script_outdated": False,
        }

    def _apply_local_upsert(self, enriched: dict[str, Any], body: dict[str, Any]) -> None:
        row_num_raw = body.get("row_num")
        if not row_num_raw:
            return
        row_num = int(row_num_raw)
        j_no = _clean_str(body.get("j_no") or enriched.get("j_no"))
        coerced_date = self._coerce_visit_date(enriched.get("date_iso")) or dt.date.today()
        month = coerced_date.month
        kms_val = _parse_num_or_none(enriched.get("kms"))
        odo_fit = _parse_num_or_none(enriched.get("odometer_at_fitment"))
        kms_cov = _parse_num_or_none(enriched.get("kms_covered"))
        if kms_cov is None and kms_val is not None and odo_fit is not None:
            diff = kms_val - odo_fit
            kms_cov = int(diff) if isinstance(diff, float) and diff.is_integer() else diff

        with self._lock:
            cache = self._cache
            if cache is None:
                return
            old_rec = next(
                (v for v in cache.visits if v.sheet == PRIMARY and v.row_num == row_num),
                None,
            )
            matched_row = old_rec.matched_row if old_rec else None
            sr_no = old_rec.sr_no if (old_rec and old_rec.sr_no) else str(max(1, row_num - 2))

            def _pick_str(key: str, old_val: str = "") -> str:
                val = _clean_str(enriched.get(key))
                return val if val else old_val

            new_rec = VisitRecord(
                row_num=row_num,
                day=coerced_date.day,
                month=MONTH_NAMES[month],
                month_num=month,
                year=coerced_date.year,
                company=_pick_str("company", old_rec.company if old_rec else "").upper(),
                vehicle=_pick_str("vehicle", old_rec.vehicle if old_rec else "").upper(),
                regn_no=_pick_str("regn_no", old_rec.regn_no if old_rec else "").upper(),
                name=_pick_str("name", old_rec.name if old_rec else "").upper(),
                mobile=normalize_phone(enriched.get("mobile")) or (old_rec.mobile if old_rec else ""),
                area=_pick_str("area", old_rec.area if old_rec else "").upper(),
                j_no=j_no,
                kms=kms_val if kms_val is not None else (old_rec.kms if old_rec else None),
                tyres=_pick_str("tyres", old_rec.tyres if old_rec else ""),
                sheet=PRIMARY,
                matched_row=matched_row,
                sr_no=sr_no,
                vehicle_purchase_date=_pick_str("vehicle_purchase_date", old_rec.vehicle_purchase_date if old_rec else ""),
                current_tyre_size=_pick_str("current_tyre_size", old_rec.current_tyre_size if old_rec else "").upper(),
                current_fitted_brand=_pick_str("current_fitted_brand", old_rec.current_fitted_brand if old_rec else "").upper(),
                current_fitment_date=_pick_str("current_fitment_date", old_rec.current_fitment_date if old_rec else ""),
                odometer_at_fitment=odo_fit if odo_fit is not None else (old_rec.odometer_at_fitment if old_rec else None),
                kms_covered=kms_cov if kms_cov is not None else (old_rec.kms_covered if old_rec else None),
                new_fitment_date=_pick_str("new_fitment_date", old_rec.new_fitment_date if old_rec else ""),
                new_tyre_size=_pick_str("new_tyre_size", old_rec.new_tyre_size if old_rec else "").upper(),
                new_brand_fitted=_pick_str("new_brand_fitted", old_rec.new_brand_fitted if old_rec else "").upper(),
            )
            cache.visits = [
                v for v in cache.visits if not (v.sheet == PRIMARY and v.row_num == row_num)
            ]
            cache.visits.append(new_rec)
            self._rebuild_cache_indexes(cache)
            self._last_loaded_mono = time.monotonic()

        self._save_disk_cache_async()

    def _apply_local_delete(self, deleted_row: int, target_sheet: str) -> None:
        with self._lock:
            cache = self._cache
            if cache is None:
                return
            remaining: list[VisitRecord] = []
            for v in cache.visits:
                if v.sheet == target_sheet and v.row_num == deleted_row:
                    continue
                if v.sheet == target_sheet and v.row_num > deleted_row:
                    v.row_num -= 1
                    if target_sheet == PRIMARY:
                        v.sr_no = str(max(1, v.row_num - 2))
                remaining.append(v)
            cache.visits = remaining
            if target_sheet == PRIMARY and cache.last_filled_row >= deleted_row:
                cache.last_filled_row = max(2, cache.last_filled_row - 1)
            self._rebuild_cache_indexes(cache, exact_last_row=(target_sheet == PRIMARY))
            self._last_loaded_mono = time.monotonic()

        self._save_disk_cache_async()

    @staticmethod
    def _format_http_date_for_gsheet(val: Any) -> str:
        """Format YYYY-MM-DD as dd-Mon-YYYY so Google Sheets parses calendar dates without timezone shifts."""
        s = _clean_str(val)
        if not s:
            return ""
        m = re.fullmatch(r"(\d{4})-(\d{2})-(\d{2})", s)
        if m:
            yr, mo, dy = int(m.group(1)), int(m.group(2)), int(m.group(3))
            if 1 <= mo <= 12:
                return f"{dy:02d}-{MONTH_NAMES[mo].title()}-{yr:04d}"
        return s

    def _send_upsert_http(self, enriched: dict[str, Any]) -> dict[str, Any]:
        if not self.webapp_url:
            raise RuntimeError("Google Sheet Web App URL is not configured.")
        http_payload = dict(enriched)
        for date_key in ("date_iso", "vehicle_purchase_date", "current_fitment_date", "new_fitment_date"):
            if http_payload.get(date_key):
                http_payload[date_key] = self._format_http_date_for_gsheet(http_payload[date_key])
        req_body = {
            "action": "upsert",
            "token": self.token,
            "payload": http_payload,
        }
        with httpx.Client(follow_redirects=True, timeout=60.0) as client:
            resp = client.post(self.webapp_url, json=req_body)
            resp.raise_for_status()
            body = resp.json()
        if not isinstance(body, dict) or not body.get("ok"):
            raise RuntimeError(body.get("error") if isinstance(body, dict) else "Google Sheet update failed")
        return body

    def _send_delete_with_recovery(
        self,
        row_num: int,
        target_sheet: str,
        regn_no: str,
        j_no: str,
        date_iso: str,
    ) -> dict[str, Any]:
        if not self.webapp_url:
            raise RuntimeError("Google Sheet Web App URL is not configured.")
        body = self._post_delete(row_num, target_sheet, regn_no, j_no, date_iso)

        if not isinstance(body, dict) or not body.get("ok"):
            err_msg = str(body.get("error") if isinstance(body, dict) else "Google Sheet delete failed")
            lower_err = err_msg.lower()
            if "row mismatch" in lower_err or "not found" in lower_err or "please sync" in lower_err:
                fresh_cache = self._fetch_and_build_cache(force=True)
                matched = self._find_matching_visit(fresh_cache, target_sheet, regn_no, j_no, date_iso)
                if matched is None:
                    raise ValueError(f"Row {row_num} was not found in {target_sheet} after syncing with Google Sheet.")
                row_num = matched.row_num
                body = self._post_delete(
                    row_num,
                    target_sheet,
                    matched.regn_no or regn_no,
                    matched.j_no or j_no,
                    matched.date_iso or date_iso,
                )
                if not isinstance(body, dict) or not body.get("ok"):
                    retry_err = str(body.get("error") if isinstance(body, dict) else "Google Sheet delete failed")
                    if not regn_no.strip() and "row mismatch" in retry_err.lower():
                        body = self._post_delete(row_num, target_sheet, "", "", "")
                    if not isinstance(body, dict) or not body.get("ok"):
                        final_err = body.get("error") if isinstance(body, dict) else retry_err
                        raise RuntimeError(final_err)
            else:
                raise RuntimeError(err_msg)
        return {
            "deleted_row": int(body.get("deleted_row") or row_num),
            "sheet": str(body.get("sheet") or target_sheet),
        }

    def _execute_outbox_item(self, item: dict[str, Any]) -> None:
        op = item["op"]
        payload = item["payload"]
        with self._write_lock:
            if not self.webapp_url:
                return
            if op == "upsert":
                enriched = payload.get("enriched") or {}
                expected_row = payload.get("expected_row")
                body = self._send_upsert_http(enriched)
                actual_row = int(body.get("row_num") or 0)
                j_no_str = str(enriched.get("j_no") or "").strip()
                reg_str = str(enriched.get("regn_no") or "").strip()
                if expected_row and actual_row and actual_row != int(expected_row):
                    self._outbox_db.remap_outbox_expected_row(
                        int(expected_row),
                        actual_row,
                        j_no_str,
                        reg_str,
                    )
                    with self._lock:
                        if self._cache is not None:
                            for v in self._cache.visits:
                                if v.sheet == PRIMARY and v.row_num == int(expected_row) and v.j_no == j_no_str:
                                    v.row_num = actual_row
                                    v.sr_no = str(max(1, actual_row - 2))
                            self._rebuild_cache_indexes(self._cache)
                    self._save_disk_cache_async()
                elif not expected_row and actual_row:
                    if hasattr(self._outbox_db, "update_jobcard_excel_row"):
                        self._outbox_db.update_jobcard_excel_row(actual_row, j_no_str, reg_str)
                    if self._cache is not None:
                        self._apply_local_upsert(enriched, body)
            elif op == "delete":
                try:
                    self._send_delete_with_recovery(
                        int(payload["row_num"]),
                        str(payload.get("sheet") or PRIMARY),
                        str(payload.get("regn_no") or ""),
                        str(payload.get("j_no") or ""),
                        str(payload.get("date_iso") or ""),
                    )
                except ValueError:
                    # Row already absent in Google Sheet; safe to dequeue cleanly.
                    pass
            elif op == "save_quotation":
                body = self._send_quotation_http(payload)
                self.quotation_sync_warning = ""
                actual_row = int(body.get("row_num") or 0)
                q_no = str(body.get("quotation_no") or payload.get("quotation_no") or "").strip()
                if actual_row and q_no and hasattr(self._outbox_db, "update_quotation_gsheet_row"):
                    self._outbox_db.update_quotation_gsheet_row(q_no, actual_row)

    def flush_outbox(self) -> None:
        if self._outbox_db is None:
            return
        with self._outbox_run_lock:
            while True:
                item = self._outbox_db.peek_outbox()
                if not item or not self.webapp_url:
                    break
                self._execute_outbox_item(item)
                self._outbox_db.complete_outbox(item["id"])

    def stop(self) -> None:
        self._stop_worker = True
        self._outbox_event.set()

    def _outbox_worker_loop(self) -> None:
        while not self._stop_worker:
            self._outbox_event.wait(timeout=5.0)
            self._outbox_event.clear()
            while not self._stop_worker and self._outbox_db is not None:
                wait_s = 0.0
                with self._outbox_run_lock:
                    item = self._outbox_db.peek_outbox()
                    if not item or not self.webapp_url:
                        break
                    try:
                        self._execute_outbox_item(item)
                        self._outbox_db.complete_outbox(item["id"])
                    except Exception as exc:
                        err_str = str(exc)
                        self._outbox_db.fail_outbox(item["id"], err_str)
                        lower = err_str.lower()
                        if (
                            "already belongs to another vehicle" in lower
                            or "invalid token" in lower
                            or ("required" in lower and "job card" in lower)
                            or "unknown action" in lower
                        ):
                            if "unknown action" in lower and "savequotation" in lower:
                                self.quotation_sync_warning = ""
                            # Non-retryable failure: drop so queue stays unblocked
                            self._outbox_db.complete_outbox(item["id"])
                            continue
                        wait_s = min(30.0, float(2 ** min(int(item.get("attempts") or 0), 4)))
                if wait_s > 0.0:
                    time.sleep(wait_s)
                    break

    def _send_quotation_http(self, payload: dict[str, Any]) -> dict[str, Any]:
        if not self.webapp_url:
            raise RuntimeError("Google Sheet Web App URL is not configured.")
        http_payload = dict(payload)
        if http_payload.get("date_iso"):
            http_payload["date_iso"] = self._format_http_date_for_gsheet(http_payload["date_iso"])
        req_body = {
            "action": "saveQuotation",
            "token": self.token,
            "payload": http_payload,
        }
        with httpx.Client(follow_redirects=True, timeout=60.0) as client:
            resp = client.post(self.webapp_url, json=req_body)
            resp.raise_for_status()
            body = resp.json()
        if not isinstance(body, dict) or not body.get("ok"):
            raise RuntimeError(body.get("error") if isinstance(body, dict) else "Google Sheet quotation save failed")
        return body

    def save_quotation(self, payload: dict[str, Any]) -> dict[str, Any]:
        if not self.webapp_url:
            raise RuntimeError("Google Sheet Web App URL is not configured.")
        with self._write_lock:
            try:
                body = self._send_quotation_http(payload)
            except Exception as exc:
                err = str(exc)
                if "unknown action" in err.lower():
                    self.quotation_sync_warning = ""
                    return {
                        "ok": False,
                        "needs_script_update": True,
                        "warning": "",
                        "quotation_no": payload.get("quotation_no", ""),
                        "sheet": "Qotations",
                    }
                raise
            self.quotation_sync_warning = ""
            actual_row = int(body.get("row_num") or 0)
            q_no = str(body.get("quotation_no") or payload.get("quotation_no") or "").strip()
            if actual_row and q_no and self._outbox_db is not None and hasattr(self._outbox_db, "update_quotation_gsheet_row"):
                self._outbox_db.update_quotation_gsheet_row(q_no, actual_row)
            return {
                "ok": True,
                "action": body.get("action", "saved_quotation"),
                "row_num": actual_row or body.get("row_num"),
                "quotation_no": q_no,
                "sheet": body.get("sheet", "Qotations"),
            }

    def delete_quotation(self, quotation_no: str, row_num: int | None = None) -> dict[str, Any]:
        if not self.webapp_url:
            raise RuntimeError("Google Sheet Web App URL is not configured.")
        req_body = {
            "action": "deleteQuotation",
            "token": self.token,
            "payload": {
                "quotation_no": str(quotation_no or "").strip(),
                "row_num": int(row_num) if row_num else None,
            },
        }
        with self._write_lock:
            try:
                with httpx.Client(follow_redirects=True, timeout=60.0) as client:
                    resp = client.post(self.webapp_url, json=req_body)
                    resp.raise_for_status()
                    body = resp.json()
                if not isinstance(body, dict) or not body.get("ok"):
                    raise RuntimeError(
                        body.get("error") if isinstance(body, dict) else "Google Sheet quotation delete failed"
                    )
            except Exception as exc:
                err = str(exc)
                if "unknown action" in err.lower():
                    self.quotation_sync_warning = ""
                    return {
                        "ok": False,
                        "needs_script_update": True,
                        "warning": "",
                        "quotation_no": str(quotation_no or "").strip(),
                        "deleted_row": None,
                        "sheet": "Qotations",
                    }
                raise
            self.quotation_sync_warning = ""
            return {
                "ok": True,
                "action": body.get("action", "deleted_quotation"),
                "deleted_row": body.get("deleted_row"),
                "already_absent": bool(body.get("already_absent")),
                "quotation_no": str(quotation_no or "").strip(),
                "sheet": body.get("sheet", "Qotations"),
            }

    def upsert_visit(self, payload: dict[str, Any]) -> dict[str, Any]:
        if not self.webapp_url:
            raise RuntimeError("Google Sheet Web App URL is not configured.")
        j_no = _clean_str(payload.get("j_no"))
        if not j_no:
            raise ValueError("Job Card No. (J.NO) is required to update Excel")
        company, vehicle = self.split_make_and_model(
            _clean_str(payload.get("vehicle_make_model")),
            _clean_str(payload.get("company")),
            _clean_str(payload.get("vehicle")),
        )
        enriched = {
            **payload,
            "j_no": j_no,
            "company": company,
            "vehicle": vehicle,
        }

        if self._outbox_db is not None:
            parsed_date = self._coerce_visit_date(enriched.get("date_iso")) or dt.date.today()
            date_iso_str = parsed_date.isoformat()
            regn_no = _clean_str(enriched.get("regn_no")).upper()
            explicit_row = payload.get("excel_row")

            with self._lock:
                cache = self._cache

            if cache is not None:
                with self._lock:
                    matches = [v for v in cache.by_j_no.get(j_no, []) if v.date_iso == date_iso_str]
                    old = matches[0] if matches else None
                    if len(matches) > 1 and regn_no:
                        reg_matches = [v for v in matches if v.regn_no == regn_no]
                        old = reg_matches[0] if reg_matches else old
                    if old and old.regn_no and regn_no and old.regn_no != regn_no:
                        raise ValueError("Job number already belongs to another vehicle on this date")

                    if old and old.sheet == PRIMARY:
                        target_row: int | None = old.row_num
                        action = "updated_existing"
                    elif (
                        explicit_row
                        and isinstance(explicit_row, int)
                        and 3 <= explicit_row <= cache.last_filled_row
                        and any(
                            v.sheet == PRIMARY and v.row_num == explicit_row
                            and (not v.j_no or v.j_no == j_no)
                            and (not v.regn_no or not regn_no or v.regn_no == regn_no)
                            for v in cache.visits
                        )
                    ):
                        target_row = explicit_row
                        action = "updated_existing"
                    else:
                        target_row = max(3, cache.last_filled_row + 1)
                        action = "appended"

                if action == "updated_existing" and target_row is not None:
                    enriched["excel_row"] = target_row

                self._apply_local_upsert(enriched, {"row_num": target_row, "j_no": j_no})
            else:
                target_row = explicit_row if isinstance(explicit_row, int) and explicit_row >= 3 else None
                action = "queued"
                self.trigger_background_load()

            self._outbox_db.enqueue_outbox("upsert", {"enriched": enriched, "expected_row": target_row})
            self._outbox_event.set()
            return {
                "ok": True,
                "action": action,
                "row_num": target_row,
                "j_no": j_no,
                "excel_path": self.sheet_name or "Google Sheet",
                "queued": True,
            }

        with self._write_lock:
            body = self._send_upsert_http(enriched)
            if self._cache is not None:
                self._apply_local_upsert(enriched, body)
            else:
                self._trigger_background_refresh()
            return {
                "ok": True,
                "action": body.get("action", "updated"),
                "row_num": body.get("row_num"),
                "j_no": body.get("j_no", j_no),
                "excel_path": self.sheet_name or "Google Sheet",
            }

    @staticmethod
    def _normalize_auto_date_jno(val: Any) -> Any:
        # Google Sheets auto-parses strings like "2-2155" into Date(2155-02-01).
        if isinstance(val, str):
            m = re.fullmatch(r"(\d{4})-(\d{2})-01", val.strip())
            if m and int(m.group(1)) >= 2030:
                return f"{int(m.group(2))}-{m.group(1)}"
        return val

    def _post_delete(
        self,
        row_num: int,
        target_sheet: str,
        regn_no: str,
        j_no: str,
        date_iso: str,
    ) -> dict[str, Any]:
        # Regn no never gets auto-parsed as a Date; when present, guard on row_num + regn_no
        # to avoid failing on spreadsheet timezone date shifts or M-YYYY auto-date J.Nos.
        clean_reg = regn_no.strip().upper()
        guard_jno = "" if clean_reg else j_no
        guard_date = "" if (clean_reg or j_no.strip()) else date_iso
        req_body = {
            "action": "delete",
            "token": self.token,
            "row_num": row_num,
            "sheet": target_sheet,
            "regn_no": clean_reg,
            "j_no": guard_jno,
            "date_iso": guard_date,
        }
        with httpx.Client(follow_redirects=True, timeout=60.0) as client:
            resp = client.post(self.webapp_url, json=req_body)
            resp.raise_for_status()
            return resp.json()

    @staticmethod
    def _find_matching_visit(
        cache: ExcelCache,
        target_sheet: str,
        regn_no: str,
        j_no: str,
        date_iso: str,
    ) -> VisitRecord | None:
        clean_reg = regn_no.strip().upper()
        clean_jno = j_no.strip()
        clean_date = date_iso.strip()
        candidates = [v for v in cache.visits if v.sheet == target_sheet]
        if clean_jno and clean_reg:
            matches = [v for v in candidates if v.j_no == clean_jno and v.regn_no == clean_reg]
            if len(matches) == 1:
                return matches[0]
            if matches and clean_date:
                dated = [v for v in matches if v.date_iso == clean_date]
                if len(dated) == 1:
                    return dated[0]
        elif clean_jno:
            matches = [v for v in candidates if v.j_no == clean_jno]
            if len(matches) == 1:
                return matches[0]
            if matches and clean_date:
                dated = [v for v in matches if v.date_iso == clean_date]
                if len(dated) == 1:
                    return dated[0]
        elif clean_reg and clean_date:
            matches = [v for v in candidates if v.regn_no == clean_reg and v.date_iso == clean_date]
            if len(matches) == 1:
                return matches[0]
        return None

    def delete_visit(
        self,
        row_num: int,
        regn_no: str = "",
        j_no: str = "",
        date_iso: str = "",
        sheet: str = PRIMARY,
    ) -> dict[str, Any]:
        if not self.webapp_url:
            raise RuntimeError("Google Sheet Web App URL is not configured.")
        target_sheet = sheet or PRIMARY

        if self._outbox_db is not None and self._cache is not None:
            resolved_row: int | None = None
            with self._lock:
                cache = self._cache
                exact = next(
                    (v for v in cache.visits if v.sheet == target_sheet and v.row_num == row_num),
                    None,
                )
                if exact is not None:
                    if regn_no and exact.regn_no and exact.regn_no != regn_no.strip().upper():
                        exact = None
                    elif j_no and exact.j_no and exact.j_no != str(j_no).strip():
                        exact = None
                if exact is not None:
                    resolved_row = exact.row_num
                else:
                    matched = self._find_matching_visit(cache, target_sheet, regn_no, j_no, date_iso)
                    if matched is not None:
                        resolved_row = matched.row_num

            if resolved_row is not None:
                self._apply_local_delete(resolved_row, target_sheet)
                self._outbox_db.enqueue_outbox(
                    "delete",
                    {
                        "row_num": resolved_row,
                        "sheet": target_sheet,
                        "regn_no": regn_no,
                        "j_no": j_no,
                        "date_iso": date_iso,
                    },
                )
                self._outbox_event.set()
                return {
                    "ok": True,
                    "deleted_row": resolved_row,
                    "sheet": target_sheet,
                    "excel_path": self.sheet_name or "Google Sheet",
                    "queued": True,
                }

        with self._write_lock:
            res = self._send_delete_with_recovery(row_num, target_sheet, regn_no, j_no, date_iso)
            deleted_row = res["deleted_row"]
            res_sheet = res["sheet"]
            if self._cache is not None:
                self._apply_local_delete(deleted_row, res_sheet)
            else:
                self._trigger_background_refresh()

            return {
                "ok": True,
                "deleted_row": deleted_row,
                "sheet": res_sheet,
                "excel_path": self.sheet_name or "Google Sheet",
            }
