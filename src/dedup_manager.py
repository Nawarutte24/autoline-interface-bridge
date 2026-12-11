import datetime
import hashlib
import io
import os
import re
import sqlite3
import zipfile
from collections import defaultdict
from contextlib import contextmanager

import openpyxl
import pandas as pd


class ExportHistoryStore:
    """Persistent store tracking exported (module, invoice_number, doc_code, amount).
    Uses PostgreSQL when database_url is configured (e.g. Streamlit Secrets DATABASE_URL),
    and automatically falls back to local SQLite otherwise.
    """

    def __init__(self, db_path, database_url=None):
        self.db_path = db_path
        self.database_url = (database_url or "").strip() or None
        self.use_postgres = False
        self.backend_error = None
        self.backend_label = "💾 SQLite (Local)"

        if self.database_url and self.database_url.startswith(("postgres://", "postgresql://")):
            try:
                import psycopg2  # noqa: F401
                self.use_postgres = True
                self._init_db()
                self.backend_label = "🐘 PostgreSQL (Persistent)"
            except Exception as e:
                self.use_postgres = False
                self.backend_error = str(e)
                self.backend_label = "💾 SQLite (Fallback)"

        if not self.use_postgres:
            os.makedirs(os.path.dirname(db_path), exist_ok=True)
            self._init_db()

    @contextmanager
    def _connect(self):
        if self.use_postgres:
            import psycopg2
            conn = psycopg2.connect(self.database_url, connect_timeout=10)
            try:
                yield conn
                conn.commit()
            except Exception:
                conn.rollback()
                raise
            finally:
                conn.close()
        else:
            conn = sqlite3.connect(self.db_path, timeout=15.0)
            try:
                yield conn
                conn.commit()
            except Exception:
                conn.rollback()
                raise
            finally:
                conn.close()

    @property
    def _ph(self):
        return "%s" if self.use_postgres else "?"

    def _init_db(self):
        with self._connect() as conn:
            cur = conn.cursor()
            if self.use_postgres:
                cur.execute(
                    """
                    CREATE TABLE IF NOT EXISTS exported_invoices (
                        id SERIAL PRIMARY KEY,
                        module TEXT NOT NULL,
                        invoice_number TEXT NOT NULL,
                        doc_code TEXT NOT NULL,
                        amount DOUBLE PRECISION NOT NULL,
                        doc_date TEXT,
                        branch TEXT,
                        subaccount TEXT,
                        narrative TEXT,
                        source TEXT NOT NULL,
                        batch_token TEXT,
                        exported_at TEXT NOT NULL,
                        UNIQUE(module, invoice_number, doc_code)
                    )
                    """
                )
            else:
                cur.execute(
                    """
                    CREATE TABLE IF NOT EXISTS exported_invoices (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        module TEXT NOT NULL,
                        invoice_number TEXT NOT NULL,
                        doc_code TEXT NOT NULL,
                        amount REAL NOT NULL,
                        doc_date TEXT,
                        branch TEXT,
                        subaccount TEXT,
                        narrative TEXT,
                        source TEXT NOT NULL,
                        batch_token TEXT,
                        exported_at TEXT NOT NULL,
                        UNIQUE(module, invoice_number, doc_code)
                    )
                    """
                )
            cur.execute(
                "CREATE INDEX IF NOT EXISTS idx_exp_mod_inv ON exported_invoices (module, invoice_number)"
            )

    def get_module_map(self, module, exclude_batch_token=None):
        """Returns dict {(invoice_number, doc_code): record_dict} excluding current session batch_token."""
        ph = self._ph
        query = (
            "SELECT invoice_number, doc_code, amount, doc_date, branch, subaccount, narrative, source, batch_token, exported_at "
            f"FROM exported_invoices WHERE module = {ph}"
        )
        params = [module]
        if exclude_batch_token:
            query += f" AND (batch_token IS NULL OR batch_token != {ph})"
            params.append(exclude_batch_token)

        result = {}
        with self._connect() as conn:
            cur = conn.cursor()
            cur.execute(query, params)
            for row in cur.fetchall():
                inv, dc, amt, dt, br, sub, nar, src, bt, exp_at = row
                result[(inv, dc)] = {
                    "invoice_number": inv,
                    "doc_code": dc,
                    "amount": round(float(amt or 0.0), 2),
                    "doc_date": dt or "",
                    "branch": br or "",
                    "subaccount": sub or "",
                    "narrative": nar or "",
                    "source": src or "history_log",
                    "batch_token": bt or "",
                    "exported_at": exp_at or "",
                }
        return result

    def upsert_records(self, module, records, source="download", batch_token=None):
        """Inserts or updates invoice records in History Log. Returns number of affected records."""
        if not records:
            return 0
        now_iso = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        rows = []
        for rec in records:
            inv = str(rec.get("invoice_number", "")).strip()
            if not inv:
                continue
            dc = str(rec.get("doc_code", "ARI")).strip().upper() or "ARI"
            amt = round(abs(float(rec.get("amount", 0.0) or 0.0)), 2)
            rows.append(
                (
                    module,
                    inv,
                    dc,
                    amt,
                    str(rec.get("doc_date", "") or ""),
                    str(rec.get("branch", "") or ""),
                    str(rec.get("subaccount", "") or ""),
                    str(rec.get("narrative", "") or ""),
                    source,
                    batch_token or "",
                    now_iso,
                )
            )
        if not rows:
            return 0

        ph = self._ph
        placeholders = ", ".join([ph] * 11)
        sql = f"""
            INSERT INTO exported_invoices (
                module, invoice_number, doc_code, amount, doc_date,
                branch, subaccount, narrative, source, batch_token, exported_at
            ) VALUES ({placeholders})
            ON CONFLICT(module, invoice_number, doc_code) DO UPDATE SET
                amount = excluded.amount,
                doc_date = COALESCE(NULLIF(excluded.doc_date, ''), exported_invoices.doc_date),
                branch = COALESCE(NULLIF(excluded.branch, ''), exported_invoices.branch),
                subaccount = COALESCE(NULLIF(excluded.subaccount, ''), exported_invoices.subaccount),
                narrative = COALESCE(NULLIF(excluded.narrative, ''), exported_invoices.narrative),
                source = excluded.source,
                batch_token = excluded.batch_token,
                exported_at = excluded.exported_at
        """
        with self._connect() as conn:
            cur = conn.cursor()
            cur.executemany(sql, rows)
        return len(rows)

    def get_counts_by_module(self):
        counts = {"service": 0, "parts": 0, "sales": 0}
        with self._connect() as conn:
            cur = conn.cursor()
            cur.execute("SELECT module, COUNT(*) FROM exported_invoices GROUP BY module")
            for mod, cnt in cur.fetchall():
                counts[mod] = int(cnt)
        return counts

    def get_module_df(self, module):
        ph = self._ph
        cols = [
            "invoice_number", "doc_code", "amount", "doc_date",
            "branch", "subaccount", "narrative", "source", "exported_at"
        ]
        with self._connect() as conn:
            cur = conn.cursor()
            cur.execute(
                f"""
                SELECT invoice_number, doc_code, amount, doc_date, branch, subaccount, narrative, source, exported_at
                FROM exported_invoices
                WHERE module = {ph}
                ORDER BY exported_at DESC, invoice_number ASC
                """,
                (module,),
            )
            data = cur.fetchall()
        return pd.DataFrame(data, columns=cols)

    def delete_invoice(self, module, invoice_number, doc_code=None):
        ph = self._ph
        with self._connect() as conn:
            cur = conn.cursor()
            if doc_code:
                cur.execute(
                    f"DELETE FROM exported_invoices WHERE module = {ph} AND invoice_number = {ph} AND doc_code = {ph}",
                    (module, invoice_number, doc_code),
                )
            else:
                cur.execute(
                    f"DELETE FROM exported_invoices WHERE module = {ph} AND invoice_number = {ph}",
                    (module, invoice_number),
                )

    def clear_module(self, module):
        ph = self._ph
        with self._connect() as conn:
            cur = conn.cursor()
            cur.execute(f"DELETE FROM exported_invoices WHERE module = {ph}", (module,))


def compute_upload_signature(*file_objs):
    """Computes deterministic hash token from uploaded file names and byte sizes."""
    hasher = hashlib.sha1()
    for fo in file_objs:
        if fo is None:
            continue
        if isinstance(fo, (list, tuple)):
            for item in fo:
                if item is not None:
                    name = getattr(item, "name", str(item))
                    size = getattr(item, "size", 0)
                    hasher.update(f"{name}:{size}|".encode("utf-8", errors="ignore"))
        else:
            name = getattr(fo, "name", str(fo))
            size = getattr(fo, "size", 0)
            hasher.update(f"{name}:{size}|".encode("utf-8", errors="ignore"))
    return hasher.hexdigest()[:16]


def _fmt_date(val):
    if val is None:
        return ""
    if hasattr(val, "strftime"):
        return val.strftime("%Y-%m-%d")
    return str(val).strip()


def _parse_autoline_excel_bytes(raw_bytes, filename):
    """Reads an Autoline output .xlsx (or tabular .xlsx) and extracts {(inv_no, doc_code): meta}."""
    extracted = {}
    wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), read_only=True, data_only=True)
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            continue

        # Detect Autoline standard template (Row 3 has JNLCODE / JNLDOCCODE / TOTALVALUE)
        row3_strs = [str(x or "").strip().upper() for x in (rows[2] if len(rows) > 2 else [])]
        is_autoline_tpl = ("JNLCODE" in row3_strs and "JNLDOCCODE" in row3_strs and "TOTALVALUE" in row3_strs)

        if is_autoline_tpl:
            for r in rows[6:]:
                if not r or len(r) < 10:
                    continue
                doc_code = str(r[5] or "").strip().upper()
                if doc_code not in ("ARI", "ARC", "API", "APC"):
                    continue
                inv_no = str(r[1] or r[0] or (r[12] if len(r) > 12 else "") or "").strip()
                if not inv_no:
                    continue
                try:
                    amt = round(abs(float(r[9] or 0.0)), 2)
                except (TypeError, ValueError):
                    amt = 0.0
                doc_dt = _fmt_date(r[10] if len(r) > 10 else "")
                nar = str(r[13] if len(r) > 13 and r[13] is not None else "").strip()
                sub = str(r[15] if len(r) > 15 and r[15] is not None else "").strip()
                br = str(r[23] if len(r) > 23 and r[23] is not None else "").strip()
                extracted[(inv_no, doc_code)] = {
                    "invoice_number": inv_no,
                    "doc_code": doc_code,
                    "amount": amt,
                    "has_amount": True,
                    "doc_date": doc_dt,
                    "branch": br,
                    "subaccount": sub,
                    "narrative": nar,
                    "source": filename,
                }
        else:
            # Generic table fallback (e.g. exported History Log or Reconcile Excel)
            hdr_idx = None
            for i, r in enumerate(rows[:5]):
                strs = [str(x or "").strip().lower() for x in r]
                if any(k in strs for k in ("invoice_number", "invoice", "jnlcode", "เลขที่บิล", "เลขที่เอกสาร")):
                    hdr_idx = i
                    break
            if hdr_idx is None:
                continue
            hdr = [str(x or "").strip().lower() for x in rows[hdr_idx]]
            col_inv = next((i for i, h in enumerate(hdr) if h in ("invoice_number", "invoice", "jnlcode", "เลขที่บิล", "เลขที่เอกสาร")), None)
            col_amt = next((i for i, h in enumerate(hdr) if h in ("amount", "totalvalue", "total value", "gross", "ยอดเงิน", "ยอดรวม")), None)
            col_dc = next((i for i, h in enumerate(hdr) if h in ("doc_code", "doc code", "jnldoccode", "type")), None)
            col_dt = next((i for i, h in enumerate(hdr) if h in ("doc_date", "docdate", "date", "วันที่")), None)
            col_br = next((i for i, h in enumerate(hdr) if h in ("branch", "srcbranch", "สาขา")), None)
            col_sub = next((i for i, h in enumerate(hdr) if h in ("subaccount", "รหัสลูกหนี้")), None)
            if col_inv is None:
                continue
            for r in rows[hdr_idx + 1:]:
                if not r or col_inv >= len(r):
                    continue
                inv_no = str(r[col_inv] or "").strip()
                if not inv_no or inv_no.lower() in ("nan", "none"):
                    continue
                dc = str(r[col_dc] or "ARI").strip().upper() if (col_dc is not None and col_dc < len(r) and r[col_dc]) else "ARI"
                if dc not in ("ARI", "ARC"):
                    dc = "ARC" if ("SC" in inv_no[:4].upper() or "PC" in inv_no[:4].upper() or "DC" in inv_no[:4].upper() or "CN" in inv_no.upper()) else "ARI"
                try:
                    amt = round(abs(float(r[col_amt] or 0.0)), 2) if (col_amt is not None and col_amt < len(r)) else 0.0
                except (TypeError, ValueError):
                    amt = 0.0
                extracted[(inv_no, dc)] = {
                    "invoice_number": inv_no,
                    "doc_code": dc,
                    "amount": amt,
                    "has_amount": (col_amt is not None and col_amt < len(r) and r[col_amt] is not None),
                    "doc_date": _fmt_date(r[col_dt] if col_dt is not None and col_dt < len(r) else ""),
                    "branch": str(r[col_br] or "").strip() if (col_br is not None and col_br < len(r) and r[col_br] is not None) else "",
                    "subaccount": str(r[col_sub] or "").strip() if (col_sub is not None and col_sub < len(r) and r[col_sub] is not None) else "",
                    "narrative": "",
                    "source": filename,
                }
    return extracted


def _parse_csv_bytes(raw_bytes, filename):
    extracted = {}
    df = None
    for enc in ("utf-8-sig", "utf-8", "cp874", "tis-620"):
        try:
            df = pd.read_csv(io.BytesIO(raw_bytes), encoding=enc, dtype=str)
            break
        except Exception:
            continue
    if df is None or df.empty:
        return extracted
    cols = {str(c).strip().lower(): c for c in df.columns}
    inv_col = next((cols[k] for k in ("invoice_number", "invoice", "jnlcode", "เลขที่บิล", "เลขที่เอกสาร") if k in cols), None)
    if not inv_col:
        return extracted
    amt_col = next((cols[k] for k in ("amount", "totalvalue", "total value", "gross", "total", "ยอดเงิน") if k in cols), None)
    dc_col = next((cols[k] for k in ("doc_code", "doc code", "jnldoccode", "type") if k in cols), None)
    dt_col = next((cols[k] for k in ("doc_date", "docdate", "date") if k in cols), None)
    br_col = next((cols[k] for k in ("branch", "srcbranch") if k in cols), None)
    sub_col = next((cols[k] for k in ("subaccount",) if k in cols), None)

    for _, row in df.iterrows():
        inv_no = str(row.get(inv_col, "") or "").strip()
        if not inv_no or inv_no.lower() in ("nan", "none"):
            continue
        dc = str(row.get(dc_col, "ARI") or "ARI").strip().upper() if dc_col else ""
        if dc not in ("ARI", "ARC"):
            dc = "ARC" if ("SC" in inv_no[:4].upper() or "PC" in inv_no[:4].upper() or "DC" in inv_no[:4].upper() or "CN" in inv_no.upper()) else "ARI"
        try:
            amt = round(abs(float(str(row.get(amt_col, 0) or 0).replace(",", ""))), 2) if amt_col else 0.0
        except (TypeError, ValueError):
            amt = 0.0
        extracted[(inv_no, dc)] = {
            "invoice_number": inv_no,
            "doc_code": dc,
            "amount": amt,
            "has_amount": bool(amt_col and str(row.get(amt_col, "") or "").strip()),
            "doc_date": str(row.get(dt_col, "") or "").strip() if dt_col else "",
            "branch": str(row.get(br_col, "") or "").strip() if br_col else "",
            "subaccount": str(row.get(sub_col, "") or "").strip() if sub_col else "",
            "narrative": "",
            "source": filename,
        }
    return extracted


def parse_previous_autoline_files(uploaded_files):
    """Parses uploaded .xlsx / .xls / .csv / .zip previous Autoline files into {(inv_no, doc_code): meta}."""
    combined = {}
    if not uploaded_files:
        return combined

    for fobj in uploaded_files:
        if fobj is None:
            continue
        fname = getattr(fobj, "name", "uploaded")
        if hasattr(fobj, "seek"):
            fobj.seek(0)
        raw = fobj.read()
        if hasattr(fobj, "seek"):
            fobj.seek(0)

        lower = fname.lower()
        try:
            if lower.endswith(".zip"):
                with zipfile.ZipFile(io.BytesIO(raw)) as zf:
                    for inner in zf.namelist():
                        if inner.lower().endswith((".xlsx", ".xlsm")) and not os.path.basename(inner).startswith("~$"):
                            combined.update(_parse_autoline_excel_bytes(zf.read(inner), f"{fname}:{os.path.basename(inner)}"))
                        elif inner.lower().endswith(".csv"):
                            combined.update(_parse_csv_bytes(zf.read(inner), f"{fname}:{os.path.basename(inner)}"))
            elif lower.endswith((".xlsx", ".xlsm")):
                combined.update(_parse_autoline_excel_bytes(raw, fname))
            elif lower.endswith(".csv"):
                combined.update(_parse_csv_bytes(raw, fname))
        except Exception:
            continue
    return combined


def split_rows_into_doc_blocks(rows_to_write):
    """Splits Autoline row dicts into [(header_meta, block_rows_without_trailing_blank)]."""
    blocks = []
    cur = []
    for r in rows_to_write:
        if r.get("type") == "HEADER":
            if cur:
                while cur and cur[-1].get("type") == "BLANK":
                    cur.pop()
                blocks.append((_extract_header_meta(cur[0]), cur))
                cur = []
            cur.append(r)
        elif cur:
            cur.append(r)
    if cur:
        while cur and cur[-1].get("type") == "BLANK":
            cur.pop()
        blocks.append((_extract_header_meta(cur[0]), cur))
    return blocks


def _extract_header_meta(hdr):
    inv_no = str(hdr.get("B") or hdr.get("A") or hdr.get("M") or "").strip()
    doc_code = str(hdr.get("F") or "ARI").strip().upper()
    try:
        amount = round(abs(float(hdr.get("J") or 0.0)), 2)
    except (TypeError, ValueError):
        amount = 0.0
    try:
        tax = round(abs(float(hdr.get("I") or 0.0)), 2)
    except (TypeError, ValueError):
        tax = 0.0
    return {
        "invoice_number": inv_no,
        "doc_code": doc_code,
        "amount": amount,
        "tax": tax,
        "doc_date": _fmt_date(hdr.get("K")),
        "branch": str(hdr.get("X") or "0001").strip(),
        "subaccount": str(hdr.get("P") or "").strip(),
        "narrative": str(hdr.get("N") or "").strip(),
    }


def extract_invoice_records(rows_to_write):
    """Extracts metadata list for every document block in rows_to_write."""
    return [meta for meta, _ in split_rows_into_doc_blocks(rows_to_write)]


def _reassemble_blocks(kept_blocks):
    """Rebuilds rows_to_write from kept blocks with sequential JNLBATCH (Col D) 1..N."""
    rows = []
    for idx, (_, blk) in enumerate(kept_blocks, 1):
        for r in blk:
            rc = dict(r)
            if rc.get("type") in ("HEADER", "ITEM", "DETAIL"):
                rc["D"] = idx
            rows.append(rc)
        rows.append({"type": "BLANK"})
    if rows and rows[-1].get("type") == "BLANK":
        rows.pop()
    return rows


def run_dedup_and_reconcile(rows_to_write, history_map, uploaded_prev_map, include_changed=False, amount_tol=0.01):
    """
    Compares each document block in rows_to_write against:
      1) In-file duplicates (same (invoice_number, doc_code) in current batch)
      2) Merged baseline = uploaded_prev_map overriding/supplementing history_map
    Returns dict with kept_blocks, kept_rows, kept_keys, and audit DataFrames.
    """
    merged_prev = dict(history_map or {})
    if uploaded_prev_map:
        merged_prev.update(uploaded_prev_map)

    blocks = split_rows_into_doc_blocks(rows_to_write)
    seen_in_file = set()

    kept_blocks = []
    new_recs = []
    skipped_recs = []
    changed_recs = []
    in_file_dup_recs = []

    for blk_idx, (meta, blk) in enumerate(blocks):
        inv = meta["invoice_number"]
        dc = meta["doc_code"]
        amt = meta["amount"]
        key = (inv, dc)

        if key in seen_in_file:
            in_file_dup_recs.append({
                "Invoice": inv,
                "Doc Code": dc,
                "Date": meta["doc_date"],
                "Branch": meta["branch"],
                "Amount": amt,
                "Subaccount": meta["subaccount"],
                "Reason": "เลขที่เอกสารซ้ำภายในไฟล์เดียวกัน (ตัดออก)",
            })
            continue
        seen_in_file.add(key)

        prev = merged_prev.get(key)
        # Fallback match if source file omitted ARI vs ARC distinction and only stored one
        if prev is None and amt == 0.0:
            pass
        if prev is not None:
            prev_amt = round(float(prev.get("amount", 0.0) or 0.0), 2)
            has_amt = prev.get("has_amount", True)
            diff = round(amt - prev_amt, 2)
            if (not has_amt) or abs(diff) <= amount_tol:
                skipped_recs.append({
                    "Invoice": inv,
                    "Doc Code": dc,
                    "Date": meta["doc_date"],
                    "Branch": meta["branch"],
                    "Amount": amt,
                    "Prev Amount": prev_amt,
                    "Subaccount": meta["subaccount"],
                    "Matched From": prev.get("source", "history_log"),
                    "Exported At": prev.get("exported_at", "") or prev.get("doc_date", ""),
                })
                continue
            else:
                changed_row = {
                    "Invoice": inv,
                    "Doc Code": dc,
                    "Date": meta["doc_date"],
                    "Branch": meta["branch"],
                    "Prev Amount": prev_amt,
                    "New Amount": amt,
                    "Diff": diff,
                    "Subaccount": meta["subaccount"],
                    "Matched From": prev.get("source", "history_log"),
                    "Action": "รวม Export รอบนี้" if include_changed else "พักไว้ตรวจสอบ (ยังไม่ Export)",
                }
                changed_recs.append(changed_row)
                if not include_changed:
                    continue
                kept_blocks.append((blk_idx, meta, blk))
                new_recs.append({
                    "Invoice": inv,
                    "Doc Code": dc,
                    "Date": meta["doc_date"],
                    "Branch": meta["branch"],
                    "Amount": amt,
                    "Subaccount": meta["subaccount"],
                    "Status": "Amount Changed (Included)",
                })
        else:
            kept_blocks.append((blk_idx, meta, blk))
            new_recs.append({
                "Invoice": inv,
                "Doc Code": dc,
                "Date": meta["doc_date"],
                "Branch": meta["branch"],
                "Amount": amt,
                "Subaccount": meta["subaccount"],
                "Status": "New / Backdated",
            })

    kept_rows = _reassemble_blocks([(m, b) for _, m, b in kept_blocks])
    kept_blk_indices = {idx for idx, _, _ in kept_blocks}
    kept_keys = {(m["invoice_number"], m["doc_code"]) for _, m, _ in kept_blocks}

    return {
        "total_input_docs": len(blocks),
        "kept_count": len(kept_blocks),
        "skipped_count": len(skipped_recs),
        "changed_count": len(changed_recs),
        "in_file_dup_count": len(in_file_dup_recs),
        "kept_rows": kept_rows,
        "kept_blk_indices": kept_blk_indices,
        "kept_keys": kept_keys,
        "kept_records": [m for _, m, _ in kept_blocks],
        "new_df": pd.DataFrame(new_recs),
        "skipped_df": pd.DataFrame(skipped_recs),
        "changed_df": pd.DataFrame(changed_recs),
        "in_file_dup_df": pd.DataFrame(in_file_dup_recs),
    }


def recompute_aftersales_stats_and_preview(kept_rows, orig_preview_df, kept_keys, split_branch_fn, cogs_gl="51211006"):
    """Recomputes summary_stats & filtered preview_df for Service and Parts after dedup."""
    blocks = split_rows_into_doc_blocks(kept_rows)
    count_inv = 0
    count_cn = 0
    inv_rev = inv_tax = inv_ar = 0.0
    cn_rev = cn_tax = cn_ar = 0.0
    total_debit = total_credit = total_cogs = 0.0
    unbalanced_docs = []

    for meta, blk in blocks:
        is_cn = meta["doc_code"] == "ARC"
        tax = meta["tax"]
        ar = meta["amount"]
        rev = round(ar - tax, 2)
        if is_cn:
            count_cn += 1
            cn_rev += rev
            cn_tax += tax
            cn_ar += ar
        else:
            count_inv += 1
            inv_rev += rev
            inv_tax += tax
            inv_ar += ar

        b_dr = b_cr = 0.0
        for r in blk:
            if r.get("type") != "ITEM":
                continue
            dr = float(r.get("M") or 0.0)
            cr = float(r.get("N") or 0.0)
            b_dr += dr
            b_cr += cr
            if str(r.get("K") or "").strip() == str(cogs_gl):
                total_cogs += (cr if is_cn else dr)
        total_debit += b_dr
        total_credit += b_cr
        exp_diff = -tax if is_cn else tax
        if abs((b_dr - b_cr) - exp_diff) >= 0.05:
            unbalanced_docs.append(meta["invoice_number"])

    if orig_preview_df is not None and not orig_preview_df.empty and "Invoice" in orig_preview_df.columns:
        kept_inv_only = {inv for inv, _ in kept_keys}
        # Map Invoice -> kept batch numbers from kept_rows
        inv_batch_map = {m["invoice_number"]: idx for idx, (m, _) in enumerate(blocks, 1)}
        seen_first = set()
        # Keep rows whose Invoice is in kept_keys; if in-file duplicate invoice existed, keep first batch block only
        keep_mask = []
        last_inv = None
        last_batch = None
        skip_dup = False
        for _, prow in orig_preview_df.iterrows():
            inv = str(prow.get("Invoice", "")).strip()
            bat = prow.get("Batch")
            if inv != last_inv or bat != last_batch:
                last_inv = inv
                last_batch = bat
                skip_dup = (inv not in kept_inv_only) or (inv in seen_first)
                if not skip_dup:
                    seen_first.add(inv)
            keep_mask.append(not skip_dup)
        filtered_preview = orig_preview_df[keep_mask].copy()
        if not filtered_preview.empty and "Batch" in filtered_preview.columns:
            filtered_preview["Batch"] = filtered_preview["Invoice"].astype(str).str.strip().map(inv_batch_map).fillna(filtered_preview["Batch"])
    else:
        filtered_preview = pd.DataFrame()

    stats = {
        "total_documents": len(blocks),
        "count_inv": count_inv,
        "count_cn": count_cn,
        "total_debit": round(total_debit, 2),
        "total_credit": round(total_credit, 2),
        "total_parts_cogs": round(total_cogs, 2),
        "net_revenue": round(inv_rev - cn_rev, 2),
        "net_tax": round(inv_tax - cn_tax, 2),
        "net_ar": round(inv_ar - cn_ar, 2),
        "inv_revenue": round(inv_rev, 2),
        "inv_tax": round(inv_tax, 2),
        "inv_ar": round(inv_ar, 2),
        "cn_revenue": round(cn_rev, 2),
        "cn_tax": round(cn_tax, 2),
        "cn_ar": round(cn_ar, 2),
        "is_balanced": len(unbalanced_docs) == 0,
        "unbalanced_count": len(unbalanced_docs),
        "difference": round(abs((total_debit - total_credit) - (inv_tax - cn_tax)), 2),
        "by_branch": split_branch_fn(kept_rows),
    }
    return stats, filtered_preview


def recompute_sales_stats_and_preview(kept_rows, kept_blk_indices, orig_stats, orig_preview_df):
    """Recomputes Vehicle Sales summary_stats (by_branch, by_doc_type, category_counts, missing_df) after dedup."""
    blocks = split_rows_into_doc_blocks(kept_rows)
    if orig_preview_df is not None and not orig_preview_df.empty:
        valid_indices = [i for i in sorted(kept_blk_indices) if i < len(orig_preview_df)]
        filtered_preview = orig_preview_df.iloc[valid_indices].copy().reset_index(drop=True)
    else:
        filtered_preview = pd.DataFrame()

    # Map original block index -> doc_group & vehicle cost
    total_debit = total_credit = total_tax = total_cost = 0.0
    matched_cost_count = 0
    cat_counts = defaultdict(int)
    cat_values = defaultdict(float)

    branch_blocks = defaultdict(list)
    branch_previews = defaultdict(list)
    branch_totals = defaultdict(lambda: {"debit": 0.0, "credit": 0.0, "tax": 0.0, "cost": 0.0, "matched_cost": 0})

    dt_blocks = defaultdict(list)
    dt_previews = defaultdict(list)
    dt_totals = defaultdict(lambda: {"debit": 0.0, "credit": 0.0, "tax": 0.0, "cost": 0.0, "matched_cost": 0})

    for new_idx, (meta, blk) in enumerate(blocks):
        prow = filtered_preview.iloc[new_idx].to_dict() if new_idx < len(filtered_preview) else {}
        inv = meta["invoice_number"]
        br = meta["branch"]
        cat_label = str(prow.get("Category", "") or "")
        vc = float(prow.get("Vehicle Cost", 0.0) or 0.0)
        net_v = float(prow.get("Net", 0.0) or 0.0)
        tax_v = meta["tax"]

        if cat_label == "ใบตั้งหนี้ส่งมอบรถ (DN)":
            dg = "0XDN"
        elif re.match(r"^\d{2}WG", inv, re.IGNORECASE):
            dg = "0XWG"
        else:
            dg = "0XD"

        b_dr = b_cr = 0.0
        for r in blk:
            if r.get("type") in ("ITEM", "DETAIL"):
                b_dr += float(r.get("M") or 0.0)
                b_cr += float(r.get("N") or 0.0)

        total_debit += b_dr
        total_credit += b_cr
        total_tax += tax_v
        if vc > 0:
            total_cost += vc
            matched_cost_count += 1
        if cat_label:
            cat_counts[cat_label] += 1
            cat_values[cat_label] += net_v

        branch_blocks[br].append((meta, blk))
        br_prow = dict(prow)
        br_prow["Batch"] = len(branch_blocks[br])
        branch_previews[br].append(br_prow)
        branch_totals[br]["debit"] += b_dr
        branch_totals[br]["credit"] += b_cr
        branch_totals[br]["tax"] += tax_v
        if vc > 0:
            branch_totals[br]["cost"] += vc
            branch_totals[br]["matched_cost"] += 1

        dt_blocks[dg].append((meta, blk))
        dt_prow = dict(prow)
        dt_prow["Batch"] = len(dt_blocks[dg])
        dt_previews[dg].append(dt_prow)
        dt_totals[dg]["debit"] += b_dr
        dt_totals[dg]["credit"] += b_cr
        dt_totals[dg]["tax"] += tax_v
        if vc > 0:
            dt_totals[dg]["cost"] += vc
            dt_totals[dg]["matched_cost"] += 1

    if not filtered_preview.empty and "Batch" in filtered_preview.columns:
        filtered_preview["Batch"] = list(range(1, len(filtered_preview) + 1))

    by_branch = {}
    for br in sorted(branch_blocks.keys()):
        bt = branch_totals[br]
        by_branch[br] = {
            "branch": br,
            "rows": _reassemble_blocks(branch_blocks[br]),
            "total_invoices": len(branch_blocks[br]),
            "total_batches": len(branch_blocks[br]),
            "total_debit": round(bt["debit"], 2),
            "total_credit": round(bt["credit"], 2),
            "total_tax": round(bt["tax"], 2),
            "total_vehicle_cost": round(bt["cost"], 2),
            "matched_cost_count": bt["matched_cost"],
            "preview": pd.DataFrame(branch_previews[br]),
        }

    by_doc_type = {}
    for dg in ["0XD", "0XWG", "0XDN"]:
        if dt_blocks[dg]:
            dt_t = dt_totals[dg]
            by_doc_type[dg] = {
                "doc_type": dg,
                "rows": _reassemble_blocks(dt_blocks[dg]),
                "total_invoices": len(dt_blocks[dg]),
                "total_batches": len(dt_blocks[dg]),
                "total_debit": round(dt_t["debit"], 2),
                "total_credit": round(dt_t["credit"], 2),
                "total_tax": round(dt_t["tax"], 2),
                "total_vehicle_cost": round(dt_t["cost"], 2),
                "matched_cost_count": dt_t["matched_cost"],
                "preview": pd.DataFrame(dt_previews[dg]),
            }

    kept_inv_set = {m["invoice_number"] for m, _ in blocks}
    orig_missing = orig_stats.get("missing_records", []) if orig_stats else []
    kept_missing = [mr for mr in orig_missing if str(mr.get("Invoice", "")).strip() in kept_inv_set]

    # Preserve original category ordering where possible
    orig_cats = list((orig_stats or {}).get("category_counts", {}).keys())
    final_cat_counts = {k: cat_counts.get(k, 0) for k in orig_cats}
    final_cat_values = {k: round(cat_values.get(k, 0.0), 2) for k in orig_cats}
    for k, v in cat_counts.items():
        if k not in final_cat_counts:
            final_cat_counts[k] = v
            final_cat_values[k] = round(cat_values[k], 2)

    stats = {
        "total_invoices": len(blocks),
        "total_batches": len(blocks),
        "total_debit": round(total_debit, 2),
        "total_credit": round(total_credit, 2),
        "total_tax": round(total_tax, 2),
        "total_vehicle_cost": round(total_cost, 2),
        "matched_cost_count": matched_cost_count,
        "unmatched_gl_count": (orig_stats or {}).get("unmatched_gl_count", 0),
        "category_counts": final_cat_counts,
        "category_values": final_cat_values,
        "by_branch": by_branch,
        "by_doc_type": by_doc_type,
        "missing_records": kept_missing,
        "missing_count": len(kept_missing),
        "missing_df": pd.DataFrame(kept_missing),
    }
    return stats, filtered_preview


def generate_reconcile_excel(reconcile_result):
    """Generates a multi-sheet Excel audit report for Month-End Reconciliation."""
    buf = io.BytesIO()
    summary_df = pd.DataFrame([
        {"Metric": "เอกสารทั้งหมดในไฟล์รอบนี้ (Input Docs)", "Count": reconcile_result["total_input_docs"]},
        {"Metric": "เอกสารใหม่ / คีย์ย้อนหลัง ที่ต้อง Export (New / To Export)", "Count": reconcile_result["kept_count"]},
        {"Metric": "เอกสารที่ตัดออกเพราะเคยเข้าแล้ว (Already Exported & Same Amount)", "Count": reconcile_result["skipped_count"]},
        {"Metric": "เอกสารที่เลขซ้ำแต่ยอดเงินเปลี่ยน (Amount Changed)", "Count": reconcile_result["changed_count"]},
        {"Metric": "เอกสารที่เลขซ้ำภายในไฟล์เดียวกัน (In-File Duplicate)", "Count": reconcile_result["in_file_dup_count"]},
    ])
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        summary_df.to_excel(writer, index=False, sheet_name="Summary")
        (reconcile_result["new_df"] if not reconcile_result["new_df"].empty else pd.DataFrame(columns=["Invoice", "Doc Code", "Date", "Branch", "Amount", "Subaccount", "Status"])).to_excel(
            writer, index=False, sheet_name="To_Export_New"
        )
        (reconcile_result["skipped_df"] if not reconcile_result["skipped_df"].empty else pd.DataFrame(columns=["Invoice", "Doc Code", "Date", "Branch", "Amount", "Prev Amount", "Matched From"])).to_excel(
            writer, index=False, sheet_name="Skipped_Already_Exported"
        )
        (reconcile_result["changed_df"] if not reconcile_result["changed_df"].empty else pd.DataFrame(columns=["Invoice", "Doc Code", "Date", "Branch", "Prev Amount", "New Amount", "Diff", "Action"])).to_excel(
            writer, index=False, sheet_name="Amount_Changed_Warning"
        )
    buf.seek(0)
    return buf
