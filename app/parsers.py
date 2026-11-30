from __future__ import annotations

import csv
import io
import os
import re
from datetime import datetime, date
from typing import Any

import openpyxl
import xlrd


def _parse_number(val: Any) -> float | None:
    if val is None:
        return None
    if isinstance(val, (int, float)):
        return round(float(val), 2)
    s = str(val).strip()
    if not s:
        return None
    s = s.replace(",", "").replace("₹", "").replace("INR", "").strip()
    # Handle parentheses for negative
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg = True
        s = s[1:-1].strip()
    try:
        num = round(float(s), 2)
        return -num if neg else num
    except ValueError:
        return None


def _parse_date(val: Any) -> tuple[str | None, str]:
    """Return (YYYY-MM-DD, original_display_str)."""
    if val is None:
        return None, ""
    if isinstance(val, datetime):
        return val.strftime("%Y-%m-%d"), val.strftime("%d/%m/%Y")
    if isinstance(val, date):
        return val.strftime("%Y-%m-%d"), val.strftime("%d/%m/%Y")
    s = str(val).strip()
    if not s:
        return None, ""
    date_part = s.split()[0]
    for fmt in (
        "%d/%m/%Y",
        "%d-%m-%Y",
        "%Y-%m-%d",
        "%Y/%m/%d",
        "%d-%b-%Y",
        "%d-%b-%y",
        "%d/%m/%y",
        "%m/%d/%Y",
    ):
        try:
            dt = datetime.strptime(date_part, fmt)
            return dt.strftime("%Y-%m-%d"), s
        except ValueError:
            continue
    return None, s


def extract_bank_party_hint(desc: str) -> str:
    """Extract a clean human-readable counterparty hint from HDFC bank narrations."""
    if not desc:
        return ""
    d = desc.strip()
    # UPI-ACCT-HANDLE-REF-REMARK
    if d.upper().startswith("UPI-"):
        parts = d.split("-")
        # Find email/VPA token or non-numeric name
        if len(parts) >= 3:
            # e.g., UPI-RAJEEV KUMAR GUPTA-8527664507@axl-... or UPI-501001...-makraniviresh-1@okhdfcbank-...
            p1 = parts[1].strip()
            p2 = parts[2].strip()
            if not p1.isdigit() and "@" not in p1 and len(p1) > 2:
                return p1
            # extract handle before @
            for p in parts[1:]:
                if "@" in p:
                    handle = p.split("@")[0]
                    # if handle isn't pure phone digits, clean it
                    if not handle.isdigit():
                        return handle
            # fallback to remark at end if meaningful
            last = parts[-1].strip()
            if last and last.upper() not in ("UPI", "PAYMENT FROM PHONEPE", "PAID VIA CRED"):
                return last
            return p2
    # NEFT Cr-IFSC-PARTY-BENEFICIARY-REF
    if d.upper().startswith(("NEFT CR-", "NEFT DR-", "RTGS CR-", "RTGS DR-")):
        parts = d.split("-")
        if len(parts) >= 3:
            return parts[2].strip()
    # IMPS-REF-PARTY-BANK-...
    if d.upper().startswith("IMPS-"):
        parts = d.split("-")
        if len(parts) >= 3:
            return parts[2].strip()
    # A2AINT01 - HDFC... - C... - ... - ACCT - NAME
    if d.upper().startswith(("A2AINT", "DOMNEFT", "DOMRTGS", "FT -")):
        parts = [p.strip() for p in d.split("-") if p.strip()]
        if parts:
            last = parts[-1]
            if not last.isdigit():
                return last
    # 50200053490292-TPT-BILL PAYMENT-SHWETA ENTERPRISE
    if "-TPT-" in d.upper():
        return d.split("-")[-1].strip()
    if "UPI SETTLEMENT" in d.upper():
        return "UPI Settlement Batch"
    if "MULTIPLE PAYEES" in d.upper():
        return "Multiple Payees Batch"
    if d.upper().startswith(("CBDT/", "GST/", "EPI-")):
        return d.split("/")[0].split("_")[0].strip()
    return d[:48]


def _load_grid_from_bytes(filename: str, content: bytes) -> list[list[Any]]:
    """Read any spreadsheet (.xls BIFF8, .xlsx OpenXML even if named .xls, or .csv) into a 2D list."""
    head = content[:8]
    # OpenXML zip (xlsx)
    if head[:4] == b"PK\x03\x04":
        wb = openpyxl.load_workbook(io.BytesIO(content), data_only=True)
        ws = wb.active
        rows = []
        for row in ws.iter_rows(values_only=True):
            rows.append(list(row))
        return rows
    # OLE2 BIFF8 (.xls)
    if head[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        wb = xlrd.open_workbook(file_contents=content)
        ws = wb.sheet_by_index(0)
        rows = []
        for r in range(ws.nrows):
            row_vals = []
            for c in range(ws.ncols):
                cell = ws.cell(r, c)
                if cell.ctype == xlrd.XL_CELL_DATE:
                    dt_tuple = xlrd.xldate_as_tuple(cell.value, wb.datemode)
                    row_vals.append(datetime(*dt_tuple))
                else:
                    row_vals.append(cell.value)
            rows.append(row_vals)
        return rows
    # CSV / TSV fallback
    text = content.decode("utf-8-sig", errors="replace")
    sample = text[:4096]
    delimiter = "\t" if sample.count("\t") > sample.count(",") else ","
    reader = csv.reader(io.StringIO(text), delimiter=delimiter)
    return [list(r) for r in reader]


def parse_bank_statement(filename: str, content: bytes, id_prefix: str = "BK") -> dict[str, Any]:
    rows = _load_grid_from_bytes(filename, content)
    meta: dict[str, Any] = {
        "file": os.path.basename(filename),
        "account_no": "",
        "customer_name": "",
        "currency": "INR",
        "opening_balance": None,
        "closing_balance": None,
        "from_date": None,
        "to_date": None,
        "declared_debit_count": None,
        "declared_credit_count": None,
        "declared_debit_amount": None,
        "declared_credit_amount": None,
    }

    header_idx = None
    col_map: dict[str, int] = {}

    for i, row in enumerate(rows[:40]):
        cells = [str(c).strip() if c is not None else "" for c in row]
        low = [c.lower() for c in cells]
        if len(cells) >= 2:
            k = low[0]
            v = row[1] if len(row) > 1 else None
            if k == "account number":
                meta["account_no"] = str(v or "").strip()
            elif k == "customer name":
                meta["customer_name"] = str(v or "").strip()
            elif k == "account currency":
                meta["currency"] = str(v or "INR").strip()
            elif k == "opening balance":
                meta["opening_balance"] = _parse_number(v)
            elif k == "closing balance":
                meta["closing_balance"] = _parse_number(v)
            elif k == "from date":
                meta["from_date"] = _parse_date(v)[0]
            elif k == "to date":
                meta["to_date"] = _parse_date(v)[0]
            elif k == "total debit count":
                meta["declared_debit_count"] = int(float(v)) if v not in (None, "") else None
            elif k == "total credit count":
                meta["declared_credit_count"] = int(float(v)) if v not in (None, "") else None
            elif k == "total debit amount":
                meta["declared_debit_amount"] = _parse_number(v)
            elif k == "total credit amount":
                meta["declared_credit_amount"] = _parse_number(v)

        # Detect table header row
        has_date = any("date" in c for c in low)
        has_desc = any(any(w in c for w in ("description", "narration", "particulars", "remarks")) for c in low)
        has_amt = any(any(w in c for w in ("amount", "debit", "withdrawal", "credit", "deposit")) for c in low)
        if has_date and (has_desc or has_amt):
            # Avoid matching "From Date"
            if len([c for c in low if c]) >= 4:
                header_idx = i
                for ci, cname in enumerate(low):
                    if not cname:
                        continue
                    if "transaction date" in cname or (cname == "date" and "date" not in col_map):
                        col_map["date"] = ci
                    elif "value date" in cname:
                        col_map["value_date"] = ci
                    elif any(w in cname for w in ("description", "narration", "particulars", "remarks")):
                        col_map["desc"] = ci
                    elif "debit / credit" in cname or cname in ("dr/cr", "dc", "type", "d/c"):
                        col_map["dc"] = ci
                    elif "transaction amount" in cname or cname == "amount":
                        col_map["amount"] = ci
                    elif any(w in cname for w in ("withdrawal", "debit")):
                        col_map["debit"] = ci
                    elif any(w in cname for w in ("deposit", "credit")):
                        col_map["credit"] = ci
                    elif "reference" in cname or "ref" in cname or "chq" in cname or "cheque" in cname:
                        col_map["ref"] = ci
                    elif "branch" in cname:
                        col_map["branch"] = ci
                    elif "balance" in cname:
                        col_map["balance"] = ci
                break

    if header_idx is None:
        raise ValueError(f"Could not detect bank statement table header in '{filename}'")

    txs: list[dict[str, Any]] = []
    for r_idx in range(header_idx + 1, len(rows)):
        row = rows[r_idx]
        if not row or all(c is None or str(c).strip() == "" for c in row):
            continue

        def get_col(key: str) -> Any:
            idx = col_map.get(key)
            if idx is None or idx >= len(row):
                return None
            return row[idx]

        d_iso, d_raw = _parse_date(get_col("date"))
        if not d_iso:
            continue

        desc = str(get_col("desc") or "").strip()
        ref = str(get_col("ref") or "").strip()
        v_date, _ = _parse_date(get_col("value_date"))
        branch_info = str(get_col("branch") or "").strip()
        bal = _parse_number(get_col("balance"))

        dc = None
        amt = None
        if "amount" in col_map and "dc" in col_map:
            amt = _parse_number(get_col("amount"))
            dc_raw = str(get_col("dc") or "").strip().upper()
            if dc_raw in ("C", "CR", "CREDIT"):
                dc = "C"
            elif dc_raw in ("D", "DR", "DEBIT"):
                dc = "D"
        else:
            deb = _parse_number(get_col("debit"))
            cred = _parse_number(get_col("credit"))
            if cred and cred > 0:
                amt = cred
                dc = "C"
            elif deb and deb > 0:
                amt = deb
                dc = "D"

        if amt is None or amt <= 0 or dc not in ("C", "D"):
            continue

        txs.append(
            {
                "id": f"{id_prefix}-{len(txs) + 1:05d}",
                "source_file": meta["file"],
                "row_num": r_idx + 1,
                "date": d_iso,
                "timestamp": d_raw,
                "value_date": v_date or d_iso,
                "description": desc,
                "party_hint": extract_bank_party_hint(desc),
                "amount": round(amt, 2),
                "dc": dc,
                "ref_no": ref,
                "branch_info": branch_info,
                "running_balance": bal,
            }
        )

    # Infer date range / balances if missing (e.g., generic CSV)
    if txs:
        dates = [t["date"] for t in txs]
        if not meta["from_date"]:
            meta["from_date"] = min(dates)
        if not meta["to_date"]:
            meta["to_date"] = max(dates)

    return {"meta": meta, "transactions": txs}


def _infer_branch_name(rows: list[list[Any]], filename: str) -> str:
    if rows and rows[0] and rows[0][0]:
        line1 = str(rows[0][0]).strip()
        # e.g., "Drive Trucking Pvt. Ltd. - 2025-2026 - HAZIRA"
        if " - " in line1:
            candidate = line1.split(" - ")[-1].strip()
            if candidate and len(candidate) <= 32:
                return candidate.upper()
    stem = os.path.splitext(os.path.basename(filename))[0]
    return stem.strip().upper()


def parse_book_ledger(filename: str, content: bytes, id_prefix: str = "BO") -> dict[str, Any]:
    rows = _load_grid_from_bytes(filename, content)
    branch_name = _infer_branch_name(rows, filename)
    meta: dict[str, Any] = {
        "file": os.path.basename(filename),
        "branch": branch_name,
        "account_label": "",
        "period": "",
        "opening_balance_signed": 0.0,  # Positive = Dr (Asset), Negative = Cr
        "opening_balance_abs": 0.0,
        "opening_drcr": "Dr",
        "closing_balance_signed": 0.0,
        "closing_balance_abs": 0.0,
        "closing_drcr": "Dr",
    }

    # Inspect header metadata
    header_idx = None
    col_map: dict[str, int] = {}
    for i, row in enumerate(rows[:30]):
        cells = [str(c).strip() if c is not None else "" for c in row]
        low = [c.lower() for c in cells]
        if cells and "a/c no" in low[0]:
            meta["account_label"] = cells[0]
        if cells and " to " in low[0] and any(m in low[0] for m in ("apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec", "jan", "feb", "mar", "202")):
            meta["period"] = cells[0]

        if "date" in low and any(w in low for w in ("particulars", "party", "ledger", "description")) and ("debit" in low or "credit" in low):
            header_idx = i
            for ci, cname in enumerate(low):
                if not cname:
                    continue
                if cname == "date":
                    col_map["date"] = ci
                elif cname in ("particulars", "party", "ledger", "description", "account"):
                    col_map["particulars"] = ci
                elif "vch type" in cname or "voucher type" in cname:
                    col_map["vch_type"] = ci
                elif "vch no" in cname or "voucher no" in cname or "vch. no" in cname:
                    col_map["vch_no"] = ci
                elif cname == "debit":
                    col_map["debit"] = ci
                elif cname == "credit":
                    col_map["credit"] = ci
                elif cname == "branch":
                    col_map["branch"] = ci
            break

    if header_idx is None:
        raise ValueError(f"Could not detect book ledger table header in '{filename}'")

    # In Tally exports:
    # Col 0 = Date, Col 1 = Dr/Cr indicator (contra tag), Col 2 = Ledger Name / Particulars,
    # Col 5 = Vch Type, Col 6 = Vch No, Col 7 = Debit, Col 8 = Credit
    is_tally = (
        col_map.get("date") == 0
        and col_map.get("particulars") == 1
        and col_map.get("debit", -1) >= 7
    )

    txs: list[dict[str, Any]] = []
    cur_tx: dict[str, Any] | None = None

    for r_idx in range(header_idx + 1, len(rows)):
        row = rows[r_idx]
        if not row or all(c is None or str(c).strip() == "" for c in row):
            continue

        if is_tally:
            dt_raw = row[0] if len(row) > 0 else None
            tag = str(row[1] or "").strip() if len(row) > 1 else ""
            part = str(row[2] or "").strip() if len(row) > 2 else ""
            vtype = str(row[5] or "").strip() if len(row) > 5 else ""
            vno = str(row[6] or "").strip() if len(row) > 6 else ""
            deb = _parse_number(row[7] if len(row) > 7 else None) or 0.0
            cred = _parse_number(row[8] if len(row) > 8 else None) or 0.0

            if part == "Opening Balance":
                # In Tally: if amount is in Debit col -> positive Dr opening; if in Credit col -> negative Cr opening
                if deb > 0:
                    meta["opening_balance_signed"] = round(deb, 2)
                    meta["opening_balance_abs"] = round(deb, 2)
                    meta["opening_drcr"] = "Dr"
                elif cred > 0:
                    meta["opening_balance_signed"] = round(-cred, 2)
                    meta["opening_balance_abs"] = round(cred, 2)
                    meta["opening_drcr"] = "Cr"
                continue

            if part == "Closing Balance":
                # Note: Tally puts Closing Balance in column 5 (Cr) or column 8 (Dr) depending on sign!
                # Specifically: in HAZIRA, tag='Cr', col 5=96984418.75; in PALSANA/VALSAD, tag='Dr', col 8=44948196.78
                bal_candidates = [_parse_number(c) for c in row[3:] if _parse_number(c) is not None]
                bal_val = bal_candidates[0] if bal_candidates else 0.0
                if tag == "Cr":
                    meta["closing_balance_signed"] = round(-bal_val, 2)
                    meta["closing_balance_abs"] = round(bal_val, 2)
                    meta["closing_drcr"] = "Cr"
                else:
                    meta["closing_balance_signed"] = round(bal_val, 2)
                    meta["closing_balance_abs"] = round(bal_val, 2)
                    meta["closing_drcr"] = "Dr"
                continue

            d_iso, _ = _parse_date(dt_raw)
            if d_iso:
                if deb <= 0 and cred <= 0:
                    continue
                side = "C" if deb > 0 else "D"
                amt = round(deb if deb > 0 else cred, 2)
                cur_tx = {
                    "id": f"{id_prefix}-{len(txs) + 1:05d}",
                    "branch": branch_name,
                    "source_file": meta["file"],
                    "row_num": r_idx + 1,
                    "date": d_iso,
                    "particulars": part,
                    "vch_type": vtype,
                    "vch_no": vno,
                    "debit": round(deb, 2),
                    "credit": round(cred, 2),
                    "amount": amt,
                    "dc": side,  # 'C' matches Bank Credit (Book Debit/Receipt), 'D' matches Bank Debit (Book Credit/Payment)
                    "book_drcr": "Dr" if deb > 0 else "Cr",
                    "details": [],
                }
                txs.append(cur_tx)
            else:
                # Sub-line under "(as per details)"
                if cur_tx is not None and part and (deb > 0 or cred > 0):
                    cur_tx["details"].append(
                        {
                            "particulars": part,
                            "debit": round(deb, 2),
                            "credit": round(cred, 2),
                        }
                    )
        else:
            # Generic book ledger table
            dt_val = row[col_map["date"]] if col_map["date"] < len(row) else None
            d_iso, _ = _parse_date(dt_val)
            if not d_iso:
                continue
            part = str(row[col_map["particulars"]] or "").strip() if col_map["particulars"] < len(row) else ""
            vtype = str(row[col_map["vch_type"]] or "").strip() if "vch_type" in col_map and col_map["vch_type"] < len(row) else ""
            vno = str(row[col_map["vch_no"]] or "").strip() if "vch_no" in col_map and col_map["vch_no"] < len(row) else ""
            row_branch = str(row[col_map["branch"]] or "").strip().upper() if "branch" in col_map and col_map["branch"] < len(row) else branch_name
            deb = (_parse_number(row[col_map["debit"]]) if "debit" in col_map and col_map["debit"] < len(row) else None) or 0.0
            cred = (_parse_number(row[col_map["credit"]]) if "credit" in col_map and col_map["credit"] < len(row) else None) or 0.0
            if deb <= 0 and cred <= 0:
                continue
            side = "C" if deb > 0 else "D"
            amt = round(deb if deb > 0 else cred, 2)
            txs.append(
                {
                    "id": f"{id_prefix}-{len(txs) + 1:05d}",
                    "branch": row_branch or branch_name,
                    "source_file": meta["file"],
                    "row_num": r_idx + 1,
                    "date": d_iso,
                    "particulars": part,
                    "vch_type": vtype,
                    "vch_no": vno,
                    "debit": round(deb, 2),
                    "credit": round(cred, 2),
                    "amount": amt,
                    "dc": side,
                    "book_drcr": "Dr" if deb > 0 else "Cr",
                    "details": [],
                }
            )

    # Verify closing balance calculation if not found
    total_dr = round(sum(t["debit"] for t in txs), 2)
    total_cr = round(sum(t["credit"] for t in txs), 2)
    if meta["closing_balance_abs"] == 0.0 and txs:
        calc_close = round(meta["opening_balance_signed"] + total_dr - total_cr, 2)
        meta["closing_balance_signed"] = calc_close
        meta["closing_balance_abs"] = abs(calc_close)
        meta["closing_drcr"] = "Dr" if calc_close >= 0 else "Cr"

    meta["total_debit"] = total_dr
    meta["total_credit"] = total_cr
    meta["tx_count"] = len(txs)
    return {"meta": meta, "transactions": txs}
