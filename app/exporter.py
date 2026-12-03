from __future__ import annotations

import io
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from app.reconciler import ReconciliationState


def export_reconciliation_xlsx(
    state: ReconciliationState,
    month: str | None = None,
    branches: list[str] | None = None,
) -> bytes:
    wb = openpyxl.Workbook()
    summary = state.compute_brs_summary(month=month, branches=branches)
    active_branches = set(summary["active_branches"])

    def in_month(d: str) -> bool:
        if not month or month == "ALL":
            return True
        return d.startswith(month)

    # Styles
    hdr_fill = PatternFill("solid", fgColor="1E293B")
    hdr_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    sub_fill = PatternFill("solid", fgColor="F1F5F9")
    bold_font = Font(name="Calibri", size=11, bold=True, color="0F172A")
    reg_font = Font(name="Calibri", size=10, color="1E293B")
    money_fmt = "#,##0.00"
    thin_border = Border(
        bottom=Side(style="thin", color="E2E8F0"),
        top=Side(style="thin", color="E2E8F0"),
    )
    total_border = Border(
        top=Side(style="thin", color="334155"),
        bottom=Side(style="double", color="334155"),
    )

    # 1. BRS Summary Sheet
    ws1 = wb.active
    ws1.title = "BRS Summary"
    ws1["A1"] = "Bank Reconciliation Statement (As Per Bank vs As Per Book)"
    ws1["A1"].font = Font(name="Calibri", size=14, bold=True, color="0F172A")
    ws1["A2"] = f"Period: {summary['period']} | Branches: {', '.join(summary['active_branches'])}"
    ws1["A2"].font = Font(name="Calibri", size=10, italic=True, color="475569")

    b = summary["bridge"]
    rows_bridge = [
        ("Particulars", "Amount (INR)", "Notes"),
        ("Balance as per Bank Statement (Closing)", b["balance_as_per_bank"], "HDFC Bank closing balance"),
        ("Add: Deposits / Receipts in Book not yet credited by Bank", b["add_unmatched_book_receipts"], "Unmatched Book Debits (Receipts)"),
        ("Less: Payments in Book not yet debited by Bank", -b["less_unmatched_book_payments"], "Unmatched Book Credits (Payments)"),
        ("Less: Credits in Bank not yet recorded in Book", -b["less_unmatched_bank_credits"], "Unmatched Bank Credits"),
        ("Add: Debits in Bank not yet recorded in Book", b["add_unmatched_bank_debits"], "Unmatched Bank Debits"),
        ("Add/Less: Opening Balance Reconciliation Difference", b["opening_balance_diff"], "Book Opening minus Bank Opening"),
        ("Add/Less: Cross-Period Timing & Match Variance", b["cross_period_timing_adj"], "Matched items across period boundary or variance"),
        ("Reconciled Balance as per Book", b["reconciled_book_balance"], "Derived Book Balance"),
        ("Actual Balance as per Book (Combined Branches)", b["actual_book_balance"], "Sum of selected Book Closing Balances"),
        ("Residual Unreconciled Difference", b["residual_diff"], "Should be 0.00"),
    ]
    for r_i, (lbl, val, note) in enumerate(rows_bridge, start=4):
        c1 = ws1.cell(r_i, 1, lbl)
        c2 = ws1.cell(r_i, 2, val)
        c3 = ws1.cell(r_i, 3, note)
        if r_i == 4:
            for c in (c1, c2, c3):
                c.fill = hdr_fill
                c.font = hdr_font
        else:
            c2.number_format = money_fmt
            c1.font = bold_font if r_i in (5, 12, 13, 14) else reg_font
            c2.font = bold_font if r_i in (5, 12, 13, 14) else reg_font
            c3.font = reg_font
            for c in (c1, c2, c3):
                c.border = total_border if r_i in (12, 13) else thin_border

    # Branch Breakdown Table
    br_start = 17
    ws1.cell(br_start, 1, "Branch-Wise Book Summary").font = bold_font
    br_headers = [
        "Branch", "Source File", "Opening Balance (Signed)", "Total Receipts (Dr)",
        "Total Payments (Cr)", "Closing Balance (Signed)", "Tx Count", "Matched", "Unmatched"
    ]
    for ci, h in enumerate(br_headers, 1):
        cell = ws1.cell(br_start + 1, ci, h)
        cell.fill = hdr_fill
        cell.font = hdr_font
    for idx, br in enumerate(summary["branch_breakdown"], start=br_start + 2):
        vals = [
            br["branch"], br["file"], br["opening_signed"], br["total_debit"],
            br["total_credit"], br["closing_signed"], br["tx_count"],
            br["matched_count"], br["unmatched_count"],
        ]
        for ci, v in enumerate(vals, 1):
            c = ws1.cell(idx, ci, v)
            c.font = reg_font
            c.border = thin_border
            if ci in (3, 4, 5, 6):
                c.number_format = money_fmt

    ws1.column_dimensions["A"].width = 56
    ws1.column_dimensions["B"].width = 22
    ws1.column_dimensions["C"].width = 44
    for col in range(4, 10):
        ws1.column_dimensions[get_column_letter(col)].width = 20

    # 2. Matched Side-by-Side
    ws2 = wb.create_sheet("Matched Side-by-Side")
    m_headers = [
        "Match ID", "Match Type", "Confidence", "Date Diff (Days)",
        "Bank Date", "Bank Side", "Bank Amount", "Bank Description", "Bank Ref",
        "Book Branch(es)", "Book Date(s)", "Book Side", "Book Amount", "Book Particulars", "Book Vch No",
        "Variance", "Note"
    ]
    for ci, h in enumerate(m_headers, 1):
        c = ws2.cell(1, ci, h)
        c.fill = hdr_fill
        c.font = hdr_font

    r_idx = 2
    for m in state.matches:
        bks = [state.bank_by_id[i] for i in m["bank_ids"]]
        bos = [state.book_by_id[i] for i in m["book_ids"]]
        if not any(bo["branch"] in active_branches for bo in bos):
            continue
        if not (any(in_month(b["date"]) for b in bks) or any(in_month(bo["date"]) for bo in bos)):
            continue
        vals = [
            m["id"],
            m["match_type"],
            m["confidence"],
            m["date_diff_days"],
            " | ".join(b["date"] for b in bks),
            " / ".join(sorted({b["dc"] for b in bks})),
            m["bank_total"],
            " | ".join(b["description"] for b in bks),
            " | ".join(b["ref_no"] for b in bks if b["ref_no"]),
            " + ".join(sorted({bo["branch"] for bo in bos})),
            " | ".join(bo["date"] for bo in bos),
            " / ".join(sorted({bo["book_drcr"] for bo in bos})),
            m["book_total"],
            " | ".join(f"[{bo['branch']}] {bo['particulars']} (₹{bo['amount']:,.2f})" for bo in bos),
            " | ".join(bo["vch_no"] for bo in bos if bo["vch_no"]),
            m["variance"],
            m["note"],
        ]
        for ci, v in enumerate(vals, 1):
            c = ws2.cell(r_idx, ci, v)
            c.font = reg_font
            if ci in (7, 13, 16):
                c.number_format = money_fmt
        r_idx += 1

    # 3. Unmatched As Per Bank
    ws3 = wb.create_sheet("Unmatched As Per Bank")
    bk_headers = ["Bank ID", "Date", "Side (C/D)", "Amount", "Party Hint", "Description", "Reference No", "Source File"]
    for ci, h in enumerate(bk_headers, 1):
        c = ws3.cell(1, ci, h)
        c.fill = hdr_fill
        c.font = hdr_font
    r_idx = 2
    for b in state.banks:
        if b["id"] in state.bank_to_match or not in_month(b["date"]):
            continue
        vals = [b["id"], b["date"], b["dc"], b["amount"], b["party_hint"], b["description"], b["ref_no"], b["source_file"]]
        for ci, v in enumerate(vals, 1):
            c = ws3.cell(r_idx, ci, v)
            c.font = reg_font
            if ci == 4:
                c.number_format = money_fmt
        r_idx += 1

    # 4. Unmatched As Per Book
    ws4 = wb.create_sheet("Unmatched As Per Book")
    bo_headers = ["Book ID", "Branch", "Date", "Dr/Cr", "Debit (Receipt)", "Credit (Payment)", "Particulars", "Vch Type", "Vch No", "Details"]
    for ci, h in enumerate(bo_headers, 1):
        c = ws4.cell(1, ci, h)
        c.fill = hdr_fill
        c.font = hdr_font
    r_idx = 2
    for bo in state.books:
        if bo["id"] in state.book_to_match or bo["branch"] not in active_branches or not in_month(bo["date"]):
            continue
        det = "; ".join(f"{d['particulars']}: {d['debit'] or d['credit']:,.2f}" for d in bo.get("details", []))
        vals = [bo["id"], bo["branch"], bo["date"], bo["book_drcr"], bo["debit"], bo["credit"], bo["particulars"], bo["vch_type"], bo["vch_no"], det]
        for ci, v in enumerate(vals, 1):
            c = ws4.cell(r_idx, ci, v)
            c.font = reg_font
            if ci in (5, 6):
                c.number_format = money_fmt
        r_idx += 1

    for ws in (ws2, ws3, ws4):
        ws.freeze_panes = "A2"
        for col in range(1, ws.max_column + 1):
            ws.column_dimensions[get_column_letter(col)].width = 20

    # 5. Classic VBA-style Side-by-Side "Reconciliation" Sheet
    ws_rec = wb.create_sheet("Reconciliation", 1)
    ws_rec.merge_cells("A1:O1")
    ws_rec["A1"] = "BANK RECONCILIATION STATEMENT"
    ws_rec["A1"].font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    ws_rec["A1"].fill = PatternFill("solid", fgColor="003366")
    ws_rec["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws_rec.row_dimensions[1].height = 28

    ws_rec.merge_cells("A2:F2")
    ws_rec["A2"] = "AS PER BANK STATEMENT"
    ws_rec["A2"].font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    ws_rec["A2"].fill = PatternFill("solid", fgColor="0066CC")
    ws_rec["A2"].alignment = Alignment(horizontal="center")

    ws_rec.merge_cells("H2:M2")
    ws_rec["H2"] = "AS PER BOOKS"
    ws_rec["H2"].font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    ws_rec["H2"].fill = PatternFill("solid", fgColor="00994C")
    ws_rec["H2"].alignment = Alignment(horizontal="center")

    ws_rec.merge_cells("N2:N3")
    ws_rec["N2"] = "STATUS"
    ws_rec["N2"].font = bold_font
    ws_rec["N2"].fill = PatternFill("solid", fgColor="FFC000")
    ws_rec["N2"].alignment = Alignment(horizontal="center", vertical="center")

    ws_rec.merge_cells("O2:O3")
    ws_rec["O2"] = "DIFF"
    ws_rec["O2"].font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    ws_rec["O2"].fill = PatternFill("solid", fgColor="FF5050")
    ws_rec["O2"].alignment = Alignment(horizontal="center", vertical="center")

    rec_headers_bank = ["S.No.", "Date", "Description", "Debit", "Credit", "Reference No."]
    rec_headers_book = ["Date", "Branch", "Particulars", "Debit", "Credit", "Vch No."]
    for ci, h in enumerate(rec_headers_bank, 1):
        c = ws_rec.cell(3, ci, h)
        c.font = bold_font
        c.fill = PatternFill("solid", fgColor="9BC2E6")
        c.alignment = Alignment(horizontal="center")
    for ci, h in enumerate(rec_headers_book, 8):
        c = ws_rec.cell(3, ci, h)
        c.font = bold_font
        c.fill = PatternFill("solid", fgColor="92D050")
        c.alignment = Alignment(horizontal="center")

    div_fill = PatternFill("solid", fgColor="404040")
    ws_rec["G2"].fill = div_fill
    ws_rec["G3"].fill = div_fill

    # Build chronological combined output rows
    rec_rows: list[tuple[str, dict[str, Any]]] = []
    for m in state.matches:
        bks = [state.bank_by_id[i] for i in m["bank_ids"]]
        bos = [state.book_by_id[i] for i in m["book_ids"]]
        if not any(bo["branch"] in active_branches for bo in bos):
            continue
        if not (any(in_month(b["date"]) for b in bks) or any(in_month(bo["date"]) for bo in bos)):
            continue
        sort_d = bks[0]["date"]
        is_upi = "UPI Settlement" in m["match_type"]
        # Pair up rows cleanly (split rows first if N:1 or 1:N)
        max_len = max(len(bks), len(bos))
        for idx_pair in range(max_len):
            bk_item = bks[idx_pair] if idx_pair < len(bks) else None
            bo_item = bos[idx_pair] if idx_pair < len(bos) else None
            is_split = (bk_item is None or bo_item is None)
            if is_upi:
                st = "UPI (Part)" if is_split else "UPI Settlement"
                code = "upi"
            elif m["date_diff_days"] > 1:
                st = f"{'Split' if is_split else 'Matched'} - {m['date_diff_days']} Days Diff"
                code = "datediff"
            else:
                st = "Split Entry" if is_split else m["match_type"]
                code = "matched"
            rec_rows.append((sort_d, {"bk": bk_item, "bo": bo_item, "status": st, "code": code, "trail": False}))
            if bo_item and bo_item.get("details"):
                for det in bo_item["details"]:
                    rec_rows.append((sort_d, {"bk": None, "bo": {"date": "", "branch": bo_item["branch"], "particulars": det["particulars"], "debit": det["debit"], "credit": det["credit"], "vch_no": ""}, "status": "Trail", "code": "trail", "trail": True}))

    for b in state.banks:
        if b["id"] in state.bank_to_match or not in_month(b["date"]):
            continue
        rec_rows.append((b["date"], {"bk": b, "bo": None, "status": "Only in Bank", "code": "bank_only", "trail": False}))

    for bo in state.books:
        if bo["id"] in state.book_to_match or bo["branch"] not in active_branches or not in_month(bo["date"]):
            continue
        st = "As Per Details" if "as per details" in bo["particulars"].lower() else "Only in Books"
        rec_rows.append((bo["date"], {"bk": None, "bo": bo, "status": st, "code": "book_only", "trail": False}))
        if bo.get("details"):
            for det in bo["details"]:
                rec_rows.append((bo["date"], {"bk": None, "bo": {"date": "", "branch": bo["branch"], "particulars": det["particulars"], "debit": det["debit"], "credit": det["credit"], "vch_no": ""}, "status": "Trail", "code": "trail", "trail": True}))

    rec_rows.sort(key=lambda x: x[0])

    fills = {
        "matched": (PatternFill("solid", fgColor="E2EFDA"), PatternFill("solid", fgColor="E2EFDA"), PatternFill("solid", fgColor="C6EFCE")),
        "upi": (PatternFill("solid", fgColor="DAEEF3"), PatternFill("solid", fgColor="DAEEF3"), PatternFill("solid", fgColor="9BC2E6")),
        "datediff": (PatternFill("solid", fgColor="FFEBCD"), PatternFill("solid", fgColor="FFEBCD"), PatternFill("solid", fgColor="FFC000")),
        "bank_only": (PatternFill("solid", fgColor="FFDCDC"), PatternFill("solid", fgColor="F2F2F2"), PatternFill("solid", fgColor="FFC7CE")),
        "book_only": (PatternFill("solid", fgColor="F2F2F2"), PatternFill("solid", fgColor="FFF9DB"), PatternFill("solid", fgColor="FFEB9C")),
        "trail": (PatternFill("solid", fgColor="F2F2F2"), PatternFill("solid", fgColor="E6E6FA"), PatternFill("solid", fgColor="C8C8E6")),
    }

    r_out = 4
    s_no = 1
    for _, item in rec_rows:
        bk = item["bk"]
        bo = item["bo"]
        code = item["code"]
        bk_fill, bo_fill, st_fill = fills[code]

        if not item["trail"] and (bk is not None or code == "book_only"):
            ws_rec.cell(r_out, 1, s_no)
            s_no += 1
        if bk:
            ws_rec.cell(r_out, 2, bk["date"])
            ws_rec.cell(r_out, 3, bk["description"])
            if bk["dc"] == "D":
                ws_rec.cell(r_out, 4, bk["amount"]).number_format = money_fmt
            else:
                ws_rec.cell(r_out, 5, bk["amount"]).number_format = money_fmt
            ws_rec.cell(r_out, 6, bk["ref_no"])
        if bo:
            ws_rec.cell(r_out, 8, bo["date"])
            ws_rec.cell(r_out, 9, bo["branch"])
            ws_rec.cell(r_out, 10, bo["particulars"])
            if bo["debit"] > 0:
                ws_rec.cell(r_out, 11, bo["debit"]).number_format = money_fmt
            if bo["credit"] > 0:
                ws_rec.cell(r_out, 12, bo["credit"]).number_format = money_fmt
            ws_rec.cell(r_out, 13, bo["vch_no"])
        ws_rec.cell(r_out, 14, item["status"])
        if bk and bo and not item["trail"]:
            bk_net = bk["amount"] if bk["dc"] == "C" else -bk["amount"]
            bo_net = bo["debit"] - bo["credit"]
            if abs(bk_net - bo_net) > 0.01:
                ws_rec.cell(r_out, 15, round(bk_net - bo_net, 2)).number_format = money_fmt

        for c in range(1, 7):
            ws_rec.cell(r_out, c).fill = bk_fill
            ws_rec.cell(r_out, c).font = reg_font
        ws_rec.cell(r_out, 7).fill = div_fill
        for c in range(8, 14):
            ws_rec.cell(r_out, c).fill = bo_fill
            ws_rec.cell(r_out, c).font = reg_font
        ws_rec.cell(r_out, 14).fill = st_fill
        ws_rec.cell(r_out, 14).font = reg_font
        r_out += 1

    rec_widths = {1: 7, 2: 12, 3: 46, 4: 14, 5: 14, 6: 20, 7: 2, 8: 12, 9: 11, 10: 40, 11: 14, 12: 14, 13: 20, 14: 26, 15: 12}
    for ci, w in rec_widths.items():
        ws_rec.column_dimensions[get_column_letter(ci)].width = w
    ws_rec.freeze_panes = "A4"

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
