import io
import os
import openpyxl
from fastapi.testclient import TestClient

from app.main import app, load_workspace_dataset, STATE


def test_workspace_load_and_exact_brs_identity():
    counts = load_workspace_dataset()
    assert counts["total_bank"] == 9002
    assert counts["total_book"] == 9434
    assert counts["matched_bank"] > 8700
    assert counts["matched_book"] > 8800

    brs = STATE.compute_brs_summary(month="ALL")
    assert brs["bank"]["opening_balance"] == 3771913.83
    assert brs["bank"]["closing_balance"] == 3209567.93
    assert brs["book"]["opening_balance"] == 3780513.83
    assert brs["book"]["closing_balance"] == 3873812.60
    # Exact paisa reconciliation identity!
    assert brs["bridge"]["residual_diff"] == 0.0
    assert brs["bridge"]["reconciled_book_balance"] == brs["bridge"]["actual_book_balance"]

    # Verify 2026-05-13 Daimler Netted Journal group (33790.16 + 82402.79 - 27408.31 = 88784.64) is auto-matched
    daimler_may13 = [
        m for m in STATE.matches
        if any(STATE.bank_by_id[bid]["date"] == "2026-05-13" and abs(STATE.bank_by_id[bid]["amount"] - 88784.64) < 0.01 for bid in m["bank_ids"])
    ]
    assert len(daimler_may13) == 1
    assert daimler_may13[0]["variance"] == 0.0
    assert len(daimler_may13[0]["book_ids"]) == 3


def test_monthly_brs_identity():
    if not STATE.banks:
        load_workspace_dataset()
    for m in ("2026-04", "2026-05", "2026-06", "2026-07", "2026-08", "2026-09"):
        brs = STATE.compute_brs_summary(month=m)
        assert brs["bridge"]["residual_diff"] == 0.0


def test_api_endpoints_and_manual_match_cycle():
    with TestClient(app) as client:
        r = client.get("/api/health")
        assert r.status_code == 200
        assert r.json()["counts"]["total_bank"] == 9002

        r_ov = client.get("/api/overview?month=2026-04")
        assert r_ov.status_code == 200
        ov = r_ov.json()
        assert ov["brs"]["bridge"]["residual_diff"] == 0.0

        r_unm = client.get("/api/unmatched?month=ALL")
        assert r_unm.status_code == 200
        unm = r_unm.json()
        assert len(unm["bank"]) > 0
        assert len(unm["book"]) > 0

        # Test finding a matched pair, unmatching it, then manually re-matching it
        r_m = client.get("/api/matched?limit=5")
        assert r_m.status_code == 200
        first_match = r_m.json()["items"][0]
        mid = first_match["id"]
        bk_ids = first_match["bank_ids"]
        bo_ids = first_match["book_ids"]

        r_un = client.post("/api/reconcile/unmatch", json={"match_id": mid})
        assert r_un.status_code == 200

        # Test candidate suggestions
        r_cand = client.post("/api/reconcile/candidates", json={"bank_ids": [bk_ids[0]]})
        assert r_cand.status_code == 200
        assert bo_ids[0] in r_cand.json()["suggested_book_ids"]

        # Manually re-match
        r_mm = client.post(
            "/api/reconcile/manual-match",
            json={"bank_ids": bk_ids, "book_ids": bo_ids, "note": "Verified in test"},
        )
        assert r_mm.status_code == 200
        assert r_mm.json()["match"]["created_by"] == "manual"

        # Test Excel export
        r_exp = client.get("/api/export?month=ALL")
        assert r_exp.status_code == 200
        wb = openpyxl.load_workbook(io.BytesIO(r_exp.content))
        assert set(wb.sheetnames) == {
            "BRS Summary",
            "Reconciliation",
            "Matched Side-by-Side",
            "Unmatched As Per Bank",
            "Unmatched As Per Book",
        }

        # Test SPA root page
        r_home = client.get("/")
        assert r_home.status_code == 200
        assert "BRS Studio" in r_home.text

        # Test custom CSV upload + workspace reload
        bank_csv = (
            "Transaction Date,Transaction Description,Debit / Credit,Transaction Amount,Reference No.\n"
            "01/04/2026,NEFT Cr-ACME CORP,C,15000.00,REF1001\n"
            "02/04/2026,UPI-VENDOR X,D,2500.00,REF1002\n"
        ).encode()
        book_csv = (
            "Date,Particulars,Vch Type,Vch No.,Debit,Credit\n"
            "01/04/2026,Acme Corp,Bank Receipt,BR/1,15000.00,\n"
            "05/04/2026,Pending Chq,Bank Payment,BP/2,,1200.00\n"
        ).encode()
        r_up = client.post(
            "/api/upload",
            files=[
                ("bank_files", ("custom_bank.csv", bank_csv, "text/csv")),
                ("book_files", ("branch_a.csv", book_csv, "text/csv")),
            ],
        )
        assert r_up.status_code == 200
        assert r_up.json()["counts"]["matched_bank"] == 1
        assert r_up.json()["counts"]["unmatched_bank"] == 1
        assert r_up.json()["counts"]["unmatched_book"] == 1

        # Restore workspace files
        r_rel = client.post("/api/workspace/load")
        assert r_rel.status_code == 200
        assert r_rel.json()["counts"]["total_bank"] == 9002
