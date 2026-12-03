from __future__ import annotations

import glob
import os
import sys
from contextlib import asynccontextmanager
from typing import Any

WORKSPACE_ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
if WORKSPACE_ROOT not in sys.path:
    sys.path.insert(0, WORKSPACE_ROOT)

from fastapi import FastAPI, File, HTTPException, Query, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, HTMLResponse, Response
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel

from app.exporter import export_reconciliation_xlsx
from app.parsers import parse_bank_statement, parse_book_ledger
from app.reconciler import ReconciliationState

FRONTEND_DIST = os.path.join(WORKSPACE_ROOT, "frontend", "dist")

STATE = ReconciliationState()


def load_workspace_dataset() -> dict[str, Any]:
    bank_paths = sorted(glob.glob(os.path.join(WORKSPACE_ROOT, "bank statements", "*")))
    book_paths = sorted(
        [
            p
            for p in glob.glob(os.path.join(WORKSPACE_ROOT, "*"))
            if os.path.isfile(p)
            and os.path.splitext(p)[1].lower() in (".xls", ".xlsx", ".csv")
            and not os.path.basename(p).startswith("~$")
        ]
    )

    bank_parsed = []
    for p in bank_paths:
        with open(p, "rb") as f:
            bank_parsed.append(parse_bank_statement(os.path.basename(p), f.read()))

    book_parsed = []
    for p in book_paths:
        with open(p, "rb") as f:
            book_parsed.append(parse_book_ledger(os.path.basename(p), f.read()))

    if bank_parsed or book_parsed:
        STATE.load_data(bank_parsed, book_parsed)
        STATE.run_auto_reconcile(
            date_window_days=5,
            enable_group_matching=True,
            group_date_window_days=2,
            preserve_manual=False,
        )
    return STATE.get_summary_counts()


@asynccontextmanager
async def lifespan(_app: FastAPI):
    try:
        load_workspace_dataset()
    except Exception as exc:
        print(f"Warning: failed to auto-load workspace files: {exc}")
    yield


app = FastAPI(title="BRS Side-by-Side Reconciliation Studio", lifespan=lifespan)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)


class ReconcileConfig(BaseModel):
    date_window_days: int = 5
    enable_group_matching: bool = True
    group_date_window_days: int = 2
    preserve_manual: bool = True


class ManualMatchRequest(BaseModel):
    bank_ids: list[str]
    book_ids: list[str]
    note: str = ""
    allow_variance: bool = False


class UnmatchRequest(BaseModel):
    match_id: str


class CandidatesRequest(BaseModel):
    bank_ids: list[str] = []
    book_ids: list[str] = []
    limit: int = 25


@app.get("/api/health")
def health() -> dict[str, Any]:
    return {"status": "ok", "counts": STATE.get_summary_counts()}


@app.post("/api/workspace/load")
def reload_workspace() -> dict[str, Any]:
    counts = load_workspace_dataset()
    return {"status": "loaded", "counts": counts}


@app.post("/api/upload")
async def upload_files(
    bank_files: list[UploadFile] = File(default=[]),
    book_files: list[UploadFile] = File(default=[]),
) -> dict[str, Any]:
    if not bank_files and not book_files:
        raise HTTPException(status_code=400, detail="Please upload at least one bank or book file.")

    bank_parsed = []
    for uf in bank_files:
        content = await uf.read()
        try:
            bank_parsed.append(parse_bank_statement(uf.filename or "bank.xls", content))
        except Exception as e:
            raise HTTPException(status_code=400, detail=f"Bank file '{uf.filename}': {e}")

    book_parsed = []
    for uf in book_files:
        content = await uf.read()
        try:
            book_parsed.append(parse_book_ledger(uf.filename or "book.xlsx", content))
        except Exception as e:
            raise HTTPException(status_code=400, detail=f"Book file '{uf.filename}': {e}")

    # Allow replacing only one side if user only uploaded bank or book
    if not bank_parsed and STATE.bank_files:
        # Keep existing banks
        existing_banks = [
            {"meta": m, "transactions": [b for b in STATE.banks if b["source_file"] == m["file"]]}
            for m in STATE.bank_files
        ]
        bank_parsed = existing_banks
    if not book_parsed and STATE.book_files:
        existing_books = [
            {"meta": m, "transactions": [b for b in STATE.books if b["source_file"] == m["file"]]}
            for m in STATE.book_files
        ]
        book_parsed = existing_books

    STATE.load_data(bank_parsed, book_parsed)
    counts = STATE.run_auto_reconcile(
        date_window_days=STATE.last_config["date_window_days"],
        enable_group_matching=STATE.last_config["enable_group_matching"],
        group_date_window_days=STATE.last_config["group_date_window_days"],
        preserve_manual=False,
    )
    return {"status": "uploaded", "counts": counts}


@app.get("/api/overview")
def get_overview(
    month: str = Query(default="ALL"),
    branches: str = Query(default=""),
) -> dict[str, Any]:
    br_list = [b.strip() for b in branches.split(",") if b.strip()] or None
    all_months = sorted({b["date"][:7] for b in STATE.banks} | {b["date"][:7] for b in STATE.books})
    all_branches = [f["branch"] for f in STATE.book_files]
    return {
        "counts": STATE.get_summary_counts(),
        "config": STATE.last_config,
        "available_months": all_months,
        "available_branches": all_branches,
        "bank_files": STATE.bank_files,
        "book_files": STATE.book_files,
        "brs": STATE.compute_brs_summary(month=month, branches=br_list),
    }


@app.get("/api/unmatched")
def get_unmatched(
    month: str = Query(default="ALL"),
    branches: str = Query(default=""),
    side: str = Query(default="ALL"),
    search: str = Query(default=""),
    sort_by: str = Query(default="date_desc"),
) -> dict[str, Any]:
    br_set = {b.strip() for b in branches.split(",") if b.strip()} or {
        f["branch"] for f in STATE.book_files
    }
    q = search.strip().lower()

    def match_month(d: str) -> bool:
        return month == "ALL" or d.startswith(month)

    def match_side(dc: str) -> bool:
        return side == "ALL" or dc == side

    unm_bank = []
    for b in STATE.banks:
        if b["id"] in STATE.bank_to_match:
            continue
        if not match_month(b["date"]) or not match_side(b["dc"]):
            continue
        if q:
            hay = f"{b['description']} {b['party_hint']} {b['ref_no']} {b['amount']} {b['date']}".lower()
            if q not in hay:
                continue
        unm_bank.append(b)

    unm_book = []
    for bo in STATE.books:
        if bo["id"] in STATE.book_to_match:
            continue
        if bo["branch"] not in br_set or not match_month(bo["date"]) or not match_side(bo["dc"]):
            continue
        if q:
            det = " ".join(d["particulars"] for d in bo.get("details", []))
            hay = f"{bo['particulars']} {bo['branch']} {bo['vch_type']} {bo['vch_no']} {det} {bo['amount']} {bo['date']}".lower()
            if q not in hay:
                continue
        unm_book.append(bo)

    if sort_by == "amt_desc":
        unm_bank.sort(key=lambda x: -x["amount"])
        unm_book.sort(key=lambda x: -x["amount"])
    elif sort_by == "date_asc":
        unm_bank.sort(key=lambda x: (x["date"], x["id"]))
        unm_book.sort(key=lambda x: (x["date"], x["id"]))
    else:
        unm_bank.sort(key=lambda x: (x["date"], x["id"]), reverse=True)
        unm_book.sort(key=lambda x: (x["date"], x["id"]), reverse=True)

    return {
        "bank": unm_bank,
        "book": unm_book,
        "bank_total_c": round(sum(x["amount"] for x in unm_bank if x["dc"] == "C"), 2),
        "bank_total_d": round(sum(x["amount"] for x in unm_bank if x["dc"] == "D"), 2),
        "book_total_dr": round(sum(x["debit"] for x in unm_book), 2),
        "book_total_cr": round(sum(x["credit"] for x in unm_book), 2),
    }


@app.get("/api/matched")
def get_matched(
    month: str = Query(default="ALL"),
    branches: str = Query(default=""),
    side: str = Query(default="ALL"),
    match_type: str = Query(default="ALL"),
    search: str = Query(default=""),
    offset: int = Query(default=0, ge=0),
    limit: int = Query(default=100, ge=1, le=500),
) -> dict[str, Any]:
    br_set = {b.strip() for b in branches.split(",") if b.strip()} or {
        f["branch"] for f in STATE.book_files
    }
    q = search.strip().lower()

    filtered = []
    for m in STATE.matches:
        bks = [STATE.bank_by_id[i] for i in m["bank_ids"]]
        bos = [STATE.book_by_id[i] for i in m["book_ids"]]
        if not any(bo["branch"] in br_set for bo in bos):
            continue
        if month != "ALL" and not (
            any(b["date"].startswith(month) for b in bks)
            or any(bo["date"].startswith(month) for bo in bos)
        ):
            continue
        if side != "ALL" and not any(b["dc"] == side for b in bks):
            continue
        if match_type != "ALL":
            if match_type == "GROUP" and not m["match_type"].startswith("Group"):
                continue
            elif match_type == "DATE_LAG" and not m["match_type"].startswith("Date"):
                continue
            elif match_type == "EXACT" and m["match_type"] != "Exact 1:1":
                continue
            elif match_type == "MANUAL" and m["created_by"] != "manual":
                continue

        if q:
            hay = " ".join(
                [b["description"] + " " + b["ref_no"] + " " + str(b["amount"]) for b in bks]
                + [bo["particulars"] + " " + bo["branch"] + " " + bo["vch_no"] for bo in bos]
                + [m["match_type"], m["note"]]
            ).lower()
            if q not in hay:
                continue

        filtered.append(
            {
                **m,
                "banks": bks,
                "books": bos,
            }
        )

    # Sort newest first
    filtered.sort(key=lambda x: (x["banks"][0]["date"], x["id"]), reverse=True)
    total = len(filtered)
    page = filtered[offset : offset + limit]
    return {"total": total, "offset": offset, "limit": limit, "items": page}


@app.post("/api/reconcile/run")
def run_reconcile(cfg: ReconcileConfig) -> dict[str, Any]:
    counts = STATE.run_auto_reconcile(
        date_window_days=cfg.date_window_days,
        enable_group_matching=cfg.enable_group_matching,
        group_date_window_days=cfg.group_date_window_days,
        preserve_manual=cfg.preserve_manual,
    )
    return {"status": "reconciled", "counts": counts}


@app.post("/api/reconcile/manual-match")
def manual_match(req: ManualMatchRequest) -> dict[str, Any]:
    try:
        rec = STATE.manual_match(
            bank_ids=req.bank_ids,
            book_ids=req.book_ids,
            note=req.note,
            allow_variance=req.allow_variance,
        )
        return {"status": "matched", "match": rec, "counts": STATE.get_summary_counts()}
    except ValueError as e:
        raise HTTPException(status_code=400, detail=str(e))


@app.post("/api/reconcile/unmatch")
def unmatch(req: UnmatchRequest) -> dict[str, Any]:
    ok = STATE.unmatch(req.match_id)
    if not ok:
        raise HTTPException(status_code=404, detail="Match not found.")
    return {"status": "unmatched", "counts": STATE.get_summary_counts()}


@app.post("/api/reconcile/candidates")
def get_candidates(req: CandidatesRequest) -> dict[str, Any]:
    return STATE.find_candidates(req.bank_ids, req.book_ids, limit=req.limit)


@app.get("/api/export")
def export_xlsx(
    month: str = Query(default="ALL"),
    branches: str = Query(default=""),
) -> Response:
    br_list = [b.strip() for b in branches.split(",") if b.strip()] or None
    data = export_reconciliation_xlsx(STATE, month=month, branches=br_list)
    fname = f"BRS_Reconciliation_{month}.xlsx"
    return Response(
        content=data,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{fname}"'},
    )


# Serve built React frontend if present
if os.path.isdir(FRONTEND_DIST):
    assets_dir = os.path.join(FRONTEND_DIST, "assets")
    if os.path.isdir(assets_dir):
        app.mount("/assets", StaticFiles(directory=assets_dir), name="assets")

    @app.api_route("/{full_path:path}", methods=["GET", "HEAD"])
    def serve_spa(full_path: str):
        if full_path.startswith("api/"):
            raise HTTPException(status_code=404, detail="Not found")
        candidate = os.path.join(FRONTEND_DIST, full_path)
        if full_path and os.path.isfile(candidate):
            return FileResponse(candidate)
        return FileResponse(os.path.join(FRONTEND_DIST, "index.html"))
else:
    @app.api_route("/", methods=["GET", "HEAD"])
    def missing_frontend():
        return HTMLResponse(
            "<h2>BRS Studio backend is running, but the frontend build was not found.</h2>"
            "<p>Run these commands once in the <code>frontend</code> folder:</p>"
            "<pre>cd frontend\nnpm install\nnpm run build</pre>"
            "<p>Then refresh this page.</p>",
            status_code=200,
        )


if __name__ == "__main__":
    import uvicorn

    host = os.environ.get("BRS_HOST", "127.0.0.1")
    port = int(os.environ.get("BRS_PORT", "8000"))
    print(f"Starting BRS Studio on http://{host}:{port}")
    uvicorn.run(app, host=host, port=port)
