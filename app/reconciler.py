from __future__ import annotations

import re
import uuid
from collections import defaultdict
from datetime import datetime
from itertools import combinations
from typing import Any


_ALIASES = {
    "dicv": {"daimler", "dicv", "commercial", "vehicles"},
    "daimler": {"daimler", "dicv", "commercial", "vehicles"},
    "cbdt": {"cbdt", "tds", "tax", "income"},
    "tds": {"cbdt", "tds"},
    "epfobd": {"epf", "epfo", "pf", "provident"},
    "esiccb": {"esic", "esi"},
    "esic": {"esic", "esiccb"},
    "gst": {"gst", "cgst", "sgst", "igst"},
}


def _paise(amount: float) -> int:
    return int(round(amount * 100))


def _tokens(text: str) -> set[str]:
    if not text:
        return set()
    cleaned = re.sub(r"\.", "", text.lower())
    raw = set(re.findall(r"[a-z0-9]{3,}", cleaned))
    expanded = set(raw)
    for tok in raw:
        if tok in _ALIASES:
            expanded |= _ALIASES[tok]
    # Remove very generic banking noise words
    expanded -= {
        "upi", "neft", "rtgs", "imps", "bank", "hdfc", "ltd", "pvt", "private",
        "limited", "payment", "from", "phonepe", "paid", "via", "cred", "netbank",
        "mumbai", "drive", "trucking", "india", "ybl", "axl", "ibl", "okaxis",
        "okicici", "okhdfcbank", "oksbi", "receipt", "contra", "details", "per",
    }
    return expanded


def _bank_tokens(b: dict[str, Any]) -> set[str]:
    return _tokens(f"{b.get('description', '')} {b.get('party_hint', '')} {b.get('ref_no', '')}")


def _book_tokens(bo: dict[str, Any]) -> set[str]:
    detail_str = " ".join(d.get("particulars", "") for d in bo.get("details", []))
    return _tokens(f"{bo.get('particulars', '')} {bo.get('vch_no', '')} {detail_str}")


def _clean_ref(ref: str) -> str:
    s = (ref or "").strip().replace("'", "").replace('"', "").replace(" ", "")
    if not s or set(s) == {"0"}:
        return ""
    s = s.lstrip("0")
    return (s or "0").lower()


def _is_upi_settlement(desc: str) -> bool:
    d = (desc or "").lower()
    return any(
        k in d
        for k in ("upi settlement", "upi sett", "upi_settlement", "upisettlement")
    )


def _similarity_score(bk_toks: set[str], bo_toks: set[str], bk_ref: str, bo_vno: str) -> int:
    score = len(bk_toks & bo_toks) * 10
    ref = _clean_ref(bk_ref)
    vno = _clean_ref(bo_vno)
    if ref and vno and len(ref) >= 4 and (ref in vno or vno in ref):
        score += 50
    return score


def _parse_dt(d_str: str) -> datetime:
    return datetime.strptime(d_str, "%Y-%m-%d")


class ReconciliationState:
    def __init__(self) -> None:
        self.bank_files: list[dict[str, Any]] = []
        self.book_files: list[dict[str, Any]] = []
        self.banks: list[dict[str, Any]] = []
        self.books: list[dict[str, Any]] = []
        self.bank_by_id: dict[str, dict[str, Any]] = {}
        self.book_by_id: dict[str, dict[str, Any]] = {}
        # matches: list of dicts
        # {id, match_type, confidence, date_diff_days, bank_ids, book_ids, bank_total, book_total, variance, note, created_by}
        self.matches: list[dict[str, Any]] = []
        self.bank_to_match: dict[str, str] = {}
        self.book_to_match: dict[str, str] = {}
        self.last_config: dict[str, Any] = {
            "date_window_days": 5,
            "enable_group_matching": True,
            "group_date_window_days": 2,
        }

    def load_data(
        self,
        bank_parsed_list: list[dict[str, Any]],
        book_parsed_list: list[dict[str, Any]],
    ) -> None:
        self.bank_files = [p["meta"] for p in bank_parsed_list]
        self.book_files = [p["meta"] for p in book_parsed_list]

        self.banks = []
        self.books = []
        for idx, p in enumerate(bank_parsed_list):
            for t in p["transactions"]:
                t_copy = dict(t)
                t_copy["id"] = f"BK-{len(self.banks) + 1:05d}"
                self.banks.append(t_copy)

        for idx, p in enumerate(book_parsed_list):
            for t in p["transactions"]:
                t_copy = dict(t)
                t_copy["id"] = f"BO-{len(self.books) + 1:05d}"
                self.books.append(t_copy)

        # Sort chronologically for clean display
        self.banks.sort(key=lambda x: (x["date"], x["id"]))
        self.books.sort(key=lambda x: (x["date"], x["branch"], x["id"]))

        self.bank_by_id = {b["id"]: b for b in self.banks}
        self.book_by_id = {b["id"]: b for b in self.books}
        self.matches = []
        self.bank_to_match = {}
        self.book_to_match = {}

    def _register_match(
        self,
        bank_ids: list[str],
        book_ids: list[str],
        match_type: str,
        confidence: str,
        date_diff_days: int,
        note: str = "",
        created_by: str = "auto",
    ) -> dict[str, Any]:
        mid = f"M-{len(self.matches) + 1:05d}-{uuid.uuid4().hex[:4]}"
        bks = [self.bank_by_id[i] for i in bank_ids]
        bos = [self.book_by_id[i] for i in book_ids]
        bk_net = round(sum(b["amount"] if b["dc"] == "C" else -b["amount"] for b in bks), 2)
        bo_net = round(sum(bo["debit"] - bo["credit"] for bo in bos), 2)
        bk_total = round(abs(bk_net), 2) if len({b["dc"] for b in bks}) > 1 else round(sum(b["amount"] for b in bks), 2)
        bo_total = round(abs(bo_net), 2) if len({bo["dc"] for bo in bos}) > 1 else round(sum(bo["amount"] for bo in bos), 2)
        variance = round(bk_net - bo_net, 2)
        rec = {
            "id": mid,
            "match_type": match_type,
            "confidence": confidence,
            "date_diff_days": date_diff_days,
            "bank_ids": list(bank_ids),
            "book_ids": list(book_ids),
            "bank_total": bk_total,
            "book_total": bo_total,
            "variance": variance,
            "note": note,
            "created_by": created_by,
        }
        self.matches.append(rec)
        for bid in bank_ids:
            self.bank_to_match[bid] = mid
        for boid in book_ids:
            self.book_to_match[boid] = mid
        return rec

    def run_auto_reconcile(
        self,
        date_window_days: int = 5,
        enable_group_matching: bool = True,
        group_date_window_days: int = 2,
        preserve_manual: bool = True,
    ) -> dict[str, Any]:
        self.last_config = {
            "date_window_days": date_window_days,
            "enable_group_matching": enable_group_matching,
            "group_date_window_days": group_date_window_days,
        }

        if preserve_manual:
            kept = [m for m in self.matches if m["created_by"] == "manual"]
            self.matches = []
            self.bank_to_match = {}
            self.book_to_match = {}
            for m in kept:
                if all(i in self.bank_by_id for i in m["bank_ids"]) and all(
                    i in self.book_by_id for i in m["book_ids"]
                ):
                    self.matches.append(m)
                    for i in m["bank_ids"]:
                        self.bank_to_match[i] = m["id"]
                    for i in m["book_ids"]:
                        self.book_to_match[i] = m["id"]
        else:
            self.matches = []
            self.bank_to_match = {}
            self.book_to_match = {}

        # Precompute tokens & dates
        bk_tok_cache = {b["id"]: _bank_tokens(b) for b in self.banks}
        bo_tok_cache = {b["id"]: _book_tokens(b) for b in self.books}
        bk_dt_cache = {b["id"]: _parse_dt(b["date"]) for b in self.banks}
        bo_dt_cache = {b["id"]: _parse_dt(b["date"]) for b in self.books}

        # PASS 0: Combined Ref No + Amount (any date, same side, leading zeros stripped)
        vch_groups: dict[tuple[str, str], list[dict[str, Any]]] = defaultdict(list)
        for bo in self.books:
            if bo["id"] in self.book_to_match:
                continue
            vclean = _clean_ref(bo.get("vch_no", ""))
            if vclean:
                vch_groups[(bo["dc"], vclean)].append(bo)

        for bk in self.banks:
            if bk["id"] in self.bank_to_match or _is_upi_settlement(bk["description"]):
                continue
            rclean = _clean_ref(bk.get("ref_no", ""))
            if not rclean:
                continue
            group = [
                bo for bo in vch_groups.get((bk["dc"], rclean), [])
                if bo["id"] not in self.book_to_match
            ]
            if not group:
                continue
            if sum(_paise(bo["amount"]) for bo in group) == _paise(bk["amount"]):
                d1 = bk_dt_cache[bk["id"]]
                max_diff = max(abs((d1 - bo_dt_cache[bo["id"]]).days) for bo in group)
                label = "Ref+Amt 1:1" if len(group) == 1 else f"Ref+Amt {len(group)}:1"
                self._register_match(
                    [bk["id"]],
                    [bo["id"] for bo in group],
                    label,
                    "High",
                    max_diff,
                )

        # Index unmatched books by (dc, date, paise)
        bo_by_exact: dict[tuple[str, str, int], list[dict[str, Any]]] = defaultdict(list)
        for bo in self.books:
            if bo["id"] not in self.book_to_match:
                bo_by_exact[(bo["dc"], bo["date"], _paise(bo["amount"]))].append(bo)

        # PASS 1: Exact 1:1 (same side, same date, exact amount)
        for bk in self.banks:
            if bk["id"] in self.bank_to_match:
                continue
            key = (bk["dc"], bk["date"], _paise(bk["amount"]))
            cands = [bo for bo in bo_by_exact.get(key, []) if bo["id"] not in self.book_to_match]
            if not cands:
                continue
            bt = bk_tok_cache[bk["id"]]
            best_bo = max(
                cands,
                key=lambda bo: _similarity_score(bt, bo_tok_cache[bo["id"]], bk["ref_no"], bo["vch_no"]),
            )
            score = _similarity_score(bt, bo_tok_cache[best_bo["id"]], bk["ref_no"], best_bo["vch_no"])
            conf = "High" if score > 0 or len(cands) == 1 else "Medium"
            self._register_match([bk["id"]], [best_bo["id"]], "Exact 1:1", conf, 0)

        # PASS 2: Date-window 1:1 (same side, exact amount, 1..date_window_days)
        if date_window_days > 0:
            bo_by_amt: dict[tuple[str, int], list[dict[str, Any]]] = defaultdict(list)
            for bo in self.books:
                if bo["id"] not in self.book_to_match:
                    bo_by_amt[(bo["dc"], _paise(bo["amount"]))].append(bo)

            for bk in self.banks:
                if bk["id"] in self.bank_to_match or _is_upi_settlement(bk["description"]):
                    continue
                cands = [
                    bo
                    for bo in bo_by_amt.get((bk["dc"], _paise(bk["amount"])), [])
                    if bo["id"] not in self.book_to_match
                ]
                if not cands:
                    continue
                d1 = bk_dt_cache[bk["id"]]
                bt = bk_tok_cache[bk["id"]]
                scored: list[tuple[int, int, dict[str, Any]]] = []
                for bo in cands:
                    diff = abs((d1 - bo_dt_cache[bo["id"]]).days)
                    if diff <= date_window_days:
                        sim = _similarity_score(bt, bo_tok_cache[bo["id"]], bk["ref_no"], bo["vch_no"])
                        scored.append((diff, -sim, bo))
                if scored:
                    scored.sort(key=lambda x: (x[0], x[1]))
                    best_diff, neg_sim, best_bo = scored[0]
                    conf = "High" if (best_diff <= 2 and neg_sim < 0) or len(scored) == 1 else "Medium"
                    self._register_match(
                        [bk["id"]],
                        [best_bo["id"]],
                        f"Date ±{best_diff}d 1:1",
                        conf,
                        best_diff,
                    )

        # PASS 2B: UPI Settlement progressive matching (-1, then -1+-2, then -1..-3, then all incl. 0)
        if enable_group_matching:
            self._run_upi_settlement_matching(bk_dt_cache, bo_dt_cache)

        # PASS 3 & 4: Group matching (Many-Book -> 1-Bank, and 1-Book -> Many-Bank)
        if enable_group_matching:
            self._run_group_matching(
                bk_tok_cache, bo_tok_cache, bk_dt_cache, bo_dt_cache, group_date_window_days
            )
            # PASS 5: Netted Party + Journal Offset matching (e.g. Receipts Dr - Journal Cr = Bank Credit)
            self._run_netted_journal_matching(
                bk_tok_cache, bo_tok_cache, bk_dt_cache, bo_dt_cache, group_date_window_days
            )

        return self.get_summary_counts()

    def _run_upi_settlement_matching(
        self,
        bk_dt_cache: dict[str, datetime],
        bo_dt_cache: dict[str, datetime],
    ) -> None:
        from datetime import timedelta

        bo_by_side_date: dict[tuple[str, str], list[dict[str, Any]]] = defaultdict(list)
        for bo in self.books:
            if bo["id"] not in self.book_to_match:
                bo_by_side_date[(bo["dc"], bo["date"])].append(bo)

        for bk in self.banks:
            if bk["id"] in self.bank_to_match or not _is_upi_settlement(bk["description"]):
                continue
            target = _paise(bk["amount"])
            d_bk = bk_dt_cache[bk["id"]]

            def get_pool(offsets: tuple[int, ...]) -> list[dict[str, Any]]:
                res = []
                for off in offsets:
                    ds = (d_bk + timedelta(days=off)).strftime("%Y-%m-%d")
                    for bo in bo_by_side_date.get((bk["dc"], ds), []):
                        if bo["id"] not in self.book_to_match and _paise(bo["amount"]) <= target:
                            res.append(bo)
                return res

            found: list[dict[str, Any]] | None = None
            for offsets in ((-1,), (-1, -2), (-1, -2, -3), (-1, -2, -3, 0)):
                pool = get_pool(offsets)
                if not pool:
                    continue
                if sum(_paise(bo["amount"]) for bo in pool) == target:
                    found = pool
                    break
                single = next((bo for bo in pool if _paise(bo["amount"]) == target), None)
                if single is not None:
                    found = [single]
                    break
                sub_pool = [bo for bo in pool if _paise(bo["amount"]) < target]
                if 2 <= len(sub_pool) <= 20:
                    found = self._find_exact_subset(sub_pool, target, max_k=6)
                    if found:
                        break

            if found:
                max_diff = max(abs((d_bk - bo_dt_cache[bo["id"]]).days) for bo in found)
                self._register_match(
                    [bk["id"]],
                    [bo["id"] for bo in found],
                    f"UPI Settlement ({len(found)}:1)",
                    "High",
                    max_diff,
                )

    def _run_group_matching(
        self,
        bk_tok_cache: dict[str, set[str]],
        bo_tok_cache: dict[str, set[str]],
        bk_dt_cache: dict[str, datetime],
        bo_dt_cache: dict[str, datetime],
        window_days: int,
    ) -> None:
        # Index remaining books by (dc, date)
        bo_by_side_date: dict[tuple[str, str], list[dict[str, Any]]] = defaultdict(list)
        for bo in self.books:
            if bo["id"] not in self.book_to_match:
                bo_by_side_date[(bo["dc"], bo["date"])].append(bo)

        # PASS 3: Many-Book -> 1-Bank (e.g., cross-branch Daimler / Kataria / UPI settlement / Multiple Payees)
        # First prioritize exact-day party-token matches, then +/- window_days
        for day_limit in (0, window_days):
            for bk in self.banks:
                if bk["id"] in self.bank_to_match:
                    continue
                target = _paise(bk["amount"])
                d1 = bk_dt_cache[bk["id"]]
                bt = bk_tok_cache[bk["id"]]

                # Gather candidates within day_limit
                pool: list[dict[str, Any]] = []
                for bo in self.books:
                    if bo["id"] in self.book_to_match or bo["dc"] != bk["dc"]:
                        continue
                    diff = abs((d1 - bo_dt_cache[bo["id"]]).days)
                    if diff <= day_limit and _paise(bo["amount"]) < target:
                        pool.append(bo)

                if len(pool) < 2:
                    continue

                # Party-filtered subset first (high confidence!)
                party_pool = [bo for bo in pool if (bt & bo_tok_cache[bo["id"]])]
                found: list[dict[str, Any]] | None = None
                via_party = False
                if 2 <= len(party_pool) <= 20:
                    found = self._find_exact_subset(party_pool, target, max_k=7)
                    if found:
                        via_party = True

                # Fallback for same-day small pools (e.g. UPI Settlement or Multiple Payees)
                if found is None and day_limit == 0 and 2 <= len(pool) <= 18:
                    found = self._find_exact_subset(pool, target, max_k=5)

                if found:
                    max_diff = max(abs((d1 - bo_dt_cache[bo["id"]]).days) for bo in found)
                    branches = {bo["branch"] for bo in found}
                    label = (
                        f"Group {len(found)}:1 (Multi-Branch)"
                        if len(branches) > 1
                        else f"Group {len(found)}:1"
                    )
                    conf = "High" if via_party else "Medium"
                    self._register_match(
                        [bk["id"]],
                        [bo["id"] for bo in found],
                        label,
                        conf,
                        max_diff,
                    )

        # PASS 4: 1-Book -> Many-Bank (split bank deposits/settlements summing to 1 book voucher)
        for day_limit in (0, window_days):
            for bo in self.books:
                if bo["id"] in self.book_to_match:
                    continue
                target = _paise(bo["amount"])
                d1 = bo_dt_cache[bo["id"]]
                bot = bo_tok_cache[bo["id"]]

                pool = []
                for bk in self.banks:
                    if bk["id"] in self.bank_to_match or bk["dc"] != bo["dc"]:
                        continue
                    diff = abs((d1 - bk_dt_cache[bk["id"]]).days)
                    if diff <= day_limit and _paise(bk["amount"]) < target:
                        pool.append(bk)

                if len(pool) < 2:
                    continue

                party_pool = [bk for bk in pool if (bot & bk_tok_cache[bk["id"]])]
                found = None
                via_party = False
                if 2 <= len(party_pool) <= 16:
                    found = self._find_exact_subset(party_pool, target, max_k=6)
                    if found:
                        via_party = True
                if found is None and day_limit == 0 and 2 <= len(pool) <= 15:
                    found = self._find_exact_subset(pool, target, max_k=4)

                if found:
                    max_diff = max(abs((d1 - bk_dt_cache[bk["id"]]).days) for bk in found)
                    label = f"Group 1:{len(found)} (Split Bank)"
                    conf = "High" if via_party else "Medium"
                    self._register_match(
                        [bk["id"] for bk in found],
                        [bo["id"]],
                        label,
                        conf,
                        max_diff,
                    )

    @staticmethod
    def _find_exact_subset(
        items: list[dict[str, Any]], target_paise: int, max_k: int = 6
    ) -> list[dict[str, Any]] | None:
        # Quick feasibility pruning
        amounts = [_paise(x["amount"]) for x in items]
        if sum(amounts) < target_paise:
            return None
        n = len(items)
        k_limit = min(max_k, n)
        if n > 14:
            k_limit = min(4, k_limit)
        for k in range(2, k_limit + 1):
            for idxs in combinations(range(n), k):
                if sum(amounts[i] for i in idxs) == target_paise:
                    return [items[i] for i in idxs]
        return None

    def _run_netted_journal_matching(
        self,
        bk_tok_cache: dict[str, set[str]],
        bo_tok_cache: dict[str, set[str]],
        bk_dt_cache: dict[str, datetime],
        bo_dt_cache: dict[str, datetime],
        window_days: int,
    ) -> None:
        """Match netted settlements where Book Receipts - Book Journal/Deductions == Bank Credit (or vice versa)."""
        for day_limit in (0, window_days):
            for bk in self.banks:
                if bk["id"] in self.bank_to_match:
                    continue
                target_signed = _paise(bk["amount"]) if bk["dc"] == "C" else -_paise(bk["amount"])
                d1 = bk_dt_cache[bk["id"]]
                bt = bk_tok_cache[bk["id"]]

                cands: list[dict[str, Any]] = []
                for bo in self.books:
                    if bo["id"] in self.book_to_match:
                        continue
                    if abs((d1 - bo_dt_cache[bo["id"]]).days) <= day_limit and (bt & bo_tok_cache[bo["id"]]):
                        cands.append(bo)

                if len(cands) < 2:
                    continue
                # Only apply when there are mixed sides (e.g. Receipts + Journal deductions)
                if len({bo["dc"] for bo in cands}) < 2:
                    continue

                def signed_paise(arr: list[dict[str, Any]] | tuple[dict[str, Any], ...]) -> int:
                    return sum(_paise(x["debit"]) - _paise(x["credit"]) for x in arr)

                found: list[dict[str, Any]] | None = None
                if signed_paise(cands) == target_signed:
                    found = cands
                elif len(cands) <= 15:
                    for k in range(2, min(8, len(cands) + 1)):
                        for comb in combinations(cands, k):
                            if len({bo["dc"] for bo in comb}) >= 2 and signed_paise(comb) == target_signed:
                                found = list(comb)
                                break
                        if found:
                            break

                if found:
                    max_diff = max(abs((d1 - bo_dt_cache[bo["id"]]).days) for bo in found)
                    self._register_match(
                        [bk["id"]],
                        [bo["id"] for bo in found],
                        f"Group {len(found)}:1 (Netted w/ Journal)",
                        "High",
                        max_diff,
                    )

    def manual_match(
        self,
        bank_ids: list[str],
        book_ids: list[str],
        note: str = "",
        allow_variance: bool = False,
    ) -> dict[str, Any]:
        if not bank_ids or not book_ids:
            raise ValueError("Select at least one Bank transaction and one Book transaction.")
        for bid in bank_ids:
            if bid not in self.bank_by_id:
                raise ValueError(f"Unknown bank transaction id: {bid}")
            if bid in self.bank_to_match:
                raise ValueError(f"Bank transaction {bid} is already matched.")
        for boid in book_ids:
            if boid not in self.book_by_id:
                raise ValueError(f"Unknown book transaction id: {boid}")
            if boid in self.book_to_match:
                raise ValueError(f"Book transaction {boid} is already matched.")

        bks = [self.bank_by_id[i] for i in bank_ids]
        bos = [self.book_by_id[i] for i in book_ids]

        # Compare signed net amounts: Bank (+C / -D) vs Book (+Debit / -Credit)
        bk_net = round(sum(b["amount"] if b["dc"] == "C" else -b["amount"] for b in bks), 2)
        bo_net = round(sum(bo["debit"] - bo["credit"] for bo in bos), 2)
        diff = round(bk_net - bo_net, 2)
        if abs(diff) > 0.01 and not allow_variance:
            raise ValueError(
                f"Signed net totals do not balance: Bank ₹{bk_net:,.2f} vs Book ₹{bo_net:,.2f} (Diff ₹{diff:,.2f}). Enable 'Allow diff' to force match."
            )

        dates_bk = [_parse_dt(b["date"]) for b in bks]
        dates_bo = [_parse_dt(b["date"]) for b in bos]
        max_diff = max(abs((d1 - d2).days) for d1 in dates_bk for d2 in dates_bo)
        has_mixed_book = len({bo["dc"] for bo in bos}) > 1
        label = (
            "Manual 1:1"
            if len(bks) == 1 and len(bos) == 1
            else f"Manual {len(bos)}:{len(bks)}" + (" (Netted)" if has_mixed_book else "")
        )
        return self._register_match(
            bank_ids, book_ids, label, "Verified", max_diff, note=note, created_by="manual"
        )

    def unmatch(self, match_id: str) -> bool:
        target = None
        for idx, m in enumerate(self.matches):
            if m["id"] == match_id:
                target = idx
                break
        if target is None:
            return False
        m = self.matches.pop(target)
        for bid in m["bank_ids"]:
            self.bank_to_match.pop(bid, None)
        for boid in m["book_ids"]:
            self.book_to_match.pop(boid, None)
        return True

    def find_candidates(
        self, selected_bank_ids: list[str], selected_book_ids: list[str], limit: int = 25
    ) -> dict[str, Any]:
        """Suggest top matching opposite-side unmatched items (including Journal/Contra offsets) for current selection."""
        bk_sel = [self.bank_by_id[i] for i in selected_bank_ids if i in self.bank_by_id]
        bo_sel = [self.book_by_id[i] for i in selected_book_ids if i in self.book_by_id]

        bk_net = round(sum(x["amount"] if x["dc"] == "C" else -x["amount"] for x in bk_sel), 2)
        bo_net = round(sum(x["debit"] - x["credit"] for x in bo_sel), 2)

        suggested_bank_ids: list[str] = []
        suggested_book_ids: list[str] = []

        if bk_sel and not bo_sel:
            side = bk_sel[0]["dc"] if len({x["dc"] for x in bk_sel}) == 1 else None
            ref_date = _parse_dt(bk_sel[0]["date"])
            ref_toks = set().union(*[_bank_tokens(x) for x in bk_sel])
            bk_abs = abs(bk_net)
            scored = []
            for bo in self.books:
                if bo["id"] in self.book_to_match:
                    continue
                sim = len(ref_toks & _book_tokens(bo))
                # Allow opposite-side Journal/Contra entries if party tokens match!
                if side and bo["dc"] != side and not (sim > 0 and bo.get("vch_type", "").lower() in ("journal", "contra")):
                    continue
                ddiff = abs((ref_date - _parse_dt(bo["date"])).days)
                if ddiff > 20:
                    continue
                amt_diff = abs(bo["amount"] - bk_abs)
                exact_amt = 1 if (amt_diff < 0.01 and (not side or bo["dc"] == side)) else 0
                part_of_sum = 1 if (sim > 0 and (bo["amount"] < bk_abs or bo.get("vch_type", "").lower() == "journal")) else 0
                rank = (exact_amt * 1000) + (part_of_sum * 300) + (sim * 80) - (ddiff * 8) - min(amt_diff / 1000.0, 50)
                scored.append((rank, bo["id"]))
            scored.sort(reverse=True)
            suggested_book_ids = [i for _, i in scored[:limit]]

        elif bo_sel and not bk_sel:
            side = bo_sel[0]["dc"] if len({x["dc"] for x in bo_sel}) == 1 else None
            ref_date = _parse_dt(bo_sel[0]["date"])
            ref_toks = set().union(*[_book_tokens(x) for x in bo_sel])
            bo_abs = abs(bo_net)
            scored = []
            for bk in self.banks:
                if bk["id"] in self.bank_to_match:
                    continue
                if side and bk["dc"] != side:
                    continue
                ddiff = abs((ref_date - _parse_dt(bk["date"])).days)
                if ddiff > 20:
                    continue
                sim = len(ref_toks & _bank_tokens(bk))
                amt_diff = abs(bk["amount"] - bo_abs)
                exact_amt = 1 if amt_diff < 0.01 else 0
                part_of_sum = 1 if (bk["amount"] < bo_abs and sim > 0) else 0
                rank = (exact_amt * 1000) + (part_of_sum * 300) + (sim * 80) - (ddiff * 8) - min(amt_diff / 1000.0, 50)
                scored.append((rank, bk["id"]))
            scored.sort(reverse=True)
            suggested_bank_ids = [i for _, i in scored[:limit]]

        elif bk_sel and bo_sel:
            # Signed gap: what Book signed amount (+Dr / -Cr) closes `bk_net - bo_net`?
            signed_gap = round(bk_net - bo_net, 2)
            if abs(signed_gap) > 0.01:
                ref_date = _parse_dt(bk_sel[0]["date"])
                ref_toks = set().union(*[_bank_tokens(x) for x in bk_sel], *[_book_tokens(x) for x in bo_sel])
                # Suggest Book items whose signed amount (debit - credit) matches signed_gap!
                scored_bo = []
                for bo in self.books:
                    if bo["id"] in self.book_to_match or bo["id"] in selected_book_ids:
                        continue
                    ddiff = abs((ref_date - _parse_dt(bo["date"])).days)
                    if ddiff > 20:
                        continue
                    bo_s = round(bo["debit"] - bo["credit"], 2)
                    # Same sign as signed_gap
                    if (signed_gap > 0 and bo_s <= 0) or (signed_gap < 0 and bo_s >= 0):
                        continue
                    gap = abs(bo_s - signed_gap)
                    sim = len(ref_toks & _book_tokens(bo))
                    rank = (1000 if gap < 0.01 else 0) + (sim * 80) - (ddiff * 8) - min(gap / 100.0, 50)
                    scored_bo.append((rank, bo["id"]))
                scored_bo.sort(reverse=True)
                suggested_book_ids = [i for _, i in scored_bo[:limit]]

                # Also suggest Bank items whose signed amount closes -signed_gap
                need_bk = round(-signed_gap, 2)
                scored_bk = []
                for bk in self.banks:
                    if bk["id"] in self.bank_to_match or bk["id"] in selected_bank_ids:
                        continue
                    ddiff = abs((ref_date - _parse_dt(bk["date"])).days)
                    if ddiff > 20:
                        continue
                    bk_s = bk["amount"] if bk["dc"] == "C" else -bk["amount"]
                    if (need_bk > 0 and bk_s <= 0) or (need_bk < 0 and bk_s >= 0):
                        continue
                    gap = abs(bk_s - need_bk)
                    sim = len(ref_toks & _bank_tokens(bk))
                    rank = (1000 if gap < 0.01 else 0) + (sim * 80) - (ddiff * 8) - min(gap / 100.0, 50)
                    scored_bk.append((rank, bk["id"]))
                scored_bk.sort(reverse=True)
                suggested_bank_ids = [i for _, i in scored_bk[:limit]]

        return {
            "suggested_bank_ids": suggested_bank_ids,
            "suggested_book_ids": suggested_book_ids,
        }

    def get_summary_counts(self) -> dict[str, Any]:
        matched_bk = len(self.bank_to_match)
        matched_bo = len(self.book_to_match)
        total_bk = len(self.banks)
        total_bo = len(self.books)
        return {
            "total_bank": total_bk,
            "matched_bank": matched_bk,
            "unmatched_bank": total_bk - matched_bk,
            "total_book": total_bo,
            "matched_book": matched_bo,
            "unmatched_book": total_bo - matched_bo,
            "match_groups": len(self.matches),
            "bank_match_pct": round((matched_bk / total_bk) * 100, 1) if total_bk else 0.0,
            "book_match_pct": round((matched_bo / total_bo) * 100, 1) if total_bo else 0.0,
        }

    def compute_brs_summary(
        self,
        month: str | None = None,
        branches: list[str] | None = None,
    ) -> dict[str, Any]:
        """Compute full As Per Bank vs As Per Book reconciliation statement."""
        active_branches = set(branches) if branches else {f["branch"] for f in self.book_files}
        all_branches = {f["branch"] for f in self.book_files}
        is_all_branches = active_branches == all_branches

        # Date filter
        def in_month(d: str) -> bool:
            if not month or month == "ALL":
                return True
            return d.startswith(month)

        def before_month(d: str) -> bool:
            if not month or month == "ALL":
                return False
            return d[:7] < month

        # Bank balances
        # Sort bank_files chronologically by from_date
        sorted_bank_files = sorted(
            self.bank_files, key=lambda m: (m.get("from_date") or "9999-99-99", m["file"])
        )
        initial_bank_open = 0.0
        for bf in sorted_bank_files:
            if bf.get("opening_balance") is not None:
                initial_bank_open = float(bf["opening_balance"])
                break

        prior_bank_net = sum(
            (b["amount"] if b["dc"] == "C" else -b["amount"])
            for b in self.banks
            if before_month(b["date"])
        )
        period_bank = [b for b in self.banks if in_month(b["date"])]
        bank_credits = round(sum(b["amount"] for b in period_bank if b["dc"] == "C"), 2)
        bank_debits = round(sum(b["amount"] for b in period_bank if b["dc"] == "D"), 2)
        bank_opening = round(initial_bank_open + prior_bank_net, 2)
        bank_closing = round(bank_opening + bank_credits - bank_debits, 2)

        # Book balances (combined across selected branches)
        selected_book_files = [bf for bf in self.book_files if bf["branch"] in active_branches]
        initial_book_open = round(
            sum(float(bf.get("opening_balance_signed") or 0.0) for bf in selected_book_files), 2
        )
        prior_book_net = sum(
            (bo["debit"] - bo["credit"])
            for bo in self.books
            if bo["branch"] in active_branches and before_month(bo["date"])
        )
        period_book = [
            bo for bo in self.books if bo["branch"] in active_branches and in_month(bo["date"])
        ]
        book_debits = round(sum(bo["debit"] for bo in period_book), 2)
        book_credits = round(sum(bo["credit"] for bo in period_book), 2)
        book_opening = round(initial_book_open + prior_book_net, 2)
        book_closing = round(book_opening + book_debits - book_credits, 2)

        # Unmatched totals for the period
        unm_bk_c = round(
            sum(b["amount"] for b in period_bank if b["dc"] == "C" and b["id"] not in self.bank_to_match),
            2,
        )
        unm_bk_d = round(
            sum(b["amount"] for b in period_bank if b["dc"] == "D" and b["id"] not in self.bank_to_match),
            2,
        )
        unm_bo_dr = round(
            sum(bo["debit"] for bo in period_book if bo["id"] not in self.book_to_match),
            2,
        )
        unm_bo_cr = round(
            sum(bo["credit"] for bo in period_book if bo["id"] not in self.book_to_match),
            2,
        )

        # Cross-period / manual variance adjustment:
        # Matched pairs where one side is in this month and the other side cleared in an adjacent month!
        # Or manual variance adjustments!
        cross_period_adj = 0.0
        if month and month != "ALL":
            # Net matched in period on book side minus net matched in period on bank side
            m_bo_net = sum(
                (bo["debit"] - bo["credit"])
                for bo in period_book
                if bo["id"] in self.book_to_match
            )
            m_bk_net = sum(
                (b["amount"] if b["dc"] == "C" else -b["amount"])
                for b in period_bank
                if b["id"] in self.bank_to_match
            )
            cross_period_adj = round(m_bo_net - m_bk_net, 2)
        else:
            # In ALL mode, check if any manual variance exists
            m_bo_net = sum(
                (bo["debit"] - bo["credit"])
                for bo in period_book
                if bo["id"] in self.book_to_match
            )
            m_bk_net = sum(
                (b["amount"] if b["dc"] == "C" else -b["amount"])
                for b in period_bank
                if b["id"] in self.bank_to_match
            )
            cross_period_adj = round(m_bo_net - m_bk_net, 2)

        opening_diff = round(book_opening - bank_opening, 2)
        reconciled_book_closing = round(
            bank_closing
            + unm_bo_dr
            - unm_bo_cr
            - unm_bk_c
            + unm_bk_d
            + opening_diff
            + cross_period_adj,
            2,
        )

        # Branch breakdown
        branch_breakdown = []
        for bf in self.book_files:
            br = bf["branch"]
            br_txs = [bo for bo in self.books if bo["branch"] == br and in_month(bo["date"])]
            br_matched = [bo for bo in br_txs if bo["id"] in self.book_to_match]
            br_prior = sum(
                (bo["debit"] - bo["credit"])
                for bo in self.books
                if bo["branch"] == br and before_month(bo["date"])
            )
            br_open = round(float(bf.get("opening_balance_signed") or 0.0) + br_prior, 2)
            br_dr = round(sum(bo["debit"] for bo in br_txs), 2)
            br_cr = round(sum(bo["credit"] for bo in br_txs), 2)
            br_close = round(br_open + br_dr - br_cr, 2)
            branch_breakdown.append(
                {
                    "branch": br,
                    "file": bf["file"],
                    "opening_signed": br_open,
                    "total_debit": br_dr,
                    "total_credit": br_cr,
                    "closing_signed": br_close,
                    "tx_count": len(br_txs),
                    "matched_count": len(br_matched),
                    "unmatched_count": len(br_txs) - len(br_matched),
                    "unmatched_debit": round(
                        sum(bo["debit"] for bo in br_txs if bo["id"] not in self.book_to_match), 2
                    ),
                    "unmatched_credit": round(
                        sum(bo["credit"] for bo in br_txs if bo["id"] not in self.book_to_match), 2
                    ),
                }
            )

        # Monthly breakdown
        months = sorted({b["date"][:7] for b in self.banks} | {b["date"][:7] for b in self.books})
        monthly_breakdown = []
        for m in months:
            mbk = [b for b in self.banks if b["date"].startswith(m)]
            mbo = [b for b in self.books if b["branch"] in active_branches and b["date"].startswith(m)]
            mbk_m = sum(1 for b in mbk if b["id"] in self.bank_to_match)
            mbo_m = sum(1 for b in mbo if b["id"] in self.book_to_match)
            monthly_breakdown.append(
                {
                    "month": m,
                    "bank_count": len(mbk),
                    "bank_matched": mbk_m,
                    "bank_unmatched": len(mbk) - mbk_m,
                    "bank_credits": round(sum(b["amount"] for b in mbk if b["dc"] == "C"), 2),
                    "bank_debits": round(sum(b["amount"] for b in mbk if b["dc"] == "D"), 2),
                    "book_count": len(mbo),
                    "book_matched": mbo_m,
                    "book_unmatched": len(mbo) - mbo_m,
                    "book_debits": round(sum(b["debit"] for b in mbo), 2),
                    "book_credits": round(sum(b["credit"] for b in mbo), 2),
                }
            )

        return {
            "period": month or "ALL",
            "is_all_branches": is_all_branches,
            "active_branches": sorted(active_branches),
            "bank": {
                "opening_balance": bank_opening,
                "total_credits": bank_credits,
                "total_debits": bank_debits,
                "closing_balance": bank_closing,
                "tx_count": len(period_bank),
                "matched_count": sum(1 for b in period_bank if b["id"] in self.bank_to_match),
                "unmatched_count": sum(1 for b in period_bank if b["id"] not in self.bank_to_match),
                "unmatched_credits": unm_bk_c,
                "unmatched_debits": unm_bk_d,
            },
            "book": {
                "opening_balance": book_opening,
                "total_debits": book_debits,
                "total_credits": book_credits,
                "closing_balance": book_closing,
                "tx_count": len(period_book),
                "matched_count": sum(1 for b in period_book if b["id"] in self.book_to_match),
                "unmatched_count": sum(1 for b in period_book if b["id"] not in self.book_to_match),
                "unmatched_debits": unm_bo_dr,
                "unmatched_credits": unm_bo_cr,
            },
            "bridge": {
                "balance_as_per_bank": bank_closing,
                "add_unmatched_book_receipts": unm_bo_dr,
                "less_unmatched_book_payments": unm_bo_cr,
                "less_unmatched_bank_credits": unm_bk_c,
                "add_unmatched_bank_debits": unm_bk_d,
                "opening_balance_diff": opening_diff,
                "cross_period_timing_adj": cross_period_adj,
                "reconciled_book_balance": reconciled_book_closing,
                "actual_book_balance": book_closing,
                "residual_diff": round(book_closing - reconciled_book_closing, 2),
            },
            "branch_breakdown": branch_breakdown,
            "monthly_breakdown": monthly_breakdown,
        }
