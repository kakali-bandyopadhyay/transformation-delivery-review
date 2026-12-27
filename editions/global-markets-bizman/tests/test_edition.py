"""Tests for the Global Markets business-management edition.

Run from the repository root:  python -m pytest -q editions/global-markets-bizman/tests
The LibreOffice cross-check runs only when soffice is on PATH.
"""
import csv
import hashlib
import shutil
import subprocess
import sys
from pathlib import Path

import pytest
from openpyxl import load_workbook

ED = Path(__file__).resolve().parents[1]
REPO = ED.parents[1]
sys.path.insert(0, str(ED))
import build_edition as be  # noqa: E402

# Main pack must be untouched by this edition (hashes at commit 9b057d5).
MAIN_PACK = {
    "out/delivery_review.pdf": "c78ba539b22d725ce8afbe53acc548e9c8ff09320e19334b1245307557a1ee6b",
    "out/delivery_review_model.xlsx": "9202ec70a4f09c009ee7c2e4388356aafa31b23f51a10f34df7bbf0876c1c183",
    "out/page_trace.csv": "e0032cc7083b36d086bf7bec0ea1ca6a448029c763e712f98096484729d8f991",
}


@pytest.fixture(scope="module")
def built():
    return be.main()


def test_main_pack_unchanged(built):
    for rel, digest in MAIN_PACK.items():
        f = REPO / rel
        if not f.exists():
            pytest.skip("main pack not present (edition copied outside the repo)")
        assert hashlib.sha256(f.read_bytes()).hexdigest() == digest, rel


def test_totals_reconcile(built):
    m = built["model"]
    assert abs(sum(t["h1_budget"] for t in m["teams"]) - m["division"]["h1_budget"]) < 1e-9
    assert abs(sum(t["h1_actual"] for t in m["teams"]) - m["division"]["h1_actual"]) < 1e-9
    assert abs(sum(l["annual"] for l in m["lines"]) / 2 - m["division"]["h1_budget"]) < 1e-9
    assert abs(sum(v["share_pct"] for v in m["vendors"]) - 100) < 1e-9


def test_treasury_matches_source(built):
    tr = built["model"]["treasury"]
    with open(ED / "inputs" / "run_summary.csv", newline="") as f:
        s = next(csv.DictReader(f))
    assert abs(tr["financing"] + tr["margin_funding"] - float(s["objective_usd"]) / 1e6) < 1e-6
    assert abs(tr["annualised"] - tr["objective"] * 360 / tr["horizon_days"]) < 1e-9


def test_rag_logic(built):
    for c in built["model"]["controls"]:
        v = round(c["value"], 6)
        want = "Red" if v >= c["red"] else "Amber" if v >= c["amber"] else "Green"
        assert c["rag"] == want, c["metric"]


def test_trace_covers_pdf(built):
    rows = list(csv.DictReader(open(ED / "out" / "gm_page_trace.csv", newline="")))
    assert len(rows) > 60
    assert {int(r["page"]) for r in rows} == {1, 2, 3, 4, 5}
    assert all("!" in r["cell"] for r in rows)


def test_labels_and_no_firm_names():
    banned = ["man group", "man ahl", "man numeric", "glg"]
    for f in ["params.yaml", "build_edition.py", "README.md", "memo/strategy_memo.md"]:
        p = ED / f
        if p.exists():
            text = p.read_text(encoding="utf-8").lower()
            assert not any(b in text for b in banned), f
    assert "simulated data" in (ED / "params.yaml").read_text().lower()


@pytest.mark.skipif(shutil.which("soffice") is None, reason="LibreOffice not installed")
def test_workbook_formulas_match_python(built, tmp_path):
    subprocess.run(["soffice", "--headless", "--convert-to", "xlsx", "--outdir", str(tmp_path),
                    str(ED / "out" / "gm_business_model.xlsx")], check=True, capture_output=True, timeout=180)
    wb = load_workbook(tmp_path / "gm_business_model.xlsx", data_only=True)
    trace = list(csv.DictReader(open(ED / "out" / "gm_page_trace.csv", newline="")))
    for r in trace:
        sheet, cell = r["cell"].split("!")
        val = wb[sheet][cell].value
        printed = r["printed"]
        if printed in ("Green", "Amber", "Red"):
            assert val == printed, r
        else:
            assert val is not None, r
            decimals = len(printed.split(".")[1]) if "." in printed else 0
            assert format(float(val), f"+.{decimals}f" if printed.startswith(("+", "-")) else f".{decimals}f") == printed, r
    cells = built["cells"]
    sheet, cell = cells["checks|all"].split("!")
    assert wb[sheet][cell].value is True
