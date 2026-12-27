"""Global Markets business-management edition.

Builds, from params.yaml and the margin-and-financing-lab run_42 outputs in inputs/:
  out/gm_business_model.xlsx  - live-formula workbook (BUDGET, HEADCOUNT, VENDORS, TREASURY, CONTROLS, DECISIONS, CHECKS)
  out/gm_mi_pack.pdf          - five-page monthly MI pack
  out/gm_page_trace.csv       - every figure printed in the PDF -> sheet!cell

Simulated data - not observed results. Generic, unnamed firm. This edition does not read or
write anything in the repository's main pack (generator/, out/).
"""
from __future__ import annotations

import csv
import datetime as dt
from pathlib import Path

import yaml
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

HERE = Path(__file__).resolve().parent
OUT = HERE / "out"
INP = HERE / "inputs"
LABEL = "Simulated data - not observed results"


# ---------------------------------------------------------------- model (single source of truth)
def rag(value: float, amber: float, red: float) -> str:
    if value >= red:
        return "Red"
    if value >= amber:
        return "Amber"
    return "Green"


def load_treasury() -> dict:
    with open(INP / "run_summary.csv", newline="") as f:
        s = next(csv.DictReader(f))
    with open(INP / "20_margin_by_pb.csv", newline="") as f:
        pbs = [
            {"pb": r["pb_id"], "margin": float(r["margin_usd"]) / 1e6,
             "limit": float(r["counterparty_limit_usd"]) / 1e6, "used_pct": float(r["used_pct"])}
            for r in csv.DictReader(f)
        ]
    with open(INP / "sensitivity_summary.csv", newline="") as f:
        sens = {r["scenario"]: float(r["objective_usd"]) / 1e6 for r in csv.DictReader(f)}
    return {
        "horizon_days": int(s["horizon_days"]),
        "financing": float(s["financing_usd"]) / 1e6,
        "margin_funding": float(s["margin_funding_usd"]) / 1e6,
        "objective": float(s["objective_usd"]) / 1e6,
        "total_margin": float(s["total_margin_usd"]) / 1e6,
        "pbs": pbs,
        "rate_x125": sens["base_rate_x1.25"],
    }


def build_model(p: dict) -> dict:
    lines = []
    for b in p["budget"]:
        h1b = b["annual"] / 2
        h1a = round(h1b * b["h1_factor"], 3)
        lines.append({**b, "h1_budget": h1b, "h1_actual": h1a, "var": h1a - h1b,
                      "var_pct": (h1a - h1b) / h1b * 100})
    teams = []
    for t in dict.fromkeys(l["team"] for l in lines):
        tl = [l for l in lines if l["team"] == t]
        bud, act = sum(l["h1_budget"] for l in tl), sum(l["h1_actual"] for l in tl)
        teams.append({"team": t, "h1_budget": bud, "h1_actual": act, "var": act - bud,
                      "var_pct": (act - bud) / bud * 100})
    div_b, div_a = sum(t["h1_budget"] for t in teams), sum(t["h1_actual"] for t in teams)
    division = {"h1_budget": div_b, "h1_actual": div_a, "var": div_a - div_b,
                "var_pct": (div_a - div_b) / div_b * 100}
    compute = next(l for l in lines if l["line"] == "Compute and cloud")

    hc = [{**h, "vacancies": h["approved"] - h["actual"],
           "vacancy_pct": (h["approved"] - h["actual"]) / h["approved"] * 100} for h in p["headcount"]]
    hc_tot = {k: sum(h[k] for h in hc) for k in ("approved", "actual", "open_reqs", "leavers_ytd", "single_holder_roles")}
    hc_tot["vacancy_pct"] = (hc_tot["approved"] - hc_tot["actual"]) / hc_tot["approved"] * 100

    review = dt.date.fromisoformat(p["review_date"])
    total_spend = sum(v["h1_spend"] for v in p["vendors"])
    vendors = []
    for v in p["vendors"]:
        days = (dt.date.fromisoformat(v["renewal"]) - review).days
        vendors.append({**v, "run_rate": v["h1_spend"] * 2,
                        "vs_contract_pct": (v["h1_spend"] * 2 / v["contract"] - 1) * 100,
                        "share_pct": v["h1_spend"] / total_spend * 100, "days_to_renewal": days,
                        "in_window": 0 <= days <= p["renewal_window_days"]})
    critical_renewals = sum(1 for v in vendors if v["critical"] and v["in_window"])

    tr = load_treasury()
    factor = 360 / tr["horizon_days"]
    tr["annualised"] = tr["objective"] * factor
    tr["budget"] = p["treasury"]["financing_budget_annual"]
    tr["vs_budget_pct"] = (tr["annualised"] / tr["budget"] - 1) * 100
    tr["max_used_pct"] = max(b["used_pct"] for b in tr["pbs"])
    tr["max_used_pb"] = max(tr["pbs"], key=lambda b: b["used_pct"])["pb"]
    tr["rate_shock_pct"] = (tr["rate_x125"] / tr["objective"] - 1) * 100

    th, tp, cp = p["thresholds"], p["treasury"], p["controls"]
    controls = [
        ("Division cost variance vs H1 budget (%)", division["var_pct"], th["division_variance_pct"]),
        ("Compute and cloud variance vs H1 budget (%)", compute["var_pct"], th["compute_variance_pct"]),
        ("Vacancy rate vs approved headcount (%)", hc_tot["vacancy_pct"], th["vacancy_rate_pct"]),
        ("Critical vendor renewals in next 90 days (count)", critical_renewals, th["critical_renewals_90d"]),
        ("Roles with a single holder (count)", hc_tot["single_holder_roles"], th["single_holder_roles"]),
        ("Financing run-rate vs budget (%)", tr["vs_budget_pct"], th["financing_runrate_vs_budget_pct"]),
        (f"Highest counterparty margin usage ({tr['max_used_pb']}, %)", tr["max_used_pct"],
         {"amber": tp["margin_usage_amber_pct"], "red": tp["margin_usage_red_pct"]}),
        ("Overdue control attestations (count)", cp["overdue_attestations"]["value"], cp["overdue_attestations"]),
        ("Incidents with P&L impact (count)", cp["incidents_pnl_impact"]["value"], cp["incidents_pnl_impact"]),
    ]
    controls = [{"metric": m, "value": v, "amber": t["amber"], "red": t["red"],
                 "rag": rag(round(v, 6), t["amber"], t["red"])} for m, v, t in controls]
    return {"lines": lines, "teams": teams, "division": division, "compute": compute, "hc": hc,
            "hc_tot": hc_tot, "vendors": vendors, "critical_renewals": critical_renewals,
            "treasury": tr, "controls": controls}


# ---------------------------------------------------------------- workbook (live formulas)
BOLD = Font(bold=True)
HEAD = PatternFill("solid", fgColor="DDE3EA")


def header(ws, cols):
    ws.append(cols)
    for c in ws[ws.max_row]:
        c.font, c.fill = BOLD, HEAD


def write_workbook(p: dict, m: dict, path: Path) -> dict:
    """Write formulas; return cell map {key: 'SHEET!A1'} for the trace."""
    wb = Workbook()
    cells: dict[str, str] = {}

    ws = wb.active
    ws.title = "BUDGET"
    ws.append([LABEL])
    header(ws, ["Team", "Cost line", "Annual budget $m", "H1 budget $m", "H1 actual $m", "Variance $m", "Variance %", "Basis"])
    first = ws.max_row + 1
    for l in m["lines"]:
        r = ws.max_row + 1
        ws.append([l["team"], l["line"], l["annual"], f"=C{r}/2", l["h1_actual"], f"=E{r}-D{r}",
                   f"=IF(D{r}=0,0,F{r}/D{r}*100)", l["basis"]])
        cells[f"line|{l['team']}|{l['line']}|var_pct"] = f"BUDGET!G{r}"
        cells[f"line|{l['team']}|{l['line']}|h1_actual"] = f"BUDGET!E{r}"
        cells[f"line|{l['team']}|{l['line']}|h1_budget"] = f"BUDGET!D{r}"
    last = ws.max_row
    ws.append([])
    header(ws, ["Team total", "", "", "H1 budget $m", "H1 actual $m", "Variance $m", "Variance %"])
    for t in m["teams"] + [{"team": "Division"}]:
        r = ws.max_row + 1
        crit = f'A{first}:A{last},"{t["team"]}",' if t["team"] != "Division" else None
        d = f"=SUMIF(A{first}:A{last},\"{t['team']}\",D{first}:D{last})" if crit else f"=SUM(D{first}:D{last})"
        e = f"=SUMIF(A{first}:A{last},\"{t['team']}\",E{first}:E{last})" if crit else f"=SUM(E{first}:E{last})"
        ws.append([t["team"], "", "", d, e, f"=E{r}-D{r}", f"=F{r}/D{r}*100"])
        for k, col in (("h1_budget", "D"), ("h1_actual", "E"), ("var", "F"), ("var_pct", "G")):
            cells[f"team|{t['team']}|{k}"] = f"BUDGET!{col}{r}"

    ws = wb.create_sheet("HEADCOUNT")
    ws.append([LABEL])
    header(ws, ["Team", "Approved", "Actual", "Vacancies", "Vacancy %", "Open reqs", "Leavers YTD", "Single-holder roles"])
    f0 = ws.max_row + 1
    for h in m["hc"]:
        r = ws.max_row + 1
        ws.append([h["team"], h["approved"], h["actual"], f"=B{r}-C{r}", f"=D{r}/B{r}*100",
                   h["open_reqs"], h["leavers_ytd"], h["single_holder_roles"]])
        cells[f"hc|{h['team']}|vacancy_pct"] = f"HEADCOUNT!E{r}"
    f1 = ws.max_row
    r = ws.max_row + 1
    ws.append(["Division", f"=SUM(B{f0}:B{f1})", f"=SUM(C{f0}:C{f1})", f"=B{r}-C{r}", f"=D{r}/B{r}*100",
               f"=SUM(F{f0}:F{f1})", f"=SUM(G{f0}:G{f1})", f"=SUM(H{f0}:H{f1})"])
    hc_total_row = r
    cells["hc|Division|vacancy_pct"] = f"HEADCOUNT!E{r}"
    cells["hc|Division|single_holder_roles"] = f"HEADCOUNT!H{r}"

    ws = wb.create_sheet("VENDORS")
    ws.append([LABEL])
    ws.append(["Review date", dt.date.fromisoformat(p["review_date"]), "Renewal window (days)", p["renewal_window_days"]])
    header(ws, ["Vendor", "Team", "Category", "Annual contract $m", "H1 spend $m", "Run-rate $m",
                "Run-rate vs contract %", "Share of H1 spend %", "Renewal", "Days to renewal", "Critical", "In window"])
    v0 = ws.max_row + 1
    v1 = v0 + len(m["vendors"]) - 1
    for v in m["vendors"]:
        r = ws.max_row + 1
        ws.append([v["vendor"], v["team"], v["category"], v["contract"], v["h1_spend"], f"=E{r}*2",
                   f"=(F{r}/D{r}-1)*100", f"=E{r}/SUM($E${v0}:$E${v1})*100",
                   dt.date.fromisoformat(v["renewal"]), f"=I{r}-$B$2", "Y" if v["critical"] else "N",
                   f'=IF(AND(J{r}>=0,J{r}<=$D$2),"Y","N")'])
        ws.cell(r, 9).number_format = "yyyy-mm-dd"
        cells[f"vendor|{v['vendor']}|vs_contract_pct"] = f"VENDORS!G{r}"
        cells[f"vendor|{v['vendor']}|days_to_renewal"] = f"VENDORS!J{r}"
    ws.cell(2, 2).number_format = "yyyy-mm-dd"
    r = ws.max_row + 2
    ws.cell(r, 1, "Critical renewals in window")
    ws.cell(r, 2, f'=COUNTIFS(K{v0}:K{v1},"Y",L{v0}:L{v1},"Y")')
    cells["vendor|critical_renewals"] = f"VENDORS!B{r}"

    ws = wb.create_sheet("TREASURY")
    tr = m["treasury"]
    ws.append([LABEL + "; source: margin-and-financing-lab, reports/run_42 (seed 42)"])
    header(ws, ["Item", "Value", "Unit", "Source"])
    rows = [("Horizon", tr["horizon_days"], "days", "run_summary.csv"),
            ("Financing cost", tr["financing"], "$m over horizon", "run_summary.csv"),
            ("Margin funding cost", tr["margin_funding"], "$m over horizon", "run_summary.csv"),
            ("Total (objective)", "=B4+B5", "$m over horizon", "formula"),
            ("Annualised (x 360/horizon)", "=B6*360/B3", "$m", "formula"),
            ("Budget (financing + margin funding)", tr["budget"], "$m annual", "params.yaml"),
            ("Run-rate vs budget", "=(B7/B8-1)*100", "%", "formula"),
            ("Objective at base rate x1.25", tr["rate_x125"], "$m over horizon", "sensitivity_summary.csv"),
            ("Rate shock impact", "=(B10/B6-1)*100", "%", "formula")]
    for row in rows:
        ws.append(list(row))
    cells.update({"tr|financing": "TREASURY!B4", "tr|margin_funding": "TREASURY!B5", "tr|objective": "TREASURY!B6",
                  "tr|annualised": "TREASURY!B7", "tr|budget": "TREASURY!B8", "tr|vs_budget_pct": "TREASURY!B9",
                  "tr|rate_shock_pct": "TREASURY!B11"})
    ws.append([])
    header(ws, ["Prime broker", "Margin $m", "Counterparty limit $m", "Usage %"])
    p0 = ws.max_row + 1
    for b in tr["pbs"]:
        r = ws.max_row + 1
        ws.append([b["pb"], b["margin"], b["limit"], f"=B{r}/C{r}*100"])
        cells[f"pb|{b['pb']}|used_pct"] = f"TREASURY!D{r}"
    p1 = ws.max_row
    r = ws.max_row + 1
    ws.append(["Highest usage", "", "", f"=MAX(D{p0}:D{p1})"])
    cells["tr|max_used_pct"] = f"TREASURY!D{r}"

    ws = wb.create_sheet("CONTROLS")
    ws.append([LABEL + "; illustrative controls and risk-appetite style register, not any firm's framework"])
    header(ws, ["Metric", "Value", "Amber at", "Red at", "RAG"])
    refs = [cells["team|Division|var_pct"], cells["line|Algo Research|Compute and cloud|var_pct"],
            cells["hc|Division|vacancy_pct"], cells["vendor|critical_renewals"],
            cells["hc|Division|single_holder_roles"], cells["tr|vs_budget_pct"], cells["tr|max_used_pct"], None, None]
    for c, ref in zip(m["controls"], refs):
        r = ws.max_row + 1
        ws.append([c["metric"], f"={ref}" if ref else c["value"], c["amber"], c["red"],
                   f'=IF(ROUND(B{r},6)>=D{r},"Red",IF(ROUND(B{r},6)>=C{r},"Amber","Green"))'])
        cells[f"ctl|{c['metric']}|value"] = f"CONTROLS!B{r}"
        cells[f"ctl|{c['metric']}|rag"] = f"CONTROLS!E{r}"

    ws = wb.create_sheet("DECISIONS")
    ws.append([LABEL + "; decisions the pack forces, presented as such"])
    header(ws, ["ID", "Decision", "Owner", "Due"])
    for d in decisions(m):
        ws.append(list(d))

    ws = wb.create_sheet("CHECKS")
    ws.append([LABEL])
    header(ws, ["Check", "Result"])
    checks = [
        ("Team H1 budgets sum to division", f"=ABS({cells['team|Global Trading|h1_budget']}+{cells['team|Algo Research|h1_budget']}+{cells['team|Funds Treasury|h1_budget']}-{cells['team|Division|h1_budget']})<0.0001"),
        ("Team H1 actuals sum to division", f"=ABS({cells['team|Global Trading|h1_actual']}+{cells['team|Algo Research|h1_actual']}+{cells['team|Funds Treasury|h1_actual']}-{cells['team|Division|h1_actual']})<0.0001"),
        ("H1 budget equals half of annual", f"=ABS(SUM(BUDGET!D{first}:D{last})-SUM(BUDGET!C{first}:C{last})/2)<0.0001"),
        ("Vendor shares sum to 100%", f"=ABS(SUM(VENDORS!H{v0}:H{v1})-100)<0.0001"),
        ("Headcount actual <= approved", f"=HEADCOUNT!C{hc_total_row}<=HEADCOUNT!B{hc_total_row}"),
        ("Treasury total = financing + margin funding", "=ABS(TREASURY!B6-TREASURY!B4-TREASURY!B5)<0.0001"),
    ]
    c0 = ws.max_row + 1
    for name, f in checks:
        ws.append([name, f])
    r = ws.max_row + 1
    ws.append(["ALL CHECKS", f"=AND(B{c0}:B{r - 1})"])
    cells["checks|all"] = f"CHECKS!B{r}"
    cells["checks|n"] = str(len(checks))

    for s in wb.worksheets:
        s.column_dimensions["A"].width = 46
        for col in "BCDEFGHIJKL":
            s.column_dimensions[col].width = 18
    wb.save(path)
    return cells


def decisions(m: dict) -> list[tuple]:
    tr, comp = m["treasury"], m["compute"]
    return [
        ("D1", f"Compute and cloud is {comp['var_pct']:.1f}% over H1 budget: approve a reforecast or cap backtest burst capacity", "Head of Algo Research", "2027-07-15"),
        ("D2", f"{tr['max_used_pb']} margin usage at {tr['max_used_pct']:.1f}% of its counterparty limit: rebalance financing or request a limit review", "Head of Funds Treasury", "2027-07-10"),
        ("D3", f"Financing run-rate {tr['vs_budget_pct']:+.1f}% vs budget: confirm the H2 financing budget", "Head of Funds Treasury", "2027-07-31"),
        ("D4", f"{m['critical_renewals']} critical vendor renewals inside 90 days: start renegotiation and exit options", "Business Manager", "2027-07-20"),
        ("D5", f"{m['hc_tot']['open_reqs']} open requisitions and {m['hc_tot']['single_holder_roles']} single-holder roles: prioritise hiring and cover plans", "Team heads", "2027-07-31"),
    ]


# ---------------------------------------------------------------- PDF pack
def write_pdf(p: dict, m: dict, cells: dict, path: Path, trace_path: Path) -> None:
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.lib.units import mm
    from reportlab.platypus import (Image, PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table,
                                    TableStyle)

    trace: list[tuple] = []

    def t(key: str, value: float, fmt: str, page: int, label: str) -> str:
        s = format(value, fmt)
        trace.append((page, label, s, cells[key]))
        return s

    ss = getSampleStyleSheet()
    h1, body, small = ss["Heading1"], ss["BodyText"], ss["BodyText"].clone("small", fontSize=8, textColor=colors.grey)
    tstyle = TableStyle([("FONT", (0, 0), (-1, -1), "Helvetica", 8.5), ("FONT", (0, 0), (-1, 0), "Helvetica-Bold", 8.5),
                         ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#DDE3EA")),
                         ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#B0B7C0")),
                         ("ALIGN", (2, 1), (-1, -1), "RIGHT"), ("VALIGN", (0, 0), (-1, -1), "MIDDLE")])
    ragc = {"Green": colors.HexColor("#2E7D32"), "Amber": colors.HexColor("#E69500"), "Red": colors.HexColor("#C62828")}

    def chart(fn, name, w=240, h=95):
        fig, ax = plt.subplots(figsize=(w / 25.4, h / 25.4), dpi=150)
        fn(ax)
        for s in ("top", "right"):
            ax.spines[s].set_visible(False)
        fig.tight_layout()
        f = OUT / f"_{name}.png"
        fig.savefig(f)
        plt.close(fig)
        return Image(str(f), width=w * mm * 0.62, height=h * mm * 0.62)

    foot = Paragraph(f"{LABEL}. Generic, unnamed firm. Every figure traced in gm_page_trace.csv.", small)
    story = []
    d, tr, hc = m["division"], m["treasury"], m["hc_tot"]

    # Page 1 - summary
    story += [Paragraph("Global Markets - H1 FY2027 business review", h1),
              Paragraph(f"{p['scenario']['period']}. Trading, Algo Research and Funds Treasury.", body), Spacer(1, 4),
              Paragraph(f"<b>Costs:</b> division H1 actual ${t('team|Division|h1_actual', d['h1_actual'], '.2f', 1, 'Division H1 actual')}m vs budget "
                        f"${t('team|Division|h1_budget', d['h1_budget'], '.2f', 1, 'Division H1 budget')}m "
                        f"({t('team|Division|var_pct', d['var_pct'], '+.1f', 1, 'Division variance %')}%). Compute and cloud is the driver at "
                        f"{t('line|Algo Research|Compute and cloud|var_pct', m['compute']['var_pct'], '+.1f', 1, 'Compute variance %')}%.", body),
              Paragraph(f"<b>Treasury:</b> financing and margin funding run-rate ${t('tr|annualised', tr['annualised'], '.1f', 1, 'Financing annualised')}m vs "
                        f"${t('tr|budget', tr['budget'], '.1f', 1, 'Financing budget')}m budget; {tr['max_used_pb']} at "
                        f"{t('tr|max_used_pct', tr['max_used_pct'], '.1f', 1, 'Max margin usage %')}% of its counterparty limit.", body),
              Paragraph(f"<b>People:</b> vacancy rate {t('hc|Division|vacancy_pct', hc['vacancy_pct'], '.1f', 1, 'Vacancy rate %')}% with "
                        f"{hc['open_reqs']} open requisitions.", body), Spacer(1, 6),
              Paragraph("<b>Decisions this pack forces</b>", body)]
    tbl = Table([["ID", "Decision", "Owner", "Due"]] + [list(x) for x in decisions(m)], colWidths=[12 * mm, 165 * mm, 45 * mm, 25 * mm])
    tbl.setStyle(tstyle)
    story += [tbl, Spacer(1, 8), foot, PageBreak()]

    # Page 2 - budget
    def bud(ax):
        names = [x["team"] for x in m["teams"]]
        x = range(len(names))
        ax.bar([i - 0.2 for i in x], [t_["h1_budget"] for t_ in m["teams"]], 0.4, label="H1 budget", color="#9AA5B1")
        ax.bar([i + 0.2 for i in x], [t_["h1_actual"] for t_ in m["teams"]], 0.4, label="H1 actual", color="#1F4E79")
        ax.set_xticks(list(x), names, fontsize=8)
        ax.set_ylabel("$m", fontsize=8)
        ax.tick_params(labelsize=8)
        ax.legend(fontsize=7, frameon=False)
    rows = [["Team", "Cost line", "H1 budget $m", "H1 actual $m", "Variance %"]]
    for l in m["lines"]:
        k = f"line|{l['team']}|{l['line']}"
        rows.append([l["team"], l["line"], t(k + "|h1_budget", l["h1_budget"], ".2f", 2, f"{l['line']} H1 budget"),
                     t(k + "|h1_actual", l["h1_actual"], ".2f", 2, f"{l['line']} H1 actual"),
                     t(k + "|var_pct", l["var_pct"], "+.1f", 2, f"{l['line']} variance %")])
    tbl = Table(rows, colWidths=[35 * mm, 50 * mm, 28 * mm, 28 * mm, 24 * mm])
    tbl.setStyle(tstyle)
    story += [Paragraph("Costs: compute drives the overspend; people costs are under budget because roles are open", h1),
              Table([[chart(bud, "budget", 160, 100), tbl]]), foot, PageBreak()]

    # Page 3 - people and vendors
    rows = [["Team", "Approved", "Actual", "Vacancy %", "Open reqs", "Single-holder roles"]]
    for h in m["hc"]:
        rows.append([h["team"], h["approved"], h["actual"], t(f"hc|{h['team']}|vacancy_pct", h["vacancy_pct"], ".1f", 3, f"{h['team']} vacancy %"),
                     h["open_reqs"], h["single_holder_roles"]])
    t1 = Table(rows)
    t1.setStyle(tstyle)
    rows = [["Vendor", "Team", "Run-rate vs contract %", "Days to renewal", "Critical"]]
    for v in m["vendors"]:
        rows.append([v["vendor"], v["team"], t(f"vendor|{v['vendor']}|vs_contract_pct", v["vs_contract_pct"], "+.1f", 3, f"{v['vendor']} run-rate vs contract %"),
                     t(f"vendor|{v['vendor']}|days_to_renewal", v["days_to_renewal"], "d", 3, f"{v['vendor']} days to renewal"),
                     "Y" if v["critical"] else "N"])
    t2 = Table(rows)
    t2.setStyle(tstyle)
    story += [Paragraph(f"People and vendors: {t('vendor|critical_renewals', m['critical_renewals'], 'd', 3, 'Critical renewals in window')} critical renewals fall inside 90 days", h1),
              t1, Spacer(1, 8), t2, Spacer(1, 6), foot, PageBreak()]

    # Page 4 - treasury
    def pbc(ax):
        ax.bar([b["pb"] for b in tr["pbs"]], [b["used_pct"] for b in tr["pbs"]], color="#1F4E79")
        ax.axhline(p["treasury"]["margin_usage_amber_pct"], color="#E69500", lw=1, ls="--", label="Amber")
        ax.axhline(p["treasury"]["margin_usage_red_pct"], color="#C62828", lw=1, ls="--", label="Red")
        ax.set_ylabel("Margin / counterparty limit, %", fontsize=8)
        ax.tick_params(labelsize=8)
        ax.legend(fontsize=7, frameon=False)
    rows = [["Item", "Value"],
            ["Financing cost, 90 days ($m)", t("tr|financing", tr["financing"], ".2f", 4, "Financing cost 90d")],
            ["Margin funding cost, 90 days ($m)", t("tr|margin_funding", tr["margin_funding"], ".2f", 4, "Margin funding 90d")],
            ["Total, 90 days ($m)", t("tr|objective", tr["objective"], ".2f", 4, "Treasury total 90d")],
            ["Annualised ($m)", t("tr|annualised", tr["annualised"], ".1f", 4, "Annualised")],
            ["Run-rate vs budget (%)", t("tr|vs_budget_pct", tr["vs_budget_pct"], "+.1f", 4, "Run-rate vs budget %")],
            ["Base rate x1.25 impact on cost (%)", t("tr|rate_shock_pct", tr["rate_shock_pct"], "+.1f", 4, "Rate shock %")]]
    for b in tr["pbs"]:
        rows.append([f"{b['pb']} margin usage (%)", t(f"pb|{b['pb']}|used_pct", b["used_pct"], ".1f", 4, f"{b['pb']} usage %")])
    tbl = Table(rows)
    tbl.setStyle(tstyle)
    story += [Paragraph("Funds Treasury: one prime broker is at its counterparty limit", h1),
              Paragraph("Figures from the margin-and-financing-lab optimisation (run_42, 90-day horizon, synthetic portfolio).", small),
              Table([[chart(pbc, "treasury", 150, 100), tbl]]), foot, PageBreak()]

    # Page 5 - controls
    rows = [["Metric", "Value", "Amber at", "Red at", "RAG"]]
    style = TableStyle(tstyle.getCommands())
    for i, c in enumerate(m["controls"], start=1):
        key = f"ctl|{c['metric']}"
        fmt = "d" if float(c["value"]).is_integer() and "count" in c["metric"] else ".1f"
        val = int(c["value"]) if fmt == "d" else c["value"]
        rows.append([c["metric"], t(key + "|value", val, fmt, 5, c["metric"]), c["amber"], c["red"], c["rag"]])
        trace.append((5, c["metric"] + " RAG", c["rag"], cells[key + "|rag"]))
        style.add("TEXTCOLOR", (4, i), (4, i), ragc[c["rag"]])
        style.add("FONT", (4, i), (4, i), "Helvetica-Bold", 8.5)
    tbl = Table(rows, colWidths=[110 * mm, 25 * mm, 22 * mm, 22 * mm, 22 * mm])
    tbl.setStyle(style)
    n_red = sum(c["rag"] == "Red" for c in m["controls"])
    n_amber = sum(c["rag"] == "Amber" for c in m["controls"])
    story += [Paragraph(f"Controls and risk appetite: {n_red} red and {n_amber} amber items need ExCo attention", h1),
              Paragraph("Illustrative register in the style of systems-and-controls and risk-appetite reporting. Thresholds are scenario assumptions.", small),
              tbl, Spacer(1, 8), foot]

    doc = SimpleDocTemplate(str(path), pagesize=landscape(A4), leftMargin=15 * mm, rightMargin=15 * mm,
                            topMargin=12 * mm, bottomMargin=12 * mm, title="Global Markets H1 business review (simulated)",
                            author="Kakali Bandyopadhyay")
    doc.build(story)
    for f in OUT.glob("_*.png"):
        f.unlink()
    with open(trace_path, "w", newline="") as f:
        w = csv.writer(f)
        w.writerow(["page", "label", "printed", "cell"])
        w.writerows(trace)


def main() -> dict:
    p = yaml.safe_load((HERE / "params.yaml").read_text())
    OUT.mkdir(exist_ok=True)
    m = build_model(p)
    cells = write_workbook(p, m, OUT / "gm_business_model.xlsx")
    write_pdf(p, m, cells, OUT / "gm_mi_pack.pdf", OUT / "gm_page_trace.csv")
    return {"params": p, "model": m, "cells": cells}


if __name__ == "__main__":
    main()
    print("Built out/gm_business_model.xlsx, out/gm_mi_pack.pdf, out/gm_page_trace.csv")
