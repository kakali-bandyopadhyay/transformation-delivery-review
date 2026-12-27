# Global Markets business-management edition

**Problem:** A trading division's leaders need one monthly view of costs, people, vendors, financing and controls, with the decisions it forces – not a stack of separate reports.

**What it does:** A live-formula workbook and a five-page MI pack for a synthetic Global Markets division (Global Trading, Algo Research, Funds Treasury): budget vs actual by cost line, headcount and vacancies, vendor run-rates and renewals, Funds Treasury financing and counterparty margin usage, and an illustrative controls and risk-appetite register with RAG ratings. A one-page strategy memo turns the treasury finding into a recommendation.

**Evidence:** every figure printed in the PDF is listed in `out/gm_page_trace.csv` with its workbook cell; a test recalculates the workbook in LibreOffice and checks each printed figure against its cell; the workbook's ALL CHECKS cell is TRUE. Treasury figures are read from the margin-and-financing-lab run (`inputs/`, copied from its `reports/run_42`).

Simulated data – not observed results. The firm and division are generic and unnamed. The controls register is illustrative, in the style of systems-and-controls and risk-appetite reporting, and is not any firm's framework.

## Outputs
- `out/gm_business_model.xlsx` – BUDGET, HEADCOUNT, VENDORS, TREASURY, CONTROLS, DECISIONS, CHECKS.
- `out/gm_mi_pack.pdf` – Summary and decisions; Costs; People and vendors; Funds Treasury; Controls and risk appetite.
- `out/gm_page_trace.csv` – printed figure → sheet!cell.
- `memo/strategy_memo.md` – Board-style memo on prime-broker rebalancing.

## Rebuild
From the repository root:

```powershell
python editions/global-markets-bizman/build_edition.py
python -m pytest -q editions/global-markets-bizman/tests
```

Inputs: `params.yaml` (every entry has a basis) and `inputs/*.csv` (margin-and-financing-lab run_42). This edition does not read or change the main delivery-review pack; a test checks the main pack's files are byte-identical.

Built with AI assistance; designed and reviewed by the author.
