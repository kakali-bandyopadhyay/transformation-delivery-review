# Memo: rebalance prime-broker financing before it constrains the book

*Simulated data – not observed results. Generic, unnamed firm. Figures from `out/gm_business_model.xlsx` (TREASURY tab), sourced from the margin-and-financing-lab optimisation (run_42).*

**To:** Head of Global Markets, Head of Funds Treasury · **From:** Business Manager, Global Markets · **Date:** 1 July 2027

## Recommendation
Approve a two-quarter programme to rebalance margin across prime brokers, with an 85% soft cap on counterparty-limit usage built into the financing optimiser, and open a limit review with PB_B in parallel.

## Why now
- **One counterparty is at its limit.** PB_B margin usage is 100.0% of its counterparty limit; PB_D is at 91.9%. Any new short or volatility shock pushes financing onto worse terms or forces position cuts.
- **Financing is running over budget.** Financing plus margin funding annualises to $86.9m against an $80.0m budget (+8.6%).
- **Rate sensitivity is material.** A 25% rise in base rates lifts the financing objective by 5.8% in the same model.

## Options
| Option | What it does | Trade-off |
|---|---|---|
| A. Limit review only | Ask PB_B for a higher counterparty limit | Depends on the broker; leaves concentration in two PBs |
| B. Rebalance with an 85% soft cap (recommended) | Re-run the optimiser with a usage cap; move allocations toward PB_A and PB_C (67.9% and 62.6% used) | Cost of the cap must be measured before rollout |
| C. Add a fifth prime broker | New capacity and negotiating leverage | Longest lead time; onboarding and legal cost |

## What it needs
- Treasury and quant developer time to add the soft cap and a weekly usage report (2 quarters).
- A measured cost of the cap: re-run the model with the 85% constraint and report the change in financing cost before go-live. Not yet run; no saving is claimed here.
- Monthly reporting of usage by PB on the controls page (already in the MI pack).

## Decision requested
Approve option B and the PB_B limit review by **31 July 2027** (pack decisions D2 and D3).
