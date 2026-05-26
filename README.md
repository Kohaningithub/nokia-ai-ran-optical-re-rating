# Can AI-RAN and AI Optical Networks Re-rate Nokia?

Evidence from orders, operator capex, AI infrastructure demand, and market reaction.

## Project Summary

This project tests whether Nokia's AI infrastructure narrative is supported by near-term evidence. The conclusion is deliberately split:

- Optical Networks is the clearer near-term revenue driver.
- AI-RAN is strategically important, but still mostly in trial, validation, and co-creation stages.
- NVIDIA's USD 1 billion investment created a visible re-rating event, but follow-through depends on earnings conversion.
- Weak operator capex can delay AI-RAN commercialization even if hyperscaler AI capex remains strong.

## Deliverables

- `outputs/nokia_ai_ran_optical_re_rating_stage_revised.xlsx` - polished workbook with summary, source-backed tables, charts, checks, stage rubric, and audit trail.
- `investment_memo.md` - concise research memo with thesis, hypothesis assessment, and monitoring framework.
- `data/*.csv` - source-backed project tables.
- `scripts/build_data.py` - rebuilds source tables and Yahoo market reaction data.
- `scripts/build_excel_safe_workbook.ps1` - rebuilds an Excel-compatible workbook from the processed data.

## Data Tables

The workbook includes the four tables from the original project brief:

1. Nokia Segment Financials
2. AI-RAN Operator Tracker
3. Optical Peer Comparison
4. Market Reaction

I also added:

- AI Infrastructure Demand and Operator Capex
- AI-RAN Stage Rubric
- Hypothesis Assessment
- Sources and Checks

## Key Evidence

- Nokia Optical Networks revenue reached EUR 981 million in Q4 2025 and EUR 821 million in Q1 2026.
- Nokia reported Optical Networks growth of 17% in Q4 2025 and 20% in Q1 2026 on a constant-currency/portfolio basis.
- The Q1 2026 sequential decline from Q4 2025 should be read against a seasonally strong Q4; the cleaner disclosed momentum measure is YoY constant-currency/portfolio growth.
- Nokia disclosed EUR 1 billion of Q1 2026 orders from AI & Cloud customers. This is order intake, not revenue, not optical-only, and separate from NVIDIA's USD 1 billion equity investment.
- Nokia raised its 2026 Network Infrastructure growth assumption to 12%-14% and combined IP plus Optical growth to 18%-20%.
- AI-RAN customer evidence is broad but still mostly non-monetized: T-Mobile, SoftBank, KDDI, Indosat, BT, Elisa, NTT DOCOMO, Vodafone, Deutsche Telekom, Telia, Orange, and Virgin Media O2 appear in public announcements.
- The AI-RAN tracker is now stage-coded from 0 to 6. Current distribution is 5 announcement/partnership, 4 lab test, 3 field trial, 0 RFI/RFP, 1 broader commercial RAN award, 0 scaled rollout, and 0 revenue contribution disclosed.
- Close-to-close event math shows NOK's abnormal return versus Nasdaq was about +21.4% on the NVIDIA investment announcement date.

## How to Rebuild

From this project folder:

```powershell
python scripts\build_data.py
powershell -ExecutionPolicy Bypass -File scripts\build_excel_safe_workbook.ps1 -OutputFileName nokia_ai_ran_optical_re_rating_stage_revised.xlsx
```

The workbook will be written to:

```text
outputs/nokia_ai_ran_optical_re_rating_stage_revised.xlsx
```

The workbook builder uses desktop Excel via PowerShell COM automation, so it is intended for Windows with Microsoft Excel installed. The data script pulls market prices from Yahoo chart data and requires internet access.

## Source Policy

The project uses public company releases, investor presentations, and market data. Source URLs are captured in `data/sources.csv` and the workbook `Sources` tab.

This is an investment research project, not investment advice.
