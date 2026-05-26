from __future__ import annotations

import csv
import json
import math
import time
from datetime import datetime, timedelta, timezone
from pathlib import Path
from urllib.parse import quote
from urllib.request import Request, urlopen


PROJECT_DIR = Path(__file__).resolve().parents[1]
DATA_DIR = PROJECT_DIR / "data"


SOURCES = [
    {
        "source_id": "NOK_Q1_2026",
        "name": "Nokia Corporation Interim Report for Q1 2026",
        "url": "https://www.nokia.com/newsroom/nokia-corporation-interim-report-for-q1-2026/",
        "notes": "Q1 2026 group and segment financials, Optical Networks revenue, AI & Cloud demand commentary, EUR 1B of orders from AI & Cloud customers, and FY2026 capex/outlook assumptions.",
    },
    {
        "source_id": "NOK_Q1_2026_SLIDES",
        "name": "Nokia Q1 2026 financial results presentation",
        "url": "https://www.nokia.com/system/files/2026-04/nokia_slides_2026_q1_fi.pdf",
        "notes": "AI supercycle addressable market update; Q1 AI & Cloud net sales +49%; EUR 1B AI & Cloud customer order intake, not revenue and not the NVIDIA equity investment; 10 AI-RAN customers publicly committed.",
    },
    {
        "source_id": "NOK_RECAST_2025",
        "name": "Nokia recast comparative segment results for 2025 and 2024",
        "url": "https://www.nokia.com/newsroom/nokia-provides-recast-comparative-segment-results-for-2025-and-2024-reflecting-new-operating-and-financial-reporting-structure/",
        "notes": "Recast 2025 quarterly Network Infrastructure, Optical Networks, Mobile Infrastructure revenue and margins under the 2026 reporting structure.",
    },
    {
        "source_id": "NOK_Q4_2025",
        "name": "Nokia Corporation Financial Report for Q4 and full year 2025",
        "url": "https://www.nasdaq.com/press-release/nokia-corporation-financial-report-q4-2025-and-full-year-2025-2026-01-29",
        "notes": "Q4 2025 group comparable results, FCF, optical growth, AI & Cloud order commentary, 2026 and 2028 targets.",
    },
    {
        "source_id": "NOK_Q3_2025",
        "name": "Nokia Corporation Interim Report for Q3 2025",
        "url": "https://www.nokia.com/newsroom/nokia-corporation-interim-report-for-q3-2025-789295/",
        "notes": "Q3 2025 group results, FCF, Optical Networks +19%, AI & Cloud 6% of group and 14% of Network Infrastructure sales.",
    },
    {
        "source_id": "NOK_Q2_2025",
        "name": "Nokia Corporation Report for Q2 and Half Year 2025",
        "url": "https://www.nasdaq.com/press-release/nokia-corporation-report-q2-and-half-year-2025-2025-07-24",
        "notes": "Q2 2025 group results, FCF, hyperscaler order commentary, and outlook revision.",
    },
    {
        "source_id": "NOK_Q1_2025",
        "name": "Nokia Corporation Interim Report for Q1 2025",
        "url": "https://www.nokia.com/newsroom/nokia-corporation-interim-report-for-q1-2025/",
        "notes": "Q1 2025 group results, FCF, Infinera acquisition completion, and optical/hyperscaler commentary.",
    },
    {
        "source_id": "NOK_NVIDIA_2025",
        "name": "Nokia and NVIDIA strategic AI-RAN partnership",
        "url": "https://www.nokia.com/newsroom/nokia-partners-with-nvidia/",
        "notes": "NVIDIA USD 1B investment in Nokia and AI-RAN strategic partnership announced October 28, 2025.",
    },
    {
        "source_id": "NOK_AIRAN_MWC25",
        "name": "Nokia and industry partners accelerate AI-RAN development",
        "url": "https://www.nokia.com/about-us/news/releases/2025/03/02/nokia-and-industry-partners-accelerate-ai-ran-development-mwc25/",
        "notes": "KDDI, SoftBank, T-Mobile US, Nokia, and NVIDIA commercial trial / validation plans.",
    },
    {
        "source_id": "NOK_AIRAN_MWC26",
        "name": "Nokia accelerates AI-RAN momentum with new partnerships",
        "url": "https://www.nokia.com/newsroom/nokia-accelerates-ai-ran-momentum-with-new-partnerships-driving-path-to-ai-native-6g-mwc26/",
        "notes": "T-Mobile, Indosat, SoftBank functional tests; BT, Elisa, NTT DOCOMO, Vodafone Group AI-RAN adoption/validation.",
    },
    {
        "source_id": "NOK_DT_2026",
        "name": "Nokia and Deutsche Telekom expand AI-native and Open RAN collaboration",
        "url": "https://www.nokia.com/newsroom/nokia-and-deutsche-telekom-expand-strategic-collaboration-to-advance-ai-native-and-open-ran-innovation-mwc26/",
        "notes": "Cloud RAN, open interfaces, Open Fronthaul, and AI-native RAN innovation cooperation.",
    },
    {
        "source_id": "NOK_TELIA_2026",
        "name": "Nokia and Telia collaborate on AI-RAN use cases",
        "url": "https://www.nokia.com/newsroom/nokia-and-telia-to-collaborate-on-ai-ran-use-cases-mwc26/",
        "notes": "Telia Finland and Nokia joint testing and use-case development for AI-RAN commercialization.",
    },
    {
        "source_id": "NOK_ORANGE_2026",
        "name": "Nokia and Orange advance AI-RAN innovation with NVIDIA",
        "url": "https://www.nokia.com/newsroom/nokia-and-orange-advance-ai-ran-innovation-with-nvidia/",
        "notes": "Orange added as a publicly committed Nokia AI-RAN customer in April 2026.",
    },
    {
        "source_id": "NOK_VMO2_2026",
        "name": "Nokia wins new 5G RAN deal with Virgin Media O2",
        "url": "https://www.nokia.com/newsroom/nokia-wins-new-5g-ran-deal-with-virgin-media-o2-to-accelerate-its-mobile-transformation-plan/",
        "notes": "Commercial 5G RAN deal and joint pilots/proofs of concept around advanced RAN intelligence and automation.",
    },
    {
        "source_id": "DELLORO_CAPEX_2026",
        "name": "Dell'Oro worldwide telecom capex outlook",
        "url": "https://www.prnewswire.com/news-releases/worldwide-telecom-capex-to-decline-in-2026-according-to-delloro-group-302732157.html",
        "notes": "Worldwide telecom capex expected to decline 2% in 2026 after stable 2025 investments.",
    },
    {
        "source_id": "DELOITTE_TELCO_2026",
        "name": "Deloitte 2026 Global Telecommunications Industry Outlook",
        "url": "https://www.deloitte.com/us/en/insights/industry/technology/technology-media-telecom-outlooks/telecommunications-industry-outlook.html",
        "notes": "Telecom capex intensity stable around 18%, ARPU stagnant, and AI data center opportunities carry high capital cost and monetization risk.",
    },
    {
        "source_id": "CIEN_Q1_2026",
        "name": "Ciena fiscal Q1 2026 results",
        "url": "https://ir.ciena.com/news-releases/news-release-details/ciena-reports-fiscal-first-quarter-2026-financial-results",
        "notes": "Optical Networking revenue, gross margin, operating margin, record backlog, AI-driven demand commentary.",
    },
    {
        "source_id": "COHR_Q3_2026",
        "name": "Coherent fiscal Q3 2026 results and investor presentation",
        "url": "https://www.coherent.com/content/dam/coherent/site/en/documents/investors/investor-presentations/2026/may-6/investor-presentation-20260506.pdf",
        "notes": "Datacenter and Communications revenue, non-GAAP gross margin, AI datacenter demand, InP capacity expansion, NVIDIA investment.",
    },
    {
        "source_id": "MSFT_Q3_FY26",
        "name": "Microsoft FY2026 Q3 earnings call",
        "url": "https://www.microsoft.com/en-us/investor/events/fy-2026/earnings-fy-2026-q3",
        "notes": "Q3 FY2026 capital expenditures of USD 31.9B and cloud/AI infrastructure demand commentary.",
    },
    {
        "source_id": "KAS_HYPERSCALER_CAPEX_2026",
        "name": "KAS Advisors hyperscaler 2026 AI capex summary",
        "url": "https://kasadvisors.com/blog/2026-04-30-big-tech-ai-capex-q1-2026.html",
        "notes": "Four major hyperscalers' 2026 capex guidance/estimates summarized at USD 660B to USD 690B.",
    },
]


NOKIA_SEGMENT_FINANCIALS = [
    {
        "quarter": "Q1 2025",
        "total_revenue_eur_m": 4390,
        "network_infrastructure_revenue_eur_m": 1639,
        "optical_revenue_eur_m": 525,
        "mobile_infrastructure_revenue_eur_m": 2573,
        "operating_margin_pct": 3.6,
        "fcf_eur_m": 700,
        "optical_growth_cc_portfolio_pct": 15.0,
        "source_id": "NOK_Q1_2025; NOK_RECAST_2025",
        "notes": "Q1 FCF rounded by Nokia to EUR 0.7B; recast segment values use 2026 segment structure.",
    },
    {
        "quarter": "Q2 2025",
        "total_revenue_eur_m": 4551,
        "network_infrastructure_revenue_eur_m": 1826,
        "optical_revenue_eur_m": 730,
        "mobile_infrastructure_revenue_eur_m": 2526,
        "operating_margin_pct": 6.6,
        "fcf_eur_m": 100,
        "optical_growth_cc_portfolio_pct": None,
        "source_id": "NOK_Q2_2025; NOK_RECAST_2025",
        "notes": "Nokia said Q2 Optical order momentum was strong with book-to-bill well above 1 and new hyperscaler orders.",
    },
    {
        "quarter": "Q3 2025",
        "total_revenue_eur_m": 4833,
        "network_infrastructure_revenue_eur_m": 1850,
        "optical_revenue_eur_m": 782,
        "mobile_infrastructure_revenue_eur_m": 2747,
        "operating_margin_pct": 9.0,
        "fcf_eur_m": 400,
        "optical_growth_cc_portfolio_pct": 19.0,
        "source_id": "NOK_Q3_2025; NOK_RECAST_2025",
        "notes": "Q3 AI & Cloud customers were 6% of group sales and 14% of Network Infrastructure sales.",
    },
    {
        "quarter": "Q4 2025",
        "total_revenue_eur_m": 6130,
        "network_infrastructure_revenue_eur_m": 2332,
        "optical_revenue_eur_m": 981,
        "mobile_infrastructure_revenue_eur_m": 3562,
        "operating_margin_pct": 17.3,
        "fcf_eur_m": 200,
        "optical_growth_cc_portfolio_pct": 17.0,
        "source_id": "NOK_Q4_2025; NOK_RECAST_2025",
        "notes": "Q4 order intake strong across Optical and IP; book-to-bill above one driven by AI & Cloud customers.",
    },
    {
        "quarter": "Q1 2026",
        "total_revenue_eur_m": 4500,
        "network_infrastructure_revenue_eur_m": 1829,
        "optical_revenue_eur_m": 821,
        "mobile_infrastructure_revenue_eur_m": 2495,
        "operating_margin_pct": 6.2,
        "fcf_eur_m": 629,
        "optical_growth_cc_portfolio_pct": 20.0,
        "source_id": "NOK_Q1_2026; NOK_Q1_2026_SLIDES",
        "notes": "Sequential decline from Q4 2025 should be read against a seasonally strong Q4; Nokia's disclosed momentum metric was +20% YoY on a constant-currency/portfolio basis. Nokia raised 2026 NI growth to 12%-14% and IP plus Optical to 18%-20%.",
    },
]


AI_RAN_STAGE_RUBRIC = [
    {
        "stage_code": 0,
        "stage": "Announcement / partnership",
        "meaning": "Strategic partnership or public commitment; revenue not visible.",
    },
    {
        "stage_code": 1,
        "stage": "Lab test",
        "meaning": "Technical test, integration work, or validation outside scaled live-network procurement.",
    },
    {
        "stage_code": 2,
        "stage": "Field trial",
        "meaning": "Trial or validation in a real network or customer environment.",
    },
    {
        "stage_code": 3,
        "stage": "RFI / RFP",
        "meaning": "Customer has entered a formal procurement process.",
    },
    {
        "stage_code": 4,
        "stage": "Commercial award",
        "meaning": "Vendor selected or contract awarded; may still need evidence that AI-RAN is the revenue driver.",
    },
    {
        "stage_code": 5,
        "stage": "Deployment / rollout",
        "meaning": "Scaled deployment across markets or network footprint has begun.",
    },
    {
        "stage_code": 6,
        "stage": "Revenue contribution disclosed",
        "meaning": "Company financial disclosure shows identifiable AI-RAN revenue contribution.",
    },
]


AI_RAN_OPERATOR_TRACKER = [
    {
        "date": "2025-03-02",
        "operator": "T-Mobile US",
        "vendor": "Nokia; NVIDIA",
        "country": "United States",
        "project_stage": "Commercial trial announced",
        "stage_code": 2,
        "stage": "Field trial",
        "technology": "AI-RAN / Cloud RAN",
        "commercial_amount": "Not disclosed",
        "deployment_year": "2025-2026 validation",
        "source_id": "NOK_AIRAN_MWC25",
        "evidence_note": "Nokia, T-Mobile US, and NVIDIA outlined commercial trial work using AI-enabled RAN hardware.",
    },
    {
        "date": "2025-03-02",
        "operator": "KDDI",
        "vendor": "Nokia; NVIDIA",
        "country": "Japan",
        "project_stage": "Ecosystem development / validation",
        "stage_code": 0,
        "stage": "Announcement / partnership",
        "technology": "AI-RAN",
        "commercial_amount": "Not disclosed",
        "deployment_year": "2025-2026 validation",
        "source_id": "NOK_AIRAN_MWC25",
        "evidence_note": "Named Nokia AI-RAN ecosystem partner at MWC25.",
    },
    {
        "date": "2025-03-02",
        "operator": "SoftBank",
        "vendor": "Nokia; NVIDIA",
        "country": "Japan",
        "project_stage": "AI-RAN development / validation",
        "stage_code": 1,
        "stage": "Lab test",
        "technology": "AI-RAN",
        "commercial_amount": "Not disclosed",
        "deployment_year": "2026 target validation",
        "source_id": "NOK_AIRAN_MWC25",
        "evidence_note": "Named Nokia AI-RAN ecosystem partner; SoftBank is separately pursuing AITRAS commercialization.",
    },
    {
        "date": "2026-03-01",
        "operator": "T-Mobile US",
        "vendor": "Nokia; NVIDIA",
        "country": "United States",
        "project_stage": "OTA lab functional test",
        "stage_code": 1,
        "stage": "Lab test",
        "technology": "AI-RAN on NVIDIA GPU platform",
        "commercial_amount": "Not disclosed",
        "deployment_year": "2026 validation",
        "source_id": "NOK_AIRAN_MWC26",
        "evidence_note": "OTA lab test ran Nokia AirScale Massive MIMO with AI applications on NVIDIA Grace Hopper infrastructure.",
    },
    {
        "date": "2026-03-01",
        "operator": "Indosat Ooredoo Hutchison",
        "vendor": "Nokia; NVIDIA",
        "country": "Indonesia",
        "project_stage": "Functional test / integration",
        "stage_code": 1,
        "stage": "Lab test",
        "technology": "AI-RAN",
        "commercial_amount": "Not disclosed",
        "deployment_year": "2026 validation",
        "source_id": "NOK_AIRAN_MWC26",
        "evidence_note": "Nokia cited Indosat among customer integrations and functional tests.",
    },
    {
        "date": "2026-03-01",
        "operator": "BT",
        "vendor": "Nokia; NVIDIA",
        "country": "United Kingdom",
        "project_stage": "Adoption / validation",
        "stage_code": 0,
        "stage": "Announcement / partnership",
        "technology": "AI-RAN",
        "commercial_amount": "Not disclosed",
        "deployment_year": "2026+",
        "source_id": "NOK_AIRAN_MWC26",
        "evidence_note": "Nokia cited BT among operators working to adopt AI-RAN technologies.",
    },
    {
        "date": "2026-03-01",
        "operator": "Elisa",
        "vendor": "Nokia; NVIDIA",
        "country": "Finland",
        "project_stage": "Adoption / validation",
        "stage_code": 0,
        "stage": "Announcement / partnership",
        "technology": "AI-RAN",
        "commercial_amount": "Not disclosed",
        "deployment_year": "2026+",
        "source_id": "NOK_AIRAN_MWC26",
        "evidence_note": "Nokia cited Elisa among operators working to adopt AI-RAN technologies.",
    },
    {
        "date": "2026-03-01",
        "operator": "NTT DOCOMO",
        "vendor": "Nokia; NVIDIA",
        "country": "Japan",
        "project_stage": "Adoption / validation",
        "stage_code": 0,
        "stage": "Announcement / partnership",
        "technology": "AI-RAN",
        "commercial_amount": "Not disclosed",
        "deployment_year": "2026+",
        "source_id": "NOK_AIRAN_MWC26",
        "evidence_note": "Nokia cited NTT DOCOMO among operators working to adopt AI-RAN technologies.",
    },
    {
        "date": "2026-03-01",
        "operator": "Vodafone Group",
        "vendor": "Nokia; NVIDIA",
        "country": "Multi-country / Europe",
        "project_stage": "Adoption / validation",
        "stage_code": 0,
        "stage": "Announcement / partnership",
        "technology": "AI-RAN",
        "commercial_amount": "Not disclosed",
        "deployment_year": "2026+",
        "source_id": "NOK_AIRAN_MWC26",
        "evidence_note": "Nokia cited Vodafone Group among operators working to adopt AI-RAN technologies.",
    },
    {
        "date": "2026-03-02",
        "operator": "Deutsche Telekom",
        "vendor": "Nokia",
        "country": "Germany",
        "project_stage": "Expanded innovation cooperation",
        "stage_code": 2,
        "stage": "Field trial",
        "technology": "AI-native RAN / Open RAN / Cloud RAN",
        "commercial_amount": "Not disclosed",
        "deployment_year": "2026 validation",
        "source_id": "NOK_DT_2026",
        "evidence_note": "Program covers Cloud RAN, open interfaces, Open Fronthaul integration, and real-world AI validation.",
    },
    {
        "date": "2026-03-04",
        "operator": "Telia Finland",
        "vendor": "Nokia",
        "country": "Finland",
        "project_stage": "Co-create and test use cases",
        "stage_code": 1,
        "stage": "Lab test",
        "technology": "AI-RAN",
        "commercial_amount": "Not disclosed",
        "deployment_year": "2026 testing",
        "source_id": "NOK_TELIA_2026",
        "evidence_note": "Joint testing focused on commercial applications for AI-RAN, including mission critical segments.",
    },
    {
        "date": "2026-03-31",
        "operator": "Virgin Media O2",
        "vendor": "Nokia",
        "country": "United Kingdom",
        "project_stage": "Commercial 5G RAN deal plus pilots",
        "stage_code": 4,
        "stage": "Commercial award",
        "technology": "AI-enabled RAN / automation",
        "commercial_amount": "Not disclosed",
        "deployment_year": "2026 rollout and pilots",
        "source_id": "NOK_VMO2_2026",
        "evidence_note": "Commercial 5G RAN deal includes pilots/proofs of concept on RAN intelligence, automation, and energy efficiency; score as award for broader RAN, not disclosed pure AI-RAN revenue.",
    },
    {
        "date": "2026-04-15",
        "operator": "Orange",
        "vendor": "Nokia; NVIDIA",
        "country": "France / Europe",
        "project_stage": "Co-create and co-innovate use cases",
        "stage_code": 2,
        "stage": "Field trial",
        "technology": "AI-RAN",
        "commercial_amount": "Not disclosed",
        "deployment_year": "2026 trials",
        "source_id": "NOK_ORANGE_2026; NOK_Q1_2026",
        "evidence_note": "Nokia said the addition of Orange brought publicly committed AI-RAN customers to 10.",
    },
]


OPTICAL_PEER_COMPARISON = [
    {
        "quarter": "Q4 2025",
        "company": "Nokia",
        "metric_scope": "Optical Networks",
        "revenue_growth_pct": 17.0,
        "revenue": "EUR 981M",
        "margin": "Network Infrastructure op margin 16.7% recast; 16.5% legacy presentation",
        "capex_commentary": "2026 capex expected at EUR 900M-EUR 1.0B, primarily for additional Optical Networks manufacturing capacity.",
        "ai_customer_commentary": "Optical and IP book-to-bill above one, driven by AI & Cloud customers.",
        "source_id": "NOK_Q4_2025; NOK_RECAST_2025",
    },
    {
        "quarter": "Q1 2026",
        "company": "Nokia",
        "metric_scope": "Optical Networks",
        "revenue_growth_pct": 20.0,
        "revenue": "EUR 821M",
        "margin": "Network Infrastructure gross margin 43.4%; op margin 6.7%",
        "capex_commentary": "Nokia lifted 2026 NI growth assumption to 12%-14%; IP plus Optical to 18%-20%; capex still EUR 900M-EUR 1.0B.",
        "ai_customer_commentary": "AI & Cloud net sales +49% YoY; Nokia disclosed EUR 1B of Q1 orders from AI & Cloud customers. This is order intake, not revenue, not optical-only, and separate from NVIDIA's USD 1B equity investment.",
        "source_id": "NOK_Q1_2026; NOK_Q1_2026_SLIDES",
    },
    {
        "quarter": "FYQ1 2026",
        "company": "Ciena",
        "metric_scope": "Optical Networking",
        "revenue_growth_pct": 40.5,
        "revenue": "USD 1.023B",
        "margin": "Non-GAAP gross margin 44.7%; non-GAAP op margin 17.9%",
        "capex_commentary": "Record Q1 backlog and durable demand expected through 2026 and into 2027.",
        "ai_customer_commentary": "Management cited unprecedented, broad-based demand as customers monetize AI investments.",
        "source_id": "CIEN_Q1_2026",
    },
    {
        "quarter": "FYQ3 2026",
        "company": "Coherent",
        "metric_scope": "Datacenter and Communications",
        "revenue_growth_pct": 40.6,
        "revenue": "USD 1.362B segment; USD 1.806B total",
        "margin": "Non-GAAP gross margin 39.6%",
        "capex_commentary": "On track to double internal InP output by year-end 2026 and more than double again by 2027.",
        "ai_customer_commentary": "Datacenter and Communications was 75% of revenue; growth and margins driven by AI datacenter demand and NVIDIA partnership.",
        "source_id": "COHR_Q3_2026",
    },
]


AI_INFRASTRUCTURE_DEMAND = [
    {
        "period": "2026",
        "metric": "Four-hyperscaler capex guidance / estimate",
        "amount_usd_b": 675.0,
        "range": "USD 660B-USD 690B",
        "interpretation": "AI infrastructure buildout is large enough to pull optical transport, DCI, pluggables, and datacenter switching demand.",
        "source_id": "KAS_HYPERSCALER_CAPEX_2026",
    },
    {
        "period": "FYQ3 2026",
        "metric": "Microsoft capital expenditures",
        "amount_usd_b": 31.9,
        "range": "Quarterly",
        "interpretation": "Microsoft remained in a heavy cloud and AI infrastructure buildout phase.",
        "source_id": "MSFT_Q3_FY26",
    },
    {
        "period": "2026",
        "metric": "Worldwide telecom capex change",
        "amount_usd_b": None,
        "range": "-2% YoY forecast",
        "interpretation": "Traditional operator capex is not the same demand pool as hyperscaler AI capex and is a constraint for AI-RAN scaling.",
        "source_id": "DELLORO_CAPEX_2026",
    },
    {
        "period": "2026",
        "metric": "Telecom capex intensity",
        "amount_usd_b": None,
        "range": "About 18%",
        "interpretation": "Stable capex intensity and stagnant ARPU keep AI-RAN ROI scrutiny high.",
        "source_id": "DELOITTE_TELCO_2026",
    },
]


HYPOTHESIS_ASSESSMENT = [
    {
        "hypothesis": "H1",
        "statement": "Nokia Optical Networks growth is positively exposed to hyperscaler AI capex.",
        "status": "Supported directionally",
        "evidence": "Optical grew 17% in Q4 2025 and 20% in Q1 2026 on Nokia's constant-currency/portfolio basis; Nokia reported EUR 1B of orders from AI & Cloud customers in Q1, an order-intake metric distinct from revenue and from NVIDIA's USD 1B equity investment. Nokia also raised its 2026 IP plus Optical growth assumption to 18%-20%.",
        "watch_item": "Sustained Optical orders, book-to-bill above one, and AI & Cloud revenue conversion.",
    },
    {
        "hypothesis": "H2",
        "statement": "AI-RAN commercial adoption depends on operator capex and Open RAN / Cloud RAN adoption.",
        "status": "Not yet proven",
        "evidence": "The staged AI-RAN tracker is dominated by stage 0-2 announcements, lab tests, and field trials. It has no RFI/RFP entries, no scaled rollout entries, and no disclosed AI-RAN revenue contribution. Dell'Oro expects global telecom capex to decline 2% in 2026.",
        "watch_item": "Movement from lab validation to RFPs, commercial awards, and disclosed deployment economics.",
    },
    {
        "hypothesis": "H3",
        "statement": "After NVIDIA's investment, Nokia received an AI infrastructure re-rating.",
        "status": "Supported by event reaction",
        "evidence": "The market reaction table calculates close-to-close event returns versus Nasdaq for the NVIDIA investment and subsequent AI/cloud evidence dates.",
        "watch_item": "Persistence of valuation multiple versus Ericsson and optical peers after earnings revisions.",
    },
    {
        "hypothesis": "H4",
        "statement": "AI-RAN is more of a near-term valuation narrative, while Optical Networks is more near-term revenue-realizable.",
        "status": "Supported",
        "evidence": "Optical revenue and orders are already visible in Nokia results; AI-RAN evidence is mainly stage 0-2 announcements, lab tests, and field trials, with one broader 5G RAN award that does not disclose pure AI-RAN economics.",
        "watch_item": "AI-RAN customer trials converting to paid commercial deployments by 2027.",
    },
]


EVENTS = [
    {
        "date": "2025-10-28",
        "event": "NVIDIA announces USD 1B Nokia equity investment and AI-RAN partnership",
        "source_id": "NOK_NVIDIA_2025",
    },
    {
        "date": "2026-01-29",
        "event": "Nokia Q4 2025 results: Optical +17%, AI & Cloud-driven orders, FY2026 guidance introduced",
        "source_id": "NOK_Q4_2025",
    },
    {
        "date": "2026-03-01",
        "event": "Nokia MWC26 AI-RAN momentum announcement with T-Mobile, Indosat, SoftBank, BT, Elisa, NTT DOCOMO, Vodafone",
        "source_id": "NOK_AIRAN_MWC26",
    },
    {
        "date": "2026-03-05",
        "event": "Ciena Q1 FY2026 optical results validate AI networking demand",
        "source_id": "CIEN_Q1_2026",
    },
    {
        "date": "2026-04-23",
        "event": "Nokia Q1 2026 results: Optical +20%, AI & Cloud net sales +49%, EUR 1B of orders from AI & Cloud customers",
        "source_id": "NOK_Q1_2026",
    },
    {
        "date": "2026-05-06",
        "event": "Coherent Q3 FY2026 results: datacenter/communications strength and NVIDIA-backed capacity expansion",
        "source_id": "COHR_Q3_2026",
    },
]


TICKERS = {
    "NOK": "NOK",
    "ERIC": "ERIC",
    "CIEN": "CIEN",
    "COHR": "COHR",
    "NVDA": "NVDA",
    "Nasdaq": "^IXIC",
}


def yahoo_prices(ticker: str, start_date: str, end_date: str) -> dict[str, float]:
    start = datetime.fromisoformat(start_date).replace(tzinfo=timezone.utc)
    end = datetime.fromisoformat(end_date).replace(tzinfo=timezone.utc)
    period1 = int(start.timestamp())
    period2 = int(end.timestamp())
    url = (
        "https://query1.finance.yahoo.com/v8/finance/chart/"
        f"{quote(ticker)}?period1={period1}&period2={period2}&interval=1d&events=history&includeAdjustedClose=true"
    )
    req = Request(url, headers={"User-Agent": "Mozilla/5.0"})
    with urlopen(req, timeout=30) as response:
        payload = json.loads(response.read().decode("utf-8"))
    result = payload["chart"]["result"][0]
    timestamps = result.get("timestamp", [])
    quote_data = result["indicators"]["quote"][0]
    adj = result["indicators"].get("adjclose", [{}])[0].get("adjclose")
    closes = adj if adj else quote_data["close"]
    prices: dict[str, float] = {}
    for ts, close in zip(timestamps, closes):
        if close is None or (isinstance(close, float) and math.isnan(close)):
            continue
        date = datetime.fromtimestamp(ts, tz=timezone.utc).date().isoformat()
        prices[date] = float(close)
    return prices


def previous_trading_day(prices: dict[str, float], event_date: str) -> str:
    days = sorted(day for day in prices if day < event_date)
    if not days:
        raise ValueError(f"No trading day before {event_date}")
    return days[-1]


def event_trading_day(prices: dict[str, float], event_date: str) -> str:
    days = sorted(day for day in prices if day >= event_date)
    if not days:
        raise ValueError(f"No trading day on/after {event_date}")
    return days[0]


def build_market_reaction() -> list[dict[str, object]]:
    event_dates = [event["date"] for event in EVENTS]
    start = (datetime.fromisoformat(min(event_dates)) - timedelta(days=10)).date().isoformat()
    end = (datetime.fromisoformat(max(event_dates)) + timedelta(days=10)).date().isoformat()
    price_data: dict[str, dict[str, float]] = {}
    for label, ticker in TICKERS.items():
        price_data[label] = yahoo_prices(ticker, start, end)
        time.sleep(0.2)

    rows = []
    for event in EVENTS:
        row: dict[str, object] = {
            "date": event["date"],
            "event": event["event"],
            "source_id": event["source_id"],
        }
        event_date = event["date"]
        for label in TICKERS:
            prices = price_data[label]
            prev_day = previous_trading_day(prices, event_date)
            event_day = event_trading_day(prices, event_date)
            ret = prices[event_day] / prices[prev_day] - 1
            row[f"{label}_return_pct"] = ret * 100
            row[f"{label}_event_trading_day"] = event_day
        row["abnormal_return_pct"] = row["NOK_return_pct"] - row["Nasdaq_return_pct"]  # type: ignore[operator]
        rows.append(row)
    return rows


def write_csv(name: str, rows: list[dict[str, object]]) -> None:
    path = DATA_DIR / name
    if not rows:
        return
    fieldnames = list(rows[0].keys())
    with path.open("w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)


def main() -> None:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    market_reaction = build_market_reaction()
    datasets = {
        "nokia_segment_financials": NOKIA_SEGMENT_FINANCIALS,
        "ai_ran_operator_tracker": AI_RAN_OPERATOR_TRACKER,
        "ai_ran_stage_rubric": AI_RAN_STAGE_RUBRIC,
        "optical_peer_comparison": OPTICAL_PEER_COMPARISON,
        "ai_infrastructure_demand": AI_INFRASTRUCTURE_DEMAND,
        "market_reaction": market_reaction,
        "hypothesis_assessment": HYPOTHESIS_ASSESSMENT,
        "sources": SOURCES,
    }
    for dataset_name, rows in datasets.items():
        write_csv(f"{dataset_name}.csv", rows)
    with (DATA_DIR / "research_data.json").open("w", encoding="utf-8") as f:
        json.dump(datasets, f, indent=2)


if __name__ == "__main__":
    main()
