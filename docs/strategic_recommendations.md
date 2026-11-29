# Strategic Recommendations — Week 6 Final Report

## Fashion & Apparel Data Science Programme
**Author:** Sri-varshan-07  
**Date:** November 2026

---

## Overview

This document summarises the six strategic recommendations derived from the cumulative Week 2–5 analytical programme, presented in a format suitable for a senior management briefing.

---

## Recommendation 1: Real-Time Social-to-Shelf Signal Pipeline

**Evidence Base:** Week 3 EDA identified an 18.4-day lead time between social virality and retail sell-through (r = +0.82, p < 0.001).

**Action:** Deploy a daily social monitoring pipeline tracking TikTok, Instagram, and Pinterest velocity for 50+ fashion micro-categories. Automate +2σ alerts into the buying team workflow.

**Expected Impact:** Stockout rate on viral SKUs: 44.2% → <10%. Recovered revenue: ~$1.85M per season.

---

## Recommendation 2: 60/40 Dual-Source Procurement Policy

**Evidence Base:** Week 5 Newsvendor model + Monte Carlo simulation (N=1,000 trials).

**Action:** Commit 60% of open-to-buy to overseas factories (24-28 weeks ahead). Reserve 40% for nearshore chase capacity (14-day lead time), released on social velocity confirmation.

**Expected Impact:** +7.3% gross margin lift; −69.4% stockout incidents.

---

## Recommendation 3: Algorithmic 4-Tier Early-Decay Markdown Policy

**Evidence Base:** Week 3 markdown elasticity cliff at 35%; Week 5 markdown engine simulation.

**Action:** Replace blunt end-of-season clearance with progressive weekly discounts: −10% → −18% → −25% → −33%, triggered by 2-week rolling velocity underperformance. Hard ceiling of −33%.

**Expected Impact:** Average markdown depth: −32.8% → −4.2% for sustainable SKUs.

---

## Recommendation 4: Sustainable Textile Transition (25% OTB Reallocation)

**Evidence Base:** Week 3 sustainable fibre margin paradox — +640 bps net margin advantage; 91.2% vs 58.4% full-price sell-through.

**Action:** Redirect 25% of open-to-buy from virgin synthetics to organic linen and rPET blends. Establish supplier development programme with two certified sustainable mills.

**Expected Impact:** Sell-through uplift of 32.8 percentage points on converted SKUs.

---

## Recommendation 5: FastAPI Production Deployment (3-Phase Roadmap)

**Evidence Base:** Week 5 API stress test — P95 latency 42ms at 500 concurrent requests.

**Action:**
- Phase 1 (Months 1-2): 10 SKU pilot with ERP REST integration
- Phase 2 (Months 3-4): Full category rollout + Slack/Teams alerting
- Phase 3 (Months 5-6): Automated weekly model retraining pipeline

**Expected Impact:** Real-time merchandising decisions at <50ms latency at scale.

---

## Recommendation 6: Data Governance & Model Monitoring Framework

**Evidence Base:** Walk-forward backtest drift analysis across 16 weeks.

**Action:** Weekly automated data quality reports. WAPE/MDA monitoring with retraining triggers. A/B testing framework for algorithmic vs buyer-intuition decisions.

**Expected Impact:** Sustained forecast accuracy across multiple seasons as data distribution evolves.

---

*Document generated as part of Week 6 Final Deliverable — Data Science Internship Programme*
