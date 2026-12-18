# Macro deck handoff (18 Dec 2026)

STATUS: xlsx (11 tabs) and 28-slide pptx v1 BUILT (deck/*.pptx, build_pptx.py, build_xlsx.py). Open items: Dec MPC minutes + re-score Oct/Dec, euro-area nominal GDP, China CPI/PPI, animations (only fade transitions), pptx chart data is separate copy from xlsx.
Task: 28-slide white-background .pptx (native editable charts) + master xlsx (one tab per chart, native charts) on US/EZ/China/India economy and markets for Indian corporate-sales bankers. User style: terse (caveman) replies, batch questions, no spending. Neutral tone on Fed/RBI. Plan outline agreed (see below). Nothing built yet; no files delivered.

## Data (user uploads in dataupload/ on main; Bloomberg tab exports, last good date 2026-12-17)
- equityindices: SPX NDX SOX SXXP SHSZ300 NIFTY. Since 31 Dec 24: SPX +22.4%, NDX +30.4, SOX +104.4, SXXP +25.4, CSI300 +1.5, Nifty +8.5. Peaks: SPX/NDX 6 Oct 26 (now -8.0/-12.2%), SOX 22 Jun 26 (-30.4%), CSI300 22 Jun 26 (-21.1%), Nifty 2 Jan 26 (-2.5%), SXXP 13 Nov 26 (-4.2%).
- AIstocks (GEV, MU, SK Hynix 000660 KS, SNDK, VST, CEG, LUMN): MU +922% since 31 Dec 24 (peak 25 Jun 26, now -29%); SK Hynix +604% (peak 22 Jun 26, now -59%); SNDK from 13 Feb 25 +2046% (peak -67%); GEV +145% (-31.5%); VST -2% (peak Sep 25); CEG +20%. GEV/SNDK have NaN gaps.
- yields: UST 2y 4.24 (Dec24) 3.47 (Dec25) 4.17 (Jun26) 4.81 (17 Dec 26); 10y 4.57/4.17/4.47/4.99; 30y 4.78/4.84/4.95/5.37; India 10y 6.76/6.59/6.75/7.24; 5y 6.72/6.31/6.42/7.11; 1y static 7.086 (stale, DO NOT chart, ask user or drop). India 10y low 6.24 (28 May 25), high 7.48 (26 Oct 26). UST 10y high 5.30 (5 Oct 26).
- FX: spot, 6M and 1Y forward premia (%). Spot 84.96 (18 Dec 24) -> 89.88 (Dec25) -> peak 96.83 (20 May 26) -> 92.27. 6M premia 1.75 (Jun25) -> 3.7 (Sep26) -> 5.34 (Oct26) -> peak 5.85 (26 Nov 26) -> 4.74; 1Y peak 4.73 (26 Nov). 1Y series starts 18 Dec 25.
- bank credit/deposit xlsx (fortnightly, to 15 Nov 26): credit y/y 20.15%, deposit 17.43%, CD ratio 82.4%. y/y computed with 26-period lag (check holiday gaps). Credit y/y ~10-11% mid-2025 -> 15 (Feb26) -> 20+ (Aug-Nov 26).
- NSDL AUC files = FPI category-wise totals. User confirmed (18 Dec): only OVERALL FPI AUC needed, no sector split. Equity AUC Rs cr: Dec24 71.18L, Mar25 66.79L, Dec25 74.25L, Mar26 62.46L, Oct26 65.25L, Nov26 73.67L (see series/nsdl_fpi_auc_totals.csv).
- RBI liquidity (data branch, liquidity/parsed): mmo.jsonl peak surplus ~Rs 10.5L cr on 9 Sep 26; +2.85L cr deficit 16 Dec.

## Facts gathered
Fed: hikes 16 Sep (3.75-4.00) and 9 Dec (4.00-4.25, 12-0); Warsh chair, no dot, 2027 median 4.6. RBI: +25bp 7 Oct (5.50), +50bp 4 Dec (6.00, 5-1); Dec minutes publish 18 Dec (not fetched). FCNR(B) facts per user message (window 8 Jun-31 Aug, $143.6bn by 18 Sep). Nifty PE 21.1 (5y low 19.3 on 30 Oct 26). FPI: Nov 26 record inflow ~Rs 1.55L cr. China Q3 GDP 4.5%. IMF Oct WEO 2026 nominal GDP: US 32.6tn, China 21.5tn, India 4.06tn; growth US 2.3, China 4.5, EZ 1.1, India 7.0 (EZ nominal total still needed; old deck wrongly said RBI Dec unanimous).

## TODO
1. Fetch RBI Dec minutes; score MPC (Jun/Aug/Oct/Dec) and Fed speakers on 1-5 (labelled analyst view).
2. Build master xlsx (xlsx skill) + 28-slide pptx (pptx skill, pptxgenjs/python-pptx native charts, XML transitions).
3. Missing: China CPI/PPI, EZ nominal GDP, AAA spreads, global AI flow concentration.
4. Render-check, verify numbers, deliver via SendUserFile.

Slide outline: 1 title/agenda; 2 GDP bubble; 3 oil shock; 4-7 US/EZ/China/India +/-; 8-10 Fed; 11-14 RBI; 15-17 markets/AI; 18-21 India equity/FPI/PE; 22-23 debt; 24-27 FX/FCNR/forwards/credit-deposit; 28 so-what.
