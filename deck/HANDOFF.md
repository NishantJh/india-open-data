# Macro deck handoff (18 Dec 2026)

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


## Update 18 Dec 12:25 (user inputs, for next agent)
- ECB hiked 25bp on 17 Dec to 2.75% deposit rate; one more hike expected in next 6 months (3.00%).
- RBI expected to hike again by 25 or 50bp over next 6 months (slides 16, 28 show both scenarios; replaced "Feb hike" wording).
- MPC scores: Fed scores are latest. India: Dec 2026 minutes not yet released/uploaded; user will upload. Then re-score all MPC members (Oct, Dec) on the 1-5 scale and update slides 12/14/15/16 and xlsx.
- GDP fixes from user: US Q4-24 2.6% y/y, 2.4% q/q annualised; Q1-25 2.3% y/y, 0.1% q/q annualised. Euro area q/q (y/y): Q4-24 0.3 (1.6), Q1-25 0.5 (1.6), Q2-25 0.0 (1.4). Euro Q3-25 onward: 0.3, 0.2, 0.0, 0.6, 0.4 (Eurostat 7 Dec vintage).
- Slide 7 China now has youth unemployment chart (NBS 16-24 ex students: Jun 14.9, Jul 17.9, Aug 18.9, Sep 18.0, Oct 17.2) plus housing/consumption KPIs.

- Convention (user, 18 Dec): use Indian FY and quarters everywhere (Q1 = Apr-Jun, Q3 FY27 = Oct-Dec 2026). Charts for US/EZ/China/India growth relabelled Q3 FY25..Q2 FY27 (calendar Q4-24..Q3-26). Any new slide must follow this; state calendar months when ambiguous.

## Update 18 Dec 13:00 (design v3, 31 slides)
- Palette cut to 4 hues with tints (navy, blue, teal, rust). Titles Title Case, no semicolons, no meta wording ("for effect", "presenter", "earlier outlook").
- Line charts: no markers, 1.5pt. Area charts for youth unemployment and FPI AUC. Native chart wipe-in animation on every chart slide (auto, after slide opens). Slide 3 bubbles are autoshapes (not a native chart) with PowerPoint motion-path + scale animation 2024>2025>2026; static view shows 2024. Only tested in LibreOffice render, not PowerPoint.
- Slide 3 history (2024-25 nominal GDP and growth) is approximate/from memory except euro area World Bank: verify against IMF WEO.
- New slides: 17 India inflation risks (WPI, CPI breadth, values read from PricePulse India images, approximate), 28 forward premia backstory, 29 credit-deposit gap and LCR concerns, 31 Thank you. Liquidity (27) -> premia (28) -> CD growth (29).
- Outline on slide 2 uses slide numbers: Macro 3-9, Fed/RBI 10-17, Equities 18-23, Bonds 24-25, Rupee 26-29, Outlook 30.

## Update 18 Dec 14:00 (user edits, v3.1)
- User edited title slide (title MacroEconomic & Markets Overview; placeholders for presenter name; date 19 Dec 2026). Keep.
- Removed all bottom "link to next slide" banners. Slide 3: trails removed, year labels entrance-only (earlier exit effects likely broke the 2026 step), bubble area = GDP.
- India CPI Nov-25 = 0.5%. India GDP y/y by FY quarter now: Q3 FY25 7.4, Q4 FY25 6.6, Q1 FY26 6.9, Q2 FY26 8.1, Q3 FY26 7.7, Q4 FY26 8.6, Q1 FY27 7.8, Q2 FY27 7.9 (user).
- China youth unemployment chart back to bars. Slides 18-19 lines use a wider palette; KPI tiles and flow boxes match line colours. Slide 15 defines hawkishness score; re-score after Dec minutes.
- v3.2: slide 3 bubbles use one two-leg motion path per bubble (second path restarted from layout origin = jerk) and one scale 2024->2026 (2025 size is linear interpolation); common-quarter chart has no animation; labelled charts hide value axis and gridlines.
- v3.3: GDP charts on slides 5 and 8 show quarter months under FY labels (Q2 FY27 = Jul-Sep 2026 = US/euro area calendar Q3 2026); mapping audited for US, euro area, China, India.
- v3.4: US Q2 FY27 (Jul-Sep 2026) y/y = 2.4% (compounded from BEA q/q annualised 0.5,2.5,2.2,4.3; earlier 2.1% was pre-revision). Slide 3 title: India is an eighth of US size.
- v3.5: slide 3 bubbles resized with exact per-year keyframes (ppt_w/ppt_h) and year box lists GDP $tn; diameter ~ sqrt(GDP) so area ~ GDP. Changes are small (US +12% in 2 years).
