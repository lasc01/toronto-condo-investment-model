# executed inside build.py namespace
# =====================================================================
# RESEARCH
# =====================================================================
RS = wb.create_sheet("Research")
style_ws(RS)
RS.column_dimensions["A"].width = 34
for col, w in zip("BCDEF", [20, 20, 18, 60, 3]):
    RS.column_dimensions[col].width = w
put(RS, "A1", "Market Research: Toronto Condo Appreciation Outlook (as of 30 Nov 2026)", f_title)
put(RS, "A2", "Sources: TRREB, Urbanation, CMHC, Bank of Canada, RBC, TD, BMO, CIBC, Royal LePage, CBRE, Colliers, IRCC, City of Toronto. Full list at bottom.", f_sub)

def rsec(r, t):
    for c in range(1, 6):
        RS.cell(row=r, column=c).fill = fill_hdr
    RS.cell(row=r, column=1, value=t).font = f_hdr

def para(r, text, h=30):
    RS.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
    c = RS.cell(row=r, column=1, value=text); c.font = f_base; c.alignment = wrap
    RS.row_dimensions[r].height = h

# --- A. History
rsec(4, "A. HISTORICAL APPRECIATION (TRREB GTA condo apartment average selling price)")
for i, h in enumerate(["Period", "Avg price (CAD)", "Note"]):
    c = RS.cell(row=5, column=1 + i, value=h); c.font = f_bold; c.fill = fill_sec
hist = [
    ("Q4 2011", 336748, "TRREB Q4-2011 Condo Report"),
    ("Q4 2012", 332410, "Flat: record 2011-12 completions"),
    ("Q3 2016", 415643, "TRREB Q3-2016 Condo Report"),
    ("Q3 2017", 510206, "+22.7% y/y, boom phase"),
    ("Q1 2022 (peak)", 790418, "Cycle high (TRREB Q1-2023 report comparator)"),
    ("Q4 2024", 687874, "TRREB Q4-2025 Condo Report (your file)"),
    ("Q4 2025", 652945, "TRREB Q4-2025 Condo Report (your file)"),
    ("Q2 2026", 634972, "TRREB Q2-2026 Condo Report, -7.5% y/y"),
    ("Oct 2026 (month)", 621400, "TRREB Market Watch Oct-2026"),
]
for i, (p, v, n) in enumerate(hist):
    r = 6 + i
    put(RS, f"A{r}", p); put(RS, f"B{r}", v, f_in, CUR); put(RS, f"C{r}", n, f_note)
put(RS, "A16", "Derived growth rates", f_bold, fill=fill_sec)
RS["B16"].fill = fill_sec; RS["C16"].fill = fill_sec
derived = [
    ("CAGR Q4-2011 to Q4-2025 (14 yrs)", "=(B12/B6)^(1/14)-1", "Full cycle incl. boom and bust"),
    ("CAGR Q4-2011 to Q1-2022 peak (10.25 yrs)", "=(B10/B6)^(1/10.25)-1", "Boom: low rates + record immigration"),
    ("CAGR Q3-2016 to Oct-2026 (~10 yrs)", "=(B14/B8)^(1/10.1)-1", "Most recent decade"),
    ("Peak (Q1-22) to Oct-2026 drawdown", "=B14/B10-1", "Nominal; ~30% in real terms"),
    ("GTA all-home CAGR 1996-2021 (25 yrs)", "=(1095475/198150)^(1/25)-1", "$198,150 to $1,095,475 (TRREB, all types)"),
]
for i, (lab, fml, n) in enumerate(derived):
    r = 17 + i
    put(RS, f"A{r}", lab); put(RS, f"B{r}", fml, f_bold, PCT2); put(RS, f"C{r}", n, f_note)
para(23, "1990s precedent (CMHC, Sept 2025): after the 1989 peak, inflation-adjusted GTA prices fell ~39%, took ~7 years to bottom, and were still ~28% below peak 11 years later. The current downturn was ~26% real by Q2-2025. CMHC argues a full 1990s replay is less likely (milder recession, structural shortage, tighter lending), but this is the template for our Bear case.", 52)
para(24, "Takeaway: long-run Toronto condo appreciation of ~4-5% nominal was earned in an era of falling rates and record population growth. Neither tailwind exists for 2027-2036, so the Base case must sit below that history.", 32)

# --- B. Report insights
rsec(26, "B. KEY INSIGHTS: TRREB CONDO MARKET REPORT Q4-2025 (file in your folder)")
rep = [
    ("Sales", "3,880 (-15.0% y/y)", "Demand weak; buyers on sidelines."),
    ("New listings", "9,835 (-8.1% y/y)", "Listings fell less than sales, so inventory built."),
    ("Active listings", "8,916 (+6.2% y/y)", "Elevated choice; strong buyer negotiating power."),
    ("Average price (GTA)", "$652,945 (-5.1% y/y)", "Median $552,000; City of Toronto avg $690,607 (vs $715,920)."),
    ("Toronto Central avg", "$748,490", "C02 (Annex/Yorkville) avg $1.42M; C04 $1.21M. A $1M unit is top-decile size/quality."),
    ("Sale-to-list / days on market", "97% / 42 days (vs 37)", "Slower absorption; discounts to ask are normal."),
    ("Leased units Q4", "13,687 (+16.0% y/y)", "Rental demand absorbing supply, but at lower rents."),
    ("Units listed for rent Q4", "20,264 (+8.5% y/y)", "Rental competition from investor-owned completions."),
    ("Average rent (all)", "$2,592 (-6.0% y/y)", "2-bed $3,017 (-8.3%); 3-bed $3,777 (-5.8%)."),
    ("Macro panel", "BoC 2.25%, prime 4.5%, 5-yr 6.09%", "Unemployment 8.7%; CPI 2.2%. Posted 5-yr ~6% supports the 6% model rate."),
    ("Expert commentary", "TRREB", "If confidence improves in 2026, cheaper condos could pull first-time buyers out of renting; Ipsos polling still shows a gap between affordable and required payments."),
]
for i, h in enumerate(["Metric", "Q4-2025", "", "", "Implication"]):
    if h:
        c = RS.cell(row=27, column=1 + i, value=h); c.font = f_bold; c.fill = fill_sec
for i, (a, b, n) in enumerate(rep):
    r = 28 + i
    put(RS, f"A{r}", a); put(RS, f"B{r}", b)
    RS.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
    put(RS, f"E{r}", n, f_note, align=wrap)
    RS.row_dimensions[r].height = 26
para(39, "Rent check: the brief's $4,000/month is ~6% above the Q4-2025 average 3-bedroom lease ($3,777). Achievable for a large, well-located unit, but there is little cushion. Gross yield = 4.8%; after vacancy and 25% opex the cap rate is only 3.24%.", 32)

# --- C. Forecasts
rsec(41, "C. FORWARD-LOOKING FORECASTS (major banks, CMHC, brokerages, consultants)")
fhead = ["Source (date)", "Horizon", "Condo / Toronto view", "", "Implication for model"]
for i, h in enumerate(fhead):
    if h:
        c = RS.cell(row=42, column=1 + i, value=h); c.font = f_bold; c.fill = fill_sec
fc = [
    ("TD Economics (May 2026)", "2026-2028+", "GTA condo peak-to-trough -25-30%; a further 5-10% fall from Q1-26 to H2-27; 2026 -6-7%, 2027 -2-3% (Q4/Q4); stabilize late 2027; ~3%/yr from 2028 (income growth).", "Anchors Base: Yr1 -2%, Yr3-10 +3.5% (TD +0.5% supply-cliff premium)."),
    ("RBC Economics (Sept 2026)", "2026-2027", "Housing taking steps to recovery, but abundant Toronto/Vancouver inventory and investor apathy keep condo prices falling possibly into 2027.", "Supports negative Yr1 in Base/Bear."),
    ("CMHC HMO mid-year (Jul 2026)", "2026-2028", "Slow growth, weak demand, declining prices and easing rents in 2026; gradual improvement 2027-2028. Toronto condo starts stay low.", "Recovery is gradual, not V-shaped."),
    ("CMHC (Sept 2025)", "to 2027", "GTA real price index baseline: trough ~27% below peak, then +14% by end-2027 (still ~17% below peak).", "Supports Yr2 rebound in Base."),
    ("Royal LePage (Dec 2025 / Apr 2026)", "2026", "GTA condo -6.5% in 2026; Toronto aggregate still declining in Q2-2026.", "Near-term weakness confirmed by TRREB data."),
    ("CIBC (Benjamin Tal)", "Near term", "Further condo price declines needed before a recovery takes hold.", "Bear-case risk."),
    ("BMO (Doug Porter)", "Near term", "Does not see a quick turnaround in the condo demand-supply gap.", "Bear-case risk."),
    ("CBRE (Paul Morassutti)", "3-4 yrs", "Toronto expected to stabilize in 2026; stronger market in 3-4 years once unsold condo inventory clears, but it won't look like it used to.", "Supports Bull's later-cycle upside."),
    ("Colliers (Brian Rosen, Jan 2026)", "2026", "Signs of nearing a bottom, but distress expected through 2026.", "Trough timing 2026-27."),
    ("Urbanation (2026)", "2026-2029", "Completions fall ~25% in 2026 and again in 2027; possibly no new condos delivered by 2029; new sales at 35-yr low; rents 'likely found their floor'.", "Main upside driver for Yrs 3-10."),
]
for i, (a, b, c_, d) in enumerate(fc):
    r = 43 + i
    put(RS, f"A{r}", a, f_bold, align=wrap); put(RS, f"B{r}", b, align=wrap)
    RS.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
    put(RS, f"C{r}", c_, align=wrap); put(RS, f"E{r}", d, f_note, align=wrap)
    RS.row_dimensions[r].height = 42

# --- D. Macro drivers
rsec(54, "D. MACRO DRIVERS")
macro = [
    ("Interest rates", "Bank of Canada hiked 25 bp to 2.50% on 28 Oct 2026 (first hike since 2023) on Middle-East energy inflation risk; door left open to more. 5-yr GoC yield ~3.5%; best insured 5-yr fixed ~4.44%. Market participants see rate risks skewed upward. Verdict: no rate tailwind; renewal risk in Year 6 is real (test via Assumptions!B20)."),
    ("Immigration / population", "2027-2029 Levels Plan: 380,000 PRs and 370,000 new temporary residents per year; target to cut temporary residents below 5% of population by end-2027 (NPR share already down from 7.6% to 6.5%). Implies near-zero/negative NPR growth near term (the key condo-renter cohort), offset partly by up to 200,000 TR-to-PR transitions. Net: weak demand 2027, improving thereafter."),
    ("Supply pipeline", "GTA completions ~29,300 in 2025 (~50% above 10-yr avg) and ~21,850 scheduled for 2026, then falling sharply. Q1-2026 had zero new launches; record 7,243 units cancelled in 2025. A genuine supply cliff from 2028-2030, which is the strongest argument for above-inflation appreciation late in the hold."),
    ("Absorption & inventory", "Record ~4,295 completed-unsold new units (Q1-2026). Bulk investors now buying completed units at deep discounts (~40% below original price), clearing builder inventory. Combined new + resale GTHA inventory up only 1% y/y by Q2-2026, the slowest growth in 3 years. Resale active listings down 10% y/y (Oct-2026)."),
    ("Vacancy & rents", "Urbanation GTHA purpose-built vacancy hit 5.4% in Q1-2026 (highest since 2021) with incentives cutting face rents ~13%. By Q2-2026 condo rent declines narrowed to -1.3% y/y and Q3 showed 'rental recovery begins'. Supports flat Year-2 rent in Bear, modest growth in Base."),
]
for i, (a, b) in enumerate(macro):
    r = 55 + i
    put(RS, f"A{r}", a, f_bold, align=wrap)
    RS.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
    put(RS, f"B{r}", b, align=wrap)
    RS.row_dimensions[r].height = 58

# --- E. Scenario justification
rsec(61, "E. SCENARIO DERIVATION (feeds Assumptions rows 54-58)")
sj = [
    ("BASE: -2% / +2.5% / +3.5% (10-yr CAGR ~2.8%)", "Follows TD's path (2027 -2-3%, recovery from 2028, ~3%/yr long run) and CMHC's gradual 2027-28 improvement. Long-run 3.5% = income growth (~3%) + 0.5% supply-cliff premium. Deliberately below the 4.8% 2011-25 history because rates are no longer falling and population growth is capped. Rents: flat Yr1 (as given), +1.5% Yr2, +2.5% thereafter."),
    ("BULL: 0% / +4% / +5% (10-yr CAGR ~4.4%)", "Trough already in (TRREB Oct-26 prices up m/m; Urbanation says rents found their floor). Supply cliff plus 600k+ new PRs in 2027 tighten the market; CBRE's 'stronger in 3-4 years'. Yrs 3-10 at 5% replicates the 2011-2025 TRREB condo CAGR. Rents +3%/+3.5%."),
    ("BEAR: -7% / -4% / +1% (10-yr CAGR ~-0.3%)", "TD's lower bound (further 10% fall) extended, then a 1990s-style stagnation: CIBC/BMO see no quick fix, BoC tightening, NPR outflows. +1%/yr = roughly half of inflation, i.e. continued real decline. Year-10 value below purchase price. Rents -2% Yr2, +1.5% after."),
    ("Sensitivity range", "Requested 2%-5% band extended down to -2% to expose depreciation risk explicitly."),
]
for i, (a, b) in enumerate(sj):
    r = 62 + i
    put(RS, f"A{r}", a, f_bold, align=wrap)
    RS.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
    put(RS, f"B{r}", b, align=wrap)
    RS.row_dimensions[r].height = 58

# --- F. Sources
rsec(67, "F. SOURCES")
srcs = [
    ("TRREB Condo Market Report Q4-2025", "condo_report_Q4-2025.pdf (your folder)"),
    ("TRREB Condo Market Report Q2-2026", "https://trreb.ca/wp-content/files/market-stats/condo-reports/condo_report_Q2-2026.pdf"),
    ("TRREB Market Watch Oct-2026", "https://trreb.ca/wp-content/files/market-stats/market-watch/mw2610.pdf"),
    ("TRREB historical condo reports (2011, 2012, 2016, 2017, 2023)", "https://trreb.ca/market-data/condo-market-report/"),
    ("TD Economics: GTA Resale Condo Market Outlook (May 2026)", "https://economics.td.com/domains/economics.td.com/documents/reports/rs/CA_GTA_Resale_Condo_Market_Outlook.pdf"),
    ("RBC Economics: housing forecast update (Sept 2026)", "https://www.rbc.com/en/economics/?p=14238"),
    ("CMHC 2026 Housing Market Outlook, Summer Update", "https://www.cmhc-schl.gc.ca/observer/2026/summer-update-2026-housing-market-outlook"),
    ("CMHC: Is Toronto's condo downturn a repeat of the 1990s?", "https://www.cmhc-schl.gc.ca/observer/2025/is-toronto-condo-market-downturn-repeat-of-1990s"),
    ("Royal LePage 2026 forecast (via blogTO)", "https://www.blogto.com/real-estate-toronto/2025/12/average-toronto-condo-will-lose-value-2026/"),
    ("CIBC/Urbanation: further declines needed (MPA)", "https://www.mpamag.com/ca/mortgage-industry/market-updates/further-condo-price-declines-needed-before-market-recovers-say-cibc-and-urbanation/549575"),
    ("BMO Porter comment (MPA)", "https://www.mpamag.com/ca/mortgage-industry/industry-trends/more-pain-could-be-ahead-for-torontos-micro-condo-market-in-2026/560994"),
    ("CBRE Canada outlook 2026 (Morassutti)", "https://www.lexpert.ca/news/infrastructure-law/cbre-chairman-foresees-uncertain-global-economy-benefiting-canadas-commercial-real-estate/393828"),
    ("Colliers Canada (Rosen) via BNN Bloomberg", "https://www.bnnbloomberg.ca/business/2026/01/08/canadian-real-estate-at-a-turning-point-offices-recover-as-condo-market-faces-ongoing-distress/"),
    ("Urbanation Q1-2026 condo survey", "https://www.urbanation.ca/node/391"),
    ("Urbanation Q2-2026 rental report", "https://www.urbanation.ca/node/403"),
    ("Urbanation Q1-2026 vacancy 5.4%", "https://beta2.urbanation.ca/node/395"),
    ("Urbanation completions outlook (MPA)", "https://www.mpamag.com/ca/mortgage-industry/market-updates/condo-sales-in-the-gta-and-hamilton-just-hit-a-34-year-low/562692"),
    ("Bank of Canada rate decision 28 Oct 2026", "https://www.bankofcanada.ca/2026/10/fad-press-release-2026-10-28/"),
    ("Mortgage rates / GoC yields (nesto, Nov 2026)", "https://www.nesto.ca/mortgage-basics/mortgage-rates-forecast-canada"),
    ("IRCC 2027-2029 Levels Plan (MLT Aikins)", "https://www.mltaikins.com/?p=33491"),
    ("Foreign buyer ban extension to 2029 (Fasken)", "https://www.fasken.com/en/knowledge/2026/11/budget-2026-foreign-buyers-ban-extended-to-2029-with-a-proposed-exemption-for-new-homes"),
    ("City of Toronto 2025 property tax rates", "https://www.toronto.ca/services-payments/property-taxes-utilities/property-tax/2025-property-tax-rates/"),
    ("Condo fee benchmark (Canadian Press via BNN)", "https://www.bnnbloomberg.ca/business/real-estate/2026/06/22/condo-maintenance-fees-how-to-know-whether-theyre-too-high-or-not-high-enough/"),
]
for i, (a, u) in enumerate(srcs):
    r = 68 + i
    put(RS, f"A{r}", a, f_base, align=Alignment(vertical="top"))
    RS.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
    c = put(RS, f"B{r}", u, Font(name=F, size=9, color="0563C1", underline="single"))
    if u.startswith("http"):
        c.hyperlink = u

# =====================================================================
# EXEC SUMMARY
# =====================================================================
EX = wb.create_sheet("Exec_Summary")
style_ws(EX)
EX.column_dimensions["A"].width = 2
EX.column_dimensions["B"].width = 30
EX.column_dimensions["C"].width = 110
put(EX, "B1", "Executive Investment Assessment", f_title)
put(EX, "B2", "Toronto condo, CAD 1.0M, 80% LTV, 6% / 30-yr, $4,000 rent, 10-yr hold. Numbers in rows 5-12 are live formulas; narrative reflects the inputs as delivered.", f_sub)

def exrow(r, label, val, h=30, bold=False, fill=None):
    c1 = put(EX, f"B{r}", label, f_bold, align=wrap)
    c2 = put(EX, f"C{r}", val, f_bold if bold else f_base, align=wrap)
    if fill:
        c1.fill = fill; c2.fill = fill
    EX.row_dimensions[r].height = h

for c in (2, 3):
    EX.cell(row=4, column=c).fill = fill_hdr
EX["B4"] = "VERDICT"; EX["B4"].font = f_hdr
exrow(5, "Recommendation",
      '=IF(Model!$C$63<0,"DO NOT PROCEED at these terms. Levered IRR of "&TEXT(Model!$C$62,"0.0%")&" is below the "&TEXT(Assumptions!$B$49,"0%")&" hurdle (NPV "&TEXT(Model!$C$63,"$#,##0;($#,##0)")&"). The deal only works as a leveraged bet on appreciation, funded by ~"&TEXT(-Model!$D$38/12,"$#,##0")&"/month of negative cash flow.","PROCEED WITH CONDITIONS. Levered IRR of "&TEXT(Model!$C$62,"0.0%")&" clears the "&TEXT(Assumptions!$B$49,"0%")&" hurdle (NPV "&TEXT(Model!$C$63,"$#,##0")&").")',
      46, True, PatternFill("solid", fgColor="FCE4D6"))
exrow(6, "Scenario IRRs (Bear / Base / Bull)",
      '=TEXT(Scenario_Calc!$O$4,"0.0%")&"  /  "&TEXT(Scenario_Calc!$O$20,"0.0%")&"  /  "&TEXT(Scenario_Calc!$O$36,"0.0%")&"   |   Net profit: "&TEXT(Scenario_Calc!$O$6,"$#,##0;($#,##0)")&"  /  "&TEXT(Scenario_Calc!$O$22,"$#,##0;($#,##0)")&"  /  "&TEXT(Scenario_Calc!$O$38,"$#,##0;($#,##0)")', 20)
exrow(7, "Cash carry",
      '="Year-1 NOI "&TEXT(Model!$D$24,"$#,##0")&" vs debt service "&TEXT(-Model!$D$32,"$#,##0")&": cash flow "&TEXT(Model!$D$38,"$#,##0;($#,##0)")&" (DSCR "&TEXT(Model!$D$40,"0.00x")&"). Cumulative shortfall over the hold: "&TEXT(Model!$C$69,"$#,##0;($#,##0)")&", on top of "&TEXT(Assumptions!$B$16,"$#,##0")&" upfront."', 32)
exrow(8, "Negative leverage",
      '="Cap rate "&TEXT(Model!$C$72,"0.00%")&" and unlevered IRR "&TEXT(Model!$C$80,"0.0%")&" vs a "&TEXT(Assumptions!$B$19,"0.0%")&" mortgage: spread "&TEXT(Model!$C$81,"+0.0%;-0.0%")&". Every borrowed dollar costs more than the asset earns, so leverage amplifies losses more than gains."', 32)
exrow(9, "What has to go right",
      '="Break-even (IRR = 0%) needs "&TEXT(Model!$C$79,"0.0%")&"/yr appreciation; hitting the hurdle needs "&TEXT(Model!$C$77,"0.0%")&"/yr (exit value "&TEXT(Model!$C$76,"$#,##0")&"). Cash break-even rent is "&TEXT(Model!$C$75,"$#,##0")&"/month vs "&TEXT(Assumptions!$B$32,"$#,##0")&" achievable."', 32)
exrow(10, "Hurdle vs history",
      '="The "&TEXT(Model!$C$77,"0.0%")&" hurdle appreciation is roughly the 2011-2025 TRREB condo CAGR ("&TEXT(Research!$B$17,"0.0%")&"), achieved with falling rates and record immigration. Our research-based Base is "&TEXT(Assumptions!$C$59,"0.0%")&"."', 32)

for c in (2, 3):
    EX.cell(row=12, column=c).fill = fill_hdr
EX["B12"] = "KEY RISKS"; EX["B12"].font = f_hdr
risks = [
    ("1. Operating-cost understatement", "The brief's 25% opex ratio is light for a Toronto condo. A bottom-up stack (condo fee ~$880/mo, property tax ~$6.2k, insurance, repairs, leasing) runs ~47% of EGI (Assumptions!B44). Switching to itemized (B34 = 2) cuts the Base IRR from ~3.6% to ~0.7% and roughly doubles the cash drain to ~$34k in Year 1. Get the actual status certificate and tax bill before anything else."),
    ("2. Near-term price risk", "Every major forecaster (TD, RBC, CMHC, CIBC, BMO) expects GTA condo prices to stay soft into 2027; TD sees another 5-10% from Q1-2026. Buying now captures the remaining downside. Bear case: IRR ~-9%, ~$220k nominal loss."),
    ("3. Interest-rate / renewal risk", "BoC just hiked to 2.5% and rate risks are skewed up. The 5-yr term renews in 2031; +1% at renewal drops the Base IRR to ~2.8% (Assumptions!B20). At 7% the Base-like 3% appreciation case returns ~2% (Sensitivity Table 1)."),
    ("4. Rent & vacancy risk", "$4,000 is above the 3-bed average lease ($3,777, Q4-2025) after two years of falling rents. A 10% vacancy allowance helps, but 1990s-style rent stagnation would deepen the shortfall."),
    ("5. Liquidity & concentration", "Single asset, ~$430k of total cash committed over 10 years, sale costs ~5%, and a 1-2 year selling window in a weak market. Forced sale early is the worst outcome: a 5-year exit in the Base case loses money (IRR ~-2.8%)."),
    ("6. Legal eligibility (important)", "If the buyer is not a Canadian citizen or permanent resident, the federal ban on buying existing homes in Toronto is proposed to run to 1 Jan 2029 (Budget 2026), with an exemption proposed for NEW homes only. A qualifying foreign purchase also attracts 25% Ontario NRST + 10% Toronto MNRST (Assumptions!B13), which on its own makes the deal unworkable. Confirm residency status and get legal advice first."),
    ("7. Tax not modelled", "Returns are pre-tax. Rental losses can offset other Canadian income, but capital gains tax on sale and non-resident withholding (if applicable) will reduce realised returns. Consult a Canadian tax adviser."),
]
for i, (a, b) in enumerate(risks):
    exrow(13 + i, a, b, 58 if len(b) > 300 else 46)

for c in (2, 3):
    EX.cell(row=21, column=c).fill = fill_hdr
EX["B21"] = "WHAT WOULD MAKE IT INVESTABLE"; EX["B21"].font = f_hdr
fixes = [
    ("Price", "Negotiate hard. Buyers have leverage (97% sale-to-list, 42 days on market, inventory elevated). Each $50k off the price lifts the IRR materially; test in Assumptions!B5."),
    ("Timing", "Waiting for the late-2027 trough that TD/RBC flag avoids the Year-1 drawdown and may coincide with a rate peak. Re-run the model in 6-12 months."),
    ("Structure", "More equity reduces negative carry but not negative leverage; it lowers risk, not the return problem. A variable rate or shorter term is only attractive if you believe rates fall, which is the opposite of current BoC guidance."),
    ("Asset choice", "Price-to-rent of 20.8x (price / annual rent) is the core issue. Units with gross yields above ~6.5% (smaller, older, transit-adjacent, or 905 region) or a newly built unit bought at a bulk-investor discount fix the arithmetic."),
    ("Use case", "As a home you live in (no rent, no tax on gain via principal residence exemption), the logic changes completely. As a pure investment at these terms, GICs/bonds at ~3.5-4.5% offer a similar expected return with no leverage, liquidity or vacancy risk."),
]
for i, (a, b) in enumerate(fixes):
    exrow(22 + i, a, b, 44)
EX.freeze_panes = "B4"
