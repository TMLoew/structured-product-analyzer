---
name: structured-product-analysis
description: >
  Use this skill whenever analyzing ANY structured product: Barrier Reverse Convertibles (BRCs),
  Autocallables, Warrants, Knock-Out Warrants, Mini Futures, Tracker Certificates, Bonus Certificates,
  Discount Certificates, Capital Protection Notes, or similar. Covers termsheet parsing, risk assessment,
  financial modeling (Excel), synthetic replication, and bilingual (EN/DE) output. Trigger on any mention
  of structured product, termsheet, BRC, warrant, knock-out, mini future, barrier, autocallable, etc.
---

# Structured Product Analysis Skill

## Overview

Analyze ANY structured investment product from ANY issuer, market, or currency. Produce risk assessments, financial models (Excel), and formatted reports (PDF) in English and German.

**This skill also ships with `analyze.py`** — a standalone Python script for local execution. See "Local Execution" section.

---

## PRODUCT TYPES AND THEIR KEY PARAMETERS

Different products require different analysis paths. First identify the product type, then extract the parameters specific to that type.

### Category 1: Yield Enhancement

| Product | Key Mechanism | Key Parameters |
|---|---|---|
| **BRC** (Barrier Reverse Convertible) | Sell put + earn coupon. Barrier breach → physical delivery of worst performer | barrier %, observation type, coupon, callable, worst-of count |
| **Multi-BRC** | Same as BRC but worst-of multiple underlyings | Same + number of underlyings |
| **Autocallable** | Conditional coupon + early redemption if above autocall level | barrier %, autocall levels, coupon conditions, observation dates |
| **Discount Certificate** | Buy underlying at discount, capped upside | cap level, discount %, underlying |
| **Bonus Certificate** | Bonus payment if barrier not breached | barrier %, bonus level, participation above bonus |
| **Reverse Convertible** (no barrier) | Fixed coupon, physical delivery if below strike at maturity | strike, coupon, settlement |

### Category 2: Leverage

| Product | Key Mechanism | Key Parameters |
|---|---|---|
| **Warrant (Call)** | Right to buy underlying at strike | strike, expiry, ratio, exercise style (American/European), premium |
| **Warrant (Put)** | Right to sell underlying at strike | strike, expiry, ratio, exercise style, premium |
| **Knock-Out Warrant (Call)** | Call warrant that expires worthless if KO barrier hit | strike, KO barrier, expiry, ratio, distance to KO |
| **Knock-Out Warrant (Put)** | Put warrant that expires worthless if KO barrier hit | strike, KO barrier, expiry, ratio, distance to KO |
| **Mini Future (Long)** | Leveraged long with stop-loss. No expiry (open-end). | financing level, stop-loss, ratio, leverage, funding cost |
| **Mini Future (Short)** | Leveraged short with stop-loss. No expiry (open-end). | financing level, stop-loss, ratio, leverage, funding cost |

### Category 3: Participation

| Product | Key Mechanism | Key Parameters |
|---|---|---|
| **Tracker Certificate** | 1:1 participation in underlying (index, basket, theme) | ratio, management fee, underlying composition |
| **Capital Protection Note** | Protected principal + capped upside participation | protection %, participation rate, cap, underlying |
| **Outperformance Certificate** | 1:1 below strike, accelerated above | strike, outperformance factor, cap (if any) |

---

## TERMSHEET PARSING — HOW IT WORKS

### The problem
Every bank formats termsheets differently. A Julius Baer termsheet has different field names, layout, and structure than Leonteq, UBS, Swissquote, BCV, or LUKB. There is no universal format.

### The solution: JSON config as universal interface

```
Termsheet (any format)  →  [Claude or human extracts]  →  product.json  →  analyze.py
```

**When using Claude:** Claude reads the termsheet (PDF, image, or text) and extracts all parameters into the standard JSON config format. Claude handles the bank-specific interpretation.

**When running locally without Claude:** The user fills in `product.json` manually from the termsheet, or uses the interactive CLI wizard (`python analyze.py --wizard`).

### Bank-specific extraction hints for Claude

When Claude reads a termsheet, use these mappings to find the right fields. Banks use different terminology for the same concepts:

| Concept | Julius Baer | Leonteq | UBS | Swissquote | BCV | LUKB |
|---|---|---|---|---|---|---|
| Barrier level | "Barrier" | "Knock-In Level" / "Barrier Level" | "Knock-In Barrier" | "Barrière" / "Barrier" | "Barrière" | "Barriere" |
| Barrier observation | "Barrier Observation" | "Barrier Event" | "Knock-In Determination" | "Type de barrière" | "Observation" | "Barrierebeobachtung" |
| Coupon | "Coupon" | "Coupon" | "Coupon p.a." | "Coupon" | "Coupon" | "Coupon" |
| Strike | "Strike Level" / "Conversion Price" | "Strike" / "Exercise Price" | "Initial Fixing" / "Strike" | "Prix d'exercice" | "Strike" | "Ausübungspreis" |
| Settlement | "Settlement Type" / "Redemption" | "Settlement" | "Redemption" | "Règlement" | "Livraison" | "Abwicklung" |
| Callable | "Issuer Call" / "Early Redemption" | "Callable" / "Issuer Call" | "Early Redemption" | "Remboursement anticipé" | "Rappel" | "Kündbar" |
| Knock-out | "Knock-Out Level" / "Stop Loss" | "Knock-Out Barrier" | "Knock-Out" | "Knock-Out" | "Knock-Out" | "Knock-Out" |
| Financing level | "Financing Level" / "Strike" | "Current Financing Level" | "Financing Level" | "Niveau de financement" | "Finanzierung" | "Finanzierungslevel" |
| Ratio | "Ratio" / "Conversion Ratio" | "Ratio" | "Ratio" / "Bezugsverhältnis" | "Ratio" | "Ratio" | "Bezugsverhältnis" |
| Valor | "Valor" / "Swiss Security No." | "Valor" | "Valor" | "Valor" | "N° valeur" | "Valor" |
| ISIN | "ISIN" | "ISIN" | "ISIN" | "ISIN" | "ISIN" | "ISIN" |

**Common gotchas per bank:**
- **Leonteq**: Often uses "100.00%" for strike and expresses barrier as absolute price AND percentage — extract the percentage. Product names sometimes differ from standard SVSP categories.
- **Julius Baer**: May list coupon as total amount per denomination rather than annual percentage — convert. Uses "Conditional Coupon" for autocallables.
- **UBS**: "Initial Fixing Level" is the strike reference. "Knock-In Barrier" can be expressed as % or absolute. KeyInvest platform uses its own product naming.
- **Swissquote**: Termsheets often bilingual FR/EN or FR/DE — extract from whichever language is clearer. Warrants and mini futures listed on their own platform may show real-time data differently.
- **BCV**: Termsheets primarily in French — "Sous-jacent" = underlying, "Échéance" = maturity, "Valeur nominale" = denomination, "Rendement" = yield.
- **LUKB**: German-language termsheets — "Basiswert" = underlying, "Laufzeit" = tenor, "Stückelung" = denomination, "Barriere" = barrier.

### Claude's extraction procedure

When a user uploads a termsheet:

1. **Identify the issuer** — look for logo, "Issued by", bank name
2. **Identify the product type** — look for SSPA/SVSP code if present, or infer from structure:
   - Has barrier + coupon + underlying basket → BRC or Autocallable
   - Has knock-out + strike + ratio → KO Warrant
   - Has financing level + stop-loss → Mini Future
   - Has strike + expiry + ratio only → Warrant
   - Has participation rate + protection → Capital Protection Note
   - Has cap level + discount → Discount Certificate
   - Has bonus level + barrier → Bonus Certificate
3. **Extract ALL parameters** using the bank-specific mappings above
4. **Confirm with user** — show extracted parameters and ask for confirmation before proceeding
5. **Ask about dual-currency display** — if the product's denomination currency differs from the user's likely home currency (e.g. a EUR product for a Swiss investor), ask: *"The product is denominated in EUR. Would you like amounts also shown in CHF (or another home currency)?"* If yes, set `home_currency` in the config. If the user's home currency matches the product currency, skip this.
6. **Proceed to analysis** following the product-specific steps below

---

## STEP-BY-STEP ANALYSIS INSTRUCTIONS

Follow these steps in order. Do not skip steps.

---

### STEP 1: Extract and confirm product parameters

**Universal parameters (all products):**

| Field | Description |
|---|---|
| product_type | BRC, Autocallable, Warrant_Call, Warrant_Put, KO_Warrant_Call, KO_Warrant_Put, Mini_Future_Long, Mini_Future_Short, Tracker, CPN, Discount_Cert, Bonus_Cert |
| issuer | Bank name |
| issuer_rating | Credit rating (Moody's / S&P) |
| underlying(s) | Name(s) and yfinance ticker(s) |
| denomination_currency | CHF, EUR, USD, GBP, JPY, etc. |
| denomination_amount | Per unit (e.g., 1000, 5000, or 1 for warrants/minis) |
| home_currency | Optional. If the user's home currency differs from the product's denomination, set this (e.g. `"CHF"`) to show dual-currency amounts throughout. Set to `null` or omit to disable. |
| issue_date | Start date |
| maturity_date | End date (or "open-end" for mini futures) |
| valor / isin | Product identifier |

**Additional parameters by product type:**

| Product Type | Additional Required Fields |
|---|---|
| BRC / Multi-BRC | coupon_pct, coupon_frequency, barrier_pct, barrier_observation (continuous/daily/european), strike_pct, settlement (physical/cash), callable (yes/no + frequency) |
| Autocallable | barrier_pct, barrier_observation, autocall_levels (list of % per date), coupon_pct, coupon_conditions, observation_dates |
| Warrant (Call/Put) | strike, expiry, ratio, exercise_style (american/european), current_premium |
| KO Warrant (Call/Put) | strike, ko_barrier, expiry, ratio, exercise_style, current_premium |
| Mini Future (Long/Short) | financing_level, stop_loss_level, ratio, funding_cost_pct |
| Discount Certificate | cap_level, discount_pct |
| Bonus Certificate | barrier_pct, bonus_level, participation_above_bonus |
| Capital Protection Note | protection_pct, participation_rate, cap_pct |
| Tracker Certificate | ratio, management_fee_pct, underlying_composition |

---

### STEP 2: Fetch market data with yfinance

**yfinance is ALWAYS the primary data source.** Only use web search as fallback.

For EACH underlying, fetch:

| Metric | yfinance field | Purpose |
|---|---|---|
| Current price | currentPrice | Position snapshot |
| 52W low | fiftyTwoWeekLow | Barrier/KO proximity check |
| 52W high | fiftyTwoWeekHigh | Range context |
| Beta | beta | Volatility risk |
| P/E ratio | trailingPE | Valuation risk |
| Average volume | averageVolume | Liquidity |
| Dividend yield | dividendYield | Carry cost (warrants/mini futures) |
| Sector | sector | Cyclicality assessment |
| Currency | currency | Cross-currency check |

**Ticker suffix guide** (try in order if first fails):
- Swiss: `.SW` — German: `.DE` — French: `.PA` — UK: `.L` — Japan: `.T` — US: no suffix — HK: `.HK`

**Then calculate derived metrics depending on product type:**

**For barrier products (BRC, Autocallable, Bonus Cert):**
```
Barrier level (abs) = initial_fixing × barrier_pct
Distance to barrier (%) = (currentPrice − barrier_level) / currentPrice × 100
52W low vs barrier = fiftyTwoWeekLow − barrier_level  → if negative: FLAG CRITICAL
```

**For KO products (KO Warrants, Mini Futures):**
```
Distance to KO (%) = (currentPrice − ko_barrier) / currentPrice × 100  [for calls/longs]
Distance to KO (%) = (ko_barrier − currentPrice) / currentPrice × 100  [for puts/shorts]
→ if < 10%: FLAG WARNING
→ if < 5%: FLAG CRITICAL
```

**For warrants:**
```
Intrinsic value = max(0, (currentPrice − strike) × ratio)  [calls]
Intrinsic value = max(0, (strike − currentPrice) × ratio)  [puts]
Time value = current_premium − intrinsic_value
Moneyness = currentPrice / strike  [calls] or strike / currentPrice [puts]
```

**For mini futures:**
```
Leverage = currentPrice / (currentPrice − financing_level)  [longs]
Leverage = currentPrice / (financing_level − currentPrice)  [shorts]
Distance to stop-loss (%) = (currentPrice − stop_loss) / currentPrice × 100  [longs]
```

---

### STEP 3: Assess risks (product-type specific)

#### 3A — Yield Enhancement Products (BRC, Autocallable, Bonus/Discount Cert)

1. **Worst-of multiplier** (multi-underlying only): More names = higher probability of breach. Correlations rise in stress.
2. **Underlying-specific risks**: For EACH underlying — price vs initial, 52W low vs barrier, beta, sector, idiosyncratic risks. **Flag the highest-risk name.**
3. **Barrier observation type**: Continuous >> daily close >> European in terms of breach risk.
4. **Callable/Autocall feature** (if applicable): Asymmetric — called in good times, stuck in bad.
5. **Issuer credit risk**: Rating, wrong-way risk, recovery rate.
6. **Liquidity**: Issuer secondary market only, wide spreads in stress.
7. **Tax treatment**: Jurisdiction-dependent. Swiss private investors: BRC coupons often tax-free.

#### 3B — Leverage Products (Warrants, KO Warrants, Mini Futures)

1. **Distance to knock-out** (KO warrants, mini futures): How much can the underlying move against you before total loss? < 10% = elevated risk.
2. **Leverage**: Higher leverage = larger gains AND losses. Calculate current effective leverage.
3. **Time decay** (warrants): Theta erodes value daily. Accelerates near expiry. Quantify monthly time decay if possible.
4. **Implied volatility vs. historical**: Is the warrant expensive (high IV) or cheap (low IV)?
5. **Funding costs** (mini futures): Annual financing cost erodes value. Compare to alternative leverage (margin, CFDs).
6. **Gap risk** (KO products): Overnight gaps can jump past KO barrier. Not compensated — product goes to zero or residual value.
7. **Dividend risk** (warrants): Non-dividend-protected warrants lose value on ex-div. Check calendar.
8. **Issuer credit risk**: Same as yield enhancement, but impact proportionally smaller (smaller notional).
9. **Spread**: Bid-ask spread as % of product price. Wider = more expensive to trade.

#### 3C — Participation Products (Tracker, CPN, Outperformance)

1. **Management fee** (trackers): Compounds over time. 1% p.a. over 5 years = ~5% drag.
2. **Tracking error**: Does the tracker actually replicate the underlying? Check methodology.
3. **Issuer credit risk**: Important for CPNs — your "protection" is only as good as the issuer.
4. **Participation/cap trade-off** (CPNs): What do you give up for the protection?
5. **Opportunity cost**: Compare to direct investment in underlying.

---

### STEP 4: Scenario analysis (product-type specific)

#### Yield Enhancement Scenarios

| Scenario | Model for BRC/Autocallable | Model for Discount/Bonus |
|---|---|---|
| Bull case | No breach, full coupon + capital | Cap reached, max return |
| Base case | No breach, possible early call | Moderate gain, below cap |
| Mild bear | Near-barrier but no breach | Below purchase, above barrier |
| Barrier breach, moderate | Worst-of at 60-80% of initial | Barrier breached, bonus lost |
| Barrier breach, severe | Worst-of at 30-50% of initial | Deep loss |
| Catastrophic | Worst-of near zero | Near-total loss |

#### Leverage Product Scenarios

| Scenario | Model for Warrants | Model for KO Warrants | Model for Mini Futures |
|---|---|---|---|
| Strong favorable move | +20% underlying → warrant P&L | +20% underlying → KO warrant P&L | +20% underlying → mini future P&L |
| Moderate favorable | +10% underlying | +10% underlying | +10% underlying |
| Flat (time decay) | 0% underlying, 1 month later | 0% underlying, 1 month later | 0% underlying, funding cost |
| Moderate adverse | -10% underlying | -10% underlying | -10% underlying |
| KO / Stop-loss hit | N/A (warrants don't KO) | Underlying hits KO → value = 0 or residual | Underlying hits stop-loss → residual value |
| Expiry worthless | Out of money at expiry → total loss | Same | N/A (open-end) |

**Always include concrete P&L per unit** in the product's denomination currency. If `home_currency` is set, also show the converted amount (e.g. "EUR +50.00 / CHF +47.25").

---

### STEP 5: Synthetic replication / decomposition

Explain what the product actually IS in terms of standard instruments.

| Product | Decomposition |
|---|---|
| BRC | Long bond + short down-and-in put (worst-of if multi) + short call (if callable) |
| Autocallable | Long zero-coupon bond + short knock-in put + long digital options at autocall levels |
| Discount Certificate | Long underlying + short call at cap level |
| Bonus Certificate | Long underlying + long down-and-out put at barrier |
| Warrant (Call) | Long call option (strike, expiry, ratio) |
| Warrant (Put) | Long put option (strike, expiry, ratio) |
| KO Warrant (Call) | Long up-and-in call with KO barrier |
| KO Warrant (Put) | Long down-and-in put with KO barrier |
| Mini Future (Long) | Long underlying funded by issuer loan at financing level = leveraged long + stop-loss |
| Mini Future (Short) | Short underlying, proceeds deposited = leveraged short + stop-loss |
| Capital Protection | Long zero-coupon bond (at protection level) + long call (participation) |
| Tracker | Long underlying basket/index (minus fees) |

**Then provide:**
1. DIY replication steps (table)
2. Cost comparison: packaged vs. DIY (~8-10 rows)
3. P&L comparison per unit in product's currency
4. Estimated issuer margin
5. When does DIY make sense vs. packaged?

---

### STEP 6: Write recommendation

**For yield enhancement:** State one of: **Buy / Cautious / Pass**
- The case for (3-5 points)
- The case against (3-5 points)
- Who this suits / who should avoid
- Bottom line (1-2 sentences, bold)

**For leverage products:** State one of: **Suitable / Expensive / Avoid**
- Is the pricing fair (spread, funding)?
- Is the leverage appropriate for the thesis?
- Is the distance to KO/stop-loss adequate?
- Bottom line

**For participation:** State one of: **Buy / Neutral / Pass**
- Fee drag vs. convenience
- Tracking quality
- Alternative options (ETFs, direct)
- Bottom line

---

## OUTPUT SPECIFICATIONS

### File Naming — MUST be self-descriptive
**Pattern:** `{Issuer}_{KeyMetric}_{ProductType}_{Underlyings}_{Identifier}_{DocType}_{Lang}.{ext}`

Use the most identifying metric for each product type:
- Yield enhancement: coupon% (e.g., `17.09pct`)
- Warrants/KO: strike (e.g., `Strike380`)
- Mini futures: financing level (e.g., `FL285`)
- Discount/Bonus: cap or bonus level (e.g., `Cap115`, `Bonus120`)
- Tracker: fee (e.g., `Fee0.50pct`)

**Examples:**
```
Julius_Baer_17.09pct_BRC_HOLN_SREN_UBSG_VACN_Valor151554555_Model_EN.xlsx
UBS_Strike380_KO_Warrant_Call_NESN_ISIN-CH123456_Analysis_EN.pdf
Leonteq_FL285_Mini_Future_Long_NOVN_Valor987654_Modell_DE.xlsx
Swissquote_8.50pct_Autocall_ROG_NOVN_ISIN-CH789012_Analyse_DE.pdf
```

### File Separation — ALWAYS separate files per language
- Bilingual request → 4 files minimum (EN xlsx, DE xlsx, EN pdf, DE pdf)
- Single language → 2 files (xlsx + pdf)

---

### Excel Model Structure (CFI-Compliant)

**Yield enhancement products** — 7 sheets:

| Sheet (EN) | Sheet (DE) | Contents |
|---|---|---|
| Cover | Deckblatt | Product info, model checks, table of contents |
| Dashboard | Dashboard | Key outputs, scenario toggle, position snapshot, recommendation |
| Drivers | Treiber | Best/Base/Worst toggle (C5 = 1/2/3), volatile assumptions |
| Inputs | Eingaben | All hardcoded data (blue font), yfinance market data |
| Scenario Analysis | Szenarioanalyse | Cash flows per scenario |
| Payoff Schedule | Auszahlungsplan | Coupon waterfall, option decomposition |
| Synthetic Replication | Synthetische Replikation | DIY components, cost/P&L comparison |

**Leverage products** — 6 sheets:

| Sheet (EN) | Sheet (DE) | Contents |
|---|---|---|
| Cover | Deckblatt | Product info, Greeks summary (warrants), leverage metrics |
| Dashboard | Dashboard | Current position, breakeven, scenario toggle |
| Drivers | Treiber | Best/Base/Worst toggle, IV assumptions, holding period |
| Inputs | Eingaben | Product terms, yfinance market data |
| Scenario Matrix | Szenariomatrix | P&L across price × time (warrants) or price × funding (mini futures) |
| Cost Analysis | Kostenanalyse | Spread, funding, dividend, comparison to alternatives |

**Participation products** — 5 sheets:

| Sheet (EN) | Sheet (DE) | Contents |
|---|---|---|
| Cover | Deckblatt | Product info, fee summary |
| Dashboard | Dashboard | NAV tracking, fee drag, performance comparison |
| Inputs | Eingaben | Product terms, underlying composition, yfinance data |
| Fee Analysis | Kostenanalyse | Fee impact over time, comparison to ETFs/direct |
| Scenario Analysis | Szenarioanalyse | Returns across underlying performance levels |

**Formatting rules (all products):**
- Blue font (#0000FF) = hardcoded inputs
- Black font = formulas
- Green font (#008000) = cross-sheet references
- Yellow fill (#FFFF00) = driver switch cell
- Headers: dark blue (#1F4E79) fill, white bold text
- Currency: product's denomination (e.g., `CHF #,##0.00`, `EUR #,##0.00`)
- Font: Arial throughout
- Formulas reference cells, never hardcoded values
- German model: all sheet names, headers, labels translated

---

### PDF Report Structure — Narrative Analyst Note

The PDF reads like a **sell-side research note**. Prose-first. Tables support the narrative.

**Yield enhancement PDF sections:**
1. Product Structure Summary — brief paragraph + key-parameters block
2. What You're Actually Buying — plain-language explanation
3. Risk Assessment — numbered bold headings with explanatory paragraphs
4. Scenario Analysis — simple table + worked loss example in product's currency
5. Recommendation — case for / case against / bottom line
6. Synthetic Replication — decomposition, DIY comparison

**Leverage product PDF sections:**
1. Product Summary — type, underlying, strike/KO, expiry, current pricing
2. What This Product Does — plain-language payoff explanation
3. Pricing Assessment — spread analysis, is it fairly priced?
4. Risk Analysis — distance to KO, leverage, time decay, gap risk
5. Scenario Matrix — P&L across price moves
6. Recommendation — suitable/expensive/avoid with reasoning

**Participation product PDF sections:**
1. Product Summary — underlying, fee structure, methodology
2. What You Own — explanation of exposure
3. Fee & Cost Analysis — total cost vs. alternatives
4. Risk Analysis — tracking error, issuer risk, liquidity
5. Recommendation — buy/neutral/pass vs. ETF alternatives

**Formatting (all products):**
- reportlab, A4, 20mm margins
- Title: dark blue (#1F4E79) Helvetica-Bold 16pt
- Section headers: dark blue Helvetica-Bold 12pt + thin rule. NOT banner bars.
- Body: 9.5pt Helvetica, ~13pt leading
- Tables: dark blue header, alternating light gray rows, thin borders. Used sparingly.
- Critical warnings: red bold (#C00000)
- Footer: data source attribution + disclaimer

---

## LOCAL EXECUTION

### Architecture
```
product.json  ──→  analyze.py  ──→  Excel (EN/DE) + PDF (EN/DE)
                       ↑
                   yfinance
```

The JSON config is the **universal interface**. It doesn't matter which bank issued the termsheet — all products are normalized into the same JSON format. Claude handles the bank-specific extraction when available. For local runs, the user fills in the JSON or uses the wizard.

### Requirements
```
pip install yfinance openpyxl reportlab
```

### Usage
```bash
python analyze.py --config product.json
python analyze.py --config product.json --lang EN
python analyze.py --wizard
python analyze.py --config product.json --output ./reports
```

### Config file examples

**BRC:**
```json
{
  "product_type": "BRC",
  "issuer": "Julius Baer",
  "issuer_rating": "A3 / A-",
  "coupon_pct": 17.09,
  "coupon_frequency": "quarterly",
  "barrier_pct": 50,
  "barrier_observation": "continuous",
  "callable": true,
  "callable_frequency": "quarterly",
  "denomination_currency": "CHF",
  "denomination_amount": 1000,
  "home_currency": null,
  "issue_date": "2026-03-03",
  "maturity_date": "2027-03-03",
  "valor": "151554555",
  "underlyings": [
    {"name": "Holcim", "ticker": "HOLN.SW", "initial_fixing": 69.90},
    {"name": "Swiss Re", "ticker": "SREN.SW", "initial_fixing": 131.20}
  ],
  "languages": ["EN", "DE"]
}
```

**KO Warrant:**
```json
{
  "product_type": "KO_Warrant_Call",
  "issuer": "UBS",
  "denomination_currency": "CHF",
  "denomination_amount": 1,
  "strike": 380.00,
  "ko_barrier": 350.00,
  "expiry": "2026-09-19",
  "ratio": 0.1,
  "exercise_style": "american",
  "current_premium": 5.20,
  "valor": "987654321",
  "underlyings": [{"name": "Nestlé", "ticker": "NESN.SW"}],
  "languages": ["EN"]
}
```

**Mini Future:**
```json
{
  "product_type": "Mini_Future_Long",
  "issuer": "Leonteq",
  "denomination_currency": "CHF",
  "denomination_amount": 1,
  "financing_level": 285.00,
  "stop_loss_level": 295.00,
  "ratio": 0.1,
  "funding_cost_pct": 3.5,
  "maturity_date": "open-end",
  "valor": "456789012",
  "underlyings": [{"name": "Novartis", "ticker": "NOVN.SW"}],
  "languages": ["EN", "DE"]
}
```

**Autocallable (EUR):**
```json
{
  "product_type": "Autocallable",
  "issuer": "Leonteq",
  "coupon_pct": 12.0,
  "coupon_conditions": "paid if all above coupon barrier at observation",
  "barrier_pct": 60,
  "barrier_observation": "european",
  "autocall_levels": [100, 100, 100, 100],
  "observation_dates": ["2026-06-03", "2026-09-03", "2026-12-03", "2027-03-03"],
  "denomination_currency": "EUR",
  "denomination_amount": 1000,
  "home_currency": "CHF",
  "issue_date": "2026-03-03",
  "maturity_date": "2027-03-03",
  "valor": "777888999",
  "underlyings": [
    {"name": "ASML", "ticker": "ASML.AS", "initial_fixing": 650.00},
    {"name": "SAP", "ticker": "SAP.DE", "initial_fixing": 245.00}
  ],
  "languages": ["EN", "DE"]
}
```

---

## QUALITY CHECKLIST

Before delivering, verify ALL items:

- [ ] Product type correctly identified
- [ ] Correct number of output files (separate per language)
- [ ] File names self-descriptive (issuer, key metric, type, underlyings, identifier, language)
- [ ] yfinance used as primary data source
- [ ] All Excel formulas recalculated, 0 errors
- [ ] German version: translated sheet names, headers, labels
- [ ] Product-specific risk checks done:
  - Barrier products: 52W low vs barrier, flagged if breached
  - KO products: distance to KO, flagged if < 10%
  - Warrants: time value, moneyness calculated
  - Mini futures: leverage calculated, funding cost stated
- [ ] Synthetic replication included and adapted to product type
- [ ] Recommendation clearly stated with supporting evidence
- [ ] PDF reads as coherent analyst note, not data dump
- [ ] Currency matches product denomination throughout
- [ ] Scenarios are product-type appropriate