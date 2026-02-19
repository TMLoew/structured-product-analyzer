# Structured Product Analyzer

A standalone Python tool for analyzing Swiss-style structured products. Generates professional Excel models and PDF reports in English and/or German.

## Supported Product Types

**Yield Enhancement** — BRC (Barrier Reverse Convertible), Autocallable, Bonus Certificate, Discount Certificate

**Leverage** — Warrant, KO Warrant, Mini Future

## Features

- **Live market data** via yfinance (spot prices, 52-week ranges, beta, P/E)
- **Scenario analysis** with probability-weighted expected returns
- **Risk flagging** — automatic warnings for thin barrier cushions, high beta underlyings, near 52-week lows
- **Dual-currency display** — optional conversion to a home currency (e.g. EUR product shown in CHF)
- **Bilingual output** — English and German, generated as separate files
- **Excel workbook** with Cover, Underlying Data, and Scenario Analysis sheets
- **PDF report** — single-page A4 summary with color-coded recommendation

## Requirements
```
Python 3.8+
pip install yfinance openpyxl reportlab
```

## Quick Start

### Using a config file
```bash
python analyze.py --config examples/sample_brc.json
```

### Interactive wizard
```bash
python analyze.py --wizard
```

### CLI options

| Flag | Description | Default |
|------|-------------|---------|
| `--config` | Path to product JSON config | — |
| `--wizard` | Launch interactive config builder | — |
| `--lang` | Override language (`EN`, `DE`) | from config |
| `--output` | Output directory | `./output` |

## Config Reference

### Yield Enhancement (BRC / Autocallable)
```json
{
  "product_type": "BRC",
  "issuer": "Bank Name",
  "issuer_rating": "A2/A",
  "valor": "123456789",
  "isin": "CH1234567890",
  "issue_date": "2026-03-01",
  "maturity_date": "2027-03-01",
  "denomination_currency": "EUR",
  "denomination_amount": 1000,
  "home_currency": "CHF",
  "coupon_pct": 12.5,
  "barrier_pct": 55,
  "barrier_observation": "continuous",
  "callable": true,
  "callable_frequency": "quarterly",
  "settlement": "physical",
  "languages": ["EN", "DE"],
  "underlyings": [
    {"ticker": "NESN.SW", "name": "Nestle", "initial_fixing": 85.00},
    {"ticker": "NOVN.SW", "name": "Novartis", "initial_fixing": 92.50}
  ]
}
```

### Leverage (KO Warrant)
```json
{
  "product_type": "KO_Warrant_Call",
  "issuer": "Bank Name",
  "valor": "987654321",
  "denomination_currency": "CHF",
  "denomination_amount": 100,
  "strike": 85.00,
  "ko_barrier": 78.00,
  "expiry": "2026-09-30",
  "ratio": 0.1,
  "current_premium": 2.50,
  "languages": ["EN"],
  "underlyings": [
    {"ticker": "NESN.SW", "name": "Nestle"}
  ]
}
```

### Key fields

| Field | Type | Description |
|-------|------|-------------|
| `product_type` | string | One of: `BRC`, `Autocallable`, `Bonus_Cert`, `Discount_Cert`, `Warrant_Call`, `Warrant_Put`, `KO_Warrant_Call`, `KO_Warrant_Put`, `Mini_Long`, `Mini_Short` |
| `denomination_currency` | string | ISO currency code of the product (e.g. `CHF`, `EUR`, `USD`) |
| `home_currency` | string or null | If set, adds converted amounts in this currency throughout the report. Set to `null` to disable. |
| `coupon_pct` | number | Annual coupon in percent (e.g. `12.5` = 12.5% p.a.) |
| `barrier_pct` | number | Barrier level in percent of initial (e.g. `55` = 55%) |
| `barrier_observation` | string | `continuous`, `daily`, or `european` |
| `initial_fixing` | number | Per-underlying initial fixing price. If omitted, current price is used. |
| `languages` | array | `["EN"]`, `["DE"]`, or `["EN", "DE"]` |

### Optional fields for pre-computed analysis

You can include probability estimates and a recommendation directly in the config for the PDF report:
```json
{
  "probabilities": {
    "best":  {"no_breach": 0.75, "breach_recovery": 0.10, "loss": 0.15, "loss_severity": 0.25, "early_call": 0.35},
    "base":  {"no_breach": 0.65, "breach_recovery": 0.12, "loss": 0.23, "loss_severity": 0.35, "early_call": 0.25},
    "worst": {"no_breach": 0.50, "breach_recovery": 0.10, "loss": 0.40, "loss_severity": 0.55, "early_call": 0.15}
  },
  "recommendation": "BUY",
  "recommendation_de": "KAUFEN",
  "recommendation_reason": "Strong barrier cushion, attractive yield-to-risk.",
  "recommendation_reason_de": "Starker Barrierenpuffer, attraktives Rendite-Risiko-Verhältnis."
}
```

## Output

For each language, the tool generates:

- **Excel** — Multi-sheet workbook with cover data, underlying analysis, and scenario table
- **PDF** — Single-page A4 summary with product details, key metrics, scenario outcomes, and recommendation

File naming follows the pattern:
```
{Issuer}_{CouponPct}_{ProductType}_{Underlying1}_{Underlying2}_{Valor}_{LANG}.xlsx
{Issuer}_{CouponPct}_{ProductType}_{Underlying1}_{Underlying2}_{Valor}_{LANG}.pdf
```

## Dual-Currency Display

When `home_currency` is set and differs from `denomination_currency`, the tool fetches the live FX rate via yfinance and displays all monetary amounts in both currencies:

- Cover sheet: `EUR 1,000.00 (CHF 945.20)`
- Scenario P&L columns: separate columns for each currency
- PDF scenario table: `+5.0% (EUR +50.00) / CHF +47.25`

If the FX fetch fails, a warning is printed and the report continues with denomination currency only.

## License

MIT