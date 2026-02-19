#!/usr/bin/env python3
"""
Structured Product Analysis — Standalone Local Script
=====================================================
Analyzes BRCs, Autocallables, Warrants, KO Warrants, Mini Futures, etc.
Generates Excel models + PDF reports in EN and/or DE.

Requirements:  pip install yfinance openpyxl reportlab
Usage:         python analyze.py --config product.json
               python analyze.py --wizard
"""

import argparse, json, os, sys
from datetime import datetime, timedelta
from pathlib import Path
from abc import ABC, abstractmethod

try:
    import yfinance as yf
except ImportError:
    sys.exit("ERROR: pip install yfinance")
try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    sys.exit("ERROR: pip install openpyxl")
try:
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.units import mm
    from reportlab.lib.colors import HexColor, black, white
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.platypus import (
        SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle,
        HRFlowable, PageBreak, KeepTogether
    )
    from reportlab.lib.enums import TA_LEFT, TA_CENTER, TA_RIGHT
except ImportError:
    sys.exit("ERROR: pip install reportlab")


# ═══════════════════════════════════════════════════════════════
# CONSTANTS
# ═══════════════════════════════════════════════════════════════

DARK_BLUE = "#1F4E79"
LIGHT_GRAY = "#F2F2F2"
RED_CRITICAL = "#C00000"

# Excel styles (reused everywhere)
HDR_FILL = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
HDR_FONT = Font(name="Arial", bold=True, color="FFFFFF", size=10)
BLUE_FONT = Font(name="Arial", color="0000FF", size=10)
BLACK_FONT = Font(name="Arial", color="000000", size=10)
GREEN_FONT = Font(name="Arial", color="008000", size=10)
RED_FONT = Font(name="Arial", bold=True, color="C00000", size=10)
BOLD_FONT = Font(name="Arial", bold=True, size=10)
YELLOW_FILL = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
GRAY_FILL = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
THIN_BORDER = Border(
    left=Side(style="thin"), right=Side(style="thin"),
    top=Side(style="thin"), bottom=Side(style="thin"),
)

# Translations
T = {
    "EN": {
        "cover": "Cover", "dashboard": "Dashboard", "drivers": "Drivers",
        "inputs": "Inputs", "scenario_analysis": "Scenario Analysis",
        "payoff_schedule": "Payoff Schedule", "synth_replication": "Synthetic Replication",
        "scenario_matrix": "Scenario Matrix", "cost_analysis": "Cost Analysis",
        "product_structure": "Product Structure",
        "what_buying": "What You're Actually Buying",
        "risk_assessment": "Risk Assessment",
        "recommendation": "Recommendation",
        "synthetic_replication": "Synthetic Replication",
        "case_for": "The case for", "case_against": "The case against",
        "bottom_line": "Bottom line",
        "analysis": "Analysis", "model": "Model",
        "current_price": "Current Price", "initial_fixing": "Initial Fixing",
        "barrier_level": "Barrier Level", "distance_to_barrier": "Distance to Barrier",
        "52w_low": "52W Low", "52w_high": "52W High", "beta": "Beta",
        "critical": "CRITICAL", "warning": "WARNING",
        "scenario": "Scenario", "outcome": "Outcome", "net_return": "Net Return",
        "disclaimer": "For informational purposes only. Not investment advice.",
        "data_source": "Market data: yfinance",
        "no_breach": "No breach — hold to maturity",
        "early_call": "Early call / autocall",
        "breach_moderate": "Barrier breach, moderate loss",
        "breach_severe": "Barrier breach, severe loss",
        "near_total": "Near-total loss",
        "strong_up": "Strong favorable (+20%)", "moderate_up": "Moderate favorable (+10%)",
        "flat": "Flat (time decay / funding)", "moderate_down": "Moderate adverse (-10%)",
        "ko_hit": "Knock-out / stop-loss hit", "expiry_otm": "Expiry out-of-money",
        "what_product_does": "What This Product Does",
        "pricing_assessment": "Pricing Assessment",
        "risk_analysis": "Risk Analysis",
    },
    "DE": {
        "cover": "Deckblatt", "dashboard": "Dashboard", "drivers": "Treiber",
        "inputs": "Eingaben", "scenario_analysis": "Szenarioanalyse",
        "payoff_schedule": "Auszahlungsplan", "synth_replication": "Synthetische Replikation",
        "scenario_matrix": "Szenariomatrix", "cost_analysis": "Kostenanalyse",
        "product_structure": "Produktstruktur",
        "what_buying": "Was Sie tatsächlich kaufen",
        "risk_assessment": "Risikobewertung",
        "recommendation": "Empfehlung",
        "synthetic_replication": "Synthetische Replikation",
        "case_for": "Die Argumente dafür", "case_against": "Die Argumente dagegen",
        "bottom_line": "Fazit",
        "analysis": "Analyse", "model": "Modell",
        "current_price": "Aktueller Kurs", "initial_fixing": "Initial Fixing",
        "barrier_level": "Barriere", "distance_to_barrier": "Abstand zur Barriere",
        "52w_low": "52W Tief", "52w_high": "52W Hoch", "beta": "Beta",
        "critical": "KRITISCH", "warning": "WARNUNG",
        "scenario": "Szenario", "outcome": "Ergebnis", "net_return": "Nettorendite",
        "disclaimer": "Nur zu Informationszwecken. Keine Anlageberatung.",
        "data_source": "Marktdaten: yfinance",
        "no_breach": "Kein Barrierenbruch", "early_call": "Vorzeitige Kündigung",
        "breach_moderate": "Barrierenbruch, moderater Verlust",
        "breach_severe": "Barrierenbruch, schwerer Verlust",
        "near_total": "Nahezu Totalverlust",
        "strong_up": "Stark positiv (+20%)", "moderate_up": "Moderat positiv (+10%)",
        "flat": "Seitwärts (Zeitwertverlust)", "moderate_down": "Moderat negativ (-10%)",
        "ko_hit": "Knock-Out / Stop-Loss", "expiry_otm": "Verfall aus dem Geld",
        "what_product_does": "Was dieses Produkt macht",
        "pricing_assessment": "Preisbewertung",
        "risk_analysis": "Risikoanalyse",
    },
}


# ═══════════════════════════════════════════════════════════════
# DATA FETCHING (shared across all product types)
# ═══════════════════════════════════════════════════════════════

def fetch_market_data(underlyings, config):
    """Fetch yfinance data for each underlying. Product-agnostic."""
    results = []
    for u in underlyings:
        ticker = u["ticker"]
        name = u["name"]
        print(f"  Fetching {name} ({ticker})...")
        try:
            stock = yf.Ticker(ticker)
            info = stock.info
            current = info.get("currentPrice") or info.get("regularMarketPrice") or info.get("previousClose")
            results.append({
                "name": name, "ticker": ticker,
                "initial_fixing": u.get("initial_fixing"),
                "current_price": current or u.get("initial_fixing", 0),
                "low52": info.get("fiftyTwoWeekLow"),
                "high52": info.get("fiftyTwoWeekHigh"),
                "beta": info.get("beta"),
                "pe": info.get("trailingPE"),
                "avg_volume": info.get("averageVolume"),
                "dividend_yield": info.get("dividendYield"),
                "currency": info.get("currency", "N/A"),
                "sector": info.get("sector", "N/A"),
                "industry": info.get("industry", "N/A"),
            })
        except Exception as e:
            print(f"    ERROR: {e}")
            results.append({
                "name": name, "ticker": ticker,
                "initial_fixing": u.get("initial_fixing"),
                "current_price": u.get("initial_fixing", 0),
                "low52": None, "high52": None, "beta": None, "pe": None,
                "avg_volume": None, "dividend_yield": None,
                "currency": "N/A", "sector": "N/A", "industry": "N/A",
            })
    return results


# ═══════════════════════════════════════════════════════════════
# PRODUCT ANALYZERS — one class per category
# ═══════════════════════════════════════════════════════════════

class ProductAnalyzer(ABC):
    """Base class for all product type analyzers."""

    def __init__(self, config, market_data):
        self.config = config
        self.data = market_data
        self.ccy = config["denomination_currency"]
        self.denom = config["denomination_amount"]
        self.home_ccy = config.get("_home_currency")
        self.fx_rate = config.get("_fx_rate")
        self.flags = []  # list of (underlying_name, flag_text)

    def fmt_dual(self, amount):
        """Format amount in denomination currency, with home currency conversion if set."""
        s = f"{self.ccy} {amount:,.2f}"
        if self.home_ccy and self.fx_rate:
            converted = amount * self.fx_rate
            s += f" ({self.home_ccy} {converted:,.2f})"
        return s

    @abstractmethod
    def compute_derived_metrics(self):
        """Add product-specific derived metrics to self.data entries."""
        pass

    @abstractmethod
    def compute_scenarios(self):
        """Return list of scenario dicts."""
        pass

    @abstractmethod
    def get_decomposition_text(self, lang):
        """Return prose explaining what the product actually is."""
        pass

    @abstractmethod
    def get_recommendation(self):
        """Return (verdict, explanation) tuple."""
        pass

    def get_key_metric_for_filename(self):
        """Return the identifying metric string for filenames."""
        if "coupon_pct" in self.config:
            return f"{self.config['coupon_pct']}pct"
        elif "strike" in self.config:
            return f"Strike{self.config['strike']:.0f}"
        elif "financing_level" in self.config:
            return f"FL{self.config['financing_level']:.0f}"
        elif "cap_level" in self.config:
            return f"Cap{self.config['cap_level']:.0f}"
        return "NA"

    def build_filename(self, doc_type, lang, ext):
        key_metric = self.get_key_metric_for_filename()
        pt = self.config["product_type"].replace(" ", "_")
        underlyings = "_".join(u["ticker"].split(".")[0] for u in self.data)
        identifier = self.config.get("valor", self.config.get("isin", "unknown"))
        id_prefix = "Valor" if self.config.get("valor") else "ISIN"
        issuer = self.config["issuer"].replace(" ", "_")
        return f"{issuer}_{key_metric}_{pt}_{underlyings}_{id_prefix}{identifier}_{doc_type}_{lang}.{ext}"


class YieldEnhancementAnalyzer(ProductAnalyzer):
    """BRC, Autocallable, Discount Cert, Bonus Cert, Reverse Convertible."""

    def compute_derived_metrics(self):
        barrier_pct = self.config.get("barrier_pct", 100) / 100.0
        for u in self.data:
            initial = u.get("initial_fixing")
            current = u["current_price"]
            if initial:
                u["barrier_level"] = initial * barrier_pct
                u["distance_to_barrier_pct"] = ((current - u["barrier_level"]) / current * 100) if current else None
                u["current_vs_initial_pct"] = ((current - initial) / initial * 100)
                if u["low52"] and u["low52"] < u["barrier_level"]:
                    self.flags.append((u["name"], f"CRITICAL: 52W low ({u['low52']:.2f}) has breached barrier ({u['barrier_level']:.2f})"))
                if u["distance_to_barrier_pct"] and u["distance_to_barrier_pct"] < 20:
                    self.flags.append((u["name"], f"WARNING: Only {u['distance_to_barrier_pct']:.1f}% cushion to barrier"))
            else:
                u["barrier_level"] = None
                u["distance_to_barrier_pct"] = None
                u["current_vs_initial_pct"] = None
            if u["beta"] and u["beta"] > 1.5:
                self.flags.append((u["name"], f"WARNING: High beta ({u['beta']:.2f})"))

    def compute_scenarios(self):
        coupon_pct = self.config.get("coupon_pct", 0) / 100.0
        coupon_amt = self.denom * coupon_pct
        scenarios = [
            {"name": "no_breach", "capital_pct": 100, "coupon_pct": coupon_pct*100,
             "net_return_pct": coupon_pct*100, "net_pnl": coupon_amt},
        ]
        if self.config.get("callable"):
            freq = {"quarterly": 0.25, "semi-annual": 0.5, "annual": 1.0}.get(
                self.config.get("callable_frequency", "quarterly"), 0.25)
            partial = coupon_pct * freq
            scenarios.append({
                "name": "early_call", "capital_pct": 100, "coupon_pct": partial*100,
                "net_return_pct": partial*100, "net_pnl": self.denom * partial,
            })
        for final_pct, name in [(75, "breach_moderate"), (45, "breach_severe"), (10, "near_total")]:
            cap_ret = self.denom * final_pct / 100
            net = coupon_amt - (self.denom - cap_ret)
            scenarios.append({
                "name": name, "capital_pct": final_pct, "coupon_pct": coupon_pct*100,
                "net_return_pct": net / self.denom * 100, "net_pnl": net,
            })
        return scenarios

    def get_decomposition_text(self, lang):
        n = len(self.data)
        pt = self.config["product_type"].upper()
        wof = f"worst-of {n} names" if n > 1 else self.data[0]["name"]
        barrier = self.config.get("barrier_pct", "N/A")
        obs = self.config.get("barrier_observation", "N/A")

        if pt in ("BRC", "MULTI-BRC", "REVERSE_CONVERTIBLE"):
            txt = (
                f"This product decomposes into: (1) a long position in a tenor-matched bond/deposit "
                f"yielding the risk-free rate; (2) a short down-and-in put on {wof} with a "
                f"{barrier}% barrier under {obs} observation — this generates the bulk of the coupon"
            )
            if self.config.get("callable"):
                txt += f"; (3) a short call sold {self.config.get('callable_frequency', 'periodically')} giving the issuer the right to call."
            else:
                txt += "."
        elif pt == "AUTOCALLABLE":
            txt = (
                f"This autocallable decomposes into: (1) a long zero-coupon bond; "
                f"(2) a short knock-in put on {wof} at {barrier}%; "
                f"(3) long digital options at each autocall observation level."
            )
        elif pt == "DISCOUNT_CERT":
            txt = f"This discount certificate = long {self.data[0]['name']} + short call at cap level."
        elif pt == "BONUS_CERT":
            txt = f"This bonus certificate = long {self.data[0]['name']} + long down-and-out put at {barrier}% barrier."
        else:
            txt = "Decomposition not available for this product type."
        return txt

    def get_recommendation(self):
        critical = sum(1 for _, f in self.flags if "CRITICAL" in f)
        min_dist = min((u.get("distance_to_barrier_pct") or 100) for u in self.data)
        coupon = self.config.get("coupon_pct", 0)
        if critical > 0:
            return ("Pass", f"Critical risk flags present. The {coupon}% coupon does not compensate for the elevated risk.")
        elif min_dist < 25:
            return ("Cautious", f"The {coupon}% coupon is attractive but barrier cushion is thin. High risk tolerance required.")
        else:
            return ("Buy", f"Adequate cushion across all underlyings. The {coupon}% coupon offers compelling yield for the risk taken.")


class LeverageAnalyzer(ProductAnalyzer):
    """Warrants, KO Warrants, Mini Futures."""

    def compute_derived_metrics(self):
        pt = self.config["product_type"].upper()
        u = self.data[0]  # leverage products typically single underlying
        current = u["current_price"]

        if "WARRANT" in pt and "KO" not in pt:
            # Standard warrant
            strike = self.config["strike"]
            ratio = self.config.get("ratio", 1)
            premium = self.config.get("current_premium", 0)
            if "CALL" in pt:
                intrinsic = max(0, (current - strike) * ratio)
            else:
                intrinsic = max(0, (strike - current) * ratio)
            u["intrinsic_value"] = intrinsic
            u["time_value"] = premium - intrinsic
            u["moneyness"] = current / strike if "CALL" in pt else strike / current
            if u["time_value"] < 0:
                self.flags.append((u["name"], "WARNING: Negative time value — check pricing"))

        elif "KO" in pt:
            ko = self.config["ko_barrier"]
            if "CALL" in pt or "LONG" in pt:
                dist = (current - ko) / current * 100
            else:
                dist = (ko - current) / current * 100
            u["distance_to_ko_pct"] = dist
            if dist < 5:
                self.flags.append((u["name"], f"CRITICAL: Only {dist:.1f}% to knock-out"))
            elif dist < 10:
                self.flags.append((u["name"], f"WARNING: {dist:.1f}% to knock-out"))

        elif "MINI" in pt:
            fl = self.config["financing_level"]
            sl = self.config["stop_loss_level"]
            if "LONG" in pt:
                leverage = current / (current - fl) if current != fl else 999
                dist_sl = (current - sl) / current * 100
            else:
                leverage = current / (fl - current) if fl != current else 999
                dist_sl = (sl - current) / current * 100
            u["leverage"] = leverage
            u["distance_to_sl_pct"] = dist_sl
            u["funding_cost_pct"] = self.config.get("funding_cost_pct", 0)
            if dist_sl < 5:
                self.flags.append((u["name"], f"CRITICAL: Only {dist_sl:.1f}% to stop-loss"))
            elif dist_sl < 10:
                self.flags.append((u["name"], f"WARNING: {dist_sl:.1f}% to stop-loss"))

    def compute_scenarios(self):
        pt = self.config["product_type"].upper()
        u = self.data[0]
        current = u["current_price"]
        ratio = self.config.get("ratio", 1)
        premium = self.config.get("current_premium", 0)
        scenarios = []

        if "MINI" in pt:
            fl = self.config["financing_level"]
            is_long = "LONG" in pt
            for move_pct, name in [(20, "strong_up"), (10, "moderate_up"), (0, "flat"), (-10, "moderate_down")]:
                new_price = current * (1 + move_pct / 100)
                if is_long:
                    value = (new_price - fl) * ratio
                    entry_value = (current - fl) * ratio
                else:
                    value = (fl - new_price) * ratio
                    entry_value = (fl - current) * ratio
                pnl = value - entry_value
                ret = (pnl / entry_value * 100) if entry_value else 0
                scenarios.append({"name": name, "price_move": f"{move_pct:+d}%",
                                  "product_value": value, "pnl": pnl, "return_pct": ret})
            # Stop-loss hit
            scenarios.append({"name": "ko_hit", "price_move": "SL hit",
                              "product_value": 0, "pnl": -(current - fl) * ratio if is_long else -(fl - current) * ratio,
                              "return_pct": -100})

        elif "WARRANT" in pt or "KO" in pt:
            strike = self.config["strike"]
            is_call = "CALL" in pt
            for move_pct, name in [(20, "strong_up"), (10, "moderate_up"), (0, "flat"), (-10, "moderate_down")]:
                new_price = current * (1 + move_pct / 100)
                if is_call:
                    intrinsic = max(0, (new_price - strike) * ratio)
                else:
                    intrinsic = max(0, (strike - new_price) * ratio)
                # Simplified: assume time value halves for rough estimate
                est_value = intrinsic + u.get("time_value", 0) * 0.7
                pnl = est_value - premium
                ret = (pnl / premium * 100) if premium else 0
                scenarios.append({"name": name, "price_move": f"{move_pct:+d}%",
                                  "product_value": est_value, "pnl": pnl, "return_pct": ret})

            if "KO" in pt:
                scenarios.append({"name": "ko_hit", "price_move": "KO hit",
                                  "product_value": 0, "pnl": -premium, "return_pct": -100})

            scenarios.append({"name": "expiry_otm", "price_move": "OTM at expiry",
                              "product_value": 0, "pnl": -premium, "return_pct": -100})

        return scenarios

    def get_decomposition_text(self, lang):
        pt = self.config["product_type"].upper()
        u = self.data[0]
        if "MINI" in pt:
            direction = "long" if "LONG" in pt else "short"
            return (
                f"A mini future {direction} on {u['name']} is economically equivalent to a leveraged "
                f"{direction} position funded by a {self.config['issuer']} loan at the financing level "
                f"({self.ccy} {self.config['financing_level']:.2f}), with an automatic stop-loss at "
                f"{self.ccy} {self.config['stop_loss_level']:.2f}. The issuer charges "
                f"{self.config.get('funding_cost_pct', 'N/A')}% p.a. funding cost."
            )
        elif "KO" in pt:
            direction = "call" if "CALL" in pt else "put"
            return (
                f"A knock-out {direction} warrant is a standard {direction} option (strike "
                f"{self.ccy} {self.config['strike']:.2f}) that expires worthless if the underlying "
                f"touches the knock-out barrier at {self.ccy} {self.config['ko_barrier']:.2f}. "
                f"The KO feature makes it cheaper than a standard warrant but adds total-loss risk from gap events."
            )
        else:
            direction = "call" if "CALL" in pt else "put"
            return (
                f"A standard {direction} warrant is simply a packaged {direction} option on {u['name']} "
                f"with strike {self.ccy} {self.config['strike']:.2f}, ratio {self.config.get('ratio', 1)}, "
                f"expiry {self.config.get('expiry', 'N/A')}. The issuer adds a spread to exchange-traded option pricing."
            )

    def get_recommendation(self):
        critical = sum(1 for _, f in self.flags if "CRITICAL" in f)
        if critical > 0:
            return ("Avoid", "Distance to knock-out/stop-loss is critically low. Risk of total loss is elevated.")
        u = self.data[0]
        if u.get("time_value") and u["time_value"] < 0:
            return ("Avoid", "Pricing anomaly detected (negative time value). Check terms.")
        if u.get("distance_to_ko_pct") and u["distance_to_ko_pct"] < 15:
            return ("Expensive", "Tight distance to KO relative to the underlying's volatility.")
        return ("Suitable", "Pricing appears reasonable for the exposure and leverage provided.")


# ═══════════════════════════════════════════════════════════════
# EXCEL & PDF GENERATION (simplified shared framework)
# ═══════════════════════════════════════════════════════════════

def style_header_row(ws, row, cols):
    for c in range(1, cols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = HDR_FILL
        cell.font = HDR_FONT
        cell.alignment = Alignment(horizontal="center")
        cell.border = THIN_BORDER

def auto_width(ws):
    for col in ws.columns:
        max_len = max((len(str(c.value or "")) for c in col), default=0)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(max_len + 4, 40)


def generate_excel(analyzer, lang, output_dir):
    """Generate Excel model for any product type."""
    t = T[lang]
    c = analyzer.config
    ccy = analyzer.ccy
    ccy_fmt = f'#,##0.00 "{ccy}"'
    wb = openpyxl.Workbook()

    # ── Cover ──
    ws = wb.active
    ws.title = t["cover"]
    ws["A1"] = f"{c['issuer']} — {c['product_type']} Analysis"
    ws["A1"].font = Font(name="Arial", bold=True, size=14, color="1F4E79")
    row = 3
    for label, value in [
        ("Product Type", c["product_type"]),
        ("Issuer", c["issuer"]),
        ("Currency", ccy),
        ("Denomination", analyzer.fmt_dual(analyzer.denom)),
        ("Issue Date", c.get("issue_date", "N/A")),
        ("Maturity", c.get("maturity_date", "N/A")),
        ("Identifier", f"{c.get('isin', c.get('valor', 'N/A'))}"),
    ]:
        ws.cell(row=row, column=1, value=label)
        ws.cell(row=row, column=2, value=str(value)).font = BLUE_FONT
        row += 1
    if analyzer.home_ccy and analyzer.fx_rate:
        ws.cell(row=row, column=1, value="FX Rate")
        ws.cell(row=row, column=2, value=f"{ccy}/{analyzer.home_ccy} = {analyzer.fx_rate:.4f}").font = BLUE_FONT
        row += 1

    # Product-specific fields on cover
    if "coupon_pct" in c:
        ws.cell(row=row, column=1, value="Coupon")
        ws.cell(row=row, column=2, value=f"{c['coupon_pct']}% p.a.").font = BLUE_FONT
        row += 1
    if "barrier_pct" in c:
        ws.cell(row=row, column=1, value="Barrier")
        ws.cell(row=row, column=2, value=f"{c['barrier_pct']}% ({c.get('barrier_observation', 'N/A')})").font = BLUE_FONT
        row += 1
    if "strike" in c:
        ws.cell(row=row, column=1, value="Strike")
        ws.cell(row=row, column=2, value=f"{ccy} {c['strike']:.2f}").font = BLUE_FONT
        row += 1
    if "ko_barrier" in c:
        ws.cell(row=row, column=1, value="Knock-Out")
        ws.cell(row=row, column=2, value=f"{ccy} {c['ko_barrier']:.2f}").font = BLUE_FONT
        row += 1
    if "financing_level" in c:
        ws.cell(row=row, column=1, value="Financing Level")
        ws.cell(row=row, column=2, value=f"{ccy} {c['financing_level']:.2f}").font = BLUE_FONT
        row += 1

    row += 1
    ws.cell(row=row, column=1, value="Underlyings").font = BOLD_FONT
    for u in analyzer.data:
        row += 1
        ws.cell(row=row, column=1, value=u["name"])
        ws.cell(row=row, column=2, value=u["ticker"]).font = BLUE_FONT
    row += 2
    ws.cell(row=row, column=1, value=f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}")
    auto_width(ws)

    # ── Inputs ──
    ws_inp = wb.create_sheet(t["inputs"])
    ws_inp["A1"] = "Market Data"
    ws_inp["A1"].font = Font(name="Arial", bold=True, size=12, color="1F4E79")
    headers = ["Name", "Ticker", t["current_price"], t["52w_low"], t["52w_high"], t["beta"], "Sector", "Flags"]
    for ci, h in enumerate(headers, 1):
        ws_inp.cell(row=3, column=ci, value=h)
    style_header_row(ws_inp, 3, len(headers))

    for i, u in enumerate(analyzer.data):
        r = 4 + i
        ws_inp.cell(row=r, column=1, value=u["name"])
        ws_inp.cell(row=r, column=2, value=u["ticker"])
        ws_inp.cell(row=r, column=3, value=u["current_price"]).number_format = "#,##0.00"
        ws_inp.cell(row=r, column=4, value=u.get("low52")).number_format = "#,##0.00"
        ws_inp.cell(row=r, column=5, value=u.get("high52")).number_format = "#,##0.00"
        ws_inp.cell(row=r, column=6, value=u.get("beta"))
        ws_inp.cell(row=r, column=7, value=u.get("sector", "N/A"))
        flags = [f for name, f in analyzer.flags if name == u["name"]]
        flag_cell = ws_inp.cell(row=r, column=8, value="; ".join(flags) if flags else "OK")
        if any("CRITICAL" in f for f in flags):
            flag_cell.font = RED_FONT
        for ci in range(1, len(headers) + 1):
            ws_inp.cell(row=r, column=ci).border = THIN_BORDER
    auto_width(ws_inp)

    # ── Scenarios ──
    scenarios = analyzer.compute_scenarios()
    ws_sc = wb.create_sheet(t["scenario_analysis"])
    ws_sc["A1"] = t["scenario_analysis"]
    ws_sc["A1"].font = Font(name="Arial", bold=True, size=12, color="1F4E79")

    if "capital_pct" in scenarios[0]:
        # Yield enhancement format
        sc_headers = [t["scenario"], "Capital %", "Coupon %", t["net_return"], f"P&L ({ccy})"]
        if analyzer.home_ccy and analyzer.fx_rate:
            sc_headers.append(f"P&L ({analyzer.home_ccy})")
        for ci, h in enumerate(sc_headers, 1):
            ws_sc.cell(row=3, column=ci, value=h)
        style_header_row(ws_sc, 3, len(sc_headers))
        for i, sc in enumerate(scenarios):
            r = 4 + i
            ws_sc.cell(row=r, column=1, value=t.get(sc["name"], sc["name"]))
            ws_sc.cell(row=r, column=2, value=sc["capital_pct"]/100).number_format = "0.0%"
            ws_sc.cell(row=r, column=3, value=sc["coupon_pct"]/100).number_format = "0.0%"
            net_c = ws_sc.cell(row=r, column=4, value=sc["net_return_pct"]/100)
            net_c.number_format = "0.0%"
            if sc["net_return_pct"] < 0: net_c.font = RED_FONT
            pnl_c = ws_sc.cell(row=r, column=5, value=sc["net_pnl"])
            pnl_c.number_format = ccy_fmt
            if sc["net_pnl"] < 0: pnl_c.font = RED_FONT
            if analyzer.home_ccy and analyzer.fx_rate:
                home_pnl = sc["net_pnl"] * analyzer.fx_rate
                home_c = ws_sc.cell(row=r, column=6, value=home_pnl)
                home_c.number_format = f'#,##0.00 "{analyzer.home_ccy}"'
                if home_pnl < 0: home_c.font = RED_FONT
            for ci in range(1, len(sc_headers) + 1):
                ws_sc.cell(row=r, column=ci).border = THIN_BORDER
    else:
        # Leverage format
        sc_headers = [t["scenario"], "Price Move", f"Value ({ccy})", f"P&L ({ccy})", "Return"]
        if analyzer.home_ccy and analyzer.fx_rate:
            sc_headers.append(f"P&L ({analyzer.home_ccy})")
        for ci, h in enumerate(sc_headers, 1):
            ws_sc.cell(row=3, column=ci, value=h)
        style_header_row(ws_sc, 3, len(sc_headers))
        for i, sc in enumerate(scenarios):
            r = 4 + i
            ws_sc.cell(row=r, column=1, value=t.get(sc["name"], sc["name"]))
            ws_sc.cell(row=r, column=2, value=sc.get("price_move", ""))
            ws_sc.cell(row=r, column=3, value=sc.get("product_value", 0)).number_format = "#,##0.00"
            pnl_c = ws_sc.cell(row=r, column=4, value=sc.get("pnl", 0))
            pnl_c.number_format = ccy_fmt
            if sc.get("pnl", 0) < 0: pnl_c.font = RED_FONT
            ret_c = ws_sc.cell(row=r, column=5, value=sc.get("return_pct", 0)/100)
            ret_c.number_format = "0.0%"
            if sc.get("return_pct", 0) < 0: ret_c.font = RED_FONT
            if analyzer.home_ccy and analyzer.fx_rate:
                home_pnl = sc.get("pnl", 0) * analyzer.fx_rate
                home_c = ws_sc.cell(row=r, column=6, value=home_pnl)
                home_c.number_format = f'#,##0.00 "{analyzer.home_ccy}"'
                if home_pnl < 0: home_c.font = RED_FONT
            for ci in range(1, len(sc_headers) + 1):
                ws_sc.cell(row=r, column=ci).border = THIN_BORDER

    auto_width(ws_sc)

    # ── Drivers ──
    ws_drv = wb.create_sheet(t["drivers"])
    ws_drv["A1"] = t["drivers"]
    ws_drv["A1"].font = Font(name="Arial", bold=True, size=12, color="1F4E79")
    ws_drv["A3"] = "Scenario Toggle"
    ws_drv["C5"] = 2
    ws_drv["C5"].fill = YELLOW_FILL
    ws_drv["C5"].font = Font(name="Arial", bold=True, size=14)
    ws_drv["A5"] = "Active Scenario →"
    ws_drv["B5"] = "1=Best, 2=Base, 3=Worst"
    auto_width(ws_drv)

    # ── Save ──
    doc_type = t["model"]
    filename = analyzer.build_filename(doc_type, lang, "xlsx")
    filepath = os.path.join(output_dir, filename)
    wb.save(filepath)
    print(f"  ✓ Excel: {filename}")
    return filepath


def generate_pdf(analyzer, lang, output_dir):
    """Generate narrative PDF report for any product type."""
    t = T[lang]
    c = analyzer.config
    ccy = analyzer.ccy
    denom = analyzer.denom

    doc_type = t["analysis"]
    filename = analyzer.build_filename(doc_type, lang, "pdf")
    filepath = os.path.join(output_dir, filename)

    doc = SimpleDocTemplate(filepath, pagesize=A4,
        leftMargin=20*mm, rightMargin=20*mm, topMargin=20*mm, bottomMargin=20*mm)

    styles = getSampleStyleSheet()
    title_s = ParagraphStyle("T", fontName="Helvetica-Bold", fontSize=16, textColor=HexColor(DARK_BLUE), spaceAfter=4)
    sub_s = ParagraphStyle("Sub", fontName="Helvetica", fontSize=10, textColor=HexColor("#666666"), spaceAfter=12)
    sec_s = ParagraphStyle("Sec", fontName="Helvetica-Bold", fontSize=12, textColor=HexColor(DARK_BLUE), spaceBefore=16, spaceAfter=6)
    body_s = ParagraphStyle("Body", fontName="Helvetica", fontSize=9.5, leading=13, spaceAfter=8)
    red_s = ParagraphStyle("Red", parent=body_s, fontName="Helvetica-Bold", textColor=HexColor(RED_CRITICAL))
    small_s = ParagraphStyle("Sm", fontName="Helvetica", fontSize=7.5, textColor=HexColor("#888888"), spaceAfter=4)

    story = []

    # Title
    key_metric = analyzer.get_key_metric_for_filename()
    underlying_names = ", ".join(u["name"] for u in analyzer.data)
    story.append(Paragraph(f"{c['issuer']} — {c['product_type']} ({key_metric})", title_s))
    story.append(Paragraph(f"{underlying_names} | {ccy} {denom:,.0f} | {c.get('maturity_date', 'N/A')}", sub_s))
    story.append(HRFlowable(width="100%", thickness=0.5, color=HexColor(DARK_BLUE)))
    story.append(Spacer(1, 8))

    # Critical flags
    for name, flag in analyzer.flags:
        if "CRITICAL" in flag:
            story.append(Paragraph(f"⚠ {t['critical']}: {name} — {flag}", red_s))

    # What you're buying
    pt = c["product_type"].upper()
    is_leverage = any(x in pt for x in ("WARRANT", "KO_", "MINI"))
    section_title = t["what_product_does"] if is_leverage else t["what_buying"]
    story.append(Paragraph(section_title, sec_s))
    story.append(HRFlowable(width="100%", thickness=0.3, color=HexColor(DARK_BLUE)))
    story.append(Paragraph(analyzer.get_decomposition_text(lang), body_s))

    # Risk assessment
    story.append(Paragraph(t["risk_assessment"], sec_s))
    story.append(HRFlowable(width="100%", thickness=0.3, color=HexColor(DARK_BLUE)))
    for name, flag in analyzer.flags:
        color = RED_CRITICAL if "CRITICAL" in flag else "#FF8C00" if "WARNING" in flag else "000000"
        story.append(Paragraph(f"<font color='{color}'><b>{name}:</b> {flag}</font>", body_s))
    if not analyzer.flags:
        story.append(Paragraph("No critical or elevated risk flags identified.", body_s))

    # Scenarios
    story.append(Paragraph(t["scenario_analysis"], sec_s))
    story.append(HRFlowable(width="100%", thickness=0.3, color=HexColor(DARK_BLUE)))
    scenarios = analyzer.compute_scenarios()
    sc_data = [[t["scenario"], t["net_return"]]]
    for sc in scenarios:
        sc_name = t.get(sc["name"], sc["name"])
        if "net_return_pct" in sc:
            pnl_str = f"{sc['net_return_pct']:+.1f}% ({ccy} {sc.get('net_pnl', 0):+,.0f})"
            if analyzer.home_ccy and analyzer.fx_rate:
                home_pnl = sc.get('net_pnl', 0) * analyzer.fx_rate
                pnl_str += f" / {analyzer.home_ccy} {home_pnl:+,.0f}"
            sc_data.append([sc_name, pnl_str])
        else:
            pnl_str = f"{sc.get('return_pct', 0):+.1f}% ({ccy} {sc.get('pnl', 0):+,.2f})"
            if analyzer.home_ccy and analyzer.fx_rate:
                home_pnl = sc.get('pnl', 0) * analyzer.fx_rate
                pnl_str += f" / {analyzer.home_ccy} {home_pnl:+,.2f}"
            sc_data.append([sc_name, pnl_str])

    sc_table = Table(sc_data, colWidths=[200, 240])
    sc_table.setStyle(TableStyle([
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"), ("FONTSIZE", (0, 0), (-1, -1), 8.5),
        ("BACKGROUND", (0, 0), (-1, 0), HexColor(DARK_BLUE)), ("TEXTCOLOR", (0, 0), (-1, 0), white),
        ("GRID", (0, 0), (-1, -1), 0.3, HexColor("#CCCCCC")),
        ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
    ] + [("BACKGROUND", (0, i), (-1, i), HexColor(LIGHT_GRAY)) for i in range(2, len(sc_data), 2)]))
    story.append(sc_table)

    # Recommendation
    story.append(Spacer(1, 10))
    story.append(Paragraph(t["recommendation"], sec_s))
    story.append(HRFlowable(width="100%", thickness=0.3, color=HexColor(DARK_BLUE)))
    verdict, explanation = analyzer.get_recommendation()
    story.append(Paragraph(f"<b>{t['bottom_line']}:</b> <b>{verdict}.</b> {explanation}", body_s))

    # Footer
    story.append(Spacer(1, 20))
    story.append(HRFlowable(width="100%", thickness=0.3, color=HexColor("#CCCCCC")))
    story.append(Paragraph(f"{t['data_source']} | {datetime.now().strftime('%Y-%m-%d %H:%M')} | {t['disclaimer']}", small_s))

    doc.build(story)
    print(f"  ✓ PDF:   {filename}")
    return filepath


# ═══════════════════════════════════════════════════════════════
# WIZARD MODE
# ═══════════════════════════════════════════════════════════════

def run_wizard():
    """Interactive CLI wizard to build a product config."""
    print("\n=== Structured Product Analysis — Config Wizard ===\n")

    product_types = [
        "BRC", "Autocallable", "Warrant_Call", "Warrant_Put",
        "KO_Warrant_Call", "KO_Warrant_Put", "Mini_Future_Long", "Mini_Future_Short",
        "Tracker", "CPN", "Discount_Cert", "Bonus_Cert"
    ]
    print("Product types:")
    for i, pt in enumerate(product_types, 1):
        print(f"  {i}. {pt}")

    idx = int(input("\nSelect product type (number): ")) - 1
    pt = product_types[idx]

    config = {"product_type": pt}
    config["issuer"] = input("Issuer: ")
    config["denomination_currency"] = input("Currency (CHF/EUR/USD/etc.): ").upper()
    config["denomination_amount"] = float(input("Denomination amount per unit: "))

    # Dual-currency display
    dual = input("Display values in a second (home) currency too? (y/n): ").lower() == "y"
    if dual:
        home = input(f"  Home currency (e.g. CHF, USD — must differ from {config['denomination_currency']}): ").upper()
        if home and home != config["denomination_currency"]:
            config["home_currency"] = home
        else:
            print("  Skipped — same as denomination currency.")

    if pt in ("BRC", "Autocallable", "Bonus_Cert", "Discount_Cert"):
        config["coupon_pct"] = float(input("Coupon (% p.a.): "))
        config["barrier_pct"] = float(input("Barrier (%): "))
        config["barrier_observation"] = input("Barrier observation (continuous/daily/european): ")
        config["issue_date"] = input("Issue date (YYYY-MM-DD): ")
        config["maturity_date"] = input("Maturity date (YYYY-MM-DD): ")
        config["callable"] = input("Callable? (y/n): ").lower() == "y"
        if config["callable"]:
            config["callable_frequency"] = input("Callable frequency (quarterly/semi-annual/annual): ")
    elif "Warrant" in pt or "KO" in pt:
        config["strike"] = float(input("Strike: "))
        config["expiry"] = input("Expiry (YYYY-MM-DD): ")
        config["ratio"] = float(input("Ratio: "))
        config["current_premium"] = float(input("Current premium: "))
        if "KO" in pt:
            config["ko_barrier"] = float(input("Knock-out barrier: "))
    elif "Mini" in pt:
        config["financing_level"] = float(input("Financing level: "))
        config["stop_loss_level"] = float(input("Stop-loss level: "))
        config["ratio"] = float(input("Ratio: "))
        config["funding_cost_pct"] = float(input("Funding cost (% p.a.): "))
        config["maturity_date"] = "open-end"

    config["valor"] = input("Valor (or ISIN): ")

    n_underlyings = int(input("Number of underlyings: "))
    config["underlyings"] = []
    for i in range(n_underlyings):
        name = input(f"  Underlying {i+1} name: ")
        ticker = input(f"  Underlying {i+1} yfinance ticker: ")
        u = {"name": name, "ticker": ticker}
        if pt in ("BRC", "Autocallable", "Bonus_Cert"):
            u["initial_fixing"] = float(input(f"  Underlying {i+1} initial fixing: "))
        config["underlyings"].append(u)

    langs = input("Languages (EN,DE or EN or DE): ").upper().split(",")
    config["languages"] = [l.strip() for l in langs]

    # Save config
    out_path = input("Save config to (default: product.json): ").strip() or "product.json"
    with open(out_path, "w") as f:
        json.dump(config, f, indent=2)
    print(f"\nConfig saved to {out_path}")
    return config


# ═══════════════════════════════════════════════════════════════
# MAIN
# ═══════════════════════════════════════════════════════════════

def get_analyzer(config, market_data):
    """Route to the correct analyzer based on product type."""
    pt = config["product_type"].upper()
    if any(x in pt for x in ("BRC", "AUTOCALL", "DISCOUNT", "BONUS", "REVERSE_CONV")):
        return YieldEnhancementAnalyzer(config, market_data)
    elif any(x in pt for x in ("WARRANT", "KO_", "MINI")):
        return LeverageAnalyzer(config, market_data)
    else:
        # Default to yield enhancement
        print(f"  WARNING: Unknown product type '{pt}', defaulting to yield enhancement analysis")
        return YieldEnhancementAnalyzer(config, market_data)


def main():
    parser = argparse.ArgumentParser(description="Structured Product Analysis")
    parser.add_argument("--config", help="Path to product JSON config file")
    parser.add_argument("--lang", default=None, help="Language: EN, DE, or omit for config default")
    parser.add_argument("--output", default="./output", help="Output directory")
    parser.add_argument("--wizard", action="store_true", help="Interactive config wizard")
    args = parser.parse_args()

    if args.wizard:
        config = run_wizard()
    elif args.config:
        with open(args.config) as f:
            config = json.load(f)
    else:
        parser.error("Provide --config or --wizard")

    languages = [args.lang.upper()] if args.lang else config.get("languages", ["EN"])
    output_dir = args.output
    os.makedirs(output_dir, exist_ok=True)

    # FX conversion: if home_currency is set and differs from denomination
    home_ccy = config.get("home_currency")  # e.g. "CHF"
    denom_ccy = config["denomination_currency"]
    fx_rate = None
    if home_ccy and home_ccy != denom_ccy:
        print(f"Fetching FX rate {denom_ccy}/{home_ccy}...")
        try:
            fx_info = yf.Ticker(f"{denom_ccy}{home_ccy}=X").info
            fx_rate = fx_info.get("regularMarketPrice") or fx_info.get("previousClose")
            if fx_rate:
                print(f"  {denom_ccy}/{home_ccy} = {fx_rate:.4f}")
            else:
                print(f"  WARNING: Could not fetch FX rate")
        except Exception as e:
            print(f"  WARNING: FX fetch failed: {e}")
    config["_home_currency"] = home_ccy
    config["_fx_rate"] = fx_rate

    print(f"\n{'='*60}")
    print(f"  {config['issuer']} — {config['product_type']}")
    print(f"  Currency: {config['denomination_currency']}")
    if fx_rate and home_ccy:
        print(f"  Home currency: {home_ccy} (FX: {denom_ccy}/{home_ccy} = {fx_rate:.4f})")
    print(f"  Languages: {', '.join(languages)}")
    print(f"{'='*60}\n")

    # Fetch data
    print("Fetching market data...")
    market_data = fetch_market_data(config["underlyings"], config)

    # Get analyzer
    analyzer = get_analyzer(config, market_data)
    analyzer.compute_derived_metrics()

    # Print summary
    print(f"\n{'─'*40}")
    print("Risk flags:")
    for name, flag in analyzer.flags:
        print(f"  {name}: {flag}")
    if not analyzer.flags:
        print("  None")
    verdict, explanation = analyzer.get_recommendation()
    print(f"\nVerdict: {verdict} — {explanation}")
    print(f"{'─'*40}\n")

    # Generate outputs
    generated = []
    for lang in languages:
        print(f"Generating {lang}...")
        generated.append(generate_excel(analyzer, lang, output_dir))
        generated.append(generate_pdf(analyzer, lang, output_dir))

    print(f"\n{'='*60}")
    print(f"  Done! {len(generated)} files in {output_dir}/")
    for f in generated:
        print(f"    → {os.path.basename(f)}")
    print(f"{'='*60}\n")


if __name__ == "__main__":
    main()