#!/usr/bin/env python3
"""
Koinly Crypto Tax Analyzer v4.0
Professional US CPA Internal Workpaper Generator + Client Email Summary

Features:
 - Accepts Koinly CSV exports (Capital Gains, Income, Holdings, Transactions, Expenses)
 - All files optional — upload all for the most complete analysis
 - Auto-detects tax year from data
 - 14-sheet professional audit-ready Excel workpaper
 - Client-facing email summary draft
 - Modern CustomTkinter GUI

Modules: CG Summary, Income, Holdings (FIXED), Stablecoin Validation,
         Cost Basis Anomalies, Unreviewed Transactions, Description Intelligence,
         Expenses & Fees, Monthly Breakdown, Form 8949 Readiness,
         FBAR Indicators, Trader Status, Capital Loss Carryforward

Usage:  python koinly_tax_analyzer.py
Author: Koinly Tax Analyzer v4.0 — US Crypto Tax CPA Analysis
"""

import subprocess, sys, importlib, re, os, threading
from datetime import datetime
from pathlib import Path
from collections import Counter

def ensure_package(package_name, import_name=None):
    """Auto-install missing packages."""
    import_name = import_name or package_name
    try:
        importlib.import_module(import_name)
    except ImportError:
        print(f"[Setup] Installing {package_name}...")
        subprocess.check_call([sys.executable, "-m", "pip", "install", package_name, "-q"],
                              stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)

ensure_package("pandas")
ensure_package("openpyxl")
ensure_package("customtkinter")

import pandas as pd
import customtkinter as ctk
from tkinter import filedialog, messagebox
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter

# ═══════════════════════════════════════════════════════════════════════════════
# CONFIGURATION & CONSTANTS
# ═══════════════════════════════════════════════════════════════════════════════

VERSION = "4.0"
APP_TITLE = "Koinly Crypto Tax Analyzer v4.0"
OUTPUT_DIR = Path.home() / "Crypto_Tax_Workpapers"
OUTPUT_DIR.mkdir(exist_ok=True)

# Excel styling
HEADER_FILL   = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
GAIN_FILL     = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
LOSS_FILL     = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
REVIEW_FILL   = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
FLAG_FILL     = PatternFill(start_color="F4B183", end_color="F4B183", fill_type="solid")
LIGHT_BLUE    = PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid")

WHITE_FONT    = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
TITLE_FONT    = Font(name="Calibri", size=16, bold=True, color="1F4E79")
SECTION_FONT  = Font(name="Calibri", size=12, bold=True, color="2E75B6")
NORMAL_FONT   = Font(name="Calibri", size=10)
BOLD_FONT     = Font(name="Calibri", size=10, bold=True)
SMALL_ITALIC  = Font(name="Calibri", size=9, italic=True, color="666666")
GREEN_FONT    = Font(name="Calibri", size=10, color="006400")

THIN_BORDER = Border(left=Side(style="thin"), right=Side(style="thin"),
                     top=Side(style="thin"), bottom=Side(style="thin"))
CURRENCY_FMT = '$#,##0.00;($#,##0.00);"-"'

STABLECOINS = {
    "USDT", "USDC", "DAI", "BUSD", "TUSD", "FDUSD", "USDE", "PYUSD", "GUSD",
    "FRAX", "LUSD", "USDD", "EURC", "USD0", "USDS", "GHO", "CRVUSD", "SUSD",
    "UST", "USTC", "PAX", "PAXG", "USDJ", "USDX", "VUSD",
}

US_EXCHANGES = {
    "coinbase", "kraken", "gemini", "binance.us", "binance us", "robinhood",
    "cash app", "cashapp", "paypal", "webull", "celsius", "blockfi", "voyager",
    "ftx us", "bitstamp us", "river", "strike",
}

# ═══════════════════════════════════════════════════════════════════════════════
# DESCRIPTION INTELLIGENCE — NLP CATEGORY RULES
# ═══════════════════════════════════════════════════════════════════════════════

CATEGORY_RULES = {
    "Potential Internal / Self Transfers": {
        "keywords": ["internal transfer", "self transfer", "wallet to wallet",
                     "sent to myself", "from my personal", "own wallet",
                     "same wallet", "personal wallets transferred"],
        "base_conf": 80,
        "tax": "Non-taxable if same taxpayer/owner. Maintain cost basis & holding period."
    },
    "Possible Gifts Received": {
        "keywords": ["gift", "gifted", "gift from", "donation received",
                     "from friend", "family gift", "personal gift", "received as gift"],
        "base_conf": 65,
        "tax": "Generally excluded from gross income if true gift. Document donor & FMV."
    },
    "Possible Hacks / Theft / Lost Funds": {
        "keywords": ["hack", "hacked", "stolen", "theft", "lost funds", "scam",
                     "phishing", "rug pull", "drained", "compromised",
                     "unauthorized", "not my wallet"],
        "base_conf": 85,
        "tax": "HIGH PRIORITY. May qualify as theft/casualty loss (Form 4684). Requires documentation."
    },
    "Abandoned or Worthless Assets": {
        "keywords": ["abandoned", "worthless", "burned", "token burn",
                     "sent to burn", "dead address", "zero value", "dust", "spam token"],
        "base_conf": 60,
        "tax": "Capital loss upon worthlessness determination + intent to abandon (§165)."
    },
    "Fiat On-Ramp / Purchase": {
        "keywords": ["purchased with", "bought with fiat", "fiat purchase",
                     "bank transfer in", "ach deposit", "wire received",
                     "on-ramp", "bought via ramp"],
        "base_conf": 70,
        "tax": "Non-taxable acquisition. Cost basis = fiat paid + fees."
    },
    "Fiat Off-Ramp / Sale": {
        "keywords": ["sold for fiat", "cashed out", "withdrew to bank",
                     "fiat withdrawal", "off-ramp", "sold via", "usd sale"],
        "base_conf": 70,
        "tax": "Taxable disposition. Report on Form 8949 / Schedule D."
    },
    "Bridge / Cross-Chain": {
        "keywords": ["bridge", "bridged", "cross chain", "to arbitrum", "to base",
                     "to optimism", "to polygon", "to ethereum", "wormhole",
                     "layerzero", "axelar", "chain migration"],
        "base_conf": 75,
        "tax": "Generally non-taxable transfer. Maintain cost basis and holding period."
    },
    "Staking / Delegating / Rewards": {
        "keywords": ["stake", "staked", "staking", "delegat", "validator",
                     "claim reward", "staking reward", "restake", "compound reward"],
        "base_conf": 80,
        "tax": "Rewards = ordinary income at FMV when dominion/control obtained."
    },
    "Liquidity / DeFi LP Activity": {
        "keywords": ["liquidity", "lp token", "add liquidity", "remove liquidity",
                     "provide liquidity", "uniswap", "curve", "balancer",
                     "aerodrome", "pancake", "pool position"],
        "base_conf": 70,
        "tax": "Complex. LP deposit/withdrawal may trigger recognition. Review IL and fees."
    },
    "NFT Activity": {
        "keywords": ["nft", "mint nft", "bought nft", "sold nft", "opensea",
                     "blur", "magic eden", "tensor", "nft purchase", "nft sale",
                     "royalty", "nft royalty"],
        "base_conf": 80,
        "tax": "Purchase: capitalize cost. Sale: capital G/L. Royalties: ordinary income."
    },
    "Payroll / Compensation": {
        "keywords": ["payroll", "salary", "wage", "compensation",
                     "payment for service", "freelance", "consulting fee",
                     "business payment", "invoice"],
        "base_conf": 65,
        "tax": "Ordinary income (1099-NEC/MISC). Basis = FMV at receipt."
    },
    "Business Expenses": {
        "keywords": ["business expense", "reimbursement", "dev expense",
                     "rpc expense", "gas fee paid", "operational",
                     "business partner", "kraken expense"],
        "base_conf": 60,
        "tax": "Deductible if business use. Allocate personal vs business. Schedule C."
    },
    "Loan / Borrow / Repayment": {
        "keywords": ["loan", "borrowed", "lend", "lent", "repay", "repayment",
                     "flash loan", "defi loan", "collateral", "liquidation",
                     "borrow position"],
        "base_conf": 70,
        "tax": "Principal: non-taxable. Interest: income/deduction. Liquidation: taxable."
    },
    "Token Migration / Swap / Upgrade": {
        "keywords": ["migration", "migrated", "token migration", "v1 to v2",
                     "contract upgrade", "token swap", "new token", "upgrade to",
                     "pump.fun migration", "migration reward"],
        "base_conf": 75,
        "tax": "Often non-taxable if substantially similar. Document ratio and carryover basis."
    },
    "Airdrop / Reward / Incentive": {
        "keywords": ["airdrop", "reward", "incentive", "bonus", "claim airdrop",
                     "migration reward", "referral reward", "campaign",
                     "points claim", "pump.fun", "pump fun"],
        "base_conf": 85,
        "tax": "Ordinary income at FMV when dominion/control obtained (Notice 2014-21)."
    },
    "Technical / Infrastructure": {
        "keywords": ["create token account", "create account", "initialize account",
                     "approve", "set authority", "close account", "rent",
                     "priority fee", "compute unit", "account creation"],
        "base_conf": 90,
        "tax": "Usually de minimis technical transactions. Non-taxable, document for audit trail."
    },
}


# ═══════════════════════════════════════════════════════════════════════════════
# UTILITY FUNCTIONS
# ═══════════════════════════════════════════════════════════════════════════════

def is_stablecoin(asset):
    """Check if asset is a stablecoin using exact ticker match (not substring)."""
    if pd.isna(asset) or not str(asset).strip():
        return False
    a = str(asset).strip()
    # Extract ticker before parenthesis: "USDC (USD Coin)" → "USDC"
    if "(" in a:
        a = a[:a.index("(")].strip()
    a = re.sub(r"[^A-Z0-9]", "", a.upper())
    return a in STABLECOINS


def normalize_text(text):
    """Lowercase, remove punctuation, collapse whitespace."""
    if pd.isna(text) or not str(text).strip():
        return ""
    t = str(text).lower()
    t = re.sub(r"[^a-z0-9\s]", " ", t)
    return re.sub(r"\s+", " ", t).strip()


def classify_description(desc):
    """Rule-based NLP classifier with confidence scoring."""
    norm = normalize_text(desc)
    if not norm:
        return "Uncategorized (No Description)", 5, "Manual review required."

    best_cat, best_conf = "Uncategorized / Low Confidence", 20
    best_tax = "No strong keyword matches. Manual review recommended."

    for cat, rules in CATEGORY_RULES.items():
        score = 0
        for kw in rules.get("keywords", []):
            if kw in norm:
                score += 12
        tokens = set(norm.split())
        kw_tokens = set()
        for kw in rules.get("keywords", []):
            kw_tokens.update(kw.split())
        score += len(tokens & kw_tokens) * 5
        if score > 0:
            conf = min(95, rules.get("base_conf", 50) + score)
            if conf > best_conf:
                best_conf, best_cat = conf, cat
                best_tax = rules.get("tax", best_tax)

    return best_cat, round(best_conf, 1), best_tax


def load_koinly_csv(file_path):
    """Robust loader for ALL Koinly CSV export formats.

    Handles title rows: 'Capital gains report...', 'Income report...',
    'Balances as at...', 'Transaction report Translation missing...',
    'Costs & fees report...', and any first line without commas.
    """
    try:
        with open(file_path, "r", encoding="utf-8-sig", errors="replace") as f:
            first_line = f.readline().strip().lower()

        title_markers = ["report", "translation missing", "balances", "as at", "summary"]
        is_title = any(m in first_line for m in title_markers) or "," not in first_line
        skip = 1 if is_title else 0

        df = pd.read_csv(file_path, skiprows=skip, low_memory=False,
                         on_bad_lines="skip", skip_blank_lines=True)
        df.columns = [str(c).strip().replace("\ufeff", "") for c in df.columns]
        return df
    except Exception as e:
        raise ValueError(f"Failed to load {Path(file_path).name}: {e}")


def clean_numeric(df, columns):
    """Convert string-formatted numbers (with commas/$) to float."""
    for col in columns:
        if col in df.columns:
            df[col] = pd.to_numeric(
                df[col].astype(str).str.replace(",", "").str.replace("$", "")
                .str.replace("(", "-").str.replace(")", ""),
                errors="coerce"
            ).fillna(0)
    return df


def find_column(df, candidates, fallback=None):
    """Flexible column finder for Koinly export variations."""
    for c in candidates:
        if c in df.columns:
            return c
    for c in df.columns:
        cl = c.lower()
        if any(kw.lower() in cl for kw in candidates):
            return c
    return fallback


def detect_tax_year(*dataframes):
    """Auto-detect tax year from date columns in loaded DataFrames."""
    years = []
    for df in dataframes:
        if df is None or not hasattr(df, "columns"):
            continue
        for col in df.columns:
            if "date" in col.lower():
                try:
                    dates = pd.to_datetime(df[col], errors="coerce", format="mixed").dropna()
                    if len(dates) > 0:
                        years.extend(dates.dt.year.tolist())
                except Exception:
                    pass
    if years:
        return Counter(years).most_common(1)[0][0]
    return datetime.now().year


# ═══════════════════════════════════════════════════════════════════════════════
# CORE ANALYSIS FUNCTIONS
# ═══════════════════════════════════════════════════════════════════════════════

def compute_capital_gains_summary(cg_df):
    """Analyze Capital Gains report for net P&L, ST/LT breakdown, top gains/losses."""
    if cg_df is None or len(cg_df) == 0:
        return {"total_gain_loss": 0, "short_term_count": 0, "long_term_count": 0,
                "short_term_gain_loss": 0, "long_term_gain_loss": 0, "total_events": 0,
                "top_gains": [], "top_losses": [], "df": pd.DataFrame(), "cols": {}}

    gain_col = find_column(cg_df, ["Gain / loss", "Gain (USD)", "gain"], "Gain / loss")
    cost_col = find_column(cg_df, ["Cost (USD)", "Cost basis", "cost"], "Cost (USD)")
    proceeds_col = find_column(cg_df, ["Proceeds (USD)", "proceeds", "Received (USD)"], "Proceeds (USD)")
    asset_col = find_column(cg_df, ["Asset", "asset"], "Asset")
    holding_col = find_column(cg_df, ["Holding period", "holding"], "Holding period")

    cg_df = clean_numeric(cg_df, [gain_col, cost_col, proceeds_col])
    total_gl = cg_df[gain_col].sum() if gain_col in cg_df.columns else 0

    st_count = lt_count = st_gl = lt_gl = 0
    if holding_col and holding_col in cg_df.columns:
        st_mask = cg_df[holding_col].astype(str).str.lower().str.contains("short", na=False)
        lt_mask = cg_df[holding_col].astype(str).str.lower().str.contains("long", na=False)
        st_count, lt_count = int(st_mask.sum()), int(lt_mask.sum())
        st_gl = cg_df.loc[st_mask, gain_col].sum() if gain_col in cg_df.columns else 0
        lt_gl = cg_df.loc[lt_mask, gain_col].sum() if gain_col in cg_df.columns else 0

    top_g = top_l = pd.Series(dtype=float)
    if asset_col in cg_df.columns and gain_col in cg_df.columns:
        by_asset = cg_df.groupby(asset_col)[gain_col].sum()
        top_g = by_asset.sort_values(ascending=False).head(5)
        top_l = by_asset.sort_values(ascending=True).head(5)

    return {
        "total_gain_loss": round(total_gl, 2),
        "short_term_count": st_count, "long_term_count": lt_count,
        "short_term_gain_loss": round(st_gl, 2), "long_term_gain_loss": round(lt_gl, 2),
        "total_events": len(cg_df),
        "top_gains": [(str(a), round(v, 2)) for a, v in top_g.items()],
        "top_losses": [(str(a), round(v, 2)) for a, v in top_l.items()],
        "df": cg_df,
        "cols": {"gain": gain_col, "cost": cost_col, "proceeds": proceeds_col, "asset": asset_col},
    }


def compute_income_summary(inc_df):
    """Analyze Income report for ordinary income totals and top assets."""
    if inc_df is None or len(inc_df) == 0:
        return {"total_income": 0, "rewards_total": 0, "airdrops_total": 0,
                "top_income_assets": [], "df": pd.DataFrame()}

    value_col = find_column(inc_df, ["Value (USD)", "value", "Amount (USD)"], "Value (USD)")
    type_col = find_column(inc_df, ["Type", "type", "Label"], "Type")
    asset_col = find_column(inc_df, ["Asset", "asset"], "Asset")

    inc_df = clean_numeric(inc_df, [value_col])
    total = inc_df[value_col].sum() if value_col in inc_df.columns else 0

    rewards = airdrops = 0
    if type_col in inc_df.columns and value_col in inc_df.columns:
        rewards = inc_df.loc[inc_df[type_col].astype(str).str.lower() == "reward", value_col].sum()
        airdrops = inc_df.loc[inc_df[type_col].astype(str).str.lower() == "airdrop", value_col].sum()

    top_inc = pd.Series(dtype=float)
    if asset_col in inc_df.columns and value_col in inc_df.columns:
        top_inc = inc_df.groupby(asset_col)[value_col].sum().sort_values(ascending=False).head(5)

    return {
        "total_income": round(total, 2), "rewards_total": round(rewards, 2),
        "airdrops_total": round(airdrops, 2),
        "top_income_assets": [(str(a), round(v, 2)) for a, v in top_inc.items()],
        "df": inc_df,
    }


def compute_holdings_summary(hold_df):
    """Analyze End-of-Year Holdings. FIXED: properly handles Koinly format."""
    empty = {"total_cost": 0, "total_value": 0, "unrealized_gl": 0,
             "top_holdings": [], "df": pd.DataFrame()}
    if hold_df is None or len(hold_df) == 0:
        return empty

    cost_col = find_column(hold_df, ["Cost (USD)", "Cost", "cost"], "Cost (USD)")
    value_col = find_column(hold_df, ["Value (USD)", "Value", "value"], "Value (USD)")
    asset_col = find_column(hold_df, ["Asset", "asset"], "Asset")
    qty_col = find_column(hold_df, ["Quantity", "Qty", "Amount"], "Quantity")

    if asset_col not in hold_df.columns:
        return empty

    # Remove Koinly "Total" summary row
    hold_df = hold_df[~hold_df[asset_col].astype(str).str.upper().str.strip().isin(["TOTAL", ""])].copy()
    if len(hold_df) == 0:
        return empty

    # Clean numeric columns including Quantity
    hold_df = clean_numeric(hold_df, [cost_col, value_col])
    if qty_col in hold_df.columns:
        hold_df[qty_col] = pd.to_numeric(
            hold_df[qty_col].astype(str).str.replace(",", ""), errors="coerce"
        ).fillna(0)

    total_cost = float(hold_df[cost_col].sum()) if cost_col in hold_df.columns else 0
    total_value = float(hold_df[value_col].sum()) if value_col in hold_df.columns else 0

    # Group by Asset (handles duplicate tokens from multiple wallets)
    agg_cols = {}
    if cost_col in hold_df.columns: agg_cols[cost_col] = "sum"
    if value_col in hold_df.columns: agg_cols[value_col] = "sum"
    if qty_col in hold_df.columns: agg_cols[qty_col] = "sum"

    if agg_cols:
        grouped = hold_df.groupby(asset_col, as_index=False).agg(agg_cols)
    else:
        grouped = hold_df

    # Sort by cost descending, top 5
    if cost_col in grouped.columns:
        grouped = grouped.sort_values(by=cost_col, ascending=False).head(5)

    top_holdings = []
    for _, row in grouped.iterrows():
        c = float(row.get(cost_col, 0) or 0)
        v = float(row.get(value_col, 0) or 0)
        top_holdings.append({
            "Asset": str(row.get(asset_col, "Unknown"))[:50],
            "Quantity": f"{float(row.get(qty_col, 0) or 0):,.6f}" if qty_col in grouped.columns else "",
            "Cost": round(c, 2), "Value": round(v, 2),
            "Unrealized": round(v - c, 2),
        })

    return {
        "total_cost": round(total_cost, 2), "total_value": round(total_value, 2),
        "unrealized_gl": round(total_value - total_cost, 2),
        "top_holdings": top_holdings, "df": grouped,
    }


# ═══════════════════════════════════════════════════════════════════════════════
# ADVANCED ANALYSIS FUNCTIONS
# ═══════════════════════════════════════════════════════════════════════════════

def analyze_stablecoin_disposals(cg_df, cols):
    """Flag stablecoin disposals with material G/L deviation."""
    empty = {"total_stable_disposals": 0, "flagged_count": 0,
             "flagged_df": pd.DataFrame(),
             "summary_note": "No Capital Gains data."}
    if cg_df is None or len(cg_df) == 0:
        return empty

    asset_col = cols.get("asset", "Asset")
    proceeds_col = cols.get("proceeds", "Proceeds (USD)")
    cost_col = cols.get("cost", "Cost (USD)")
    gain_col = cols.get("gain", "Gain / loss")

    required = [asset_col, proceeds_col, gain_col]
    if not all(c in cg_df.columns for c in required):
        return {**empty, "summary_note": "Required columns not found."}

    df = cg_df.copy()
    df["_is_stable"] = df[asset_col].apply(is_stablecoin)
    stable = df[df["_is_stable"]].copy()
    if len(stable) == 0:
        return {**empty, "summary_note": "No stablecoin disposals found."}

    stable["Disposal_Value"] = pd.to_numeric(stable[proceeds_col], errors="coerce").fillna(0)
    stable["Gain_Loss"] = pd.to_numeric(stable[gain_col], errors="coerce").fillna(0)
    stable["Cost_Basis"] = pd.to_numeric(stable.get(cost_col, 0), errors="coerce").fillna(0)
    stable["GL_Pct"] = stable.apply(
        lambda r: round(r["Gain_Loss"] / r["Disposal_Value"] * 100, 2) if r["Disposal_Value"] != 0 else 0, axis=1)

    flag_mask = (stable["Gain_Loss"].abs() / stable["Disposal_Value"].abs().clip(lower=0.01) > 0.02) | \
                (stable["Gain_Loss"].abs() > 100)
    flagged = stable[flag_mask].copy()

    disp_cols = [c for c in ["Date", "Date Sold", asset_col, "Disposal_Value", "Cost_Basis", "Gain_Loss", "GL_Pct"] if c in flagged.columns]
    flagged_out = flagged[disp_cols].head(50) if len(flagged) > 0 else pd.DataFrame()

    return {
        "total_stable_disposals": len(stable), "flagged_count": len(flagged),
        "flagged_df": flagged_out,
        "summary_note": f"{len(stable)} stablecoin disposals. {len(flagged)} flagged (>2% or >$100 deviation).",
    }


def analyze_cost_basis_anomalies(cg_df, cols):
    """Detect missing cost basis and zero-proceeds full losses."""
    empty = {"missing_cost_count": 0, "missing_cost_df": pd.DataFrame(),
             "zero_proceeds_count": 0, "zero_proceeds_df": pd.DataFrame(),
             "total_anomalies": 0}
    if cg_df is None or len(cg_df) == 0:
        return empty

    asset_col = cols.get("asset", "Asset")
    proceeds_col = cols.get("proceeds", "Proceeds (USD)")
    cost_col = cols.get("cost", "Cost (USD)")
    gain_col = cols.get("gain", "Gain / loss")
    date_col = find_column(cg_df, ["Date", "Date Sold", "date"], "Date")

    df = cg_df.copy()
    df["_proceeds"] = pd.to_numeric(df.get(proceeds_col, 0), errors="coerce").fillna(0)
    df["_cost"] = pd.to_numeric(df.get(cost_col, 0), errors="coerce").fillna(0)
    df["_gain"] = pd.to_numeric(df.get(gain_col, 0), errors="coerce").fillna(0)

    # Missing cost basis (proceeds > 0 but cost = 0)
    missing_mask = (df["_proceeds"] > 0) & (df["_cost"] == 0)
    missing_df = df[missing_mask].copy()

    # Zero proceeds with cost basis (potential worthless assets) — smarter threshold
    zero_mask = (df["_proceeds"] < 0.50) & (df["_cost"] > 1)
    zero_df = df[zero_mask].copy()

    id_cols = [c for c in [date_col, asset_col, "Wallet Name", "TxHash"] if c and c in df.columns]

    def prep(dframe, reason):
        if len(dframe) == 0:
            return pd.DataFrame()
        out = dframe[id_cols + ["_proceeds", "_cost", "_gain"]].head(50).copy()
        out["Reason"] = reason
        return out.rename(columns={"_proceeds": "Proceeds", "_cost": "Cost_Basis", "_gain": "Gain_Loss"})

    return {
        "missing_cost_count": len(missing_df),
        "missing_cost_df": prep(missing_df, "Missing cost basis"),
        "zero_proceeds_count": len(zero_df),
        "zero_proceeds_df": prep(zero_df, "Zero proceeds / full loss"),
        "total_anomalies": len(missing_df) + len(zero_df),
    }


def analyze_unreviewed_transactions(tx_df):
    """Identify unreviewed crypto_deposit/withdrawal with blank Tag."""
    empty = {"total_unreviewed": 0, "unreviewed_deposits": 0, "unreviewed_withdrawals": 0,
             "incoming_summary": pd.DataFrame(), "outgoing_summary": pd.DataFrame(),
             "exec_summary": "No Transaction History provided.", "total_value_involved": 0}
    if tx_df is None or len(tx_df) == 0 or "Type" not in tx_df.columns:
        return empty

    tag_blank = tx_df.get("Tag", pd.Series(dtype=str)).isna() | \
                (tx_df.get("Tag", pd.Series(dtype=str)).astype(str).str.strip().isin(["", "nan"]))
    type_match = tx_df["Type"].isin(["crypto_deposit", "crypto_withdrawal"])
    unrev = tx_df[type_match & tag_blank].copy()

    if len(unrev) == 0:
        return {**empty, "exec_summary": "No unreviewed deposit/withdrawal transactions found. Good labeling."}

    deposits = unrev[unrev["Type"] == "crypto_deposit"].copy()
    withdrawals = unrev[unrev["Type"] == "crypto_withdrawal"].copy()

    def get_val(dframe, is_dep):
        for col in ["Net Value (USD)", "Received Cost Basis" if is_dep else "Sent Cost Basis"]:
            if col in dframe.columns:
                return pd.to_numeric(dframe[col], errors="coerce").fillna(0).sum()
        return 0

    def summarize(dframe, curr_col_names, qty_col_name, is_dep):
        curr_col = find_column(dframe, curr_col_names, None)
        if not curr_col or curr_col not in dframe.columns:
            return pd.DataFrame()
        qty_col = find_column(dframe, [qty_col_name], qty_col_name)
        grp = dframe.groupby(curr_col).agg(
            num_txns=("Type", "count"),
        ).reset_index()
        if qty_col in dframe.columns:
            grp["total_qty"] = dframe.groupby(curr_col)[qty_col].apply(
                lambda x: pd.to_numeric(x, errors="coerce").fillna(0).sum()
            ).values
        grp["fiat_value_usd"] = dframe.groupby(curr_col).apply(lambda g: get_val(g, is_dep)).values
        wallet_col = find_column(dframe, ["Sending Wallet", "Receiving Wallet", "Wallet"], None)
        if wallet_col and wallet_col in dframe.columns:
            grp["wallets"] = dframe.groupby(curr_col)[wallet_col].apply(
                lambda x: ", ".join(x.dropna().astype(str).unique()[:3])
            ).values
        return grp.rename(columns={curr_col: "Asset"})

    out_summary = summarize(withdrawals, ["Sent Currency"], "Sent Amount", False)
    in_summary = summarize(deposits, ["Received Currency"], "Received Amount", True)

    dep_val = get_val(deposits, True)
    wth_val = get_val(withdrawals, False)
    total_val = dep_val + wth_val

    lines = [
        f"UNREVIEWED TRANSACTIONS: {len(unrev)}",
        f"  Deposits (Incoming): {len(deposits)} | Est. Value: ${dep_val:,.2f}",
        f"  Withdrawals (Outgoing): {len(withdrawals)} | Est. Value: ${wth_val:,.2f}",
        f"  Total Value Involved: ${total_val:,.2f}",
        "",
        "PRIORITY: Review and classify all blank-Tag deposit/withdrawal activity in Koinly.",
    ]

    return {
        "total_unreviewed": len(unrev), "unreviewed_deposits": len(deposits),
        "unreviewed_withdrawals": len(withdrawals),
        "incoming_summary": in_summary, "outgoing_summary": out_summary,
        "exec_summary": "\n".join(lines), "total_value_involved": round(total_val, 2),
    }


def analyze_description_intelligence(tx_df):
    """Classify transaction descriptions using rule-based NLP engine."""
    empty = {"total_with_desc": 0, "pct_described": 0, "category_breakdown": {},
             "high_priority_examples": pd.DataFrame(), "exec_note": "No Transaction History."}
    if tx_df is None or len(tx_df) == 0 or "Description" not in tx_df.columns:
        return empty

    desc_mask = tx_df["Description"].notna() & (tx_df["Description"].astype(str).str.strip() != "")
    desc_df = tx_df[desc_mask].copy()
    if len(desc_df) == 0:
        return {**empty, "exec_note": "No non-empty Descriptions found."}

    classified = desc_df["Description"].apply(classify_description)
    desc_df["Category"] = classified.apply(lambda x: x[0])
    desc_df["Confidence"] = classified.apply(lambda x: x[1])
    desc_df["Tax_Treatment"] = classified.apply(lambda x: x[2])

    total_desc = len(desc_df)
    pct = round(total_desc / len(tx_df) * 100, 1) if len(tx_df) > 0 else 0
    value_col = "Net Value (USD)" if "Net Value (USD)" in desc_df.columns else None

    breakdown = {}
    for cat in sorted(desc_df["Category"].unique()):
        cat_df = desc_df[desc_df["Category"] == cat]
        val = pd.to_numeric(cat_df[value_col], errors="coerce").fillna(0).sum() if value_col else 0
        acol = find_column(cat_df, ["Received Currency", "Sent Currency", "Asset"], None)
        top_assets = cat_df[acol].value_counts().head(5).index.tolist() if acol and acol in cat_df.columns else []
        breakdown[cat] = {
            "count": len(cat_df), "total_value_usd": round(val, 2),
            "top_assets": top_assets,
            "examples": cat_df["Description"].dropna().astype(str).unique()[:3].tolist(),
            "tax": cat_df["Tax_Treatment"].iloc[0] if len(cat_df) > 0 else "",
            "avg_confidence": round(cat_df["Confidence"].mean(), 1),
        }

    hp_cats = ["Possible Hacks / Theft / Lost Funds", "Possible Gifts Received",
               "Abandoned or Worthless Assets"]
    hp_mask = desc_df["Category"].isin(hp_cats) | (desc_df["Confidence"] < 40)
    hp_cols = [c for c in ["Date", "Type", "Description", "Category", "Confidence", "Net Value (USD)"]
               if c in desc_df.columns]
    hp = desc_df[hp_mask][hp_cols].head(25).copy() if hp_mask.any() else pd.DataFrame()

    return {
        "total_with_desc": total_desc, "pct_described": pct,
        "category_breakdown": breakdown,
        "high_priority_examples": hp,
        "exec_note": f"{total_desc:,} transactions classified into {len(breakdown)} categories ({pct}% coverage).",
    }


# ═══════════════════════════════════════════════════════════════════════════════
# NEW TAX ANALYSIS FUNCTIONS (v4.0)
# ═══════════════════════════════════════════════════════════════════════════════

def analyze_expenses(exp_df):
    """Analyze Costs & Fees report."""
    empty = {"total_expenses": 0, "event_count": 0, "by_type": {},
             "by_asset_top10": [], "top_individual_fees": pd.DataFrame(), "avg_fee": 0}
    if exp_df is None or len(exp_df) == 0:
        return empty

    val_col = find_column(exp_df, ["Value (USD)", "value"], "Value (USD)")
    type_col = find_column(exp_df, ["Type", "type"], "Type")
    asset_col = find_column(exp_df, ["Asset", "asset"], "Asset")
    date_col = find_column(exp_df, ["Date", "date"], "Date")

    exp_df = clean_numeric(exp_df, [val_col])
    total = exp_df[val_col].sum() if val_col in exp_df.columns else 0
    avg = total / len(exp_df) if len(exp_df) > 0 else 0

    by_type = {}
    if type_col in exp_df.columns and val_col in exp_df.columns:
        for t, grp in exp_df.groupby(type_col):
            by_type[str(t)] = {"total": round(grp[val_col].sum(), 2), "count": len(grp)}

    by_asset = []
    if asset_col in exp_df.columns and val_col in exp_df.columns:
        ba = exp_df.groupby(asset_col)[val_col].sum().sort_values(ascending=False).head(10)
        by_asset = [(str(a), round(v, 2)) for a, v in ba.items()]

    top_fees = pd.DataFrame()
    if val_col in exp_df.columns:
        top_fees = exp_df.nlargest(10, val_col)
        keep = [c for c in [date_col, asset_col, "Amount", val_col, "Description"] if c and c in top_fees.columns]
        top_fees = top_fees[keep] if keep else top_fees.head(0)

    return {
        "total_expenses": round(total, 2), "event_count": len(exp_df),
        "by_type": by_type, "by_asset_top10": by_asset,
        "top_individual_fees": top_fees, "avg_fee": round(avg, 4),
    }


def analyze_monthly_breakdown(cg_df=None, inc_df=None, tx_df=None, exp_df=None, tax_year=2025):
    """Generate month-by-month activity summary."""
    months = []
    for m in range(1, 13):
        label = f"{tax_year}-{m:02d}"
        row = {"month": label, "cg_events": 0, "cg_gl": 0, "inc_events": 0,
               "inc_total": 0, "exp_events": 0, "exp_total": 0, "tx_count": 0}

        for df, date_hints, prefix, val_col_hints in [
            (cg_df, ["Date Sold", "Date"], "cg", ["Gain / loss"]),
            (inc_df, ["Date"], "inc", ["Value (USD)"]),
            (exp_df, ["Date"], "exp", ["Value (USD)"]),
            (tx_df, ["Date"], "tx", []),
        ]:
            if df is None or len(df) == 0:
                continue
            dcol = find_column(df, date_hints, None)
            if not dcol or dcol not in df.columns:
                continue
            try:
                dates = pd.to_datetime(df[dcol], errors="coerce", format="mixed")
                mask = (dates.dt.year == tax_year) & (dates.dt.month == m)
                count = int(mask.sum())
                if prefix == "tx":
                    row["tx_count"] = count
                else:
                    row[f"{prefix}_events"] = count
                    vcol = find_column(df, val_col_hints, None)
                    if vcol and vcol in df.columns:
                        val = pd.to_numeric(df.loc[mask, vcol], errors="coerce").fillna(0).sum()
                        key = "cg_gl" if prefix == "cg" else f"{prefix}_total"
                        row[key] = round(val, 2)
            except Exception:
                pass
        months.append(row)
    return months


def assess_form_8949_readiness(cg_df, cols):
    """Check Form 8949 field completeness."""
    empty = {"field_checks": [], "overall_score": 0, "note": "No Capital Gains data."}
    if cg_df is None or len(cg_df) == 0:
        return empty

    total = len(cg_df)
    checks = []
    fields = [
        ("Date Sold", ["Date Sold", "Date"], "Date of sale/disposition"),
        ("Date Acquired", ["Date Acquired"], "Date asset was acquired"),
        ("Asset/Description", [cols.get("asset", "Asset")], "Asset identifier"),
        ("Proceeds", [cols.get("proceeds", "Proceeds (USD)")], "Sale proceeds"),
        ("Cost Basis", [cols.get("cost", "Cost (USD)")], "Cost/adjusted basis"),
        ("Holding Period", ["Holding period"], "ST vs LT classification"),
    ]

    scores = []
    for name, col_candidates, desc in fields:
        col = find_column(cg_df, col_candidates, None)
        if col and col in cg_df.columns:
            populated = cg_df[col].notna() & (cg_df[col].astype(str).str.strip() != "")
            pct = round(populated.sum() / total * 100, 1)
        else:
            pct = 0
        status = "Pass" if pct >= 95 else ("Review" if pct >= 80 else "Exception")
        checks.append({"field": name, "description": desc, "populated_pct": pct, "status": status})
        scores.append(pct)

    overall = round(sum(scores) / len(scores), 1) if scores else 0
    return {"field_checks": checks, "overall_score": overall,
            "note": f"Overall readiness: {overall}%. {'Ready for filing.' if overall >= 95 else 'Review incomplete fields.'}"}


def detect_fbar_indicators(tx_df=None, hold_df=None):
    """Identify potentially foreign (non-US) exchange wallets."""
    result = {"foreign_wallets": [], "us_wallets": [], "note": ""}
    all_wallets = set()

    for df in [tx_df, hold_df]:
        if df is None:
            continue
        for col in ["Sending Wallet", "Receiving Wallet", "Wallet Name", "Wallet"]:
            if col in df.columns:
                vals = df[col].dropna().astype(str).str.strip().unique()
                all_wallets.update(v for v in vals if v and v.lower() != "nan")

    if not all_wallets:
        return {**result, "note": "No wallet data available for FBAR analysis."}

    us_list, foreign_list = [], []
    for w in sorted(all_wallets):
        wl = w.lower().strip()
        is_us = any(us in wl for us in US_EXCHANGES) or "trading wallet" in wl or "personal" in wl
        if is_us:
            us_list.append(w)
        else:
            foreign_list.append(w)

    note = (f"{len(foreign_list)} potentially non-US wallets identified. "
            "If aggregate value of foreign financial accounts exceeded $10,000 at any point, "
            "FBAR (FinCEN 114) filing may be required. Review Form 8938 thresholds as well.")

    return {"foreign_wallets": foreign_list, "us_wallets": us_list, "note": note}


def analyze_trader_status(cg_df=None, tx_df=None, tax_year=2025):
    """Analyze trading patterns for §475(f) trader status indicators."""
    result = {"total_trades": 0, "unique_trading_days": 0, "avg_holding_days": 0,
              "trades_per_active_day": 0, "assessment": "Insufficient Data", "metrics": []}

    if cg_df is None or len(cg_df) == 0:
        return result

    total_trades = len(cg_df)

    # Count unique trading days from Date Sold
    date_col = find_column(cg_df, ["Date Sold", "Date"], None)
    unique_days = 0
    if date_col and date_col in cg_df.columns:
        dates = pd.to_datetime(cg_df[date_col], errors="coerce", format="mixed").dropna()
        year_dates = dates[dates.dt.year == tax_year]
        unique_days = year_dates.dt.date.nunique()

    # Average holding period
    acq_col = find_column(cg_df, ["Date Acquired"], None)
    sell_col = find_column(cg_df, ["Date Sold"], None)
    avg_hold = 0
    if acq_col and sell_col and acq_col in cg_df.columns and sell_col in cg_df.columns:
        acq_dates = pd.to_datetime(cg_df[acq_col], errors="coerce", format="mixed")
        sell_dates = pd.to_datetime(cg_df[sell_col], errors="coerce", format="mixed")
        hold_days = (sell_dates - acq_dates).dt.days.dropna()
        avg_hold = round(hold_days.mean(), 1) if len(hold_days) > 0 else 0

    tpd = round(total_trades / max(unique_days, 1), 1)

    if total_trades > 500 and unique_days > 100 and avg_hold < 30:
        assessment = "Strong Trader Indicators"
    elif total_trades > 200 and unique_days > 50:
        assessment = "Possible Trader Status"
    else:
        assessment = "Likely Investor"

    metrics = [
        ("Total Disposal Events", f"{total_trades:,}"),
        ("Unique Trading Days", str(unique_days)),
        ("Avg Holding Period", f"{avg_hold} days"),
        ("Trades per Active Day", str(tpd)),
        ("Assessment", assessment),
    ]

    return {
        "total_trades": total_trades, "unique_trading_days": unique_days,
        "avg_holding_days": avg_hold, "trades_per_active_day": tpd,
        "assessment": assessment, "metrics": metrics,
    }


def compute_capital_loss_carryforward(cg_summary):
    """Calculate capital loss carryforward if net losses exceed $3K limit."""
    net = cg_summary.get("total_gain_loss", 0)
    if net >= 0:
        return {"net_loss": 0, "deductible_this_year": 0, "carryforward": 0,
                "note": f"Net capital gain of ${net:,.2f}. No carryforward applicable."}
    abs_loss = abs(net)
    deductible = min(3000, abs_loss)
    carry = max(0, abs_loss - 3000)
    return {
        "net_loss": round(abs_loss, 2), "deductible_this_year": round(deductible, 2),
        "carryforward": round(carry, 2),
        "note": f"Net capital loss: ${abs_loss:,.2f}. Deductible this year: ${deductible:,.2f} "
                f"(§1211 limit). Carryforward to future years: ${carry:,.2f}.",
    }


# ═══════════════════════════════════════════════════════════════════════════════
# DYNAMIC REPORT TEXT GENERATORS
# ═══════════════════════════════════════════════════════════════════════════════

def generate_executive_summary(cg, inc, hold, unrev, stable, cost_anom, desc,
                                exp, monthly, f8949, fbar, trader, loss_carry, tax_year):
    """Generate dynamic executive summary narrative."""
    lines = [
        f"COMPREHENSIVE US CPA CRYPTO TAX WORKPAPER — TAX YEAR {tax_year}",
        "",
        "This workpaper provides a data-driven audit and analysis of digital asset activity.",
        "Enhanced v4.0 includes automated validation across 13 analysis modules.",
        "",
        "KEY METRICS:",
        f"  Net Realized Capital Gain/(Loss): ${cg.get('total_gain_loss', 0):,.2f}",
        f"    Short-Term: ${cg.get('short_term_gain_loss', 0):,.2f} ({cg.get('short_term_count', 0):,} events)",
        f"    Long-Term:  ${cg.get('long_term_gain_loss', 0):,.2f} ({cg.get('long_term_count', 0):,} events)",
        f"  Ordinary Income: ${inc.get('total_income', 0):,.2f}",
        f"  Holdings: Cost ${hold.get('total_cost', 0):,.2f} | Value ${hold.get('total_value', 0):,.2f}",
        f"  Total Expenses/Fees: ${exp.get('total_expenses', 0):,.2f}",
        "",
    ]

    # Flags
    sc = stable.get("flagged_count", 0)
    ca = cost_anom.get("total_anomalies", 0)
    ur = unrev.get("total_unreviewed", 0)
    hp = len(desc.get("high_priority_examples", pd.DataFrame()))

    if sc > 0:
        lines.append(f"  ⚠  STABLECOIN: {sc} flagged disposals with material deviation.")
    else:
        lines.append("  ✓  Stablecoin disposals within tolerance.")
    if ca > 0:
        lines.append(f"  ⚠  COST BASIS: {cost_anom.get('missing_cost_count', 0)} missing + {cost_anom.get('zero_proceeds_count', 0)} zero-proceeds anomalies.")
    else:
        lines.append("  ✓  Cost basis integrity: no anomalies.")
    if ur > 0:
        lines.append(f"  ⚠  UNREVIEWED: {ur} deposit/withdrawal transactions need classification.")
    else:
        lines.append("  ✓  All deposits/withdrawals properly labeled.")
    if hp > 0:
        lines.append(f"  ⚠  DESCRIPTION INTEL: {hp} high-priority items (hacks/gifts/etc).")

    lc = loss_carry.get("carryforward", 0)
    if lc > 0:
        lines.append(f"  ℹ  LOSS CARRYFORWARD: ${lc:,.2f} carrying to future years.")

    f8 = f8949.get("overall_score", 0)
    if f8 > 0:
        lines.append(f"  {'✓' if f8 >= 95 else '⚠'}  FORM 8949 READINESS: {f8}%")

    lines.extend(["", "ASSESSMENT: Workpaper is audit-ready once flagged items are addressed."])
    return "\n".join(lines)


def get_audit_findings(cg, inc, hold, unrev, stable, cost_anom, desc,
                        exp, f8949, fbar, trader, loss_carry, tax_year):
    """Generate audit checkpoint findings."""
    findings = []
    n = 0

    def add(cat, check, status, finding, impact, rec):
        nonlocal n
        n += 1
        findings.append({"#": n, "Category": cat, "Checkpoint": check,
                          "Status": status, "Finding": finding,
                          "Impact": impact, "Recommendation": rec})

    add("Data Completeness", "Reports imported and reconciled",
        "Pass" if cg.get("total_events", 0) > 0 else "Review",
        f"{cg.get('total_events', 0):,} CG events + ${inc.get('total_income', 0):,.2f} income.",
        "-", "Verify all wallets/exchanges are included.")

    sc = stable.get("flagged_count", 0)
    add("Stablecoin Validation", "Minimal G/L on pegged assets",
        "Exception" if sc > 0 else "Pass",
        stable.get("summary_note", "Complete."),
        "Data errors or depeg events." if sc > 0 else "-",
        "Review flagged stablecoin disposals." if sc > 0 else "None required.")

    ca = cost_anom.get("total_anomalies", 0)
    add("Cost Basis Integrity", "Complete cost basis and no unexplained full losses",
        "Exception" if ca > 5 else ("Review" if ca > 0 else "Pass"),
        f"{cost_anom.get('missing_cost_count', 0)} missing cost + {cost_anom.get('zero_proceeds_count', 0)} zero-proceeds.",
        "Incorrect G/L reporting." if ca > 0 else "-",
        "Reconcile acquisition history." if ca > 0 else "None required.")

    ur = unrev.get("total_unreviewed", 0)
    add("Unreviewed Transactions", "All deposits/withdrawals properly tagged",
        "Exception" if ur > 10 else ("Review" if ur > 0 else "Pass"),
        f"{ur} unreviewed. Deposits: {unrev.get('unreviewed_deposits', 0)}, Withdrawals: {unrev.get('unreviewed_withdrawals', 0)}.",
        "Hidden income or missing dispositions." if ur > 0 else "-",
        "Classify all blank-Tag transactions." if ur > 0 else "None required.")

    di = desc.get("total_with_desc", 0)
    hp = len(desc.get("high_priority_examples", pd.DataFrame()))
    add("Description Intelligence", "Descriptions analyzed for tax patterns",
        "Review" if hp > 0 else "Pass",
        f"{di:,} classified. {hp} high-priority items.",
        "Mischaracterization risk." if hp > 0 else "-",
        "Review Description Intelligence sheet." if hp > 0 else "None required.")

    add("Income Characterization", "Rewards/Airdrops isolated from CG",
        "Pass",
        f"${inc.get('total_income', 0):,.2f} ordinary income separated.",
        f"${inc.get('total_income', 0):,.2f} → Schedule 1.",
        "Confirm FMV documentation for material airdrops.")

    add("Expenses & Fees", "Fee treatment consistent",
        "Pass" if exp.get("total_expenses", 0) > 0 else "Review",
        f"${exp.get('total_expenses', 0):,.2f} across {exp.get('event_count', 0):,} events.",
        "Fee allocation affects net proceeds." if exp.get("total_expenses", 0) > 0 else "No expense data.",
        "Verify fees added to cost basis or properly expensed.")

    f8 = f8949.get("overall_score", 0)
    add("Form 8949 Readiness", "All required fields populated",
        "Pass" if f8 >= 95 else ("Review" if f8 >= 80 else "Exception"),
        f"Overall readiness: {f8}%.",
        "Incomplete 8949 data." if f8 < 95 else "-",
        "Address incomplete fields before filing." if f8 < 95 else "Ready for filing.")

    add("FBAR / Foreign Accounts", "Non-US exchange identification",
        "Review" if fbar.get("foreign_wallets") else "Pass",
        f"{len(fbar.get('foreign_wallets', []))} potentially non-US wallets.",
        "FBAR/8938 filing may be required." if fbar.get("foreign_wallets") else "-",
        "Review foreign wallet list and assess reporting obligations.")

    add("Trader Status (§475)", "Trading pattern assessment",
        "Review" if trader.get("assessment") == "Strong Trader Indicators" else "Pass",
        f"{trader.get('assessment', 'N/A')}. {trader.get('total_trades', 0):,} trades, {trader.get('unique_trading_days', 0)} active days.",
        "MTM election implications." if "Trader" in trader.get("assessment", "") else "-",
        "Evaluate §475(f) election." if "Trader" in trader.get("assessment", "") else "Investor treatment appropriate.")

    lc = loss_carry.get("carryforward", 0)
    add("Capital Loss Carryforward", "$3K annual deduction limit",
        "Review" if lc > 0 else "Pass",
        loss_carry.get("note", "N/A"),
        f"${lc:,.2f} carries forward." if lc > 0 else "-",
        "Track carryforward for future years." if lc > 0 else "No carryforward needed.")

    return findings


def get_recommendations(unrev, stable, cost_anom, desc, exp, f8949,
                         fbar, trader, loss_carry, inc, cg):
    """Generate prioritized recommendations."""
    recs = []

    if stable.get("flagged_count", 0) > 0:
        recs.append({"Priority": "High", "Area": "Stablecoin Validation",
                      "Recommendation": f"Review {stable['flagged_count']} flagged stablecoin disposals.",
                      "Rationale": "Material deviations indicate data quality issues."})

    if cost_anom.get("total_anomalies", 0) > 0:
        recs.append({"Priority": "High", "Area": "Cost Basis Anomalies",
                      "Recommendation": f"Address {cost_anom.get('missing_cost_count', 0)} missing-cost and {cost_anom.get('zero_proceeds_count', 0)} zero-proceeds items.",
                      "Rationale": "Missing basis → incorrect G/L. Full losses require substantiation."})

    if unrev.get("total_unreviewed", 0) > 0:
        recs.append({"Priority": "High", "Area": "Unreviewed Transactions",
                      "Recommendation": f"Classify all {unrev['total_unreviewed']} unreviewed transactions.",
                      "Rationale": "Unreviewed deposits risk unreported income; withdrawals risk missing dispositions."})

    hp = len(desc.get("high_priority_examples", pd.DataFrame()))
    if hp > 0:
        recs.append({"Priority": "High", "Area": "Description Intelligence",
                      "Recommendation": f"Review {hp} high-priority description items (hacks, gifts, etc).",
                      "Rationale": "Potential mischaracterization of income vs capital vs non-taxable."})

    recs.append({"Priority": "High", "Area": "1099-DA Reconciliation",
                  "Recommendation": "Reconcile broker 1099-DA forms to CG report when available.",
                  "Rationale": "IRS information matching is expanding for digital assets."})

    if f8949.get("overall_score", 0) < 95:
        recs.append({"Priority": "High", "Area": "Form 8949 Readiness",
                      "Recommendation": f"Address incomplete fields (current score: {f8949['overall_score']}%).",
                      "Rationale": "Incomplete data blocks accurate tax return preparation."})

    if fbar.get("foreign_wallets"):
        recs.append({"Priority": "Medium", "Area": "Foreign Account Reporting",
                      "Recommendation": f"Assess FBAR/8938 obligations for {len(fbar['foreign_wallets'])} non-US wallets.",
                      "Rationale": "Penalties for non-filing can be severe."})

    if loss_carry.get("carryforward", 0) > 0:
        recs.append({"Priority": "Medium", "Area": "Capital Loss Carryforward",
                      "Recommendation": f"Document ${loss_carry['carryforward']:,.2f} carryforward for future years.",
                      "Rationale": "Proper tracking ensures future tax benefit is not lost."})

    if inc.get("airdrops_total", 0) > 1000:
        recs.append({"Priority": "Medium", "Area": "Airdrop Documentation",
                      "Recommendation": "Document exact dominion/control dates and FMV for all material airdrops.",
                      "Rationale": "Airdrop timing and valuation are frequent IRS scrutiny areas."})

    recs.append({"Priority": "Medium", "Area": "Record Retention",
                  "Recommendation": "Archive this workpaper, Koinly CSVs, and source statements for 7+ years.",
                  "Rationale": "Supports all positions taken and provides audit defense."})

    return recs


# ═══════════════════════════════════════════════════════════════════════════════
# EXCEL WORKPAPER GENERATOR — 14 PROFESSIONAL SHEETS
# ═══════════════════════════════════════════════════════════════════════════════

def _write_table(ws, start_row, headers, data_rows, col_formats=None):
    """Write a formatted Excel table. Returns next available row."""
    col_formats = col_formats or {}
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=start_row, column=c, value=h)
        cell.font, cell.fill, cell.border = WHITE_FONT, HEADER_FILL, THIN_BORDER
        cell.alignment = Alignment(wrap_text=True, horizontal="center")

    for r_idx, row_data in enumerate(data_rows, start=start_row + 1):
        for c_idx, val in enumerate(row_data, 1):
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            cell.font, cell.border = NORMAL_FONT, THIN_BORDER
            if c_idx in col_formats:
                cell.number_format = col_formats[c_idx]

    return start_row + len(data_rows) + 2


def _section(ws, row, title, fill=None):
    """Write section title, return next row."""
    cell = ws.cell(row=row, column=1, value=title)
    cell.font = SECTION_FONT
    if fill:
        cell.fill = fill
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=8)
    return row + 1


def _text_block(ws, row, text, font=NORMAL_FONT):
    """Write multi-line text block. Returns next row."""
    for line in text.split("\n"):
        ws.cell(row=row, column=1, value=line).font = font
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=8)
        row += 1
    return row + 1


def _set_widths(ws, widths):
    """Set column widths."""
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def generate_professional_workpaper(cg, inc, hold, unrev, stable, cost_anom, desc,
                                     exp, monthly, f8949, fbar, trader, loss_carry,
                                     findings, recs, exec_text,
                                     client_name="Client", tax_year=2025):
    """Generate the 14-sheet professional Excel workpaper."""
    wb = Workbook()

    # ── Sheet 1: Executive Summary ──
    ws = wb.active
    ws.title = "Executive Summary"
    _set_widths(ws, [90, 20, 20, 20, 20, 20, 20, 20])
    ws["A1"] = f"INTERNAL TAX WORKPAPER — CRYPTO / DIGITAL ASSET ACTIVITY (v4.0)"
    ws["A1"].font = TITLE_FONT
    ws.merge_cells("A1:H1")
    ws["A2"] = f"Tax Year {tax_year} | US Federal Income Tax | {client_name} | Generated: {datetime.now().strftime('%B %d, %Y %H:%M')}"
    ws["A2"].font = Font(name="Calibri", size=11, italic=True)
    ws.merge_cells("A2:H2")
    _text_block(ws, 4, exec_text)
    ws.cell(row=55, column=1, value="Disclaimer: This workpaper is an internal analytical tool. It does not constitute tax, legal, or accounting advice.").font = SMALL_ITALIC

    # ── Sheet 2: Key Metrics ──
    ws2 = wb.create_sheet("Key Metrics & Totals")
    _set_widths(ws2, [35, 20, 50])
    ws2["A1"] = "KEY METRICS & CROSS-REPORT RECONCILIATION"
    ws2["A1"].font = TITLE_FONT

    r = _section(ws2, 3, "CAPITAL GAINS / REALIZED P&L")
    r = _write_table(ws2, r, ["Metric", "Value", "US Tax Note"], [
        ["Total Disposal Events", cg.get("total_events", 0), "Form 8949 line items"],
        ["Net Realized Gain/(Loss)", cg.get("total_gain_loss", 0), "Schedule D"],
        ["Short-Term Events", cg.get("short_term_count", 0), "Taxed at ordinary rates"],
        ["Short-Term G/L", cg.get("short_term_gain_loss", 0), "Form 8949 Part I"],
        ["Long-Term Events", cg.get("long_term_count", 0), "Preferential rates"],
        ["Long-Term G/L", cg.get("long_term_gain_loss", 0), "Form 8949 Part II"],
    ], {2: CURRENCY_FMT})

    r = _section(ws2, r, "ORDINARY INCOME")
    r = _write_table(ws2, r, ["Metric", "Value", "US Tax Note"], [
        ["Total Ordinary Income", inc.get("total_income", 0), "Schedule 1, line 8z"],
        ["Rewards", inc.get("rewards_total", 0), "FMV at receipt"],
        ["Airdrops", inc.get("airdrops_total", 0), "Notice 2014-21"],
    ], {2: CURRENCY_FMT})

    r = _section(ws2, r, "END-OF-YEAR HOLDINGS")
    r = _write_table(ws2, r, ["Metric", "Value", "Note"], [
        ["Total Cost Basis", hold.get("total_cost", 0), "Locked-in basis"],
        ["Total Market Value", hold.get("total_value", 0), "FMV at year-end"],
        ["Unrealized G/L", hold.get("unrealized_gl", 0), "Not yet taxable"],
    ], {2: CURRENCY_FMT})

    r = _section(ws2, r, "EXPENSES & FEES")
    r = _write_table(ws2, r, ["Metric", "Value", "Note"], [
        ["Total Expenses/Fees", exp.get("total_expenses", 0), "Gas + trading fees"],
        ["Fee Events", exp.get("event_count", 0), "Individual fee transactions"],
    ], {2: CURRENCY_FMT})

    # ── Sheet 3: Top Gains & Losses ──
    ws3 = wb.create_sheet("Top Gains & Losses")
    _set_widths(ws3, [8, 30, 20, 45])
    ws3["A1"] = f"TOP CAPITAL GAIN & LOSS ASSETS ({tax_year})"
    ws3["A1"].font = TITLE_FONT

    r = _section(ws3, 3, "TOP 5 BY TOTAL CAPITAL GAIN")
    data_g = [[i+1, a, v, "Review if airdrop/reward related"] for i, (a, v) in enumerate(cg.get("top_gains", [])[:5])]
    r = _write_table(ws3, r, ["#", "Asset", "Total Gain (USD)", "Notes"], data_g, {3: CURRENCY_FMT})
    # Color gain cells
    for ri in range(r - len(data_g) - 1, r - 1):
        c = ws3.cell(row=ri, column=3)
        if c.value and isinstance(c.value, (int, float)):
            c.fill = GAIN_FILL

    r = _section(ws3, r, "TOP 5 BY TOTAL CAPITAL LOSS")
    data_l = [[i+1, a, v, "Review substantiation and character"] for i, (a, v) in enumerate(cg.get("top_losses", [])[:5])]
    r = _write_table(ws3, r, ["#", "Asset", "Total Loss (USD)", "Notes"], data_l, {3: CURRENCY_FMT})
    for ri in range(r - len(data_l) - 1, r - 1):
        c = ws3.cell(row=ri, column=3)
        if c.value and isinstance(c.value, (int, float)) and c.value < 0:
            c.fill = LOSS_FILL

    # ── Sheet 4: Top Income Assets ──
    ws4 = wb.create_sheet("Top Income Assets")
    _set_widths(ws4, [8, 30, 20, 45])
    ws4["A1"] = "TOP ORDINARY INCOME ASSETS"
    ws4["A1"].font = TITLE_FONT
    r = _section(ws4, 3, "TOP 5 BY TOTAL ORDINARY INCOME")
    data_i = [[i+1, a, v, "Ordinary income at FMV on receipt"] for i, (a, v) in enumerate(inc.get("top_income_assets", [])[:5])]
    r = _write_table(ws4, r, ["#", "Asset", "Income (USD)", "Tax Treatment"], data_i, {3: CURRENCY_FMT})
    ws4.cell(row=r, column=1, value=f"Total: ${inc.get('total_income', 0):,.2f}").font = BOLD_FONT

    # ── Sheet 5: Top Cost Basis Holdings ──
    ws5 = wb.create_sheet("Top Cost Basis Holdings")
    _set_widths(ws5, [35, 22, 18, 18, 18])
    ws5["A1"] = f"TOP ASSETS BY COST BASIS — END OF YEAR {tax_year}"
    ws5["A1"].font = TITLE_FONT
    r = _section(ws5, 3, "TOP 5 ASSETS BY COST BASIS (Highest → Lowest)")
    top_h = hold.get("top_holdings", [])
    if top_h:
        data_h = [[h["Asset"], h["Quantity"], h["Cost"], h["Value"], h["Unrealized"]] for h in top_h]
        r = _write_table(ws5, r, ["Asset", "Quantity", "Cost Basis (USD)", "Market Value (USD)", "Unrealized G/L"], data_h, {3: CURRENCY_FMT, 4: CURRENCY_FMT, 5: CURRENCY_FMT})
        # Color unrealized
        for ri in range(r - len(data_h) - 1, r - 1):
            c = ws5.cell(row=ri, column=5)
            if c.value and isinstance(c.value, (int, float)):
                c.fill = GAIN_FILL if c.value >= 0 else LOSS_FILL
    else:
        ws5.cell(row=r, column=1, value="No Holdings data — upload End-of-Year Holdings CSV for this analysis.").font = SMALL_ITALIC

    # ── Sheet 6: Expenses & Fee Analysis ──
    ws6 = wb.create_sheet("Expenses & Fees")
    _set_widths(ws6, [30, 20, 20, 20, 40])
    ws6["A1"] = "EXPENSES & FEE ANALYSIS"
    ws6["A1"].font = TITLE_FONT
    r = 3
    if exp.get("total_expenses", 0) > 0:
        r = _section(ws6, r, f"TOTAL: ${exp['total_expenses']:,.2f} across {exp['event_count']:,} events (Avg: ${exp.get('avg_fee', 0):,.4f})")
        r += 1
        if exp.get("by_type"):
            r = _section(ws6, r, "BY TYPE")
            type_data = [[t, d["total"], d["count"]] for t, d in exp["by_type"].items()]
            r = _write_table(ws6, r, ["Type", "Total (USD)", "Events"], type_data, {2: CURRENCY_FMT})
        if exp.get("by_asset_top10"):
            r = _section(ws6, r, "TOP 10 ASSETS BY FEE VOLUME")
            asset_data = [[a, v] for a, v in exp["by_asset_top10"]]
            r = _write_table(ws6, r, ["Asset", "Total Fees (USD)"], asset_data, {2: CURRENCY_FMT})
        ws6.cell(row=r+1, column=1, value="TAX NOTE: Fees may be added to cost basis (investment) or deducted (trader/business). Treatment depends on characterization.").font = SMALL_ITALIC
        ws6.merge_cells(start_row=r+1, start_column=1, end_row=r+1, end_column=5)
    else:
        ws6.cell(row=r, column=1, value="No Expenses data — upload Costs & Fees CSV for this analysis.").font = SMALL_ITALIC

    # ── Sheet 7: Monthly Breakdown ──
    ws7 = wb.create_sheet("Monthly Breakdown")
    _set_widths(ws7, [12, 12, 16, 12, 16, 12, 16, 12])
    ws7["A1"] = f"MONTHLY ACTIVITY BREAKDOWN — {tax_year}"
    ws7["A1"].font = TITLE_FONT
    if monthly:
        headers_m = ["Month", "CG Events", "CG Gain/Loss", "Inc Events", "Inc Total", "Exp Events", "Exp Total", "Tx Count"]
        data_m = [[m["month"], m["cg_events"], m["cg_gl"], m["inc_events"], m["inc_total"], m["exp_events"], m["exp_total"], m["tx_count"]] for m in monthly]
        totals = ["TOTAL"] + [sum(d[i] for d in data_m) for i in range(1, 8)]
        data_m.append(totals)
        r = _write_table(ws7, 3, headers_m, data_m, {3: CURRENCY_FMT, 5: CURRENCY_FMT, 7: CURRENCY_FMT})
        # Bold totals row
        for c in range(1, 9):
            ws7.cell(row=r - 2, column=c).font = BOLD_FONT
    else:
        ws7.cell(row=3, column=1, value="No data available for monthly breakdown.").font = SMALL_ITALIC

    # ── Sheet 8: Stablecoin Validation ──
    ws8 = wb.create_sheet("Stablecoin Validation")
    _set_widths(ws8, [18, 20, 16, 16, 16, 12])
    ws8["A1"] = "STABLECOIN DISPOSAL VALIDATION"
    ws8["A1"].font = TITLE_FONT
    ws8.cell(row=3, column=1, value=stable.get("summary_note", "")).font = BOLD_FONT
    ws8.merge_cells("A3:F3")
    flagged_df = stable.get("flagged_df", pd.DataFrame())
    if len(flagged_df) > 0:
        r = _section(ws8, 5, "FLAGGED DISPOSALS (>2% or >$100)", FLAG_FILL)
        headers_s = list(flagged_df.columns)[:6]
        data_s = [list(row)[:6] for row in flagged_df.itertuples(index=False)]
        _write_table(ws8, r, headers_s, data_s, {3: CURRENCY_FMT, 4: CURRENCY_FMT, 5: CURRENCY_FMT})
    else:
        ws8.cell(row=5, column=1, value="✓ No material deviations flagged.").font = GREEN_FONT

    # ── Sheet 9: Cost Basis Anomalies ──
    ws9 = wb.create_sheet("Cost Basis Anomalies")
    _set_widths(ws9, [18, 25, 16, 16, 16, 35])
    ws9["A1"] = "COST BASIS ANOMALY DETECTION"
    ws9["A1"].font = TITLE_FONT
    r = _section(ws9, 3, f"1. MISSING COST BASIS ({cost_anom.get('missing_cost_count', 0)} items)", REVIEW_FILL)
    mdf = cost_anom.get("missing_cost_df", pd.DataFrame())
    if len(mdf) > 0:
        h9 = list(mdf.columns)[:6]
        d9 = [[str(v)[:35] if not isinstance(v, (int, float)) else round(v, 2) for v in list(row)[:6]] for row in mdf.itertuples(index=False)]
        r = _write_table(ws9, r, h9, d9)
    else:
        ws9.cell(row=r, column=1, value="✓ None detected.").font = GREEN_FONT
        r += 2

    r = _section(ws9, r, f"2. ZERO-PROCEEDS FULL LOSSES ({cost_anom.get('zero_proceeds_count', 0)} items)", LOSS_FILL)
    zdf = cost_anom.get("zero_proceeds_df", pd.DataFrame())
    if len(zdf) > 0:
        h9z = list(zdf.columns)[:6]
        d9z = [[str(v)[:35] if not isinstance(v, (int, float)) else round(v, 2) for v in list(row)[:6]] for row in zdf.itertuples(index=False)]
        _write_table(ws9, r, h9z, d9z)
    else:
        ws9.cell(row=r, column=1, value="✓ None detected.").font = GREEN_FONT

    # ── Sheet 10: Unreviewed Transactions ──
    ws10 = wb.create_sheet("Unreviewed Transactions")
    _set_widths(ws10, [25, 12, 18, 18, 35])
    ws10["A1"] = "UNREVIEWED DEPOSIT & WITHDRAWAL TRANSACTIONS"
    ws10["A1"].font = TITLE_FONT
    r = _text_block(ws10, 3, unrev.get("exec_summary", "No data."), NORMAL_FONT)

    out_df = unrev.get("outgoing_summary", pd.DataFrame())
    if len(out_df) > 0:
        r = _section(ws10, r, f"OUTGOING WITHDRAWALS ({unrev.get('unreviewed_withdrawals', 0)} txns)")
        h10 = list(out_df.columns)[:5]
        d10 = [list(row)[:5] for row in out_df.itertuples(index=False)]
        r = _write_table(ws10, r, h10, d10)

    in_df = unrev.get("incoming_summary", pd.DataFrame())
    if len(in_df) > 0:
        r = _section(ws10, r, f"INCOMING DEPOSITS ({unrev.get('unreviewed_deposits', 0)} txns)")
        h10i = list(in_df.columns)[:5]
        d10i = [list(row)[:5] for row in in_df.itertuples(index=False)]
        _write_table(ws10, r, h10i, d10i)

    # ── Sheet 11: Description Intelligence ──
    ws11 = wb.create_sheet("Description Intelligence")
    _set_widths(ws11, [35, 10, 16, 30, 10, 50])
    ws11["A1"] = "INTELLIGENT DESCRIPTION ANALYSIS"
    ws11["A1"].font = TITLE_FONT
    ws11.cell(row=3, column=1, value=desc.get("exec_note", "")).font = SECTION_FONT
    cat_break = desc.get("category_breakdown", {})
    if cat_break:
        r = 5
        h11 = ["Category", "# Txns", "Value (USD)", "Top Assets", "Avg Conf %", "Suggested Tax Treatment"]
        d11 = []
        for cat in sorted(cat_break, key=lambda c: -cat_break[c]["count"]):
            d = cat_break[cat]
            d11.append([cat, d["count"], d["total_value_usd"], ", ".join(d["top_assets"][:3]),
                        d["avg_confidence"], d["tax"][:150]])
        r = _write_table(ws11, r, h11, d11, {3: CURRENCY_FMT})
        # Color high-priority rows
        for ri in range(r - len(d11) - 1, r - 1):
            cat_val = ws11.cell(row=ri, column=1).value or ""
            if any(kw in cat_val.lower() for kw in ["hack", "gift", "abandon", "theft", "lost"]):
                for ci in range(1, 7):
                    ws11.cell(row=ri, column=ci).fill = FLAG_FILL
            elif ws11.cell(row=ri, column=5).value and ws11.cell(row=ri, column=5).value < 50:
                for ci in range(1, 7):
                    ws11.cell(row=ri, column=ci).fill = REVIEW_FILL

    hp_df = desc.get("high_priority_examples", pd.DataFrame())
    if len(hp_df) > 0:
        r2 = r + 1 if cat_break else 5
        r2 = _section(ws11, r2, "HIGH-PRIORITY EXAMPLES", FLAG_FILL)
        h11p = list(hp_df.columns)[:6]
        d11p = [[str(v)[:50] if isinstance(v, str) else v for v in list(row)[:6]] for row in hp_df.itertuples(index=False)]
        _write_table(ws11, r2, h11p, d11p)

    # ── Sheet 12: Filing Readiness ──
    ws12 = wb.create_sheet("Filing Readiness")
    _set_widths(ws12, [30, 40, 15, 15, 40])
    ws12["A1"] = f"FILING READINESS & COMPLIANCE ({tax_year})"
    ws12["A1"].font = TITLE_FONT

    r = _section(ws12, 3, f"FORM 8949 READINESS — Overall: {f8949.get('overall_score', 0)}%")
    fc = f8949.get("field_checks", [])
    if fc:
        d12 = [[f["field"], f["description"], f"{f['populated_pct']}%", f["status"]] for f in fc]
        r = _write_table(ws12, r, ["Field", "Description", "Populated %", "Status"], d12)
        for ri in range(r - len(d12) - 1, r - 1):
            status_cell = ws12.cell(row=ri, column=4)
            if status_cell.value == "Pass": status_cell.fill = GAIN_FILL
            elif status_cell.value == "Review": status_cell.fill = REVIEW_FILL
            elif status_cell.value == "Exception": status_cell.fill = FLAG_FILL

    r = _section(ws12, r, "FBAR / FOREIGN ACCOUNT INDICATORS")
    ws12.cell(row=r, column=1, value=fbar.get("note", "No data.")).font = NORMAL_FONT
    ws12.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
    r += 1
    fw = fbar.get("foreign_wallets", [])
    if fw:
        d12f = [[w] for w in fw[:20]]
        r = _write_table(ws12, r, ["Potentially Non-US Wallet"], d12f)

    r = _section(ws12, r, "TRADER STATUS INDICATORS (§475)")
    tm = trader.get("metrics", [])
    if tm:
        d12t = [[m[0], m[1]] for m in tm]
        r = _write_table(ws12, r, ["Metric", "Value"], d12t)

    r = _section(ws12, r, "CAPITAL LOSS CARRYFORWARD")
    ws12.cell(row=r, column=1, value=loss_carry.get("note", "N/A")).font = NORMAL_FONT
    ws12.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)

    # ── Sheet 13: Audit Findings ──
    ws13 = wb.create_sheet("Audit Findings")
    _set_widths(ws13, [5, 22, 30, 10, 50, 25, 45])
    ws13["A1"] = f"US CPA AUDIT CHECKLIST — TAX YEAR {tax_year}"
    ws13["A1"].font = TITLE_FONT
    h13 = ["#", "Category", "Checkpoint", "Status", "Finding", "Impact", "Recommendation"]
    d13 = [[f["#"], f["Category"], f["Checkpoint"], f["Status"], f["Finding"], f["Impact"], f["Recommendation"]] for f in findings]
    r = _write_table(ws13, 3, h13, d13)
    for ri in range(4, 4 + len(d13)):
        ws13.row_dimensions[ri].height = 50
        for ci in range(1, 8):
            ws13.cell(row=ri, column=ci).alignment = Alignment(wrap_text=True, vertical="top")
        sc = ws13.cell(row=ri, column=4)
        if sc.value == "Pass": sc.fill = GAIN_FILL
        elif sc.value == "Review": sc.fill = REVIEW_FILL
        elif sc.value == "Exception": sc.fill = FLAG_FILL

    # ── Sheet 14: Recommendations ──
    ws14 = wb.create_sheet("Recommendations")
    _set_widths(ws14, [10, 25, 60, 50])
    ws14["A1"] = "PRIORITIZED RECOMMENDATIONS & ACTION ITEMS"
    ws14["A1"].font = TITLE_FONT
    h14 = ["Priority", "Area", "Recommendation", "Rationale"]
    d14 = [[r["Priority"], r["Area"], r["Recommendation"], r["Rationale"]] for r in recs]
    r = _write_table(ws14, 3, h14, d14)
    for ri in range(4, 4 + len(d14)):
        ws14.row_dimensions[ri].height = 55
        for ci in range(1, 5):
            ws14.cell(row=ri, column=ci).alignment = Alignment(wrap_text=True, vertical="top")
        pc = ws14.cell(row=ri, column=1)
        if pc.value == "High": pc.fill = LOSS_FILL
        elif pc.value == "Medium": pc.fill = REVIEW_FILL

    # Save
    ts = datetime.now().strftime("%Y%m%d_%H%M")
    safe = "".join(c for c in client_name if c.isalnum() or c in " -_").strip()
    fname = f"Crypto_Tax_Workpaper_{tax_year}_{safe}_v4_{ts}.xlsx"
    out = OUTPUT_DIR / fname
    wb.save(out)
    return str(out)


# ═══════════════════════════════════════════════════════════════════════════════
# CLIENT EMAIL GENERATOR
# ═══════════════════════════════════════════════════════════════════════════════

def generate_client_email(cg, inc, hold, exp, client_name="Client", tax_year=2025):
    """Generate professional client-facing email summary."""
    subject = f"{tax_year} Cryptocurrency Tax Activity Summary for {client_name}"
    lines = [
        f"Dear {client_name},",
        "",
        f"Thank you for trusting me with your {tax_year} cryptocurrency and digital asset tax analysis.",
        "",
        "Below is a summary of the key figures from your Koinly reports.",
        "",
        "═" * 70,
        f"             KEY HIGHLIGHTS — TAX YEAR {tax_year}",
        "═" * 70,
        "",
        "📈  CAPITAL GAINS & LOSSES",
        f"  Net Realized Capital Gain/(Loss): ${cg.get('total_gain_loss', 0):,.2f}",
        f"    Short-term (≤1 year): ${cg.get('short_term_gain_loss', 0):,.2f}  (ordinary rates)",
        f"    Long-term (>1 year):  ${cg.get('long_term_gain_loss', 0):,.2f}  (preferential rates)",
        f"  Total disposal events: {cg.get('total_events', 0):,}",
        "",
        "💰  ORDINARY INCOME",
        f"  Total: ${inc.get('total_income', 0):,.2f}",
        f"    Rewards: ${inc.get('rewards_total', 0):,.2f}  |  Airdrops: ${inc.get('airdrops_total', 0):,.2f}",
        "",
        "🏆  TOP 5 GAINS",
    ]
    for i, (a, v) in enumerate(cg.get("top_gains", [])[:5], 1):
        lines.append(f"  {i}. {a}: +${v:,.2f}")
    if not cg.get("top_gains"):
        lines.append("  No material gains.")

    lines.extend(["", "📉  TOP 5 LOSSES"])
    for i, (a, v) in enumerate(cg.get("top_losses", [])[:5], 1):
        lines.append(f"  {i}. {a}: ${v:,.2f}")
    if not cg.get("top_losses"):
        lines.append("  No material losses.")

    lines.extend(["", "💼  TOP 5 HOLDINGS BY COST BASIS"])
    top_h = hold.get("top_holdings", [])
    if top_h:
        lines.append(f"  {'Asset':<20} {'Cost Basis':>14} {'Market Value':>14} {'Unrealized':>14}")
        lines.append("  " + "─" * 64)
        for h in top_h:
            lines.append(f"  {h['Asset'][:20]:<20} ${h['Cost']:>12,.2f} ${h['Value']:>12,.2f} ${h['Unrealized']:>12,.2f}")
    else:
        lines.append("  No holdings data available.")

    if exp.get("total_expenses", 0) > 0:
        lines.extend(["", f"💸  TOTAL EXPENSES/FEES: ${exp['total_expenses']:,.2f}"])

    lines.extend([
        "", "═" * 70, "",
        "📌  IMPORTANT NOTES",
        "  • Fees and gas costs are factored into cost basis and proceeds.",
        "  • Automated validation (stablecoin, cost basis, unreviewed) was performed.",
        "  • The detailed workpaper is available for full audit-level detail.",
        "",
        "✅  NEXT STEPS",
        "  • Ready to prepare Form 8949/Schedule D? Let me know.",
        "  • Missing wallets or 1099-DA forms? Send them over.",
        "  • Questions about specific transactions? Happy to clarify.",
        "",
        "Thank you for the opportunity to assist with your crypto tax matters.",
        "",
        "Warm regards,",
        "",
        "Chirag Kotadiya, CA",
        "Chartered Accountant | Crypto Tax & Digital Asset Specialist",
        "",
        "P.S. This summary is for information and records. It does not constitute formal tax, legal, or accounting advice.",
    ])

    return subject, "\n".join(lines)


# ═══════════════════════════════════════════════════════════════════════════════
# MODERN GUI APPLICATION (CustomTkinter)
# ═══════════════════════════════════════════════════════════════════════════════

class KoinlyAnalyzerApp:
    """Professional CustomTkinter GUI for the Koinly Crypto Tax Analyzer."""

    FILE_SLOTS = [
        ("Capital Gains Report", "capital_gains", "📊"),
        ("Income Report", "income", "💰"),
        ("End-of-Year Holdings", "holdings", "📋"),
        ("Transaction History", "transactions", "📜"),
        ("Expenses / Fees Report", "expenses", "💸"),
        ("Other Gains / Perps", "other_gains", "📈"),
    ]

    def __init__(self, root):
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry("1100x870")
        self.root.minsize(1000, 750)

        self.files = {key: ctk.StringVar() for _, key, _ in self.FILE_SLOTS}
        self.client_name = ctk.StringVar(value="")
        self.tax_year_var = ctk.StringVar(value="Auto-detect")
        self.status_labels = {}

        self._build_ui()

    def _build_ui(self):
        # ── Header ──
        header = ctk.CTkFrame(self.root, fg_color="#1e3a5f", corner_radius=0, height=70)
        header.pack(fill="x")
        header.pack_propagate(False)

        title_frame = ctk.CTkFrame(header, fg_color="transparent")
        title_frame.pack(fill="x", padx=20, pady=12)

        ctk.CTkLabel(title_frame, text="⬡  KOINLY CRYPTO TAX ANALYZER",
                     font=ctk.CTkFont(family="Segoe UI", size=20, weight="bold"),
                     text_color="white").pack(side="left")
        ctk.CTkLabel(title_frame, text="Professional US CPA Workpaper Generator",
                     font=ctk.CTkFont(family="Segoe UI", size=12),
                     text_color="#94a3b8").pack(side="left", padx=15)
        ctk.CTkLabel(title_frame, text=f"v{VERSION}",
                     font=ctk.CTkFont(family="Segoe UI", size=11),
                     text_color="#64748b").pack(side="right")

        # ── Main scrollable area ──
        main = ctk.CTkScrollableFrame(self.root, fg_color="#f8fafc")
        main.pack(fill="both", expand=True, padx=0, pady=0)

        # ── Client Info ──
        info_frame = ctk.CTkFrame(main, fg_color="white", corner_radius=10)
        info_frame.pack(fill="x", padx=20, pady=(15, 5))

        row1 = ctk.CTkFrame(info_frame, fg_color="transparent")
        row1.pack(fill="x", padx=15, pady=10)

        ctk.CTkLabel(row1, text="Client Name:", font=ctk.CTkFont(size=13, weight="bold")).pack(side="left")
        ctk.CTkEntry(row1, textvariable=self.client_name, width=280,
                     placeholder_text="Enter client name",
                     font=ctk.CTkFont(size=13)).pack(side="left", padx=10)

        ctk.CTkLabel(row1, text="Tax Year:", font=ctk.CTkFont(size=13, weight="bold")).pack(side="left", padx=(20, 0))
        ctk.CTkEntry(row1, textvariable=self.tax_year_var, width=120,
                     font=ctk.CTkFont(size=13)).pack(side="left", padx=10)

        # ── Info Banner ──
        banner = ctk.CTkFrame(main, fg_color="#eff6ff", corner_radius=10, border_width=1,
                              border_color="#bfdbfe")
        banner.pack(fill="x", padx=20, pady=8)
        ctk.CTkLabel(banner, text="ℹ️  All files are optional. Upload all reports for the most complete analysis.",
                     font=ctk.CTkFont(size=12), text_color="#1e40af",
                     wraplength=900, justify="left").pack(padx=15, pady=10)

        # ── File Upload Section ──
        upload_frame = ctk.CTkFrame(main, fg_color="white", corner_radius=10)
        upload_frame.pack(fill="x", padx=20, pady=5)

        ctk.CTkLabel(upload_frame, text="Upload Koinly Reports (CSV)",
                     font=ctk.CTkFont(size=14, weight="bold"),
                     text_color="#1e3a5f").pack(anchor="w", padx=15, pady=(10, 5))

        for label, key, icon in self.FILE_SLOTS:
            row = ctk.CTkFrame(upload_frame, fg_color="transparent")
            row.pack(fill="x", padx=15, pady=3)

            ctk.CTkLabel(row, text=f"{icon}  {label}", width=280,
                         font=ctk.CTkFont(size=12), anchor="w").pack(side="left")
            ctk.CTkEntry(row, textvariable=self.files[key], width=380,
                         font=ctk.CTkFont(size=11),
                         placeholder_text="No file selected").pack(side="left", padx=8)
            ctk.CTkButton(row, text="Browse", width=80, height=28,
                          fg_color="#3b82f6", hover_color="#2563eb",
                          font=ctk.CTkFont(size=11),
                          command=lambda k=key, l=label: self._browse(k, l)).pack(side="left")

            status = ctk.CTkLabel(row, text="", width=30, font=ctk.CTkFont(size=14))
            status.pack(side="left", padx=5)
            self.status_labels[key] = status

        ctk.CTkFrame(upload_frame, fg_color="transparent", height=8).pack()

        # ── Action Buttons ──
        action_frame = ctk.CTkFrame(main, fg_color="white", corner_radius=10)
        action_frame.pack(fill="x", padx=20, pady=5)

        btn_row = ctk.CTkFrame(action_frame, fg_color="transparent")
        btn_row.pack(fill="x", padx=15, pady=12)

        ctk.CTkButton(btn_row, text="▶  RUN FULL ANALYSIS & GENERATE WORKPAPER",
                      font=ctk.CTkFont(size=14, weight="bold"), height=45,
                      fg_color="#16a34a", hover_color="#15803d",
                      command=self._run_threaded).pack(side="left", padx=(0, 10))
        ctk.CTkButton(btn_row, text="Clear All", width=100, height=45,
                      fg_color="#6b7280", hover_color="#4b5563",
                      command=self._clear_all).pack(side="left")

        self.progress = ctk.CTkProgressBar(action_frame, width=500, height=10,
                                           progress_color="#3b82f6")
        self.progress.pack(padx=15, pady=(0, 12))
        self.progress.set(0)

        self.progress_label = ctk.CTkLabel(action_frame, text="Ready",
                                           font=ctk.CTkFont(size=11),
                                           text_color="#64748b")
        self.progress_label.pack(pady=(0, 8))

        # ── Log Area ──
        log_frame = ctk.CTkFrame(main, fg_color="white", corner_radius=10)
        log_frame.pack(fill="x", padx=20, pady=(5, 15))

        ctk.CTkLabel(log_frame, text="📝  Analysis Log",
                     font=ctk.CTkFont(size=13, weight="bold"),
                     text_color="#1e3a5f").pack(anchor="w", padx=15, pady=(10, 5))

        self.log_text = ctk.CTkTextbox(log_frame, height=200,
                                       font=ctk.CTkFont(family="Consolas", size=11),
                                       fg_color="#f1f5f9", text_color="#334155")
        self.log_text.pack(fill="x", padx=15, pady=(0, 12))

        # ── Footer ──
        footer = ctk.CTkFrame(self.root, fg_color="#f1f5f9", corner_radius=0, height=30)
        footer.pack(fill="x", side="bottom")
        ctk.CTkLabel(footer, text=f"Output: {OUTPUT_DIR}",
                     font=ctk.CTkFont(size=10), text_color="#64748b").pack(side="left", padx=10)

    def _browse(self, key, label):
        path = filedialog.askopenfilename(title=f"Select {label}", filetypes=[("CSV", "*.csv")])
        if path:
            self.files[key].set(path)
            self.status_labels[key].configure(text="✅")
            self._log(f"Loaded: {label} → {Path(path).name}")

    def _log(self, msg):
        ts = datetime.now().strftime("%H:%M:%S")
        self.log_text.insert("end", f"[{ts}] {msg}\n")
        self.log_text.see("end")
        self.root.update_idletasks()

    def _update_progress(self, value, label=""):
        self.progress.set(value)
        if label:
            self.progress_label.configure(text=label)
        self.root.update_idletasks()

    def _clear_all(self):
        for v in self.files.values():
            v.set("")
        for s in self.status_labels.values():
            s.configure(text="")
        self.log_text.delete("1.0", "end")
        self.progress.set(0)
        self.progress_label.configure(text="Ready")
        self.client_name.set("")
        self.tax_year_var.set("Auto-detect")

    def _run_threaded(self):
        threading.Thread(target=self._run_analysis, daemon=True).start()

    def _run_analysis(self):
        try:
            if not any(v.get() for v in self.files.values()):
                messagebox.showwarning("No Files", "Please upload at least one Koinly CSV report.")
                return

            self._update_progress(0.02, "Starting analysis...")
            self._log("═══ Koinly Crypto Tax Analyzer v4.0 ═══")

            client = self.client_name.get().strip() or "Client"

            # ── Load available files ──
            cg_df = inc_df = hold_df = tx_df = exp_df = None
            loaded_dfs = []

            if self.files["capital_gains"].get():
                self._log("Loading Capital Gains...")
                cg_df = load_koinly_csv(self.files["capital_gains"].get())
                loaded_dfs.append(cg_df)
                self._log(f"  → {len(cg_df):,} rows loaded")

            self._update_progress(0.1, "Loading files...")

            if self.files["income"].get():
                self._log("Loading Income Report...")
                inc_df = load_koinly_csv(self.files["income"].get())
                loaded_dfs.append(inc_df)
                self._log(f"  → {len(inc_df):,} rows loaded")

            if self.files["holdings"].get():
                self._log("Loading Holdings Report...")
                hold_df = load_koinly_csv(self.files["holdings"].get())
                loaded_dfs.append(hold_df)
                self._log(f"  → {len(hold_df):,} rows, Columns: {list(hold_df.columns)}")

            self._update_progress(0.2, "Loading files...")

            if self.files["transactions"].get():
                self._log("Loading Transaction History...")
                tx_df = load_koinly_csv(self.files["transactions"].get())
                loaded_dfs.append(tx_df)
                self._log(f"  → {len(tx_df):,} rows loaded")

            if self.files["expenses"].get():
                self._log("Loading Expenses/Fees...")
                exp_df = load_koinly_csv(self.files["expenses"].get())
                loaded_dfs.append(exp_df)
                self._log(f"  → {len(exp_df):,} rows loaded")

            self._update_progress(0.3, "Detecting tax year...")

            # ── Auto-detect tax year ──
            ty_input = self.tax_year_var.get().strip()
            if ty_input.isdigit() and 2000 <= int(ty_input) <= 2100:
                tax_year = int(ty_input)
                self._log(f"Tax Year (manual): {tax_year}")
            else:
                tax_year = detect_tax_year(*loaded_dfs)
                self._log(f"Tax Year (auto-detected): {tax_year}")
                self.tax_year_var.set(str(tax_year))

            # ── Run analyses ──
            self._update_progress(0.35, "Analyzing Capital Gains...")
            cg = compute_capital_gains_summary(cg_df)
            self._log(f"CG: {cg['total_events']:,} events, Net P&L: ${cg['total_gain_loss']:,.2f}")
            self._log(f"  ST: {cg['short_term_count']:,} events (${cg['short_term_gain_loss']:,.2f}) | LT: {cg['long_term_count']:,} events (${cg['long_term_gain_loss']:,.2f})")

            self._update_progress(0.4, "Analyzing Income...")
            inc = compute_income_summary(inc_df)
            self._log(f"Income: ${inc['total_income']:,.2f} (Rewards: ${inc['rewards_total']:,.2f}, Airdrops: ${inc['airdrops_total']:,.2f})")

            self._update_progress(0.45, "Analyzing Holdings...")
            hold = compute_holdings_summary(hold_df)
            self._log(f"Holdings: Cost ${hold['total_cost']:,.2f} | Value ${hold['total_value']:,.2f}")
            if hold["top_holdings"]:
                self._log(f"  Top holding: {hold['top_holdings'][0]['Asset']} (${hold['top_holdings'][0]['Cost']:,.2f})")

            self._update_progress(0.5, "Stablecoin validation...")
            stable = analyze_stablecoin_disposals(cg_df, cg.get("cols", {}))
            self._log(f"Stablecoin: {stable.get('total_stable_disposals', 0)} disposals, {stable.get('flagged_count', 0)} flagged")

            self._update_progress(0.55, "Cost basis anomalies...")
            cost_anom = analyze_cost_basis_anomalies(cg_df, cg.get("cols", {}))
            self._log(f"Cost Basis: {cost_anom.get('total_anomalies', 0)} anomalies (missing: {cost_anom.get('missing_cost_count', 0)}, zero: {cost_anom.get('zero_proceeds_count', 0)})")

            self._update_progress(0.6, "Unreviewed transactions...")
            unrev = analyze_unreviewed_transactions(tx_df)
            self._log(f"Unreviewed: {unrev['total_unreviewed']} (Dep: {unrev['unreviewed_deposits']}, Wth: {unrev['unreviewed_withdrawals']})")

            self._update_progress(0.65, "Description intelligence...")
            desc = analyze_description_intelligence(tx_df)
            self._log(f"Description: {desc['total_with_desc']:,} classified into {len(desc.get('category_breakdown', {}))} categories")

            self._update_progress(0.7, "Analyzing expenses...")
            expenses = analyze_expenses(exp_df)
            self._log(f"Expenses: ${expenses['total_expenses']:,.2f} across {expenses['event_count']:,} events")

            self._update_progress(0.75, "Monthly breakdown...")
            monthly = analyze_monthly_breakdown(cg_df, inc_df, tx_df, exp_df, tax_year)

            self._update_progress(0.78, "Form 8949 readiness...")
            f8949 = assess_form_8949_readiness(cg_df, cg.get("cols", {}))
            self._log(f"Form 8949 readiness: {f8949.get('overall_score', 0)}%")

            self._update_progress(0.8, "FBAR indicators...")
            fbar_data = detect_fbar_indicators(tx_df, hold_df)
            self._log(f"FBAR: {len(fbar_data.get('foreign_wallets', []))} potentially non-US wallets")

            self._update_progress(0.82, "Trader status...")
            trader = analyze_trader_status(cg_df, tx_df, tax_year)
            self._log(f"Trader Status: {trader['assessment']}")

            self._update_progress(0.85, "Capital loss carryforward...")
            loss_carry = compute_capital_loss_carryforward(cg)
            if loss_carry["carryforward"] > 0:
                self._log(f"Loss Carryforward: ${loss_carry['carryforward']:,.2f}")

            # ── Generate reports ──
            self._update_progress(0.88, "Generating audit findings...")
            exec_text = generate_executive_summary(cg, inc, hold, unrev, stable, cost_anom, desc,
                                                    expenses, monthly, f8949, fbar_data, trader, loss_carry, tax_year)
            findings = get_audit_findings(cg, inc, hold, unrev, stable, cost_anom, desc,
                                           expenses, f8949, fbar_data, trader, loss_carry, tax_year)
            recs = get_recommendations(unrev, stable, cost_anom, desc, expenses, f8949,
                                        fbar_data, trader, loss_carry, inc, cg)

            self._update_progress(0.92, "Writing Excel workpaper (14 sheets)...")
            self._log("Generating 14-sheet professional workpaper...")
            xlsx_path = generate_professional_workpaper(
                cg, inc, hold, unrev, stable, cost_anom, desc, expenses, monthly,
                f8949, fbar_data, trader, loss_carry, findings, recs, exec_text,
                client_name=client, tax_year=tax_year
            )
            self._log(f"✅ Workpaper: {xlsx_path}")

            self._update_progress(0.96, "Writing client email...")
            subject, email_body = generate_client_email(cg, inc, hold, expenses, client, tax_year)
            safe = "".join(c for c in client if c.isalnum() or c in " -_").strip()
            email_path = OUTPUT_DIR / f"Client_Email_{tax_year}_{safe}_v4_{datetime.now().strftime('%Y%m%d_%H%M')}.txt"
            with open(email_path, "w", encoding="utf-8") as f:
                f.write(f"Subject: {subject}\n\n{email_body}")
            self._log(f"✅ Client Email: {email_path}")

            self._update_progress(1.0, "✅ Analysis complete!")
            self._log("")
            self._log("═══ ANALYSIS COMPLETE ═══")
            self._log(f"Sheets: Executive Summary, Key Metrics, Top Gains/Losses, Top Income,")
            self._log(f"  Top Holdings, Expenses, Monthly, Stablecoin, Cost Basis, Unreviewed,")
            self._log(f"  Description Intel, Filing Readiness, Audit Findings, Recommendations")

            messagebox.showinfo("Success",
                f"Analysis complete!\n\n"
                f"Workpaper (14 sheets):\n{xlsx_path}\n\n"
                f"Client Email Draft:\n{email_path}")

        except Exception as e:
            self._log(f"ERROR: {e}")
            self._update_progress(0, f"Error: {str(e)[:60]}")
            messagebox.showerror("Error", str(e))


# ═══════════════════════════════════════════════════════════════════════════════
# MAIN
# ═══════════════════════════════════════════════════════════════════════════════

if __name__ == "__main__":
    ctk.set_appearance_mode("Light")
    ctk.set_default_color_theme("blue")

    app = ctk.CTk()
    analyzer = KoinlyAnalyzerApp(app)
    app.mainloop()
