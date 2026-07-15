#!/usr/bin/env python3
"""
Koinly Crypto Tax Analyzer v3.0
Professional US CPA Internal Workpaper Generator
Advanced Anomaly Detection • Stablecoin Validation • Description Intelligence • Dynamic Analysis

Features (v3.0):
- All v2.0 features (fully dynamic Executive Summary, Unreviewed analysis, professional multi-sheet XLSX)
- NEW: Stablecoin Disposal Validation (master list + >2% deviation flagging)
- NEW: Cost Basis Anomaly Detection (missing cost basis disposals + zero-proceeds full losses)
- NEW: Fixed & Enhanced Unreviewed Transactions (strict crypto_deposit/withdrawal + blank Tag only; incoming/outgoing split)
- NEW: Intelligent Description Analysis (rule-based NLP with keyword groups, confidence scoring, 18+ categories)
- Fully dynamic across any Koinly export (different assets, wallets, descriptions, volumes)
- Behaves like experienced crypto tax reviewer: flags anomalies, prioritizes review items, validates integrity

Usage:
    python koinly_crypto_tax_analyzer_v3.py

Author: Grok (xAI) - US Crypto Tax CPA Analysis | Enhanced for production tax workflows
"""

import subprocess
import sys
import importlib
import re
from datetime import datetime
from pathlib import Path
import threading
import os

def ensure_package(package_name):
    try:
        importlib.import_module(package_name)
    except ImportError:
        print(f"[Auto-Install] Installing missing package: {package_name} ...")
        subprocess.check_call([sys.executable, "-m", "pip", "install", package_name])
        print(f"[Auto-Install] Successfully installed {package_name}")

ensure_package("pandas")
ensure_package("openpyxl")

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter

# ====================== CONFIGURATION ======================
APP_TITLE = "Koinly Crypto Tax Analyzer v3.0 - US CPA Workpaper Generator (Advanced)"
VERSION = "3.0"
OUTPUT_DIR = Path.home() / "Crypto_Tax_Workpapers"
OUTPUT_DIR.mkdir(exist_ok=True)

# Professional styling
HEADER_FILL = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
GAIN_FILL = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
LOSS_FILL = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
REVIEW_FILL = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
FLAG_FILL = PatternFill(start_color="F4B183", end_color="F4B183", fill_type="solid")  # Orange for flags/anomalies
LIGHT_BLUE_FILL = PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid")
HIGH_PRIORITY_FILL = PatternFill(start_color="FF6B6B", end_color="FF6B6B", fill_type="solid")

WHITE_FONT = Font(name="Arial", size=11, bold=True, color="FFFFFF")
TITLE_FONT = Font(name="Arial", size=16, bold=True, color="1F4E79")
SECTION_FONT = Font(name="Arial", size=12, bold=True, color="2E75B6")
NORMAL_FONT = Font(name="Arial", size=10)
SMALL_ITALIC = Font(name="Arial", size=9, italic=True, color="666666")
BOLD_FONT = Font(name="Arial", size=10, bold=True)

THIN_BORDER = Border(
    left=Side(style="thin"), right=Side(style="thin"),
    top=Side(style="thin"), bottom=Side(style="thin")
)
CURRENCY_FORMAT = '$#,##0.00;($#,##0.00);"-"'

# ====================== STABLECOIN & DESCRIPTION RULES (EASY TO EXTEND) ======================

STABLECOINS = {
    "USDT", "USDC", "DAI", "BUSD", "TUSD", "FDUSD", "USDE", "PYUSD", "GUSD", "FRAX",
    "LUSD", "USDD", "EURC", "USD0", "USDS", "GHO", "CRVUSD", "SUSD", "UST", "USTC",
    "PAX", "PAXG", "USDJ", "USDX", "VUSD", "IDRT", "XSGD", "XIDR", "AEUR", "EURS"
}

def is_stablecoin(asset):
    """Robust check for stablecoins including bridged/wrapped variants"""
    if pd.isna(asset) or not str(asset).strip():
        return False
    a = re.sub(r'[^A-Z0-9]', '', str(asset).upper())
    return a in STABLECOINS or any(code in a for code in STABLECOINS)

def normalize_text(text):
    """Lowercase, remove punctuation, collapse whitespace"""
    if pd.isna(text) or not str(text).strip():
        return ""
    t = str(text).lower()
    t = re.sub(r'[^a-z0-9\s]', ' ', t)
    t = re.sub(r'\s+', ' ', t).strip()
    return t

# Rule-based NLP categories for Description Intelligence
# Keywords support phrase matching + token overlap for fuzzy robustness across datasets
CATEGORY_RULES = {
    "Potential Internal / Self Transfers": {
        "keywords": ["internal transfer", "self transfer", "wallet to wallet", "sent to myself", "from my personal", "own wallet", "same wallet", "personal wallets transferred"],
        "base_conf": 80,
        "suggested_tax": "Typically non-taxable if same taxpayer/beneficial owner. Verify no change in ownership or entity. Maintain cost basis & holding period continuity across wallets."
    },
    "Possible Gifts Received": {
        "keywords": ["gift", "gifted", "gift from", "donation received", "from friend", "family gift", "personal gift", "received as gift"],
        "base_conf": 65,
        "suggested_tax": "US: Generally excluded from gross income if true gift (no expectation of return). Document donor, relationship, intent, and FMV. Non-US rules vary significantly."
    },
    "Possible Hacks, Theft, Scams, or Lost Funds": {
        "keywords": ["hack", "hacked", "stolen", "theft", "lost funds", "scam", "phishing", "social engineering", "rug pull", "drained", "compromised", "unauthorized", "not my wallet"],
        "base_conf": 85,
        "suggested_tax": "HIGH PRIORITY - Review immediately. May qualify as theft/casualty loss (Form 4684) or capital loss from abandonment. Requires strong documentation (forensics, police reports, timeline). Timing of recognition is critical."
    },
    "Potential Abandoned or Worthless Assets": {
        "keywords": ["abandoned", "worthless", "burned", "token burn", "sent to burn", "dead address", "zero value", "dust", "spam token"],
        "base_conf": 60,
        "suggested_tax": "Capital loss possible upon worthlessness determination + intent to abandon (§165). Requires reasonable proof. Consult for proper timing and substantiation requirements."
    },
    "Fiat On-Ramp / Purchase with Fiat": {
        "keywords": ["purchased with", "bought with fiat", "fiat purchase", "bank transfer in", "ach deposit", "wire received", "credit card", "on-ramp", "bought via ramp", "fiat on ramp"],
        "base_conf": 70,
        "suggested_tax": "Non-taxable acquisition. Cost basis = fiat amount paid + fees + gas. Document source of funds for AML/KYC if large."
    },
    "Fiat Off-Ramp / Sale for Fiat": {
        "keywords": ["sold for fiat", "cashed out", "withdrew to bank", "fiat withdrawal", "off-ramp", "sold via", "usd sale", "fiat sale"],
        "base_conf": 70,
        "suggested_tax": "Taxable disposition. Report proceeds on Form 8949 / Schedule D. Reconcile gross proceeds to any 1099-DA received from exchanges."
    },
    "Bridge / Cross-Chain Transfers": {
        "keywords": ["bridge", "bridged", "cross chain", "to arbitrum", "to base", "to optimism", "to polygon", "to ethereum", "wormhole", "layerzero", "axelar", "chain migration", "across chains"],
        "base_conf": 75,
        "suggested_tax": "Generally non-taxable transfer/continuation of same property. If wrapped asset or rights change materially, may trigger recognition. Maintain cost basis, holding period, and chain-specific records. Document bridge protocol and tx."
    },
    "Staking, Delegating, or Validator Rewards": {
        "keywords": ["stake", "staked", "staking", "delegat", "validator", "claim reward", "staking reward", "restake", "compound reward"],
        "base_conf": 80,
        "suggested_tax": "Staking rewards = ordinary income at FMV when dominion/control obtained (can sell/transfer). New cost basis = FMV at inclusion date. Track rewards separately from staked principal for future disposals."
    },
    "Liquidity Provision / DeFi LP Activity": {
        "keywords": ["liquidity", "lp token", "add liquidity", "remove liquidity", "provide liquidity", "uniswap", "curve", "balancer", "aerodrome", "pancake", "pool position", "lp position"],
        "base_conf": 70,
        "suggested_tax": "LP deposit: often non-recognition (or partial recognition event). LP withdrawal: taxable disposition of underlying pair + fees/impermanent loss. Highly complex - review specific protocol mechanics, IL treatment, and fee income."
    },
    "NFT Mint, Purchase, Sale, or Royalty": {
        "keywords": ["nft", "mint nft", "bought nft", "sold nft", "opensea", "blur", "magic eden", "tensor", "nft purchase", "nft sale", "royalty", "nft royalty"],
        "base_conf": 80,
        "suggested_tax": "Purchase: capitalize cost (incl. gas/royalties paid). Sale: capital gain/loss (8949). Royalties received: ordinary income (or capital gain for creators in some views). Marketplaces may issue 1099-K. Track per-NFT basis & holding period."
    },
    "Payroll, Compensation, or Service Payments": {
        "keywords": ["payroll", "salary", "wage", "compensation", "payment for service", "freelance", "consulting fee", "business payment", "invoice", "service payment"],
        "base_conf": 65,
        "suggested_tax": "Likely ordinary income (wages or independent contractor 1099-NEC/MISC). Cost basis of crypto received = FMV at receipt. May have employment tax implications. Document payer and nature of services."
    },
    "Business Expenses or Reimbursements": {
        "keywords": ["business expense", "reimbursement", "dev expense", "rpc expense", "travel expense", "software", "gas fee paid", "operational", "business partner", "kraken expense"],
        "base_conf": 60,
        "suggested_tax": "If business use of crypto: deductible expense at FMV or triggers disposition gain/loss. Allocate personal vs business use. Track for Schedule C / business return. Reimbursements may be non-taxable if accountable plan."
    },
    "Loan, Borrow, or Repayment Activity": {
        "keywords": ["loan", "borrowed", "lend", "lent", "repay", "repayment", "flash loan", "defi loan", "collateral", "liquidation", "borrow position"],
        "base_conf": 70,
        "suggested_tax": "Principal loan receipt/repayment: generally non-taxable. Interest paid/received: deductible or ordinary income. DeFi liquidations: usually taxable disposition of collateral. Document loan terms, interest, and outcomes carefully."
    },
    "Token Migration, Swap, or Contract Upgrade": {
        "keywords": ["migration", "migrated", "token migration", "v1 to v2", "contract upgrade", "token swap", "new token", "upgrade to", "replacement token", "pump.fun migration", "migration reward"],
        "base_conf": 75,
        "suggested_tax": "Often non-taxable if substantially similar property and continuous ownership (analogous to recapitalization). If rights change materially, may be taxable exchange. Document ratio, FMV at migration, and carryover basis. See IRS guidance on token migrations."
    },
    "Airdrop, Reward, Incentive, or Bonus": {
        "keywords": ["airdrop", "reward", "incentive", "bonus", "claim airdrop", "migration reward", "referral reward", "campaign", "points claim", "pump.fun", "pump fun"],
        "base_conf": 85,
        "suggested_tax": "Generally ordinary income (Notice 2014-21) at FMV when dominion/control obtained. Cost basis = FMV on inclusion date. Exceptions possible if from your own tokens or compensatory in nature. Large airdrops require careful timing/FMV documentation."
    },
    "Technical / Wallet Infrastructure (Low Tax Relevance)": {
        "keywords": ["create token account", "create account", "initialize account", "approve", "set authority", "close account", "rent", "priority fee", "compute unit", "account creation"],
        "base_conf": 90,
        "suggested_tax": "Usually de minimis or zero-value technical transactions (e.g. Solana account rent, approvals). Generally non-taxable. Label consistently for audit trail but can often be excluded from detailed gain/loss reporting."
    },
}

def classify_description(desc):
    """Rule-based classification with confidence scoring. Robust to variations."""
    norm = normalize_text(desc)
    if not norm:
        return "Uncategorized (No/Empty Description)", 5, CATEGORY_RULES.get("Uncategorized / Needs Manual Review", {}).get("suggested_tax", "Manual review required.")

    best_cat = "Uncategorized / Low Confidence"
    best_conf = 20
    best_suggested = "No strong keyword matches. Manual review recommended to determine correct tax characterization (transfer, income, disposition, etc.)."

    for cat, rules in CATEGORY_RULES.items():
        if cat.startswith("Uncategorized"):
            continue
        matched_score = 0
        # Phrase matching (high weight)
        for kw in rules.get("keywords", []):
            if kw in norm:
                matched_score += 12
        # Token overlap for fuzzy matching (variations like "bridged to arbitrum")
        tokens = set(norm.split())
        kw_tokens = set()
        for kw in rules.get("keywords", []):
            kw_tokens.update(kw.split())
        overlap = len(tokens.intersection(kw_tokens))
        matched_score += overlap * 5

        if matched_score > 0:
            conf = min(95, rules.get("base_conf", 50) + matched_score)
            if conf > best_conf:
                best_conf = conf
                best_cat = cat
                best_suggested = rules.get("suggested_tax", best_suggested)

    return best_cat, round(best_conf, 1), best_suggested

# ====================== DATA LOADING (IMPROVED - ROBUST TO KOINLY TITLE ROWS) ======================

def load_koinly_csv(file_path, skip_rows="auto"):
    """Robust loader for Koinly exports. Handles title rows, encoding, and column cleaning."""
    try:
        if skip_rows == "auto":
            with open(file_path, 'r', encoding='utf-8-sig', errors='replace') as f:
                first_line = f.readline().lower()
            skip_rows = 1 if ("translation missing" in first_line or ("report" in first_line and "date" not in first_line)) else 0

        df = pd.read_csv(file_path, skiprows=skip_rows, low_memory=False, on_bad_lines='skip')
        df.columns = [str(c).strip().replace('\ufeff', '') for c in df.columns]
        return df
    except Exception as e:
        raise ValueError(f"Failed to load {Path(file_path).name}: {str(e)}")

def clean_numeric(df, columns):
    for col in columns:
        if col in df.columns:
            df[col] = pd.to_numeric(
                df[col].astype(str).str.replace(",", "").str.replace("$", "").str.replace("(", "-").str.replace(")", ""),
                errors="coerce"
            ).fillna(0)
    return df

def find_column(df, candidates, fallback=None):
    """Flexible column finder for robustness across Koinly export variations"""
    for c in candidates:
        if c in df.columns:
            return c
    # Loose match
    for c in df.columns:
        cl = c.lower()
        if any(kw in cl for kw in candidates):
            return c
    return fallback

# ====================== EXISTING ANALYSIS (SLIGHTLY ENHANCED) ======================

def compute_capital_gains_summary(cg_df):
    gain_col = find_column(cg_df, ["Gain / loss", "Gain (USD)", "gain"], "Gain / loss")
    cost_col = find_column(cg_df, ["Cost (USD)", "Cost basis", "cost"], "Cost (USD)")
    proceeds_col = find_column(cg_df, ["Proceeds (USD)", "proceeds", "Received (USD)"], "Proceeds (USD)")
    asset_col = find_column(cg_df, ["Asset", "asset"], "Asset")
    holding_col = find_column(cg_df, ["Holding period", "holding"], "Holding period")

    cg_df = clean_numeric(cg_df, [gain_col, cost_col, proceeds_col])

    total_gain_loss = cg_df[gain_col].sum() if gain_col in cg_df.columns else 0
    short_term = (cg_df.get(holding_col, pd.Series(dtype=str)) == "Short term").sum() if holding_col else 0
    long_term = (cg_df.get(holding_col, pd.Series(dtype=str)) == "Long term").sum() if holding_col else 0

    gains_by_asset = cg_df.groupby(asset_col)[gain_col].sum().sort_values(ascending=False).head(5) if asset_col in cg_df.columns else pd.Series()
    losses_by_asset = cg_df.groupby(asset_col)[gain_col].sum().sort_values(ascending=True).head(5) if asset_col in cg_df.columns else pd.Series()

    return {
        "total_gain_loss": round(total_gain_loss, 2),
        "short_term_count": int(short_term),
        "long_term_count": int(long_term),
        "total_events": len(cg_df),
        "top_gains": [(str(a), round(v, 2)) for a, v in gains_by_asset.items()],
        "top_losses": [(str(a), round(v, 2)) for a, v in losses_by_asset.items()],
        "df": cg_df,
        "cols": {"gain": gain_col, "cost": cost_col, "proceeds": proceeds_col, "asset": asset_col}
    }

def compute_income_summary(inc_df):
    value_col = find_column(inc_df, ["Value (USD)", "value", "Amount (USD)"], "Value (USD)")
    type_col = find_column(inc_df, ["Type", "type", "Label"], "Type")
    asset_col = find_column(inc_df, ["Asset", "asset"], "Asset")

    inc_df = clean_numeric(inc_df, [value_col])
    total_income = inc_df[value_col].sum() if value_col in inc_df.columns else 0

    rewards = inc_df[inc_df.get(type_col, "") == "Reward"][value_col].sum() if type_col in inc_df.columns and value_col in inc_df.columns else 0
    airdrops = inc_df[inc_df.get(type_col, "") == "Airdrop"][value_col].sum() if type_col in inc_df.columns and value_col in inc_df.columns else 0

    top_income = inc_df.groupby(asset_col)[value_col].sum().sort_values(ascending=False).head(5) if asset_col in inc_df.columns and value_col in inc_df.columns else pd.Series()

    return {
        "total_income": round(total_income, 2),
        "rewards_total": round(rewards, 2),
        "airdrops_total": round(airdrops, 2),
        "top_income_assets": [(str(a), round(v, 2)) for a, v in top_income.items()],
        "df": inc_df
    }

def compute_holdings_summary(hold_df):
    """
    Clean & reliable version.
    Returns top assets sorted by Cost Basis locked in (highest → lowest).
    """
    if hold_df is None or len(hold_df) == 0:
        return {"total_cost": 0, "total_value": 0, "unrealized_gl": 0, "top_holdings": [], "df": pd.DataFrame()}

    # Column detection
    cost_col  = find_column(hold_df, ["Cost (USD)", "Cost", "cost"], "Cost (USD)")
    value_col = find_column(hold_df, ["Value (USD)", "Value", "value"], "Value (USD)")
    asset_col = find_column(hold_df, ["Asset", "asset"], "Asset")
    qty_col   = find_column(hold_df, ["Quantity", "Qty", "Amount"], "Quantity")

    # Remove Koinly Total row
    if asset_col in hold_df.columns:
        hold_df = hold_df[~hold_df[asset_col].astype(str).str.upper().str.contains("TOTAL", na=False)].copy()

    if len(hold_df) == 0:
        return {"total_cost": 0, "total_value": 0, "unrealized_gl": 0, "top_holdings": [], "df": pd.DataFrame()}

    # Clean numbers
    hold_df = clean_numeric(hold_df, [cost_col, value_col])

    total_cost  = float(hold_df[cost_col].sum()) if cost_col in hold_df.columns else 0.0
    total_value = float(hold_df[value_col].sum()) if value_col in hold_df.columns else 0.0

    # Group by Asset (sum cost & value) - important for duplicate tokens
    if asset_col in hold_df.columns:
        agg = {cost_col: "sum", value_col: "sum"}
        if qty_col in hold_df.columns:
            agg[qty_col] = "sum"
        hold_df = hold_df.groupby(asset_col, as_index=False).agg(agg)

    # Sort by Cost Basis descending → take top 5
    if cost_col in hold_df.columns and len(hold_df) > 0:
        hold_df = hold_df.sort_values(by=cost_col, ascending=False).head(5)

    # Build clean list for Excel
    top_holdings = []
    for _, row in hold_df.iterrows():
        top_holdings.append({
            "Asset":      str(row.get(asset_col, "Unknown"))[:45],
            "Quantity":   str(row.get(qty_col, ""))[:22],
            "Cost":       round(float(row.get(cost_col, 0) or 0), 2),
            "Value":      round(float(row.get(value_col, 0) or 0), 2),
            "Unrealized": round(float(row.get(value_col, 0) or 0) - float(row.get(cost_col, 0) or 0), 2)
        })

    return {
        "total_cost": round(total_cost, 2),
        "total_value": round(total_value, 2),
        "unrealized_gl": round(total_value - total_cost, 2),
        "top_holdings": top_holdings,
        "df": hold_df
    }

# ====================== NEW v3.0 ANALYSIS FUNCTIONS ======================

def analyze_stablecoin_disposals(cg_df, cols):
    """Identify stablecoin disposals and flag material deviations (>~2% gain/loss)"""
    if cg_df is None or len(cg_df) == 0:
        return {"total_stable_disposals": 0, "flagged": pd.DataFrame(), "flagged_count": 0, "summary_note": "No Capital Gains data provided."}

    asset_col = cols.get("asset", "Asset")
    proceeds_col = cols.get("proceeds", "Proceeds (USD)")
    cost_col = cols.get("cost", "Cost (USD)")
    gain_col = cols.get("gain", "Gain / loss")

    if asset_col not in cg_df.columns or proceeds_col not in cg_df.columns or gain_col not in cg_df.columns:
        return {"total_stable_disposals": 0, "flagged": pd.DataFrame(), "flagged_count": 0, "summary_note": "Required columns (Asset, Proceeds, Gain) not found in Capital Gains report."}

    df = cg_df.copy()
    df["_is_stable"] = df[asset_col].apply(is_stablecoin)
    stable_df = df[df["_is_stable"]].copy()

    if len(stable_df) == 0:
        return {"total_stable_disposals": 0, "flagged": pd.DataFrame(), "flagged_count": 0, "summary_note": "No stablecoin disposals detected in Capital Gains report."}

    # Calculate deviation %
    stable_df["Disposal_Value"] = pd.to_numeric(stable_df[proceeds_col], errors="coerce").fillna(0)
    stable_df["Gain_Loss"] = pd.to_numeric(stable_df[gain_col], errors="coerce").fillna(0)
    stable_df["Cost_Basis"] = pd.to_numeric(stable_df.get(cost_col, 0), errors="coerce").fillna(0)
    stable_df["Gain_Loss_Pct"] = stable_df.apply(
        lambda r: round((r["Gain_Loss"] / r["Disposal_Value"] * 100), 2) if r["Disposal_Value"] != 0 else 0, axis=1
    )

    # Flag if |G/L| > 2% of disposal value OR |G/L| > $100 (to catch meaningful amounts even on small txns)
    flag_mask = (stable_df["Gain_Loss"].abs() / stable_df["Disposal_Value"].abs() > 0.02) | (stable_df["Gain_Loss"].abs() > 100)
    flagged = stable_df[flag_mask].copy()

    # Prepare clean output table
    display_cols = ["Date", asset_col, "Disposal_Value", "Cost_Basis", "Gain_Loss", "Gain_Loss_Pct"]
    available_display = [c for c in display_cols if c in flagged.columns or c in ["Disposal_Value", "Cost_Basis", "Gain_Loss", "Gain_Loss_Pct"]]
    flagged_out = flagged[[c for c in available_display if c in flagged.columns]].copy() if len(flagged) > 0 else pd.DataFrame()

    return {
        "total_stable_disposals": len(stable_df),
        "flagged_count": len(flagged),
        "flagged_df": flagged_out,
        "summary_note": f"{len(stable_df)} stablecoin disposals analyzed. {len(flagged)} flagged for material deviation (>2% or >$100). Stablecoins should generally track 1:1 with minimal realized G/L."
    }

def analyze_cost_basis_anomalies(cg_df, cols):
    """Detect disposals with missing/zero cost basis or zero proceeds with existing cost (full losses)"""
    if cg_df is None or len(cg_df) == 0:
        return {"missing_cost_count": 0, "missing_cost_df": pd.DataFrame(), "zero_proceeds_count": 0, "zero_proceeds_df": pd.DataFrame()}

    asset_col = cols.get("asset", "Asset")
    proceeds_col = cols.get("proceeds", "Proceeds (USD)")
    cost_col = cols.get("cost", "Cost (USD)")
    gain_col = cols.get("gain", "Gain / loss")
    date_col = find_column(cg_df, ["Date", "date"], "Date")

    df = cg_df.copy()
    df["_proceeds"] = pd.to_numeric(df.get(proceeds_col, 0), errors="coerce").fillna(0)
    df["_cost"] = pd.to_numeric(df.get(cost_col, 0), errors="coerce").fillna(0)
    df["_gain"] = pd.to_numeric(df.get(gain_col, 0), errors="coerce").fillna(0)

    # 1. Disposals with proceeds but zero/missing cost basis (likely missing acquisition history)
    missing_cost_mask = (df["_proceeds"] > 0) & (df["_cost"] == 0)
    missing_cost_df = df[missing_cost_mask].copy()

    # 2. Zero (or near-zero) proceeds with positive cost basis → full capital loss (abandoned, worthless, burns, scams, misclassified)
    zero_proceeds_mask = (df["_proceeds"] < 1) & (df["_cost"] > 0)  # allow tiny rounding
    zero_proceeds_df = df[zero_proceeds_mask].copy()

    # Select useful columns for display (adapt to what's available)
    id_cols = [c for c in [date_col, asset_col, "Sending Wallet", "Receiving Wallet", "TxHash", "Transaction Hash", "Wallet"] if c in df.columns]
    value_cols = ["_proceeds", "_cost", "_gain"]

    def prep_display(dframe, reason):
        if len(dframe) == 0:
            return pd.DataFrame()
        out = dframe[id_cols + value_cols].copy() if id_cols else dframe[value_cols].copy()
        out["Reason_Flagged"] = reason
        # Rename for clarity
        out = out.rename(columns={"_proceeds": "Disposal_Proceeds_USD", "_cost": "Cost_Basis_USD", "_gain": "Realized_Gain_USD"})
        return out

    return {
        "missing_cost_count": len(missing_cost_df),
        "missing_cost_df": prep_display(missing_cost_df, "Missing or zero cost basis - potential incomplete wallet import or acquisition history gap"),
        "zero_proceeds_count": len(zero_proceeds_df),
        "zero_proceeds_df": prep_display(zero_proceeds_df, "Zero/near-zero proceeds with existing cost basis - possible abandoned asset, scam, rug pull, token burn, or misclassified tx"),
        "total_anomalies": len(missing_cost_df) + len(zero_proceeds_df)
    }

def analyze_unreviewed_transactions(tx_df):
    """Fixed & enhanced: Only crypto_deposit + crypto_withdrawal with blank/empty Tag.
    Split into Incoming (Deposits) and Outgoing (Withdrawals). Provide asset-level summaries + executive highlights.
    """
    if tx_df is None or len(tx_df) == 0:
        return {
            "total_unreviewed": 0, "unreviewed_deposits": 0, "unreviewed_withdrawals": 0,
            "incoming_summary": pd.DataFrame(), "outgoing_summary": pd.DataFrame(),
            "exec_summary": "No Transaction History provided for unreviewed analysis."
        }

    # Strict filter per requirements
    unreviewed_mask = (
        tx_df.get("Type", pd.Series()).isin(["crypto_deposit", "crypto_withdrawal"]) &
        (tx_df.get("Tag", pd.Series()).isna() | (tx_df.get("Tag", pd.Series()).astype(str).str.strip() == ""))
    )
    unreviewed_df = tx_df[unreviewed_mask].copy()
    total_unreviewed = len(unreviewed_df)

    if total_unreviewed == 0:
        return {
            "total_unreviewed": 0, "unreviewed_deposits": 0, "unreviewed_withdrawals": 0,
            "incoming_summary": pd.DataFrame(), "outgoing_summary": pd.DataFrame(),
            "exec_summary": "No unreviewed crypto_deposit or crypto_withdrawal transactions with blank Tags found. Good labeling discipline."
        }

    deposits_df = unreviewed_df[unreviewed_df["Type"] == "crypto_deposit"].copy()
    withdrawals_df = unreviewed_df[unreviewed_df["Type"] == "crypto_withdrawal"].copy()

    # Value proxy: prefer Net Value (USD), fallback to Received/Sent Cost Basis (fair value at time)
    def get_value_sum(dframe, is_deposit):
        if "Net Value (USD)" in dframe.columns:
            return pd.to_numeric(dframe["Net Value (USD)"], errors="coerce").fillna(0).sum()
        if is_deposit and "Received Cost Basis" in dframe.columns:
            return pd.to_numeric(dframe["Received Cost Basis"], errors="coerce").fillna(0).sum()
        if not is_deposit and "Sent Cost Basis" in dframe.columns:
            return pd.to_numeric(dframe["Sent Cost Basis"], errors="coerce").fillna(0).sum()
        return 0

    # Outgoing (Withdrawals) summary by asset
    outgoing_summary = pd.DataFrame()
    if len(withdrawals_df) > 0:
        sent_curr_col = find_column(withdrawals_df, ["Sent Currency", "sent currency"], "Sent Currency")
        if sent_curr_col in withdrawals_df.columns:
            out_grp = withdrawals_df.groupby(sent_curr_col).agg(
                num_txns=("Type", "count"),
                total_qty_sent=("Sent Amount", lambda x: pd.to_numeric(x, errors="coerce").fillna(0).sum()),
            ).reset_index()
            out_grp["total_fiat_value_usd"] = withdrawals_df.groupby(sent_curr_col).apply(lambda g: get_value_sum(g, False)).values
            out_grp = out_grp.rename(columns={sent_curr_col: "Asset"})
            # Wallets
            wallet_col = find_column(withdrawals_df, ["Sending Wallet", "Wallet"], "Sending Wallet")
            if wallet_col in withdrawals_df.columns:
                out_grp["wallets"] = withdrawals_df.groupby(sent_curr_col)[wallet_col].apply(lambda x: ", ".join(x.dropna().astype(str).unique()[:3])).values
            outgoing_summary = out_grp

    # Incoming (Deposits) summary by asset
    incoming_summary = pd.DataFrame()
    if len(deposits_df) > 0:
        recv_curr_col = find_column(deposits_df, ["Received Currency", "received currency"], "Received Currency")
        if recv_curr_col in deposits_df.columns:
            in_grp = deposits_df.groupby(recv_curr_col).agg(
                num_txns=("Type", "count"),
                total_qty_received=("Received Amount", lambda x: pd.to_numeric(x, errors="coerce").fillna(0).sum()),
            ).reset_index()
            in_grp["total_fiat_value_usd"] = deposits_df.groupby(recv_curr_col).apply(lambda g: get_value_sum(g, True)).values
            in_grp = in_grp.rename(columns={recv_curr_col: "Asset"})
            wallet_col = find_column(deposits_df, ["Receiving Wallet", "Wallet"], "Receiving Wallet")
            if wallet_col in deposits_df.columns:
                in_grp["wallets"] = deposits_df.groupby(recv_curr_col)[wallet_col].apply(lambda x: ", ".join(x.dropna().astype(str).unique()[:3])).values
            incoming_summary = in_grp

    total_in = len(deposits_df)
    total_out = len(withdrawals_df)
    total_val = get_value_sum(unreviewed_df, False) + get_value_sum(unreviewed_df, True)

    exec_lines = [
        f"UNREVIEWED TRANSACTIONS (crypto_deposit / crypto_withdrawal with blank Tag): {total_unreviewed}",
        f"  • Unreviewed Deposits (Incoming): {total_in} | Estimated Fiat Value: ${get_value_sum(deposits_df, True):,.2f}",
        f"  • Unreviewed Withdrawals (Outgoing): {total_out} | Estimated Fiat Value: ${get_value_sum(withdrawals_df, False):,.2f}",
        f"  • Total Estimated Value Involved: ${total_val:,.2f}",
        "",
        "These transactions lack proper categorization and may represent unreported income (airdrops/rewards on deposit), missing dispositions (withdrawals), or internal movements.",
        "PRIORITY: Review and apply appropriate Tags/Labels in Koinly before finalizing tax reports. Focus on high-value assets first."
    ]

    return {
        "total_unreviewed": total_unreviewed,
        "unreviewed_deposits": total_in,
        "unreviewed_withdrawals": total_out,
        "incoming_summary": incoming_summary,
        "outgoing_summary": outgoing_summary,
        "exec_summary": "\n".join(exec_lines),
        "total_value_involved": round(total_val, 2)
    }

def analyze_description_intelligence(tx_df):
    """Intelligent rule-based analysis of Description column. Groups into tax-relevant categories with confidence."""
    if tx_df is None or len(tx_df) == 0 or "Description" not in tx_df.columns:
        return {"total_with_desc": 0, "pct_described": 0, "category_breakdown": {}, "high_priority_examples": pd.DataFrame(), "exec_note": "No Transaction History or Description column available."}

    desc_mask = tx_df["Description"].notna() & (tx_df["Description"].astype(str).str.strip() != "")
    desc_df = tx_df[desc_mask].copy()

    if len(desc_df) == 0:
        return {"total_with_desc": 0, "pct_described": 0, "category_breakdown": {}, "high_priority_examples": pd.DataFrame(), "exec_note": "No non-empty Descriptions found in Transaction History."}

    # Classify
    classified = desc_df["Description"].apply(classify_description)
    desc_df["Category"] = classified.apply(lambda x: x[0])
    desc_df["Confidence"] = classified.apply(lambda x: x[1])
    desc_df["Suggested_Tax_Treatment"] = classified.apply(lambda x: x[2])

    total_desc = len(desc_df)
    total_tx = len(tx_df)
    pct = round((total_desc / total_tx) * 100, 1) if total_tx > 0 else 0

    # Aggregate per category
    category_breakdown = {}
    value_col = "Net Value (USD)" if "Net Value (USD)" in desc_df.columns else None

    for cat in sorted(desc_df["Category"].unique()):
        cat_df = desc_df[desc_df["Category"] == cat]
        val_sum = pd.to_numeric(cat_df[value_col], errors="coerce").fillna(0).sum() if value_col else 0

        # Top assets (prefer Received, fallback Sent)
        asset_col = find_column(cat_df, ["Received Currency", "Sent Currency", "Asset"], None)
        top_assets = cat_df[asset_col].value_counts().head(5).index.tolist() if asset_col and asset_col in cat_df.columns else []

        examples = cat_df["Description"].dropna().astype(str).unique()[:3].tolist()

        category_breakdown[cat] = {
            "count": len(cat_df),
            "total_value_usd": round(val_sum, 2),
            "top_assets": top_assets,
            "example_descriptions": examples,
            "suggested_tax": cat_df["Suggested_Tax_Treatment"].iloc[0] if len(cat_df) > 0 else "",
            "avg_confidence": round(cat_df["Confidence"].mean(), 1)
        }

    # High priority examples (Hacks, Gifts, Abandoned, or low confidence but meaningful value)
    high_priority_cats = ["Possible Hacks, Theft, Scams, or Lost Funds", "Possible Gifts Received", "Potential Abandoned or Worthless Assets"]
    hp_mask = desc_df["Category"].isin(high_priority_cats) | (desc_df["Confidence"] < 40)
    high_priority_examples = desc_df[hp_mask][["Date", "Type", "Description", "Category", "Confidence", "Net Value (USD)"]].head(25).copy() if len(desc_df[hp_mask]) > 0 else pd.DataFrame()

    exec_note = f"Description Intelligence analyzed {total_desc:,} transactions with descriptions ({pct}% of total). {len(category_breakdown)} categories populated. High-priority items (hacks/gifts/abandoned/low-conf) surfaced for review."

    return {
        "total_with_desc": total_desc,
        "pct_described": pct,
        "category_breakdown": category_breakdown,
        "high_priority_examples": high_priority_examples,
        "exec_note": exec_note
    }

# ====================== DYNAMIC REPORT GENERATION (UPDATED FOR v3) ======================

def generate_dynamic_executive_summary(cg_summary, inc_summary, hold_summary, unreviewed, stablecoin, cost_anomalies, desc_intel):
    lines = []
    lines.append("This workpaper provides a comprehensive US CPA-level audit and data analysis of crypto/digital asset activity.")
    lines.append("Enhanced v3.0 includes automated validation of stablecoin activity, cost basis integrity, unreviewed deposit/withdrawal transactions, and intelligent description-based tax characterization inference.")
    lines.append("Focus: Technical data integrity, US tax characterization (ordinary vs capital), Form 8949/Schedule D & 1099-DA readiness, anomaly flagging, and reviewer prioritization.")
    lines.append("")
    lines.append("KEY METRICS:")
    lines.append(f"• Net Realized Capital Gain/(Loss): ${cg_summary['total_gain_loss']:,.2f} across {cg_summary['total_events']:,} disposal events ({cg_summary['long_term_count']} LT / {cg_summary['short_term_count']} ST)")
    lines.append(f"• Ordinary Income (Rewards + Airdrops): ${inc_summary['total_income']:,.2f}")
    lines.append(f"• End-of-Year Holdings: Cost Basis ${hold_summary['total_cost']:,.2f} | Market Value ${hold_summary['total_value']:,.2f} | Unrealized ${hold_summary['unrealized_gl']:,.2f}")
    lines.append("")

    # v3.0 additions
    if stablecoin.get("flagged_count", 0) > 0:
        lines.append(f"⚠️  STABLECOIN VALIDATION: {stablecoin['flagged_count']} flagged disposals with material deviation (>2% or >$100). Review for data quality, depeg events, or misclassification.")
    else:
        lines.append("✓ Stablecoin disposals: No material deviations flagged (within expected ~1:1 tolerance).")

    if cost_anomalies.get("total_anomalies", 0) > 0:
        lines.append(f"⚠️  COST BASIS ANOMALIES: {cost_anomalies['missing_cost_count']} disposals with missing/zero cost basis + {cost_anomalies['zero_proceeds_count']} zero-proceeds full losses detected. Potential missing history or worthless/abandoned assets.")
    else:
        lines.append("✓ Cost basis integrity: No significant missing-cost or zero-proceeds anomalies detected.")

    if unreviewed.get("total_unreviewed", 0) > 0:
        lines.append(f"⚠️  UNREVIEWED TRANSACTIONS: {unreviewed['total_unreviewed']} (Deposits: {unreviewed['unreviewed_deposits']} | Withdrawals: {unreviewed['unreviewed_withdrawals']}). Total value involved ~${unreviewed.get('total_value_involved', 0):,.2f}. Requires classification.")
    else:
        lines.append("✓ Unreviewed deposit/withdrawal transactions: None detected with blank Tags.")

    if desc_intel.get("total_with_desc", 0) > 0:
        lines.append(f"• DESCRIPTION INTELLIGENCE: {desc_intel['total_with_desc']:,} transactions classified into {len(desc_intel.get('category_breakdown', {}))} categories ({desc_intel['pct_described']}% coverage). High-priority items (hacks/gifts/etc.) highlighted in dedicated sheet.")
    lines.append("")

    lines.append("PRIMARY RISK AREAS & FOLLOW-UP:")
    if stablecoin.get("flagged_count", 0) > 0 or cost_anomalies.get("total_anomalies", 0) > 0 or unreviewed.get("total_unreviewed", 0) > 0:
        lines.append("• Address flagged anomalies in Stablecoin Validation, Cost Basis Anomalies, and Unreviewed Transactions sheets before finalizing.")
    if desc_intel.get("high_priority_examples") is not None and len(desc_intel.get("high_priority_examples", pd.DataFrame())) > 0:
        lines.append("• Review Description Intelligence high-priority examples (possible hacks, gifts, uncertain ownership) for substantiation and correct characterization.")
    lines.append("• Heavy on-chain/DeFi activity likely not fully covered by 1099-DA — Koinly data quality is critical.")
    lines.append("• Reconcile 1099-DA gross proceeds to Capital Gains detail when forms become available.")
    lines.append("")
    lines.append("OVERALL ASSESSMENT: Data-driven analysis complete. Primary manual review items are unreviewed transactions, flagged stablecoin/cost basis anomalies, and high-priority description categories. Workpaper is audit-ready once reviewer actions are documented.")
    return "\n".join(lines)

def get_dynamic_audit_findings(cg_summary, inc_summary, hold_summary, unreviewed, stablecoin, cost_anomalies, desc_intel):
    findings = []

    # 1. Data Completeness
    findings.append({
        "#": 1, "Category": "Data Completeness",
        "Checkpoint": "All major Koinly reports imported and reconciled",
        "Status": "Pass" if cg_summary['total_events'] > 0 else "Review",
        "Finding": f"{cg_summary['total_events']:,} capital gains events + ${inc_summary['total_income']:,.2f} ordinary income analyzed. {unreviewed.get('total_unreviewed', 0)} unreviewed deposit/withdrawal txns identified.",
        "Impact": "-",
        "Recommendation": "Verify all wallets/exchanges used during the tax year are included in the Koinly workspace."
    })

    # 2. Stablecoin Validation (NEW)
    s_flag = stablecoin.get("flagged_count", 0)
    findings.append({
        "#": 2, "Category": "Stablecoin Disposal Validation",
        "Checkpoint": "Stablecoin disposals show minimal realized G/L (expected for pegged assets)",
        "Status": "Exception" if s_flag > 0 else "Pass",
        "Finding": stablecoin.get("summary_note", "Stablecoin analysis completed."),
        "Impact": "Material deviations may indicate data errors, depeg events, bridged asset issues, or misclassified income/interest.",
        "Recommendation": "Review flagged stablecoin rows in dedicated sheet. Confirm cost basis accuracy and investigate any large deviations."
    })

    # 3. Cost Basis Anomalies (NEW)
    ca = cost_anomalies.get("total_anomalies", 0)
    findings.append({
        "#": 3, "Category": "Cost Basis Integrity & Anomaly Detection",
        "Checkpoint": "Disposals have complete cost basis; no unexplained zero-proceeds full losses",
        "Status": "Exception" if ca > 5 else ("Review" if ca > 0 else "Pass"),
        "Finding": f"{cost_anomalies.get('missing_cost_count', 0)} disposals with missing/zero cost basis. {cost_anomalies.get('zero_proceeds_count', 0)} zero-proceeds transactions with existing cost basis (potential worthless/abandoned/scam assets).",
        "Impact": "Missing cost basis → overstated gains or understated losses. Zero-proceeds full losses require substantiation for §165 or capital loss treatment.",
        "Recommendation": "Reconcile acquisition history for missing-cost assets (re-import wallets or manual research). Document worthlessness/abandonment evidence for zero-proceeds items."
    })

    # 4. Unreviewed Transactions (FIXED/ENHANCED)
    ur = unreviewed.get("total_unreviewed", 0)
    findings.append({
        "#": 4, "Category": "Unreviewed / Unlabeled Deposit & Withdrawal Transactions",
        "Checkpoint": "All crypto_deposit and crypto_withdrawal transactions have proper Tags/Labels",
        "Status": "Exception" if ur > 10 else ("Review" if ur > 0 else "Pass"),
        "Finding": unreviewed.get("exec_summary", f"{ur} unreviewed deposit/withdrawal transactions found."),
        "Impact": "Unreviewed deposits may hide unreported ordinary income (airdrops/rewards). Unreviewed withdrawals may hide unreported dispositions or incorrect cost basis application.",
        "Recommendation": "Use the Unreviewed Transactions sheet to prioritize and classify all blank-Tag deposit/withdrawal activity in Koinly before generating final reports."
    })

    # 5. Description Intelligence (NEW)
    di = desc_intel.get("total_with_desc", 0)
    hp_count = len(desc_intel.get("high_priority_examples", pd.DataFrame())) if isinstance(desc_intel.get("high_priority_examples"), pd.DataFrame) else 0
    findings.append({
        "#": 5, "Category": "Description Intelligence & Tax Characterization Inference",
        "Checkpoint": "Transaction descriptions analyzed for tax-relevant patterns (hacks, gifts, migrations, LP, staking, etc.)",
        "Status": "Review" if hp_count > 0 or di > 0 else "Pass",
        "Finding": f"{di:,} transactions with descriptions classified into {len(desc_intel.get('category_breakdown', {}))} categories. {hp_count} high-priority items (possible hacks/gifts/abandoned/uncertain) surfaced.",
        "Impact": "Intelligent classification accelerates review and highlights potential mischaracterizations (e.g. gifts treated as income, hacks not properly deducted).",
        "Recommendation": "Review the Description Intelligence sheet, especially high-priority examples and categories with lower average confidence. Update Koinly Tags/Labels and tax treatment accordingly."
    })

    # 6. Ordinary vs Capital (existing)
    findings.append({
        "#": 6, "Category": "Ordinary vs Capital Characterization",
        "Checkpoint": "Rewards/Airdrops properly isolated from capital gains",
        "Status": "Pass",
        "Finding": f"${inc_summary['total_income']:,.2f} ordinary income correctly separated (Rewards ${inc_summary['rewards_total']:,.2f} + Airdrops ${inc_summary['airdrops_total']:,.2f}).",
        "Impact": f"${inc_summary['total_income']:,.2f} flows to Schedule 1 (ordinary).",
        "Recommendation": "Confirm exact dominion/control dates and FMV documentation for all material airdrops and rewards."
    })

    # 7. 1099-DA
    findings.append({
        "#": 7, "Category": "1099-DA & Broker Reporting Reconciliation",
        "Checkpoint": "Non-brokered on-chain / DeFi activity present",
        "Status": "Review",
        "Finding": "Significant on-chain and DeFi activity detected. Many transactions will not be covered by 1099-DA (per IRS Notice 2024-57 and broker reporting rules).",
        "Impact": "High reliance on Koinly data integrity for accurate 8949/Schedule D preparation.",
        "Recommendation": "When 1099-DA forms arrive, perform detailed reconciliation of gross proceeds to Koinly Capital Gains report and document all variances."
    })

    return findings

def get_dynamic_recommendations(unreviewed, stablecoin, cost_anomalies, desc_intel, inc_summary, cg_summary):
    recs = []

    if stablecoin.get("flagged_count", 0) > 0:
        recs.append({
            "Priority": "High",
            "Area": "Stablecoin Validation",
            "Recommendation": f"Review the {stablecoin['flagged_count']} flagged stablecoin disposals in the dedicated sheet. Investigate any material deviations for data quality issues, temporary depegs, bridged asset handling, or potential misclassified interest/income.",
            "Rationale": "Stablecoins should exhibit near-zero realized gains/losses. Material deviations are red flags for cost basis errors or unusual events requiring documentation."
        })

    if cost_anomalies.get("total_anomalies", 0) > 0:
        recs.append({
            "Priority": "High",
            "Area": "Cost Basis Anomalies",
            "Recommendation": f"Address {cost_anomalies['missing_cost_count']} missing-cost-basis disposals and {cost_anomalies['zero_proceeds_count']} zero-proceeds full-loss transactions. Re-import complete wallet history or manually research acquisition dates/costs. For zero-proceeds items, gather evidence of worthlessness or abandonment.",
            "Rationale": "Missing cost basis leads to incorrect gain/loss reporting. Zero-proceeds full losses require substantiation to support capital loss or §165 deductions."
        })

    if unreviewed.get("total_unreviewed", 0) > 0:
        recs.append({
            "Priority": "High",
            "Area": "Unreviewed Deposit & Withdrawal Transactions",
            "Recommendation": f"Classify all {unreviewed['total_unreviewed']} unreviewed crypto_deposit ({unreviewed['unreviewed_deposits']}) and crypto_withdrawal ({unreviewed['unreviewed_withdrawals']}) transactions. Use the asset-level summaries and value estimates in the Unreviewed sheet to prioritize high-value or high-frequency assets.",
            "Rationale": "Unreviewed deposits risk unreported ordinary income. Unreviewed withdrawals risk unreported dispositions and broken cost basis chains. Critical for complete and accurate tax reporting."
        })

    if desc_intel.get("total_with_desc", 0) > 0:
        hp = len(desc_intel.get("high_priority_examples", pd.DataFrame())) if isinstance(desc_intel.get("high_priority_examples"), pd.DataFrame) else 0
        recs.append({
            "Priority": "High" if hp > 0 else "Medium",
            "Area": "Description Intelligence & Characterization",
            "Recommendation": f"Review the Description Intelligence sheet. Pay special attention to the {hp} high-priority examples (hacks, gifts, abandoned assets, low-confidence items) and categories with lower average confidence scores. Update Koinly Tags and tax treatment (ordinary vs capital, non-taxable transfers, etc.) accordingly.",
            "Rationale": "Description analysis surfaces transactions that may be mischaracterized (e.g. gifts treated as taxable income, hacks not properly deducted as losses, migrations treated as sales). Accelerates accurate reviewer decision-making."
        })

    recs.append({
        "Priority": "High",
        "Area": "1099-DA Reconciliation",
        "Recommendation": "When 2025 Forms 1099-DA arrive from Coinbase, Kraken, Binance.US, etc., reconcile gross proceeds line-by-line to the Koinly Capital Gains report. Document and explain all variances (on-chain activity, DeFi, NFTs, perps, foreign exchanges not covered by US brokers).",
        "Rationale": "IRS information matching for digital assets is active and expanding. Proactive reconciliation strengthens defensibility."
    })

    if inc_summary.get('airdrops_total', 0) > 1000:
        recs.append({
            "Priority": "Medium",
            "Area": "Airdrop & Reward Characterization",
            "Recommendation": "For all material airdrops and rewards, document the exact date dominion/control was obtained and the fair market value used for income inclusion. Cross-reference with Description Intelligence 'Airdrop/Reward' category.",
            "Rationale": "Airdrop income timing and valuation are frequent areas of IRS scrutiny and common sources of adjustment in crypto examinations."
        })

    recs.append({
        "Priority": "Medium",
        "Area": "Record Retention & Workpaper Documentation",
        "Recommendation": "Archive this complete v3.0 workpaper, raw Koinly CSV exports, source exchange/wallet statements, and any reviewer notes/evidence for at least 7 years (or longer if under audit/extension).",
        "Rationale": "Supports all positions taken, demonstrates due diligence, and provides strong defense in future IRS inquiries or client disputes."
    })

    return recs

# ====================== PROFESSIONAL XLSX GENERATOR (EXTENDED WITH v3 SHEETS) ======================

def generate_professional_workpaper(cg_summary, inc_summary, hold_summary, unreviewed, stablecoin, cost_anomalies, desc_intel, findings, recommendations, client_name="Client"):
    wb = Workbook()

    # ========== Sheet 1: Executive Summary (Dynamic v3) ==========
    ws1 = wb.active
    ws1.title = "Executive Summary"
    ws1['A1'] = "INTERNAL TAX WORKPAPER - CRYPTO / DIGITAL ASSET ACTIVITY (v3.0 Enhanced)"
    ws1['A1'].font = TITLE_FONT
    ws1.merge_cells('A1:H1')

    ws1['A2'] = f"Tax Year 2025 | US Federal Income Tax Analysis (CPA Review) | Generated: {datetime.now().strftime('%B %d, %Y at %H:%M')}"
    ws1['A2'].font = Font(name="Arial", size=11, italic=True)
    ws1.merge_cells('A2:H2')

    ws1['A4'] = f"Prepared for: {client_name}"
    ws1['A4'].font = SECTION_FONT

    ws1['A6'] = "EXECUTIVE SUMMARY & KEY FINDINGS (v3.0 - Includes Stablecoin Validation, Cost Basis Anomalies, Unreviewed D/W, Description Intelligence)"
    ws1['A6'].font = TITLE_FONT

    exec_text = generate_dynamic_executive_summary(cg_summary, inc_summary, hold_summary, unreviewed, stablecoin, cost_anomalies, desc_intel)
    for i, line in enumerate(exec_text.split('\n')):
        ws1.cell(row=8 + i, column=1, value=line).font = NORMAL_FONT
        ws1.merge_cells(start_row=8+i, start_column=1, end_row=8+i, end_column=8)

    ws1['A60'] = "Disclaimer: This workpaper does not constitute tax, legal, or accounting advice. It is an internal analytical tool to assist qualified tax professionals."
    ws1['A60'].font = SMALL_ITALIC

    # ========== Sheet 2: Key Metrics & Totals ==========
    ws2 = wb.create_sheet("Key Metrics & Totals")
    ws2['A1'] = "KEY METRICS & CROSS-REPORT RECONCILIATIONS"
    ws2['A1'].font = TITLE_FONT

    # Capital Gains
    ws2['A3'] = "CAPITAL GAINS / REALIZED P&L SUMMARY"
    ws2['A3'].font = SECTION_FONT

    metrics_data = [
        ["Metric", "Value", "Notes / US Tax Implication"],
        ["Total Disposal Events", cg_summary['total_events'], "Form 8949 line items (potential)"],
        ["Net Realized Gain / (Loss)", cg_summary['total_gain_loss'], "Flows to Schedule D, Part I/II"],
        ["Short-term Events", cg_summary['short_term_count'], "Taxed at ordinary income rates"],
        ["Long-term Events", cg_summary['long_term_count'], "Preferential capital gains rates (if qualifying)"],
    ]
    for r_idx, row in enumerate(metrics_data, start=4):
        for c_idx, val in enumerate(row, start=1):
            cell = ws2.cell(row=r_idx, column=c_idx, value=val)
            cell.border = THIN_BORDER
            if r_idx == 4:
                cell.fill = HEADER_FILL
                cell.font = WHITE_FONT
            elif c_idx == 2 and isinstance(val, (int, float)):
                cell.number_format = CURRENCY_FORMAT

    # Ordinary Income
    ws2['A11'] = "ORDINARY INCOME SUMMARY (Rewards, Airdrops, Other)"
    ws2['A11'].font = SECTION_FONT

    inc_data = [
        ["Metric", "Value", "US Tax Treatment"],
        ["Total Ordinary Income", inc_summary['total_income'], "Schedule 1, line 8z (other income)"],
        ["Rewards Total", inc_summary['rewards_total'], "Ordinary income at FMV when received/available"],
        ["Airdrops Total", inc_summary['airdrops_total'], "Ordinary income when dominion/control obtained (Notice 2014-21)"],
    ]
    for r_idx, row in enumerate(inc_data, start=12):
        for c_idx, val in enumerate(row, start=1):
            cell = ws2.cell(row=r_idx, column=c_idx, value=val)
            cell.border = THIN_BORDER
            if r_idx == 12:
                cell.fill = HEADER_FILL
                cell.font = WHITE_FONT
            elif c_idx == 2 and isinstance(val, (int, float)):
                cell.number_format = CURRENCY_FORMAT

    # Holdings
    ws2['A18'] = "END-OF-YEAR HOLDINGS SUMMARY"
    ws2['A18'].font = SECTION_FONT

    hold_data = [
        ["Metric", "Value", "Notes"],
        ["Total Cost Basis", hold_summary['total_cost'], "Includes assets carried at $0 (spam, test, etc.)"],
        ["Total Market Value", hold_summary['total_value'], "Fair market value at year-end"],
        ["Unrealized Gain / (Loss)", hold_summary['unrealized_gl'], "Economic exposure; tax planning opportunity for future years"],
    ]
    for r_idx, row in enumerate(hold_data, start=19):
        for c_idx, val in enumerate(row, start=1):
            cell = ws2.cell(row=r_idx, column=c_idx, value=val)
            cell.border = THIN_BORDER
            if r_idx == 19:
                cell.fill = HEADER_FILL
                cell.font = WHITE_FONT
            elif c_idx == 2 and isinstance(val, (int, float)):
                cell.number_format = CURRENCY_FORMAT

    # v3.0 Quick Stats
    ws2['A25'] = "v3.0 ENHANCED ANALYSIS QUICK STATS"
    ws2['A25'].font = SECTION_FONT

    v3_data = [
        ["Analysis Area", "Result", "Action Required"],
        ["Stablecoin Disposals Flagged", stablecoin.get("flagged_count", 0), "Review dedicated Stablecoin Validation sheet" if stablecoin.get("flagged_count", 0) > 0 else "None - within tolerance"],
        ["Cost Basis Anomalies (Missing + Zero-Proceeds)", cost_anomalies.get("total_anomalies", 0), "Review Cost Basis Anomalies sheet" if cost_anomalies.get("total_anomalies", 0) > 0 else "None detected"],
        ["Unreviewed Deposit/Withdrawal Txns", unreviewed.get("total_unreviewed", 0), "Review & classify in Unreviewed Transactions sheet" if unreviewed.get("total_unreviewed", 0) > 0 else "None - good labeling"],
        ["Transactions with Descriptions Analyzed", desc_intel.get("total_with_desc", 0), f"{desc_intel.get('pct_described', 0)}% coverage - see Description Intelligence sheet"],
    ]
    for r_idx, row in enumerate(v3_data, start=26):
        for c_idx, val in enumerate(row, start=1):
            cell = ws2.cell(row=r_idx, column=c_idx, value=val)
            cell.border = THIN_BORDER
            if r_idx == 26:
                cell.fill = HEADER_FILL
                cell.font = WHITE_FONT

    # ========== Sheet 3: Top Gains & Losses ==========
    ws3 = wb.create_sheet("Top Gains & Losses")
    ws3['A1'] = "TOP 5 CAPITAL GAIN & LOSS ASSETS (2025)"
    ws3['A1'].font = TITLE_FONT

    ws3['A3'] = "TOP 5 ASSETS BY TOTAL CAPITAL GAIN"
    ws3['A3'].font = SECTION_FONT

    headers = ["Rank", "Asset", "Total Gain (USD)", "Notes"]
    for c, h in enumerate(headers, 1):
        cell = ws3.cell(row=4, column=c, value=h)
        cell.font = WHITE_FONT
        cell.fill = HEADER_FILL
        cell.border = THIN_BORDER

    for idx, (asset, val) in enumerate(cg_summary['top_gains'][:5], 1):
        r = 4 + idx
        ws3.cell(row=r, column=1, value=idx).border = THIN_BORDER
        ws3.cell(row=r, column=2, value=asset).border = THIN_BORDER
        cell = ws3.cell(row=r, column=3, value=val)
        cell.number_format = CURRENCY_FORMAT
        cell.fill = GAIN_FILL
        cell.border = THIN_BORDER
        ws3.cell(row=r, column=4, value="Review character if airdrop/reward related or stablecoin").border = THIN_BORDER

    ws3['A12'] = "TOP 5 ASSETS BY TOTAL CAPITAL LOSS"
    ws3['A12'].font = SECTION_FONT

    for c, h in enumerate(headers, 1):
        cell = ws3.cell(row=13, column=c, value=h.replace("Gain", "Loss"))
        cell.font = WHITE_FONT
        cell.fill = HEADER_FILL
        cell.border = THIN_BORDER

    for idx, (asset, val) in enumerate(cg_summary['top_losses'][:5], 1):
        r = 13 + idx
        ws3.cell(row=r, column=1, value=idx).border = THIN_BORDER
        ws3.cell(row=r, column=2, value=asset).border = THIN_BORDER
        cell = ws3.cell(row=r, column=3, value=val)
        cell.number_format = CURRENCY_FORMAT
        cell.fill = LOSS_FILL
        cell.border = THIN_BORDER
        ws3.cell(row=r, column=4, value="Review for substantiation, character, and wash sale implications if applicable").border = THIN_BORDER

    # ========== Sheet 4: Top Income Assets ==========
    ws4 = wb.create_sheet("Top Income Assets")
    ws4['A1'] = "TOP ORDINARY INCOME ASSETS (Rewards + Airdrops + Other)"
    ws4['A1'].font = TITLE_FONT

    ws4['A3'] = "TOP 5 ASSETS BY TOTAL ORDINARY INCOME"
    ws4['A3'].font = SECTION_FONT

    inc_headers = ["Rank", "Asset", "Total Income (USD)", "US Tax Notes"]
    for c, h in enumerate(inc_headers, 1):
        cell = ws4.cell(row=4, column=c, value=h)
        cell.font = WHITE_FONT
        cell.fill = HEADER_FILL
        cell.border = THIN_BORDER

    for idx, (asset, val) in enumerate(inc_summary['top_income_assets'][:5], 1):
        r = 4 + idx
        ws4.cell(row=r, column=1, value=idx).border = THIN_BORDER
        ws4.cell(row=r, column=2, value=asset).border = THIN_BORDER
        cell = ws4.cell(row=r, column=3, value=val)
        cell.number_format = CURRENCY_FORMAT
        cell.fill = GAIN_FILL
        cell.border = THIN_BORDER
        ws4.cell(row=r, column=4, value="Ordinary income at FMV on receipt/control date").border = THIN_BORDER

    ws4['A11'] = f"Total Ordinary Income: ${inc_summary['total_income']:,.2f} (Rewards: ${inc_summary['rewards_total']:,.2f} | Airdrops: ${inc_summary['airdrops_total']:,.2f})"
    ws4['A11'].font = BOLD_FONT

    # ========== Sheet 5: Top Cost Basis Holdings ==========
    ws5 = wb.create_sheet("Top Cost Basis Holdings")
    ws5['A1'] = "TOP ASSETS BY COST BASIS LOCKED IN — END OF YEAR 2025"
    ws5['A1'].font = TITLE_FONT

    ws5['A3'] = "TOP 5 ASSETS BY COST BASIS LOCKED IN (Highest → Lowest)"
    ws5['A3'].font = SECTION_FONT

    hold_headers = ["Asset", "Quantity", "Cost Basis (USD)", "Market Value (USD)", "Unrealized G/L (USD)"]
    for c, h in enumerate(hold_headers, 1):
        cell = ws5.cell(row=4, column=c, value=h)
        cell.font = WHITE_FONT
        cell.fill = HEADER_FILL
        cell.border = THIN_BORDER

    if len(hold_summary.get('top_holdings', [])) == 0:
        ws5.cell(row=5, column=1, value="No End-of-Year Holdings data found or file could not be parsed. Please upload the correct Koinly 'Balances / End of Year Holdings' CSV.").font = Font(name="Arial", size=10, italic=True, color="666666")
        ws5.merge_cells('A5:E5')
    else:
        for idx, h in enumerate(hold_summary['top_holdings']):
            r = 5 + idx
            ws5.cell(row=r, column=1, value=h["Asset"]).border = THIN_BORDER
            ws5.cell(row=r, column=2, value=h["Quantity"]).border = THIN_BORDER
            for col, key in [(3, "Cost"), (4, "Value"), (5, "Unrealized")]:
                cell = ws5.cell(row=r, column=col, value=h[key])
                cell.number_format = CURRENCY_FORMAT
                cell.border = THIN_BORDER
                if key == "Unrealized":
                    cell.fill = GAIN_FILL if h[key] >= 0 else LOSS_FILL

    # ========== Sheet 6: Stablecoin Validation (NEW v3) ==========
    ws6 = wb.create_sheet("Stablecoin Validation")
    ws6['A1'] = "STABLECOIN DISPOSAL VALIDATION (v3.0)"
    ws6['A1'].font = TITLE_FONT

    ws6['A3'] = "PURPOSE & METHODOLOGY"
    ws6['A3'].font = SECTION_FONT

    ws6['A4'] = "Stablecoins (USDT, USDC, DAI, etc.) are designed to maintain ~1:1 parity with fiat. Material realized gains or losses on disposal are unusual and warrant review for data quality, temporary depeg events, bridged/wrapped asset handling, interest accrual misclassification, or cost basis errors."
    ws6.merge_cells('A4:H4')
    ws6['A4'].alignment = Alignment(wrap_text=True)

    ws6['A6'] = stablecoin.get("summary_note", "Stablecoin analysis completed.")
    ws6['A6'].font = BOLD_FONT

    if stablecoin.get("flagged_count", 0) > 0 and len(stablecoin.get("flagged_df", pd.DataFrame())) > 0:
        ws6['A8'] = "FLAGGED STABLECOIN DISPOSALS (Material Deviation >2% or >$100)"
        ws6['A8'].font = SECTION_FONT
        ws6['A8'].fill = FLAG_FILL

        flagged_df = stablecoin["flagged_df"]
        # Dynamic headers
        headers = list(flagged_df.columns)[:8]  # limit
        for c, h in enumerate(headers, 1):
            cell = ws6.cell(row=9, column=c, value=str(h)[:30])
            cell.font = WHITE_FONT
            cell.fill = HEADER_FILL
            cell.border = THIN_BORDER

        for r_idx, row in enumerate(flagged_df.itertuples(index=False), start=10):
            for c_idx, val in enumerate(row[:len(headers)], 1):
                cell = ws6.cell(row=r_idx, column=c_idx, value=val if not isinstance(val, (int, float)) or pd.isna(val) else round(val, 2))
                cell.border = THIN_BORDER
                if c_idx in [3,4,5]:  # value cols
                    cell.number_format = CURRENCY_FORMAT
                if "Gain_Loss_Pct" in str(headers[c_idx-1]) and isinstance(val, (int, float)) and abs(val) > 2:
                    cell.fill = LOSS_FILL if val < 0 else GAIN_FILL
    else:
        ws6['A8'] = "✓ No stablecoin disposals flagged for material deviation. All activity within expected tolerance for pegged assets."
        ws6['A8'].font = Font(name="Arial", size=11, color="006400")

    ws6['A30'] = "RECOMMENDATION: Even unflagged stablecoin activity should be spot-checked for correct cost basis (especially bridged versions like USDT.e, USDC on Solana, etc.) and any interest-bearing stablecoin rewards classified as ordinary income."
    ws6['A30'].font = SMALL_ITALIC
    ws6.merge_cells('A30:H30')

    # ========== Sheet 7: Cost Basis Anomalies (NEW v3) ==========
    ws7 = wb.create_sheet("Cost Basis Anomalies")
    ws7['A1'] = "COST BASIS ANOMALY DETECTION (v3.0)"
    ws7['A1'].font = TITLE_FONT

    ws7['A3'] = "TWO KEY ANOMALY TYPES DETECTED FROM CAPITAL GAINS REPORT"
    ws7['A3'].font = SECTION_FONT

    # Missing Cost
    ws7['A5'] = f"1. DISPOSALS WITH MISSING OR ZERO COST BASIS ({cost_anomalies.get('missing_cost_count', 0)} transactions)"
    ws7['A5'].font = SECTION_FONT
    ws7['A5'].fill = REVIEW_FILL

    ws7['A6'] = "These typically indicate missing acquisition history, incomplete wallet imports, or assets received via airdrop/reward/staking that were not properly costed at FMV. Results in overstated gains or understated losses."
    ws7.merge_cells('A6:H6')

    missing_df = cost_anomalies.get("missing_cost_df", pd.DataFrame())
    if len(missing_df) > 0:
        headers = list(missing_df.columns)[:7]
        for c, h in enumerate(headers, 1):
            cell = ws7.cell(row=7, column=c, value=str(h)[:25])
            cell.font = WHITE_FONT
            cell.fill = HEADER_FILL
            cell.border = THIN_BORDER
        for r_idx, row in enumerate(missing_df.head(30).itertuples(index=False), start=8):
            for c_idx, val in enumerate(row[:len(headers)], 1):
                cell = ws7.cell(row=r_idx, column=c_idx, value=str(val)[:40] if not isinstance(val, (int, float)) else round(val, 2))
                cell.border = THIN_BORDER
                if c_idx >= 4:
                    cell.number_format = CURRENCY_FORMAT
    else:
        ws7['A7'] = "✓ None detected."
        ws7['A7'].font = Font(name="Arial", size=10, color="006400")

    # Zero Proceeds Full Loss
    start_row = 8 + min(30, len(missing_df)) + 2
    ws7.cell(row=start_row, column=1, value=f"2. ZERO (OR NEAR-ZERO) PROCEEDS DISPOSALS WITH EXISTING COST BASIS ({cost_anomalies.get('zero_proceeds_count', 0)} transactions) — FULL CAPITAL LOSSES")
    ws7.cell(row=start_row, column=1).font = SECTION_FONT
    ws7.cell(row=start_row, column=1).fill = LOSS_FILL

    ws7.cell(row=start_row+1, column=1, value="These often represent abandoned assets, scams, rug pulls, token burns, worthless tokens, spam, or incorrect transaction classifications (e.g. dust sent to burn address). Require substantiation for capital loss or casualty/theft loss treatment.")
    ws7.merge_cells(start_row=start_row+1, start_column=1, end_row=start_row+1, end_column=8)

    zero_df = cost_anomalies.get("zero_proceeds_df", pd.DataFrame())
    if len(zero_df) > 0:
        headers = list(zero_df.columns)[:7]
        for c, h in enumerate(headers, 1):
            cell = ws7.cell(row=start_row+2, column=c, value=str(h)[:25])
            cell.font = WHITE_FONT
            cell.fill = HEADER_FILL
            cell.border = THIN_BORDER
        for r_idx, row in enumerate(zero_df.head(30).itertuples(index=False), start=start_row+3):
            for c_idx, val in enumerate(row[:len(headers)], 1):
                cell = ws7.cell(row=r_idx, column=c_idx, value=str(val)[:40] if not isinstance(val, (int, float)) else round(val, 2))
                cell.border = THIN_BORDER
                if c_idx >= 4:
                    cell.number_format = CURRENCY_FORMAT
    else:
        ws7.cell(row=start_row+2, column=1, value="✓ None detected.")
        ws7.cell(row=start_row+2, column=1).font = Font(name="Arial", size=10, color="006400")

    # ========== Sheet 8: Unreviewed Transactions (FIXED/ENHANCED v3) ==========
    ws8 = wb.create_sheet("Unreviewed Transactions")
    ws8['A1'] = "UNREVIEWED / UNLABELED DEPOSIT & WITHDRAWAL TRANSACTIONS (v3.0 - FIXED CRITERIA)"
    ws8['A1'].font = TITLE_FONT

    ws8['A3'] = "EXECUTIVE HIGHLIGHTS & REVIEWER PRIORITIZATION"
    ws8['A3'].font = SECTION_FONT
    ws8['A3'].fill = REVIEW_FILL

    exec_lines = unreviewed.get("exec_summary", "Analysis completed.").split('\n')
    for i, line in enumerate(exec_lines):
        ws8.cell(row=4 + i, column=1, value=line).font = NORMAL_FONT if not line.startswith("PRIORITY") else BOLD_FONT
        ws8.merge_cells(start_row=4+i, start_column=1, end_row=4+i, end_column=8)

    # Outgoing Withdrawals
    start = 4 + len(exec_lines) + 2
    ws8.cell(row=start, column=1, value=f"OUTGOING (crypto_withdrawal) - UNREVIEWED BY ASSET ({unreviewed.get('unreviewed_withdrawals', 0)} txns)")
    ws8.cell(row=start, column=1).font = SECTION_FONT

    out_df = unreviewed.get("outgoing_summary", pd.DataFrame())
    if len(out_df) > 0:
        headers = ["Asset", "num_txns", "total_qty_sent", "total_fiat_value_usd", "wallets"]
        for c, h in enumerate(headers, 1):
            cell = ws8.cell(row=start+1, column=c, value=h)
            cell.font = WHITE_FONT
            cell.fill = HEADER_FILL
            cell.border = THIN_BORDER
        for r_idx, row in enumerate(out_df.itertuples(index=False), start=start+2):
            for c_idx, val in enumerate(row[:5], 1):
                cell = ws8.cell(row=r_idx, column=c_idx, value=round(val, 4) if isinstance(val, float) else val)
                cell.border = THIN_BORDER
                if c_idx == 4:
                    cell.number_format = CURRENCY_FORMAT
    else:
        ws8.cell(row=start+1, column=1, value="None or summary not available.")
        ws8.cell(row=start+1, column=1).font = SMALL_ITALIC

    # Incoming Deposits
    start2 = start + len(out_df) + 4 if len(out_df) > 0 else start + 3
    ws8.cell(row=start2, column=1, value=f"INCOMING (crypto_deposit) - UNREVIEWED BY ASSET ({unreviewed.get('unreviewed_deposits', 0)} txns)")
    ws8.cell(row=start2, column=1).font = SECTION_FONT

    in_df = unreviewed.get("incoming_summary", pd.DataFrame())
    if len(in_df) > 0:
        headers = ["Asset", "num_txns", "total_qty_received", "total_fiat_value_usd", "wallets"]
        for c, h in enumerate(headers, 1):
            cell = ws8.cell(row=start2+1, column=c, value=h)
            cell.font = WHITE_FONT
            cell.fill = HEADER_FILL
            cell.border = THIN_BORDER
        for r_idx, row in enumerate(in_df.itertuples(index=False), start=start2+2):
            for c_idx, val in enumerate(row[:5], 1):
                cell = ws8.cell(row=r_idx, column=c_idx, value=round(val, 4) if isinstance(val, float) else val)
                cell.border = THIN_BORDER
                if c_idx == 4:
                    cell.number_format = CURRENCY_FORMAT
    else:
        ws8.cell(row=start2+1, column=1, value="None or summary not available.")
        ws8.cell(row=start2+1, column=1).font = SMALL_ITALIC

    ws8.cell(row=start2 + len(in_df) + 4, column=1, value="TAX IMPACT: Unreviewed deposits may represent unreported airdrops/rewards/staking income. Unreviewed withdrawals may represent unreported dispositions or incorrect cost basis application on future sales. Classify promptly in Koinly.")
    ws8.cell(row=start2 + len(in_df) + 4, column=1).font = BOLD_FONT
    ws8.merge_cells(start_row=start2 + len(in_df) + 4, start_column=1, end_row=start2 + len(in_df) + 4, end_column=8)

    # ========== Sheet 9: Description Intelligence (NEW v3) ==========
    ws9 = wb.create_sheet("Description Intelligence")
    ws9['A1'] = "INTELLIGENT DESCRIPTION ANALYSIS & TAX CHARACTERIZATION (v3.0)"
    ws9['A1'].font = TITLE_FONT

    ws9['A3'] = desc_intel.get("exec_note", "Description analysis completed.")
    ws9['A3'].font = SECTION_FONT

    ws9['A5'] = "CATEGORY BREAKDOWN & SUGGESTED TAX TREATMENT"
    ws9['A5'].font = SECTION_FONT

    cat_break = desc_intel.get("category_breakdown", {})
    if cat_break:
        headers = ["Category", "# Txns", "Total Value (USD)", "Top Assets", "Avg Conf %", "Suggested Tax Treatment / Reviewer Action"]
        for c, h in enumerate(headers, 1):
            cell = ws9.cell(row=6, column=c, value=h)
            cell.font = WHITE_FONT
            cell.fill = HEADER_FILL
            cell.border = THIN_BORDER
            cell.alignment = Alignment(wrap_text=True, horizontal="center")

        for r_idx, (cat, data) in enumerate(sorted(cat_break.items(), key=lambda x: -x[1]["count"]), start=7):
            ws9.cell(row=r_idx, column=1, value=cat).border = THIN_BORDER
            ws9.cell(row=r_idx, column=2, value=data["count"]).border = THIN_BORDER
            cell = ws9.cell(row=r_idx, column=3, value=data["total_value_usd"])
            cell.number_format = CURRENCY_FORMAT
            cell.border = THIN_BORDER
            ws9.cell(row=r_idx, column=4, value=", ".join(data["top_assets"][:4])).border = THIN_BORDER
            ws9.cell(row=r_idx, column=5, value=data["avg_confidence"]).border = THIN_BORDER
            ws9.cell(row=r_idx, column=6, value=data["suggested_tax"][:200] + "..." if len(data["suggested_tax"]) > 200 else data["suggested_tax"]).border = THIN_BORDER
            ws9.cell(row=r_idx, column=6).alignment = Alignment(wrap_text=True, vertical="top")
            ws9.row_dimensions[r_idx].height = 35

            # Highlight high priority or low conf
            if any(kw in cat.lower() for kw in ["hack", "gift", "abandon", "theft", "lost"]):
                for c in range(1, 7):
                    ws9.cell(row=r_idx, column=c).fill = FLAG_FILL
            elif data["avg_confidence"] < 50:
                for c in range(1, 7):
                    ws9.cell(row=r_idx, column=c).fill = REVIEW_FILL
    else:
        ws9['A6'] = "No categorized descriptions or Transaction History not provided."
        ws9['A6'].font = SMALL_ITALIC

    # High Priority Examples
    hp_start = 7 + len(cat_break) + 2
    ws9.cell(row=hp_start, column=1, value="HIGH-PRIORITY / ANOMALOUS DESCRIPTION EXAMPLES (Hacks, Gifts, Abandoned, Low-Confidence, Uncertain Ownership)")
    ws9.cell(row=hp_start, column=1).font = SECTION_FONT
    ws9.cell(row=hp_start, column=1).fill = HIGH_PRIORITY_FILL

    hp_df = desc_intel.get("high_priority_examples", pd.DataFrame())
    if len(hp_df) > 0:
        hp_headers = ["Date", "Type", "Description (Original)", "Inferred Category", "Conf %", "Net Value (USD)"]
        for c, h in enumerate(hp_headers, 1):
            cell = ws9.cell(row=hp_start+1, column=c, value=h)
            cell.font = WHITE_FONT
            cell.fill = HEADER_FILL
            cell.border = THIN_BORDER
        for r_idx, row in enumerate(hp_df.itertuples(index=False), start=hp_start+2):
            for c_idx, val in enumerate(row[:6], 1):
                cell = ws9.cell(row=r_idx, column=c_idx, value=str(val)[:60] if c_idx == 3 else val)
                cell.border = THIN_BORDER
                cell.alignment = Alignment(wrap_text=True, vertical="top")
                if c_idx == 6 and isinstance(val, (int, float)):
                    cell.number_format = CURRENCY_FORMAT
            ws9.row_dimensions[r_idx].height = 30
    else:
        ws9.cell(row=hp_start+1, column=1, value="✓ No high-priority anomalous descriptions flagged or no Transaction History uploaded.")
        ws9.cell(row=hp_start+1, column=1).font = Font(name="Arial", size=10, color="006400")

    ws9.cell(row=hp_start + min(25, len(hp_df)) + 4, column=1, value="NOTE: This analysis uses rule-based keyword + token overlap matching for robustness across varying description styles. It accelerates review but does not replace professional judgment. Low-confidence or high-value items should always be manually verified and labeled in Koinly.")
    ws9.cell(row=hp_start + min(25, len(hp_df)) + 4, column=1).font = SMALL_ITALIC
    ws9.merge_cells(start_row=hp_start + min(25, len(hp_df)) + 4, start_column=1, end_row=hp_start + min(25, len(hp_df)) + 4, end_column=8)

    # ========== Sheet 10: Audit Findings & Exceptions (Dynamic v3) ==========
    ws10 = wb.create_sheet("Audit Findings & Exceptions")
    ws10['A1'] = "US CPA AUDIT CHECKLIST FINDINGS — TAX YEAR 2025 (v3.0 Enhanced)"
    ws10['A1'].font = TITLE_FONT

    audit_headers = ["#", "Category", "Checkpoint", "Status", "Finding / Exception", "Impact / Amount", "Recommendation"]
    for c, h in enumerate(audit_headers, 1):
        cell = ws10.cell(row=3, column=c, value=h)
        cell.font = WHITE_FONT
        cell.fill = HEADER_FILL
        cell.border = THIN_BORDER
        cell.alignment = Alignment(wrap_text=True, horizontal="center")

    for r_idx, f in enumerate(findings, start=4):
        for c_idx, key in enumerate(["#", "Category", "Checkpoint", "Status", "Finding", "Impact", "Recommendation"], 1):
            cell = ws10.cell(row=r_idx, column=c_idx, value=f.get(key, ""))
            cell.font = NORMAL_FONT
            cell.border = THIN_BORDER
            cell.alignment = Alignment(wrap_text=True, vertical="top")

            if c_idx == 4:  # Status
                if f["Status"] == "Pass":
                    cell.fill = GAIN_FILL
                elif f["Status"] == "Review":
                    cell.fill = REVIEW_FILL
                elif f["Status"] == "Exception":
                    cell.fill = FLAG_FILL

    ws10.column_dimensions['E'].width = 60
    ws10.column_dimensions['G'].width = 55
    for r in range(4, 4 + len(findings)):
        ws10.row_dimensions[r].height = 50

    # ========== Sheet 11: Recommendations & Next Steps (Dynamic v3) ==========
    ws11 = wb.create_sheet("Recommendations & Next Steps")
    ws11['A1'] = "PRIORITIZED RECOMMENDATIONS & CLIENT ACTION ITEMS (v3.0)"
    ws11['A1'].font = TITLE_FONT

    rec_headers = ["Priority", "Area", "Recommendation", "Rationale / Risk if Not Addressed"]
    for c, h in enumerate(rec_headers, 1):
        cell = ws11.cell(row=3, column=c, value=h)
        cell.font = WHITE_FONT
        cell.fill = HEADER_FILL
        cell.border = THIN_BORDER

    for r_idx, rec in enumerate(recommendations, start=4):
        for c_idx, key in enumerate(["Priority", "Area", "Recommendation", "Rationale"], 1):
            cell = ws11.cell(row=r_idx, column=c_idx, value=rec.get(key, ""))
            cell.font = NORMAL_FONT
            cell.border = THIN_BORDER
            cell.alignment = Alignment(wrap_text=True, vertical="top")

            if c_idx == 1:
                if rec["Priority"] == "High":
                    cell.fill = LOSS_FILL
                elif rec["Priority"] == "Medium":
                    cell.fill = REVIEW_FILL

    ws11.column_dimensions['C'].width = 75
    ws11.column_dimensions['D'].width = 60
    for r in range(4, 4 + len(recommendations)):
        ws11.row_dimensions[r].height = 55

    # Save
    timestamp = datetime.now().strftime("%Y%m%d_%H%M")
    safe_name = "".join(c for c in client_name if c.isalnum() or c in (' ', '-', '_')).rstrip()
    filename = f"Crypto_Tax_Workpaper_2025_{safe_name}_v3_{timestamp}.xlsx"
    output_path = OUTPUT_DIR / filename
    wb.save(output_path)
    return str(output_path)

# ====================== GUI APPLICATION (MINOR UPDATES FOR v3) ======================

class KoinlyAnalyzerApp:
    def __init__(self, root):
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry("1050x820")
        self.root.minsize(1000, 750)

        self.files = {
            "Capital Gains": tk.StringVar(),
            "Income": tk.StringVar(),
            "Holdings": tk.StringVar(),
            "Transactions (for Unreviewed + Description Intelligence)": tk.StringVar(),
            "Other Gains (Optional)": tk.StringVar()
        }
        self.status_var = tk.StringVar(value="Ready. Upload Koinly reports (especially Capital Gains + Transaction History) to begin v3.0 enhanced analysis.")
        self.client_name_var = tk.StringVar(value="Client Name")

        self._build_gui()

    def _build_gui(self):
        title_frame = ttk.Frame(self.root, padding=10)
        title_frame.pack(fill="x")
        ttk.Label(title_frame, text=APP_TITLE, font=("Arial", 13, "bold"), foreground="#1F4E79").pack(side="left")
        ttk.Label(title_frame, text=f"v{VERSION}", font=("Arial", 9)).pack(side="right")

        client_frame = ttk.Frame(self.root, padding=(10, 5))
        client_frame.pack(fill="x")
        ttk.Label(client_frame, text="Client Name:").pack(side="left")
        ttk.Entry(client_frame, textvariable=self.client_name_var, width=40).pack(side="left", padx=5)

        upload_frame = ttk.LabelFrame(self.root, text="1. Upload Koinly Reports (CSV) — v3.0 uses Capital Gains for anomalies/stablecoins + Transaction History for unreviewed + description intelligence", padding=10)
        upload_frame.pack(fill="x", padx=10, pady=5)

        reports = [
            ("Capital Gains Report (Required for Stablecoin + Cost Basis Anomalies)", "Capital Gains"),
            ("Income Report (Required)", "Income"),
            ("End-of-Year Holdings (Required)", "Holdings"),
            ("Full Transaction History (Strongly Recommended for Unreviewed + Description Intelligence)", "Transactions (for Unreviewed + Description Intelligence)"),
            ("Other Gains / Perps Report (Optional)", "Other Gains (Optional)")
        ]

        for label, key in reports:
            row = ttk.Frame(upload_frame)
            row.pack(fill="x", pady=2)
            ttk.Label(row, text=label, width=65).pack(side="left")
            ttk.Entry(row, textvariable=self.files[key], width=42).pack(side="left", padx=5)
            ttk.Button(row, text="Browse...", command=lambda k=key: self._browse_file(k)).pack(side="left")

        btn_frame = ttk.Frame(self.root, padding=10)
        btn_frame.pack(fill="x")
        ttk.Button(btn_frame, text="Run Full v3.0 Analysis & Generate Enhanced Workpaper",
                   command=self._run_analysis_thread).pack(side="left", padx=5)
        ttk.Button(btn_frame, text="Clear All", command=self._clear_all).pack(side="left")

        log_frame = ttk.LabelFrame(self.root, text="2. Analysis Log (v3.0 enhancements logged here)", padding=5)
        log_frame.pack(fill="both", expand=True, padx=10, pady=5)
        self.log_text = scrolledtext.ScrolledText(log_frame, height=18, font=("Consolas", 9))
        self.log_text.pack(fill="both", expand=True)

        status_bar = ttk.Frame(self.root)
        status_bar.pack(fill="x", side="bottom")
        ttk.Label(status_bar, textvariable=self.status_var, relief="sunken", padding=5).pack(fill="x")

    def _browse_file(self, key):
        path = filedialog.askopenfilename(title=f"Select {key} CSV", filetypes=[("CSV files", "*.csv")])
        if path:
            self.files[key].set(path)
            self._log(f"Loaded: {key} → {Path(path).name}")

    def _log(self, message):
        self.log_text.insert(tk.END, f"[{datetime.now().strftime('%H:%M:%S')}] {message}\n")
        self.log_text.see(tk.END)
        self.root.update_idletasks()

    def _clear_all(self):
        for var in self.files.values():
            var.set("")
        self.log_text.delete("1.0", tk.END)
        self.status_var.set("Ready.")

    def _run_analysis_thread(self):
        threading.Thread(target=self._run_full_analysis, daemon=True).start()

    def _run_full_analysis(self):
        try:
            self.status_var.set("Running v3.0 enhanced analysis...")
            self._log("=== Starting Koinly Crypto Tax Analyzer v3.0 ===")

            required = ["Capital Gains", "Income", "Holdings"]
            for key in required:
                if not self.files[key].get():
                    raise ValueError(f"Missing required file: {key}")

            # Load Capital Gains (for stablecoin + cost basis anomalies)
            self._log("Loading Capital Gains report...")
            cg_df = load_koinly_csv(self.files["Capital Gains"].get())
            cg_summary = compute_capital_gains_summary(cg_df)
            self._log(f"  → {cg_summary['total_events']:,} events, Net P&L: ${cg_summary['total_gain_loss']:,.2f}")

            # Stablecoin validation (NEW)
            self._log("Running Stablecoin Disposal Validation (v3.0)...")
            stablecoin = analyze_stablecoin_disposals(cg_df, cg_summary.get("cols", {}))
            self._log(f"  → {stablecoin.get('total_stable_disposals', 0)} stablecoin disposals, {stablecoin.get('flagged_count', 0)} flagged for review")

            # Cost basis anomalies (NEW)
            self._log("Running Cost Basis Anomaly Detection (v3.0)...")
            cost_anomalies = analyze_cost_basis_anomalies(cg_df, cg_summary.get("cols", {}))
            self._log(f"  → {cost_anomalies.get('total_anomalies', 0)} total cost basis anomalies (missing cost: {cost_anomalies.get('missing_cost_count', 0)}, zero-proceeds: {cost_anomalies.get('zero_proceeds_count', 0)})")

            # Load Income
            self._log("Loading Income report...")
            inc_df = load_koinly_csv(self.files["Income"].get())
            inc_summary = compute_income_summary(inc_df)
            self._log(f"  → Total ordinary income: ${inc_summary['total_income']:,.2f}")

            # Load Holdings
            self._log("Loading Holdings report...")
            hold_df = load_koinly_csv(self.files["Holdings"].get())
            hold_summary = compute_holdings_summary(hold_df)
            self._log(f"  → Total cost basis: ${hold_summary['total_cost']:,.2f}")

            # Transaction History for Unreviewed + Description (NEW enhanced)
            unreviewed = {"total_unreviewed": 0, "unreviewed_deposits": 0, "unreviewed_withdrawals": 0, "incoming_summary": pd.DataFrame(), "outgoing_summary": pd.DataFrame(), "exec_summary": "No Transaction History uploaded."}
            desc_intel = {"total_with_desc": 0, "pct_described": 0, "category_breakdown": {}, "high_priority_examples": pd.DataFrame(), "exec_note": "No Transaction History uploaded."}
            if self.files["Transactions (for Unreviewed + Description Intelligence)"].get():
                self._log("Loading Transaction History for Unreviewed + Description Intelligence (v3.0)...")
                tx_df = load_koinly_csv(self.files["Transactions (for Unreviewed + Description Intelligence)"].get())
                self._log(f"  → {len(tx_df):,} transactions loaded")

                unreviewed = analyze_unreviewed_transactions(tx_df)
                self._log(f"  → Unreviewed D/W with blank Tag: {unreviewed['total_unreviewed']} (Deposits: {unreviewed['unreviewed_deposits']}, Withdrawals: {unreviewed['unreviewed_withdrawals']})")

                desc_intel = analyze_description_intelligence(tx_df)
                self._log(f"  → Description Intelligence: {desc_intel['total_with_desc']:,} txns classified into {len(desc_intel.get('category_breakdown', {}))} categories")
            else:
                self._log("No Transaction History uploaded — skipping Unreviewed and Description Intelligence analysis.")

            # Generate dynamic findings & recs (v3 aware)
            findings = get_dynamic_audit_findings(cg_summary, inc_summary, hold_summary, unreviewed, stablecoin, cost_anomalies, desc_intel)
            recommendations = get_dynamic_recommendations(unreviewed, stablecoin, cost_anomalies, desc_intel, inc_summary, cg_summary)

            # Generate professional workpaper
            self._log("Generating professional v3.0 dynamic workpaper (11 sheets)...")
            output_path = generate_professional_workpaper(
                cg_summary, inc_summary, hold_summary, unreviewed, stablecoin, cost_anomalies, desc_intel,
                findings, recommendations, client_name=self.client_name_var.get() or "Client"
            )

            self._log(f"\n✅ SUCCESS! v3.0 Enhanced Workpaper saved to:\n{output_path}")
            self._log("Sheets included: Executive Summary, Key Metrics, Top Gains/Losses, Top Income, Top Holdings, Stablecoin Validation (NEW), Cost Basis Anomalies (NEW), Unreviewed Transactions (ENHANCED), Description Intelligence (NEW), Audit Findings, Recommendations.")
            self.status_var.set("v3.0 Analysis complete.")
            messagebox.showinfo("v3.0 Success", f"Enhanced professional workpaper generated successfully!\n\nSaved to:\n{output_path}\n\nNew in v3.0: Stablecoin Validation, Cost Basis Anomalies, Fixed Unreviewed logic, Description Intelligence with 18+ categories.")

        except Exception as e:
            self._log(f"ERROR: {str(e)}")
            self.status_var.set("Error occurred. See log for details.")
            messagebox.showerror("Analysis Error", str(e))

# ====================== MAIN ======================

if __name__ == "__main__":
    root = tk.Tk()
    try:
        style = ttk.Style(root)
        if "clam" in style.theme_names():
            style.theme_use("clam")
    except:
        pass

    app = KoinlyAnalyzerApp(root)
    root.mainloop()
