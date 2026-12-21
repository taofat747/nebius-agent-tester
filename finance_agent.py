from __future__ import annotations

from dataclasses import dataclass
from decimal import Decimal, ROUND_HALF_UP
from io import BytesIO
from typing import Any

from openpyxl import Workbook
from openpyxl.utils import get_column_letter
import pandas as pd

TOLERANCE = Decimal("0.05")


def _d(val: Any) -> Decimal:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return Decimal("0")
    return Decimal(str(val).replace(",", "").strip())


def _q(val: Decimal, places: str = "0.01") -> float:
    return float(val.quantize(Decimal(places), rounding=ROUND_HALF_UP))


def _div(num: Decimal, den: Decimal) -> float | None:
    if den == 0:
        return None
    return _q(num / den, "0.0001")


@dataclass
class ConsolidationResult:
    passed: bool
    checks: list[dict[str, Any]]
    consolidated_tb: pd.DataFrame
    summary: dict[str, float]
    ratios: dict[str, dict[str, float | None]]


def consolidate_and_verify(
    entities_df: pd.DataFrame,
    tb_df: pd.DataFrame,
    fx_rates: dict[str, Decimal] | None = None,
    ic_tolerance: Decimal = TOLERANCE,
) -> ConsolidationResult:
    """
    Expected columns:
      entities_df: entity_id, currency, ownership_pct (0.0 to 1.0), is_parent
      tb_df: entity_id, account_code, account_name, statement (BS|IS|CF),
             category, balance (debit positive, credit negative), is_intercompany,
             ic_counterparty_id, fx_type (SPOT|AVG|HIST)
    """
    fx_rates = {str(k).upper(): _d(v) for k, v in (fx_rates or {"GBP": 1}).items()}
    checks: list[dict[str, Any]] = []

    df = tb_df.copy()
    if df.empty:
        raise ValueError("trial_balance must contain at least one row.")

    for col, default in [
        ("entity_id", ""),
        ("account_code", ""),
        ("account_name", ""),
        ("statement", "BS"),
        ("category", "other"),
        ("balance", 0),
        ("is_intercompany", False),
        ("ic_counterparty_id", None),
        ("fx_type", "SPOT"),
    ]:
        if col not in df.columns:
            df[col] = default

    df["entity_id"] = df["entity_id"].fillna("").astype(str)
    df["account_code"] = df["account_code"].fillna("").astype(str)
    df["account_name"] = df["account_name"].fillna("").astype(str)
    df["statement"] = df["statement"].fillna("BS").astype(str).str.upper()
    df["category"] = df["category"].fillna("other").astype(str)
    df["balance_dec"] = df["balance"].apply(_d)
    df["is_intercompany"] = df["is_intercompany"].fillna(False).astype(bool)
    df["fx_type"] = df["fx_type"].fillna("SPOT").astype(str).str.upper()

    ent = entities_df.copy()
    if ent.empty:
        raise ValueError("entities must contain at least one row.")
    if "entity_id" not in ent.columns:
        raise ValueError("entities must include entity_id.")
    if "ownership_pct" not in ent.columns:
        ent["ownership_pct"] = 1.0
    if "is_parent" not in ent.columns:
        ent["is_parent"] = False
    if "currency" not in ent.columns:
        ent["currency"] = "GBP"

    ent["entity_id"] = ent["entity_id"].astype(str)
    ent["ownership_dec"] = ent["ownership_pct"].fillna(1.0).apply(_d)
    ent_map = ent.set_index("entity_id").to_dict(orient="index")

    # 1. Per-entity Trial Balance balance check
    for eid, grp in df.groupby("entity_id"):
        tb_sum = grp["balance_dec"].sum()
        ok = abs(tb_sum) <= ic_tolerance
        checks.append({
            "check": f"TB_BALANCE_{eid}",
            "passed": ok,
            "diff": _q(tb_sum),
            "detail": "Entity trial balance sum should equal 0 (debits +, credits -).",
        })

    # 2. FX translation to reporting currency
    def translate_row(row: pd.Series) -> Decimal:
        eid = row["entity_id"]
        ccy = str(ent_map.get(eid, {}).get("currency", "GBP")).upper()
        rate = fx_rates.get(ccy, Decimal("1"))
        return row["balance_dec"] * rate

    df["reporting_dec"] = df.apply(translate_row, axis=1)

    # 3. Intercompany reconciliation (before elimination)
    ic_df = df[df["is_intercompany"]].copy()
    ic_net = ic_df["reporting_dec"].sum() if not ic_df.empty else Decimal("0")
    ic_ok = abs(ic_net) <= ic_tolerance
    checks.append({
        "check": "INTERCOMPANY_RECONCILIATION",
        "passed": ic_ok,
        "diff": _q(ic_net),
        "detail": "Intercompany balances should net to ~0 before elimination.",
    })

    # 4. Eliminate intercompany lines (retain unmatched variance as an audit flag)
    non_ic_df = df[~df["is_intercompany"]].copy()
    consolidated = (
        non_ic_df.groupby(
            ["statement", "category", "account_code", "account_name"],
            as_index=False,
        )["reporting_dec"]
        .sum()
    )

    if not ic_ok:
        suspense_row = pd.DataFrame([{
            "statement": "BS",
            "category": "ic_suspense",
            "account_code": "99999",
            "account_name": "Intercompany Unreconciled Variance",
            "reporting_dec": ic_net,
        }])
        consolidated = pd.concat([consolidated, suspense_row], ignore_index=True)

    # 5. Category totals (signs normalized for reporting)
    def cat_sum(stmt: str, cat: str) -> Decimal:
        sub = consolidated[
            (consolidated["statement"] == stmt) & (consolidated["category"] == cat)
        ]
        return sub["reporting_dec"].sum() if not sub.empty else Decimal("0")

    revenue = -cat_sum("IS", "revenue")          # credits -> positive
    cogs = cat_sum("IS", "cogs")                # debits -> positive
    opex = cat_sum("IS", "opex")
    interest_exp = cat_sum("IS", "interest_expense")
    tax_exp = cat_sum("IS", "tax_expense")
    ebitda_adj = cat_sum("IS", "da")

    gross_profit = revenue - cogs
    ebit = gross_profit - opex
    ebt = ebit - interest_exp
    net_income = ebt - tax_exp
    ebitda = ebit + ebitda_adj

    cash = cat_sum("BS", "cash")
    ar = cat_sum("BS", "accounts_receivable")
    inventory = cat_sum("BS", "inventory")
    other_ca = cat_sum("BS", "other_current_assets")
    current_assets = cash + ar + inventory + other_ca

    ppe = cat_sum("BS", "ppe")
    other_nca = cat_sum("BS", "other_non_current_assets")
    total_assets = current_assets + ppe + other_nca

    ap = -cat_sum("BS", "accounts_payable")
    st_debt = -cat_sum("BS", "short_term_debt")
    other_cl = -cat_sum("BS", "other_current_liabilities")
    current_liabilities = ap + st_debt + other_cl

    lt_debt = -cat_sum("BS", "long_term_debt")
    other_ncl = -cat_sum("BS", "other_non_current_liabilities")
    total_liabilities = current_liabilities + lt_debt + other_ncl

    equity_ex_nci = -(cat_sum("BS", "equity") + net_income)

    # Non-controlling interest (NCI) on subsidiary net income
    nci_net_income = Decimal("0")
    for eid, meta in ent_map.items():
        if not bool(meta.get("is_parent", False)):
            own = meta["ownership_dec"]
            sub_is = df[(df["entity_id"] == eid) & (df["statement"] == "IS")]
            sub_rev = -sub_is[sub_is["category"] == "revenue"]["reporting_dec"].sum()
            sub_cost = sub_is[
                sub_is["category"].isin(["cogs", "opex", "interest_expense", "tax_expense"])
            ]["reporting_dec"].sum()
            sub_ni = sub_rev - sub_cost
            nci_net_income += sub_ni * (Decimal("1") - own)

    total_equity = equity_ex_nci + nci_net_income

    # 6. Consolidated Accounting Equation Check: A = L + E
    bs_diff = total_assets - (total_liabilities + total_equity)
    bs_ok = abs(bs_diff) <= ic_tolerance
    checks.append({
        "check": "BALANCE_SHEET_EQUATION",
        "passed": bs_ok,
        "diff": _q(bs_diff),
        "detail": "Total Assets must equal Total Liabilities + Total Equity.",
    })

    # 7. Cash Flow reconciliation (if CF rows provided)
    ocf = cat_sum("CF", "operating_cf")
    capex = cat_sum("CF", "capex")
    fcf = ocf - abs(capex)

    total_debt = st_debt + lt_debt
    capital_employed = total_assets - current_liabilities
    invested_capital = total_debt + total_equity - cash

    summary = {
        "revenue": _q(revenue),
        "gross_profit": _q(gross_profit),
        "ebit": _q(ebit),
        "ebitda": _q(ebitda),
        "net_income": _q(net_income),
        "nci_net_income": _q(nci_net_income),
        "cash": _q(cash),
        "current_assets": _q(current_assets),
        "total_assets": _q(total_assets),
        "current_liabilities": _q(current_liabilities),
        "total_liabilities": _q(total_liabilities),
        "total_debt": _q(total_debt),
        "total_equity": _q(total_equity),
        "operating_cf": _q(ocf),
        "free_cash_flow": _q(fcf),
    }

    # 8. Comprehensive Financial Ratios
    ratios: dict[str, dict[str, float | None]] = {
        "liquidity": {
            "current_ratio": _div(current_assets, current_liabilities),
            "quick_ratio": _div(current_assets - inventory, current_liabilities),
            "cash_ratio": _div(cash, current_liabilities),
            "working_capital": _q(current_assets - current_liabilities),
        },
        "solvency_leverage": {
            "debt_to_equity": _div(total_debt, total_equity),
            "debt_to_assets": _div(total_debt, total_assets),
            "equity_ratio": _div(total_equity, total_assets),
            "interest_coverage": _div(ebit, interest_exp),
            "net_debt_to_ebitda": _div(total_debt - cash, ebitda),
        },
        "profitability": {
            "gross_margin": _div(gross_profit, revenue),
            "operating_margin": _div(ebit, revenue),
            "ebitda_margin": _div(ebitda, revenue),
            "net_margin": _div(net_income, revenue),
            "return_on_assets_roa": _div(net_income, total_assets),
            "return_on_equity_roe": _div(net_income, total_equity),
            "roce": _div(ebit, capital_employed),
            "roic_approx": _div(ebit * (Decimal("1") - _d(0.25)), invested_capital),
        },
        "efficiency": {
            "asset_turnover": _div(revenue, total_assets),
            "receivables_turnover": _div(revenue, ar),
            "dso_days": _div(ar * Decimal("365"), revenue),
            "inventory_turnover": _div(cogs, inventory),
            "dio_days": _div(inventory * Decimal("365"), cogs),
            "payables_turnover": _div(cogs, ap),
            "dpo_days": _div(ap * Decimal("365"), cogs),
        },
        "cash_flow": {
            "ocf_to_sales": _div(ocf, revenue),
            "ocf_to_current_liabilities": _div(ocf, current_liabilities),
            "fcf_to_debt": _div(fcf, total_debt),
            "cash_conversion_ocf_to_ni": _div(ocf, net_income),
        },
    }
    ratios["efficiency"]["cash_conversion_cycle_days"] = (
        None
        if None in (
            ratios["efficiency"]["dso_days"],
            ratios["efficiency"]["dio_days"],
            ratios["efficiency"]["dpo_days"],
        )
        else _q(
            Decimal(str(ratios["efficiency"]["dso_days"]))
            + Decimal(str(ratios["efficiency"]["dio_days"]))
            - Decimal(str(ratios["efficiency"]["dpo_days"])),
            "0.01",
        )
    )

    all_passed = all(c["passed"] for c in checks)
    return ConsolidationResult(
        passed=all_passed,
        checks=checks,
        consolidated_tb=consolidated,
        summary=summary,
        ratios=ratios,
    )
def build_live_formula_workbook(
    entities: list[dict[str, Any]],
    tb_rows: list[dict[str, Any]],
    fx_rates: dict[str, float] | None = None,
) -> bytes:
    """Build a multi-sheet .xlsx workbook with live Excel formulas."""
    rates = {str(k).upper(): float(v) for k, v in (fx_rates or {"GBP": 1.0, "USD": 0.8}).items()}
    wb = Workbook()

    # 1. Assumptions & FX
    ws_fx = wb.active
    ws_fx.title = "Assumptions"
    ws_fx.append(["Currency", "FX_Rate"])
    fx_row_map: dict[str, int] = {}
    for idx, (ccy, rate) in enumerate(rates.items(), start=2):
        ws_fx.append([ccy, rate])
        fx_row_map[ccy] = idx

    # 2. Trial Balance (raw inputs + live FX translation formula)
    ws_tb = wb.create_sheet("Trial_Balance")
    ws_tb.append([
        "entity_id",
        "currency",
        "account_code",
        "account_name",
        "statement",
        "category",
        "balance_local",
        "fx_rate",
        "balance_reporting",
    ])

    ent_ccy = {
        str(e.get("entity_id", "")): str(e.get("currency", "GBP")).upper()
        for e in entities
    }

    for r_idx, row in enumerate(tb_rows, start=2):
        eid = str(row.get("entity_id", ""))
        ccy = ent_ccy.get(eid, "GBP")
        fx_cell = f"Assumptions!$B${fx_row_map.get(ccy, 2)}"
        ws_tb.append([
            eid,
            ccy,
            row.get("account_code", ""),
            row.get("account_name", ""),
            str(row.get("statement", "BS")).upper(),
            str(row.get("category", "other")),
            float(row.get("balance", 0) or 0),
            f"={fx_cell}",
            f"=G{r_idx}*H{r_idx}",
        ])

    last_row = max(2, len(tb_rows) + 1)

    # 3. Statements & Live Formulas
    ws_fs = wb.create_sheet("Statements")
    ws_fs.append(["Line Item", "Amount (Reporting)", "Formula / Notes"])

    def sumifs_formula(stmt: str, cat: str, negate: bool = False) -> str:
        expr = (
            f'SUMIFS(Trial_Balance!$I$2:$I${last_row},'
            f'Trial_Balance!$E$2:$E${last_row},"{stmt}",'
            f'Trial_Balance!$F$2:$F${last_row},"{cat}")'
        )
        return f"=-({expr})" if negate else f"={expr}"

    lines = [
        ("Revenue", sumifs_formula("IS", "revenue", negate=True), "Credits normalized positive"),
        ("COGS", sumifs_formula("IS", "cogs", negate=False), "Debits positive"),
        ("Gross Profit", "=B2-B3", "Revenue - COGS"),
        ("OpEx", sumifs_formula("IS", "opex", negate=False), ""),
        ("EBIT", "=B4-B5", "Gross Profit - OpEx"),
        ("Interest Expense", sumifs_formula("IS", "interest_expense", negate=False), ""),
        ("Tax Expense", sumifs_formula("IS", "tax_expense", negate=False), ""),
        ("Net Income", "=B6-B7-B8", "EBIT - Interest - Tax"),
        ("Cash", sumifs_formula("BS", "cash", negate=False), ""),
        ("Accounts Receivable", sumifs_formula("BS", "accounts_receivable", negate=False), ""),
        ("Inventory", sumifs_formula("BS", "inventory", negate=False), ""),
        ("Total Assets", "=SUM(B10:B12)", "Expand range if adding PPE/other assets"),
        ("Accounts Payable", sumifs_formula("BS", "accounts_payable", negate=True), ""),
        ("Long-Term Debt", sumifs_formula("BS", "long_term_debt", negate=True), ""),
        ("Total Liabilities", "=B14+B15", ""),
        ("Opening Equity", sumifs_formula("BS", "equity", negate=True), ""),
        ("Total Equity", "=B17+B9", "Opening Equity + Net Income"),
        ("Balance Check (A - L - E)", "=B13-(B16+B18)", "Should equal 0"),
    ]

    bold_labels = {
        "Gross Profit",
        "EBIT",
        "Net Income",
        "Total Assets",
        "Total Liabilities",
        "Total Equity",
    }

    for row_num, (label, formula, note) in enumerate(lines, start=2):
        ws_fs.append([label, formula, note])
        if label in bold_labels:
            ws_fs[f"A{row_num}"].font = ws_fs[f"A{row_num}"].font.copy(bold=True)

    for ws in (ws_fx, ws_tb, ws_fs):
        for col_idx in range(1, ws.max_column + 1):
            col_letter = get_column_letter(col_idx)
            ws.column_dimensions[col_letter].width = 24

    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()
