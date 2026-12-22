from __future__ import annotations

from dataclasses import dataclass
from io import BytesIO
import re
from typing import Any

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import column_index_from_string, get_column_letter

_CELL_REF_RE = re.compile(r"^\$?[A-Za-z]{1,3}\$?\d+$")

_HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
_SUBHEADER_FILL = PatternFill("solid", fgColor="D9E1F2")
_KPI_FILL = PatternFill("solid", fgColor="F2F5F9")
_HEADER_FONT = Font(color="FFFFFF", bold=True, size=11)
_SUBHEADER_FONT = Font(color="1F4E78", bold=True, size=11)
_TITLE_FONT = Font(color="1F4E78", bold=True, size=16)
_KPI_VAL_FONT = Font(color="0F172A", bold=True, size=14)
_THIN_SIDE = Side(style="thin", color="CBD5E1")
_CARD_BORDER = Border(
    left=_THIN_SIDE, right=_THIN_SIDE, top=_THIN_SIDE, bottom=_THIN_SIDE
)

_COL_ALIASES: dict[str, list[str]] = {
    "entity_id": ["entity_id", "entity", "company", "subsidiary", "legal_entity"],
    "account_code": ["account_code", "acct_code", "code", "gl_code", "account_no"],
    "account_name": ["account_name", "account", "description", "line_item", "name"],
    "statement": ["statement", "stmt", "fs_type", "report", "type"],
    "category": ["category", "cat", "group", "classification", "account_type", "fs_line"],
    "balance": ["balance", "amount", "ending_balance", "value", "net_amount", "total"],
    "debit": ["debit", "dr"],
    "credit": ["credit", "cr"],
}


@dataclass
class ConsolidationResult:
    passed: bool
    checks: dict[str, Any]
    summary: dict[str, Any]
    ratios: dict[str, Any]
    mapped_columns: dict[str, str]
    unmapped_columns: list[str]
    warnings: list[str]


def _validate_formula(value: Any) -> Any:
    if not isinstance(value, str):
        return value
    s = value.strip()
    if s.startswith("="):
        if s.count("(") != s.count(")"):
            raise ValueError(f"Unbalanced parentheses in formula: {value!r}")
        return s
    return value


def _col_to_index(col: str | int) -> int:
    if isinstance(col, int):
        return col
    c = str(col).strip().upper()
    return column_index_from_string(c) if c.isalpha() else int(c)


def _split_ref(ref: str) -> tuple[int, int]:
    clean = ref.replace("$", "").strip().upper()
    m = re.match(r"^([A-Z]+)(\d+)$", clean)
    if not m:
        raise ValueError(f"Invalid cell reference: {ref}")
    return column_index_from_string(m.group(1)), int(m.group(2))


def _auto_fit_columns(ws, min_width: int = 14, max_width: int = 40) -> None:
    for col in ws.columns:
        letter = get_column_letter(col[0].column)
        longest = 0
        for cell in col[:200]:
            val = "" if cell.value is None else str(cell.value)
            if not val.startswith("="):
                longest = max(longest, len(val))
        ws.column_dimensions[letter].width = max(
            min_width, min(max_width, longest + 4)
        )


def _style_header_row(ws, row_idx: int, max_col: int) -> None:
    for c in range(1, max_col + 1):
        cell = ws.cell(row=row_idx, column=c)
        cell.fill = _HEADER_FILL
        cell.font = _HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = _CARD_BORDER


def inspect_excel_workbook(excel_bytes: bytes, max_rows: int = 20) -> str:
    """Inspect all sheets in an .xlsx workbook and return a concise markdown summary."""
    wb = load_workbook(BytesIO(excel_bytes), data_only=True)
    parts: list[str] = [f"Sheets ({len(wb.sheetnames)}): {wb.sheetnames}"]
    for name in wb.sheetnames:
        ws = wb[name]
        parts.append(f"\n### Sheet: `{name}` ({ws.max_row} rows x {ws.max_column} cols)")
        rows_preview: list[str] = []
        for r_idx, row in enumerate(
            ws.iter_rows(min_row=1, max_row=min(max_rows, ws.max_row), values_only=True),
            start=1,
        ):
            if any(v is not None and str(v).strip() != "" for v in row):
                vals = ["" if v is None else str(v) for v in row]
                rows_preview.append(f"Row {r_idx}: " + " | ".join(vals[:12]))
        parts.append("\n".join(rows_preview) if rows_preview else "(empty)")
    return "\n".join(parts)


def _map_columns(df: pd.DataFrame) -> tuple[dict[str, str], list[str]]:
    norm_to_orig = {
        str(c).strip().lower().replace(" ", "_"): str(c) for c in df.columns
    }
    mapped: dict[str, str] = {}
    used_orig: set[str] = set()
    for canonical, aliases in _COL_ALIASES.items():
        for alias in aliases:
            if alias in norm_to_orig and norm_to_orig[alias] not in used_orig:
                mapped[canonical] = norm_to_orig[alias]
                used_orig.add(norm_to_orig[alias])
                break
    unmapped = [str(c) for c in df.columns if str(c) not in used_orig]
    return mapped, unmapped


def consolidate_and_verify(
    entities_df: pd.DataFrame,
    tb_df: pd.DataFrame,
    fx_rates: dict[str, float] | None = None,
) -> ConsolidationResult:
    """Consolidate trial balance rows with alias mapping and strict zero-data guardrails."""
    rates = {
        str(k).upper(): float(v)
        for k, v in (fx_rates or {"GBP": 1.0, "USD": 0.8}).items()
    }
    warnings: list[str] = []

    if tb_df is None or tb_df.empty:
        return ConsolidationResult(
            passed=False,
            checks={"empty_tb": True, "schema_valid": False},
            summary={},
            ratios={},
            mapped_columns={},
            unmapped_columns=[],
            warnings=["Input trial balance table is empty."],
        )

    mapped, unmapped = _map_columns(tb_df)
    has_amount = "balance" in mapped or ("debit" in mapped and "credit" in mapped)
    has_classification = "category" in mapped or "statement" in mapped

    if not has_amount:
        warnings.append(
            "Could not detect a numeric balance column (expected 'balance', 'amount', or 'debit'/'credit')."
        )
    if not has_classification:
        warnings.append(
            "Could not detect 'statement' or 'category' columns. This file may already be a formatted financial statement rather than a raw trial balance."
        )

    df = tb_df.copy()
    if "entity_id" in mapped:
        df["_entity_id"] = df[mapped["entity_id"]].fillna("PARENT").astype(str)
    else:
        df["_entity_id"] = "PARENT"

    ent_ccy: dict[str, str] = {}
    if entities_df is not None and not entities_df.empty and "entity_id" in entities_df.columns:
        ccy_col = "currency" if "currency" in entities_df.columns else None
        for _, row in entities_df.iterrows():
            eid = str(row.get("entity_id", ""))
            ent_ccy[eid] = str(row.get(ccy_col, "GBP") if ccy_col else "GBP").upper()

    df["_currency"] = df["_entity_id"].map(lambda e: ent_ccy.get(e, "GBP"))
    df["_fx_rate"] = df["_currency"].map(lambda c: rates.get(str(c).upper(), 1.0))

    if "balance" in mapped:
        raw_bal = pd.to_numeric(df[mapped["balance"]], errors="coerce").fillna(0.0)
    elif "debit" in mapped and "credit" in mapped:
        dr = pd.to_numeric(df[mapped["debit"]], errors="coerce").fillna(0.0)
        cr = pd.to_numeric(df[mapped["credit"]], errors="coerce").fillna(0.0)
        raw_bal = dr - cr
    else:
        raw_bal = pd.Series([0.0] * len(df), index=df.index)

    df["_bal_rep"] = raw_bal * df["_fx_rate"]

    if "statement" in mapped:
        stmt_s = df[mapped["statement"]].astype(str).str.strip().str.upper()
    else:
        stmt_s = pd.Series([""] * len(df), index=df.index)

    if "category" in mapped:
        cat_s = (
            df[mapped["category"]]
            .astype(str)
            .str.strip()
            .str.lower()
            .str.replace(" ", "_")
        )
    else:
        cat_s = pd.Series([""] * len(df), index=df.index)

    def cat_sum(stmt: str, aliases: list[str]) -> float:
        mask = cat_s.isin(aliases)
        if stmt_s.any():
            mask = mask & (stmt_s == stmt)
        return float(df.loc[mask, "_bal_rep"].sum())

    revenue = -cat_sum("IS", ["revenue", "sales", "turnover", "income"])
    cogs = cat_sum("IS", ["cogs", "cost_of_goods_sold", "cost_of_sales", "direct_costs"])
    opex = cat_sum("IS", ["opex", "operating_expenses", "sga", "admin_expenses"])
    interest = cat_sum("IS", ["interest_expense", "interest", "finance_costs"])
    tax = cat_sum("IS", ["tax_expense", "tax", "income_tax"])
    gross_profit = revenue - cogs
    ebit = gross_profit - opex
    net_income = ebit - interest - tax

    cash = cat_sum("BS", ["cash", "cash_and_equivalents"])
    ar = cat_sum("BS", ["accounts_receivable", "trade_receivables", "receivables"])
    inventory = cat_sum("BS", ["inventory", "stock"])
    ppe = cat_sum("BS", ["ppe", "fixed_assets", "property_plant_equipment"])
    total_assets = cash + ar + inventory + ppe

    ap = -cat_sum("BS", ["accounts_payable", "trade_payables", "payables"])
    debt = -cat_sum("BS", ["long_term_debt", "debt", "borrowings", "loans"])
    total_liabilities = ap + debt

    opening_equity = -cat_sum("BS", ["equity", "share_capital", "retained_earnings"])
    total_equity = opening_equity + net_income

    balance_diff = total_assets - (total_liabilities + total_equity)
    has_nonzero_activity = any(
        abs(v) > 1e-6
        for v in (revenue, cogs, opex, total_assets, total_liabilities, opening_equity)
    )
    if not has_nonzero_activity:
        warnings.append(
            "All mapped financial totals are 0.0. Use edit_workbook_structure or build_fpa_model_workbook after inspecting all sheets."
        )

    schema_valid = has_amount and has_classification and has_nonzero_activity
    passed = schema_valid and abs(balance_diff) < 1e-6

    summary = {
        "revenue": round(revenue, 2),
        "cogs": round(cogs, 2),
        "gross_profit": round(gross_profit, 2),
        "opex": round(opex, 2),
        "ebit": round(ebit, 2),
        "net_income": round(net_income, 2),
        "total_assets": round(total_assets, 2),
        "total_liabilities": round(total_liabilities, 2),
        "total_equity": round(total_equity, 2),
        "balance_diff": round(balance_diff, 2),
    }
    ratios = {
        "gross_margin_pct": round((gross_profit / revenue) * 100, 2) if revenue else None,
        "ebit_margin_pct": round((ebit / revenue) * 100, 2) if revenue else None,
        "net_margin_pct": round((net_income / revenue) * 100, 2) if revenue else None,
        "debt_to_equity": round(total_liabilities / total_equity, 2) if total_equity else None,
    }
    checks = {
        "schema_valid": schema_valid,
        "has_nonzero_activity": has_nonzero_activity,
        "balance_sheet_balanced": abs(balance_diff) < 1e-6 if schema_valid else False,
        "row_count": int(len(df)),
    }
    return ConsolidationResult(
        passed=passed,
        checks=checks,
        summary=summary,
        ratios=ratios,
        mapped_columns=mapped,
        unmapped_columns=unmapped,
        warnings=warnings,
    )


def build_live_formula_workbook(
    entities: list[dict[str, Any]],
    tb_rows: list[dict[str, Any]],
    fx_rates: dict[str, float] | None = None,
) -> bytes:
    """Build a polished multi-sheet .xlsx workbook with live Excel formulas."""
    rates = {
        str(k).upper(): float(v)
        for k, v in (fx_rates or {"GBP": 1.0, "USD": 0.8}).items()
    }
    wb = Workbook()

    # 1. Executive Summary
    ws_exec = wb.active
    ws_exec.title = "Executive_Summary"
    ws_exec["A1"] = "Consolidated Financial Summary"
    ws_exec["A1"].font = _TITLE_FONT
    ws_exec.row_dimensions[1].height = 28

    kpis = [
        ("Revenue", "=Statements!B2", "#,##0.00"),
        ("Gross Profit", "=Statements!B4", "#,##0.00"),
        ("Net Income", "=Statements!B9", "#,##0.00"),
        ("Total Assets", "=Statements!B13", "#,##0.00"),
        ("Balance Check", "=Statements!B19", "#,##0.00"),
    ]
    for i, (lbl, formula, fmt) in enumerate(kpis):
        col = 1 + i * 2
        c_lbl = ws_exec.cell(row=3, column=col, value=lbl)
        c_val = ws_exec.cell(row=4, column=col, value=formula)
        c_lbl.font = Font(bold=True, size=10, color="334155")
        c_val.font = _KPI_VAL_FONT
        c_val.number_format = fmt
        for r in (3, 4):
            c = ws_exec.cell(row=r, column=col)
            c.fill = _KPI_FILL
            c.border = _CARD_BORDER
            c.alignment = Alignment(horizontal="center", vertical="center")

    # 2. Assumptions & FX
    ws_fx = wb.create_sheet("Assumptions")
    ws_fx.append(["Currency", "FX_Rate"])
    _style_header_row(ws_fx, 1, 2)
    fx_row_map: dict[str, int] = {}
    for idx, (ccy, rate) in enumerate(rates.items(), start=2):
        ws_fx.append([ccy, rate])
        ws_fx.cell(row=idx, column=2).number_format = "0.0000"
        fx_row_map[ccy] = idx

    # 3. Trial Balance
    ws_tb = wb.create_sheet("Trial_Balance")
    headers = [
        "entity_id",
        "currency",
        "account_code",
        "account_name",
        "statement",
        "category",
        "balance_local",
        "fx_rate",
        "balance_reporting",
    ]
    ws_tb.append(headers)
    _style_header_row(ws_tb, 1, len(headers))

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
        ws_tb.cell(row=r_idx, column=7).number_format = "#,##0.00"
        ws_tb.cell(row=r_idx, column=8).number_format = "0.0000"
        ws_tb.cell(row=r_idx, column=9).number_format = "#,##0.00"

    last_row = max(2, len(tb_rows) + 1)

    # 4. Statements
    ws_fs = wb.create_sheet("Statements")
    ws_fs.append(["Line Item", "Amount (Reporting)", "Formula / Notes"])
    _style_header_row(ws_fs, 1, 3)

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
        "Balance Check (A - L - E)",
    }
    for row_num, (label, formula, note) in enumerate(lines, start=2):
        ws_fs.append([label, formula, note])
        c_val = ws_fs.cell(row=row_num, column=2)
        c_val.number_format = "#,##0.00"
        if label in bold_labels:
            ws_fs.cell(row=row_num, column=1).font = Font(bold=True, color="0F172A")
            c_val.font = Font(bold=True, color="0F172A")
            ws_fs.cell(row=row_num, column=1).fill = _SUBHEADER_FILL
            c_val.fill = _SUBHEADER_FILL

    for ws in (ws_exec, ws_fx, ws_tb, ws_fs):
        _auto_fit_columns(ws)

    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


def build_fpa_model_workbook(
    company_name: str = "Company",
    currency: str = "GBP",
    base_year: int = 2026,
    base_revenue: float = 1_000_000.0,
    revenue_growth_pct: float = 15.0,
    cogs_pct: float = 40.0,
    opex_pct: float = 35.0,
    tax_rate_pct: float = 25.0,
    years: int = 3,
) -> bytes:
    """Build a driver-based multi-sheet FP&A Forecast & Dashboard workbook with live formulas."""
    wb = Workbook()

    # 1. Dashboard
    ws_dash = wb.active
    ws_dash.title = "Dashboard"
    ws_dash["A1"] = f"{company_name} — FP&A Forecast Dashboard ({currency})"
    ws_dash["A1"].font = _TITLE_FONT
    ws_dash.row_dimensions[1].height = 28

    last_yr_col = get_column_letter(2 + years)
    kpis = [
        (f"Base Revenue ({base_year})", "=Forecast_Model!B2", "#,##0"),
        (f"Year +{years} Revenue", f"=Forecast_Model!{last_yr_col}2", "#,##0"),
        (f"Year +{years} Gross Margin", f"=Forecast_Model!{last_yr_col}5", "0.0%"),
        (f"Year +{years} Net Income", f"=Forecast_Model!{last_yr_col}10", "#,##0"),
    ]
    for i, (lbl, formula, fmt) in enumerate(kpis):
        col = 1 + i * 2
        c_lbl = ws_dash.cell(row=3, column=col, value=lbl)
        c_val = ws_dash.cell(row=4, column=col, value=formula)
        c_lbl.font = Font(bold=True, size=10, color="334155")
        c_val.font = _KPI_VAL_FONT
        c_val.number_format = fmt
        for r in (3, 4):
            c = ws_dash.cell(row=r, column=col)
            c.fill = _KPI_FILL
            c.border = _CARD_BORDER
            c.alignment = Alignment(horizontal="center", vertical="center")

    # 2. Assumptions
    ws_a = wb.create_sheet("Assumptions")
    ws_a.append(["Driver", "Value", "Notes"])
    _style_header_row(ws_a, 1, 3)
    assumptions = [
        ("Base Year Revenue", float(base_revenue), currency, "#,##0"),
        ("Annual Revenue Growth %", float(revenue_growth_pct) / 100.0, "YoY top-line growth", "0.0%"),
        ("COGS % of Revenue", float(cogs_pct) / 100.0, "Direct cost ratio", "0.0%"),
        ("OpEx % of Revenue", float(opex_pct) / 100.0, "SG&A + R&D ratio", "0.0%"),
        ("Effective Tax Rate %", float(tax_rate_pct) / 100.0, "Corporate tax rate", "0.0%"),
    ]
    for r_idx, (drv, val, note, fmt) in enumerate(assumptions, start=2):
        ws_a.append([drv, val, note])
        ws_a.cell(row=r_idx, column=2).number_format = fmt

    # 3. Forecast Model
    ws_m = wb.create_sheet("Forecast_Model")
    yr_headers = ["Line Item"] + [f"FY{base_year + i}" for i in range(years + 1)]
    ws_m.append(yr_headers)
    _style_header_row(ws_m, 1, len(yr_headers))

    rows_meta = [
        ("Revenue", "#,##0", True),
        ("COGS", "#,##0", False),
        ("Gross Profit", "#,##0", True),
        ("Gross Margin %", "0.0%", False),
        ("OpEx", "#,##0", False),
        ("EBIT", "#,##0", True),
        ("EBIT Margin %", "0.0%", False),
        ("Taxes", "#,##0", False),
        ("Net Income", "#,##0", True),
        ("Net Margin %", "0.0%", False),
    ]
    for r_off, (label, _, is_bold) in enumerate(rows_meta, start=2):
        c = ws_m.cell(row=r_off, column=1, value=label)
        if is_bold:
            c.font = Font(bold=True, color="0F172A")
            c.fill = _SUBHEADER_FILL

    for i in range(years + 1):
        col_idx = 2 + i
        col = get_column_letter(col_idx)
        prev = get_column_letter(col_idx - 1)
        ws_m.cell(row=2, column=col_idx, value="=Assumptions!$B$2" if i == 0 else f"={prev}2*(1+Assumptions!$B$3)")
        ws_m.cell(row=3, column=col_idx, value=f"={col}2*Assumptions!$B$4")
        ws_m.cell(row=4, column=col_idx, value=f"={col}2-{col}3")
        ws_m.cell(row=5, column=col_idx, value=f"=IFERROR({col}4/{col}2,0)")
        ws_m.cell(row=6, column=col_idx, value=f"={col}2*Assumptions!$B$5")
        ws_m.cell(row=7, column=col_idx, value=f"={col}4-{col}6")
        ws_m.cell(row=8, column=col_idx, value=f"=IFERROR({col}7/{col}2,0)")
        ws_m.cell(row=9, column=col_idx, value=f"=MAX(0,{col}7*Assumptions!$B$6)")
        ws_m.cell(row=10, column=col_idx, value=f"={col}7-{col}9")
        ws_m.cell(row=11, column=col_idx, value=f"=IFERROR({col}10/{col}2,0)")

        for r_off, (_, fmt, is_bold) in enumerate(rows_meta, start=2):
            cell = ws_m.cell(row=r_off, column=col_idx)
            cell.number_format = fmt
            if is_bold:
                cell.font = Font(bold=True, color="0F172A")
                cell.fill = _SUBHEADER_FILL

    # Add Revenue & Net Income Chart on Dashboard
    bar = BarChart()
    bar.title = "Revenue Forecast"
    data_ref = Reference(ws_m, min_col=1, min_row=2, max_col=2 + years, max_row=2)
    cats_ref = Reference(ws_m, min_col=2, min_row=1, max_col=2 + years, max_row=1)
    bar.add_data(data_ref, from_rows=True, titles_from_data=True)
    bar.set_categories(cats_ref)
    ws_dash.add_chart(bar, "A7")

    line = LineChart()
    line.title = "Net Income Trend"
    ni_ref = Reference(ws_m, min_col=1, min_row=10, max_col=2 + years, max_row=10)
    line.add_data(ni_ref, from_rows=True, titles_from_data=True)
    line.set_categories(cats_ref)
    ws_dash.add_chart(line, "J7")

    for ws in (ws_dash, ws_a, ws_m):
        _auto_fit_columns(ws)

    out = BytesIO()
    wb.save(out)
    return out.getvalue()


def apply_workbook_operations(
    excel_bytes: bytes | None,
    operations: list[dict[str, Any]],
) -> tuple[bytes, dict[str, Any]]:
    """Execute declarative workbook operations on an existing .xlsx (or a blank Workbook if None)."""
    wb = (
        load_workbook(BytesIO(excel_bytes), data_only=False)
        if excel_bytes
        else Workbook()
    )
    applied: list[dict[str, Any]] = []
    errors: list[str] = []

    def _resolve_sheet(op_spec: dict[str, Any]):
        sheet_name = op_spec.get("sheet")
        if sheet_name and sheet_name in wb.sheetnames:
            return sheet_name, wb[sheet_name]
        fallback = wb.sheetnames[0]
        return fallback, wb[fallback]

    for idx, op_spec in enumerate(operations):
        op = str(op_spec.get("op", "")).strip()
        try:
            if op == "create_sheet":
                name = str(op_spec["name"])[:31]
                replace = bool(op_spec.get("replace", False))
                if name in wb.sheetnames:
                    if replace:
                        del wb[name]
                    else:
                        applied.append({"op": op, "name": name, "status": "already_exists"})
                        continue
                pos = op_spec.get("index")
                ws = (
                    wb.create_sheet(title=name, index=pos)
                    if pos is not None
                    else wb.create_sheet(title=name)
                )
                applied.append({"op": op, "name": ws.title})

            elif op == "delete_sheet":
                name = str(op_spec["name"])
                if name in wb.sheetnames and len(wb.sheetnames) > 1:
                    del wb[name]
                    applied.append({"op": op, "name": name})
                else:
                    errors.append(f"Cannot delete sheet '{name}'")

            elif op == "rename_sheet":
                old_name = str(op_spec["old_name"])
                new_name = str(op_spec["new_name"])[:31]
                if old_name in wb.sheetnames:
                    wb[old_name].title = new_name
                    applied.append({"op": op, "old": old_name, "new": new_name})
                else:
                    errors.append(f"Missing sheet '{old_name}'")

            elif op == "add_columns":
                sheet_name, ws = _resolve_sheet(op_spec)
                header_row = int(op_spec.get("header_row", 1))
                for col_spec in op_spec.get("columns", []):
                    col_idx = _col_to_index(col_spec["col"])
                    hdr_cell = ws.cell(
                        row=header_row,
                        column=col_idx,
                        value=col_spec.get("header", ""),
                    )
                    hdr_cell.font = _HEADER_FONT
                    hdr_cell.fill = _HEADER_FILL
                    hdr_cell.alignment = Alignment(horizontal="center", vertical="center")

                    tmpl = col_spec.get("formula_template")
                    if tmpl:
                        start_r = int(col_spec.get("start_row", header_row + 1))
                        end_r = int(col_spec.get("end_row", ws.max_row))
                        num_fmt = col_spec.get("num_format")
                        for r in range(start_r, end_r + 1):
                            cell = ws.cell(
                                row=r,
                                column=col_idx,
                                value=_validate_formula(tmpl.format(row=r)),
                            )
                            if num_fmt:
                                cell.number_format = num_fmt
                _auto_fit_columns(ws)
                applied.append({
                    "op": op,
                    "sheet": sheet_name,
                    "count": len(op_spec.get("columns", [])),
                })

            elif op == "fill_column":
                sheet_name, ws = _resolve_sheet(op_spec)
                col_idx = _col_to_index(op_spec["col"])
                start_r = int(op_spec["start_row"])
                end_r = int(op_spec["end_row"])
                tmpl = str(op_spec["formula_template"])
                num_fmt = op_spec.get("num_format")
                for r in range(start_r, end_r + 1):
                    cell = ws.cell(
                        row=r,
                        column=col_idx,
                        value=_validate_formula(tmpl.format(row=r)),
                    )
                    if num_fmt:
                        cell.number_format = num_fmt
                applied.append({"op": op, "sheet": sheet_name, "rows": f"{start_r}:{end_r}"})

            elif op == "set_cells":
                sheet_name, ws = _resolve_sheet(op_spec)
                cells: dict[str, Any] = op_spec.get("cells", {})
                for ref, val in cells.items():
                    ref_u = str(ref).strip().upper()
                    if not _CELL_REF_RE.match(ref_u):
                        errors.append(f"Invalid cell ref '{ref}'")
                        continue
                    ws[ref_u] = _validate_formula(val)
                applied.append({"op": op, "sheet": sheet_name, "count": len(cells)})

            elif op == "write_rows":
                sheet_name, ws = _resolve_sheet(op_spec)
                start_r = int(op_spec.get("start_row", 1))
                start_c = _col_to_index(op_spec.get("start_col", 1))
                rows = op_spec.get("rows", [])
                for r_off, row_vals in enumerate(rows):
                    for c_off, val in enumerate(row_vals):
                        ws.cell(
                            row=start_r + r_off,
                            column=start_c + c_off,
                            value=_validate_formula(val),
                        )
                _auto_fit_columns(ws)
                applied.append({"op": op, "sheet": sheet_name, "rows": len(rows)})

            elif op == "format_range":
                sheet_name, ws = _resolve_sheet(op_spec)
                cell_range = str(op_spec["range"])
                fill = (
                    PatternFill("solid", fgColor=op_spec["fill_hex"].lstrip("#"))
                    if op_spec.get("fill_hex")
                    else None
                )
                font_color = op_spec.get("font_hex", "000000").lstrip("#")
                bold = bool(op_spec.get("bold", False))
                num_fmt = op_spec.get("num_format")
                for row in ws[cell_range]:
                    for cell in row:
                        if fill:
                            cell.fill = fill
                        cell.font = Font(color=font_color, bold=bold)
                        cell.border = _CARD_BORDER
                        if num_fmt:
                            cell.number_format = num_fmt
                applied.append({"op": op, "sheet": sheet_name, "range": cell_range})

            elif op == "build_dashboard":
                dash_name = str(op_spec.get("sheet", "Dashboard"))[:31]
                replace = bool(op_spec.get("replace", True))
                if dash_name in wb.sheetnames:
                    if replace:
                        del wb[dash_name]
                    else:
                        dash_name = f"{dash_name[:26]}_v2"
                ws = wb.create_sheet(title=dash_name, index=0)
                ws.views.sheetView[0].showGridLines = True

                title = op_spec.get("title", "Financial Dashboard")
                ws["A1"] = title
                ws["A1"].font = _TITLE_FONT
                ws.row_dimensions[1].height = 28

                kpis = op_spec.get("kpis", [])
                for i, kpi in enumerate(kpis):
                    col = 1 + i * 2
                    lbl_cell = ws.cell(row=3, column=col, value=kpi.get("label", f"KPI {i+1}"))
                    val_cell = ws.cell(
                        row=4, column=col, value=_validate_formula(kpi.get("formula", 0))
                    )
                    lbl_cell.font = Font(bold=True, size=10, color="334155")
                    val_cell.font = _KPI_VAL_FONT
                    if kpi.get("num_format"):
                        val_cell.number_format = kpi["num_format"]
                    for r in (3, 4):
                        c = ws.cell(row=r, column=col)
                        c.fill = _KPI_FILL
                        c.border = _CARD_BORDER
                        c.alignment = Alignment(horizontal="center", vertical="center")
                    ws.row_dimensions[3].height = 20
                    ws.row_dimensions[4].height = 28

                table = op_spec.get("table") or {}
                t_rows = table.get("rows", [])
                start_row = 7
                if table.get("title"):
                    ws.cell(row=6, column=1, value=table["title"]).font = Font(
                        bold=True, size=12, color="1F4E78")
                    def apply_workbook_operations(...):
    ...
    for idx, op_spec in enumerate(operations):
        op = str(op_spec.get("op", "")).strip()
        try:
            ...
            else:
                errors.append(f"Unknown op '{op}' at index {idx}")
        except Exception as exc:
            errors.append(f"Op {idx} ({op}) failed: {exc}")

    out = BytesIO()
    wb.save(out)
    return out.getvalue(), {
        "sheets": wb.sheetnames,
        "applied_count": len(applied),
        "applied": applied,
        "errors": errors,
    }
                    
