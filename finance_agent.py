from __future__ import annotations

from io import BytesIO
import re
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import column_index_from_string, get_column_letter

_CELL_REF_RE = re.compile(r"^\$?[A-Za-z]{1,3}\$?\d+$")

_HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
_KPI_FILL = PatternFill("solid", fgColor="F2F5F9")
_HEADER_FONT = Font(color="FFFFFF", bold=True, size=11)
_TITLE_FONT = Font(color="1F4E78", bold=True, size=16)
_KPI_VAL_FONT = Font(color="0F172A", bold=True, size=14)
_THIN_SIDE = Side(style="thin", color="CBD5E1")
_CARD_BORDER = Border(
    left=_THIN_SIDE, right=_THIN_SIDE, top=_THIN_SIDE, bottom=_THIN_SIDE
)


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


def _auto_fit_columns(ws, min_width: int = 14, max_width: int = 38) -> None:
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


def build_live_formula_workbook(
    entities: list[dict[str, Any]],
    tb_rows: list[dict[str, Any]],
    fx_rates: dict[str, float] | None = None,
) -> bytes:
    """Build a multi-sheet .xlsx workbook with live Excel formulas."""
    rates = {
        str(k).upper(): float(v)
        for k, v in (fx_rates or {"GBP": 1.0, "USD": 0.8}).items()
    }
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
        _auto_fit_columns(ws, min_width=24)

    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


def apply_workbook_operations(
    excel_bytes: bytes | None,
    operations: list[dict[str, Any]],
) -> tuple[bytes, dict[str, Any]]:
    """
    Execute declarative workbook operations on an existing .xlsx (or a blank Workbook if None).

    Supported op types:
      - create_sheet, delete_sheet, rename_sheet
      - add_columns, fill_column, set_cells, write_rows
      - format_range, build_dashboard
    """
    wb = (
        load_workbook(BytesIO(excel_bytes), data_only=False)
        if excel_bytes
        else Workbook()
    )
    applied: list[dict[str, Any]] = []
    errors: list[str] = []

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
                sheet_name = op_spec.get("sheet") or wb.sheetnames[0]
                ws = wb[sheet_name]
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
                sheet_name = op_spec.get("sheet") or wb.sheetnames[0]
                ws = wb[sheet_name]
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
                sheet_name = op_spec.get("sheet") or wb.sheetnames[0]
                ws = wb[sheet_name]
                cells: dict[str, Any] = op_spec.get("cells", {})
                for ref, val in cells.items():
                    ref_u = str(ref).strip().upper()
                    if not _CELL_REF_RE.match(ref_u):
                        errors.append(f"Invalid cell ref '{ref}'")
                        continue
                    ws[ref_u] = _validate_formula(val)
                applied.append({"op": op, "sheet": sheet_name, "count": len(cells)})

            elif op == "write_rows":
                sheet_name = op_spec.get("sheet") or wb.sheetnames[0]
                ws = wb[sheet_name]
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
                sheet_name = op_spec.get("sheet") or wb.sheetnames[0]
                ws = wb[sheet_name]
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
                    val_cell = ws.cell(row=4, column=col, value=_validate_formula(kpi.get("formula", 0)))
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
                        bold=True, size=12, color="1F4E78"
                    )
                for r_off, r_vals in enumerate(t_rows):
                    for c_off, val in enumerate(r_vals):
                        cell = ws.cell(
                            row=start_row + r_off,
                            column=1 + c_off,
                            value=_validate_formula(val),
                        )
                        cell.border = _CARD_BORDER
                        if r_off == 0:
                            cell.fill = _HEADER_FILL
                            cell.font = _HEADER_FONT
                        elif isinstance(val, str) and val.startswith("="):
                            cell.number_format = table.get("num_format", "#,##0.00")

                chart_cfg = op_spec.get("chart")
                if chart_cfg:
                    ctype = str(chart_cfg.get("type", "bar")).lower()
                    chart = PieChart() if ctype == "pie" else BarChart()
                    chart.title = chart_cfg.get("title", "Chart")
                    val_ref_str = chart_cfg["values_range"]
                    v_sheet, v_rng = (
                        val_ref_str.split("!", 1)
                        if "!" in val_ref_str
                        else (dash_name, val_ref_str)
                    )
                    v_start, v_end = v_rng.split(":")
                    c1, r1 = _split_ref(v_start)
                    c2, r2 = _split_ref(v_end)
                    data_ref = Reference(
                        wb[v_sheet], min_col=c1, min_row=r1, max_col=c2, max_row=r2
                    )
                    chart.add_data(
                        data_ref,
                        titles_from_data=bool(chart_cfg.get("titles_from_data", False)),
                    )

                    if chart_cfg.get("categories_range"):
                        cat_ref_str = chart_cfg["categories_range"]
                        k_sheet, k_rng = (
                            cat_ref_str.split("!", 1)
                            if "!" in cat_ref_str
                            else (dash_name, cat_ref_str)
                        )
                        kc1, kr1 = _split_ref(k_rng.split(":")[0])
                        kc2, kr2 = _split_ref(k_rng.split(":")[1])
                        cats_ref = Reference(
                            wb[k_sheet],
                            min_col=kc1,
                            min_row=kr1,
                            max_col=kc2,
                            max_row=kr2,
                        )
                        chart.set_categories(cats_ref)

                    ws.add_chart(chart, chart_cfg.get("anchor", "E6"))

                _auto_fit_columns(ws)
                applied.append({"op": op, "sheet": dash_name, "kpis": len(kpis)})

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
from dataclasses import dataclass
import pandas as pd


@dataclass
class ConsolidationResult:
    passed: bool
    checks: dict[str, Any]
    summary: dict[str, Any]
    ratios: dict[str, Any]


def consolidate_and_verify(
    entities_df: pd.DataFrame,
    tb_df: pd.DataFrame,
    fx_rates: dict[str, float] | None = None,
) -> ConsolidationResult:
    rates = {
        str(k).upper(): float(v)
        for k, v in (fx_rates or {"GBP": 1.0, "USD": 0.8}).items()
    }

    if tb_df.empty:
        return ConsolidationResult(
            passed=False,
            checks={"empty_tb": True},
            summary={},
            ratios={},
        )

    df = tb_df.copy()
    if "entity_id" not in df.columns:
        df["entity_id"] = "PARENT"

    ent_ccy: dict[str, str] = {}
    if not entities_df.empty and "entity_id" in entities_df.columns:
        ccy_col = "currency" if "currency" in entities_df.columns else None
        for _, row in entities_df.iterrows():
            eid = str(row.get("entity_id", ""))
            ent_ccy[eid] = str(row.get(ccy_col, "GBP") if ccy_col else "GBP").upper()

    df["currency"] = df["entity_id"].map(lambda e: ent_ccy.get(str(e), "GBP"))
    df["fx_rate"] = df["currency"].map(lambda c: rates.get(str(c).upper(), 1.0))
    balance_col = "balance" if "balance" in df.columns else None
    df["balance_reporting"] = (
        pd.to_numeric(df[balance_col], errors="coerce").fillna(0.0) * df["fx_rate"]
        if balance_col
        else 0.0
    )

    stmt_series = (
        df["statement"].astype(str).str.upper()
        if "statement" in df.columns
        else pd.Series(["BS"] * len(df), index=df.index)
    )
    cat_series = (
        df["category"].astype(str).str.lower()
        if "category" in df.columns
        else pd.Series(["other"] * len(df), index=df.index)
    )

    def cat_sum(stmt: str, cat: str) -> float:
        mask = (stmt_series == stmt) & (cat_series == cat)
        return float(df.loc[mask, "balance_reporting"].sum())

    revenue = -cat_sum("IS", "revenue")
    cogs = cat_sum("IS", "cogs")
    opex = cat_sum("IS", "opex")
    interest = cat_sum("IS", "interest_expense")
    tax = cat_sum("IS", "tax_expense")
    gross_profit = revenue - cogs
    ebit = gross_profit - opex
    net_income = ebit - interest - tax

    cash = cat_sum("BS", "cash")
    ar = cat_sum("BS", "accounts_receivable")
    inventory = cat_sum("BS", "inventory")
    total_assets = cash + ar + inventory

    ap = -cat_sum("BS", "accounts_payable")
    debt = -cat_sum("BS", "long_term_debt")
    total_liabilities = ap + debt

    opening_equity = -cat_sum("BS", "equity")
    total_equity = opening_equity + net_income

    balance_diff = total_assets - (total_liabilities + total_equity)
    passed = abs(balance_diff) < 1e-6

    summary = {
        "revenue": revenue,
        "gross_profit": gross_profit,
        "ebit": ebit,
        "net_income": net_income,
        "total_assets": total_assets,
        "total_liabilities": total_liabilities,
        "total_equity": total_equity,
        "balance_diff": balance_diff,
    }
    ratios = {
        "gross_margin": (gross_profit / revenue) if revenue else None,
        "net_margin": (net_income / revenue) if revenue else None,
        "debt_to_equity": (total_liabilities / total_equity) if total_equity else None,
    }
    checks = {
        "balance_sheet_balanced": passed,
        "row_count": int(len(df)),
    }
    return ConsolidationResult(passed=passed, checks=checks, summary=summary, ratios=ratios)
