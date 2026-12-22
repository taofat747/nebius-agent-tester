from io import BytesIO
import re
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
_CARD_BORDER = Border(left=_THIN_SIDE, right=_THIN_SIDE, top=_THIN_SIDE, bottom=_THIN_SIDE)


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


def _auto_fit_columns(ws, min_width: int = 14, max_width: int = 38) -> None:
    for col in ws.columns:
        letter = get_column_letter(col[0].column)
        longest = 0
        for cell in col[:200]:
            val = "" if cell.value is None else str(cell.value)
            if not val.startswith("="):
                longest = max(longest, len(val))
        ws.column_dimensions[letter].width = max(min_width, min(max_width, longest + 4))


def apply_workbook_operations(
    excel_bytes: bytes | None,
    operations: list[dict[str, Any]],
) -> tuple[bytes, dict[str, Any]]:
    """
    Execute declarative workbook operations on an existing .xlsx (or a blank Workbook if None).

    Supported op types:
      - create_sheet: {"op": "create_sheet", "name": "Summary", "replace": True, "index": 0}
      - delete_sheet: {"op": "delete_sheet", "name": "OldSheet"}
      - rename_sheet: {"op": "rename_sheet", "old_name": "Sheet1", "new_name": "Data"}
      - add_columns: {"op": "add_columns", "sheet": "Data", "header_row": 1,
                      "columns": [{"col": "H", "header": "Margin %", "formula_template": "=IFERROR(G{row}/E{row},0)",
                                   "start_row": 2, "end_row": 50, "num_format": "0.0%"}]}
      - fill_column: {"op": "fill_column", "sheet": "Data", "col": "G", "start_row": 2,
                      "end_row": 50, "formula_template": "=E{row}*F{row}", "num_format": "#,##0.00"}
      - set_cells: {"op": "set_cells", "sheet": "Summary", "cells": {"B2": "=SUM(Data!G2:G50)"}}
      - write_rows: {"op": "write_rows", "sheet": "Summary", "start_row": 4, "start_col": 1,
                     "rows": [["Metric", "Value"], ["Total", "=B2"]]}
      - format_range: {"op": "format_range", "sheet": "Summary", "range": "A4:B4",
                       "bold": True, "fill_hex": "1F4E78", "font_hex": "FFFFFF", "num_format": "#,##0.00"}
      - build_dashboard: {"op": "build_dashboard", "sheet": "Dashboard", "replace": True,
                        "title": "Executive Dashboard",
                        "kpis": [{"label": "Revenue", "formula": "=SUM(Data!E2:E50)", "num_format": "#,##0"}],
                        "table": {"title": "Breakdown", "rows": [["Category", "Amount"], ["A", "=B2"]]},
                        "chart": {"type": "bar", "title": "By Category", "categories_range": "A9:A12",
                                  "values_range": "B9:B12", "anchor": "E5"}}
    """
    wb = load_workbook(BytesIO(excel_bytes), data_only=False) if excel_bytes else Workbook()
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
                ws = wb.create_sheet(title=name, index=pos) if pos is not None else wb.create_sheet(title=name)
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
                    hdr_cell = ws.cell(row=header_row, column=col_idx, value=col_spec.get("header", ""))
                    hdr_cell.font = _HEADER_FONT
                    hdr_cell.fill = _HEADER_FILL
                    hdr_cell.alignment = Alignment(horizontal="center", vertical="center")

                    tmpl = col_spec.get("formula_template")
                    if tmpl:
                        start_r = int(col_spec.get("start_row", header_row + 1))
                        end_r = int(col_spec.get("end_row", ws.max_row))
                        num_fmt = col_spec.get("num_format")
                        for r in range(start_r, end_r + 1):
                            cell = ws.cell(row=r, column=col_idx, value=_validate_formula(tmpl.format(row=r)))
                            if num_fmt:
                                cell.number_format = num_fmt
                _auto_fit_columns(ws)
                applied.append({"op": op, "sheet": sheet_name, "count": len(op_spec.get("columns", []))})

            elif op == "fill_column":
                sheet_name = op_spec.get("sheet") or wb.sheetnames[0]
                ws = wb[sheet_name]
                col_idx = _col_to_index(op_spec["col"])
                start_r = int(op_spec["start_row"])
                end_r = int(op_spec["end_row"])
                tmpl = str(op_spec["formula_template"])
                num_fmt = op_spec.get("num_format")
                for r in range(start_r, end_r + 1):
                    cell = ws.cell(row=r, column=col_idx, value=_validate_formula(tmpl.format(row=r)))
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
                        ws.cell(row=start_r + r_off, column=start_c + c_off, value=_validate_formula(val))
                _auto_fit_columns(ws)
                applied.append({"op": op, "sheet": sheet_name, "rows": len(rows)})

            elif op == "format_range":
                sheet_name = op_spec.get("sheet") or wb.sheetnames[0]
                ws = wb[sheet_name]
                cell_range = str(op_spec["range"])
                fill = PatternFill("solid", fgColor=op_spec["fill_hex"].lstrip("#")) if op_spec.get("fill_hex") else None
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

                # KPI cards across rows 3-4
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

                # Summary table
                table = op_spec.get("table") or {}
                t_rows = table.get("rows", [])
                start_row = 7
                if table.get("title"):
                    ws.cell(row=6, column=1, value=table["title"]).font = Font(bold=True, size=12, color="1F4E78")
                for r_off, r_vals in enumerate(t_rows):
                    for c_off, val in enumerate(r_vals):
                        cell = ws.cell(row=start_row + r_off, column=1 + c_off, value=_validate_formula(val))
                        cell.border = _CARD_BORDER
                        if r_off == 0:
                            cell.fill = _HEADER_FILL
                            cell.font = _HEADER_FONT
                        elif isinstance(val, str) and val.startswith("="):
                            cell.number_format = table.get("num_format", "#,##0.00")

                # Optional chart
                chart_cfg = op_spec.get("chart")
                if chart_cfg:
                    ctype = str(chart_cfg.get("type", "bar")).lower()
                    chart = PieChart() if ctype == "pie" else BarChart()
                    chart.title = chart_cfg.get("title", "Chart")
                    val_ref_str = chart_cfg["values_range"]
                    sheet_prefix = dash_name
                    v_sheet, v_rng = (val_ref_str.split("!", 1) if "!" in val_ref_str else (dash_name, val_ref_str))
                    v_start, v_end = v_rng.split(":")
                    c1, r1 = _split_ref(v_start)
                    c2, r2 = _split_ref(v_end)
                    data_ref = Reference(wb[v_sheet], min_col=c1, min_row=r1, max_col=c2, max_row=r2)
                    chart.add_data(data_ref, titles_from_data=bool(chart_cfg.get("titles_from_data", False)))

                    if chart_cfg.get("categories_range"):
                        cat_ref_str = chart_cfg["categories_range"]
                        k_sheet, k_rng = (cat_ref_str.split("!", 1) if "!" in cat_ref_str else (dash_name, cat_ref_str))
                        kc1, kr1, kc2, kr2 = *_split_ref(k_rng.split(":")[0]), *_split_ref(k_rng.split(":")[1])
                        cats_ref = Reference(wb[k_sheet], min_col=kc1, min_row=kr1, max_col=kc2, max_row=kr2)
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


def _split_ref(ref: str) -> tuple[int, int]:
    clean = ref.replace("$", "").strip().upper()
    m = re.match(r"^([A-Z]+)(\d+)$", clean)
    if not m:
        raise ValueError(f"Invalid cell reference: {ref}")
    return column_index_from_string(m.group(1)), int(m.group(2))
