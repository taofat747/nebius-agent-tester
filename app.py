from datetime import datetime, timezone
import json
import re
import pandas as pd
import streamlit as st
from openai import OpenAI

from finance_agent import (
    apply_workbook_operations,
    build_fpa_model_workbook,
    build_live_formula_workbook,
    consolidate_and_verify,
    inspect_excel_workbook,
)

# --- Config ---
BASE_URL = "https://api.tokenfactory.nebius.com/v1/"
MODEL = "nvidia/Nemotron-3_5-Lightning"
MAX_TOOL_STEPS = 6
MAX_USER_MESSAGES = 20
MAX_ATTACHMENT_CHARS = 12000
DEFAULT_FX_RATES = {"GBP": 1.0, "USD": 0.8}

TOOLS = [
    {
        "type": "function",
        "function": {
            "name": "consolidate_and_ratio_check",
            "description": (
                "Consolidate entity trial balances, verify accounting checks, "
                "and compute financial ratios deterministically. Also builds a "
                "live-formula financial statements Excel workbook."
            ),
            "parameters": {
                "type": "object",
                "properties": {
                    "entities": {"type": "array", "items": {"type": "object"}},
                    "trial_balance": {"type": "array", "items": {"type": "object"}},
                    "fx_rates": {"type": "object"},
                },
                "required": ["entities", "trial_balance"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "build_fpa_model_workbook",
            "description": (
                "Build a driver-based multi-sheet FP&A Forecast & Dashboard Excel "
                "workbook with live formulas and embedded charts."
            ),
            "parameters": {
                "type": "object",
                "properties": {
                    "company_name": {"type": "string"},
                    "currency": {"type": "string"},
                    "base_year": {"type": "integer"},
                    "base_revenue": {"type": "number"},
                    "revenue_growth_pct": {"type": "number"},
                    "cogs_pct": {"type": "number"},
                    "opex_pct": {"type": "number"},
                    "tax_rate_pct": {"type": "number"},
                    "years": {"type": "integer"},
                    "output_filename": {"type": "string"},
                },
                "required": ["base_revenue"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "edit_workbook_structure",
            "description": (
                "Edit an uploaded .xlsx workbook (or create a new one) using live Excel "
                "formulas: create/delete/rename sheets, add/fill calculated columns, "
                "set cells, write rows, format ranges, and build dashboards with charts."
            ),
            "parameters": {
                "type": "object",
                "properties": {
                    "filename": {"type": "string"},
                    "output_filename": {"type": "string"},
                    "operations": {"type": "array", "items": {"type": "object"}},
                },
                "required": ["operations"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "generate_deliverable",
            "description": (
                "Save a text-based deliverable (Markdown memo, CSV schedule, or JSON extract) "
                "as a downloadable file in the app."
            ),
            "parameters": {
                "type": "object",
                "properties": {
                    "filename": {"type": "string"},
                    "content": {"type": "string"},
                    "title": {"type": "string"},
                },
                "required": ["filename", "content"],
            },
        },
    },
]


def _register_artifact(filename: str, data: bytes, mime: str, title: str = "") -> None:
    st.session_state.setdefault("artifacts", [])
    st.session_state["artifacts"].append(
        {
            "id": f"art_{len(st.session_state['artifacts']) + 1}",
            "title": title or filename,
            "filename": filename,
            "mime": mime,
            "data": data,
            "created_at": datetime.now(timezone.utc).strftime("%H:%M UTC"),
        }
    )


def _format_df_preview(df: pd.DataFrame, max_rows: int = 25) -> str:
    sample = df.head(max_rows)
    try:
        table_str = sample.to_markdown(index=False)
    except Exception:
        table_str = sample.to_string(index=False)
    return f"Columns: {list(df.columns)} | Shape: {df.shape}\n{table_str}"


def _format_consolidation_markdown(filename: str, res) -> str:
    status = "PASSED" if res.passed else "NEEDS REVIEW"
    lines = [f"### Consolidation Summary: `{filename}` — **{status}**"]
    if res.warnings:
        lines.append("\n**Warnings:**")
        for w in res.warnings:
            lines.append(f"- {w}")
    if res.summary:
        lines.append("\n| Metric | Amount |")
        lines.append("| :--- | ---: |")
        for k, v in res.summary.items():
            label = k.replace("_", " ").title()
            lines.append(f"| {label} | {v:,.2f} |")
    if res.ratios and any(v is not None for v in res.ratios.values()):
        lines.append("\n| Ratio | Value |")
        lines.append("| :--- | ---: |")
        for k, v in res.ratios.items():
            if v is not None:
                label = k.replace("_", " ").title()
                lines.append(f"| {label} | {v:,.2f} |")
    if res.unmapped_columns:
        lines.append(f"\n*Unmapped columns:* `{res.unmapped_columns}`")
    return "\n".join(lines)


def _strip_fake_excel_links(text: str) -> str:
    if not text:
        return text
    cleaned = re.sub(r"\[[^\]]*\.(xlsx|csv|json|md)\]\([^)]*\)", "", text, flags=re.IGNORECASE)
    cleaned = re.sub(r"\[[^\]]*\.(xlsx|csv|json|md)\]", "", cleaned, flags=re.IGNORECASE)
    return cleaned.strip()


def extract_attachment_context(uploaded_file) -> dict:
    name = uploaded_file.name
    lower = name.lower()
    raw = uploaded_file.getvalue()
    size_kb = round(len(raw) / 1024, 1)

    meta = {
        "filename": name,
        "size_kb": size_kb,
        "kind": "unknown",
        "preview": "",
        "dataframe": None,
        "raw_bytes": None,
    }

    try:
        if lower.endswith((".csv", ".tsv")):
            sep = "\t" if lower.endswith(".tsv") else ","
            df = pd.read_csv(pd.io.common.BytesIO(raw), sep=sep)
            meta["kind"] = "table"
            meta["dataframe"] = df
            meta["preview"] = _format_df_preview(df)[:MAX_ATTACHMENT_CHARS]
            return meta

        if lower.endswith((".xlsx", ".xls", ".xlsm")):
            df = pd.read_excel(pd.io.common.BytesIO(raw))
            meta["kind"] = "excel"
            meta["dataframe"] = df
            if lower.endswith((".xlsx", ".xlsm")):
                meta["raw_bytes"] = raw
                meta["preview"] = inspect_excel_workbook(raw)[:MAX_ATTACHMENT_CHARS]
            else:
                meta["preview"] = _format_df_preview(df)[:MAX_ATTACHMENT_CHARS]
            return meta

        if lower.endswith(".json"):
            text = raw.decode("utf-8", errors="replace")
            meta["kind"] = "json"
            meta["preview"] = text[:MAX_ATTACHMENT_CHARS]
            try:
                parsed = json.loads(text)
                if isinstance(parsed, list) and parsed and isinstance(parsed[0], dict):
                    meta["dataframe"] = pd.DataFrame(parsed)
            except Exception:
                pass
            return meta

        if lower.endswith((".txt", ".md", ".log", ".py", ".sql", ".yaml", ".yml", ".xml", ".ini")):
            meta["kind"] = "text"
            meta["preview"] = raw.decode("utf-8", errors="replace")[:MAX_ATTACHMENT_CHARS]
            return meta

        text = raw.decode("utf-8", errors="replace")
        printable_ratio = sum(ch.isprintable() or ch.isspace() for ch in text[:2000]) / max(
            1, len(text[:2000])
        )
        if printable_ratio > 0.85:
            meta["kind"] = "text_fallback"
            meta["preview"] = text[:MAX_ATTACHMENT_CHARS]
        else:
            meta["kind"] = "binary"
            meta["preview"] = f"Binary file ({size_kb} KB); no text extractor configured."
        return meta
    except Exception as exc:
        meta["kind"] = "error"
        meta["preview"] = f"Could not parse file: {exc}"
        return meta


def run_finance_tool(args: dict) -> str:
    try:
        entities_records = args.get("entities", [])
        tb_records = args.get("trial_balance", [])
        fx_rates = args.get("fx_rates") or DEFAULT_FX_RATES

        entities_df = pd.DataFrame(entities_records)
        tb_df = pd.DataFrame(tb_records)
        result = consolidate_and_verify(entities_df, tb_df, fx_rates=fx_rates)

        if result.checks.get("schema_valid") and entities_records and tb_records:
            wb_bytes = build_live_formula_workbook(
                entities=entities_records,
                tb_rows=tb_records,
                fx_rates=fx_rates,
            )
            _register_artifact(
                "financial_statements.xlsx",
                wb_bytes,
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                title="Consolidated Financial Statements (.xlsx)",
            )

        return json.dumps({
            "passed": result.passed,
            "checks": result.checks,
            "summary": result.summary,
            "ratios": result.ratios,
            "mapped_columns": result.mapped_columns,
            "unmapped_columns": result.unmapped_columns,
            "warnings": result.warnings,
        })
    except Exception as exc:
        return json.dumps({"error": f"Consolidation failed: {exc}"})


def run_fpa_tool(args: dict) -> str:
    try:
        wb_bytes = build_fpa_model_workbook(
            company_name=str(args.get("company_name", "Company")),
            currency=str(args.get("currency", "GBP")),
            base_year=int(args.get("base_year", 2026)),
            base_revenue=float(args.get("base_revenue", 1_000_000.0)),
            revenue_growth_pct=float(args.get("revenue_growth_pct", 15.0)),
            cogs_pct=float(args.get("cogs_pct", 40.0)),
            opex_pct=float(args.get("opex_pct", 35.0)),
            tax_rate_pct=float(args.get("tax_rate_pct", 25.0)),
            years=int(args.get("years", 3)),
        )
        out_name = args.get("output_filename") or "fpa_forecast_model.xlsx"
        if not out_name.lower().endswith(".xlsx"):
            out_name += ".xlsx"
        _register_artifact(
            out_name,
            wb_bytes,
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            title=f"FP&A Model: {out_name}",
        )
        return json.dumps({"status": "ok", "output_filename": out_name})
    except Exception as exc:
        return json.dumps({"error": f"FP&A model failed: {exc}"})


def run_excel_formula_tool(args: dict) -> str:
    uploads = st.session_state.get("excel_uploads") or {}
    filename = args.get("filename")
    excel_bytes = None
    if filename and filename in uploads:
        excel_bytes = uploads[filename]
    elif uploads:
        filename = next(iter(uploads.keys()))
        excel_bytes = uploads[filename]

    operations = args.get("operations") or []
    if not operations:
        return json.dumps({"error": "No operations provided."})

    try:
        worked_bytes, report = apply_workbook_operations(
            excel_bytes=excel_bytes,
            operations=operations,
        )
        base_name = filename or "workbook.xlsx"
        out_name = args.get("output_filename") or re.sub(
            r"\.xlsx$", "_worked.xlsx", base_name, flags=re.IGNORECASE
        )
        if not out_name.lower().endswith(".xlsx"):
            out_name += ".xlsx"

        _register_artifact(
            out_name,
            worked_bytes,
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            title=f"Workbook: {out_name}",
        )
        return json.dumps({"status": "ok", "output_filename": out_name, "report": report})
    except Exception as exc:
        return json.dumps({"error": f"Workbook edit failed: {exc}"})


def run_deliverable_tool(args: dict) -> str:
    filename = str(args.get("filename", "memo.md"))
    content = str(args.get("content", ""))
    title = str(args.get("title") or filename)
    lower = filename.lower()
    if lower.endswith(".csv"):
        mime = "text/csv"
    elif lower.endswith(".json"):
        mime = "application/json"
    elif lower.endswith(".md"):
        mime = "text/markdown"
    else:
        mime = "text/plain"
    _register_artifact(filename, content.encode("utf-8"), mime, title=title)
    return json.dumps({"status": "ok", "filename": filename})


def render_artifacts(key_prefix: str) -> None:
    artifacts = st.session_state.get("artifacts") or []
    if not artifacts:
        st.caption("No generated files yet.")
        return

    latest = artifacts[-1]
    st.download_button(
        f"Download Latest: {latest['filename']}",
        data=latest["data"],
        file_name=latest["filename"],
        mime=latest["mime"],
        key=f"{key_prefix}_latest_{latest['id']}",
    )
    if len(artifacts) > 1:
        with st.expander(f"All Generated Files ({len(artifacts)})", expanded=False):
            for art in reversed(artifacts[:-1]):
                st.download_button(
                    f"{art['filename']} ({art['created_at']})",
                    data=art["data"],
                    file_name=art["filename"],
                    mime=art["mime"],
                    key=f"{key_prefix}_{art['id']}",
                )


def require_passcode() -> None:
    expected = st.secrets.get("APP_PASSCODE")
    if not expected:
        st.warning("No APP_PASSCODE set in Streamlit Secrets. Add one before sharing externally.")
        return

    if st.session_state.get("authenticated"):
        return

    st.title("Nebius Finance & FP&A Agent")
    st.caption("Enter the tester passcode to continue.")
    code = st.text_input("Access passcode", type="password")
    if st.button("Unlock"):
        if code == expected:
            st.session_state["authenticated"] = True
            st.rerun()
        else:
            st.error("Incorrect passcode.")
    st.stop()


st.set_page_config(page_title="Nebius Finance & FP&A Agent", page_icon="📊")
require_passcode()

SYSTEM_PROMPT = (
    "You are a senior accounting, financial reporting, consolidation, and FP&A analyst. "
    "Answer general accounting questions clearly in text with structured tables. "
    "When a user asks to consolidate trial balances, use consolidate_and_ratio_check. "
    "When a user asks for a driver-based forecast, budget, or FP&A model, use build_fpa_model_workbook. "
    "When a user asks to edit an uploaded Excel workbook, add sheets, add formula columns, "
    "or build a custom dashboard, use edit_workbook_structure. "
    "When a user asks for a downloadable memo, CSV schedule, or JSON extract, use generate_deliverable. "
    "Always summarize results in clean Markdown (never dump raw JSON). "
    "NEVER output fake markdown file links like [file.xlsx]; point users to the Download button."
)

# --- Session State ---
st.session_state.setdefault("messages", [{"role": "system", "content": SYSTEM_PROMPT}])
st.session_state.setdefault("user_messages", 0)
st.session_state.setdefault("traces", [])
st.session_state.setdefault("feedback", [])
st.session_state.setdefault("excel_uploads", {})
st.session_state.setdefault("artifacts", [])

client = OpenAI(
    base_url=BASE_URL,
    api_key=st.secrets["NEBIUS_API_KEY"],
)

# --- Sidebar ---
with st.sidebar:
    st.header("Session Controls")
    remaining = max(0, MAX_USER_MESSAGES - st.session_state.user_messages)
    st.metric("Messages remaining", f"{remaining} / {MAX_USER_MESSAGES}")

    if st.button("Reset chat"):
        st.session_state.messages = [{"role": "system", "content": SYSTEM_PROMPT}]
        st.session_state.user_messages = 0
        st.session_state.traces = []
        st.session_state.artifacts = []
        st.rerun()

    st.divider()
    st.subheader("Generated Deliverables")
    render_artifacts("sidebar")

    st.divider()
    st.subheader("Tester Feedback")
    rating = st.radio("Rating", ["Helpful", "Needs work", "Broken"], horizontal=True)
    notes = st.text_area("What happened?", placeholder="Wrong tool call, hallucination, confusing reply...")
    if st.button("Save feedback"):
        st.session_state.feedback.append(
            {
                "timestamp": datetime.now(timezone.utc).isoformat(),
                "rating": rating,
                "notes": notes.strip(),
                "user_messages_used": st.session_state.user_messages,
            }
        )
        st.success("Feedback saved.")

# --- Main Chat ---
st.title("Nebius Finance & FP&A Agent")

for msg in st.session_state.messages:
    role = msg.get("role")
    content = msg.get("content")
    if role in ("user", "assistant") and content:
        with st.chat_message(role):
            st.markdown(content)
            for trace in msg.get("_tool_captions", []):
                st.caption(trace)

if st.session_state.user_messages >= MAX_USER_MESSAGES:
    st.info("You have reached the message limit for this session. Use 'Reset chat' in the sidebar.")
    st.stop()

prompt = st.chat_input("Ask an accounting, financial statement, consolidation, or FP&A question...")
if prompt:
    st.session_state.user_messages += 1
    st.session_state.messages.append({"role": "user", "content": prompt})
    with st.chat_message("user"):
        st.markdown(prompt)

    with st.chat_message("assistant"):
        turn_captions = []
        for step in range(MAX_TOOL_STEPS):
            resp = client.chat.completions.create(
                model=MODEL,
                messages=st.session_state.messages,
                tools=TOOLS,
                temperature=0.1,
            )
            msg = resp.choices[0].message

            if msg.tool_calls:
                st.session_state.messages.append(msg.model_dump())
                for tc in msg.tool_calls:
                    args = json.loads(tc.function.arguments or "{}")
                    if tc.function.name == "consolidate_and_ratio_check":
                        result = run_finance_tool(args)
                    elif tc.function.name == "build_fpa_model_workbook":
                        result = run_fpa_tool(args)
                    elif tc.function.name == "edit_workbook_structure":
                        result = run_excel_formula_tool(args)
                    elif tc.function.name == "generate_deliverable":
                        result = run_deliverable_tool(args)
                    else:
                        result = json.dumps({"error": "Unknown tool"})

                    caption = f"Tool step {step + 1}: `{tc.function.name}`"
                    turn_captions.append(caption)
                    st.caption(caption)

                    st.session_state.traces.append(
                        {
                            "timestamp": datetime.now(timezone.utc).isoformat(),
                            "step": step + 1,
                            "tool": tc.function.name,
                            "arguments": args,
                            "result": json.loads(result),
                        }
                    )
                    st.session_state.messages.append(
                        {
                            "role": "tool",
                            "tool_call_id": tc.id,
                            "content": result,
                        }
                    )
                continue

            reply = _strip_fake_excel_links(msg.content or "")
            st.markdown(reply)
            st.session_state.messages.append(
                {
                    "role": "assistant",
                    "content": reply,
                    "_tool_captions": turn_captions,
                }
            )
            break
        else:
            warning = "Stopped: reached max tool steps."
            st.warning(warning)
            st.session_state.messages.append(
                {
                    "role": "assistant",
                    "content": warning,
                    "_tool_captions": turn_captions,
                }
            )

# --- Universal File Attachment ---
st.divider()
st.subheader("Attach Any File")

uploaded_files = st.file_uploader(
    "Drop any file (.xlsx, .csv, .json, .txt, etc.)",
    type=None,
    accept_multiple_files=True,
)

if uploaded_files:
    attachments = [extract_attachment_context(f) for f in uploaded_files]
    st.session_state["attachments"] = attachments

    for att in attachments:
        if att.get("raw_bytes"):
            st.session_state["excel_uploads"][att["filename"]] = att["raw_bytes"]

    for att in attachments:
        with st.expander(f"{att['filename']} ({att['kind']}, {att['size_kb']} KB)", expanded=False):
            st.code(att["preview"][:4000] or "(empty)")

    col1, col2 = st.columns(2)
    with col1:
        if st.button("Attach to chat context"):
            summary_blocks = [
                f"[Attached file: {a['filename']} | type: {a['kind']} | size: {a['size_kb']} KB]\n{a['preview']}"
                for a in attachments
            ]
            st.session_state.messages.append(
                {
                    "role": "user",
                    "content": "Please review these attached files:\n\n" + "\n\n---\n\n".join(summary_blocks),
                }
            )
            st.success("Attached to chat. Ask a question above.")
            st.rerun()

    with col2:
        table_atts = [a for a in attachments if a["dataframe"] is not None]
        if table_atts and st.button("Run TB consolidation on first table"):
            tb_df = table_atts[0]["dataframe"]
            entities_df = pd.DataFrame(
                [{"entity_id": "PARENT", "currency": "GBP", "ownership_pct": 1.0, "is_parent": True}]
            )
            res = consolidate_and_verify(entities_df, tb_df, fx_rates=DEFAULT_FX_RATES)
            if res.checks.get("schema_valid"):
                wb_bytes = build_live_formula_workbook(
                    entities=entities_df.to_dict(orient="records"),
                    tb_rows=tb_df.to_dict(orient="records"),
                    fx_rates=DEFAULT_FX_RATES,
                )
                _register_artifact(
                    "financial_statements.xlsx",
                    wb_bytes,
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    title="Consolidated Financial Statements (.xlsx)",
                )
            st.session_state.messages.append(
                {
                    "role": "assistant",
                    "content": _format_consolidation_markdown(table_atts[0]["filename"], res),
                }
            )
            st.rerun()

render_artifacts("main")
