from datetime import datetime, timezone
import json
import pandas as pd
import streamlit as st
from openai import OpenAI

from finance_agent import consolidate_and_verify

# --- Config ---
BASE_URL = "https://api.tokenfactory.nebius.com/v1/"
MODEL = "nvidia/Nemotron-3_5-Lightning"
MAX_TOOL_STEPS = 4
MAX_USER_MESSAGES = 15

TOOLS = [
    {
        "type": "function",
        "function": {
            "name": "lookup_sample_record",
            "description": "Look up a mock record by ID for testing.",
            "parameters": {
                "type": "object",
                "properties": {"record_id": {"type": "string"}},
                "required": ["record_id"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "consolidate_and_ratio_check",
            "description": (
                "Consolidate entity trial balances, verify accounting checks, "
                "and compute financial ratios deterministically."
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
]


def load_uploaded_table(uploaded_file) -> pd.DataFrame:
    name = uploaded_file.name.lower()
    if name.endswith(".csv"):
        return pd.read_csv(uploaded_file)
    if name.endswith((".tsv", ".txt")):
        return pd.read_csv(uploaded_file, sep=None, engine="python")
    if name.endswith((".xlsx", ".xls", ".xlsm")):
        return pd.read_excel(uploaded_file)
    if name.endswith(".json"):
        return pd.DataFrame(json.load(uploaded_file))
    raise ValueError(f"Unsupported format for {uploaded_file.name}")


def run_mock_tool(name: str, args: dict) -> str:
    if name == "lookup_sample_record":
        return json.dumps(
            {
                "record_id": args.get("record_id"),
                "status": "verified",
                "note": "Mock test data",
            }
        )
    return json.dumps({"error": "Unknown tool"})


def run_finance_tool(args: dict) -> str:
    try:
        entities_df = pd.DataFrame(args.get("entities", []))
        tb_df = pd.DataFrame(args.get("trial_balance", []))
        fx_rates = args.get("fx_rates")
        result = consolidate_and_verify(entities_df, tb_df, fx_rates=fx_rates)
        payload = {
            "passed": result.passed,
            "checks": result.checks,
            "summary": result.summary,
            "ratios": result.ratios,
        }
        return json.dumps(payload)
    except Exception as exc:
        return json.dumps({"error": f"Consolidation failed: {exc}"})


def require_passcode() -> None:
    expected = st.secrets.get("APP_PASSCODE")
    if not expected:
        st.warning("No APP_PASSCODE set in Streamlit Secrets. Add one before sharing externally.")
        return

    if st.session_state.get("authenticated"):
        return

    st.title("Nebius Agent Tester")
    st.caption("Enter the tester passcode to continue.")
    code = st.text_input("Access passcode", type="password")
    if st.button("Unlock"):
        if code == expected:
            st.session_state["authenticated"] = True
            st.rerun()
        else:
            st.error("Incorrect passcode.")
    st.stop()


st.set_page_config(page_title="Nebius Agent Tester", page_icon="🤖")
require_passcode()

# --- Session State ---
if "messages" not in st.session_state:
    st.session_state.messages = [
        {
            "role": "system",
            "content": (
                "You are a helpful financial test assistant. Always use "
                "consolidate_and_ratio_check for consolidation and ratio calculations. "
                "If passed is false, report the failed checks before any ratios."
            ),
        }
    ]
if "user_messages" not in st.session_state:
    st.session_state.user_messages = 0
if "traces" not in st.session_state:
    st.session_state.traces = []
if "feedback" not in st.session_state:
    st.session_state.feedback = []

client = OpenAI(
    base_url=BASE_URL,
    api_key=st.secrets["NEBIUS_API_KEY"],
)

# --- Sidebar: Usage, Feedback & Export ---
with st.sidebar:
    st.header("Session Controls")
    remaining = max(0, MAX_USER_MESSAGES - st.session_state.user_messages)
    st.metric("Messages remaining", f"{remaining} / {MAX_USER_MESSAGES}")

    if st.button("Reset chat"):
        st.session_state.messages = [
            {
                "role": "system",
                "content": (
                    "You are a helpful financial test assistant. Always use "
                    "consolidate_and_ratio_check for consolidation and ratio calculations. "
                    "If passed is false, report the failed checks before any ratios."
                ),
            }
        ]
        st.session_state.user_messages = 0
        st.session_state.traces = []
        st.rerun()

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
        st.success("Feedback saved to this session.")

    export_payload = {
        "exported_at": datetime.now(timezone.utc).isoformat(),
        "model": MODEL,
        "user_messages_used": st.session_state.user_messages,
        "max_user_messages": MAX_USER_MESSAGES,
        "messages": st.session_state.messages,
        "tool_traces": st.session_state.traces,
        "feedback": st.session_state.feedback,
    }
    st.download_button(
        label="Download feedback JSON",
        data=json.dumps(export_payload, indent=2),
        file_name="nebius_agent_feedback.json",
        mime="application/json",
    )

# --- Main Chat ---
st.title("Nebius Agent Tester")

for msg in st.session_state.messages:
    role = msg.get("role")
    content = msg.get("content")
    if role in ("user", "assistant") and content:
        with st.chat_message(role):
            st.markdown(content)
            for trace in msg.get("_tool_captions", []):
                st.caption(trace)

if st.session_state.user_messages >= MAX_USER_MESSAGES:
    st.info("You have reached the message limit for this session. Use 'Reset chat' in the sidebar to start over.")
    st.stop()

prompt = st.chat_input("Ask the agent something...")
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
            )
            msg = resp.choices[0].message

            if msg.tool_calls:
                st.session_state.messages.append(msg.model_dump())
                for tc in msg.tool_calls:
                    args = json.loads(tc.function.arguments or "{}")
                    if tc.function.name == "consolidate_and_ratio_check":
                        result = run_finance_tool(args)
                    else:
                        result = run_mock_tool(tc.function.name, args)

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

            reply = msg.content or ""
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

# --- File Upload Consolidation (outside chat loop) ---
MAX_ATTACHMENT_CHARS = 12000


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
    }

    try:
        if lower.endswith((".csv", ".tsv")):
            sep = "\t" if lower.endswith(".tsv") else ","
            df = pd.read_csv(pd.io.common.BytesIO(raw), sep=sep)
            meta["kind"] = "table"
            meta["dataframe"] = df
            meta["preview"] = (
                f"Columns: {list(df.columns)} | Shape: {df.shape}\n"
                f"{df.head(25).to_markdown(index=False)}"
            )[:MAX_ATTACHMENT_CHARS]
            return meta

        if lower.endswith((".xlsx", ".xls", ".xlsm")):
            df = pd.read_excel(pd.io.common.BytesIO(raw))
            meta["kind"] = "table"
            meta["dataframe"] = df
            meta["preview"] = (
                f"Columns: {list(df.columns)} | Shape: {df.shape}\n"
                f"{df.head(25).to_markdown(index=False)}"
            )[:MAX_ATTACHMENT_CHARS]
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

        if lower.endswith(
            (".txt", ".md", ".log", ".py", ".sql", ".csv", ".yaml", ".yml", ".xml", ".ini")
        ):
            meta["kind"] = "text"
            meta["preview"] = raw.decode("utf-8", errors="replace")[:MAX_ATTACHMENT_CHARS]
            return meta

        # Best-effort text fallback for unfamiliar extensions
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


# --- Universal File Attachment (any format) ---
st.divider()
st.subheader("Attach Any File")

uploaded_files = st.file_uploader(
    "Drop any file to include in the conversation",
    type=None,
    accept_multiple_files=True,
)

if uploaded_files:
    attachments = [extract_attachment_context(f) for f in uploaded_files]
    st.session_state["attachments"] = attachments

    for att in attachments:
        with st.expander(f"{att['filename']} ({att['kind']}, {att['size_kb']} KB)", expanded=False):
            st.code(att["preview"][:3000] or "(empty)")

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
            st.success("Attached to chat. Ask a question in the chat box above.")
            st.rerun()

    with col2:
        table_atts = [a for a in attachments if a["dataframe"] is not None]
        if table_atts and st.button("Run TB consolidation on first table"):
            tb_df = table_atts[0]["dataframe"]
            if "entity_id" in tb_df.columns:
                eids = sorted(tb_df["entity_id"].dropna().astype(str).unique().tolist())
                entities_df = pd.DataFrame(
                    [
                        {"entity_id": eid, "currency": "GBP", "ownership_pct": 1.0, "is_parent": i == 0}
                        for i, eid in enumerate(eids)
                    ]
                )
            else:
                entities_df = pd.DataFrame(
                    [{"entity_id": "PARENT", "currency": "GBP", "ownership_pct": 1.0, "is_parent": True}]
                )
            res = consolidate_and_verify(entities_df, tb_df, fx_rates={"GBP": 1.0, "USD": 0.8})
            st.session_state.messages.append(
                {
                    "role": "user",
                    "content": (
                        f"Consolidation ran on `{table_atts[0]['filename']}`:\n"
                        + json.dumps({"passed": res.passed, "checks": res.checks, "summary": res.summary, "ratios": res.ratios})
                    ),
                }
            )
            st.rerun()
