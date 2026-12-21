import json
import streamlit as st
from openai import OpenAI

client = OpenAI(
    base_url="https://api.tokenfactory.nebius.com/v1/",
    api_key=st.secrets["NEBIUS_API_KEY"],
)
MODEL = "nvidia/Nemotron-3_5-Lightning"
MAX_TOOL_STEPS = 4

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
    }
]

def run_mock_tool(name: str, args: dict) -> str:
    if name == "lookup_sample_record":
        return json.dumps({"record_id": args.get("record_id"), "status": "verified"})
    return json.dumps({"error": "Unknown tool"})

st.title("Nebius Agent Tester")
if "messages" not in st.session_state:
    st.session_state.messages = [{"role": "system", "content": "You are a helpful test assistant."}]

for msg in st.session_state.messages:
    if msg.get("role") in ("user", "assistant") and msg.get("content"):
        with st.chat_message(msg["role"]):
            st.markdown(msg["content"])

if prompt := st.chat_input("Ask the agent something..."):
    st.session_state.messages.append({"role": "user", "content": prompt})
    with st.chat_message("user"):
        st.markdown(prompt)

    with st.chat_message("assistant"):
        for _ in range(MAX_TOOL_STEPS):
            resp = client.chat.completions.create(model=MODEL, messages=st.session_state.messages, tools=TOOLS)
            msg = resp.choices[0].message
            if msg.tool_calls:
                st.session_state.messages.append(msg.model_dump())
                for tc in msg.tool_calls:
                    args = json.loads(tc.function.arguments or "{}")
                    result = run_mock_tool(tc.function.name, args)
                    st.session_state.messages.append({"role": "tool", "tool_call_id": tc.id, "content": result})
                continue
            reply = msg.content or ""
            st.markdown(reply)
            st.session_state.messages.append({"role": "assistant", "content": reply})
            break
        else:
            st.warning("Stopped: reached max tool steps.")
