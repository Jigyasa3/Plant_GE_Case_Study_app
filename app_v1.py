import json
import os
import streamlit as st
from google import genai
from google.genai import types

st.set_page_config(page_title="Gene-Edited Crop Evaluator", layout="wide")

# Initialize Gemini client (reads GEMINI_API_KEY from env or st.secrets)
client = genai.Client(api_key=os.getenv("GEMINI_API_KEY", st.secrets.get("GEMINI_API_KEY", "")))

with open("system_prompt.txt", "r", encoding="utf-8") as f:
    SYSTEM_PROMPT = f.read()

# Session state initialization
def reset_session():
    st.session_state.messages = []
    st.session_state.current_step = 1
    st.session_state.retries_used = 0
    st.session_state.ready_for_export = False
    st.session_state.report = {
        "section_1": "*Pending Step 1*",
        "section_2": "*Pending Step 2*",
        "section_3": "*Pending Step 3*",
        "section_4": "*Pending Step 4*",
        "section_5": "*Pending Step 5*",
    }

if "messages" not in st.session_state:
    reset_session()

# Top bar: Case-study selector & Reset
top_col1, top_col2 = st.columns([3, 1])
with top_col1:
    case_study = st.selectbox(
        "Active Case Study",
        ["Case Study A: Sicilian Rouge High GABA Tomato (#87-17)", "Add Case Study B here..."],
        on_change=reset_session,
    )
with top_col2:
    if st.button("Reset Workshop", use_container_width=True):
        reset_session()
        st.rerun()

# Progress bar
st.progress(min(st.session_state.current_step, 5) / 5, text=f"Step {min(st.session_state.current_step, 5)} of 5 | Retries used this step: {st.session_state.retries_used}/2")

# Two-panel layout
left_col, right_col = st.columns([1.15, 1])

with left_col:
    st.subheader("💬 Guided Q&A Facilitator")
    for msg in st.session_state.messages:
        with st.chat_message(msg["role"]):
            st.markdown(msg["content"])

    # Kick off Step 1 automatically if empty
    if not st.session_state.messages:
        starter = (
            "Welcome! Let's evaluate **Sanatech Seed *Sicilian Rouge High GABA* Tomato (`#87-17`)**.\n\n"
            "**Step 1:** Which category describes this edit?\n"
            "1. **Transgenic:** Stable insertion of foreign DNA from a non-crossable species.\n"
            "2. **Cisgenic:** Stable insertion of genes from the same/crossable species.\n"
            "3. **Transgene-free genome editing (loss-of-function):** Targeted modification of an endogenous gene with no foreign DNA.\n\n"
            "Also state the **trait/intended use** and which **regulatory agencies** trigger in Japan."
        )
        st.session_state.messages.append({"role": "assistant", "content": starter})
        with st.chat_message("assistant"):
            st.markdown(starter)

    user_input = st.chat_input("Enter your evaluation response...")
    if user_input:
        st.session_state.messages.append({"role": "user", "content": user_input})
        with st.chat_message("user"):
            st.markdown(user_input)

        # Call Gemini with strict JSON output
        response = client.models.generate_content(
            model="gemini-2.5-flash",
            contents=[
                types.Content(
                    role="user" if m["role"] == "user" else "model",
                    parts=[types.Part.from_text(text=m["content"])],
                )
                for m in st.session_state.messages
            ],
            config=types.GenerateContentConfig(
                system_instruction=SYSTEM_PROMPT,
                response_mime_type="application/json",
                temperature=0.2,
            ),
        )

        data = json.loads(response.text)
        st.session_state.current_step = data.get("current_step", st.session_state.current_step)
        st.session_state.retries_used = data.get("retries_used", st.session_state.retries_used)
        st.session_state.ready_for_export = data.get("ready_for_export", False)

        for key, val in data.get("report_updates", {}).items():
            if val:
                st.session_state.report[key] = val

        st.session_state.messages.append({"role": "assistant", "content": data["assistant_message"]})
        st.rerun()

with right_col:
    st.subheader("📄 Live Product Evaluation Report")
    report_md = f"""# Genome-Edited Crop Product Evaluation Report
**Case Study:** {case_study}

## 1. Application Context & Genetic Modification
{st.session_state.report['section_1']}

## 2. Editing Mechanism & Off-Target Risk Assessment
{st.session_state.report['section_2']}

## 3. Global Regulatory Pathway & Analytical Traceability
{st.session_state.report['section_3']}

## 4. Biocontainment & Social Acceptance
{st.session_state.report['section_4']}

## 5. Developer Requests & Final Recommendations
{st.session_state.report['section_5']}
"""
    st.markdown(report_md)

    st.download_button(
        label="Download Report (Markdown)",
        data=report_md,
        file_name="High_GABA_Tomato_Evaluation_Report.md",
        mime="text/markdown",
        disabled=not st.session_state.ready_for_export,
        use_container_width=True,
    )
