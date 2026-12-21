import io
import json
import logging
import os
import re
import urllib.request
from html.parser import HTMLParser
from pathlib import Path

import streamlit as st
from docx import Document
from google import genai
from google.genai import types
from pypdf import PdfReader

logging.getLogger("pypdf").setLevel(logging.ERROR)  # silence font-encoding warnings

st.set_page_config(page_title="Gene-Edited Crop Evaluator", layout="wide")

APP_DIR = Path(__file__).parent
DOCS_DIR = APP_DIR / "docs"
MAX_WEB_CHARS = 60_000  # cap per web page so one long page can't dominate the context
# Documents sent to Gemini by default (the case study, the papers system_prompt.txt cites,
# and the PDFs that replace blocked web links)
DEFAULT_DOCS = [
    "SDN1_case_studyA.docx",
    "Ahmad_2027.pdf",
    "Song_2026.pdf",
    "Lukasiewicz_2026.pdf",
    "Venkataraman_2025.pdf",
    "Ishii_2025.pdf",
    "Nonaka_2017.pdf",
    "Ezura_2022.pdf",
    "APHIS_USDA_response.pdf",
    "ISAAA_crop_biotech_update.pdf",
]


def get_api_key():
    key = os.getenv("GEMINI_API_KEY")
    if key:
        return key
    try:  # st.secrets raises if no secrets.toml exists
        return st.secrets["GEMINI_API_KEY"]
    except Exception:
        return ""


api_key = get_api_key()
if not api_key:
    st.error("No Gemini API key found. Set GEMINI_API_KEY in your environment or in .streamlit/secrets.toml.")
    st.stop()
client = genai.Client(api_key=api_key)

SYSTEM_PROMPT = (APP_DIR / "system_prompt.txt").read_text(encoding="utf-8")


# ---------- Reference library loading ----------
def pdf_text(data: bytes) -> str:
    return "\n".join((page.extract_text() or "") for page in PdfReader(io.BytesIO(data)).pages)


def docx_text(path: Path) -> str:
    doc = Document(path)
    parts = [p.text for p in doc.paragraphs]
    for table in doc.tables:
        for row in table.rows:
            parts.append(" | ".join(cell.text for cell in row.cells))
    return "\n".join(parts)


@st.cache_data(show_spinner="Reading documents in docs/ ...")
def load_docs() -> dict:
    texts = {}
    for path in sorted(DOCS_DIR.iterdir()):
        if path.name.startswith(("~$", ".")):
            continue
        if path.suffix.lower() == ".pdf":
            texts[path.name] = pdf_text(path.read_bytes())
        elif path.suffix.lower() == ".docx":
            texts[path.name] = docx_text(path)
    return texts


class _TextExtractor(HTMLParser):
    SKIP = {"script", "style", "noscript", "nav", "header", "footer", "svg", "form"}

    def __init__(self):
        super().__init__()
        self.parts, self._skip = [], 0

    def handle_starttag(self, tag, attrs):
        if tag in self.SKIP:
            self._skip += 1

    def handle_endtag(self, tag):
        if tag in self.SKIP and self._skip:
            self._skip -= 1

    def handle_data(self, data):
        if not self._skip and data.strip():
            self.parts.append(data.strip())


BLOCK_MARKERS = ("Just a moment...", "Checking your browser", "Temporarily Unavailable", "Access Denied")


@st.cache_data(show_spinner="Fetching web sources ...", ttl=24 * 3600)
def load_web_sources(urls: tuple) -> dict:
    """Return {url: text or None}. None means the page could not be read."""
    results = {}
    headers = {"User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 "
                             "(KHTML, like Gecko) Chrome/131.0 Safari/537.36"}
    for url in urls:
        try:
            with urllib.request.urlopen(urllib.request.Request(url, headers=headers), timeout=30) as resp:
                data = resp.read()
                ctype = resp.headers.get("Content-Type", "")
            if "pdf" in ctype or data[:4] == b"%PDF":
                text = pdf_text(data)
            else:
                html = data.decode(resp.headers.get_content_charset() or "utf-8", errors="replace")
                if any(m in html[:5000] for m in BLOCK_MARKERS):
                    results[url] = None
                    continue
                parser = _TextExtractor()
                parser.feed(html)
                text = "\n".join(parser.parts)
            results[url] = text[:MAX_WEB_CHARS] if text.strip() else None
        except Exception:
            results[url] = None
    return results


# URLs are listed in backticks under "# WEB SOURCES" in system_prompt.txt
web_section = SYSTEM_PROMPT.split("# WEB SOURCES", 1)[1] if "# WEB SOURCES" in SYSTEM_PROMPT else ""
WEB_URLS = tuple(re.findall(r"`(https?://[^`\s]+)`", web_section))

DOC_TEXTS = load_docs()

with st.sidebar:
    st.header("📚 Reference library")
    selected_docs = st.multiselect(
        "Documents sent to Gemini",
        options=list(DOC_TEXTS),
        default=[d for d in DEFAULT_DOCS if d in DOC_TEXTS],
        help="Every selected document is sent on every turn. More documents means more tokens per message.",
    )
    use_web = st.checkbox(f"Include web sources ({len(WEB_URLS)} links)", value=True)
    web_texts = load_web_sources(WEB_URLS) if use_web and WEB_URLS else {}
    failed = [u for u, t in web_texts.items() if t is None]
    if failed:
        with st.expander(f"⚠️ {len(failed)} web source(s) could not be read"):
            for u in failed:
                st.caption(u)

library_parts = [f"=== DOCUMENT: {name} ===\n{DOC_TEXTS[name]}" for name in selected_docs]
for url, text in web_texts.items():
    body = text if text is not None else "[UNAVAILABLE: page could not be fetched. Do not invent its content.]"
    library_parts.append(f"=== WEB SOURCE: {url} ===\n{body}")
FULL_SYSTEM_PROMPT = SYSTEM_PROMPT + "\n\n# REFERENCE LIBRARY (full text)\n\n" + "\n\n".join(library_parts)

with st.sidebar:
    st.caption(f"≈ {len(FULL_SYSTEM_PROMPT) // 4:,} tokens of context per message")
    if st.button("Re-fetch web sources"):
        load_web_sources.clear()
        st.rerun()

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
        try:
            with st.spinner("Evaluating..."):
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
                        system_instruction=FULL_SYSTEM_PROMPT,
                        response_mime_type="application/json",
                        temperature=0.2,
                    ),
                )
            data = json.loads(response.text)
        except json.JSONDecodeError:
            st.session_state.messages.pop()  # let the user resend
            st.error("Gemini returned a response that was not valid JSON. Please send your answer again.")
            st.stop()
        except Exception as e:
            st.session_state.messages.pop()
            st.error(f"Gemini API error: {e}")
            st.stop()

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
