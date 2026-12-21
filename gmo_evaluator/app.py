import io
import re
import streamlit as st
from docx import Document

st.set_page_config(page_title="Gene-Edited Crop Evaluator", layout="wide")

# ---------------------------------------------------------------------------
# Case Study Data (Closed-Loop, Zero External API Calls)
# ---------------------------------------------------------------------------
CASE_STUDY_NAME = "Case Study A: Sanatech Seed Sicilian Rouge High GABA Tomato (#87-17, Japan)"

STEPS = {
    1: {
        "name": "Application Context & Type of Genetic Modification",
        "prompt": (
            "Based on `SDN1_case_studyA.docx` (*Sanatech Seed Sicilian Rouge High GABA Tomato, `#87-17`*), "
            "select the genetic modification category and justify **both**: (1) the trait function/intended use "
            "(food, home-garden seedlings, off-spec feed) and (2) which agencies trigger in Japan."
        ),
        "options": [
            "1. Transgenic: Stable insertion of foreign DNA from a non-crossable species [Ahmad et al., 2026].",
            "2. Cisgenic: Stable insertion of genes from the same or a crossable species [Ahmad et al., 2026].",
            "3. Transgene-free genome editing (loss-of-function): Targeted modification of an endogenous gene with no stably integrated foreign DNA [Ishii, 2025].",
        ],
        "correct_option_index": 2,
        "rubric": {
            # Only phrases that state the ABSENCE of foreign DNA count (a bare "foreign dna" would pass "it contains foreign DNA").
            "foreign_dna": [
                "no foreign dna", "no foreign", "without foreign", "free of foreign", "lacks foreign",
                "not contain foreign", "no exogenous", "no transgene", "transgene-free", "endogenous",
            ],
            "trait_use": ["gaba", "slgad3", "food", "seedling", "feed"],
            "agencies": ["mhlw", "maff"],
        },
        "hint": (
            "Check `SDN1_case_studyA.docx`: Does `#87-17` retain any foreign DNA? "
            "Which endogenous gene is edited to boost γ-aminobutyric acid (GABA), and which two Japanese ministries "
            "received notifications on December 11, 2020?"
        ),
        "summary_md": (
            "- **Modification Category:** Transgene-free genome editing (no stably integrated foreign DNA) [Ishii, 2025; Ahmad et al., 2026].\n"
            "- **Trait / Intended Use:** Targets the C-terminal autoinhibitory domain of endogenous `SlGAD3` to boost fruit **GABA ~4–6×** "
            "(fresh/online food, home-garden seedlings, and off-specification fruit for **feed**) [SDN1_case_studyA.docx].\n"
            "- **Regulatory Triggers (Japan):** **MHLW** (food safety) and **MAFF** (biodiversity & feed-use notifications, Dec 11, 2020)."
        ),
    },
    2: {
        "name": "Classification & Evidence Evaluation (SDN Type & Off-Target Risk)",
        "prompt": (
            "How would you classify **Sicilian Rouge High GABA (`#87-17`)** (**SDN-1, SDN-2, or SDN-3**), "
            "and what specific molecular edit and off-target validation tools justify your conclusion? "
            "*(Cite `SDN1_case_studyA.docx` / `Ishii, 2025`.)*"
        ),
        "options": None,
        "rubric": {
            "sdn1": ["sdn-1", "sdn1"],
            "mechanism": ["single-base", "single base", "insertion", "slgad3", "no template", "template-free", "no exogenous", "no foreign"],
            "off_target": ["crisprdirect", "cas-offinder", "in silico", "off-target"],
        },
        "hint": (
            "Be sure to include all 3 elements: (1) the exact **SDN classification**, (2) whether an exogenous donor template "
            "was used and what edit occurred in **`SlGAD3`**, and (3) the ***in silico* off-target tools** used (`CRISPRdirect` / `Cas-OFFinder`) [Ishii, 2025]."
        ),
        "summary_md": (
            "- **SDN Classification:** **SDN-1** (template-free targeted modification) [Ishii, 2025].\n"
            "- **DNA Repair & Edit:** CRISPR-Cas9 **single-base insertion in `SlGAD3`** (truncating the C-terminal autoinhibitory domain) with no foreign DNA remaining.\n"
            "- **Off-Target Validation:** *In silico* prediction via **`CRISPRdirect`** and **`Cas-OFFinder`** [Ishii, 2025]."
        ),
    },
    3: {
        "name": "Global Regulatory Pathway & Analytical Traceability",
        "prompt": (
            "Compare how `#87-17` is regulated in **at least two contrasting jurisdictions** "
            "(e.g., Japan/USA/Philippines/Singapore/Canada vs. EU/New Zealand/South Korea), and explain why "
            "the absence of foreign DNA creates a **traceability and organic-coexistence dilemma** "
            "(`Ishii & Ishii, 2022`; `Song et al., 2026`)."
        ),
        "options": None,
        "rubric": {
            "exempt_jurisdictions": ["japan", "usa", "u.s.", "united states", "aphis", "usda", "philippines", "singapore", "canada", "cartagena"],
            "strict_jurisdictions": ["eu", "europe", "european union", "new zealand", "south korea", "korea", "gmo"],
            "traceability": ["traceability", "organic", "class 2", "class 3", "no foreign dna", "distinguish", "maff"],
        },
        "hint": (
            "Contrast at least **one cleared/exempt jurisdiction** (Japan Cartagena exemption, USA USDA-APHIS AIR `20-140-01`, "
            "Philippines `BPI-PBI-CNC No. 24-001`, Singapore SFA, Canada Health Canada) with **one stricter/process-based regime** "
            "(EU, NZ, South Korea), and explain how lacking foreign DNA complicates **organic exclusion and Class 2/3 detection** [Song et al., 2026]."
        ),
        "summary_md": (
            "- **5 Cleared Jurisdictions (No Foreign Sales Confirmed as of Dec 2026):** Japan (Cartagena exemption + MHLW/MAFF), "
            "USA (USDA-APHIS AIR `20-140-01`), Philippines (`BPI-PBI-CNC No. 24-001`), Singapore (SFA, Oct 30, 2025), and Canada (Health Canada non-novel food, May 14, 2026).\n"
            "- **Stricter Contrasts:** Treated as regulated or transitional under process-based frameworks (e.g., EU, New Zealand, South Korea) [Lukasiewicz & Smulders, 2026].\n"
            "- **Traceability & Organic Coexistence:** Without foreign DNA, proving a crop is not a GMO is difficult (`Ishii & Ishii, 2022`); "
            "MAFF's organic exclusion review (initiated Dec 2019) remained pending as of 2025; maps to **Class 2/3 target-information challenges** [Song et al., 2026]."
        ),
    },
    4: {
        "name": "Biocontainment & Social Acceptance",
        "prompt": (
            "Identify **(1) at least one biocontainment/environmental-release risk** for `#87-17` "
            "(e.g., field gene-flow trials, May 2021 free seedling distribution, organic coexistence) AND "
            "**(2) at least two social/communication factors** shaping public acceptance in Japan "
            "(`Shineha et al., 2024`; `Shigi & Seo, 2023`; `Tabei et al., 2020`; `Ishii, 2025`)."
        ),
        "options": None,
        "rubric": {
            "biocontainment": ["gene flow", "field trial", "seedling", "home garden", "20,000", "5,000", "organic", "pollen", "outcrossing"],
            "social": ["label", "labeling", "trust", "credibility", "wtp", "willingness to pay", "76 jpy", "ok seed", "petition", "school", "twitter", "retweet", "negative", "wait-and-watch", "non-gmo"],
        },
        "hint": (
            "Mention (1) the **lack of peer-reviewed field gene-flow trials** or the **~20,000 free seedlings distributed to 5,000 home gardeners**, "
            "and (2) public acceptance findings such as **65.2% wanting mandatory labeling** (`Shineha et al., 2024`), "
            "**highest WTP for functional-info labels (76 JPY)** (`Shigi & Seo, 2023`), **`OK seed` / school-petition opposition**, or "
            "**retweet-amplified negativity on Twitter** (`Tabei et al., 2020`)."
        ),
        "summary_md": (
            "- **Biocontainment & Distribution:** No dedicated peer-reviewed field trials measuring pollen-mediated gene flow for `#87-17`; "
            "~20,000 free seedlings given to 5,000 home gardeners (May 2021) alongside closed-loop contract farming; organic coexistence concerns remain [SDN1_case_studyA.docx].\n"
            "- **Public Trust & Communication:** Expert–public gap (`Shineha et al., 2024`: 73.6% experts vs. 23.5% public; 65.2% public favor mandatory labeling); "
            "WTP highest for functional-info label (**76 JPY** vs. 11 JPY plain) (`Shigi & Seo, 2023`); voluntary **'OK seed'** labels, Consumers Union & school-petition opposition; "
            "Twitter analysis showed 90% retweets and 54.5%–62.8% negative tone (`Tabei et al., 2020`)."
        ),
    },
    5: {
        "name": "Developer Requests & Final Recommendations",
        "prompt": (
            "As a reviewer finalizing the dossier for **Sanatech Life Science** (formerly Sanatech Seed Co., Ltd.), "
            "provide **at least two concrete, product-specific requests or recommendations** before expanding commercial rollout "
            "(domestically or abroad)."
        ),
        "options": None,
        "rubric": {
            "recs_1": ["sequence", "wgs", "wet-lab", "off-target", "vector", "traceability", "disclosure", "class 1", "class 2", "detection"],
            "recs_2": ["label", "labeling", "communication", "school", "consent", "monitoring", "field", "gene flow", "organic", "coexistence"],
        },
        "hint": (
            "Include at least **two actionable requests** tied to `#87-17`—for example: wet-lab/WGS confirmation of no residual CRISPR vector, "
            "sharing Class 1/2 molecular disclosure data for traceability/organic coexistence, adopting functional-benefit + safety labeling "
            "(and avoiding unconsented school/care-center distribution), or post-release environmental monitoring."
        ),
        "summary_md": (
            "- **Recommended Developer Actions:**\n"
            "  1. Supplement *in silico* checks with transparent sequencing confirming absence of residual vector DNA and off-target edits.\n"
            "  2. Share standardized molecular disclosure/detection data (**Class 1/2**, `Song et al., 2026`) for organic coexistence and border traceability.\n"
            "  3. Use clear **functional-benefit + safety labeling** and obtain explicit consent before any distribution to sensitive venues (e.g., schools/care centers).\n"
            "  4. Conduct targeted post-release gene-flow/persistence monitoring given the absence of dedicated `#87-17` field trials."
        ),
    },
}

# ---------------------------------------------------------------------------
# Helper: Keyword matching (whole words / phrases only)
# ---------------------------------------------------------------------------
def normalize(text):
    """Lowercase, treat hyphens/curly quotes as plain characters, and collapse whitespace."""
    text = text.lower().replace("\u2019", "'").replace("\u2010", "-").replace("\u2011", "-").replace("\u2013", "-")
    text = text.replace("-", " ")  # "off-target" == "off target", "sdn-1" == "sdn 1"
    return re.sub(r"\s+", " ", text).strip()


def contains_keyword(text, keyword):
    """True if `keyword` appears in `text` as a whole word or phrase (optional plural s/es).

    Prevents substring false positives such as "us" matching "because" or "eu" matching "neutral".
    """
    pattern = r"(?<![a-z0-9])" + re.escape(normalize(keyword)) + r"(?:s|es)?(?![a-z0-9])"
    return re.search(pattern, text) is not None


# ---------------------------------------------------------------------------
# Helper: Generate Downloadable Word Document (.docx) in Memory
# ---------------------------------------------------------------------------
def build_docx(case_study, report_sections, statuses):
    doc = Document()
    doc.add_heading("Genome-Edited Crop Product Evaluation Report", level=0)
    doc.add_paragraph(f"Case Study: {case_study}")
    doc.add_paragraph("Developer: Sanatech Life Science Co., Ltd. (formerly Sanatech Seed Co., Ltd.)")

    for i in range(1, 6):
        doc.add_heading(f"{i}. {STEPS[i]['name']} ({statuses[i]})", level=1)
        clean_text = report_sections[i].replace("**", "").replace("`", "")
        doc.add_paragraph(clean_text)

    doc.add_heading("Primary Sources", level=1)
    doc.add_paragraph(
        "SDN1_case_studyA.docx (citing Nonaka et al., 2017; Tabei et al., 2020; Matsuo & Tachikawa, 2022; "
        "Ishii & Ishii, 2022; Ezura, 2022; Shigi & Seo, 2023; Shineha et al., 2024; Ishii, 2025; "
        "USDA GAIN JA2020-0200; Non-GMO Project, 2026; SmartAgri Magazine, 2026); plus Ahmad et al. (2026), "
        "Song et al. (2026), Lukasiewicz & Smulders (2026), and Venkataraman et al. (2025)."
    )

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer

# ---------------------------------------------------------------------------
# State Initialization
# ---------------------------------------------------------------------------
def reset_workshop():
    st.session_state.current_step = 1
    st.session_state.retries_used = 0
    st.session_state.completed = False
    st.session_state.feedback = ""
    st.session_state.report = {i: "*Pending completion*" for i in range(1, 6)}
    st.session_state.statuses = {i: "Pending" for i in range(1, 6)}

if "current_step" not in st.session_state:
    reset_workshop()

# ---------------------------------------------------------------------------
# Top Navigation Bar
# ---------------------------------------------------------------------------
col_top1, col_top2 = st.columns([3.5, 1])
with col_top1:
    selected_case = st.selectbox(
        "Active Case Study",
        [CASE_STUDY_NAME],
        on_change=reset_workshop,
    )
with col_top2:
    st.write("")
    if st.button("Reset Workshop", use_container_width=True):
        reset_workshop()
        st.rerun()

progress_val = 1.0 if st.session_state.completed else (st.session_state.current_step - 1) / 5
label_txt = (
    "Workshop Complete — Ready to Download Report"
    if st.session_state.completed
    else f"Step {st.session_state.current_step} of 5 — {STEPS[st.session_state.current_step]['name']} | Retries used: {st.session_state.retries_used}/2"
)
st.progress(progress_val, text=label_txt)

# ---------------------------------------------------------------------------
# Two-Panel Layout
# ---------------------------------------------------------------------------
left_col, right_col = st.columns([1.15, 1], gap="large")

with left_col:
    st.subheader("💬 Guided Q&A Facilitator")

    if st.session_state.completed:
        st.success("All 5 steps completed! Review your finalized report on the right and click **Download Report (.docx)**.")
    else:
        step_num = st.session_state.current_step
        step = STEPS[step_num]
        st.markdown(f"### Step {step_num}: {step['name']}")
        st.markdown(step["prompt"])

        if st.session_state.feedback:
            st.warning(st.session_state.feedback)

        with st.form(key=f"step_{step_num}_form"):
            choice_idx = None
            if step["options"]:
                choice = st.radio("Select one option:", step["options"], index=None)
                if choice:
                    choice_idx = step["options"].index(choice)

            justification = st.text_area(
                "Your justification / evidence (from the case study):",
                height=140,
                placeholder="Write your evidence-based justification here...",
            )
            submitted = st.form_submit_button("Submit Evaluation Step", type="primary")

        if submitted:
            text_norm = normalize(justification)
            missing = []

            if step["options"] is not None and choice_idx != step["correct_option_index"]:
                missing.append("correct modification category selection")

            for group_name, keywords in step["rubric"].items():
                if not any(contains_keyword(text_norm, kw) for kw in keywords):
                    missing.append(group_name.replace("_", " "))

            if not missing:
                st.session_state.report[step_num] = step["summary_md"]
                st.session_state.statuses[step_num] = "Independent Pass"
                st.session_state.feedback = ""
                st.session_state.retries_used = 0
                if step_num == 5:
                    st.session_state.completed = True
                else:
                    st.session_state.current_step += 1
                st.rerun()
            else:
                if st.session_state.retries_used >= 2:
                    st.session_state.report[step_num] = step["summary_md"]
                    st.session_state.statuses[step_num] = "Guided Completion"
                    st.session_state.feedback = (
                        f"Retry limit reached for Step {step_num}. The key evidence has been added to your report "
                        f"as **Guided Completion**. Let's move forward!"
                    )
                    st.session_state.retries_used = 0
                    if step_num == 5:
                        st.session_state.completed = True
                    else:
                        st.session_state.current_step += 1
                    st.rerun()
                else:
                    st.session_state.retries_used += 1
                    st.session_state.feedback = (
                        f"**Good start, but your answer is missing some required evidence** "
                        f"(Retry {st.session_state.retries_used}/2).\n\n"
                        f"**Nudge:** {step['hint']}"
                    )
                    st.rerun()

with right_col:
    st.subheader("📄 Live Product Evaluation Report")
    for i in range(1, 6):
        badge = st.session_state.statuses[i]
        st.markdown(f"**{i}. {STEPS[i]['name']}** — *`{badge}`*")
        st.markdown(st.session_state.report[i])
        st.divider()

    docx_buffer = build_docx(selected_case, st.session_state.report, st.session_state.statuses)
    st.download_button(
        label="Download Report (.docx)",
        data=docx_buffer,
        file_name="High_GABA_Tomato_Evaluation_Report.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        disabled=not st.session_state.completed,
        type="primary",
        use_container_width=True,
    )
