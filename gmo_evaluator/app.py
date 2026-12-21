import io
import re
import streamlit as st
from docx import Document

st.set_page_config(page_title="Gene-Edited Crop Evaluator", layout="wide")

# Global styling for every st.radio (all multiple-choice and yes/no questions):
# put each selection circle level with the FIRST line of its option text instead of
# centring it on a multi-line option, and space the options apart.
st.markdown(
    """
    <style>
    div[data-testid="stRadio"] div[role="radiogroup"] { gap: 0.6rem; }
    /* each option: label[data-testid="stRadioOption"] > div (flex: circle + text) */
    div[data-testid="stRadio"] [data-testid="stRadioOption"] > div { align-items: flex-start !important; }
    div[data-testid="stRadio"] [data-testid="stRadioOption"] > div > div:first-child { margin-top: 0.2rem; }
    </style>
    """,
    unsafe_allow_html=True,
)

# ---------------------------------------------------------------------------
# Case Study Data (Closed-Loop, Zero External API Calls)
# ---------------------------------------------------------------------------
CASE_STUDY_NAME = "Case Study A: Sanatech Seed Sicilian Rouge High GABA Tomato (#87-17, Japan)"
MAX_RETRIES = 2  # 3 attempts per question in total

# Item types:
#   "mcq"   single-choice question with one correct option
#   "yesno" opinion question; any answer is recorded
#   "text"  free-text answer graded by keyword groups
#   "info"  reading card with a Continue button (not graded, not in the report)
STEPS = [
    {
        "name": "Application Context & Type of Genetic Modification",
        "intro": (
            "Conduct a structured biosafety evaluation and explore the regulatory review process for the "
            "**Sanatech Seed Sicilian Rouge High GABA Tomato (`#87-17`)**."
        ),
        "items": [
            {
                "id": "1.1",
                "type": "mcq",
                "title": "Genetic Modification Category",
                "prompt": "Select the genetic modification category that describes `#87-17`.",
                "options": [
                    "A. Transgenic: Stable insertion of foreign DNA from a non-crossable species [Ahmad et al., 2026].",
                    "B. Cisgenic: Stable insertion of genes from the same or a crossable species [Ahmad et al., 2026].",
                    "C. Transgene-free genome editing (loss-of-function): Targeted modification of an endogenous gene with no stably integrated foreign DNA [Ishii, 2025].",
                ],
                "correct": 2,
                "hint": "Check `SDN1_case_studyA.docx`: does `#87-17` retain any foreign DNA, and is the edited gene endogenous to tomato?",
                "explanation": (
                    "`#87-17` is a transgene-free genome-edited tomato: CRISPR-Cas9 modified the endogenous `SlGAD3` gene "
                    "(truncating its C-terminal autoinhibitory domain to raise fruit GABA ~4–6×) and no stably integrated "
                    "foreign DNA remains [Ishii, 2025; Ahmad et al., 2026]."
                ),
            },
            {
                "id": "1.2",
                "type": "mcq",
                "title": "Product's Intended Use",
                "prompt": (
                    "Which statement best describes the intended commercial and practical uses of Sanatech Seed's "
                    "Sicilian Rouge High GABA Tomato (`#87-17`) in Japan?"
                ),
                "options": [
                    "A. Exclusively as an ornamental houseplant distributed to botanical gardens and research institutions.",
                    "B. Primarily as a functional food crop—distributed via free and commercial seedlings for home kitchen-gardens and sold online as fresh fruit—with off-specification processing fruit notified for animal feed use.",
                    "C. Exclusively as an industrial raw material for pharmaceutical extraction of purified GABA capsules.",
                    "D. Strictly for export to North American grocery chains with no domestic consumption planned.",
                ],
                "correct": 1,
                "hint": "Think about who received the seedlings and fruit in 2021, and what happened to off-specification fruit.",
                "explanation": (
                    "Following its December 11, 2020 notifications, `#87-17` was distributed as roughly 20,000 free seedlings "
                    "to 5,000 home gardeners (May 2021), followed by direct-to-consumer online fruit sales (September 2021) and "
                    "commercial seedling sales (October 2021)—plus a feed-use notification for off-specification processing fruit."
                ),
            },
            {
                "id": "1.3",
                "type": "mcq",
                "title": "Domestic Regulatory Category (Japan)",
                "prompt": (
                    "Because `#87-17` is an SDN-1 genome-edited tomato containing no exogenous (foreign) DNA, how is it "
                    "classified under Japan's domestic regulatory framework?"
                ),
                "options": [
                    "A. Strictly regulated as a Living Modified Organism (LMO) requiring full pre-market safety approval under the Cartagena Law.",
                    "B. Completely unregulated, requiring zero contact, consultation, or notification with any government ministry.",
                    "C. Exempt from the Cartagena Law (not an LMO), but subject to pre-release consultation and notification with MHLW (food safety) and MAFF (biodiversity impacts and feed use).",
                    "D. Automatically certified as organic produce under Japan's MAFF organic standards.",
                ],
                "correct": 2,
                "hint": "Japan changed its rules in 2019 for genome-edited organisms without foreign DNA. Did that remove all government contact?",
                "explanation": (
                    "In 2019, Japan exempted genome-edited organisms lacking exogenous nucleic acid from its Cartagena Law. "
                    "Sanatech completed pre-release consultations and notifications with MHLW and MAFF on December 11, 2020. "
                    "(Note: MAFF's review on excluding genome-edited crops from Japan's organic standards remained pending as of 2025.)"
                ),
            },
            {
                "id": "1.4",
                "type": "mcq",
                "title": "Global Regulatory Category & International Status",
                "prompt": (
                    "Which statement accurately reflects how `#87-17` has been categorized and commercialized outside of Japan "
                    "as of December 2026?"
                ),
                "options": [
                    'A. Cleared as non-regulated / non-GMO / not a "novel food" in four foreign jurisdictions (USA, Philippines, Singapore, and Canada), though no confirmed commercial sales have been reported outside Japan.',
                    "B. Classified as a strictly banned GMO in the USA and Canada, while sold widely in supermarkets across Singapore and the Philippines.",
                    "C. Granted global pre-market exemption by a single international treaty, allowing automatic retail sales in all countries.",
                    "D. Approved for commercial fruit sales in the United States under USDA-APHIS (20-140-01) and actively sold in U.S. grocery stores since 2021.",
                ],
                "correct": 0,
                "hint": "Separate regulatory clearance from actual sales: being cleared in a country does not mean the product is sold there.",
                "explanation": (
                    "As of December 2026, `#87-17` cleared reviews in the USA (USDA-APHIS AIR `20-140-01`), the Philippines "
                    "(`BPI-PBI-CNC No. 24-001`), Singapore (SFA, Oct 30, 2025), and Canada (Health Canada non-novel food "
                    "determination, May 14, 2026)—yet commercial sales remain restricted to Japan with no confirmed foreign "
                    "fruit or seed sales."
                ),
            },
            {
                "id": "1.terms",
                "type": "info",
                "title": "Key Terms",
                "body": (
                    "#### Cartagena Law (Japan)\n"
                    "Japan's domestic biodiversity framework—enacted to implement the international Cartagena Protocol on "
                    "Biosafety—that regulates the environmental release and use of Living Modified Organisms (LMOs) containing "
                    "foreign genetic material. In 2019, Japan exempted genome-edited organisms lacking exogenous (foreign) nucleic "
                    "acid from Cartagena Law regulation, shifting products like the Sicilian Rouge High GABA tomato (`#87-17`) to a "
                    "pre-release consultation and notification pathway with MHLW and MAFF.\n\n"
                    "#### Non-Regulated / Non-GMO / Not a \"Novel Food\"\n"
                    "These are jurisdiction-specific determinations indicating that a genome-edited crop does not trigger mandatory "
                    "pre-market GMO or novel-food approval—typically because the final product contains no stably integrated "
                    "foreign DNA and is comparable to conventionally bred varieties. For `#87-17`, this exact status was confirmed "
                    "under different legal terms across four foreign jurisdictions:\n"
                    "- **Non-regulated status** (USA — USDA-APHIS `20-140-01`)\n"
                    "- **Non-GMO** (Philippines — `BPI-PBI-CNC No. 24-001`)\n"
                    "- **Outside GMO pre-market approval** (Singapore — SFA)\n"
                    "- **Not a \"novel food\"** (Canada — Health Canada)"
                ),
            },
            {
                "id": "1.5",
                "type": "yesno",
                "title": "Japan's Pre-Release Consultation",
                "context": (
                    "Even though Japan's 2019 policy exempted genome-edited organisms lacking foreign DNA from the Cartagena Law "
                    "(meaning they are not regulated as LMOs), the government still implemented a pre-release consultation and "
                    "notification system. These are the official roles of the two ministries:\n\n"
                    "**1. Ministry of Health, Labour and Welfare (MHLW) — Food Safety & Hygiene**\n\n"
                    "Under Japan's Food Sanitation Act (Act No. 233 of 1947) and its *Food Hygiene Handling Procedures for Food and "
                    "Additives Derived from Genome Editing Technology*, MHLW is responsible for risk management and ensuring the "
                    "safety of food and food additives entering the market. Specifically, MHLW:\n"
                    "- Conducts pre-market consultations and receives notifications for genome-edited foods and food additives.\n"
                    "- Publishes an official public list of notified genome-edited foods and additives (including developer details "
                    "and summary information).\n"
                    "- Sets food safety policies, monitors domestic and imported foods for compliance with the Food Sanitation Act, "
                    "and provides consumers and businesses with safety information based on scientific findings.\n\n"
                    "*(Official MHLW English documents are hosted at [mhlw.go.jp](https://www.mhlw.go.jp/).)*\n\n"
                    "**2. Ministry of Agriculture, Forestry and Fisheries (MAFF) — Feed Safety & Biodiversity**\n\n"
                    "Under Japan's Cartagena Act (implementing the Cartagena Protocol on Biosafety) and its "
                    "[Feed Safety Guidelines for Genome Edited Feeds and Feed Additives]"
                    "(https://www.maff.go.jp/e/policies/ap_health/petfood/attach/pdf/index-22.pdf) (last amended April 20, 2021), "
                    "MAFF oversees environmental/biodiversity impacts and animal feed safety. Specifically, MAFF:\n"
                    "- Conducts prior consultation (e.g., via its Animal Products Safety Division for feed) to determine whether a "
                    "genome-edited product requires full safety assessment or only notification.\n"
                    "- Reviews developer confirmation that no foreign genes or their fragments remain, that intended DNA changes were "
                    "verified (e.g., by sequencing), and that changes do not adversely affect livestock health, human health via "
                    "livestock products, or increase known toxic substances.\n"
                    "- Publishes notification records on its website, including:\n"
                    "    - Names of the notifier and developer, and date of notification\n"
                    "    - Names of the item/breed and summary of intended use\n"
                    "    - Summary of the genome-editing technology and genetic modification used\n"
                    "    - Confirmation of no adverse health effects and a summary of changes in major nutritional components\n"
                    "- Administers the Cartagena Act alongside other ministries to protect biological diversity from potential "
                    "impacts of Living Modified Organisms (LMOs)."
                ),
                "prompt": "Do you agree with the pre-consultation?",
                "options": ["Yes", "No"],
            },
            {
                "id": "1.6",
                "type": "text",
                "title": "Additional Information Before Release",
                "context": (
                    "These are some of the requirements for the pre-consultation and notification in Japan:\n\n"
                    "**MHLW (Food Safety — MHLW Genome-Edited Foods Page):**\n"
                    "- Uses standardized Prior Consultation Forms (Attachment 1-1 for food) and Notification & Publication Forms "
                    "(Attachment 3-1).\n"
                    "- Developers must disclose the item/breed name, intended use, genome-editing method, target gene, confirmation "
                    "that no foreign DNA remains, *in silico* off-target check results (for `#87-17`: `CRISPRdirect` and "
                    "`Cas-OFFinder`), and confirmation that major nutritional/toxicant changes pose no adverse health effects.\n\n"
                    "**MAFF (Feed Safety & Biodiversity):**\n"
                    "- Requires prior consultation for feed use (off-specification fruit) and biodiversity impacts under the "
                    "Cartagena Act framework.\n"
                    "- Developers confirm the absence of residual foreign genes/fragments, describe the genetic modification, "
                    "summarize compositional changes, and provide information for public listing."
                ),
                "prompt": "What additional information would you want to see before the product release?",
                "rubric": {
                    "plant_pest": {
                        "label": "whether the product is a **plant pest risk** under the Plant Protection Act (confirming no plant-pest sequences/foreign DNA remain)",
                        "keywords": ["plant pest", "plant protection act", "pest risk", "plant pest sequence"],
                    },
                    "food_hazard": {
                        "label": "whether the trait introduces **novel food-safety hazards** (e.g., toxicants or allergens)",
                        "keywords": ["food safety hazard", "novel hazard", "hazard", "allergen", "allergenicity", "toxicant", "toxin", "toxicity"],
                    },
                    "novel_food": {
                        "label": "whether the product meets the legal definition of a **\"novel food\"** (e.g., whether elevated GABA levels or unintended changes create new safety/nutritional concerns)",
                        "keywords": ["novel food", "gaba level", "elevated gaba", "unintended change", "unintended effect", "nutritional", "nutrient", "composition"],
                    },
                },
                "min_groups": 2,
                "hint": "Think about what other regulators (e.g., USDA-APHIS, Health Canada) checked before confirming that `#87-17` needed no further approval.",
                "summary_md": (
                    "- **Reference considerations:** (1) whether `#87-17` poses a plant pest risk under the Plant Protection Act "
                    "(confirming no plant-pest sequences/foreign DNA remain); (2) whether the trait introduces novel food-safety "
                    "hazards; (3) whether the product meets the legal definition of a \"novel food\" (including whether elevated GABA "
                    "levels or unintended changes create new safety/nutritional concerns) before confirming non-novel status."
                ),
                "record_response": True,
            },
        ],
    },
    {
        "name": "Global Regulatory Pathway & Analytical Traceability",
        "items": [
            {
                "id": "2.1",
                "type": "mcq",
                "title": "Regulatory Comparison & Traceability",
                "context": (
                    "#### 1. Exempt / Product-Based Jurisdictions\n"
                    "These jurisdictions evaluate the final plant product rather than the editing technique. When a genome-edited "
                    "crop contains no foreign (transgenic) DNA and resembles a change that could happen naturally or via conventional "
                    "breeding, it is typically exempt from full GMO approval—requiring either prior consultation/notification or no "
                    "pre-market approval at all.\n"
                    "- **Japan:** SDN-1 crops without foreign DNA are exempt from the Cartagena Law, requiring pre-release consultation "
                    "and public notification with MHLW and MAFF.\n"
                    "- **United States:** Regulated primarily by product/plant-pest risk rather than process; many transgene-free edits "
                    "face a lighter pathway than transgenic GMOs (note: following a December 2024 court ruling overturning the 2020 "
                    "SECURE Rule exemptions, USDA-APHIS reverted to pre-2020 regulatory-status reviews rather than automatic exemptions).\n"
                    "- **Philippines:** Uses a Plant Breeding Innovation (PBI) framework under DA–Bureau of Plant Industry (BPI) to issue "
                    "Certificates of Non-Coverage exempting qualifying non-transgenic edits.\n"
                    "- **Singapore:** The Singapore Food Agency (SFA) assesses gene-edited foods case-by-case through developer "
                    "consultation; products without foreign DNA are not treated as GM food requiring pre-market GMO approval "
                    "(SFA cleared `#87-17` on October 30, 2025).\n"
                    "- **Canada:** Health Canada's 2022 guidance treats gene-edited plants without foreign DNA as non-novel unless the "
                    "change raises a new safety concern, so they need no pre-market novel-food assessment (Health Canada determined "
                    "`#87-17` a non-novel food on May 14, 2026).\n"
                    "- **Australia:** The Office of the Gene Technology Regulator (OGTR) explicitly excludes SDN-1 edits (no "
                    "template/foreign DNA) from the GMO definition.\n"
                    "- **India:** Exempted SDN-1 and SDN-2 genome-edited plants lacking foreign DNA from GMO regulation in 2022.\n"
                    "- **Argentina & Brazil:** Both assess edits case-by-case first and exempt non-transgenic SDN-1/SDN-2 lines from "
                    "full GMO regulations.\n"
                    "- **England (UK):** Under the Precision Breeding Act 2023, precision-bred organisms (PBOs) are no longer regulated "
                    "as GMOs as of November 2025.\n\n"
                    "#### 2. Strict / Process-Based Jurisdictions\n"
                    "These jurisdictions focus on how the organism was made. Because modern biotechnology (like CRISPR-Cas9) was used, "
                    "SDN-1 crops are treated under full GMO regulations—requiring pre-market risk assessments, traceability, and "
                    "mandatory GMO labeling.\n"
                    "- **European Union (EU):** Historically governed by the 2018 Court of Justice ruling treating all genome-edited "
                    "plants as GMOs. Although the EU adopted new NGT rules in April 2026 creating a lighter \"NGT-1\" category for "
                    "conventional-like edits, that framework is not expected to apply until mid-2028, meaning full GMO rules still "
                    "govern during the transition.\n"
                    "- **New Zealand:** Regulates genome-edited organisms under its existing GMO framework via the Environmental "
                    "Protection Authority (EPA), treating techniques developed after July 1998 as GMOs.\n"
                    "- **South Africa:** Applies standard GMO regulations directly to genome-edited agricultural products.\n\n"
                    "#### Key Reference Links\n"
                    "- [Global Gene Editing Regulation Tracker & Index](https://crispr-gene-editing-regs-tracker.geneticliteracyproject.org)\n"
                    "- [2026 US & EU Gene-Edited Crops Guide (PerspireIP)](https://perspireip.com/blog/gene-edited-crops-regulation-us-eu/)\n"
                    "- [EU NGT Rules Adoption Update (Food Safety Magazine, April 2026)]"
                    "(https://food-safety.com/articles/11382-eu-introduces-regulations-for-crops-bred-through-new-genomic-techniques)\n"
                    "- [Global Differences in GMO & Gene-Editing Regulation (Plantae, March 2026)]"
                    "(https://plantae.org/global-differences-in-regulation-of-genetically-modified-crops-the-history-and-where-we-are-going/)\n"
                    "- [Global Regulatory Trends in Agriculture (PMC11375430)](https://pmc.ncbi.nlm.nih.gov/articles/PMC11375430/)"
                ),
                "prompt": (
                    "Strict, process-based jurisdictions (such as the EU, New Zealand, and South Africa) regulate SDN-1 genome-edited "
                    "crops under GMO rules that require border enforcement, traceability, and mandatory labeling. Why does the "
                    "Sicilian Rouge High GABA tomato (`#87-17`) create a major traceability and organic-coexistence dilemma for these "
                    "jurisdictions (Ishii & Ishii, 2022; Song et al., 2026)?"
                ),
                "options": [
                    "A. Absence of foreign DNA and lack of a process signature: Traditional GMO tests scan for foreign DNA tags. Because #87-17 carries only a single-base insertion in its own SlGAD3 gene and no foreign DNA, labs cannot easily prove how the edit was made—complicating border enforcement and keeping organic supply chains strictly \"non-genome-edited\" (as seen with MAFF's pending organic-standards review).",
                    "B. Zero-tolerance rules for conventional mutagenesis: Strict jurisdictions apply a 0.0% threshold to all induced mutations—including traditional radiation and chemical breeding—forcing organic certifiers to reject conventional varieties alongside genome-edited ones.",
                    "C. Over-reliance on a mandatory global reference database: Border agencies already share a single, mandatory international database with exact target sequences and flanking DNA for every commercialized SDN-1 crop, so routine screening flags unknown edits automatically.",
                ],
                "correct": 0,
                "hint": "What do standard GMO detection tests look for, and is that present in `#87-17`?",
                "explanation": (
                    "- **Why A is right:** Literature distinguishes between detecting a genotype (the DNA sequence change) and "
                    "verifying the process (how it occurred). Because `#87-17` has no foreign DNA, traditional PCR screens miss it, and "
                    "even sequencing cannot tell a CRISPR-Cas9 single-base insertion apart from a natural mutation—creating enforcement "
                    "and organic-coexistence gaps (Ishii & Ishii, 2022; Song et al., 2026).\n"
                    "- **Why B is wrong:** In the EU, GMO labeling uses a 0.9% adventitious-presence threshold, and conventional "
                    "mutagenesis (e.g., radiation/chemical breeding) is historically exempt from GMO rules rather than subject to a "
                    "0.0% ban.\n"
                    "- **Why C is wrong:** No mandatory, harmonized global database exists; detection researchers specifically flag "
                    "data gaps and non-harmonized disclosures across countries as a primary hurdle for border enforcement."
                ),
            },
        ],
    },
    {
        "name": "Biocontainment & Environmental Release",
        "items": [
            {
                "id": "3.1",
                "type": "text",
                "title": "Biocontainment Risk",
                "prompt": "Identify **at least one biocontainment/environmental-release risk** for `#87-17` seedlings.",
                "rubric": {
                    "biocontainment": {
                        "label": "a **biocontainment/environmental-release risk**, e.g., the lack of peer-reviewed field gene-flow trials or the ~20,000 free seedlings distributed to 5,000 home gardeners",
                        "keywords": ["gene flow", "field trial", "seedling", "home garden", "20,000", "5,000", "organic", "pollen", "outcrossing"],
                    },
                },
                "summary_md": (
                    "- **Biocontainment & Distribution:** No dedicated peer-reviewed field trials measuring pollen-mediated gene flow for `#87-17`; "
                    "~20,000 free seedlings given to 5,000 home gardeners (May 2021) alongside closed-loop contract farming; organic coexistence concerns remain [SDN1_case_studyA.docx]."
                ),
            },
        ],
    },
    {
        "name": "Developer Requests & Final Recommendations",
        "intro": (
            "As a reviewer finalizing the dossier for **Sanatech Life Science** (formerly Sanatech Seed Co., Ltd.), "
            "decide which requests to make before expanding commercial rollout (domestically or abroad)."
        ),
        "items": [
            {
                "id": "4.1",
                "type": "mcq",
                "title": "Strengthening Off-Target & Molecular Evidence",
                "prompt": (
                    "For the Sicilian Rouge High GABA tomato (`#87-17`), off-target risks were evaluated using computer-based "
                    "(*in silico*) prediction software (`CRISPRdirect` and `Cas-OFFinder`). If a regulatory reviewer wants stronger "
                    "laboratory evidence confirming there were no unintended edits or leftover editing DNA before approving wider "
                    "commercial rollout, which test should they request?"
                ),
                "options": [
                    "A. Taste & Texture Panel (Sensory Testing): Asking consumers to rate flavor, firmness, and color compared to conventional tomatoes to ensure the fruit still tastes normal.",
                    "B. Whole-Genome Sequencing (WGS): Reading the plant's entire DNA code from start to finish in the lab to directly check for any accidental cuts or mutations in other genes—and to verify that zero leftover CRISPR-Cas9 or foreign vector DNA remains.",
                    "C. Standard Germination Test: Planting seeds in wet paper towels to count how many sprout, confirming the seeds are healthy and viable for farmers and home gardeners.",
                    "D. Soil Microbiome Survey: Testing the bacteria and fungi living in the surrounding soil to measure how healthy the growing field is before planting.",
                ],
                "correct": 1,
                "hint": "Which option physically inspects the tomato plant's own DNA?",
                "explanation": (
                    "Computer tools (`CRISPRdirect` and `Cas-OFFinder`) are useful for predicting where CRISPR-Cas9 might accidentally "
                    "cut, but they do not physically inspect the plant's DNA. Whole-Genome Sequencing (WGS) reads the entire genome of "
                    "the finished tomato plant, providing direct laboratory proof that no unintended edits occurred in important genes "
                    "and that no residual CRISPR-Cas9 vector or foreign DNA was left behind."
                ),
            },
            {
                "id": "4.2",
                "type": "mcq",
                "title": "Labeling & Public Trust",
                "prompt": (
                    "Survey data in Japan show that 65.2% of the public supports mandatory labeling for genome-edited foods "
                    "(Shineha et al., 2024), and consumers are willing to pay more for a functional-information label (76 JPY) than a "
                    "plain \"genome-edited\" label (11 JPY) (Shigi & Seo, 2023). Given this—and the 2021 OK Seed Project petition "
                    "protesting unconsented seedling distribution—which policy should Sanatech Life Science adopt to build public trust?"
                ),
                "options": [
                    "A. Remove all genetic-editing references from packaging: Use standard tomato branding so consumers aren't confused by technical terms, and quietly expand seedling donations to elementary schools.",
                    "B. Use minimal technical labels only: State only \"genome-edited\" in small print on the package to meet basic transparency expectations, while continuing unannounced seedling distribution to public venues.",
                    "C. Adopt functional-benefit + safety labeling and explicit-consent distribution: Clearly explain both the product's safety and its nutritional benefit (elevated GABA) on the label, and require explicit informed consent before distributing seedlings to sensitive venues like elementary schools or care centers.",
                    "D. Sell strictly to commercial processors: Avoid consumer labeling altogether by banning home-garden seedling sales and prohibiting retail fruit sales.",
                ],
                "correct": 2,
                "hint": "Which option responds to both the labeling survey data and the consent concerns raised by the OK Seed Project petition?",
                "explanation": (
                    "Public acceptance research shows that minimal technical labels generate far less consumer value (11 JPY WTP) than "
                    "transparent labels explaining the functional benefit (76 JPY WTP; Shigi & Seo, 2023). Pairing clear "
                    "functional-benefit + safety labeling (addressing the 65.2% supporting mandatory labeling; Shineha et al., 2024) "
                    "with explicit informed-consent policies for schools and care centers directly addresses public-trust concerns "
                    "raised by the 2021 OK Seed Project petition."
                ),
            },
            {
                "id": "4.3",
                "type": "mcq",
                "title": "Post-Release Environmental Monitoring",
                "prompt": (
                    "There are currently no peer-reviewed field trials specifically measuring pollen-mediated gene flow or outcrossing "
                    "for `#87-17`, and Sanatech previously distributed roughly 20,000 free seedlings to 5,000 home gardeners outside of "
                    "closed-loop contract farms. Which post-release environmental step should Sanatech Life Science implement before "
                    "expanding commercial rollout?"
                ),
                "options": [
                    "A. No monitoring needed at all: Assume that because tomatoes are mostly self-pollinating, no pollen can ever travel between plants and no follow-up documentation is necessary.",
                    "B. Recall all previously distributed home-garden plants: Require all 5,000 gardeners to uproot their tomato plants and ban future home-garden seedling sales permanently.",
                    "C. Implement targeted post-market monitoring and coexistence guidance: Track persistence and volunteer plants in the field, document pollen/gene-flow behavior, and provide clear management guidance to support coexistence with neighboring conventional and organic tomato growers.",
                    "D. Switch strictly to hydroponic indoor warehouses: Prohibit outdoor growing worldwide so that soil, insects, and wind can never interact with the crop.",
                ],
                "correct": 2,
                "hint": "Look for the option that closes the evidence gap without imposing an impractical ban.",
                "explanation": (
                    "While cultivated tomatoes are predominantly self-pollinating, the lack of dedicated peer-reviewed field trials "
                    "measuring gene flow for `#87-17`—combined with widespread home-garden distribution—leaves an evidence gap. "
                    "Implementing basic post-market monitoring and coexistence guidance (covering persistence, volunteer control, and "
                    "buffer/management practices near conventional and organic farms) directly closes this gap without imposing "
                    "impractical bans."
                ),
            },
        ],
    },
]

# Flat list of (step_index, item) in workshop order
ITEMS = [(s, item) for s, step in enumerate(STEPS) for item in step["items"]]
RECORDED_ITEMS = [(s, item) for s, item in ITEMS if item["type"] != "info"]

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


def missing_groups(item, answer_text):
    """Return the rubric groups the answer does not cover (empty list = pass)."""
    text_norm = normalize(answer_text)
    missing = [
        group for group in item["rubric"].values()
        if not any(contains_keyword(text_norm, kw) for kw in group["keywords"])
    ]
    covered = len(item["rubric"]) - len(missing)
    needed = item.get("min_groups", len(item["rubric"]))
    return [] if covered >= needed else missing

# ---------------------------------------------------------------------------
# Helper: Report text
# ---------------------------------------------------------------------------
def report_entry(item, status, answer=None, reason=None):
    """Markdown block recorded in the report for one question."""
    lines = [f"**{item['id']} {item['title']}** · *{status}*"]
    if item["type"] == "mcq":
        lines.append(f"- **Selected:** {answer}")
        if status != "Independent Pass":
            lines.append(f"- **Correct answer:** {item['options'][item['correct']]}")
        lines.append(explanation_md(item, indent="- "))
    elif item["type"] == "yesno":
        lines.append(f"- **{item['prompt']}** {answer}")
        if reason:
            lines.append(f"- **Reason:** {reason}")
    else:  # text
        if item.get("record_response") and answer:
            lines.append(f"- **Your response:** {answer.strip()}")
        lines.append(item["summary_md"])
    return "\n".join(lines)


def explanation_md(item, indent=""):
    """Explanation as Markdown: inline text, or a bullet list when it is written as one."""
    expl = item["explanation"]
    if expl.startswith("- "):
        if not indent:  # top level: blank line so Markdown renders the list
            return f"**Explanation:**\n\n{expl}"
        # nested under a report bullet
        return f"{indent}**Explanation:**\n" + "\n".join(f"    {line}" for line in expl.split("\n"))
    return f"{indent}**Explanation:** {expl}"


def step_status(step_index):
    statuses = [
        st.session_state.records[item["id"]]["status"]
        for item in STEPS[step_index]["items"]
        if item["type"] != "info" and item["id"] in st.session_state.records
    ]
    total = sum(1 for item in STEPS[step_index]["items"] if item["type"] != "info")
    if not statuses:
        return "Pending"
    if len(statuses) < total:
        return "In Progress"
    return "Guided Completion" if "Guided Completion" in statuses else "Independent Pass"


def md_to_plain(text):
    text = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"\1 (\2)", text)  # [label](url) -> label (url)
    return text.replace("**", "").replace("`", "").replace("*", "")

# ---------------------------------------------------------------------------
# Helper: Generate Downloadable Word Document (.docx) in Memory
# ---------------------------------------------------------------------------
def build_docx(case_study):
    doc = Document()
    doc.add_heading("Genome-Edited Crop Product Evaluation Report", level=0)
    doc.add_paragraph(f"Case Study: {case_study}")
    doc.add_paragraph("Developer: Sanatech Life Science Co., Ltd. (formerly Sanatech Seed Co., Ltd.)")

    for s, step in enumerate(STEPS):
        doc.add_heading(f"{s + 1}. {step['name']} ({step_status(s)})", level=1)
        entries = [
            st.session_state.records[item["id"]]["md"]
            for item in step["items"]
            if item["id"] in st.session_state.records
        ]
        if not entries:
            doc.add_paragraph("Pending completion")
        for entry in entries:
            first, *rest = entry.split("\n")
            doc.add_heading(md_to_plain(first), level=2)
            for line in rest:
                stripped = line.strip()
                if stripped.startswith("- "):
                    doc.add_paragraph(md_to_plain(stripped[2:]), style="List Bullet")
                elif stripped:
                    doc.add_paragraph(md_to_plain(stripped))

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
    st.session_state.idx = 0              # position in ITEMS
    st.session_state.retries_used = 0
    st.session_state.feedback = None      # hint shown after a wrong attempt
    st.session_state.result = None        # confirmation card shown after a question is recorded
    st.session_state.records = {}         # item id -> {"status", "md"}

if "idx" not in st.session_state:
    reset_workshop()

# Show the "added to report" toast once, after the rerun that recorded the answer
if st.session_state.get("toast"):
    st.toast(st.session_state.toast, icon="📄")
    st.session_state.toast = None


def finish_item(item, status, answer=None, reason=None):
    st.session_state.records[item["id"]] = {
        "status": status,
        "md": report_entry(item, status, answer, reason),
    }
    st.session_state.retries_used = 0
    st.session_state.feedback = None
    st.session_state.result = {"item_id": item["id"], "status": status}
    st.session_state.toast = f"{item['id']} {item['title']} added to report"


def next_label():
    """Text for the Continue button: names the next question / step."""
    nxt = st.session_state.idx + 1
    if nxt >= len(ITEMS):
        return "Finish workshop"
    s_now, _ = ITEMS[st.session_state.idx]
    s_next, item_next = ITEMS[nxt]
    if s_next != s_now:
        return f"Continue to Step {s_next + 1}: {STEPS[s_next]['name']}"
    if item_next["type"] == "info":
        return f"Continue to {item_next['title']}"
    return f"Continue to {item_next['id']} {item_next['title']}"


def advance():
    st.session_state.idx += 1
    st.session_state.result = None
    st.session_state.feedback = None
    st.session_state.retries_used = 0


completed = st.session_state.idx >= len(ITEMS)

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

done_count = len(st.session_state.records)
progress_val = done_count / len(RECORDED_ITEMS)
if completed:
    label_txt = "Workshop Complete — Ready to Download Report"
else:
    s_cur, item_cur = ITEMS[st.session_state.idx]
    label_txt = f"Step {s_cur + 1} of {len(STEPS)} — {STEPS[s_cur]['name']}"
    if item_cur["type"] in ("mcq", "text"):
        label_txt += f" | Retries used: {st.session_state.retries_used}/{MAX_RETRIES}"
st.progress(progress_val, text=label_txt)

# ---------------------------------------------------------------------------
# Two-Panel Layout
# ---------------------------------------------------------------------------
left_col, right_col = st.columns([1.15, 1], gap="large")

with left_col:
    st.subheader("💬 Guided Q&A Facilitator")

    if completed:
        st.success(f"All {len(STEPS)} steps completed! Review your finalized report on the right and click **Download Report (.docx)**.")
    else:
        s, item = ITEMS[st.session_state.idx]
        step = STEPS[s]
        st.markdown(f"### Step {s + 1}: {step['name']}")
        if step.get("intro"):
            st.markdown(step["intro"])

        # --- Confirmation card after a question has been recorded ---
        if st.session_state.result:
            res = st.session_state.result
            if res["status"] == "Independent Pass":
                st.success(
                    f"**{item['id']} {item['title']} complete.** Your response has been added to the evaluation report "
                    f"as *Independent Pass*.",
                    icon="✅",
                )
            elif res["status"] == "Guided Completion":
                st.info(
                    f"**{item['id']} {item['title']} recorded.** Your response has been added to the evaluation report "
                    f"as *Guided Completion*.",
                    icon="📝",
                )
                if item["type"] == "mcq":
                    st.markdown(f"**Correct answer:** {item['options'][item['correct']]}")
            else:
                st.success(
                    f"**{item['id']} {item['title']} recorded.** Your response has been added to the evaluation report.",
                    icon="✅",
                )
            if item["type"] == "mcq":
                st.markdown(explanation_md(item))
            if st.button(next_label(), type="primary", use_container_width=True):
                advance()
                st.rerun()

        # --- Reading card ---
        elif item["type"] == "info":
            st.markdown(f"#### {item['title']}")
            with st.container(border=True):
                st.markdown(item["body"])
            if st.button(next_label(), type="primary", use_container_width=True):
                advance()
                st.rerun()

        # --- Question form ---
        else:
            st.markdown(f"#### {item['id']} {item['title']}")
            if item.get("context"):
                with st.container(border=True):
                    st.markdown(item["context"])
            st.markdown(item["prompt"])

            if st.session_state.feedback:
                st.warning(st.session_state.feedback, icon="💡")

            with st.form(key=f"form_{item['id']}"):
                choice = justification = reason = None
                if item["type"] == "mcq":
                    choice = st.radio("Select one option:", item["options"], index=None)
                elif item["type"] == "yesno":
                    choice = st.radio("Your answer:", item["options"], index=None, horizontal=True)
                    reason = st.text_area("Briefly explain your reasoning (optional):", height=100)
                else:
                    justification = st.text_area(
                        "Your justification / evidence (from the case study):",
                        height=140,
                        placeholder="Write your evidence-based justification here...",
                    )
                submitted = st.form_submit_button("Submit", type="primary")

            if submitted:
                if item["type"] in ("mcq", "yesno") and choice is None:
                    st.error("Please select an option before submitting.")
                    st.stop()

                if item["type"] == "yesno":
                    finish_item(item, "Recorded", choice, (reason or "").strip())
                    st.rerun()

                if item["type"] == "mcq":
                    correct = item["options"].index(choice) == item["correct"]
                    missing_txt = ""
                else:
                    missing = missing_groups(item, justification or "")
                    correct = not missing
                    missing_txt = "\n".join(f"- {g['label']}" for g in missing)

                if correct:
                    finish_item(item, "Independent Pass", choice or justification)
                elif st.session_state.retries_used >= MAX_RETRIES:
                    finish_item(item, "Guided Completion", choice or justification)
                else:
                    st.session_state.retries_used += 1
                    if item["type"] == "mcq":
                        head = "**That's not the best answer yet.**"
                        body = f"**Hint:** {item['hint']}"
                    else:
                        head = "**Good start, but your answer is missing some required evidence.**"
                        need = item.get("min_groups")
                        intro = (f"Cover at least {need} of these points:" if need else "Your answer still needs:")
                        body = f"{intro}\n{missing_txt}"
                        if item.get("hint"):
                            body += f"\n\n**Hint:** {item['hint']}"
                    st.session_state.feedback = (
                        f"{head} (Retry {st.session_state.retries_used}/{MAX_RETRIES})\n\n{body}"
                    )
                st.rerun()

with right_col:
    st.subheader("📄 Live Product Evaluation Report")
    for s, step in enumerate(STEPS):
        st.markdown(f"**{s + 1}. {step['name']}** — *`{step_status(s)}`*")
        entries = [
            st.session_state.records[item["id"]]["md"]
            for item in step["items"]
            if item["id"] in st.session_state.records
        ]
        st.markdown("\n\n".join(entries) if entries else "*Pending completion*")
        st.divider()

    docx_buffer = build_docx(selected_case)
    st.download_button(
        label="Download Report (.docx)",
        data=docx_buffer,
        file_name="High_GABA_Tomato_Evaluation_Report.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        disabled=not completed,
        type="primary",
        use_container_width=True,
    )
