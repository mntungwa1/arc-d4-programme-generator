"""ARC D4 Delivery Platform — controlled portfolio-to-product workflow."""
from __future__ import annotations

import base64
import hashlib
import inspect
import re
import shutil
import subprocess
import tempfile
import zipfile
from datetime import datetime, timezone
from io import BytesIO
from pathlib import Path
from secrets import compare_digest, token_urlsafe
from threading import Lock
from time import monotonic, time
from types import ModuleType

import pandas as pd
import streamlit as st
from docx import Document
from docxtpl import DocxTemplate
import t10_transversal_funding_proposal_populate as t10_population
import t5_summary_brief_populate as t5_population
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from supabase import create_client
from supabase.client import ClientOptions

presentation_view = st.query_params.get("view") == "presentation"
st.set_page_config(
    page_title="ARC D4 Delivery Platform",
    page_icon="◆",
    layout="wide",
    initial_sidebar_state="collapsed" if presentation_view else "expanded",
)

SUPABASE_URL = "https://wrejrxzgyuxsfbxutezg.supabase.co"
SUPABASE_KEY = "sb_publishable_UfYoG2ZgKP0nLA5KGwEG6w_2rCP9_R8"
APP_URL = "https://arc-d4-programme-generator-c7qdwgesqvnwjafgvpxgat.streamlit.app/"
PARTNER_EMAIL = "drcliff@academyrc.co.za"
ADMIN_EMAILS = {"dingaan@academyrc.co.za", PARTNER_EMAIL}

# D1 Inception Report scope: the programme covers all 16 SADC Member States.
# These are capital-city reference points for regional GIS viewing. They are
# deliberately not presented as the location of a particular innovation.
SADC_SCOPE_LOCATIONS = [
    {"Member State": "Angola", "Reference location": "Luanda", "Latitude": -8.839, "Longitude": 13.289},
    {"Member State": "Botswana", "Reference location": "Gaborone", "Latitude": -24.628, "Longitude": 25.923},
    {"Member State": "Comoros", "Reference location": "Moroni", "Latitude": -11.717, "Longitude": 43.247},
    {"Member State": "Democratic Republic of the Congo", "Reference location": "Kinshasa", "Latitude": -4.325, "Longitude": 15.322},
    {"Member State": "Eswatini", "Reference location": "Mbabane", "Latitude": -26.305, "Longitude": 31.136},
    {"Member State": "Lesotho", "Reference location": "Maseru", "Latitude": -29.316, "Longitude": 27.483},
    {"Member State": "Madagascar", "Reference location": "Antananarivo", "Latitude": -18.879, "Longitude": 47.508},
    {"Member State": "Malawi", "Reference location": "Lilongwe", "Latitude": -13.962, "Longitude": 33.775},
    {"Member State": "Mauritius", "Reference location": "Port Louis", "Latitude": -20.161, "Longitude": 57.498},
    {"Member State": "Mozambique", "Reference location": "Maputo", "Latitude": -25.969, "Longitude": 32.573},
    {"Member State": "Namibia", "Reference location": "Windhoek", "Latitude": -22.561, "Longitude": 17.066},
    {"Member State": "Seychelles", "Reference location": "Victoria", "Latitude": -4.619, "Longitude": 55.451},
    {"Member State": "South Africa", "Reference location": "Pretoria", "Latitude": -25.747, "Longitude": 28.229},
    {"Member State": "Tanzania", "Reference location": "Dodoma", "Latitude": -6.163, "Longitude": 35.751},
    {"Member State": "Zambia", "Reference location": "Lusaka", "Latitude": -15.388, "Longitude": 28.322},
    {"Member State": "Zimbabwe", "Reference location": "Harare", "Latitude": -17.825, "Longitude": 31.033},
]

# D2/D3 research provenance. The virtual consultancy did not create physical
# field-research sites. These labels show the location to which the evidence,
# consultation or documentary coverage relates; absence is never evidence that
# no innovation exists in that Member State.
D2_D3_RESEARCH_COVERAGE = {
    "Angola": "Interview coverage",
    "Mauritius": "Interview coverage",
}
DEFAULT_RESEARCH_COVERAGE = "Literature / structured evidence review"
BOOK = Path(__file__).parent / "ARC_D4_Automation_Matrix.b64"
SADC_PROPOSAL_TEMPLATE = Path(__file__).parent / "SADC_Proposal_Template.b64"
SADC_PROPOSAL_TEMPLATE_PARTS = [
    Path(__file__).parent / f"SADC_Proposal_Template.part{number:02d}"
    for number in range(1, 5)
]
# Final SADC template pack supplied with the revised programme and population code.
# It is split only for reliable source-control transfer; it is reassembled in memory.
SADC_TEMPLATE_PACK_PARTS = [
    Path(__file__).parent / f"SADC_Template_Pack.part{number:02d}"
    for number in range(1, 22)
]
# Controlled source approved for P1a submission. This is never rewritten by automation.
FINAL_P1A_SUBMISSION_DOCUMENT = Path(__file__).parent / "Final_SADC_DRM_Innovation_Programme_Reviewed.docx"
# Faithful PDF rendering of the approved P1a source, split only for reliable deployment.
# The original approved Word source remains untouched.
P1A_SUBMISSION_PREVIEW_PARTS = [
    Path(__file__).parent / f"P1a_Final_Preview.part{number:02d}.txt"
    for number in range(1, 17)
]
# Final P1b Summary Brief supplied for the programme-wide product.
P1B_SUMMARY_BRIEF_PARTS = [
    Path(__file__).parent / f"P1b_Summary_Brief.part{number:02d}"
    for number in range(1, 13)
]
T5_SUMMARY_BRIEF_FINAL_PARTS = [
    Path(__file__).parent / f"T5_Summary_Brief_Final.part{number:02d}"
    for number in range(1, 7)
]
T10_TRANSVERSAL_FUNDING_TEMPLATE = Path(__file__).parent / "T10_Transversal_Funding_Proposal.docx"
T10_TRANSVERSAL_FUNDING_TEMPLATE_PARTS = [
    Path(__file__).parent / f"T10_Transversal_Funding_Proposal.part{number:02d}"
    for number in range(1, 7)
]
SUBMISSION_PRODUCT_TEMPLATES = {
    "P1a": ("Regional Programme Document", "T1_Regional_Programme_Document.docx"),
    "P1b": ("Programme Summary Brief", "T5_Summary_Brief.docx"),
    "P2": ("Project Concept Note", "T2_Project_Concept_Note.docx"),
    "P3": ("Implementation Plan", "T3_Implementation_Plan.docx"),
    "P4": ("T5 Policy Summary Brief", "T5_Summary_Brief.docx"),
    "P5": ("Member State Adoption Plan", "T6_Member_State_Adoption_Plan.docx"),
    "P6": ("Public Warning and Communication Plan", "T7_Public_Warning_Communication_Plan.docx"),
    "P7": ("Terms of Reference", "T8_Terms_of_Reference.docx"),
    "P8": ("Completeness Annex", "T9_Completeness_Annex.docx"),
    "P9": ("Transversal Funding Proposal", "T10_Transversal_Funding_Proposal.docx"),
}
SUBMISSION_PRODUCT_TEMPLATE_ARCHIVE = Path(__file__).parent / "Submission_Product_Templates.zip.b64"
TEMPLATE_POPULATION_KIT = Path(__file__).parent / "SADC_Template_Population_Kit.zip.b64"
REGIONAL_PRODUCTS = {"P1a", "P1b", "P6"}
SADC_HEADER_IMAGE = Path(__file__).parent / "SADC_Head_New.png"
SADC_FOOTER_IMAGE = Path(__file__).parent / "SADC_Foot_New.png"
SADC_HEADER_ASPECT = 290 / 2048
SADC_FOOTER_ASPECT = 185 / 2048
SADC_BLUE = "003E78"
COMPLETION_BLUE = "0070C0"

# D2 Innovation Landscape Assessment v3.1 readiness conditions.  These make
# product readiness traceable to the landscape evidence rather than to a
# generic completion status alone.
D2_PRODUCT_READINESS = {
    "P1": {
        "evidence": "An evidence-assured portfolio must carry evidence grade, operational maturity, pillar and country coverage, plus a defensible concentration position.",
        "ready_when": "All outstanding index determinations are resolved and the portfolio can show that its selected innovations are evidence-supported, balanced across the five pillars and not concentrated in a single maturity or country profile.",
        "d3_final_gate": "D3 final line: the evidence-assured Annex H score, tier and evidence-confidence record must be linked to the Gap Register. The programme document can proceed only when the selected portfolio demonstrably closes the priority gaps and every unresolved critical feasibility condition has moved to the institutionalisation track or has a named resolution route.",
    },
    "P2": {
        "evidence": "Each innovation needs triangulated evidence, operational maturity, an accountable institution, delivery partners, lifecycle costs, safeguards and a sustainability route.",
        "ready_when": "The recurrent-cost custodian is named and the profile can demonstrate operational feasibility, SHOC or delivery interoperability, inclusion safeguards and an investment-ready costed pathway.",
        "d3_final_gate": "D3 final line: complete the Investment-Ready Innovation Profile with its quantified problem, implementation milestones, cost-benefit basis, delivery and recurrent-cost arrangements, Sendai contribution and recorded inclusion-audit result. No unresolved critical feasibility condition may remain in the operating pathway.",
    },
    "P4": {
        "evidence": "The summary must distinguish documented evidence from emerging claims and show the maturity, opportunity and delivery implication of the selected portfolio.",
        "ready_when": "The portfolio economic summary is complete and every headline claim can be traced to a scored, evidence-graded innovation or a clearly identified outstanding work item.",
        "d3_final_gate": "D3 final line: include only figures supported by the evidence-assured matrix, gap register and results framework. State the intended Sendai contribution, the evidence-confidence position and the remaining work item wherever a quantified financing or outcome claim is not yet supported.",
    },
    "P5": {
        "evidence": "D2 treats national ownership as an operating condition: a policy step, budget line, institutional custodian, legal basis and Member State decision right must be explicit.",
        "ready_when": "The national provision and named custodian are confirmed through the Member State route, with the policy, legal and budget actions recorded against an agreed timeline.",
        "d3_final_gate": "D3 final line: record the governing instrument, named custodian, budget/staffing requirement and Member State adoption-or-decline decision. The plan must show reciprocal benefit, an implementation sequence and escalation where a gating instrument has not been adopted.",
    },
    "P6": {
        "evidence": "A usable warning and communication plan must show trusted local institutions, language and cultural suitability, accessibility, safeguarding, feedback and non-digital continuity.",
        "ready_when": "The media engagement has returned the language, channel, attribution and feedback arrangements, and the plan shows how the warning reaches excluded or offline groups.",
        "d3_final_gate": "D3 final line: attach the inclusion-audit result, the responsible operator or delivery arrangement, data/consent conditions where relevant, continuity arrangements and the indicator for household-level protective action. A channel without an accountable delivery path is not ready.",
    },
    "P7": {
        "evidence": "Implementation requires a valid mandate, legal authority, responsible institution, practical operating model, lifecycle funding and measurable accountability.",
        "ready_when": "The outstanding national provision is confirmed and the mandate, legal, delivery, recurrent-cost and measurement arrangements form one implementable Member State pathway.",
        "d3_final_gate": "D3 final line: before first disbursement, the operating description and institutional arrangement must identify what operates, dependencies, annual recurrent cost, custodian, budget line, staffing and governing agreements. The implementation plan must carry the risk register, results record and replication requirements.",
    },
}

# These are routing leads, not sources of evidence.  They help users find the
# institution or framework that can close a fact while keeping the formal
# evidence and approval test in the governed record.
SOLUTION_LEADS = {
    "F-01": {
        "where": "ARC's controlled Determination Workbook and evidence workspace; use the SADC DRM Strategy and Action Plan as the regional reference framework.",
        "url": "https://www.sadc.int/document/en-sadc-disaster-risk-management-strategy-and-action-plan",
    },
    "F-02": {
        "where": "The nominated Member State DRM, finance or sector focal point responsible for the recurrent-cost decision.",
        "url": "https://www.sadc.int/member-states",
    },
    "F-03": {
        "where": "The nominated Member State legal, DRM or implementing-institution focal point that can confirm the national operating provision.",
        "url": "https://www.sadc.int/member-states",
    },
    "F-04": {
        "where": "The relevant SADC National Media Coordinator and the participating regional media organisation.",
        "url": "https://www.sadc.int/media-coordinators",
    },
}

# Annex R.1 comparator bands, expressed as 2026 USD planning ranges.  They guide
# concept-level analysis only; a financing proposition must replace them with a
# nationally costed proposal.
COST_ARCHETYPES = {
    "Community arrangement": (150_000.0, 400_000.0, 40_000.0, 120_000.0, "Moderate"),
    "Community early warning": (200_000.0, 550_000.0, 70_000.0, 180_000.0, "Moderate"),
    "Anticipatory protocol": (100_000.0, 300_000.0, 50_000.0, 150_000.0, "Moderate"),
    "Forecasting capability": (400_000.0, 900_000.0, 120_000.0, 300_000.0, "Moderate"),
    "Whole-of-system early warning": (2_000_000.0, 6_000_000.0, 500_000.0, 1_200_000.0, "High"),
    "Dissemination and alerting": (250_000.0, 700_000.0, 90_000.0, 250_000.0, "Moderate"),
    "Cash and voucher platform": (400_000.0, 1_100_000.0, 0.0, 0.0, "High"),
    "Beneficiary registry": (2_000_000.0, 5_000_000.0, 0.0, 0.0, "High"),
    "Sovereign risk transfer": (0.0, 0.0, 1_500_000.0, 4_000_000.0, "High"),
    "Aerial systems": (700_000.0, 1_500_000.0, 200_000.0, 450_000.0, "High"),
    "Earth observation platform": (300_000.0, 1_400_000.0, 100_000.0, 400_000.0, "Low"),
    "Documentation or knowledge arrangement": (30_000.0, 700_000.0, 15_000.0, 200_000.0, "Low"),
    "Capability platform or arrangement": (150_000.0, 500_000.0, 70_000.0, 180_000.0, "Low"),
    "Risk information platform": (250_000.0, 2_000_000.0, 100_000.0, 600_000.0, "Moderate"),
}

# Existing portfolio records are prefilled from Annex R.1, Table 3.  The fields
# are keyed to the governed portfolio number, avoiding name-matching ambiguity.
COST_ESTIMATES = {
    1: ("Community arrangement", 150000, 400000, 40000, 90000, "C1, C2", "Moderate", "USD per year"),
    2: ("Dissemination and alerting", 600000, 1800000, 150000, 400000, "C5", "Moderate", "USD per year"),
    3: ("Anticipatory protocol", 120000, 300000, 60000, 150000, "C10", "Moderate", "USD per year"),
    4: ("Forecasting capability", 400000, 900000, 120000, 300000, "C4", "Moderate", "USD per year"),
    5: ("Whole-of-system early warning", 2000000, 6000000, 500000, 1200000, "C4", "High", "USD per year"),
    6: ("Community early warning", 200000, 550000, 70000, 180000, "C2, C3", "Moderate", "USD per year"),
    7: ("Anticipatory protocol", 100000, 250000, 50000, 120000, "C10", "Moderate", "USD per year"),
    8: ("Anticipatory protocol", 150000, 400000, 0, 0, "C10", "High", "USD 11 per person reached"),
    9: ("Dissemination and alerting", 250000, 700000, 90000, 250000, "C5, C6", "Moderate", "USD per year"),
    10: ("Cash and voucher platform", 400000, 1100000, 0, 0, "C7, C8", "High", "USD 0.17 per dollar transferred"),
    11: ("Community early warning", 250000, 600000, 80000, 200000, "C2, C3", "Moderate", "USD per year"),
    12: ("Sovereign risk transfer", 0, 0, 1500000, 4000000, "C11", "High", "USD premium per year"),
    13: ("Aerial systems", 700000, 1500000, 200000, 450000, "C12", "High", "USD per year"),
    14: ("Earth observation platform", 500000, 1400000, 180000, 400000, "C4", "Low", "USD per year"),
    15: ("Community arrangement", 60000, 180000, 30000, 80000, "C2", "Moderate", "USD per year"),
    16: ("Whole-of-system early warning", 1500000, 4000000, 400000, 900000, "C3, C4", "Moderate", "USD per year"),
    17: ("Beneficiary registry", 2000000, 5000000, 0, 0, "C8, C9", "High", "USD 0.65–2.00 per household per year"),
    18: ("Dissemination and alerting", 350000, 900000, 120000, 300000, "C5, C6", "Moderate", "USD per year"),
    19: ("Documentation or knowledge arrangement", 30000, 90000, 15000, 45000, "C2", "Moderate", "USD per year"),
    20: ("Documentation or knowledge arrangement", 250000, 700000, 80000, 200000, "C2", "Low", "USD per year"),
    21: ("Community arrangement", 120000, 350000, 25000, 70000, "C1", "Moderate", "USD per year"),
    22: ("Capability platform or arrangement", 200000, 500000, 80000, 180000, "C4", "Low", "USD per year"),
    23: ("Earth observation platform", 300000, 800000, 100000, 250000, "C4", "Low", "USD per year"),
    24: ("Cash and voucher platform", 300000, 900000, 0, 0, "C7, C8", "Moderate", "USD 0.17 per dollar transferred"),
    25: ("Dissemination and alerting", 80000, 250000, 40000, 120000, "C5", "Low", "USD per year"),
    26: ("Beneficiary registry", 400000, 1200000, 150000, 350000, "C8, C9", "Low", "USD per year"),
    27: ("Aerial systems", 900000, 2500000, 300000, 700000, "C12, C13", "Low", "USD per year"),
    28: ("Risk information platform", 400000, 1000000, 130000, 300000, "C4", "Low", "USD per year"),
    29: ("Risk information platform", 250000, 700000, 100000, 250000, "C4", "Low", "USD per year"),
    30: ("Capability platform or arrangement", 150000, 400000, 70000, 180000, "C2", "Low", "USD per year"),
    31: ("Capability platform or arrangement", 800000, 2500000, 400000, 900000, "C4", "Low", "USD per year, regional"),
    32: ("Risk information platform", 700000, 2000000, 250000, 600000, "C4", "Moderate", "USD per year, regional"),
    33: ("Risk information platform", 500000, 1400000, 150000, 400000, "C4", "Moderate", "USD per year"),
    34: ("Sovereign risk transfer", 0, 0, 0, 0, "C11", "Moderate", "Premium and fee dependent"),
}


def client():
    service = create_client(
        SUPABASE_URL,
        SUPABASE_KEY,
        options=ClientOptions(auto_refresh_token=False),
    )
    session = st.session_state.get("d4_auth_session")
    if session:
        restored_token = st.session_state.get("d4_presentation_browser_token")
        prepared_token = st.session_state.get("d4_prepared_browser_token")
        if active_presentation_access(restored_token or prepared_token, service):
            return service
        if restored_token:
            raise RuntimeError("Presentation access expired. Sign in again to prepare this browser.")
        result = service.auth.set_session(session.access_token, session.refresh_token)
        if result.session:
            st.session_state.d4_auth_session = result.session
    return service


def read_matrix(source) -> dict[str, pd.DataFrame]:
    workbook = pd.ExcelFile(source)
    tables = {}
    markers = {
        "Stage ID", "Step ID", "Rule ID", "Field ID", "#", "Template ID", "Check ID",
        "Set ID", "ID", "Product", "Symbol", "Template", "Fact",
    }
    for name in workbook.sheet_names:
        raw = pd.read_excel(workbook, sheet_name=name, header=None)
        header = next((i for i, row in raw.iterrows()
                       if {str(v).strip() for v in row.dropna()} & markers), 0)
        frame = pd.read_excel(workbook, sheet_name=name, header=header)
        tables[name] = frame.dropna(how="all").dropna(axis=1, how="all").replace(
            {r"(?i)non-blocking": "Non-Mandatory", r"(?i)blocking": "Mandatory"}, regex=True)
    return tables


@st.cache_data(show_spinner=False)
def default_matrix(cache_version="matrix-v4-final-sadc-template-pack"):
    # cache_version deliberately changes whenever the matrix parser changes.
    # Streamlit otherwise retains a previously mis-parsed workbook across deploys.
    return read_matrix(BytesIO(base64.b64decode(BOOK.read_text())))


def clean(value):
    return "" if pd.isna(value) else str(value).strip()


def yes(value):
    return value is not None and str(value).strip().lower() not in {"", "nan", "none", "pending", "gap", "—"}


def table(matrix, name):
    return matrix.get(name, pd.DataFrame()).copy()


def stage_actions(matrix, stage_id):
    steps = table(matrix, "02_Steps")
    return steps.loc[steps.get("Stage ID", pd.Series(dtype=str)).astype(str) == stage_id]


def selected_stage_panel(matrix, stage_id, profile):
    stages = table(matrix, "01_Stages")
    matches = stages.loc[stages["Stage ID"].astype(str) == stage_id]
    if matches.empty:
        return
    stage = matches.iloc[0]
    st.subheader("Selected")
    st.markdown(f"### {clean(stage['Stage ID'])} — {clean(stage['Stage name'])}")
    st.caption(f"{clean(stage['Lane'])} · {clean(stage['Automation level'])}")
    st.markdown("**Entry condition**")
    st.write(clean(stage["Entry condition"]))
    st.markdown("**Exit condition**")
    st.write(clean(stage["Exit condition"]))
    st.markdown("**Accountable**")
    st.write(clean(stage["Accountable"]))
    if profile:
        st.divider()
        st.markdown("**Innovation record**")
        st.write(profile.get("innovation_name", "Not selected"))
        st.caption(f"Status: {profile.get('stage_status', 'Working record')}")
    actions = stage_actions(matrix, stage_id)
    if not actions.empty:
        st.divider()
        st.markdown("**Actions at this stage**")
        for _, action in actions.iterrows():
            st.caption(f"{clean(action['Step ID'])} — {clean(action['Step description'])}")


def show_stage_callout(matrix, stage_id):
    """Keep the selected stage's completion rule visible beside the pathway."""
    stages = table(matrix, "01_Stages")
    if stages.empty or "Stage ID" not in stages.columns:
        return
    matches = stages.loc[stages["Stage ID"].astype(str) == str(stage_id)]
    if matches.empty:
        return
    stage = matches.iloc[0]
    with st.container(border=True):
        st.markdown(f"**Current stage: {clean(stage['Stage ID'])} — {clean(stage['Stage name'])}**")
        st.warning(f"To complete this stage: {clean(stage['Exit condition'])}")
        accountable = clean(stage.get("Accountable", ""))
        if accountable:
            st.caption(f"Accountable: {accountable}")


@st.cache_resource
def partner_sign_in_request():
    # An email link can open in a separate Streamlit session. Retain the PKCE
    # client server-side for the single approved partner account.
    return Lock(), {}


def show_partner_sign_in():
    st.write("Enter your approved work email. Open the link from your inbox in the browser you will use to present.")
    with st.form("partner_sign_in"):
        email = st.text_input("Work email")
        submit = st.form_submit_button("Email me a sign-in link", type="primary")
    if not submit:
        return
    if email.strip().lower() != PARTNER_EMAIL:
        st.error("This sign-in route is reserved for the approved partner account.")
        return

    lock, request = partner_sign_in_request()
    try:
        with lock:
            now = monotonic()
            if now - request.get("sent_at", float("-inf")) < 60:
                st.info("Check your inbox for the link already requested. You can request another after one minute.")
                return
            service = create_client(
                SUPABASE_URL,
                SUPABASE_KEY,
                options=ClientOptions(flow_type="pkce", auto_refresh_token=False),
            )
            service.auth.sign_in_with_otp({
                "email": PARTNER_EMAIL,
                "options": {"email_redirect_to": APP_URL, "should_create_user": True},
            })
            request.update(service=service, sent_at=now)
        st.success("Open the sign-in link sent to your work email. Use the newest link.")
    except Exception as exc:
        if getattr(exc, "code", None) == "over_email_send_rate_limit":
            st.warning(
                "The sign-in email limit has been reached. If your browser is already prepared, "
                "use the PowerPoint link there. If you need to sign in again, wait for the "
                "email limit to reset before requesting one new link."
            )
        elif getattr(exc, "status", None) == 429:
            st.warning("Too many sign-in requests. Wait before requesting a new link.")
        else:
            st.error("The sign-in email could not be sent. Try again later or contact the platform owner.")


def complete_partner_sign_in(code):
    st.query_params.pop("code", None)
    lock, request = partner_sign_in_request()
    try:
        with lock:
            if monotonic() - request.get("sent_at", float("-inf")) >= 3600:
                request.clear()
                return False
            result = request["service"].auth.exchange_code_for_session({"auth_code": code})
            request.clear()
        if result.session and result.user and (result.user.email or "").lower() == PARTNER_EMAIL:
            st.session_state.d4_auth_session = result.session
            return True
    except Exception:
        pass
    return False



@st.cache_resource
def presentation_browser_access():
    # A single approved presenter can prepare one browser at a time.
    return Lock(), {}


@st.cache_resource
def presentation_browser_component():
    return st.components.v2.component(
        "d4_presentation_browser",
        js="""
        export default function ({ data, setStateValue }) {
            const name = "__Host-d4-presenter";
            if (data.token) {
                document.cookie = name + "=" + data.token + "; Path=/; Max-Age=" +
                    data.seconds + "; Secure; SameSite=Lax";
            }
            const cookie = document.cookie.split("; ").find(value => value.startsWith(name + "="));
            setStateValue("token", cookie ? cookie.slice(name.length + 1) : "");
        }
        """,
    )


def active_presentation_access(token, service=None):
    if not isinstance(token, str) or not re.fullmatch(r"[A-Za-z0-9_-]{43}", token):
        return None
    lock, access = presentation_browser_access()
    with lock:
        if time() >= access.get("expires", 0):
            access.clear()
            return None
        if not compare_digest(access["digest"], hashlib.sha256(token.encode()).digest()):
            return None
        session = access["session"]
        if service is None:
            return session

        # The original tab and PowerPoint tabs share a rotating refresh token.
        # Refresh under the same lock and retain the newest session before another tab uses it.
        if (session.expires_at or 0) <= time() + 60:
            session = service.auth.refresh_session(session.refresh_token).session
            if session is None:
                raise RuntimeError("Could not renew presentation access. Sign in again.")
            access["session"] = session
        result = service.auth.set_session(session.access_token, session.refresh_token)
        if result.session:
            session = access["session"] = result.session
        st.session_state.d4_auth_session = session
        return session


def restore_presentation_browser():
    restored_token = st.session_state.get("d4_presentation_browser_token")
    token = restored_token
    session = active_presentation_access(token)
    if not session and "d4_auth_session" not in st.session_state:
        token = st.context.cookies.get("__Host-d4-presenter")
        session = active_presentation_access(token)
        if not session:
            result = presentation_browser_component()(
                data={}, default={"token": ""}, on_token_change=lambda: None, key="d4_read_browser",
            )
            token = result.token
            session = active_presentation_access(token)
    if session:
        st.session_state.d4_auth_session = session
        st.session_state.d4_presentation_browser_token = token
    elif restored_token:
        st.session_state.pop("d4_presentation_browser_token", None)
        st.session_state.pop("d4_auth_session", None)


def start_presentation_browser_setup():
    session = st.session_state.d4_auth_session
    seconds = 24 * 60 * 60
    token = token_urlsafe(32)
    lock, access = presentation_browser_access()
    with lock:
        access.update(
            digest=hashlib.sha256(token.encode()).digest(),
            expires=time() + seconds,
            session=session,
        )
    st.session_state.d4_set_browser_cookie = {"token": token, "seconds": seconds}
    st.session_state.d4_prepared_browser_token = token


def finish_presentation_browser_setup():
    settings = st.session_state.get("d4_set_browser_cookie")
    if not settings:
        return
    result = presentation_browser_component()(
        data=settings, default={"token": ""}, on_token_change=lambda: None, key="d4_write_browser",
    )
    if result.token == settings["token"]:
        st.session_state.pop("d4_set_browser_cookie", None)
        st.session_state.d4_browser_setup_confirmed = True
    else:
        st.info("Preparing this browser for PowerPoint. Wait for the confirmation below.")


def prepare_presentation_browser(email):
    if email != PARTNER_EMAIL:
        return
    if st.session_state.pop("d4_prepare_after_email", False):
        start_presentation_browser_setup()
    with st.sidebar.expander("PowerPoint access on this browser"):
        st.write("Use the same browser profile when opening the slide link.")
        if st.button("Prepare this browser", use_container_width=True):
            start_presentation_browser_setup()
        token = st.session_state.get("d4_prepared_browser_token") or st.session_state.get("d4_presentation_browser_token")
        if active_presentation_access(token) and not st.session_state.get("d4_set_browser_cookie"):
            st.success("This browser is ready. Access lasts up to 24 hours or until you sign out.")
    finish_presentation_browser_setup()
    prepared = st.session_state.get("d4_prepared_browser_token")
    if st.session_state.get("d4_browser_setup_confirmed") and active_presentation_access(prepared):
        st.success("This browser is ready for PowerPoint for up to 24 hours.")
        st.link_button("Test the PowerPoint link", f"{APP_URL}?view=presentation")


def revoke_presentation_browser():
    for field in ("d4_presentation_browser_token", "d4_prepared_browser_token"):
        token = st.session_state.pop(field, None)
        if token:
            lock, access = presentation_browser_access()
            with lock:
                digest = hashlib.sha256(token.encode()).digest()
                if access.get("digest") == digest:
                    access.clear()
    st.session_state.pop("d4_set_browser_cookie", None)
    st.session_state.pop("d4_browser_setup_confirmed", None)


def auth_sidebar():
    with st.sidebar:
        st.divider()
        st.subheader("Shared innovation register")
        if "d4_auth_session" in st.session_state:
            if st.button("Sign out", use_container_width=True):
                revoke_presentation_browser()
                del st.session_state.d4_auth_session
                st.rerun()
            return
        email = st.text_input("Email", key="auth_email")
        password = st.text_input("Password", type="password", key="auth_password")
        col1, col2 = st.columns(2)
        if col1.button("Sign in", use_container_width=True) and email and password:
            try:
                result = client().auth.sign_in_with_password({"email": email, "password": password})
                st.session_state.d4_auth_session = result.session
                st.rerun()
            except Exception as exc:
                st.error(f"Sign-in failed: {exc}")
        if col2.button("Create approved account", use_container_width=True) and email and password:
            try:
                approved = client().rpc("d4_is_email_authorised", {"candidate_email": email.strip().lower()}).execute().data
                if not approved:
                    st.error("This email has not yet been approved. Request access first.")
                else:
                    client().auth.sign_up({"email": email, "password": password, "options": {"email_redirect_to": APP_URL}})
                    st.success("Account created. Confirm the email, then sign in.")
            except Exception as exc:
                st.error(f"Account creation failed: {exc}")
        if st.button("Request access", use_container_width=True) and email:
            try:
                client().rpc("d4_request_access", {"candidate_email": email.strip().lower()}).execute()
                st.success("Request sent to the programme administrators.")
            except Exception as exc:
                st.error(f"Could not submit the request: {exc}")
        if st.button("Resend confirmation email", use_container_width=True) and email:
            try:
                client().auth.resend({"type": "signup", "email": email, "options": {"email_redirect_to": APP_URL}})
                st.success("Confirmation email sent.")
            except Exception as exc:
                st.error(f"Could not resend confirmation email: {exc}")


def approval_controls():
    if "d4_auth_session" not in st.session_state:
        st.session_state["d4_is_admin"] = False
        return False
    try:
        service = client()
        user = service.auth.get_user().user
        email = (user.email or "").lower()
        is_admin = email in ADMIN_EMAILS
        # Administrator status is calculated from the verified Supabase user,
        # not from browser-editable user metadata.
        st.session_state["d4_is_admin"] = is_admin
        authorised = bool(service.rpc("d4_is_current_user_authorised").execute().data)
        if is_admin:
            with st.sidebar:
                st.divider()
                st.subheader("Account approvals")
                approved_email = st.text_input("Email to approve", key="approval_email")
                if st.button("Approve email", use_container_width=True) and approved_email:
                    service.table("d4_access_allowlist").upsert({"email": approved_email.strip().lower(), "approved_by": user.id}).execute()
                    st.success("Email approved.")
                pending = service.table("d4_access_requests").select("id,email,requested_at").eq("status", "Pending").order("requested_at").execute().data or []
                if pending:
                    st.caption("Pending access requests")
                    for request in pending:
                        if st.button(f"Approve {request['email']}", key=request["id"], use_container_width=True):
                            service.table("d4_access_allowlist").upsert({"email": request["email"], "approved_by": user.id}).execute()
                            service.table("d4_access_requests").update({"status": "Approved", "decided_by": user.id, "decided_at": datetime.now(timezone.utc).isoformat()}).eq("id", request["id"]).execute()
                            st.rerun()
        if not authorised:
            st.error("Your account is awaiting programme approval.")
            st.stop()
        prepare_presentation_browser(email)
        return True
    except Exception as exc:
        st.error(f"Could not verify account approval: {exc}")
        st.stop()


def cost_analysis_complete(profile):
    required = ["cost_archetype", "cost_scope", "cost_estimate_class", "cost_basis", "cost_confidence", "cost_recurrent_unit", "cost_rationale"]
    if not all(yes(profile.get(field)) for field in required):
        return False
    if not profile.get("cost_annex_acknowledged"):
        return False
    setup_required = profile.get("cost_setup_treatment") != "No separate set-up amount"
    setup_ok = (not setup_required or float(profile.get("cost_setup_high", 0) or 0) > 0)
    recurrent_ok = float(profile.get("cost_recurrent_high", 0) or 0) > 0 or profile.get("cost_recurrent_unit") != "USD per year"
    return setup_ok and recurrent_ok


def cost_analysis_form(profile, name_key):
    st.subheader("Cost analysis")
    st.caption(
        "Required before admission. Annex R.1 provides a 2026 USD comparative planning band, not a quotation. "
        "Use national prices or a costed proposal when preparing an instrument for financing."
    )
    options = [""] + list(COST_ARCHETYPES)
    selected = profile.get("cost_archetype", "")
    profile["cost_archetype"] = st.selectbox(
        "Cost archetype *", options,
        index=options.index(selected) if selected in options else 0,
        key=f"{name_key}_cost_archetype",
    )
    benchmark = COST_ARCHETYPES.get(profile["cost_archetype"])
    if benchmark and not profile.get("cost_basis"):
        profile["cost_basis"] = f"Annex R.1 comparator band for {profile['cost_archetype']}"
    if benchmark and not profile.get("cost_confidence"):
        profile["cost_confidence"] = benchmark[4]

    left, right = st.columns(2)
    with left:
        scopes = ["", "Per Member State", "Regional", "Sub-national or local"]
        scope = profile.get("cost_scope", "")
        profile["cost_scope"] = st.selectbox("Costing scope *", scopes, index=scopes.index(scope) if scope in scopes else 0, key=f"{name_key}_cost_scope")
        classes = ["", "Annex R.1 comparative band", "National price estimate", "Costed financing proposal"]
        estimate_class = profile.get("cost_estimate_class", "Annex R.1 comparative band" if benchmark else "")
        profile["cost_estimate_class"] = st.selectbox("Estimate class *", classes, index=classes.index(estimate_class) if estimate_class in classes else 0, key=f"{name_key}_cost_class")
        treatments = ["Set-up investment", "No separate set-up amount"]
        default_treatment = "No separate set-up amount" if benchmark and benchmark[1] == 0 and benchmark[2] == 0 else "Set-up investment"
        treatment = profile.get("cost_setup_treatment", default_treatment)
        profile["cost_setup_treatment"] = st.selectbox("Set-up cost treatment *", treatments, index=treatments.index(treatment) if treatment in treatments else 0, key=f"{name_key}_cost_treatment")
        setup_low_default = float(profile.get("cost_setup_low", benchmark[0] if benchmark else 0) or 0)
        setup_high_default = float(profile.get("cost_setup_high", benchmark[1] if benchmark else 0) or 0)
        profile["cost_setup_low"] = st.number_input("Set-up low estimate (USD)", min_value=0.0, value=setup_low_default, step=1000.0, key=f"{name_key}_cost_setup_low")
        profile["cost_setup_high"] = st.number_input("Set-up high estimate (USD)", min_value=0.0, value=setup_high_default, step=1000.0, key=f"{name_key}_cost_setup_high")
    with right:
        units = ["", "USD per year", "USD per person reached", "USD per household per year", "USD per dollar transferred", "USD premium per year", "Premium and fee dependent"]
        raw_unit = benchmark[5] if benchmark and len(benchmark) > 5 else "USD per year"
        default_unit = (
            "USD per person reached" if "person" in raw_unit else
            "USD per household per year" if "household" in raw_unit else
            "USD per dollar transferred" if "dollar transferred" in raw_unit else
            "USD premium per year" if "premium" in raw_unit and "fee" not in raw_unit else
            "Premium and fee dependent" if "fee dependent" in raw_unit else
            raw_unit
        )
        unit = profile.get("cost_recurrent_unit", default_unit)
        profile["cost_recurrent_unit"] = st.selectbox("Annual recurrent-cost unit *", units, index=units.index(unit) if unit in units else 0, key=f"{name_key}_cost_unit")
        recurrent_low_default = float(profile.get("cost_recurrent_low", benchmark[2] if benchmark else 0) or 0)
        recurrent_high_default = float(profile.get("cost_recurrent_high", benchmark[3] if benchmark else 0) or 0)
        profile["cost_recurrent_low"] = st.number_input("Annual recurrent low estimate (USD)", min_value=0.0, value=recurrent_low_default, step=1000.0, key=f"{name_key}_cost_recurrent_low")
        profile["cost_recurrent_high"] = st.number_input("Annual recurrent high estimate (USD)", min_value=0.0, value=recurrent_high_default, step=1000.0, key=f"{name_key}_cost_recurrent_high")
        confidences = ["", "High", "Moderate", "Low"]
        confidence = profile.get("cost_confidence", benchmark[4] if benchmark else "")
        profile["cost_confidence"] = st.selectbox("Cost confidence *", confidences, index=confidences.index(confidence) if confidence in confidences else 0, key=f"{name_key}_cost_confidence")
        midpoint = (profile["cost_setup_low"] + profile["cost_setup_high"] + profile["cost_recurrent_low"] + profile["cost_recurrent_high"]) / 2
        st.metric("Indicative first-year midpoint", f"USD {midpoint:,.0f}" if midpoint else "Context-specific")
    profile["cost_basis"] = st.text_area("Comparator or national-price basis *", profile.get("cost_basis", ""), key=f"{name_key}_cost_basis")
    profile["cost_rationale"] = st.text_area("Cost and value-for-money rationale *", profile.get("cost_rationale", ""), key=f"{name_key}_cost_rationale")
    profile["cost_annex_acknowledged"] = st.checkbox(
        "I confirm that this is a planning estimate and will be replaced by national pricing for financing.",
        value=bool(profile.get("cost_annex_acknowledged", False)), key=f"{name_key}_cost_acknowledged",
    )


def apply_portfolio_cost_defaults(profile, portfolio_row):
    """Bring Annex R.1 Table 3 bands into the existing innovation profile."""
    try:
        portfolio_number = int(float(portfolio_row.get("#")))
    except (TypeError, ValueError):
        return
    estimate = COST_ESTIMATES.get(portfolio_number)
    if not estimate:
        return
    archetype, setup_low, setup_high, recurrent_low, recurrent_high, comparator, confidence, recurrent_unit = estimate
    normalized_unit = (
        "USD per person reached" if "person" in recurrent_unit else
        "USD per household per year" if "household" in recurrent_unit else
        "USD per dollar transferred" if "dollar transferred" in recurrent_unit else
        "USD premium per year" if "premium" in recurrent_unit and "fee" not in recurrent_unit else
        "Premium and fee dependent" if "fee dependent" in recurrent_unit else
        recurrent_unit
    )
    profile.setdefault("cost_archetype", archetype)
    profile.setdefault("cost_scope", "Regional" if "regional" in recurrent_unit.lower() else "Per Member State")
    profile.setdefault("cost_estimate_class", "Annex R.1 comparative band")
    profile.setdefault("cost_setup_treatment", "No separate set-up amount" if setup_high == 0 else "Set-up investment")
    profile.setdefault("cost_setup_low", setup_low)
    profile.setdefault("cost_setup_high", setup_high)
    profile.setdefault("cost_recurrent_low", recurrent_low)
    profile.setdefault("cost_recurrent_high", recurrent_high)
    profile.setdefault("cost_recurrent_unit", normalized_unit)
    profile.setdefault("cost_basis", f"Annex R.1 Cost Estimation Matrix, comparator {comparator}")
    profile.setdefault("cost_confidence", confidence)
    profile.setdefault("cost_rationale", "Annex R.1 comparative planning band. Replace with national pricing when preparing a financing proposition.")
    profile.setdefault("cost_annex_acknowledged", True)


def save_cost_analysis(profile):
    """Persist the completed costing with the shared innovation profile."""
    user = client().auth.get_user().user
    name = clean(profile.get("innovation_name"))
    payload = {
        "innovation_name": name,
        "innovation_url": profile.get("innovation_url") or None,
        "innovation_type": profile.get("innovation_type") or None,
        "d3_profile": profile,
        "created_by": user.id,
    }
    stored = client().table("d4_innovations").select("id").eq("innovation_name", name).limit(1).execute().data or []
    if stored:
        client().table("d4_innovations").update(payload).eq("id", stored[0]["id"]).execute()
    else:
        client().table("d4_innovations").insert(payload).execute()


def profile_form(matrix, profile, name_key, allow_save):
    st.subheader("Investment-ready innovation profile")
    st.caption("This is the governed working record. It creates owned work instead of hiding an unresolved requirement.")
    show_correction_callout(matrix, profile, "Complete these items as you build the profile")
    left, right = st.columns(2)
    with left:
        profile["innovation_name"] = st.text_input("Innovation name *", profile.get("innovation_name", ""), key=f"{name_key}_name")
        profile["description"] = st.text_area("Innovation description *", profile.get("description", ""), key=f"{name_key}_description")
        profile["innovation_url"] = st.text_input("Evidence or innovation URL", profile.get("innovation_url", ""), key=f"{name_key}_url")
        profile["innovation_type"] = st.selectbox("Innovation type *", ["", "Tech", "Non-tech", "Hybrid"], key=f"{name_key}_type")
        profile["lead_institution"] = st.text_input("Lead institution *", profile.get("lead_institution", ""), key=f"{name_key}_lead")
    with right:
        profile["delivery_counterpart"] = st.text_input("Delivery counterpart *", profile.get("delivery_counterpart", ""), key=f"{name_key}_delivery")
        profile["recurrent_cost_custodian"] = st.text_input("Recurrent-cost custodian *", profile.get("recurrent_cost_custodian", ""), key=f"{name_key}_custodian")
        profile["phase"] = st.selectbox("Programme phase", ["", "Phase 1", "Phase 2", "Phase 3"], key=f"{name_key}_phase")
        profile["mandate_level"] = st.selectbox("Mandate level", ["", "Regional", "National", "Last-mile"], key=f"{name_key}_mandate")
        profile["selected_window"] = st.selectbox("Investment route", table(matrix, "25_Investment_Routes").iloc[:, 1].dropna().astype(str).tolist() if not table(matrix, "25_Investment_Routes").empty else [""], key=f"{name_key}_route")
    st.divider()
    cost_analysis_form(profile, name_key)
    st.divider()
    st.markdown("#### Twelve profile components")
    components = table(matrix, "07_IRIP_Components")
    for _, item in components.iterrows():
        number = clean(item["#"])
        profile[f"irip_{number}"] = st.text_area(
            f"{number}. {clean(item['Component'])} — {clean(item['Status if absent'])}",
            profile.get(f"irip_{number}", ""), key=f"{name_key}_irip_{number}")
    st.divider()
    st.markdown("#### Priority-index determination")
    criteria = table(matrix, "05_IPI_Criteria")
    score_cols = st.columns(4)
    weighted = 0.0
    complete = True
    for index, (_, criterion) in enumerate(criteria.iterrows()):
        code = clean(criterion["Symbol"])
        weight = float(criterion["Weight"])
        with score_cols[index % 4]:
            existing = profile.get(f"score_{code}")
            existing = None if not yes(existing) else float(existing)
            options = [None] + [float(value) for value in range(0, 11)]
            score = st.selectbox(
                f"{code} (0–10)", options,
                index=options.index(existing) if existing in options else 0,
                format_func=lambda value: "Not assessed" if value is None else f"{value:.0f}",
                key=f"{name_key}_{code}",
            )
        profile[f"score_{code}"] = score
        if score is None:
            complete = False
        else:
            weighted += score * weight
    profile["ipi"] = round(weighted, 2)
    st.metric("Innovation Priority Index", f"{profile['ipi']:.2f} / 10", "Pending determinations" if not complete else "All determinations entered")
    if allow_save and st.button("Admit innovation to shared portfolio", type="primary"):
        required = ["innovation_name", "description", "innovation_type", "lead_institution"]
        missing = [item.replace("_", " ") for item in required if not yes(profile.get(item))]
        if not cost_analysis_complete(profile):
            missing.append("completed cost analysis")
        if missing:
            st.error("Complete: " + ", ".join(missing))
        else:
            try:
                user = client().auth.get_user().user
                client().table("d4_innovations").insert({
                    "innovation_name": profile["innovation_name"].strip(),
                    "innovation_url": profile.get("innovation_url") or None,
                    "innovation_type": profile["innovation_type"],
                    "d3_profile": profile,
                    "created_by": user.id,
                }).execute()
                st.success("Innovation admitted. It is now available to Workstream D.")
            except Exception as exc:
                st.error(f"Could not admit innovation: {exc}")
    show_correction_callout(matrix, profile, "Remaining profile actions")


def readiness(matrix, profile):
    failures = []
    fixed = [("V02", "delivery_counterpart"), ("V05", "recurrent_cost_custodian")]
    for rule, field in fixed:
        if not yes(profile.get(field)):
            failures.append(f"{rule} — {field.replace('_', ' ')}")
    components = table(matrix, "07_IRIP_Components")
    absent = [clean(item["#"]) for _, item in components.iterrows() if not yes(profile.get(f"irip_{clean(item['#'])}"))]
    if absent:
        failures.append("V01 — incomplete profile components: " + ", ".join(absent))
    if not cost_analysis_complete(profile):
        failures.append("V06 — incomplete Annex R.1 cost analysis")
    return failures


def correction_actions(matrix, profile):
    """Translate incomplete fields into owned, usable corrective actions."""
    actions = []
    field_actions = {
        "innovation_name": ("Innovation name", "Enter the official, unambiguous name used in the source inventory.", "R1 — source binding"),
        "description": ("Innovation description", "Add what the innovation does, its intended users and the DRM function it supports.", "R1 — source binding"),
        "innovation_type": ("Innovation type", "Classify it as Tech, Non-tech or Hybrid. For Hybrid, identify both technical and institutional elements.", "R1 — source binding"),
        "lead_institution": ("Lead institution", "Name the institution accountable for the innovation. A regional proposition cannot proceed without a named lead.", "R1 — source binding"),
        "delivery_counterpart": ("Delivery counterpart", "Name the organisation that will deliver the intervention to its intended users.", "R2 — analyst confirmation"),
        "recurrent_cost_custodian": ("Recurrent-cost custodian", "Obtain the named post or institution responsible for recurring costs. Escalate to the Member State focal point if unknown.", "R4 — owner escalation"),
        "phase": ("Programme phase", "Assign Phase 1, 2 or 3 using the D3 sequencing rule and record the prerequisite that makes the phase possible.", "R2 — analyst confirmation"),
        "mandate_level": ("Mandate level", "Choose Regional, National or Last-mile and record the mandate basis where the level is Regional.", "R3 — mandate register"),
        "selected_window": ("Investment route", "Select the financing route that matches the public, commercial or blended financing case.", "R3 — investment-route register"),
    }
    for field, detail in field_actions.items():
        if not yes(profile.get(field)):
            actions.append({"Aspect": detail[0], "What needs correction": detail[1], "Resolver / owner": detail[2]})
    if not cost_analysis_complete(profile):
        actions.append({
            "Aspect": "Annex R.1 cost analysis",
            "What needs correction": "Select the cost archetype and scope; record the comparative or national-price basis, set-up and recurrent-cost treatment, confidence, value-for-money rationale and planning-estimate acknowledgement.",
            "Resolver / owner": "R3 — financing and cost analysis",
        })
    for _, component in table(matrix, "07_IRIP_Components").iterrows():
        number = clean(component["#"])
        if not yes(profile.get(f"irip_{number}")):
            actions.append({
                "Aspect": f"Profile component {number}",
                "What needs correction": f"Complete: {clean(component['Component'])}. Use the governed source or research route only where the matrix permits it.",
                "Resolver / owner": "R1 / Research Broker" if clean(component["Research break-out available"]).lower() == "yes" else "R4 — owner escalation",
            })
    criteria = table(matrix, "05_IPI_Criteria")
    if not criteria.empty and "Symbol" in criteria.columns:
        pending = [clean(row["Symbol"]) for _, row in criteria.iterrows() if not yes(profile.get(f"score_{clean(row['Symbol'])}"))]
        if pending:
            actions.append({
                "Aspect": "Innovation Priority Index determinations",
                "What needs correction": "Record a supported 0–10 determination for: " + ", ".join(pending) + ". A zero is valid only where the evidence explicitly supports absence.",
                "Resolver / owner": "R4 — determination session",
            })
    return actions


def show_correction_callout(matrix, profile, title="What needs to be done"):
    actions = correction_actions(matrix, profile)
    if not actions:
        st.success("The visible working record is complete enough for the current checks. Continue to the next stage and its product-specific gate.")
        return
    with st.container(border=True):
        st.info(f"{title}: {len(actions)} completion prompt(s).")
        for index, action in enumerate(actions[:6], start=1):
            st.markdown(f"**{index}. {action['Aspect']}**  ")
            st.write(action["What needs correction"])
            st.caption(f"Resolver: {action['Resolver / owner']}")
        if len(actions) > 6:
            st.info(f"{len(actions) - 6} further open item(s) are listed below.")
            st.dataframe(pd.DataFrame(actions[6:]), hide_index=True, use_container_width=True, height=240)


def readiness_board(matrix):
    board = table(matrix, "41_Readiness_Board")
    if board.empty or "Product" not in board.columns:
        return pd.DataFrame()
    board = board.loc[board["Product"].notna()].copy()
    # The final platform presents only controlled final products.
    board.columns = ["Final product" if clean(column).lower().startswith("working ") else column for column in board.columns]
    return board


def display_split_programme_product(board):
    """Show the two P1 documents while retaining the matrix's P1 readiness gate."""
    if board.empty or "Product" not in board.columns:
        return board
    rows = []
    for _, product in board.iterrows():
        if clean(product.get("Product")) == "P1":
            for code in ("P1a", "P1b"):
                item = product.copy()
                item["Product"] = code
                item["Name"] = SUBMISSION_PRODUCT_TEMPLATES[code][0]
                item["Template"] = SUBMISSION_PRODUCT_TEMPLATES[code][1]
                rows.append(item)
        else:
            rows.append(product)
    return pd.DataFrame(rows, columns=board.columns)


def show_product_readiness_callout(matrix, key_prefix="readiness"):
    """Show v3.3 tier-aware readiness, driven by distinct outstanding facts."""
    board = readiness_board(matrix)
    facts = table(matrix, "40_Outstanding_Facts")
    if board.empty:
        return
    fact_lookup = {}
    if not facts.empty and "Fact" in facts.columns:
        fact_lookup = {clean(row["Fact"]): row for _, row in facts.iterrows() if clean(row["Fact"])}
    produced = int(board.get("Produced (enter date)", pd.Series(dtype=str)).notna().sum())
    engagement_ready = int(board.get("VALIDATION-READY", pd.Series(dtype=str)).astype(str).str.contains("complete", case=False, na=False).sum())
    submission_ready = int(board.get("Submission", pd.Series(dtype=str)).astype(str).str.strip().str.lower().eq("ready").sum())
    st.info(
        f"Readiness board: {produced} of {len(board)} products are final controlled products; "
        f"{engagement_ready} of {len(board)} are ready for Member State engagement; "
        f"{submission_ready} of {len(board)} are ready for submission. "
        "A product waiting for evidence is not represented as final until its controlled evidence is complete."
    )
    display_columns = [column for column in [
        "Product", "Name", "Final product", "Fact 1", "Fact 2", "VALIDATION-READY", "Submission", "Who we are waiting on"
    ] if column in board.columns]
    st.dataframe(display_split_programme_product(board)[display_columns], hide_index=True, use_container_width=True)
    for _, product in board.iterrows():
        product_id = clean(product.get("Product"))
        d2 = D2_PRODUCT_READINESS.get(product_id, {})
        product_name = clean(product.get("Name"))
        final_product = clean(product.get("Final product"))
        submission = clean(product.get("Submission"))
        fact_ids = [clean(product.get(column)) for column in ["Fact 1", "Fact 2"]]
        fact_ids = [fact_id for fact_id in fact_ids if fact_id]
        fact_ids = [
            fact_id for fact_id in fact_ids
            if clean(fact_lookup.get(fact_id, {}).get("Status")).lower() == "open"
        ]
        waiting_on = clean(product.get("Who we are waiting on"))
        with st.container(border=True):
            heading = "P1a / P1b — Final Programme Document and Programme Summary Brief" if product_id == "P1" else f"{product_id} — {product_name}"
            st.markdown(f"### {heading}")
            left, right = st.columns(2)
            left.success(f"Final product: {final_product or 'Ready for use'}")
            if submission.lower() == "ready":
                right.success("Submission: Ready")
            else:
                right.info(f"Submission: {submission or 'Awaiting readiness assessment'}")
            if waiting_on and waiting_on != "—":
                st.caption(f"Waiting on: {waiting_on}")
            if not fact_ids:
                st.success("No open submission facts are recorded for this product.")
                continue
            st.markdown("**Facts to close for submission**")
            checklist = []
            for fact_id in fact_ids:
                fact = fact_lookup.get(fact_id)
                if fact is None:
                    checklist.append((f"Close {fact_id}", "Locate and resolve the referenced outstanding fact in the governed matrix.", ""))
                else:
                    checklist.append((
                        f"{fact_id}: {clean(fact.get('What is missing'))}",
                        f"Event that produces it: {clean(fact.get('Event that produces it'))}",
                        clean(fact.get("Who holds it")),
                    ))
            checklist.append(("Record final verification", "Update the Outstanding Facts status and the governed decision record, then verify the submission status on the Readiness Board.", waiting_on))
            completed = 0
            for number, (action, detail, owner) in enumerate(checklist, start=1):
                key = f"{key_prefix}_{product_id}_{number}"
                if st.checkbox(f"{number}. {action}", key=key):
                    completed += 1
                st.caption(detail)
                if owner and owner != "—":
                    st.caption(f"Accountable route: {owner}")
                lead = SOLUTION_LEADS.get(fact_ids[number - 1]) if number <= len(fact_ids) else None
                if lead:
                    st.info(
                        f"**Where the solution may be found:** {lead['where']}  \n"
                        f"**Possible website address:** [{lead['url']}]({lead['url']})  \n\n"
                        "**Warning:** this is a routing lead only. Do not treat the website as evidence, "
                        "approval or closure of the outstanding fact. Record the verified source and the named decision-maker in the governed matrix."
                    )
            if d2:
                st.markdown("**D2 evidence that must be in place**")
                st.write(d2["evidence"])
                st.markdown("**D3 final readiness line**")
                st.write(d2["d3_final_gate"])
            owner_col, due_col = st.columns(2)
            with owner_col:
                st.text_input(
                    "Accountable owner / route",
                    value="" if waiting_on in {"", "—"} else waiting_on,
                    key=f"{key_prefix}_owner_{product_id}",
                )
            with due_col:
                st.date_input("Target completion date", value=None, key=f"{key_prefix}_due_{product_id}")
            st.text_input(
                "Evidence reference or URL",
                placeholder="Source, evidence record, decision log or shared-drive link",
                key=f"{key_prefix}_evidence_{product_id}",
            )
            st.progress(completed / len(checklist), text=f"Closure checklist: {completed} of {len(checklist)} actions completed")
            if d2:
                st.success("Ready for submission when: " + d2["ready_when"])
            st.info("Completing this checklist prepares the product for verification. The analyst must close the fact in the governed matrix; the Readiness Board then updates the final submission status.")


def show_submission_ready_report(matrix, profile=None, product_scope="all"):
    """Show the selected controlled product scope with supporting content collapsed."""
    portfolio = table(matrix, "06_Portfolio")
    board = readiness_board(matrix)
    facts = table(matrix, "40_Outstanding_Facts")
    products = table(matrix, "11_Output_Products")
    score_column = "IPI v2.0 (computed)"
    scores = pd.to_numeric(portfolio.get(score_column, pd.Series(dtype=float)), errors="coerce")
    scored = portfolio.loc[scores.notna()].copy()
    scored[score_column] = scores[scores.notna()]
    top_ten = scored.sort_values(score_column, ascending=False).head(10)
    ready_count = int(board.get("Submission", pd.Series(dtype=str)).astype(str).str.strip().str.lower().eq("ready").sum())
    handovers = facts.loc[
        facts.get("Status", pd.Series(dtype=str)).astype(str).str.contains("handover", case=False, na=False)
    ].copy()
    selected_innovation = profile_value(profile or {}, "innovation_name", "name")
    selected_record = selected_innovation_record(matrix, profile or {})

    # Each public tab has one unambiguous product scope, so there are no
    # extra lower selectors competing with the main navigation.
    programme_codes = ["P1a", "P1b"]
    individual_codes = [
        code for code in SUBMISSION_PRODUCT_TEMPLATES
        if code not in programme_codes and code != "P9"
    ]
    if product_scope == "programme":
        show_submission_product_buttons(matrix, profile or {}, programme_codes, selected_innovation)
    elif product_scope == "individual":
        show_submission_product_buttons(matrix, profile or {}, individual_codes, selected_innovation)
    else:
        product_tabs = st.tabs(["P1a and P1b — Programme documents", "Other products — P2 to P9"])
        with product_tabs[0]:
            show_submission_product_buttons(matrix, profile or {}, programme_codes, selected_innovation)
        with product_tabs[1]:
            show_submission_product_buttons(matrix, profile or {}, individual_codes, selected_innovation)

    # The public programme/document tabs show the product hub only. Supporting
    # report panels remain available through the full internal report view.
    if product_scope in {"programme", "individual"}:
        return

    # Everything before and after the hub remains available, but does not
    # interrupt the visual workflow requested for the landing view.
    with st.expander("Submission-ready report, programme context and open actions", expanded=False):
        st.subheader("Submission-ready results")
        st.success(
            "Matrix 7 records a complete D3 programme delivery position. The portfolio is scored, "
            "the submission products are ready, and implementation-specific actions are retained as handovers."
        )
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Portfolio innovations", len(portfolio))
        c2.metric("Scored IPI records", len(scored))
        c3.metric("Submission products ready", f"{ready_count} of {len(board)}")
        c4.metric("Average IPI", f"{scores.mean():.2f} / 10" if scores.notna().any() else "—")
        if selected_record:
            st.write(
                f"**Current innovation:** {selected_innovation}  \n"
                f"Portfolio #{clean(selected_record.get('#'))} · IPI {clean(selected_record.get('IPI v2.0 (computed)'))} · "
                f"Evidence confidence: {clean(selected_record.get('Confidence'))}"
            )
        else:
            st.caption(f"Current innovation: {selected_innovation}. This record has no matching row in the governed matrix yet.")
        show_stage_callout(matrix, st.session_state.selected_stage)
        show_correction_callout(matrix, profile or {}, "Selected innovation: open actions")
        st.markdown("### Portfolio prioritisation result")
        display = [column for column in ["#", "Innovation", "Streams", "IPI v2.0 (computed)", "Confidence"] if column in top_ten.columns]
        st.dataframe(top_ten[display], hide_index=True, use_container_width=True)
        st.markdown("### Submission product definitions")
        board_display = [column for column in ["Product", "Name", "Template", "Final product", "VALIDATION-READY", "Submission"] if column in board.columns]
        st.dataframe(display_split_programme_product(board)[board_display], hide_index=True, use_container_width=True)
        if not products.empty:
            st.dataframe(products, hide_index=True, use_container_width=True, height=260)

    with st.expander("D3 readiness line, implementation handovers and conclusion", expanded=False):
        st.markdown(
            "The submission is supported by a completed score and tier record, documented gap-closure logic, "
            "investment-ready innovation profiles, cost and recurrent-cost considerations, institutional and legal "
            "pathways, inclusion evidence, risk/results information and the applicable Member State decision route."
        )
        if handovers.empty:
            st.info("No post-submission handovers are recorded.")
        else:
            handover_columns = [column for column in ["Fact", "What is missing", "Who holds it", "Event that produces it", "Status"] if column in handovers.columns]
            st.dataframe(handovers[handover_columns], hide_index=True, use_container_width=True)
        st.success(
            "The programme can be submitted as a complete, evidence-led D3 delivery package. "
            "Use the Funding proposal tab for funder-specific proposals."
        )


PRODUCT_HUB_META = {
    "P1a": ("#f4512a", "▤", "Final SADC DRM Programme", "1a"),
    "P1b": ("#f5a400", "▤", "Programme Summary Brief", "1b"),
    "P2": ("#65a30d", "✦", "Project Concept Note", "2"),
    "P3": ("#1396b4", "▤", "Implementation Plan", "3"),
    "P4": ("#4662c9", "▤", "T5 Policy Summary Brief", "4"),
    "P5": ("#7e45d1", "▤", "Member State Adoption Plan", "5"),
    "P6": ("#d94645", "🤝", "Public Warning and Communication Plan", "6"),
    "P7": ("#f17811", "⌁", "Terms of Reference", "7"),
    "P8": ("#07899f", "▤", "Completeness Annex", "8"),
    "P9": ("#1599b4", "◆", "Transversal Funding Proposal", "9"),
}


def show_submission_product_hub(matrix, profile, product_codes, selected_innovation):
    """Use the approved programme-hub presentation without changing product controls."""
    st.markdown(
        """
        <style>
        .arc-hub-title {text-align:center; color:#07366e; font-weight:800; font-size:1.05rem; margin:.25rem 0 .75rem;}
        .arc-hub-core {background:linear-gradient(145deg,#07508e,#04295b); color:#fff; border-radius:28px;
          min-height:205px; display:flex; align-items:center; justify-content:center; text-align:center;
          padding:1.4rem; font-size:1.65rem; font-weight:800; line-height:1.12; box-shadow:0 9px 24px rgba(7,62,120,.22);}
        .arc-product-card {border-radius:22px; padding:.8rem 1rem; margin:.3rem 0 .9rem; color:#10294f;
          min-height:91px; display:flex; align-items:center; gap:.85rem; box-shadow:0 3px 12px rgba(12,46,85,.10);}
        .arc-product-number {flex:0 0 45px; height:45px; border-radius:50%; color:#fff; display:flex;
          align-items:center; justify-content:center; font-weight:800; font-size:1.25rem; box-shadow:0 0 0 5px rgba(255,255,255,.75);}
        .arc-product-icon {font-size:1.6rem; font-weight:800; width:30px; text-align:center;}
        .arc-product-name {font-weight:750; line-height:1.16; font-size:.96rem;}
        .arc-hub-note {text-align:center; color:#52667f; font-size:.82rem; margin:.6rem 0 1rem;}
        </style>
        """,
        unsafe_allow_html=True,
    )
    st.markdown('<div class="arc-hub-title">SADC Innovations Programme — Submission Product Hub</div>', unsafe_allow_html=True)

    # P5 is deliberately centred beneath the SADC hub; it balances the
    # individual-document view while P9 is now provided by the funding tab.
    centre_codes = [code for code in product_codes if code == "P5"]
    left_codes = [code for code in product_codes if code in {"P8", "P7", "P6"}]
    right_codes = [code for code in product_codes if code not in left_codes + centre_codes]
    # Preserve a balanced figure when only a subset is being shown.
    if not left_codes and not centre_codes:
        left_codes, right_codes = product_codes[::2], product_codes[1::2]

    is_programme_only = set(product_codes).issubset({"P1a", "P1b"})
    hub_note = (
        "P1a and P1b are programme-wide. Preview or download a product lane."
        if is_programme_only
        else "Choose an innovation above. Preview or download any product lane."
    )
    left, centre, right = st.columns([4.7, 2.3, 4.7], gap="medium")
    with centre:
        st.markdown('<div class="arc-hub-core">SADC<br>Innovations<br>Programme</div>', unsafe_allow_html=True)
        st.markdown(f'<div class="arc-hub-note">{hub_note}</div>', unsafe_allow_html=True)

    def product_lane(column, product_code):
        colour, icon, title, number = PRODUCT_HUB_META.get(
            product_code, ("#07366e", "▤", SUBMISSION_PRODUCT_TEMPLATES[product_code][0], product_code)
        )
        pale = colour + "18"
        with column:
            card, actions = st.columns([3.2, 1.2], gap="small")
            with card:
                st.markdown(
                    f'<div class="arc-product-card" style="background:{pale};">'
                    f'<div class="arc-product-number" style="background:{colour};">{number}</div>'
                    f'<div class="arc-product-icon" style="color:{colour};">{icon}</div>'
                    f'<div class="arc-product-name">{product_code} — {title}</div></div>',
                    unsafe_allow_html=True,
                )
            with actions:
                try:
                    product_docx = build_filled_submission_product_docx(matrix, profile, product_code)
                    if st.button("Preview", key=f"preview_submission_{product_code}_{selected_innovation}", use_container_width=True):
                        st.session_state.submission_preview_product = product_code
                    st.download_button(
                        "Download", data=product_docx, file_name=product_filename(product_code, selected_innovation),
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        key=f"download_submission_{product_code}_{selected_innovation}", use_container_width=True,
                    )
                except Exception as exc:
                    st.error(f"{product_code} could not be prepared: {exc}")

    # P5 is deliberately below the centred hub.  Give it a wider dedicated
    # middle lane so its existing Preview and Download controls remain full-size.
    if centre_codes:
        _p5_left, p5_centre, _p5_right = st.columns([3, 5, 3], gap="medium")
        for product_code in centre_codes:
            product_lane(p5_centre, product_code)

    max_rows = max(len(left_codes), len(right_codes))
    for index in range(max_rows):
        if index < len(left_codes):
            product_lane(left, left_codes[index])
        else:
            left.markdown("<br>", unsafe_allow_html=True)
        if index < len(right_codes):
            product_lane(right, right_codes[index])
        else:
            right.markdown("<br>", unsafe_allow_html=True)

    selected_preview = st.session_state.get("submission_preview_product")
    if selected_preview in product_codes:
        preview_name, _ = SUBMISSION_PRODUCT_TEMPLATES[selected_preview]
        with st.expander(f"Document preview — {selected_preview}: {preview_name}", expanded=True):
            st.caption("The preview is the populated product document, not a reconstructed summary.")
            try:
                if selected_preview == "P1a":
                    # P1a is a controlled final submission document. Use its faithful
                    # pre-rendered PDF preview so no template mutation is performed.
                    preview_pdf = p1a_submission_preview_pdf()
                else:
                    preview_docx = build_filled_submission_product_docx(matrix, profile, selected_preview)
                    preview_pdf = render_submission_product_preview_pdf(preview_docx)
                preview_revision = hashlib.sha256(preview_pdf).hexdigest()
                st.pdf(preview_pdf, height="stretch", key=f"pdf_preview_{selected_preview}_{selected_innovation}_{preview_revision}")
            except Exception as exc:
                st.error(f"{selected_preview} preview could not be prepared: {exc}")


def show_submission_product_buttons(matrix, profile, product_codes, selected_innovation):
    """Backward-compatible entry point for the approved product-hub interface."""
    show_submission_product_hub(matrix, profile, product_codes, selected_innovation)

def proposal_money(value):
    """Format a proposal amount without treating an indicative band as a quotation."""
    try:
        number = float(value or 0)
    except (TypeError, ValueError):
        return "To be costed"
    return f"USD {number:,.0f}" if number else "To be costed"


def proposal_placeholder(item, action):
    """Use a visible controlled placeholder instead of inventing missing evidence."""
    return f"[TO COMPLETE: {item}. {action}]"


def sadc_proposal_document():
    """Start a proposal on the supplied SADC template while removing SOP body text."""
    if SADC_PROPOSAL_TEMPLATE.exists():
        # Parts prevent a large template asset from being truncated by the
        # repository contents API. The legacy single-file asset is retained
        # only as a local fallback.
        encoded_parts = [part.read_text(encoding="utf-8") for part in SADC_PROPOSAL_TEMPLATE_PARTS if part.exists()]
        encoded = "".join(encoded_parts) if encoded_parts else SADC_PROPOSAL_TEMPLATE.read_text(encoding="utf-8")
        encoded = re.sub(r"\s+", "", encoded)
        encoded += "=" * (-len(encoded) % 4)
        document = Document(BytesIO(base64.b64decode(encoded)))
        # Some supplied T10 files carry header/footer layout but omit the
        # standard Word body styles. Use a fully styled document in that case
        # so P9 remains compilable instead of failing before its controls load.
        if "Normal" not in [style.name for style in document.styles]:
            document = Document()
        else:
            body = document._element.body
            for child in list(body):
                if child.tag != qn("w:sectPr"):
                    body.remove(child)
    else:
        document = Document()
    for section in document.sections:
        section.different_first_page_header_footer = True
        header = section.header
        if header.paragraphs and len(header.paragraphs[0].runs) >= 3:
            header.paragraphs[0].runs[1].text = "SADC SHOC"
            header.paragraphs[0].runs[2].text = "           ARC D4 Funding Proposal"
    return document


def shade_cell(cell, color):
    properties = cell._tc.get_or_add_tcPr()
    shading = properties.find(qn("w:shd"))
    if shading is None:
        shading = OxmlElement("w:shd")
        properties.append(shading)
    shading.set(qn("w:fill"), color)


def apply_table_grid_style(document, table_doc):
    if "Table Grid" in [style.name for style in document.styles]:
        table_doc.style = "Table Grid"


def format_proposal_table(table_doc):
    """Use the SADC navy table treatment even when the source template has no table style."""
    for row_index, row in enumerate(table_doc.rows):
        for cell in row.cells:
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            properties = cell._tc.get_or_add_tcPr()
            borders = properties.find(qn("w:tcBorders"))
            if borders is None:
                borders = OxmlElement("w:tcBorders")
                properties.append(borders)
            for edge in ["top", "left", "bottom", "right", "insideH", "insideV"]:
                border = borders.find(qn(f"w:{edge}"))
                if border is None:
                    border = OxmlElement(f"w:{edge}")
                    borders.append(border)
                border.set(qn("w:val"), "single")
                border.set(qn("w:sz"), "4")
                border.set(qn("w:color"), "D9D9D9")
            if row_index == 0:
                shade_cell(cell, SADC_BLUE)
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs:
                        run.bold = True
                        run.font.color.rgb = RGBColor(255, 255, 255)


def add_sadc_cover(document, proposal, profile):
    """Apply the SADC template's navy-and-white title treatment to the proposal cover."""
    cover = document.add_table(rows=1, cols=1)
    apply_table_grid_style(document, cover)
    cell = cover.cell(0, 0)
    shade_cell(cell, SADC_BLUE)
    title = cell.paragraphs[0]
    title.alignment = 1
    run = title.add_run("SADC REGIONAL INNOVATION FUNDING PROPOSAL")
    run.bold = True
    run.font.name = "Arial"
    run.font.size = Pt(22)
    run.font.color.rgb = RGBColor(255, 255, 255)
    details = document.add_paragraph()
    details.alignment = 1
    details.add_run(clean(proposal.get("proposal_title")) or f"Funding proposal for {clean(profile.get('innovation_name'))}").bold = True
    prepared_for = document.add_paragraph(f"Prepared for: {proposal_value(proposal.get('funder_name'), 'Funder name', 'Name the intended funding partner.')}")
    prepared_for.alignment = 1
    prepared_date = document.add_paragraph(f"Prepared on: {datetime.now(timezone.utc).strftime('%d %B %Y')}")
    prepared_date.alignment = 1
    document.add_paragraph()


def colour_completion_placeholders(document):
    """Colour only bracketed completion instructions blue, including those in tables."""
    pattern = re.compile(r"(\[TO COMPLETE:.*?\])")

    def apply(paragraph):
        text = paragraph.text
        if "[TO COMPLETE:" not in text:
            return
        paragraph.clear()
        for part in pattern.split(text):
            if not part:
                continue
            run = paragraph.add_run(part)
            if part.startswith("[TO COMPLETE:"):
                run.font.color.rgb = RGBColor.from_string(COMPLETION_BLUE)
                run.bold = True

    def walk_table(table_doc):
        for row in table_doc.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    apply(paragraph)
                for nested in cell.tables:
                    walk_table(nested)

    for paragraph in document.paragraphs:
        apply(paragraph)
    for table_doc in document.tables:
        walk_table(table_doc)


def remove_docx_paragraph(paragraph):
    """Remove a template-guidance paragraph without disturbing the document style."""
    paragraph._element.getparent().remove(paragraph._element)


def walk_docx_paragraphs(document):
    """Yield body and nested-table paragraphs in a Word document."""
    for paragraph in document.paragraphs:
        yield paragraph

    def walk_table(table_doc):
        for row in table_doc.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    yield paragraph
                for nested in cell.tables:
                    yield from walk_table(nested)

    for table_doc in document.tables:
        yield from walk_table(table_doc)


def colour_template_fields(document):
    """Make every unresolved square-bracketed template field visibly blue."""
    pattern = re.compile(r"(\[[^\]]+\])")
    for paragraph in walk_docx_paragraphs(document):
        text = paragraph.text
        if "[" not in text or "]" not in text:
            continue
        paragraph.clear()
        for part in pattern.split(text):
            if not part:
                continue
            run = paragraph.add_run(part)
            if part.startswith("[") and part.endswith("]"):
                run.font.color.rgb = RGBColor.from_string(COMPLETION_BLUE)
                run.bold = True


def prune_product_template_guidance(document):
    """Keep the supplied report body but remove author-only template instructions."""
    body_started = False
    for paragraph in list(document.paragraphs):
        text = clean(paragraph.text)
        if not text:
            continue
        if re.match(r"^\d+\.\s", text) or text in {"Cover information", "Innovation and country", "The six steps", "The situation"} or text.startswith("[A single sentence"):
            body_started = True
        if body_started:
            continue
        if (
            text.startswith("TEMPLATE T")
            or text == "How to use this template"
            or text.startswith("•")
            or text.startswith("Write so that")
        ):
            remove_docx_paragraph(paragraph)


def product_template_document(product_code):
    """Load a supplied submission-product template from its deployed asset."""
    _, filename = SUBMISSION_PRODUCT_TEMPLATES[product_code]
    if not SUBMISSION_PRODUCT_TEMPLATE_ARCHIVE.exists():
        raise FileNotFoundError("The submission-product template archive is not available in this deployment.")
    encoded = re.sub(r"\s+", "", SUBMISSION_PRODUCT_TEMPLATE_ARCHIVE.read_text(encoding="utf-8"))
    encoded += "=" * (-len(encoded) % 4)
    with zipfile.ZipFile(BytesIO(base64.b64decode(encoded))) as archive:
        return Document(BytesIO(archive.read(filename)))


def profile_value(profile, *keys):
    for key in keys:
        value = clean(profile.get(key))
        if yes(value):
            return value
    return ""


def selected_innovation_record(matrix, profile):
    """Return the selected portfolio row so the product remains innovation-specific."""
    innovation = profile_value(profile, "innovation_name", "name")
    portfolio = table(matrix, "06_Portfolio")
    if innovation and "Innovation" in portfolio.columns:
        selected = portfolio.loc[portfolio["Innovation"].astype(str).str.strip().str.casefold().eq(innovation.casefold())]
        if not selected.empty:
            return selected.iloc[0].to_dict()
    return {}


def replace_template_values(document, replacements):
    """Populate only sourced fields and retain all other template requirements visibly."""
    for paragraph in walk_docx_paragraphs(document):
        for run in paragraph.runs:
            for marker, value in replacements.items():
                if marker in run.text:
                    run.text = run.text.replace(marker, value)


def product_filename(product_code, innovation):
    if product_code in REGIONAL_PRODUCTS:
        return f"ARC_D4_{product_code}_{SUBMISSION_PRODUCT_TEMPLATES[product_code][1]}"
    safe = re.sub(r"[^A-Za-z0-9]+", "_", innovation).strip("_") or "innovation"
    return f"ARC_D4_{product_code}_{safe}.docx"


def apply_sadc_letterhead(document):
    """Use the supplied Secretariat bands on every page of every product."""
    for asset in (SADC_HEADER_IMAGE, SADC_FOOTER_IMAGE):
        if not asset.is_file():
            raise FileNotFoundError(f"SADC branding image is missing: {asset.name}")
    document.settings.odd_and_even_pages_header_footer = False
    for section in document.sections:
        section.header.is_linked_to_previous = False
        section.footer.is_linked_to_previous = False
        section.different_first_page_header_footer = False
        width = section.page_width - section.left_margin - section.right_margin
        available_width_inches = width / Inches(1)
        header_clearance = Inches(section.header_distance.inches + available_width_inches * SADC_HEADER_ASPECT + 0.12)
        footer_clearance = Inches(section.footer_distance.inches + available_width_inches * SADC_FOOTER_ASPECT + 0.12)
        section.top_margin = max(section.top_margin, header_clearance)
        section.bottom_margin = max(section.bottom_margin, footer_clearance)
        for part, asset in ((section.header, SADC_HEADER_IMAGE), (section.footer, SADC_FOOTER_IMAGE)):
            for child in list(part._element):
                part._element.remove(child)
            paragraph = part.add_paragraph()
            paragraph.paragraph_format.space_after = Pt(0)
            paragraph.paragraph_format.space_before = Pt(0)
            paragraph.add_run().add_picture(str(asset), width=width)


def brand_submission_product(content):
    document = Document(BytesIO(content))
    apply_sadc_letterhead(document)
    output = BytesIO()
    document.save(output)
    return output.getvalue()


def build_submission_product_docx(matrix, profile, product_code):
    """Compile a supplied product template for the currently selected innovation."""
    product_name, _ = SUBMISSION_PRODUCT_TEMPLATES[product_code]
    document = product_template_document(product_code)
    prune_product_template_guidance(document)
    innovation = profile_value(profile, "innovation_name", "name") or proposal_placeholder("Selected innovation", "Select an innovation before downloading this product.")
    description = profile_value(profile, "description", "innovation_description") or proposal_placeholder("Innovation description", "Add the selected innovation's description in Workstream D.")
    innovation_url = profile_value(profile, "innovation_url", "url", "source_url") or proposal_placeholder("Innovation URL", "Add an authoritative source or innovation record URL.")
    record = selected_innovation_record(matrix, profile)
    ipi = clean(record.get("IPI v2.0 (computed)")) or proposal_placeholder("IPI score", "Confirm the controlled portfolio score.")
    confidence = clean(record.get("Confidence")) or proposal_placeholder("Evidence confidence", "Record the supporting evidence confidence.")
    context = document.add_paragraph()
    context.add_run("Innovation-specific controlled product").bold = True
    context.add_run(f" | {product_code} {product_name}")
    details = document.add_table(rows=1, cols=2)
    details.cell(0, 0).text = "Selected innovation record"
    details.cell(0, 1).text = "Entry"
    for label, value in [
        ("Innovation", innovation),
        ("Innovation description", description),
        ("Innovation URL", innovation_url),
        ("Innovation Priority Index", ipi),
        ("Evidence confidence", confidence),
    ]:
        cells = details.add_row().cells
        cells[0].text = label
        cells[1].text = value
    format_proposal_table(details)
    first = next((paragraph for paragraph in document.paragraphs if clean(paragraph.text)), None)
    if first is not None:
        first._p.addnext(details._tbl)
        first._p.addnext(context._p)
    replacements = {
        "[Innovation]": innovation,
        "[Title]": f"{innovation} - {product_name}",
        "[Description]": description,
        "[Summary]": description,
    }
    replace_template_values(document, replacements)
    colour_template_fields(document)
    apply_sadc_letterhead(document)
    buffer = BytesIO()
    document.save(buffer)
    return buffer.getvalue()


@st.cache_data(show_spinner=False)
def template_population_kit_files():
    """Read the final SADC template pack and its supplied population routines."""
    pack_parts = [part.read_text(encoding="utf-8") for part in SADC_TEMPLATE_PACK_PARTS if part.exists()]
    if pack_parts:
        encoded = "".join(pack_parts)
    elif TEMPLATE_POPULATION_KIT.exists():
        encoded = TEMPLATE_POPULATION_KIT.read_text(encoding="utf-8")
    else:
        raise FileNotFoundError("The final SADC template population kit is not available in this deployment.")
    encoded = re.sub(r"\s+", "", encoded)
    encoded += "=" * (-len(encoded) % 4)
    with zipfile.ZipFile(BytesIO(base64.b64decode(encoded))) as archive:
        return {name: archive.read(name) for name in archive.namelist()}


@st.cache_resource(show_spinner=False)
def template_populator(script_name, script_text):
    """Load the reviewed population routine supplied with the D2/D3 kit."""
    module = ModuleType(f"arc_d4_{script_name.replace('.', '_')}")
    module.__file__ = script_name
    exec(compile(script_text, script_name, "exec"), module.__dict__)
    return module


def population_innovation_number(populator, pack, matrix, profile):
    record = selected_innovation_record(matrix, profile)
    number = record.get("#") or record.get("No.") or record.get("Number")
    try:
        return int(float(number))
    except (TypeError, ValueError):
        pass
    selected_name = profile_value(profile, "innovation_name", "name")
    for number in pack.numbers():
        if clean(pack.innovation(number).get("name")).casefold() == selected_name.casefold():
            return number
    return None


def document_contains_unresolved_markers(content):
    document = Document(BytesIO(content))
    text = "\n".join(paragraph.text for paragraph in walk_docx_paragraphs(document))
    return bool(re.search(r"\{[{%]|\[[^\]]+\]", text))


@st.cache_data(show_spinner="Rendering the Word document preview...")
def render_submission_product_preview_pdf(docx_content):
    """Render the generated Word document to PDF so the preview preserves its template and pagination."""
    office = shutil.which("libreoffice") or shutil.which("soffice")
    if not office:
        raise RuntimeError("The document preview service is unavailable. Please refresh after deployment completes.")
    with tempfile.TemporaryDirectory(prefix="arc_d4_preview_") as temporary_directory:
        working_directory = Path(temporary_directory)
        source_path = working_directory / "submission_product.docx"
        source_path.write_bytes(docx_content)
        profile_directory = working_directory / "office_profile"
        profile_directory.mkdir()
        result = subprocess.run(
            [
                office,
                "--headless",
                f"-env:UserInstallation=file://{profile_directory}",
                "--convert-to",
                "pdf",
                "--outdir",
                str(working_directory),
                str(source_path),
            ],
            capture_output=True,
            text=True,
            timeout=90,
            check=False,
        )
        pdf_path = working_directory / "submission_product.pdf"
        if result.returncode != 0 or not pdf_path.exists():
            details = (result.stderr or result.stdout or "Unknown conversion error").strip()
            raise RuntimeError(f"Could not render the document preview: {details[:300]}")
        return pdf_path.read_bytes()



def p1a_submission_preview_pdf():
    """Read the deployed P1a preview parts on every call so updates are visible."""
    encoded_parts = [
        part.read_text(encoding="utf-8")
        for part in P1A_SUBMISSION_PREVIEW_PARTS
        if part.exists()
    ]
    if len(encoded_parts) != len(P1A_SUBMISSION_PREVIEW_PARTS):
        raise FileNotFoundError("The approved P1a preview is not yet available.")
    return b"".join(
        base64.b64decode(re.sub(r"\s+", "", encoded) + "=" * (-len(re.sub(r"\s+", "", encoded)) % 4))
        for encoded in encoded_parts
    )

def p1b_summary_brief_docx():
    """Reassemble the supplied final P1b programme-wide Word brief."""
    encoded_parts = [part.read_text(encoding="utf-8") for part in P1B_SUMMARY_BRIEF_PARTS if part.exists()]
    if len(encoded_parts) != len(P1B_SUMMARY_BRIEF_PARTS):
        raise FileNotFoundError("The approved P1b summary brief is not available.")
    encoded = re.sub(r"\s+", "", "".join(encoded_parts))
    encoded += "=" * (-len(encoded) % 4)
    return base64.b64decode(encoded)

def corrected_t5_template_docx():
    """Reassemble the corrected final T5 template."""
    encoded_parts = [part.read_text(encoding="utf-8") for part in T5_SUMMARY_BRIEF_FINAL_PARTS if part.exists()]
    if len(encoded_parts) != len(T5_SUMMARY_BRIEF_FINAL_PARTS):
        raise FileNotFoundError("The corrected T5 summary-brief template is not available.")
    encoded = re.sub(r"\s+", "", "".join(encoded_parts))
    encoded += "=" * (-len(encoded) % 4)
    return base64.b64decode(encoded)

def build_filled_submission_product_docx(matrix, profile, product_code):
    """Use the supplied data-driven routine to create a fully populated product."""
    if product_code == "P1a":
        parts = [Path(__file__).parent / f"P1a_Final_Source.part{number:02d}.txt" for number in range(1, 17)]
        if not all(part.exists() for part in parts):
            raise FileNotFoundError("The final P1a programme document is not available.")
        return base64.b64decode("".join(part.read_text(encoding="utf-8").strip() for part in parts))
    if product_code == "P1b":
        return p1b_summary_brief_docx()
    if product_code == "P9":
        # T10 is a transversal action proposal. The dedicated workspace gathers
        # the funder-facing inputs; this product entry opens the same governed build.
        return build_funding_proposal_docx(matrix, profile, {
            "proposal_title": f"Transversal funding proposal: {profile_value(profile, 'innovation_name', 'name') or 'selected innovation'}",
            "funder_name": "Prospective funding partner",
            "funding_window": "To be confirmed with the funding partner",
            "amount_requested": "",
            "country_scope": "Regional",
            "implementation_period": "Five years",
            "co_financing": "",
            "funder_priorities": "",
            "funding_rationale": "",
        })
    files = template_population_kit_files()
    if product_code == "P4":
        # Corrected final T5 template and its supplied population code.
        files["T5_Summary_Brief.docx"] = corrected_t5_template_docx()
        files["T5_Summary_Brief_Final_populate.txt"] = inspect.getsource(t5_population).encode("utf-8")
    product_name, template_name = SUBMISSION_PRODUCT_TEMPLATES[product_code]
    script_name = f"T{product_code[1:]}_{product_name.replace(' ', '_').replace('-', '_')}_populate.txt"
    # The supplied filenames use the exact names below; this explicit mapping
    # avoids relying on a display label when selecting source code.
    script_names = {
        "P1a": "T1_Regional_Programme_Document_populate.txt",
        "P1b": "T5_Summary_Brief_populate.txt",
        "P2": "T2_Project_Concept_Note_populate.txt",
        "P3": "T3_Implementation_Plan_populate.txt",
        "P4": "T5_Summary_Brief_Final_populate.txt",
        "P5": "T6_Member_State_Adoption_Plan_populate.txt",
        "P6": "T7_Public_Warning_Communication_Plan_populate.txt",
        "P7": "T8_Terms_of_Reference_populate.txt",
        "P8": "T9_Completeness_Annex_populate.txt",
    }
    if template_name not in files or script_names.get(product_code) not in files or "ARC_D4_Automation_Matrix.xlsx" not in files:
        raise FileNotFoundError(f"The supplied {product_code} template, population code or matrix is missing from the kit.")
    populator = template_populator(script_names[product_code], files[script_names[product_code]].decode("utf-8"))
    pack = populator.DataPack(BytesIO(files["ARC_D4_Automation_Matrix.xlsx"]))
    context_builder = populator.build_context
    parameters = list(inspect.signature(context_builder).parameters)
    if len(parameters) == 1:
        context = context_builder(pack)
    else:
        number = population_innovation_number(populator, pack, matrix, profile)
        if number is None:
            raise ValueError("The selected innovation is not yet in the controlled portfolio. Add it to the governed matrix before generating the fully populated product.")
        context = context_builder(pack, number)
    with tempfile.NamedTemporaryFile(suffix=".docx", delete=False) as source:
        source.write(files[template_name])
        source_path = Path(source.name)
    try:
        document = DocxTemplate(str(source_path))
        document.render(context, autoescape=True)
        output = BytesIO()
        document.save(output)
        content = output.getvalue()
    finally:
        source_path.unlink(missing_ok=True)
    if document_contains_unresolved_markers(content):
        raise ValueError(f"{product_code} still contains an unresolved template marker. Complete the governed source record and regenerate.")
    # Keep the template's own header and footer intact.
    return content


def proposal_value(value, item, action):
    return clean(value) if yes(value) else proposal_placeholder(item, action)


def proposal_cost_range(low, high, item, action):
    if float(low or 0) > 0 or float(high or 0) > 0:
        return f"{proposal_money(low)} - {proposal_money(high)}"
    return proposal_placeholder(item, action)


def proposal_completion_register(matrix, profile, proposal):
    """List the specific evidence still required for an external funding submission."""
    register = []
    required_profile = [
        ("description", "Innovation description", "Explain what the innovation does, intended users and DRM function."),
        ("innovation_type", "Innovation type", "Classify the innovation as Tech, Non-tech or Hybrid."),
        ("lead_institution", "Lead institution", "Name the accountable institution and confirm its mandate."),
        ("delivery_counterpart", "Delivery counterpart", "Name the organisation responsible for delivery."),
        ("recurrent_cost_custodian", "Recurrent-cost custodian", "Confirm the responsible institution, budget line and post-investment arrangements."),
        ("mandate_level", "Mandate level", "Confirm whether the operating mandate is regional, national or last-mile."),
        ("innovation_url", "Evidence or innovation URL", "Attach the source record, technical evidence or authoritative innovation reference."),
    ]
    for field, item, action in required_profile:
        if not yes(profile.get(field)):
            register.append([item, action, "D3 investment-ready profile"])
    proposal_items = [
        ("funder_alignment", "Funder alignment", "State the call, objective, theme or investment priority this proposal addresses."),
        ("problem_statement", "Development problem statement", "State the problem, exposed population, geography and evidence basis."),
        ("expected_results", "Results framework", "Provide indicators, baselines, targets, disaggregation and verification sources."),
    ]
    for field, item, action in proposal_items:
        if not yes(proposal.get(field)):
            register.append([item, action, "Funder-specific proposal"])
    if not cost_analysis_complete(profile):
        register.append([
            "Nationally costed financing case",
            "Complete the Annex R.1 analysis and replace planning bands with national prices, quantities, assumptions and budget narrative.",
            "Cost and value-for-money case",
        ])
    components = table(matrix, "07_IRIP_Components")
    for _, item in components.iterrows():
        number = clean(item.get("#"))
        component = clean(item.get("Component"))
        if number and not yes(profile.get(f"irip_{number}")):
            register.append([
                f"Investment-ready profile component {number}: {component}",
                "Complete the controlled profile evidence and identify the accountable source or decision route.",
                "D3 investment-ready profile",
            ])
    criteria = table(matrix, "05_IPI_Criteria")
    if not criteria.empty and "Symbol" in criteria.columns:
        for _, criterion in criteria.iterrows():
            code = clean(criterion.get("Symbol"))
            if code and not yes(profile.get(f"score_{code}")):
                register.append([
                    f"IPI determination {code}",
                    "Record a supported 0-10 score through the authorised determination session; do not replace a pending score with zero or a fabricated value.",
                    "D2/D3 evidence record",
                ])
    return register


def proposal_filename(value):
    safe = "".join(character if character.isalnum() else "_" for character in clean(value))
    return (safe.strip("_") or "innovation")[:80] + "_funding_proposal.docx"


def proposal_outputs(matrix):
    """Return every governed programme output in a presentable, schema-tolerant form."""
    products = table(matrix, "11_Output_Products")
    if products.empty:
        return []
    identifier = next((column for column in ["Product", "Product ID", "ID"] if column in products.columns), products.columns[0])
    name = next((column for column in ["Name", "Output", "Product name"] if column in products.columns), None)
    purpose = next((column for column in ["Purpose", "Use", "Description", "What it does"] if column in products.columns), None)
    records = []
    for _, row in products.iterrows():
        records.append({
            "id": clean(row.get(identifier)),
            "name": clean(row.get(name)) if name else "",
            "purpose": clean(row.get(purpose)) if purpose else "",
        })
    return records


def add_proposal_table(document, headings, rows, widths=None):
    table_doc = document.add_table(rows=1, cols=len(headings))
    apply_table_grid_style(document, table_doc)
    header = table_doc.rows[0].cells
    for index, heading in enumerate(headings):
        header[index].text = clean(heading)
        for run in header[index].paragraphs[0].runs:
            run.bold = True
    for row in rows:
        cells = table_doc.add_row().cells
        for index, value in enumerate(row):
            cells[index].text = clean(value)
    for row in table_doc.rows:
        properties = row._tr.get_or_add_trPr()
        cant_split = OxmlElement("w:cantSplit")
        properties.append(cant_split)
    if widths:
        for row in table_doc.rows:
            for index, width in enumerate(widths):
                row.cells[index].width = Inches(width)
    format_proposal_table(table_doc)
    document.add_paragraph()


def build_funding_proposal_docx(matrix, profile, proposal):
    """Compile a transparent, funder-specific proposal from the governed record."""
    document = sadc_proposal_document()
    section = document.sections[0]
    section.top_margin = Inches(1.55)
    section.bottom_margin = Inches(0.65)
    section.left_margin = Inches(0.75)
    section.right_margin = Inches(0.75)
    normal = document.styles["Normal"]
    normal.font.name = "Arial"
    normal.font.size = Pt(11)
    for style_name in ["Title", "Heading 1", "Heading 2"]:
        style = document.styles[style_name]
        style.font.name = "Arial"
        style.font.color.rgb = RGBColor(0, 0, 0)
    title_properties = document.styles["Title"]._element.get_or_add_pPr()
    title_border = title_properties.find(qn("w:pBdr"))
    if title_border is not None:
        title_properties.remove(title_border)

    name = clean(profile.get("innovation_name")) or "Selected innovation"
    funder = clean(proposal.get("funder_name")) or "Prospective funding partner"
    scope = proposal_value(
        proposal.get("implementation_scope"),
        "Implementation geography and scope",
        "State the Member State, regional scope, target areas and intended beneficiary coverage.",
    )
    duration = int(proposal.get("duration_months") or 0)
    description = clean(profile.get("description")) or clean(proposal.get("innovation_summary"))
    if not description:
        description = proposal_placeholder(
            "Innovation description",
            "Describe the solution, intended users, DRM function and evidence of need.",
        )
    outputs = proposal_outputs(matrix)

    add_sadc_cover(document, proposal, profile)
    document.add_paragraph("ARC D4 Programme innovation-specific financing proposition")
    document.add_paragraph(
        "Final controlled proposal for funder submission. Square-bracketed TO COMPLETE entries identify information that must be confirmed before external submission. "
        "Amounts are planning estimates unless national pricing is attached."
    )
    document.add_page_break()

    document.add_heading("1. Executive summary", level=1)
    request = proposal_money(proposal.get("requested_amount"))
    instrument = clean(proposal.get("funding_instrument")) or "Grant or financing instrument to be agreed"
    document.add_paragraph(
        f"This proposal requests {request} from {funder} through a {instrument.lower()} to support {name} "
        f"over {duration or 'an agreed'} month implementation period in {scope}. {description}"
    )
    document.add_paragraph(
        proposal_value(
            proposal.get("funder_alignment"),
            "Funder alignment",
            "State the funder call, strategic objective, thematic window and eligibility link.",
        )
    )

    document.add_heading("2. Innovation, problem and proposed response", level=1)
    document.add_heading("Innovation profile", level=2)
    add_proposal_table(document, ["Field", "Controlled record"], [
        ["Innovation", name],
        ["Innovation type", proposal_value(profile.get("innovation_type"), "Innovation type", "Classify as Tech, Non-tech or Hybrid.")],
        ["Implementation scope", scope],
        ["Lead institution", proposal_value(profile.get("lead_institution"), "Lead institution", "Name the accountable institution and confirm its authority.")],
        ["Delivery counterpart", proposal_value(profile.get("delivery_counterpart"), "Delivery counterpart", "Name the implementing organisation and delivery role.")],
        ["Mandate level", proposal_value(profile.get("mandate_level"), "Mandate level", "Confirm the regional, national or last-mile operating mandate.")],
        ["Evidence / innovation URL", proposal_value(profile.get("innovation_url"), "Evidence or innovation URL", "Attach an authoritative source, technical record or evidence link.")],
    ], widths=[1.8, 5.6])
    document.add_heading("Development challenge and response", level=2)
    document.add_paragraph(
        proposal_value(
            proposal.get("problem_statement"),
            "Development problem statement",
            "State the priority DRM problem, affected populations, geography, gender and inclusion implications, and evidence basis.",
        )
    )
    document.add_paragraph(
        "The proposed response is to operationalise the selected innovation through the governed D2/D3 pathway: evidence-led prioritisation, an investment-ready profile, cost analysis, accountable delivery arrangements, safeguards and results tracking."
    )

    document.add_heading("3. Programme outputs and deliverables", level=1)
    document.add_paragraph(
        "The following ARC D4 outputs will be made available to the funder as the programme evidence, design and delivery package for this innovation. They are programme outputs; any national adoption or implementation decision remains with the responsible institution."
    )
    output_rows = [[item["id"], item["name"] or "Governed output", item["purpose"] or "See controlled matrix definition"] for item in outputs]
    if output_rows:
        add_proposal_table(document, ["Output", "Deliverable", "Contribution to the proposal"], output_rows, widths=[0.8, 2.6, 4.0])
    else:
        document.add_paragraph(proposal_placeholder("ARC D4 output-product register", "Attach the controlled output-product register before submission."))

    document.add_heading("4. Delivery approach, governance and timeline", level=1)
    document.add_paragraph(
        "Delivery will follow the D3 implementation pathway, with the lead institution accountable for the innovation record, the delivery counterpart responsible for field execution, and the recurrent-cost custodian responsible for post-investment operating arrangements."
    )
    add_proposal_table(document, ["Period", "Indicative milestone", "Accountability"], [
        ["Months 1–3", "Inception, national-price validation, delivery planning and safeguards confirmation", proposal_value(profile.get("lead_institution"), "Lead institution", "Confirm accountable lead.")],
        ["Months 4–" + str(duration or 12), "Implementation, technical support, output production and results monitoring", proposal_value(profile.get("delivery_counterpart"), "Delivery counterpart", "Confirm implementing organisation.")],
        ["Close-out", "Handover, recurrent-cost confirmation, learning and funder reporting", proposal_value(profile.get("recurrent_cost_custodian"), "Recurrent-cost custodian", "Confirm institutional ownership and budget route.")],
    ], widths=[1.2, 4.4, 1.8])

    document.add_heading("5. Financing request, cost and value for money", level=1)
    setup_low = profile.get("cost_setup_low")
    setup_high = profile.get("cost_setup_high")
    recurrent_low = profile.get("cost_recurrent_low")
    recurrent_high = profile.get("cost_recurrent_high")
    add_proposal_table(document, ["Cost element", "Planning range / treatment", "Evidence basis"], [
        ["Funding request", request, clean(proposal.get("funding_instrument")) or "To be agreed"],
        ["Set-up investment", proposal_cost_range(setup_low, setup_high, "Set-up investment", "Provide national quantities, unit rates and cost assumptions."), proposal_value(profile.get("cost_estimate_class"), "Cost estimate class", "Identify whether this is a national price estimate or costed financing proposal.")],
        ["Annual recurrent cost", proposal_cost_range(recurrent_low, recurrent_high, "Annual recurrent cost", "Provide lifecycle operating costs, cost unit and responsible custodian."), proposal_value(profile.get("cost_confidence"), "Cost confidence", "Record the confidence basis for the estimate.")],
        ["Cost basis", proposal_value(profile.get("cost_basis"), "Cost basis", "Provide source, price date, quantities, assumptions and currency."), proposal_value(profile.get("cost_archetype"), "Cost archetype", "Select the relevant cost archetype.")],
    ], widths=[1.6, 3.2, 2.6])
    document.add_paragraph(
        proposal_value(
            profile.get("cost_rationale"),
            "Cost and value-for-money rationale",
            "Explain why the selected solution represents value for money and complete national-price validation.",
        )
    )
    document.add_paragraph(
        "Value for money will be assessed through the defined delivery outputs, implementation feasibility, recurrent-cost ownership, targeted risk-reduction contribution and transparent monitoring evidence."
    )

    document.add_heading("6. Results, safeguards and sustainability", level=1)
    document.add_paragraph(
        proposal_value(
            proposal.get("expected_results"),
            "Results framework",
            "State indicators, baselines, targets, disaggregation, verification sources and reporting frequency.",
        )
    )
    document.add_paragraph(
        "The proposal will apply the ARC D4 safeguards and inclusion approach, including gender, equity and social inclusion responsiveness, accessibility, feedback arrangements and non-digital continuity where relevant."
    )
    document.add_paragraph(
        f"Sustainability depends on the named recurrent-cost custodian ({proposal_value(profile.get('recurrent_cost_custodian'), 'Recurrent-cost custodian', 'Confirm the responsible institution, budget line and post-investment operating arrangement.')}), national ownership, institutional mandate and an agreed operating budget or financing route."
    )

    document.add_heading("7. Key risks and mitigation", level=1)
    add_proposal_table(document, ["Risk", "Mitigation / decision required"], [
        ["National price or scope differs from comparator", "Validate the design and costs with the accountable national institution before contracting or disbursement."],
        ["No confirmed recurrent-cost arrangement", "Secure a named custodian and operating-cost decision as a condition of scale-up."],
        ["Evidence or delivery data incomplete", "Use the controlled matrix and verification route; do not present unverified claims as results."],
        ["Local adoption conditions change", "Retain the Member State decision right and update the implementation plan through the authorised focal point."],
    ], widths=[2.6, 4.8])

    document.add_heading("8. Proposal completion register", level=1)
    completion_rows = proposal_completion_register(matrix, profile, proposal)
    if completion_rows:
        document.add_paragraph(
            "The following items are incomplete in the controlled record. They are intentionally retained as placeholders rather than being inferred or fabricated. "
            "They must be resolved through the stated evidence or decision route before external submission."
        )
        add_proposal_table(
            document,
            ["Information still required", "Required completion action", "Controlled route"],
            completion_rows,
            widths=[2.0, 3.8, 1.6],
        )
    else:
        document.add_paragraph(
            "No missing fields were detected in the visible controlled record. Confirm the selected funder's template, eligibility rules, national pricing and institutional approvals before external submission."
        )

    document.add_heading("9. Attachments for the funder", level=1)
    for item in [
        "Innovation Priority Index and D2/D3 evidence record",
        "Investment-ready innovation profile and supporting evidence links",
        "Annex R.1 comparative cost analysis and nationally costed proposal when available",
        "Implementation plan, results framework, risk register and safeguards record",
        "ARC D4 programme/output-product pack and relevant institutional decision records",
    ]:
        document.add_paragraph("• " + item)
    document.add_paragraph(
        "Submission control: this is the final controlled proposal. It must be used with the funder's eligibility requirements, approved national pricing, institutional authority and the final signed delivery arrangements before external submission."
    )
    colour_completion_placeholders(document)
    # T10 carries the revised SADC header and footer in the supplied template.
    buffer = BytesIO()
    document.save(buffer)
    return buffer.getvalue()


def build_t10_transversal_funding_proposal_legacy(matrix, profile):
    """Populate the supplied T10 template from the selected governed innovation."""
    if not all(path.exists() for path in T10_TRANSVERSAL_FUNDING_TEMPLATE_PARTS):
        raise FileNotFoundError("The packaged T10 Transversal Funding Proposal template is not available.")

    name = clean(profile.get("innovation_name")) or "Selected innovation"
    def value(field, item, action):
        return proposal_value(profile.get(field), item, action)

    outputs = proposal_outputs(matrix)
    total = proposal_cost_range(
        profile.get("cost_setup_low"), profile.get("cost_setup_high"),
        "Total action cost", "Confirm the costed action budget using Annex R.1 and national pricing.",
    )
    recurrent = proposal_cost_range(
        profile.get("cost_recurrent_low"), profile.get("cost_recurrent_high"),
        "Recurrent cost", "Confirm the recurrent operating cost, budget line and accountable custodian.",
    )
    output_rows = outputs or [{"id": "ARC D4", "name": "Governed delivery package", "purpose": "Provide the controlled programme evidence and implementation package."}]
    context = {
        "date": datetime.now(timezone.utc).strftime("%d %B %Y"),
        "act": {
            "title": f"{name} Funding Proposal",
            "subtitle": "Transversal Action under the SADC Regional DRM Innovation Programme",
            "summary": clean(profile.get("description")) or proposal_placeholder("Innovation description", "Describe the solution, intended users, DRM function and evidence of need."),
            "applicant": value("lead_institution", "Applicant institution", "Name the accountable institution and confirm its mandate."),
            "coapplicants": value("delivery_counterpart", "Co-applicants and delivery counterparts", "Name the implementing partners and their delivery roles."),
            "modality": value("mandate_level", "Implementation modality", "Confirm the regional, national or last-mile operating modality."),
            "coverage": value("coverage", "Geographic coverage", "State the participating Member States, target areas and beneficiary coverage."),
            "duration": value("implementation_period", "Implementation duration", "Confirm the delivery period and milestone dates."),
            "sector": "Disaster risk management innovation and resilience",
            "sdgs": "SDG 1, SDG 11, SDG 13 and SDG 17",
            "sendai": "Sendai Framework priorities for understanding risk, governance, investment and preparedness",
            "reference": value("innovation_url", "Evidence or innovation reference", "Provide the authoritative technical or evidence source."),
            "target_groups": "SADC institutions, Member State DRM authorities and delivery partners",
            "final_beneficiaries": "Communities and institutions exposed to disaster risk",
            "reach": proposal_placeholder("Beneficiary reach", "Confirm the quantified direct and indirect beneficiary estimate."),
            "beneficiary_note": "The Action will strengthen accountable DRM institutions and improve the usability of risk-reduction and preparedness measures for affected communities.",
        },
        "rel": {
            "context": clean(profile.get("description")) or proposal_placeholder("Context and problem analysis", "Provide the evidence-led DRM problem statement and baseline."),
            "needs_intro": "The following needs and constraints are drawn from the selected innovation profile and the governed D2/D3 delivery pathway.",
            "transversal": "The Action is transversal because it connects evidence, delivery institutions, financing, safeguards, learning and adoption arrangements across the regional innovation programme.",
            "complementarity": "Implementation will align with existing SADC, Member State and partner programmes; duplication is avoided through accountable institutions, shared reporting and the governed product register.",
            "needs": [{"need": "Investment-ready delivery arrangements", "evidence": value("lead_institution", "Institutional evidence", "Name the accountable institution."), "consequence": "Implementation cannot proceed to financing commitment without confirmed ownership."}],
            "alignment": [{"name": "SADC DRM and resilience priorities", "how": "The Action strengthens evidence-led innovation, institutional capacity, preparedness and resilient development."}, {"name": "Sendai Framework", "how": "The Action supports risk understanding, governance, investment and preparedness."}],
        },
        "logic": {
            "overall": "Strengthen disaster resilience through accountable, evidence-led innovation delivery.",
            "specific": f"Operationalise {name} through a costed, governed and sustainable implementation pathway.",
            "outputs_short": "; ".join(str(row.get("name") or row.get("id")) for row in output_rows[:4]),
            "toc": "If the governed innovation is financed, delivered through accountable institutions and supported by recurrent-cost arrangements, it can contribute to sustained DRM outcomes.",
            "outputs": [{"ref": str(row.get("id") or "Output"), "statement": str(row.get("name") or "Governed output"), "activities": str(row.get("purpose") or "Prepare, deliver, monitor and hand over the output.")} for row in output_rows],
            "matrix": [{"level": "Outcome", "result": "Innovation operationalised through an accountable delivery pathway", "indicator": "Delivery milestones achieved and evidence recorded", "verification": "Governed programme records and implementation reports", "assumption": "Institutions maintain the agreed delivery and financing commitments"}],
        },
        "incl": {"rows": [{"group": "Women, persons with disabilities and marginalised groups", "provision": "Inclusion and safeguarding are required in the delivery pathway", "action": "Confirm accessible participation, safeguarding and feedback arrangements before implementation."}]},
        "impl": {
            "modality": value("mandate_level", "Implementation modality", "Confirm the operating mandate and delivery authority."),
            "partners": [{"partner": value("lead_institution", "Lead institution", "Name the accountable institution."), "role": "Accountable lead and governance", "basis": "Governed innovation profile"}, {"partner": value("delivery_counterpart", "Delivery counterpart", "Name the delivery partner."), "role": "Implementation support", "basis": "Delivery arrangement to be confirmed"}],
            "workplan": [{"period": "Inception", "focus": "Confirm governance, scope, costing and safeguards", "outputs": "Mobilisation and delivery plan", "milestone": "Approved inception record"}, {"period": "Implementation", "focus": "Deliver the governed innovation outputs", "outputs": "; ".join(str(row.get("id")) for row in output_rows), "milestone": "Milestone evidence accepted"}],
            "monitoring": [{"level": "Output and outcome", "what": "Delivery milestones, results, safeguards and recurrent-cost transition", "by": "Accountable institution and delivery counterpart", "freq": "Quarterly"}],
            "mel": "Monitoring, evaluation, reporting and learning will use the governed output register, milestone evidence, risk log and periodic delivery reporting.",
            "risks": [{"risk": "Institutional or financing decision is delayed", "rating": "Medium", "owner": value("lead_institution", "Risk owner", "Name the accountable institution."), "mitigation": "Confirm decision rights, financing route and escalation path at inception."}],
        },
        "cross": {
            "intro": "The Action will apply inclusion, safeguarding, environmental and social risk management, transparent governance, accessibility and non-digital continuity requirements.",
            "commitments": [
                {"item": "Inclusion and safeguarding", "how": "Apply the governed inclusion and safeguarding requirements in implementation and monitoring."},
                {"item": "Environmental and social responsibility", "how": "Screen delivery actions and record mitigations before implementation."},
            ],
        },
        "sus": {
            "intro": "Sustainability is designed through accountable institutional ownership, recurrent-cost transition, capacity transfer and documented handover.",
            "institutional": value("lead_institution", "Institutional sustainability", "Confirm the accountable institution, mandate and decision rights."),
            "financial": value("recurrent_cost_custodian", "Financial sustainability", "Confirm the recurrent-cost custodian and budget line."),
            "exit": "Capacity transfer, documented handover, evidence retention and a recurrent-cost transition review will precede programme exit.",
            "transition": [
                {"phase": "Implementation", "who": value("delivery_counterpart", "Delivery counterpart", "Name the implementing organisation."), "condition": "Milestone evidence and accountable handover arrangements are accepted."},
                {"phase": "Sustained operation", "who": value("recurrent_cost_custodian", "Recurrent-cost custodian", "Name the responsible budget holder."), "condition": "A confirmed budget and institutional operating arrangement is in place."},
            ],
        },
        "budget": {
            "total_action": total, "requested": total, "cofinancing": proposal_placeholder("Co-financing", "Confirm cash and in-kind contributions with the participating institutions."),
            "basis": value("cost_basis", "Cost basis", "Attach the Annex R.1 comparator or nationally priced basis."),
            "direct": [{"ref": "1", "desc": "Implementation and delivery", "unit": "Costed delivery package", "amount": total, "share": "To be confirmed"}, {"ref": "2", "desc": "Recurrent operation and sustainability", "unit": "Annual operating requirement", "amount": recurrent, "share": "To be confirmed"}],
            "by_output": [{"ref": str(row.get("id") or "Output"), "desc": str(row.get("name") or "Governed output"), "amount": "To be costed", "share": "To be confirmed"} for row in output_rows],
            "governance": [{"item": "Programme governance and reporting", "covers": "Accountable coordination, assurance and reporting", "amount": "To be costed"}],
            "governance_note": "Governance costs will be confirmed against the approved delivery structure and funder rules.",
            "contingency_note": "A contingency provision, if allowed by the funder, will be confirmed after national pricing and risk review.",
            "summary": [{"ref": "A", "line": "Direct implementation and delivery", "amount": total, "note": "Indicative until national pricing is attached"}, {"ref": "B", "line": "Recurrent operation and transition", "amount": recurrent, "note": "Confirm custodian and budget line"}],
            "cofin": [{"source": value("lead_institution", "Institutional contribution", "Confirm the institutional contribution."), "nature": "Institutional, staffing or in-kind contribution", "value": "To be confirmed"}],
            "vfm": value("cost_rationale", "Value for money rationale", "Explain efficiency, effectiveness, sustainability and cost-benefit basis."),
        },
        "vis": {"text": "Communication and visibility will recognise the funding partner and SADC programme in accordance with approved visibility requirements, safeguarding obligations and institutional protocols."},
        "annexes": [{"n": "1", "name": "Selected innovation profile and evidence record", "status": "Available from the governed platform"}, {"n": "2", "name": "ARC D4 programme outputs and delivery pathway", "status": "Available from the governed platform"}, {"n": "3", "name": "Cost analysis and national pricing basis", "status": "To be completed or confirmed"}],
        "decl": {"text": "This proposal is generated from the controlled innovation record. It must be reviewed and approved by the accountable institution before external submission.", "prepared_by": "Academy of Resilience and Continuity", "approved_by": proposal_placeholder("Approving authority", "Insert the authorised institutional approver before submission.")},
    }
    # Reassemble the controlled template from text-safe repository parts and
    # render it directly from memory. This avoids cloud filesystem lifecycle
    # issues while preserving the supplied T10 layout and fields.
    if not all(path.exists() for path in T10_TRANSVERSAL_FUNDING_TEMPLATE_PARTS):
        raise FileNotFoundError("The packaged T10 proposal template parts are not available.")
    template_bytes = base64.b64decode(
        "".join(path.read_text(encoding="utf-8") for path in T10_TRANSVERSAL_FUNDING_TEMPLATE_PARTS)
    )
    template = DocxTemplate(BytesIO(template_bytes))
    template.render(context, autoescape=True)
    rendered = BytesIO()
    template.save(rendered)
    document = Document(BytesIO(rendered.getvalue()))
    colour_completion_placeholders(document)
    output = BytesIO()
    document.save(output)
    return output.getvalue()



def render_t10_transversal_context(context):
    """Render the supplied revised T10 template from a controlled context."""
    if not all(path.exists() for path in T10_TRANSVERSAL_FUNDING_TEMPLATE_PARTS):
        raise FileNotFoundError("The packaged T10 Transversal Funding Proposal template is not available.")
    template_bytes = base64.b64decode(
        "".join(path.read_text(encoding="utf-8") for path in T10_TRANSVERSAL_FUNDING_TEMPLATE_PARTS)
    )
    template = DocxTemplate(BytesIO(template_bytes))
    template.render(context, autoescape=True)
    rendered = BytesIO()
    template.save(rendered)
    document = Document(BytesIO(rendered.getvalue()))
    colour_completion_placeholders(document)
    output = BytesIO()
    document.save(output)
    return output.getvalue()


def build_t10_transversal_funding_proposal(matrix, profile, member_states=8, years=5):
    """Use the supplied T10 D2/D3/cost-matrix logic for a portfolio record.

    New shared innovations are retained through the established individual-record
    generator until they have a governed portfolio number and D2/D3 evidence.
    """
    name = clean(profile.get("innovation_name"))
    portfolio = table(matrix, "06_Portfolio")
    selected = portfolio.loc[portfolio.get("Innovation", pd.Series(dtype=str)).astype(str) == name]
    if selected.empty:
        return build_t10_transversal_funding_proposal_legacy(matrix, profile)

    number = pd.to_numeric(selected.iloc[0].get("#"), errors="coerce")
    if pd.isna(number):
        return build_t10_transversal_funding_proposal_legacy(matrix, profile)

    pack_path = None
    try:
        # The supplied population code deliberately reads the governed source
        # workbook rather than reconstructed app fields.
        with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as source:
            source.write(base64.b64decode(BOOK.read_text()))
            source.flush()
            pack_path = Path(source.name)
        pack = t10_population.DataPack(str(pack_path))
        context = t10_population.build_context(
            pack, [int(number)], int(member_states), int(years)
        )
        return render_t10_transversal_context(context)
    except (SystemExit, KeyError, ValueError, OSError, zipfile.BadZipFile):
        # Preserve the individual proposal route for a matrix that lacks a
        # required D2/D3 sheet or a newly admitted innovation.
        return build_t10_transversal_funding_proposal_legacy(matrix, profile)
    finally:
        if pack_path:
            pack_path.unlink(missing_ok=True)

def show_t10_funding_proposal_workspace(matrix, profile):
    """One-click, innovation-specific T10 funding proposal workspace."""
    name = clean(profile.get("innovation_name")) or "Selected Innovation"
    st.subheader("Individual Funding Proposal")
    st.caption("The proposal is populated from the selected innovation and the governed ARC D4 record using the supplied T10 Transversal Funding Proposal template.")
    request_key = f"t10_proposal_requested_{name}"
    if st.button(f"{name} Funding Proposal", key=f"t10_proposal_button_{name}", type="primary", use_container_width=True):
        # The main action compiles and opens the actual populated proposal immediately.
        st.session_state[request_key] = True
        st.session_state[f"t10_preview_open_{name}"] = True
    if st.session_state.get(request_key):
        try:
            document = build_t10_transversal_funding_proposal(matrix, profile)
            st.success("T10 proposal prepared for the selected innovation.")
            preview, download = st.columns(2)
            with preview:
                if st.button("Preview proposal", key=f"t10_preview_{name}", use_container_width=True):
                    st.session_state[f"t10_preview_open_{name}"] = True
            with download:
                st.download_button("Download proposal", data=document, file_name=proposal_filename(name + "_T10"), mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document", key=f"t10_download_{name}", use_container_width=True)
            if st.session_state.get(f"t10_preview_open_{name}"):
                with st.expander(f"Document preview — {name} Funding Proposal", expanded=True):
                    st.pdf(render_submission_product_preview_pdf(document), height="stretch", key=f"t10_pdf_{name}")
        except Exception as exc:
            st.error(f"The T10 proposal could not be prepared: {exc}")
def show_funding_proposal_workspace(matrix, profile):
    st.subheader("Compile a funding proposal")
    st.caption(
        "Create a funder-specific proposal for the selected innovation. The compiled document includes the innovation record, "
        "ARC D4 outputs, delivery pathway, cost analysis, safeguards, risks and a transparent statement of any information still requiring confirmation."
    )
    outputs = proposal_outputs(matrix)
    st.info(f"This proposal will include all {len(outputs)} governed ARC D4 output product(s) for **{clean(profile.get('innovation_name'))}**.")
    if not cost_analysis_complete(profile):
        st.warning(
            "Cost analysis is incomplete. Complete Annex R.1 and replace comparative bands with national pricing before a financing commitment."
        )
    if not yes(profile.get("description")):
        st.warning("Add an innovation description in Workstream D before external submission; the proposal will otherwise flag this as information still required.")

    left, right = st.columns(2)
    with left:
        title = st.text_input("Proposal title *", value=f"Funding proposal: {clean(profile.get('innovation_name'))}", key="proposal_title")
        funder_name = st.text_input("Funder name *", placeholder="Name of prospective funding partner", key="proposal_funder")
        # Controlled defaults: keep the public proposal workspace focused on
        # information supplied by the user, without exposing extra selectors.
        funder_type = "Grant fund"
        instrument = "Grant"
        requested_amount = st.number_input("Amount requested (USD) *", min_value=0.0, step=10000.0, key="proposal_amount")
    with right:
        scope = st.text_input("Implementation geography / scope *", placeholder="e.g. Regional SADC programme or named Member State", key="proposal_scope")
        duration = st.number_input("Implementation duration (months) *", min_value=1, max_value=120, value=24, step=1, key="proposal_duration")
        st.text_area("Funder priorities and strategic alignment", placeholder="Which funder objective, theme or call does this proposal address?", key="proposal_alignment")
        st.text_area("Development problem statement", placeholder="Describe the need, affected population, gap and evidence basis.", key="proposal_problem")
        st.text_area("Expected results and measures", placeholder="State expected results, indicators, targets and verification sources.", key="proposal_results")

    missing = []
    if not yes(title):
        missing.append("proposal title")
    if not yes(funder_name):
        missing.append("funder name")
    if not yes(scope):
        missing.append("implementation geography / scope")
    if requested_amount <= 0:
        missing.append("amount requested")
    proposal = {
        "proposal_title": title,
        "funder_name": funder_name,
        "funder_type": funder_type,
        "funding_instrument": instrument,
        "requested_amount": requested_amount,
        "implementation_scope": scope,
        "duration_months": duration,
        "funder_alignment": st.session_state.get("proposal_alignment", ""),
        "problem_statement": st.session_state.get("proposal_problem", ""),
        "expected_results": st.session_state.get("proposal_results", ""),
    }
    if missing:
        st.warning("Before compiling, complete: " + ", ".join(missing) + ".")
        return
    document = build_funding_proposal_docx(matrix, profile, proposal)
    st.success("Final funding proposal compiled. Confirm the controlled requirements and attach national pricing and funder-specific evidence before external submission.")
    st.download_button(
        "Download compiled funding proposal (.docx)",
        data=document,
        file_name=proposal_filename(clean(profile.get("innovation_name")) + "_" + funder_name),
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        type="primary",
    )



def show_presentation():
    """Walk through the platform using illustrative content and no programme records."""
    st.caption("Academy of Resilience and Continuity")
    st.title("SADC DRM Innovation Programme")
    with st.expander("Partner sign-in for full access"):
        show_partner_sign_in()
        st.caption("The email link prepares that browser. Once you see the ready message, the PowerPoint link can open the full platform there for up to 24 hours.")
    st.markdown(
        "Explore how the ARC D4 Delivery Platform turns disaster risk management "
        "innovations into programme documents and funding proposals."
    )

    programme, documents, funding = st.tabs(
        ["Programme overview", "Documentation hub", "Funding proposal"]
    )
    with programme:
        st.header("From regional needs to programme delivery")
        evidence, appraisal, delivery = st.columns(3)
        with evidence.container(border=True):
            st.subheader("Identify the need")
            st.write("Review evidence and identify gaps in disaster preparedness and response.")
        with appraisal.container(border=True):
            st.subheader("Assess the innovation")
            st.write("Check the evidence, feasibility and arrangements for adoption.")
        with delivery.container(border=True):
            st.subheader("Plan for delivery")
            st.write("Define responsibilities, implementation steps and the route to financing.")
        st.subheader("Programme-wide outputs")
        for code in ("P1a", "P1b"):
            st.markdown(f"**{code} · {PRODUCT_HUB_META[code][2]}**")
        st.write(
            "The programme document sets out the regional direction. The summary brief "
            "gives decision-makers a shorter account of the programme and its priorities."
        )

    with documents:
        st.header("Individual innovation documents")
        st.caption("Illustrative example · Regional flood early warning")
        descriptions = {
            "P2": "Describe the need for timely flood information, the proposed service and who would use it.",
            "P3": "Set out how to agree data exchange arrangements, test the workflow and run a joint exercise.",
            "P4": "Summarise the decisions and coordination arrangements needed to adopt the service.",
            "P5": "Show how participating Member States could integrate the service into their own procedures.",
            "P6": "Define how flood information could reach warning authorities, responders and communities.",
            "P7": "Specify the scope, deliverables and roles required for implementation support.",
            "P8": "Record the evidence, decisions and approvals needed to complete the package.",
        }
        product = st.selectbox(
            "Explore a document",
            list(descriptions),
            format_func=lambda code: f"{code} · {PRODUCT_HUB_META[code][2]}",
        )
        st.info(descriptions[product])

    with funding:
        st.header("Individual funding proposal")
        st.caption("Illustrative example · Regional flood early warning")
        st.markdown(
            "**Investment case.** Improve regional exchange of flood forecasts and help "
            "participating Member States use them in preparedness and response.\n\n"
            "**Activities.** Agree on data exchange, test the service with participating "
            "institutions and run a joint preparedness exercise.\n\n"
            "**Cost and results.** Estimate set-up and ongoing operating costs and define "
            "how to track the timeliness and use of flood information."
        )

    st.divider()
    st.link_button("Open the working platform", APP_URL)


partner_code = st.query_params.get("code")
if partner_code and "d4_auth_session" not in st.session_state:
    if complete_partner_sign_in(partner_code):
        st.session_state.d4_prepare_after_email = True
    else:
        st.title("ARC D4 partner access")
        st.error("This email link could not be used. It may have expired or already been opened.")
        show_partner_sign_in()
        st.stop()

restore_presentation_browser()
if presentation_view and "d4_auth_session" not in st.session_state:
    show_presentation()
    st.stop()

if st.query_params.get("view") == "partner" and "d4_auth_session" not in st.session_state:
    st.title("ARC D4 partner access")
    show_partner_sign_in()
    st.stop()

auth_sidebar()
signed_in = approval_controls()
is_admin = signed_in and bool(st.session_state.get("d4_is_admin"))

# The login, account-confirmation and access-request controls remain public.
# All controlled programme data, document previews, generated files and downloads
# are withheld until the user has an approved authenticated session.
if not signed_in:
    st.info(
        "Sign in with a confirmed, approved account to access the controlled "
        "programme data, document previews and downloads."
    )
    st.link_button("Open the PowerPoint presentation", f"{APP_URL}?view=presentation")
    st.stop()

try:
    uploaded = None
    if is_admin:
        with st.sidebar:
            st.divider()
            st.subheader("Governed matrix")
            uploaded = st.file_uploader("Replace the governed automation matrix", type="xlsx")
            st.caption("Administrator-only control.")
    matrix = read_matrix(uploaded) if uploaded else default_matrix("matrix-v4-final-sadc-template-pack")
except Exception as exc:
    st.error(f"The automation matrix could not be read: {exc}")
    st.stop()

for key, value in {"selected_stage": "S1", "new_profile": {}, "audit": []}.items():
    st.session_state.setdefault(key, value)

portfolio = table(matrix, "06_Portfolio")
portfolio["Innovation"] = portfolio["Innovation"].astype(str)
shared = []
if signed_in:
    try:
        shared = client().table("d4_innovations").select("innovation_name,innovation_url,innovation_type,d3_profile").order("innovation_name").execute().data or []
    except Exception as exc:
        st.sidebar.warning(f"Shared portfolio unavailable: {exc}")
names = list(dict.fromkeys(portfolio["Innovation"].tolist() + [entry["innovation_name"] for entry in shared]))
def on_innovation_change():
    # A preview and proposal entered for the previous record must not remain active.
    st.session_state.pop("submission_preview_product", None)
    for key in ("proposal_title", "proposal_funder", "proposal_funder_type",
                "proposal_instrument", "proposal_amount", "proposal_scope",
                "proposal_duration", "proposal_alignment", "proposal_problem",
                "proposal_results"):
        st.session_state.pop(key, None)
    # Do not carry a generated proposal or preview into a different innovation.
    for key in list(st.session_state):
        if key.startswith("t10_proposal_requested_") or key.startswith("t10_preview_open_"):
            st.session_state.pop(key, None)


if "active_innovation_name" not in st.session_state:
    st.session_state.active_innovation_name = names[0] if names else ""


def choose_active_innovation(widget_key):
    """Show the shared innovation choice only in innovation-specific tabs."""
    current = st.session_state.active_innovation_name
    if st.session_state.get(widget_key) not in names:
        st.session_state[widget_key] = current

    def activate_choice():
        chosen = st.session_state[widget_key]
        if chosen != st.session_state.active_innovation_name:
            st.session_state.active_innovation_name = chosen
            # Keep the other innovation-specific tab aligned on the same record.
            for related_key in ("innovation_document_selector", "innovation_funding_selector"):
                st.session_state[related_key] = chosen
            on_innovation_change()

    return st.selectbox(
        "Choose Innovation",
        names,
        key=widget_key,
        on_change=activate_choice,
    )

st.markdown(
    """
    <style>
      .arc-platform-title {
        color: #07366e; text-align: center; font-weight: 800;
        font-size: 2rem; margin: .35rem 0 1.1rem;
      }
      .st-key-innovation_document_selector label, .st-key-innovation_funding_selector label {
        color: #0070c0 !important; font-weight: 800 !important;
        font-size: 1.08rem !important;
      }
      .st-key-innovation_document_selector [data-baseweb="select"] > div, .st-key-innovation_funding_selector [data-baseweb="select"] > div {
        border: 2px solid #0070c0 !important;
        border-radius: 9px !important;
        box-shadow: none !important;
      }
    </style>
    <div class="arc-platform-title">Innovation Digital Platform</div>
    """,
    unsafe_allow_html=True,
)
# P1a/P1b are programme-wide documents.  An innovation is selected only in
# the two innovation-specific tabs below.
selected_name = st.session_state.active_innovation_name

saved = next((entry for entry in shared if entry["innovation_name"] == selected_name), {})
profile = dict(saved.get("d3_profile") or {})
# The selector is authoritative even if a stored profile has a stale name.
profile["innovation_name"] = selected_name
profile.setdefault("innovation_url", saved.get("innovation_url", ""))
profile.setdefault("innovation_type", saved.get("innovation_type", ""))
selected_portfolio = portfolio.loc[portfolio["Innovation"].astype(str) == selected_name]
if not selected_portfolio.empty:
    source_scores = selected_portfolio.iloc[0]
    apply_portfolio_cost_defaults(profile, source_scores)
    for symbol in table(matrix, "05_IPI_Criteria").get("Symbol", pd.Series(dtype=str)).dropna().astype(str):
        source_value = source_scores.get(symbol)
        if pd.notna(source_value) and yes(source_value):
            profile.setdefault(f"score_{symbol}", float(source_value))

def _normalise_country(value):
    return re.sub(r"[^a-z]", "", clean(value).lower())


def _country_aliases():
    aliases = {}
    for entry in SADC_SCOPE_LOCATIONS:
        aliases[_normalise_country(entry["Member State"])] = entry["Member State"]
    aliases.update({
        "ago": "Angola", "ang": "Angola",
        "bwa": "Botswana", "bot": "Botswana",
        "com": "Comoros", "cod": "Democratic Republic of the Congo",
        "drc": "Democratic Republic of the Congo",
        "drcongo": "Democratic Republic of the Congo",
        "democraticrepublicofthecongo": "Democratic Republic of the Congo",
        "swz": "Eswatini", "esw": "Eswatini", "swaziland": "Eswatini",
        "lso": "Lesotho", "mdg": "Madagascar", "mwi": "Malawi",
        "mus": "Mauritius", "moz": "Mozambique", "nam": "Namibia",
        "syc": "Seychelles", "zaf": "South Africa",
        "tza": "Tanzania", "unitedrepublicoftanzania": "Tanzania",
        "zmb": "Zambia", "zwe": "Zimbabwe",
    })
    return aliases


def _countries_in_text(value):
    text = clean(value)
    if not text:
        return []
    aliases = _country_aliases()
    found = []
    normalised = _normalise_country(text)
    for alias, country in aliases.items():
        if len(alias) >= 3 and alias in normalised:
            found.append(country)
    return list(dict.fromkeys(found))


def _d2_innovation_locations(matrix):
    """Map only the explicit geography recorded in D2 Innovation Profile."""
    profile = table(matrix, "48_D2_Innovation_Profile")
    expected = {"Innovation", "Geography"}
    if profile.empty or not expected.issubset(profile.columns):
        return pd.DataFrame(columns=["Member State", "Innovation", "Geography"])
    rows = []
    for _, record in profile.iterrows():
        geography = clean(record.get("Geography", ""))
        for country in _countries_in_text(geography):
            rows.append({
                "Member State": country,
                "Innovation": clean(record.get("Innovation", "")),
                "Geography": geography,
            })
    return pd.DataFrame(rows)


def _d3_interview_locations(matrix):
    """Map D3 evidence-provenance, not physical field-research sites."""
    determinations = table(matrix, "44_GRS_Determinations")
    if determinations.empty or "Source interviews" not in determinations.columns:
        return pd.DataFrame(columns=["Member State", "Interview references"])
    rows = []
    aliases = _country_aliases()
    for _, record in determinations.iterrows():
        references = clean(record.get("Source interviews", ""))
        for code in re.findall(r"KII-([A-Z]{3})-", references):
            country = aliases.get(code.lower())
            if country:
                rows.append({"Member State": country, "Interview references": references})
    return pd.DataFrame(rows)


def _attach_reference_points(records):
    locations = pd.DataFrame(SADC_SCOPE_LOCATIONS)
    return records.merge(locations, on="Member State", how="left")


def show_gis_scope_map(matrix):
    """Administrator-only D2/D3 evidence and opportunity mapping workspace."""
    st.subheader("D2/D3 Evidence and Opportunity Map")
    st.caption(
        "The map changes by layer using the governed D2 Geography field and D3 source-interview provenance. "
        "It maps evidence geography, not unverified physical research sites."
    )

    map_layer = st.selectbox(
        "Map layer",
        [
            "1. Research and evidence coverage",
            "2. D2 innovation ecosystem",
            "3. D3 gaps and opportunities",
            "4. Stakeholder and consultation coverage",
            "5. Hazard and transboundary opportunity context",
            "6. Governed prioritisation view",
            "7. Programme pipeline view",
        ],
        key="d2_d3_map_layer",
    )
    d2_records = _d2_innovation_locations(matrix)
    d3_interviews = _d3_interview_locations(matrix)
    locations = pd.DataFrame(SADC_SCOPE_LOCATIONS)

    if "D2 innovation ecosystem" in map_layer:
        visible = _attach_reference_points(d2_records)
        title = "D2 innovation geography"
        detail = (visible.groupby(["Member State", "Reference location"], dropna=False)
                  .agg(**{"D2 innovations": ("Innovation", "nunique")})
                  .reset_index())
        description = "Markers appear only where the D2 Innovation Profile contains explicit country geography."
    elif "D3 gaps and opportunities" in map_layer:
        visible = _attach_reference_points(d3_interviews)
        title = "D3 evidence-provenance geography"
        gap_count = len(table(matrix, "15_Gap_Register"))
        detail = (visible.groupby(["Member State", "Reference location"], dropna=False)
                  .agg(**{"D3 source interviews": ("Interview references", "nunique")})
                  .reset_index())
        detail["Regional D3 gap set"] = f"{gap_count} governed gaps"
        description = (
            "D3 gaps are regional rather than assigned to a single country. This layer maps the "
            "countries represented in the D3 coding/interview evidence, alongside the regional gap set."
        )
    elif "Stakeholder and consultation" in map_layer or "Research and evidence" in map_layer:
        visible = locations.copy()
        interview_counts = d3_interviews.groupby("Member State").size() if not d3_interviews.empty else pd.Series(dtype=int)
        visible["D3 interview references"] = visible["Member State"].map(interview_counts).fillna(0).astype(int)
        visible["Evidence status"] = visible.apply(
            lambda row: "Interview coverage" if row["D3 interview references"] else
            D2_D3_RESEARCH_COVERAGE.get(row["Member State"], DEFAULT_RESEARCH_COVERAGE),
            axis=1,
        )
        title = "Research and consultation evidence coverage"
        detail = visible[["Member State", "Reference location", "D3 interview references", "Evidence status"]]
        description = (
            "Interview coverage identifies country-coded D3 source interviews. Literature / structured evidence "
            "review is evidence coverage, not an assertion that consultation occurred in that Member State."
        )
    elif "Hazard and transboundary" in map_layer:
        visible = pd.DataFrame([
            {"Member State": "Great Limpopo TFCA", "Reference location": "Regional reference centroid", "Latitude": -22.35, "Longitude": 31.25},
            {"Member State": "Kavango–Zambezi TFCA (KAZA)", "Reference location": "Regional reference centroid", "Latitude": -17.75, "Longitude": 24.70},
            {"Member State": "Maloti–Drakensberg", "Reference location": "Regional reference centroid", "Latitude": -29.45, "Longitude": 29.30},
        ])
        title = "Transboundary opportunity context"
        detail = visible[["Member State", "Reference location"]]
        description = "Reference centroids only; they are not legal boundaries or hazard footprints."
    else:
        visible = _attach_reference_points(d2_records)
        title = "Governed innovation / programme presentation geography"
        portfolio = table(matrix, "06_Portfolio")
        scores = portfolio[["Innovation", "IPI v2.0 (computed)", "Confidence"]].copy() if not portfolio.empty else pd.DataFrame()
        detail = visible.merge(scores, on="Innovation", how="left")
        detail = detail[["Member State", "Reference location", "Innovation", "IPI v2.0 (computed)", "Confidence"]]
        description = (
            "A governed presentation layer: D2 geographic evidence is displayed with the current matrix "
            "prioritisation fields. It is not a country score and does not infer country-level readiness."
        )

    if visible.empty:
        st.warning("This governed layer has no mappable country-attributed record yet.")
        return

    selected = st.multiselect(
        "Display locations",
        visible["Member State"].dropna().drop_duplicates().tolist(),
        default=visible["Member State"].dropna().drop_duplicates().tolist(),
        key="d2_d3_map_member_states",
    )
    visible = visible.loc[visible["Member State"].isin(selected)].copy()
    detail = detail.loc[detail["Member State"].isin(selected)].copy()
    if visible.empty:
        st.info("Select at least one mapped location.")
        return

    st.markdown(f"**{title}**")
    st.caption(description)
    st.map(
        visible.rename(columns={"Latitude": "lat", "Longitude": "lon"}),
        latitude="lat",
        longitude="lon",
        size=80,
        color="#003E78",
        zoom=3,
        use_container_width=True,
    )
    st.dataframe(detail, hide_index=True, use_container_width=True)
    st.warning(
        "Evidence rule: absent mapped evidence is not proof of absent innovation. "
        "The map reports only what is explicitly attributable in the governed D2/D3 source record."
    )
    st.info(
        "Maps 1–5 are GIS evidence layers. Maps 6–7 are governed scoring/presentation layers. "
        "Calculated outputs remain read-only; new source evidence must be added through the governed matrix."
    )


def render_workspace(workspace):
    if workspace == "Submission-ready report":
        with st.expander("Current stage and open actions", expanded=False):
            show_stage_callout(matrix, st.session_state.selected_stage)
            show_correction_callout(matrix, profile, "Selected innovation: open actions")
    else:
        show_stage_callout(matrix, st.session_state.selected_stage)
        show_correction_callout(matrix, profile, "Selected innovation: open actions")

    if workspace == "Programme command":
        stages = table(matrix, "01_Stages")
        products = readiness_board(matrix)
        pending = portfolio[portfolio["IPI v2.0 (computed)"].astype(str).str.upper().eq("PENDING")].shape[0]
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Portfolio records", len(portfolio))
        c2.metric("IPI determinations pending", pending)
        c3.metric("Ready for submission", int(products.get("Submission", pd.Series(dtype=str)).astype(str).str.strip().str.lower().eq("ready").sum()))
        c4.metric("Current selection", selected_name[:22] + ("…" if len(selected_name) > 22 else ""))
        st.subheader("Programme pathway")
        stream, current = st.columns([3, 1], gap="large")
        with stream:
            for lane, group in stages.groupby("Lane", sort=False):
                with st.expander(clean(lane), expanded=True):
                    for _, stage in group.iterrows():
                        left, text = st.columns([1, 5])
                        if left.button(clean(stage["Stage ID"]), key=f"command_{stage['Stage ID']}"):
                            st.session_state.selected_stage = clean(stage["Stage ID"])
                        text.markdown(f"**{clean(stage['Stage name'])}**")
                        text.caption(f"Exit: {clean(stage['Exit condition'])}")
        with current:
            selected_stage_panel(matrix, st.session_state.selected_stage, profile)
        st.subheader("Product readiness")
        show_product_readiness_callout(matrix, "command_readiness")

    elif workspace == "Workstream C — portfolio admission":
        st.subheader("Workstream C — portfolio admission")
        st.write("S1 records the governed portfolio. S2 settles the shortlist. New innovations are admitted only after their record is complete enough to be owned and reviewed.")
        tabs = st.tabs(["S1 Portfolio", "S2 Top 10+", "New innovation"])
        with tabs[0]:
            view = portfolio.copy()
            view["Record status"] = view["IPI v2.0 (computed)"].apply(lambda value: "Pending" if clean(value).upper() == "PENDING" else "Scored")
            st.dataframe(view[["#", "Innovation", "IPI v2.0 (computed)", "Record status", "Confidence"]], hide_index=True, use_container_width=True, height=520)
            pending_count = int((view["Record status"] == "Pending").sum())
            if pending_count:
                st.warning(f"S1 attention: {pending_count} portfolio record(s) still require their contracted IPI determinations. Complete SAS, GRS, CVS and SIS evidence before treating the portfolio as ranked.")
        with tabs[1]:
            ranking = portfolio.copy()
            numeric = pd.to_numeric(ranking["IPI v2.0 (computed)"], errors="coerce")
            ranking["Ranking status"] = numeric.map(lambda value: "Scored" if pd.notna(value) else "Pending")
            st.caption("The platform does not fabricate a Top 10 where the contracted index is still pending. Scored records rank first; the remaining records are visibly pending.")
            st.dataframe(ranking.assign(_score=numeric).sort_values(["_score", "#"], ascending=[False, True]).head(10)[["#", "Innovation", "IPI v2.0 (computed)", "Ranking status", "Confidence"]], hide_index=True, use_container_width=True)
            if ranking["Ranking status"].eq("Pending").any():
                st.warning("S2 attention: the shortlist cannot be formally published until the pending index determinations are resolved by the SADC Secretariat determination session.")
        with tabs[2]:
            if not is_admin:
                st.info("Only Dingaan Mahlangu and Dr Cliff Ferguson can add a new innovation to the controlled shared register.")
            else:
                profile_form(matrix, st.session_state.new_profile, "new", signed_in)

    elif workspace == "Workstream D — innovation delivery":
        stages = table(matrix, "01_Stages")
        permitted = stages[stages["Stage ID"].isin([f"S{i}" for i in range(3, 9)] + ["S8a"])]
        st.subheader("Workstream D — innovation delivery")
        st.caption("The selected record advances through gap analysis, profile development, appraisal, feasibility, regional posture and financing route selection.")
        sequence, selected = st.columns([3, 1], gap="large")
        with sequence:
            for _, stage in permitted.iterrows():
                left, text = st.columns([1, 5])
                if left.button(clean(stage["Stage ID"]), key=f"d_{stage['Stage ID']}"):
                    st.session_state.selected_stage = clean(stage["Stage ID"])
                text.markdown(f"**{clean(stage['Stage ID'])} — {clean(stage['Stage name'])}**")
                text.caption(clean(stage["Exit condition"]))
        with selected:
            selected_stage_panel(matrix, st.session_state.selected_stage, profile)
        st.divider()
        st.subheader("Readiness work list")
        problems = readiness(matrix, profile)
        if problems:
            st.warning("This record is not ready to generate a product.")
            st.dataframe(pd.DataFrame({"Open work item": problems, "Resolver": ["R4 — owner escalation"] * len(problems)}), hide_index=True, use_container_width=True)
        else:
            st.success("The visible innovation profile passes the current pre-generation checks.")
        show_correction_callout(matrix, profile, "Actions to make this innovation ready")
        st.divider()
        st.subheader("Annex R.1 cost analysis")
        cost_analysis_form(profile, f"existing_cost_{clean(selected_name)}")
        if cost_analysis_complete(profile):
            st.success("Cost analysis complete. The band can support D3 planning and prioritisation; replace it with national pricing for a financing proposition.")
        else:
            st.info("Complete the cost-analysis fields before using this innovation in an investment-ready proposition.")
        if signed_in and st.button("Save cost analysis to shared register", key=f"save_cost_{clean(selected_name)}"):
            if not cost_analysis_complete(profile):
                st.error("Complete the cost analysis before saving it to the shared register.")
            else:
                try:
                    save_cost_analysis(profile)
                    st.success("Cost analysis saved to the shared register.")
                except Exception as exc:
                    st.error(f"Could not save the cost analysis: {exc}")

    elif workspace == "Research and verification":
        st.subheader("Research broker and verification gate")
        st.caption("Only a request packet leaves the platform. Returned claims are not written into the programme record until a named analyst accepts them at S13.")
        left, right = st.columns([3, 1], gap="large")
        with left:
            stages = table(matrix, "01_Stages")
            for _, stage in stages[stages["Stage ID"].isin([f"S{i}" for i in range(9, 14)])].iterrows():
                button, text = st.columns([1, 5])
                if button.button(clean(stage["Stage ID"]), key=f"research_{stage['Stage ID']}"):
                    st.session_state.selected_stage = clean(stage["Stage ID"])
                text.markdown(f"**{clean(stage['Stage name'])}**")
                text.caption(clean(stage["Exit condition"]))
            st.subheader("Permitted research tasks")
            st.dataframe(table(matrix, "10_Research_Broker"), hide_index=True, use_container_width=True, height=400)
        with right:
            selected_stage_panel(matrix, st.session_state.selected_stage, profile)
        st.subheader("Evidence ledger")
        ledger = table(matrix, "14_Audit_Log")
        st.dataframe(ledger, hide_index=True, use_container_width=True)
        st.warning("Verification attention: a research return is only usable after the source is opened, checked against the permitted source and date rules, and accepted by a named analyst at S13. Unverified claims must remain outside the programme record.")

    elif workspace == "Product readiness":
        st.subheader("Product readiness")
        st.caption("No product leaves the platform with an unexplained absence. A missing field becomes a work item, or a named, time-limited waiver; it is never silently bypassed.")
        products = readiness_board(matrix)
        product, detail = st.columns([3, 1], gap="large")
        with product:
            show_product_readiness_callout(matrix, "product_readiness")
            st.subheader("Product sets")
            st.dataframe(table(matrix, "11_Output_Products"), hide_index=True, use_container_width=True)
            st.subheader("Pre-generation gate for selected innovation")
            failures = readiness(matrix, profile)
            if failures:
                for failure in failures:
                    st.error(failure)
            else:
                st.success("The selected working record can proceed to product generation once its relevant product readiness conditions are met.")
            show_correction_callout(matrix, profile, "Actions before generation")
        with detail:
            selected_stage_panel(matrix, st.session_state.selected_stage, profile)
            st.divider()
            st.markdown("**Resolver sequence**")
            st.dataframe(table(matrix, "28_Resolution_Layer")[["ID", "Resolver", "Mode"]], hide_index=True, use_container_width=True)

    elif workspace == "Submission-ready report":
        show_submission_ready_report(matrix, profile)
    elif workspace == "D2/D3 Evidence and Opportunity Map":
        show_gis_scope_map(matrix)
    else:
        show_funding_proposal_workspace(matrix, profile)

# Approved colleagues see only the three controlled product workspaces.
# Dingaan Mahlangu and Dr Cliff Ferguson additionally receive the internal
# administration workspace, including portfolio admission and operational tabs.
tab_labels = [
    "Innovation Program Data",
    "Individual Documentation Hub",
    "Individual Funding Proposal",
]
if is_admin:
    tab_labels.append("Administration")

tabs = st.tabs(tab_labels)
tab_data, tab_documents, tab_funding = tabs[:3]

with tab_data:
    st.text_input(
        "Innovation",
        value="Innovation cannot be chosen under this Tab, choose next Tab",
        disabled=True,
        key="innovation_programme_instruction",
    )
    show_submission_ready_report(matrix, profile, product_scope="programme")
    st.caption("Developed by Academy of Resilience and Continuity")

with tab_documents:
    choose_active_innovation("innovation_document_selector")
    show_submission_ready_report(matrix, profile, product_scope="individual")
    st.caption("Developed by Academy of Resilience and Continuity")

with tab_funding:
    choose_active_innovation("innovation_funding_selector")
    show_t10_funding_proposal_workspace(matrix, profile)
    st.caption("Developed by Academy of Resilience and Continuity")

if is_admin:
    with tabs[3]:
        st.subheader("Internal administration")
        st.caption("Restricted to Dingaan Mahlangu and Dr Cliff Ferguson.")
        administration_workspace = st.selectbox(
            "Internal workspace",
            [
                "Programme command",
                "Workstream C — portfolio admission",
                "Workstream D — innovation delivery",
                "Research and verification",
                "Product readiness",
                "D2/D3 Evidence and Opportunity Map",
            ],
            key="administration_workspace",
        )
        render_workspace(administration_workspace)
        st.caption("Developed by Academy of Resilience and Continuity")

