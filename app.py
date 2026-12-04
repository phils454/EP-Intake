import copy
import json
import os
import smtplib
from datetime import datetime
from email.message import EmailMessage

import streamlit as st
import streamlit.components.v1 as components
from docxtpl import DocxTemplate

# --- Configuration & Credentials ---
SENDER_EMAIL = "shekerlianlaw@gmail.com"
SENDER_PASSWORD = st.secrets["email_password"]
RECEIVER_EMAILS = ["edwin@barthattorneys.com", "anu@barthattorneys.com"]

PAGE_TITLES = [
    "1. Client & Spouse",
    "2. Assets & Real Estate",
    "3. Health & Agents",
    "4. Guardians & Trustees",
    "5. Beneficiaries & Gifts",
    "6. Admin & General",
]

LIFE_SUPPORT_OPTIONS = [
    "No life support for any reason",
    "Life support for as long as legally possible",
    "Life support only if it results in relatively full recovery in a reasonably short time",
]

ORGAN_PURPOSE_OPTIONS = [
    "Transplant",
    "Research",
    "Stem Cell/Cloning",
    "Education",
]

# --- Default Form Data Values ---
DEFAULT_KEYS = {
    "c_id": "", "c_dob": "", "c_pob": "", "c_address": "", "c_county": "", "c_mailing": "",
    "c_phone": "", "c_email": "", "c_gen": "Male", "c_cit": "Yes", "c_wid": "No", "c_63": "No",
    "c_former_spouses": "", "c_income": "", "c_obligations": "",
    "s_id": "", "s_dob": "", "s_pob": "", "s_address": "", "s_county": "", "s_mailing": "",
    "s_phone": "", "s_email": "", "s_gen": "Female", "s_cit": "Yes", "s_wid": "No", "s_63": "No",
    "s_former_spouses": "", "s_income": "", "s_obligations": "",
    "prior_trust": "No", "t_amend_num": "", "t_desired_name": "", "t_reason": "",
    "li_rev": "Not Applicable", "inv_rev": "Not Applicable",
    "hs_decl": "No",
    "re_pri_addr": "", "re_pri_val": "", "re_pri_cnty": "", "re_pri_move": "",
    "re_pri_eq": "", "re_pri_basis": "", "re_pri_gain": "",
    "re_sec_addr": "", "re_sec_val": "", "re_sec_cnty": "", "re_sec_move": "",
    "re_sec_eq": "", "re_sec_basis": "", "re_sec_gain": "",
    "inh": "No", "ip": "No", "oth_assets": "",
    "c_pn": "No", "s_pn": "No", "c_res": "Yes", "s_res": "Yes",
    "c_d": "Home", "s_d": "Home", "c_sp": "Yes", "s_sp": "Yes",
    "hc_spec_info": "", "c_bur": "Buried", "s_bur": "Buried",
    "hc_prepaid": "", "hc_no_prepaid": "",
    "c_org": "All", "s_org": "All", "c_op": [], "s_op": [],
    "hc_organs_list": "",
    "c_sui": "No", "s_sui": "No", "c_out": "Yes", "s_out": "Yes",
    "c_oth": "Yes", "s_oth": "Yes",
    "hc_allergies": "",
    "ls_c": "No life support for any reason",
    "ls_s": "No life support for any reason",
    "c_hca_act": "Separate", "chca_jt": "Majority",
    "s_hca_act": "Separate", "shca_jt": "Majority",
    "c_poa_act": "Separate", "cpoa_jt": "Majority", "c_poaw": "Now", "c_poag": "Yes",
    "s_poa_act": "Separate", "spoa_jt": "Majority", "s_poaw": "Now", "s_poag": "Yes",
    "gop_act": "Separate", "gopjt": "Majority",
    "goe_act": "Separate", "goejt": "Majority",
    "tst_act": "Separate", "tstjt": "Majority", "tst_comp": "",
    "pets_instructions": "", "cd_fail": [], "sd_fail": [], "char_cause": "", "ref_src": "",
    "doc_t": False, "doc_w": False, "doc_a": False, "doc_p": False, "doc_n": False,
    "doc_ub": False, "doc_nb": False, "doc_h": False, "doc_hd": False, "doc_nhd": False,
    "doc_tax": False, "doc_biz": False, "doc_ap": False, "doc_oth": False, "other_notes": "",

    # Dynamic Tables Base Data
    "accounts_data": [{
        "What Type of Account": "",
        "Approximate Value": "",
        "Institution": "",
        "Owner (Husband/Wife/Both)": "",
    }],
    "businesses_data": [{
        "Entity Name": "", "Entity Type": "", "Date Started": "", "Entity #": "",
        "Filing State(s)": "", "Tax Election": "", "% Owned": "",
        "Principal Activity of the Business": "", "Approximate Value": "",
        "Do You Have a Succession Plan?": "", "Do You Have a Disaster Plan?": "",
    }],
    "owed_data": [{
        "Who Owes You": "", "Amount": "", "Date": "", "Is it a Secured Debt": "",
        " of the Loan": "",
        "Do You Want Your Trustee to Make Sure it is Paid Back After Your Death?": "",
    }],
    "rentals_data": [{
        "Address": "", "Value": "", "County": "", "Move Date": "",
        "Equity %": "",
        "Basis (Purchase Price + Cost of Improvements - Depreciation)": "",
        "Capital Gain (Current Value - Basis)": "",
    }],
    "c_hc_agents_data": [{"Name": ""}],
    "s_hc_agents_data": [{"Name": ""}],
    "c_poa_agents_data": [{"Name": ""}],
    "s_poa_agents_data": [{"Name": ""}],
    "gop_data": [{"Name": ""}],
    "goe_data": [{"Name": ""}],
    "trustees_data": [{"Name": ""}],
    "beneficiaries_data": [{
        "Bene Name": "",
        "Are They a US Citizen?": "",
        "% or $ Amount": "",
        "Are they receiving any gov benefits?": "",
        "Should they inherit in trust (protects inheritance) or outright (no protection)": "",
        "If he/she Dies, then to Whom": "",
        "If they die, then to whom?": "",
    }],
    "gifts_data": [{
        "Description of Gift": "",
        "To Whom": "",
        "At the Death of (H/W/Both)": "",
        "Should they inherit in trust or outright": "",
        "If they die, then lapse or to someone else": "",
        "Someone Else's Name": "",
    }],
    "disinherited_data": [{"Name": "", "Relation": "", "Reason": ""}],
    "contacts_data": [{
        "Full Legal Name": "", "DOB": "", "Relation to You": "",
        "Related to (Client/Spouse/Both)": "", "Mailing Address": "", "Phone #": "", "Email": "",
    }],
}

TABLE_KEYS = {
    "accounts_data", "businesses_data", "owed_data", "rentals_data",
    "c_hc_agents_data", "s_hc_agents_data", "c_poa_agents_data", "s_poa_agents_data",
    "gop_data", "goe_data", "trustees_data",
    "beneficiaries_data", "gifts_data", "disinherited_data", "contacts_data",
}

VALID_OPTIONS = {
    "c_gen": ["Male", "Female"], "s_gen": ["Male", "Female"],
    "c_cit": ["Yes", "No"], "s_cit": ["Yes", "No"],
    "c_wid": ["No", "Yes"], "s_wid": ["No", "Yes"],
    "c_63": ["No", "Yes"], "s_63": ["No", "Yes"],
    "prior_trust": ["No", "Yes"],
    "li_rev": ["Yes", "No", "Not Applicable"],
    "inv_rev": ["Yes", "No", "Not Applicable"],
    "hs_decl": ["Yes", "No"], "inh": ["Yes", "No"], "ip": ["Yes", "No"],
    "c_pn": ["No", "Yes"], "s_pn": ["No", "Yes"],
    "c_res": ["Yes", "No"], "s_res": ["Yes", "No"],
    "c_d": ["Home", "Facility"], "s_d": ["Home", "Facility"],
    "c_sp": ["Yes", "No"], "s_sp": ["Yes", "No"],
    "c_bur": ["Buried", "Cremated"], "s_bur": ["Buried", "Cremated"],
    "c_org": ["All", "None", "Certain"], "s_org": ["All", "None", "Certain"],
    "c_sui": ["Yes", "No"], "s_sui": ["Yes", "No"],
    "c_out": ["Yes", "No"], "s_out": ["Yes", "No"],
    "c_oth": ["Yes", "No"], "s_oth": ["Yes", "No"],
    "ls_c": LIFE_SUPPORT_OPTIONS, "ls_s": LIFE_SUPPORT_OPTIONS,
    "c_hca_act": ["Separate", "Jointly"], "s_hca_act": ["Separate", "Jointly"],
    "chca_jt": ["Majority", "Individual", "Unanimous"],
    "shca_jt": ["Majority", "Individual", "Unanimous"],
    "c_poa_act": ["Separate", "Jointly"], "s_poa_act": ["Separate", "Jointly"],
    "cpoa_jt": ["Majority", "Individual", "Unanimous"],
    "spoa_jt": ["Majority", "Individual", "Unanimous"],
    "c_poaw": ["Now", "Upon Your Incapacity"], "s_poaw": ["Now", "Upon Your Incapacity"],
    "c_poag": ["Yes", "No"], "s_poag": ["Yes", "No"],
    "gop_act": ["Separate", "Jointly"], "goe_act": ["Separate", "Jointly"],
    "gopjt": ["Majority", "Individual", "Unanimous"],
    "goejt": ["Majority", "Individual", "Unanimous"],
    "tst_act": ["Separate", "Jointly"],
    "tstjt": ["Majority", "Individual", "Unanimous"],
}

MULTISELECT_OPTIONS = {
    "c_op": ORGAN_PURPOSE_OPTIONS,
    "s_op": ORGAN_PURPOSE_OPTIONS,
    "cd_fail": ["Family", "Charity"],
    "sd_fail": ["Family", "Charity"],
}


def init_session_state():
    """Initialize persistent form data, immutable table bases, and navigation state."""
    if "form_data" not in st.session_state:
        st.session_state["form_data"] = copy.deepcopy(DEFAULT_KEYS)
    else:
        for key, val in DEFAULT_KEYS.items():
            if key not in st.session_state["form_data"]:
                st.session_state["form_data"][key] = copy.deepcopy(val)

    if "table_base" not in st.session_state:
        st.session_state["table_base"] = {
            k: copy.deepcopy(st.session_state["form_data"][k]) for k in TABLE_KEYS
        }
    else:
        for k in TABLE_KEYS:
            if k not in st.session_state["table_base"]:
                st.session_state["table_base"][k] = copy.deepcopy(st.session_state["form_data"][k])

    if "current_page" not in st.session_state:
        st.session_state["current_page"] = 0
    if "draft_version" not in st.session_state:
        st.session_state["draft_version"] = 0
    if "last_loaded_draft_id" not in st.session_state:
        st.session_state["last_loaded_draft_id"] = None
    if "scroll_to_top" not in st.session_state:
        st.session_state["scroll_to_top"] = False


def cb(condition):
    """Return a checked or unchecked ballot box symbol."""
    return "☑" if condition else "☐"


def sanitize_table_rows(rows, default_rows, drop_empty=False):
    """Replace None cells (from newly added rows) with empty strings and align columns."""
    if not isinstance(rows, list) or len(rows) == 0:
        return [] if drop_empty else copy.deepcopy(default_rows)

    expected_cols = list(default_rows[0].keys())
    cleaned = []
    for row in rows:
        if not isinstance(row, dict):
            continue
        clean_row = {}
        for col in expected_cols:
            val = row.get(col, "")
            clean_row[col] = "" if val is None else str(val)
        if drop_empty and all(v.strip() == "" for v in clean_row.values()):
            continue
        cleaned.append(clean_row)

    if not drop_empty and not cleaned:
        return copy.deepcopy(default_rows)
    return cleaned


def sync_table_bases():
    """Copy latest live table edits into table_base before switching pages."""
    for k in TABLE_KEYS:
        st.session_state["table_base"][k] = sanitize_table_rows(
            st.session_state["form_data"].get(k), DEFAULT_KEYS[k], drop_empty=False
        )


# --- Persistent Widget Wrappers (preserve answers cleanly across page switches) ---
def _wkey(field_key):
    return f"w_{field_key}_v{st.session_state['draft_version']}"


def form_text_input(container, label, field_key, **kwargs):
    wk = _wkey(field_key)
    if wk not in st.session_state:
        st.session_state[wk] = str(st.session_state["form_data"].get(field_key, "") or "")
    val = container.text_input(label, key=wk, **kwargs)
    st.session_state["form_data"][field_key] = val
    return val


def form_text_area(container, label, field_key, **kwargs):
    wk = _wkey(field_key)
    if wk not in st.session_state:
        st.session_state[wk] = str(st.session_state["form_data"].get(field_key, "") or "")
    val = container.text_area(label, key=wk, **kwargs)
    st.session_state["form_data"][field_key] = val
    return val


def form_radio(container, label, options, field_key, **kwargs):
    wk = _wkey(field_key)
    if wk not in st.session_state:
        saved = st.session_state["form_data"].get(field_key, options[0])
        st.session_state[wk] = saved if saved in options else options[0]
    val = container.radio(label, options, key=wk, **kwargs)
    st.session_state["form_data"][field_key] = val
    return val


def form_selectbox(container, label, options, field_key, **kwargs):
    wk = _wkey(field_key)
    if wk not in st.session_state:
        saved = st.session_state["form_data"].get(field_key, options[0])
        st.session_state[wk] = saved if saved in options else options[0]
    val = container.selectbox(label, options, key=wk, **kwargs)
    st.session_state["form_data"][field_key] = val
    return val


def form_multiselect(container, label, options, field_key, **kwargs):
    wk = _wkey(field_key)
    if wk not in st.session_state:
        saved = st.session_state["form_data"].get(field_key, [])
        if isinstance(saved, str):
            saved = [saved] if saved in options else []
        elif isinstance(saved, list):
            saved = [x for x in saved if x in options]
        else:
            saved = []
        st.session_state[wk] = saved
    val = container.multiselect(label, options, key=wk, **kwargs)
    st.session_state["form_data"][field_key] = val
    return val


def render_dynamic_table(state_key, editor_prefix):
    """
    Render a dynamic st.data_editor without overwriting its own input data.

    Keeping table_base[state_key] immutable while on the current page prevents
    Streamlit from wiping out every other cell edit on rerun.
    """
    version = st.session_state["draft_version"]
    edited = st.data_editor(
        st.session_state["table_base"][state_key],
        num_rows="dynamic",
        use_container_width=True,
        key=f"{editor_prefix}_v{version}",
    )
    cleaned = sanitize_table_rows(edited, DEFAULT_KEYS[state_key], drop_empty=False)
    st.session_state["form_data"][state_key] = cleaned
    return cleaned


def build_current_snapshot():
    """Return a clean JSON-ready snapshot of all answers across all 6 pages."""
    snapshot = {}
    for k in DEFAULT_KEYS:
        if k in TABLE_KEYS:
            snapshot[k] = sanitize_table_rows(
                st.session_state["form_data"].get(k), DEFAULT_KEYS[k], drop_empty=False
            )
        else:
            snapshot[k] = st.session_state["form_data"].get(k, DEFAULT_KEYS[k])
    return snapshot


# --- Main App Interface ---
st.set_page_config(page_title="BarthCalderon Intake Form", layout="wide")
init_session_state()

# Hide Streamlit's "Press Enter to apply" / "Press Ctrl+Enter to apply" hints in all input boxes
st.markdown(
    """
    <style>
    div[data-testid="InputInstructions"] {
        display: none !important;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

# --- Sidebar: Draft Restore System ---
with st.sidebar:
    st.header("💾 Save & Resume Progress")
    st.write("Upload a `.json` file here to instantly restore your answers.")
    draft_file = st.file_uploader("Upload Draft File", type=["json"], key="draft_uploader")

    # Apply uploaded draft once per file so subsequent edits are never overwritten
    if draft_file is not None and draft_file.file_id != st.session_state["last_loaded_draft_id"]:
        try:
            saved_data = json.load(draft_file)
            for k, v in saved_data.items():
                if k not in DEFAULT_KEYS:
                    continue
                if k in TABLE_KEYS:
                    cleaned_rows = sanitize_table_rows(v, DEFAULT_KEYS[k], drop_empty=False)
                    st.session_state["form_data"][k] = cleaned_rows
                    st.session_state["table_base"][k] = copy.deepcopy(cleaned_rows)
                elif k in MULTISELECT_OPTIONS:
                    opts = MULTISELECT_OPTIONS[k]
                    if isinstance(v, str):
                        st.session_state["form_data"][k] = [v] if v in opts else []
                    elif isinstance(v, list):
                        st.session_state["form_data"][k] = [x for x in v if x in opts]
                    else:
                        st.session_state["form_data"][k] = []
                elif k in VALID_OPTIONS:
                    # Handle legacy draft value for POA effective timing
                    if k in ("c_poaw", "s_poaw") and v == "Upon Incapacity":
                        v = "Upon Your Incapacity"
                    st.session_state["form_data"][k] = v if v in VALID_OPTIONS[k] else DEFAULT_KEYS[k]
                else:
                    st.session_state["form_data"][k] = v

            # Bump version so all mounted widgets reload cleanly with the restored draft
            st.session_state["draft_version"] += 1
            st.session_state["last_loaded_draft_id"] = draft_file.file_id
            st.rerun()
        except Exception:
            st.error("Error loading draft. Please ensure it is a valid `.json` draft file.")

    if draft_file is not None and draft_file.file_id == st.session_state["last_loaded_draft_id"]:
        st.success("✅ Draft loaded! Your answers have been fully restored.")

    st.markdown("---")
    # Populated at the bottom after all active page edits are captured
    save_draft_placeholder = st.empty()

st.title("BarthCalderon Estate Planning Questionnaire")
st.markdown(
    "<mark style='background-color: yellow; font-weight: bold; padding: 2px 5px;'>"
    "PROGRESS IS NOT AUTOMATICALLY SAVED. YOU MUST SAVE IT VIA THE LEFT SIDEBAR OR ALL YOUR PROGRESS WILL BE LOST"
    "</mark>",
    unsafe_allow_html=True,
)
st.markdown("---")

# --- Top Navigation Tabs (supports clicking any tab OR using Next/Previous Page buttons) ---
target_page = None
current_page = st.session_state["current_page"]

nav_cols = st.columns(len(PAGE_TITLES))
for idx, title in enumerate(PAGE_TITLES):
    btn_type = "primary" if idx == current_page else "secondary"
    if nav_cols[idx].button(title, key=f"top_nav_{idx}", type=btn_type, use_container_width=True):
        if idx != current_page:
            target_page = idx

st.markdown("---")

# =============================================================================
# PAGE 1: CLIENT & SPOUSE
# =============================================================================
if current_page == 0:
    st.subheader("Client Information")
    c1, c2, c3 = st.columns(3)
    form_text_input(c1, "Client name as it appears on your ID", "c_id")
    form_text_input(c2, "Client DOB", "c_dob")
    form_text_input(c3, "Client Birth State/Country", "c_pob")

    c4, c5 = st.columns(2)
    form_text_input(c4, "Client Residence Address", "c_address")
    form_text_input(c5, "Client Residence County", "c_county")
    form_text_input(st, "Client Mailing Address (if different)", "c_mailing")

    c6, c7 = st.columns(2)
    form_text_input(c6, "Client Primary Phone", "c_phone")
    form_text_input(c7, "Client Email Address", "c_email")

    c8, c9, c10, c11 = st.columns(4)
    form_radio(c8, "Client Gender", ["Male", "Female"], "c_gen")
    form_radio(c9, "Client US Citizen?", ["Yes", "No"], "c_cit")
    form_radio(c10, "Client Widowed/Divorced?", ["No", "Yes"], "c_wid")
    form_radio(c11, "Client Over 63?", ["No", "Yes"], "c_63")

    form_text_input(
        st,
        "Name of most recent former spouses & date of divorce or death",
        "c_former_spouses",
    )

    c12, c13 = st.columns(2)
    form_text_input(c12, "Client Approx. Income", "c_income")
    form_text_input(c13, "Client Court Ordered Obligations", "c_obligations")

    st.markdown("---")
    st.subheader("Spouse Information")
    s1, s2, s3 = st.columns(3)
    form_text_input(s1, "Spouse name as it appears on your ID", "s_id")
    form_text_input(s2, "Spouse DOB", "s_dob")
    form_text_input(s3, "Spouse Birth State/Country", "s_pob")

    s4, s5 = st.columns(2)
    form_text_input(s4, "Spouse Residence Address", "s_address")
    form_text_input(s5, "Spouse Residence County", "s_county")
    form_text_input(st, "Spouse Mailing Address", "s_mailing")

    s6, s7 = st.columns(2)
    form_text_input(s6, "Spouse Phone", "s_phone")
    form_text_input(s7, "Spouse Email", "s_email")

    s8, s9, s10, s11 = st.columns(4)
    form_radio(s8, "Spouse Gender", ["Male", "Female"], "s_gen")
    form_radio(s9, "Spouse US Citizen?", ["Yes", "No"], "s_cit")
    form_radio(s10, "Spouse Widowed/Divorced?", ["No", "Yes"], "s_wid")
    form_radio(s11, "Spouse Over 63?", ["No", "Yes"], "s_63")

    form_text_input(
        st,
        "Spouse Name of most recent former spouses & date of divorce or death",
        "s_former_spouses",
    )

    s12, s13 = st.columns(2)
    form_text_input(s12, "Spouse Approx. Income", "s_income")
    form_text_input(s13, "Spouse Court Obligations", "s_obligations")

# =============================================================================
# PAGE 2: ASSETS & REAL ESTATE
# =============================================================================
elif current_page == 1:
    st.subheader("Trust History")
    ta1, ta2 = st.columns(2)
    form_radio(ta1, "Do you already have a trust?", ["No", "Yes"], "prior_trust")
    form_text_input(ta2, "If yes, what Amendment/Restatement # is this", "t_amend_num")
    form_text_input(st, "If no, what is your desired name of the trust. The ___________ Trust", "t_desired_name")
    form_text_area(st, "Why do you want a trust?", "t_reason")

    st.markdown("---")
    st.subheader("List All Financial Accounts You Own")
    render_dynamic_table("accounts_data", "accounts_editor")

    ta3, ta4 = st.columns(2)
    form_radio(ta3, "Have you had your life insurance reviewed recently?", ["Yes", "No", "Not Applicable"], "li_rev")
    form_radio(ta4, "Do you want a recommendation for a financial advisor?", ["Yes", "No", "Not Applicable"], "inv_rev")

    st.markdown("---")
    st.subheader("List All Business Interests You Have Any Ownership In")
    render_dynamic_table("businesses_data", "biz_editor")

    st.markdown("---")
    st.subheader("List Any Significant Amounts of Money Owed to You")
    render_dynamic_table("owed_data", "owed_editor")

    st.markdown("---")
    st.subheader("List All Real Estate You Have Any Ownership In")
    form_radio(
        st,
        "Do you have a homestead declaration filed with the county for your primary home to protect the equity from lawsuits?",
        ["Yes", "No"],
        "hs_decl",
    )

    st.write("**Primary Residence**")
    form_text_input(st, "Primary Residence Address", "re_pri_addr")
    re1, re2, re3, re4, re5 = st.columns([1.2, 1.0, 1.0, 0.7, 2.6])
    form_text_input(re1, "Approximate Value", "re_pri_val")
    form_text_input(re2, "County", "re_pri_cnty")
    form_text_input(re3, "Move In Date", "re_pri_move")
    form_text_input(re4, "Equity %", "re_pri_eq")
    form_text_input(re5, "Basis (Purchase Price + Cost of Improvements)", "re_pri_basis")
    form_text_input(st, "Capital Gain (Current Value - Basis)", "re_pri_gain")

    st.write("**Secondary Residence**")
    form_text_input(st, "Secondary Residence Address", "re_sec_addr")
    re6, re7, re8, re9, re10 = st.columns([1.2, 1.0, 1.0, 0.7, 2.6])
    form_text_input(re6, "Sec Approximate Value", "re_sec_val")
    form_text_input(re7, "Sec County", "re_sec_cnty")
    form_text_input(re8, "Sec Move Date", "re_sec_move")
    form_text_input(re9, "Sec Equity %", "re_sec_eq")
    form_text_input(re10, "Sec Basis (Purchase Price + Cost of Improvements)", "re_sec_basis")
    form_text_input(st, "Capital Gain (Current Value - Basis)", "re_sec_gain")

    st.write("**Rental Properties**")
    render_dynamic_table("rentals_data", "rentals_editor")

    st.markdown("---")
    st.subheader("Other Assets")
    form_radio(st, "Will you inherit any assets from anyone else in a trust?", ["Yes", "No"], "inh")
    form_radio(st, "Do you own any intellectual property (Patents, Trademarks, Etc.)?", ["Yes", "No"], "ip")
    form_text_area(st, "Any Other Assets Worth More Than $30,000", "oth_assets")

# =============================================================================
# PAGE 3: HEALTH & AGENTS
# =============================================================================
elif current_page == 2:
    st.subheader("Health Directives")
    h1, h2 = st.columns(2)
    form_radio(h1, "Client do you have any objection to pain meds if you are in pain?", ["No", "Yes"], "c_pn")
    form_radio(h2, "Spouse do you have any objection to pain meds if you are in pain?", ["No", "Yes"], "s_pn")
    form_radio(h1, "Client if you are found unresponsive, do you want EMT's to try to resuscitate you?", ["Yes", "No"], "c_res")
    form_radio(h2, "Spouse if you are found unresponsive, do you want EMT's to try to resuscitate you?", ["Yes", "No"], "s_res")
    form_radio(h1, "Client where do you prefer to die?", ["Home", "Facility"], "c_d")
    form_radio(h2, "Spouse where do you prefer to die?", ["Home", "Facility"], "s_d")
    form_radio(h1, "Client can any Dr. treat you in an emergency, or do they need to consult a specialist first?", ["Yes", "No"], "c_sp")
    form_radio(h2, "Spouse can any Dr. treat you in an emergency, or do they need to consult a specialist first?", ["Yes", "No"], "s_sp")

    form_text_input(
        st,
        "If you marked that a specialist needs to be consulted, please provide his/her name, phone, email, & address:",
        "hc_spec_info",
    )

    h3, h4 = st.columns(2)
    form_radio(h3, "Client do you want to be:", ["Buried", "Cremated"], "c_bur")
    form_radio(h4, "Spouse do you want to be:", ["Buried", "Cremated"], "s_bur")

    form_text_input(
        st,
        "If you have a prepaid funeral or disposition, please provide the contract number, organization, and contact info:",
        "hc_prepaid",
    )
    form_text_input(
        st,
        "If you do not have prepaid arrangements, how do you want your remains to be disposed of:",
        "hc_no_prepaid",
    )

    h5, h6 = st.columns(2)
    form_radio(h5, "Client do you want to donate organs?", ["All", "None", "Certain"], "c_org")
    form_radio(h6, "Spouse do you want to donate organs?", ["All", "None", "Certain"], "s_org")

    h7, h8 = st.columns(2)
    form_multiselect(
        h7,
        "Client for what purpose(s) (Select All That Apply)",
        ORGAN_PURPOSE_OPTIONS,
        "c_op",
    )
    form_multiselect(
        h8,
        "Spouse for what purpose(s) (Select All That Apply)",
        ORGAN_PURPOSE_OPTIONS,
        "s_op",
    )

    form_text_input(
        st,
        "If you have any restrictions on organ donation (including full body donation), please provide details here:",
        "hc_organs_list",
    )

    h7a, h8a = st.columns(2)
    form_radio(h7a, "Client if the law allows it, are you open to assisted suicide if you are dying and in extreme pain?", ["Yes", "No"], "c_sui")
    form_radio(h8a, "Spouse if the law allows it, are you open to assisted suicide if you are dying and in extreme pain?", ["Yes", "No"], "s_sui")
    form_radio(h7a, "Client do you want to make sure you spend time outdoors if you are incapacitated?", ["Yes", "No"], "c_out")
    form_radio(h8a, "Spouse do you want to make sure you spend time outdoors if you are incapacitated?", ["Yes", "No"], "s_out")
    form_radio(h7a, "Client do you want to make sure you have social interaction if you are incapacitated?", ["Yes", "No"], "c_oth")
    form_radio(h8a, "Spouse do you want to make sure you have social interaction if you are incapacitated?", ["Yes", "No"], "s_oth")

    form_text_input(
        st,
        "Are you allergic to medications or anything found in a Dr.'s office or hospital:",
        "hc_allergies",
    )

    st.write("")
    h9, h10 = st.columns(2)
    form_radio(h9, "Client Life Support Choice", LIFE_SUPPORT_OPTIONS, "ls_c")
    form_radio(h10, "Spouse Life Support Choice", LIFE_SUPPORT_OPTIONS, "ls_s")

    st.markdown("---")
    st.subheader("Healthcare Agents")
    st.write("Client Healthcare Agents")
    render_dynamic_table("c_hc_agents_data", "chc_editor")
    c_h1, c_h2 = st.columns(2)
    form_selectbox(c_h1, "Client how do you want the above healthcare agents to act", ["Separate", "Jointly"], "c_hca_act")
    form_selectbox(c_h2, "If Jointly", ["Majority", "Individual", "Unanimous"], "chca_jt")

    st.write("Spouse Healthcare Agents")
    render_dynamic_table("s_hc_agents_data", "shc_editor")
    s_h1, s_h2 = st.columns(2)
    form_selectbox(s_h1, "Spouse how do you want the above healthcare agents to act", ["Separate", "Jointly"], "s_hca_act")
    form_selectbox(s_h2, "If Jointly", ["Majority", "Individual", "Unanimous"], "shca_jt")

    st.markdown("---")
    st.subheader("Financial Power of Attorney Agents")
    st.write("Client POA Agents")
    render_dynamic_table("c_poa_agents_data", "cpoa_editor")
    c_p1, c_p2, c_p3 = st.columns(3)
    form_selectbox(c_p1, "Client how do you want the above POA agents to act", ["Separate", "Jointly"], "c_poa_act")
    form_selectbox(c_p2, "If Jointly", ["Majority", "Individual", "Unanimous"], "cpoa_jt")
    form_radio(c_p3, "Client when do you want the power to take effect", ["Now", "Upon Your Incapacity"], "c_poaw")
    form_radio(st, "Client do you want your POA Agent to be able to make gifts on your behalf?", ["Yes", "No"], "c_poag")

    st.write("Spouse POA Agents")
    render_dynamic_table("s_poa_agents_data", "spoa_editor")
    s_p1, s_p2, s_p3 = st.columns(3)
    form_selectbox(s_p1, "Spouse how do you want the above POA agents to act", ["Separate", "Jointly"], "s_poa_act")
    form_selectbox(s_p2, "If Jointly", ["Majority", "Individual", "Unanimous"], "spoa_jt")
    form_radio(s_p3, "Spouse when do you want the power to take effect", ["Now", "Upon Your Incapacity"], "s_poaw")
    form_radio(st, "Spouse do you want your POA Agent to be able to make gifts on your behalf?", ["Yes", "No"], "s_poag")

# =============================================================================
# PAGE 4: GUARDIANS & TRUSTEES
# =============================================================================
elif current_page == 3:
    st.subheader("Guardians of the Person (Who will have physical custody)")
    render_dynamic_table("gop_data", "gop_editor")
    gop_1, gop_2 = st.columns(2)
    form_selectbox(gop_1, "GOP Act", ["Separate", "Jointly"], "gop_act")
    form_selectbox(gop_2, "If Jointly", ["Majority", "Individual", "Unanimous"], "gopjt")

    st.subheader("Guardians of the Estate (Who will control the money)")
    render_dynamic_table("goe_data", "goe_editor")
    goe_1, goe_2 = st.columns(2)
    form_selectbox(goe_1, "GOE Act", ["Separate", "Jointly"], "goe_act")
    form_selectbox(goe_2, "If Jointly", ["Majority", "Individual", "Unanimous"], "goejt")

    st.subheader("Trustee(s) (Who is in charge when you become incapacitated or die)")
    render_dynamic_table("trustees_data", "tst_editor")
    tst_1, tst_2 = st.columns(2)
    form_selectbox(tst_1, "How should the above trustees act?", ["Separate", "Jointly"], "tst_act")
    form_selectbox(tst_2, "If Jointly", ["Majority", "Individual", "Unanimous"], "tstjt")
    form_text_input(
        st,
        "Do you want the trustee to be compensated; and if so, how? ($ Amount, Percentage, Reasonably, Hourly)",
        "tst_comp",
    )

# =============================================================================
# PAGE 5: BENEFICIARIES & GIFTS
# =============================================================================
elif current_page == 4:
    st.subheader("Beneficiaries")
    render_dynamic_table("beneficiaries_data", "ben_editor")
    form_text_input(st, "Pets Instructions", "pets_instructions")

    st.subheader("Specific Gifts")
    render_dynamic_table("gifts_data", "gifts_editor")

    st.subheader("Disinheritance")
    form_multiselect(
        st,
        "Client if everyone listed dies, rather than the assets going to the state, would you rather the assets go to heirs, charity, or both:",
        ["Family", "Charity"],
        "cd_fail",
    )
    form_multiselect(
        st,
        "Spouse if everyone listed dies, rather than the assets going to the state, would you rather the assets go to heirs, charity, or both:",
        ["Family", "Charity"],
        "sd_fail",
    )

    form_text_input(st, "What Charity or Charitable Purposes?", "char_cause")

    st.write(
        "Please list anyone in your entire family tree that you want to make sure never gets any of your inheritance, even if they are the only relative left alive"
    )
    render_dynamic_table("disinherited_data", "dis_editor")

# =============================================================================
# PAGE 6: ADMIN & GENERAL
# =============================================================================
elif current_page == 5:
    st.subheader(
        "Contacts (Please list all of the following information for everyone you have named in this form (other than yourselves)):"
    )
    render_dynamic_table("contacts_data", "contacts_editor")

    st.subheader("General Information")
    form_text_input(st, "Who Should we Thank for Referring You to Us?", "ref_src")

    # --- SUBMIT BUTTON ---
    st.markdown("---")
    st.subheader("Submit Questionnaire")

    submit = st.button("Generate Documents & Email Results", type="primary")

    if submit:
        with st.spinner("Generating document and emailing securely..."):
            data = st.session_state["form_data"]
            ctx = {}

            # General string mappings
            text_keys = [
                "c_id", "c_address", "c_county", "c_mailing", "c_phone", "c_email", "c_dob", "c_pob",
                "c_former_spouses", "c_income", "c_obligations", "s_id", "s_address", "s_county",
                "s_mailing", "s_phone", "s_email", "s_dob", "s_pob", "s_former_spouses", "s_income",
                "s_obligations", "t_amend_num", "t_desired_name", "t_reason", "re_pri_addr", "re_pri_val",
                "re_pri_cnty", "re_pri_move", "re_pri_eq", "re_pri_basis", "re_pri_gain", "re_sec_addr",
                "re_sec_val", "re_sec_cnty", "re_sec_move", "re_sec_eq", "re_sec_basis", "re_sec_gain",
                "oth_assets", "hc_spec_info", "hc_prepaid", "hc_no_prepaid", "hc_organs_list", "hc_allergies",
                "pets_instructions", "char_cause", "ref_src", "other_notes", "tst_comp",
                "c_hca_act", "chca_jt", "s_hca_act", "shca_jt", "c_poa_act", "cpoa_jt", "s_poa_act", "spoa_jt",
                "gop_act", "gopjt", "goe_act", "goejt", "tst_act", "tstjt",
            ]
            for k in text_keys:
                ctx[k] = data.get(k, "")

            # Logic Checkboxes / Radios / Multiselects
            ctx["cb_c_male"] = cb(data.get("c_gen") == "Male")
            ctx["cb_c_female"] = cb(data.get("c_gen") == "Female")
            ctx["cb_c_cit_y"] = cb(data.get("c_cit") == "Yes")
            ctx["cb_c_cit_n"] = cb(data.get("c_cit") == "No")
            ctx["cb_c_wid_y"] = cb(data.get("c_wid") == "Yes")
            ctx["cb_c_wid_n"] = cb(data.get("c_wid") == "No")
            ctx["cb_c_63_y"] = cb(data.get("c_63") == "Yes")
            ctx["cb_c_63_n"] = cb(data.get("c_63") == "No")
            ctx["cb_s_male"] = cb(data.get("s_gen") == "Male")
            ctx["cb_s_female"] = cb(data.get("s_gen") == "Female")
            ctx["cb_s_cit_y"] = cb(data.get("s_cit") == "Yes")
            ctx["cb_s_cit_n"] = cb(data.get("s_cit") == "No")
            ctx["cb_s_wid_y"] = cb(data.get("s_wid") == "Yes")
            ctx["cb_s_wid_n"] = cb(data.get("s_wid") == "No")
            ctx["cb_s_63_y"] = cb(data.get("s_63") == "Yes")
            ctx["cb_s_63_n"] = cb(data.get("s_63") == "No")
            ctx["cb_prior_trust_y"] = cb(data.get("prior_trust") == "Yes")
            ctx["cb_prior_trust_n"] = cb(data.get("prior_trust") == "No")
            ctx["cb_li_rev_y"] = cb(data.get("li_rev") == "Yes")
            ctx["cb_li_rev_n"] = cb(data.get("li_rev") in ["No", "Not Applicable"])
            ctx["cb_inv_rev_y"] = cb(data.get("inv_rev") == "Yes")
            ctx["cb_inv_rev_n"] = cb(data.get("inv_rev") in ["No", "Not Applicable"])
            ctx["cb_hs_y"] = cb(data.get("hs_decl") == "Yes")
            ctx["cb_hs_n"] = cb(data.get("hs_decl") == "No")
            ctx["cb_inh_y"] = cb(data.get("inh") == "Yes")
            ctx["cb_inh_n"] = cb(data.get("inh") == "No")
            ctx["cb_ip_y"] = cb(data.get("ip") == "Yes")
            ctx["cb_ip_n"] = cb(data.get("ip") == "No")
            ctx["cb_c_pn_y"] = cb(data.get("c_pn") == "Yes")
            ctx["cb_c_pn_n"] = cb(data.get("c_pn") == "No")
            ctx["cb_s_pn_y"] = cb(data.get("s_pn") == "Yes")
            ctx["cb_s_pn_n"] = cb(data.get("s_pn") == "No")
            ctx["cb_c_res_y"] = cb(data.get("c_res") == "Yes")
            ctx["cb_c_res_n"] = cb(data.get("c_res") == "No")
            ctx["cb_s_res_y"] = cb(data.get("s_res") == "Yes")
            ctx["cb_s_res_n"] = cb(data.get("s_res") == "No")
            ctx["cb_c_d_h"] = cb(data.get("c_d") == "Home")
            ctx["cb_c_d_f"] = cb(data.get("c_d") == "Facility")
            ctx["cb_s_d_h"] = cb(data.get("s_d") == "Home")
            ctx["cb_s_d_f"] = cb(data.get("s_d") == "Facility")
            ctx["cb_c_sp_y"] = cb(data.get("c_sp") == "Yes")
            ctx["cb_c_sp_n"] = cb(data.get("c_sp") == "No")
            ctx["cb_s_sp_y"] = cb(data.get("s_sp") == "Yes")
            ctx["cb_s_sp_n"] = cb(data.get("s_sp") == "No")
            ctx["cb_c_bur"] = cb(data.get("c_bur") == "Buried")
            ctx["cb_c_crem"] = cb(data.get("c_bur") == "Cremated")
            ctx["cb_s_bur"] = cb(data.get("s_bur") == "Buried")
            ctx["cb_s_crem"] = cb(data.get("s_bur") == "Cremated")
            ctx["cb_c_o_all"] = cb(data.get("c_org") == "All")
            ctx["cb_c_o_non"] = cb(data.get("c_org") == "None")
            ctx["cb_c_o_cer"] = cb(data.get("c_org") == "Certain")
            ctx["cb_s_o_all"] = cb(data.get("s_org") == "All")
            ctx["cb_s_o_non"] = cb(data.get("s_org") == "None")
            ctx["cb_s_o_cer"] = cb(data.get("s_org") == "Certain")

            c_op_vals = data.get("c_op", [])
            s_op_vals = data.get("s_op", [])
            ctx["cb_c_op_t"] = cb("Transplant" in c_op_vals)
            ctx["cb_c_op_r"] = cb("Research" in c_op_vals)
            ctx["cb_c_op_s"] = cb("Stem Cell/Cloning" in c_op_vals)
            ctx["cb_c_op_e"] = cb("Education" in c_op_vals)
            ctx["cb_s_op_t"] = cb("Transplant" in s_op_vals)
            ctx["cb_s_op_r"] = cb("Research" in s_op_vals)
            ctx["cb_s_op_s"] = cb("Stem Cell/Cloning" in s_op_vals)
            ctx["cb_s_op_e"] = cb("Education" in s_op_vals)

            ctx["cb_c_sui_y"] = cb(data.get("c_sui") == "Yes")
            ctx["cb_c_sui_n"] = cb(data.get("c_sui") == "No")
            ctx["cb_s_sui_y"] = cb(data.get("s_sui") == "Yes")
            ctx["cb_s_sui_n"] = cb(data.get("s_sui") == "No")
            ctx["cb_c_out_y"] = cb(data.get("c_out") == "Yes")
            ctx["cb_c_out_n"] = cb(data.get("c_out") == "No")
            ctx["cb_s_out_y"] = cb(data.get("s_out") == "Yes")
            ctx["cb_s_out_n"] = cb(data.get("s_out") == "No")
            ctx["cb_c_oth_y"] = cb(data.get("c_oth") == "Yes")
            ctx["cb_c_oth_n"] = cb(data.get("c_oth") == "No")
            ctx["cb_s_oth_y"] = cb(data.get("s_oth") == "Yes")
            ctx["cb_s_oth_n"] = cb(data.get("s_oth") == "No")
            ctx["cb_ls1_c"] = cb(data.get("ls_c") == LIFE_SUPPORT_OPTIONS[0])
            ctx["cb_ls2_c"] = cb(data.get("ls_c") == LIFE_SUPPORT_OPTIONS[1])
            ctx["cb_ls3_c"] = cb(data.get("ls_c") == LIFE_SUPPORT_OPTIONS[2])
            ctx["cb_ls1_s"] = cb(data.get("ls_s") == LIFE_SUPPORT_OPTIONS[0])
            ctx["cb_ls2_s"] = cb(data.get("ls_s") == LIFE_SUPPORT_OPTIONS[1])
            ctx["cb_ls3_s"] = cb(data.get("ls_s") == LIFE_SUPPORT_OPTIONS[2])

            # Fiduciary Checkboxes
            ctx["cb_c_hca_sep"] = cb(data.get("c_hca_act") == "Separate")
            ctx["cb_c_hca_jt"] = cb(data.get("c_hca_act") == "Jointly")
            ctx["cb_c_hca_maj"] = cb(data.get("chca_jt") == "Majority")
            ctx["cb_c_hca_ind"] = cb(data.get("chca_jt") == "Individual")
            ctx["cb_c_hca_un"] = cb(data.get("chca_jt") == "Unanimous")

            ctx["cb_s_hca_sep"] = cb(data.get("s_hca_act") == "Separate")
            ctx["cb_s_hca_jt"] = cb(data.get("s_hca_act") == "Jointly")
            ctx["cb_s_hca_maj"] = cb(data.get("shca_jt") == "Majority")
            ctx["cb_s_hca_ind"] = cb(data.get("shca_jt") == "Individual")
            ctx["cb_s_hca_un"] = cb(data.get("shca_jt") == "Unanimous")

            ctx["cb_c_poa_sep"] = cb(data.get("c_poa_act") == "Separate")
            ctx["cb_c_poa_jt"] = cb(data.get("c_poa_act") == "Jointly")
            ctx["cb_c_poa_maj"] = cb(data.get("cpoa_jt") == "Majority")
            ctx["cb_c_poa_ind"] = cb(data.get("cpoa_jt") == "Individual")
            ctx["cb_c_poa_un"] = cb(data.get("cpoa_jt") == "Unanimous")

            ctx["cb_s_poa_sep"] = cb(data.get("s_poa_act") == "Separate")
            ctx["cb_s_poa_jt"] = cb(data.get("s_poa_act") == "Jointly")
            ctx["cb_s_poa_maj"] = cb(data.get("spoa_jt") == "Majority")
            ctx["cb_s_poa_ind"] = cb(data.get("spoa_jt") == "Individual")
            ctx["cb_s_poa_un"] = cb(data.get("spoa_jt") == "Unanimous")

            ctx["cb_gop_sep"] = cb(data.get("gop_act") == "Separate")
            ctx["cb_gop_jt"] = cb(data.get("gop_act") == "Jointly")
            ctx["cb_gop_maj"] = cb(data.get("gopjt") == "Majority")
            ctx["cb_gop_ind"] = cb(data.get("gopjt") == "Individual")
            ctx["cb_gop_un"] = cb(data.get("gopjt") == "Unanimous")

            ctx["cb_goe_sep"] = cb(data.get("goe_act") == "Separate")
            ctx["cb_goe_jt"] = cb(data.get("goe_act") == "Jointly")
            ctx["cb_goe_maj"] = cb(data.get("goejt") == "Majority")
            ctx["cb_goe_ind"] = cb(data.get("goejt") == "Individual")
            ctx["cb_goe_un"] = cb(data.get("goejt") == "Unanimous")

            ctx["cb_tst_sep"] = cb(data.get("tst_act") == "Separate")
            ctx["cb_tst_jt"] = cb(data.get("tst_act") == "Jointly")
            ctx["cb_tst_maj"] = cb(data.get("tstjt") == "Majority")
            ctx["cb_tst_ind"] = cb(data.get("tstjt") == "Individual")
            ctx["cb_tst_un"] = cb(data.get("tstjt") == "Unanimous")

            ctx["cb_c_poaw_n"] = cb(data.get("c_poaw") == "Now")
            ctx["cb_c_poaw_i"] = cb(data.get("c_poaw") in ("Upon Incapacity", "Upon Your Incapacity"))
            ctx["cb_c_poag_y"] = cb(data.get("c_poag") == "Yes")
            ctx["cb_c_poag_n"] = cb(data.get("c_poag") == "No")
            ctx["cb_s_poaw_n"] = cb(data.get("s_poaw") == "Now")
            ctx["cb_s_poaw_i"] = cb(data.get("s_poaw") in ("Upon Incapacity", "Upon Your Incapacity"))
            ctx["cb_s_poag_y"] = cb(data.get("s_poag") == "Yes")
            ctx["cb_s_poag_n"] = cb(data.get("s_poag") == "No")

            ctx["cb_cd_fam"] = cb("Family" in data.get("cd_fail", []))
            ctx["cb_cd_char"] = cb("Charity" in data.get("cd_fail", []))
            ctx["cb_sd_fam"] = cb("Family" in data.get("sd_fail", []))
            ctx["cb_sd_char"] = cb("Charity" in data.get("sd_fail", []))

            for doc_key in [
                "doc_t", "doc_w", "doc_a", "doc_p", "doc_n", "doc_ub", "doc_nb",
                "doc_h", "doc_hd", "doc_nhd", "doc_tax", "doc_biz", "doc_ap", "doc_oth",
            ]:
                ctx[f"cb_{doc_key}"] = cb(data.get(doc_key, False))

            ctx["cb_am1_y"] = cb(False)
            ctx["cb_am1_n"] = cb(False)
            ctx["cb_buy_y"] = cb(False)
            ctx["cb_buy_n"] = cb(False)
            ctx["sst_age"] = ""
            ctx["cost_fee"] = ""
            ctx["rel_plan"] = ""
            ctx["cons_date"] = ""
            ctx["sign_dc"] = ""
            ctx["trust_type"] = ""

            # Inject Live Dynamic Tables (converting None -> "" and dropping completely blank rows)
            table_ctx_map = {
                "accounts": "accounts_data",
                "businesses": "businesses_data",
                "owed": "owed_data",
                "rentals": "rentals_data",
                "c_hc_agents": "c_hc_agents_data",
                "s_hc_agents": "s_hc_agents_data",
                "c_poa_agents": "c_poa_agents_data",
                "s_poa_agents": "s_poa_agents_data",
                "gop_agents": "gop_data",
                "goe_agents": "goe_data",
                "trustees": "trustees_data",
                "beneficiaries": "beneficiaries_data",
                "gifts": "gifts_data",
                "disinherited": "disinherited_data",
                "contacts": "contacts_data",
            }
            for ctx_name, state_key in table_ctx_map.items():
                ctx[ctx_name] = sanitize_table_rows(
                    data.get(state_key),
                    DEFAULT_KEYS[state_key],
                    drop_empty=True,
                )

            # File Processing
            input_template = "EP Q (with Fields) - Rev 7-17-26.docx"
            c_id_clean = str(data.get("c_id", "")).strip()
            safe_name = c_id_clean.replace(" ", "_") if c_id_clean else "Client"
            timestamp = datetime.now().strftime("%Y%m%d_%H%M")
            output_filename = f"{safe_name}_EP_Questionnaire_{timestamp}.docx"
            temp_path = output_filename

            try:
                doc = DocxTemplate(input_template)
                doc.render(context=ctx)
                doc.save(temp_path)

                msg = EmailMessage()
                msg["Subject"] = f"New EP Intake: {output_filename}"
                msg["From"] = SENDER_EMAIL
                msg["To"] = ", ".join(RECEIVER_EMAILS)

                body_text = (
                    "A new client intake questionnaire has been completed.\n\n"
                    "Please find two files attached:\n"
                    "1. The generated Word document.\n"
                    "2. A JSON data file containing all of the client's form inputs "
                    "(upload this back into the sidebar of the app to restore/edit the answers if needed)."
                )
                msg.set_content(body_text)

                with open(temp_path, "rb") as f:
                    msg.add_attachment(
                        f.read(),
                        maintype="application",
                        subtype="vnd.openxmlformats-officedocument.wordprocessingml.document",
                        filename=output_filename,
                    )

                email_json_data = json.dumps(build_current_snapshot(), indent=4)
                json_name = f"EP_Client_Data_{safe_name}.json"
                msg.add_attachment(
                    email_json_data.encode("utf-8"),
                    maintype="application",
                    subtype="json",
                    filename=json_name,
                )

                with smtplib.SMTP_SSL("smtp.gmail.com", 465) as smtp:
                    smtp.login(SENDER_EMAIL, SENDER_PASSWORD)
                    smtp.send_message(msg)

                if os.path.exists(temp_path):
                    os.remove(temp_path)
                st.success(
                    "✅ Success! The completed questionnaire and JSON backup have been securely emailed to your office."
                )

            except Exception as e:
                if os.path.exists(temp_path):
                    os.remove(temp_path)
                st.error(f"Error compiling document: {e}")

# --- Bottom Page Navigation Buttons (Previous Page / Next Page) ---
st.markdown("---")
b_col_prev, _, b_col_next = st.columns([1.2, 3.6, 1.2])

if current_page > 0:
    if b_col_prev.button("⬅ Previous Page", key=f"prev_page_{current_page}", use_container_width=True):
        target_page = current_page - 1

if current_page < len(PAGE_TITLES) - 1:
    if b_col_next.button("Next Page ➔", key=f"next_page_{current_page}", type="primary", use_container_width=True):
        target_page = current_page + 1

# --- Execute Page Transition After All Active Page Edits Have Been Captured ---
if target_page is not None:
    sync_table_bases()
    st.session_state["current_page"] = target_page
    st.session_state["draft_version"] += 1
    st.session_state["scroll_to_top"] = True
    st.rerun()

# --- Smoothly Scroll Back to Top After Changing Pages ---
if st.session_state.get("scroll_to_top"):
    st.session_state["scroll_to_top"] = False
    components.html(
        f"""
        <script>
            // Page switch scroll (v{st.session_state['draft_version']})
            try {{
                const main = window.parent.document.querySelector('section.main')
                    || window.parent.document.querySelector('[data-testid="stAppViewContainer"]');
                if (main) {{ main.scrollTo({{ top: 0, behavior: 'smooth' }}); }}
                window.parent.scrollTo({{ top: 0, behavior: 'smooth' }});
            }} catch (e) {{}}
        </script>
        """,
        height=0,
    )

# --- Populate Sidebar Save Draft Button with Latest Answers From All 6 Pages ---
json_data = json.dumps(build_current_snapshot(), indent=4)
c_id_for_file = str(st.session_state["form_data"].get("c_id", "")).strip()
client_fname = c_id_for_file.replace(" ", "_") if c_id_for_file else "Client"

save_draft_placeholder.download_button(
    label="⬇️ Save Draft to Computer",
    data=json_data,
    file_name=f"EP_Draft_{client_fname}.json",
    mime="application/json",
    type="primary",
)
