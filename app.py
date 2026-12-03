import copy
import json
import os
import smtplib
from datetime import datetime
from email.message import EmailMessage

import streamlit as st
from docxtpl import DocxTemplate

# --- Configuration & Credentials ---
SENDER_EMAIL = "shekerlianlaw@gmail.com"
SENDER_PASSWORD = st.secrets["email_password"]
RECEIVER_EMAILS = ["edwin@barthattorneys.com", "anu@barthattorneys.com"]

# --- Default Session State Values ---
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
    "c_org": "All", "s_org": "All", "c_op": "Transplant", "s_op": "Transplant",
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

    # Dynamic Tables Base Data (kept immutable during normal editing so st.data_editor never resets)
    "accounts_data": [{"What Type of Account": "", "Approximate Value": "", "Institution": "", "Owner (Husband/Wife/Both)": ""}],
    "businesses_data": [{
        "Entity Name": "", "Entity Type": "", "Date Started": "", "Entity #": "", "Filing State(s)": "",
        "Tax Election": "", "% Owned": "", "Principal Activity of the Business": "", "Approximate Value": "",
        "Do You Have a Succession Plan?": "", "Do You Have a Disaster Plan?": ""
    }],
    "owed_data": [{
        "Who Owes You": "", "Amount": "", "Date": "", "Is it a Secured Debt": "",
        " of the Loan": "", "Do You Want Your Trustee to Make Sure it is Paid Back After Your Death?": ""
    }],
    "rentals_data": [{
        "Address": "", "Value": "", "County": "", "Move Date": "",
        "Equity %": "", "Basis (Purchase Price + Cost of Improvements - Depreciation)": "", "Capital Gain (Current Value - Basis)": ""
    }],
    "c_hc_agents_data": [{"Name": ""}],
    "s_hc_agents_data": [{"Name": ""}],
    "c_poa_agents_data": [{"Name": ""}],
    "s_poa_agents_data": [{"Name": ""}],
    "gop_data": [{"Name": ""}],
    "goe_data": [{"Name": ""}],
    "trustees_data": [{"Name": ""}],
    "beneficiaries_data": [{
        "Bene Name": "", "Are They a US Citizen?": "", "% or $ Amount": "", "If he/she Dies, then to Whom": "",
        "If Other, name": "", "If they die, then to whom?": "", "Are they receiving any gov benefits?": "", "Should they inherit in trust (protects inheritance) or outright (no protection)": ""
    }],
    "gifts_data": [{
        "Description of Gift": "", "To Whom": "", "At the Death of (H/W/Both)": "",
        "Should they inherit in trust or outright": "", "If they die, then lapse or to someone else": "", "Someone Else's Name": ""
    }],
    "disinherited_data": [{"Name": "", "Relation": "", "Reason": ""}],
    "contacts_data": [{
        "Full Legal Name": "", "DOB": "", "Relation to You": "",
        "Related to (Client/Spouse/Both)": "", "Mailing Address": "", "Phone #": "", "Email": ""
    }],
}

TABLE_KEYS = {
    "accounts_data", "businesses_data", "owed_data", "rentals_data",
    "c_hc_agents_data", "s_hc_agents_data", "c_poa_agents_data", "s_poa_agents_data",
    "gop_data", "goe_data", "trustees_data",
    "beneficiaries_data", "gifts_data", "disinherited_data", "contacts_data",
}

LIFE_SUPPORT_OPTIONS = [
    "No life support for any reason",
    "Life support for as long as legally possible",
    "Life support only if it results in relatively full recovery in a reasonably short time",
]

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
    "c_op": ["Transplant", "Research", "Stem Cell/Cloning", "Education"],
    "s_op": ["Transplant", "Research", "Stem Cell/Cloning", "Education"],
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
    "c_poaw": ["Now", "Upon Incapacity"], "s_poaw": ["Now", "Upon Incapacity"],
    "c_poag": ["Yes", "No"], "s_poag": ["Yes", "No"],
    "gop_act": ["Separate", "Jointly"], "goe_act": ["Separate", "Jointly"],
    "gopjt": ["Majority", "Individual", "Unanimous"],
    "goejt": ["Majority", "Individual", "Unanimous"],
    "tst_act": ["Separate", "Jointly"],
    "tstjt": ["Majority", "Individual", "Unanimous"],
}


def init_session_state():
    """Initialize all form state keys with deep copies so sessions stay isolated."""
    for key, val in DEFAULT_KEYS.items():
        if key not in st.session_state:
            st.session_state[key] = copy.deepcopy(val)
    if "draft_version" not in st.session_state:
        st.session_state["draft_version"] = 0
    if "last_loaded_draft_id" not in st.session_state:
        st.session_state["last_loaded_draft_id"] = None


def cb(condition):
    """Return a checked or unchecked ballot box symbol."""
    return "☑" if condition else "☐"


def sanitize_table_rows(rows, default_rows, drop_empty=False):
    """Replace None cells (from newly added rows) with empty strings."""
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


def render_dynamic_table(state_key, editor_prefix):
    """
    Render a dynamic st.data_editor without overwriting its own input data.

    By keeping st.session_state[state_key] unchanged during normal editing and
    storing the returned list separately in `edited_tables`, Streamlit preserves
    every cell edit instead of resetting the widget on every other rerun.
    """
    version = st.session_state["draft_version"]
    return st.data_editor(
        st.session_state[state_key],
        num_rows="dynamic",
        use_container_width=True,
        key=f"{editor_prefix}_v{version}",
    )


# --- Main App Interface ---
st.set_page_config(page_title="BarthCalderon Intake Form", layout="wide")
init_session_state()

# --- Sidebar: Draft Restore System ---
with st.sidebar:
    st.header("💾 Save & Resume Progress")
    st.write("Upload a `.json` file here to instantly restore your answers.")
    draft_file = st.file_uploader("Upload Draft File", type=["json"], key="draft_uploader")

    # Only apply an uploaded draft once per file so later edits are never overwritten
    if draft_file is not None and draft_file.file_id != st.session_state["last_loaded_draft_id"]:
        try:
            saved_data = json.load(draft_file)
            for k, v in saved_data.items():
                if k not in DEFAULT_KEYS:
                    continue
                if k in TABLE_KEYS:
                    st.session_state[k] = sanitize_table_rows(v, DEFAULT_KEYS[k], drop_empty=False)
                elif k in VALID_OPTIONS:
                    st.session_state[k] = v if v in VALID_OPTIONS[k] else DEFAULT_KEYS[k]
                elif k in ("cd_fail", "sd_fail"):
                    st.session_state[k] = [x for x in v if x in ("Family", "Charity")] if isinstance(v, list) else []
                else:
                    st.session_state[k] = v

            # Bump version so all st.data_editor widgets cleanly load the restored tables
            st.session_state["draft_version"] += 1
            st.session_state["last_loaded_draft_id"] = draft_file.file_id
            st.rerun()
        except Exception:
            st.error("Error loading draft. Please ensure it is a valid `.json` draft file.")

    if draft_file is not None and draft_file.file_id == st.session_state["last_loaded_draft_id"]:
        st.success("✅ Draft loaded! Your answers have been fully restored.")

    st.markdown("---")
    # Placeholder filled at the bottom of the script after all dynamic tables return latest edits
    save_draft_placeholder = st.empty()

st.title("BarthCalderon Estate Planning Questionnaire")
st.markdown(
    "<mark style='background-color: yellow; font-weight: bold; padding: 2px 5px;'>"
    "PROGRESS IS NOT AUTOMATICALLY SAVED. YOU MUST SAVE IT VIA THE LEFT SIDEBAR OR ALL YOUR PROGRESS WILL BE LOST"
    "</mark>",
    unsafe_allow_html=True,
)
st.markdown("---")

# Holds the live edited values returned by each st.data_editor on this run
edited_tables = {}

t_client, t_assets, t_health, t_fiduciaries, t_distrib, t_admin = st.tabs([
    "1. Client & Spouse", "2. Assets & Real Estate", "3. Health & Agents",
    "4. Guardians & Trustees", "5. Beneficiaries & Gifts", "6. Admin & General"
])

with t_client:
    st.subheader("Client Information")
    c1, c2, c3 = st.columns(3)
    c1.text_input("Client name as it appears on your ID", key="c_id")
    c2.text_input("Client DOB", key="c_dob")
    c3.text_input("Client Birth State/Country", key="c_pob")

    c4, c5 = st.columns(2)
    c4.text_input("Client Residence Address", key="c_address")
    c5.text_input("Client Residence County", key="c_county")
    st.text_input("Client Mailing Address (if different)", key="c_mailing")

    c6, c7 = st.columns(2)
    c6.text_input("Client Primary Phone", key="c_phone")
    c7.text_input("Client Email Address", key="c_email")

    c8, c9, c10, c11 = st.columns(4)
    c8.radio("Client Gender", ["Male", "Female"], key="c_gen")
    c9.radio("Client US Citizen?", ["Yes", "No"], key="c_cit")
    c10.radio("Client Widowed/Divorced?", ["No", "Yes"], key="c_wid")
    c11.radio("Client Over 63?", ["No", "Yes"], key="c_63")

    st.text_input(
        "Name of most recent former spouses & date of divorce or death",
        key="c_former_spouses",
    )

    c12, c13 = st.columns(2)
    c12.text_input("Client Approx. Income", key="c_income")
    c13.text_input("Client Court Ordered Obligations", key="c_obligations")

    st.markdown("---")
    st.subheader("Spouse Information")
    s1, s2, s3 = st.columns(3)
    s1.text_input("Spouse name as it appears on your ID", key="s_id")
    s2.text_input("Spouse DOB", key="s_dob")
    s3.text_input("Spouse Birth State/Country", key="s_pob")

    s4, s5 = st.columns(2)
    s4.text_input("Spouse Residence Address", key="s_address")
    s5.text_input("Spouse Residence County", key="s_county")
    st.text_input("Spouse Mailing Address", key="s_mailing")

    s6, s7 = st.columns(2)
    s6.text_input("Spouse Phone", key="s_phone")
    s7.text_input("Spouse Email", key="s_email")

    s8, s9, s10, s11 = st.columns(4)
    s8.radio("Spouse Gender", ["Male", "Female"], key="s_gen")
    s9.radio("Spouse US Citizen?", ["Yes", "No"], key="s_cit")
    s10.radio("Spouse Widowed/Divorced?", ["No", "Yes"], key="s_wid")
    s11.radio("Spouse Over 63?", ["No", "Yes"], key="s_63")

    st.text_input("Spouse Name of most recent former spouses & date of divorce or death", key="s_former_spouses")

    s12, s13 = st.columns(2)
    s12.text_input("Spouse Approx. Income", key="s_income")
    s13.text_input("Spouse Court Obligations", key="s_obligations")

with t_assets:
    st.subheader("Trust History")
    ta1, ta2 = st.columns(2)
    ta1.radio("Do you already have a trust?", ["No", "Yes"], key="prior_trust")
    ta2.text_input("If yes, what Amendment/Restatement # is this", key="t_amend_num")
    st.text_input("If no, what is your desired name of the trust. The ___________ Trust", key="t_desired_name")
    st.text_area("Why do you want a trust?", key="t_reason")

    st.markdown("---")
    st.subheader("List All Financial Accounts You Own")
    ta3, ta4 = st.columns(2)
    ta3.radio("Have you had your life insurance reviewed recently?", ["Yes", "No", "Not Applicable"], key="li_rev")
    ta4.radio("Do you want a recommendation for a financial advisor?", ["Yes", "No", "Not Applicable"], key="inv_rev")

    edited_tables["accounts_data"] = render_dynamic_table("accounts_data", "accounts_editor")

    st.markdown("---")
    st.subheader("List All Business Interests You Have Any Ownership In")
    edited_tables["businesses_data"] = render_dynamic_table("businesses_data", "biz_editor")

    st.markdown("---")
    st.subheader("List Any Significant Amounts of Money Owed to You")
    edited_tables["owed_data"] = render_dynamic_table("owed_data", "owed_editor")

    st.markdown("---")
    st.subheader("List All Real Estate You Have Any Ownership In")
    st.radio("Do you have a homestead declaration filed with the county for your primary home to protect the equity from lawsuits?", ["Yes", "No"], key="hs_decl")

    st.write("**Primary Residence**")
    st.text_input("Primary Residence Address", key="re_pri_addr")
    re1, re2, re3, re4, re5 = st.columns(5)
    re1.text_input("Approximate Value", key="re_pri_val")
    re2.text_input("County", key="re_pri_cnty")
    re3.text_input("Move In Date", key="re_pri_move")
    re4.text_input("Equity %", key="re_pri_eq")
    re5.text_input("Basis (Purchase Price + Cost of Improvements)", key="re_pri_basis")
    st.text_input("Capital Gain (Current Value - Basis)", key="re_pri_gain")

    st.write("**Secondary Residence**")
    st.text_input("Secondary Residence Address", key="re_sec_addr")
    re6, re7, re8, re9, re10 = st.columns(5)
    re6.text_input("Sec Approximate Value", key="re_sec_val")
    re7.text_input("Sec County", key="re_sec_cnty")
    re8.text_input("Sec Move Date", key="re_sec_move")
    re9.text_input("Sec Equity %", key="re_sec_eq")
    re10.text_input("Sec Basis (Purchase Price + Cost of Improvements)", key="re_sec_basis")
    st.text_input("Capital Gain (Current Value - Basis)", key="re_sec_gain")

    st.write("**Rental Properties**")
    edited_tables["rentals_data"] = render_dynamic_table("rentals_data", "rentals_editor")

    st.markdown("---")
    st.subheader("Other Assets")
    st.radio("Will you inherit any assets from anyone else in a trust?", ["Yes", "No"], key="inh")
    st.radio("Do you own any intellectual property (Patents, Trademarks, Etc.)?", ["Yes", "No"], key="ip")
    st.text_area("Any Other Assets Worth More Than $30,000", key="oth_assets")

with t_health:
    st.subheader("Health Directives")
    h1, h2 = st.columns(2)
    h1.radio("Client do you have any objection to pain meds if you are in pain?", ["No", "Yes"], key="c_pn")
    h2.radio("Spouse do you have any objection to pain meds if you are in pain?", ["No", "Yes"], key="s_pn")
    h1.radio("Client if you are found unresponsive, do you want EMT's to try to resuscitate you?", ["Yes", "No"], key="c_res")
    h2.radio("Spouse if you are found unresponsive, do you want EMT's to try to resuscitate you?", ["Yes", "No"], key="s_res")
    h1.radio("Client where do you prefer to die?", ["Home", "Facility"], key="c_d")
    h2.radio("Spouse where do you prefer to die?", ["Home", "Facility"], key="s_d")
    h1.radio("Client can any Dr. treat you in an emergency, or do they need to consult a specialist first?", ["Yes", "No"], key="c_sp")
    h2.radio("Spouse can any Dr. treat you in an emergency, or do they need to consult a specialist first?", ["Yes", "No"], key="s_sp")

    st.text_input(
        "If you marked that a specialist needs to be consulted, please provide his/her name, phone, email, & address:",
        key="hc_spec_info",
    )

    h3, h4 = st.columns(2)
    h3.radio("Client do you want to be:", ["Buried", "Cremated"], key="c_bur")
    h4.radio("Spouse do you want to be:", ["Buried", "Cremated"], key="s_bur")

    st.text_input(
        "If you have a prepaid funeral or disposition, please provide the contract number, organization, and contact info:",
        key="hc_prepaid",
    )
    st.text_input(
        "If you do not have prepaid arrangements, how do you want your remains to be disposed of:",
        key="hc_no_prepaid",
    )

    h5, h6 = st.columns(2)
    h5.radio("Client do you want to donate organs?", ["All", "None", "Certain"], key="c_org")
    h6.radio("Spouse do you want to donate organs?", ["All", "None", "Certain"], key="s_org")

    h7, h8 = st.columns(2)
    h7.radio("Client for what purpose(s) (Select All That Apply)", ["Transplant", "Research", "Stem Cell/Cloning", "Education"], key="c_op")
    h8.radio("Spouse for what purpose(s) (Select All That Apply)", ["Transplant", "Research", "Stem Cell/Cloning", "Education"], key="s_op")

    st.text_input(
        "If you have any restrictions on organ donation (including full body donation), please provide details here:",
        key="hc_organs_list",
    )

    h7a, h8a = st.columns(2)
    h7a.radio("Client if the law allows it, are you open to assisted suicide if you are dying and in extreme pain?", ["Yes", "No"], key="c_sui")
    h8a.radio("Spouse if the law allows it, are you open to assisted suicide if you are dying and in extreme pain?", ["Yes", "No"], key="s_sui")
    h7a.radio("Client do you want to make sure you spend time outdoors if you are incapacitated?", ["Yes", "No"], key="c_out")
    h8a.radio("Spouse do you want to make sure you spend time outdoors if you are incapacitated?", ["Yes", "No"], key="s_out")
    h7a.radio("Client do you want to make sure you have social interaction if you are incapacitated?", ["Yes", "No"], key="c_oth")
    h8a.radio("Spouse do you want to make sure you have social interaction if you are incapacitated?", ["Yes", "No"], key="s_oth")

    st.text_input(
        "Are you allergic to medications or anything found in a Dr.'s office or hospital:",
        key="hc_allergies",
    )

    st.write("")
    h9, h10 = st.columns(2)
    h9.radio("Client Life Support Choice", LIFE_SUPPORT_OPTIONS, key="ls_c")
    h10.radio("Spouse Life Support Choice", LIFE_SUPPORT_OPTIONS, key="ls_s")

    st.markdown("---")
    st.subheader("Healthcare Agents")
    st.write("Client Healthcare Agents")
    edited_tables["c_hc_agents_data"] = render_dynamic_table("c_hc_agents_data", "chc_editor")
    c_h1, c_h2 = st.columns(2)
    c_h1.selectbox("Client how do you want the above healthcare agents to act", ["Separate", "Jointly"], key="c_hca_act")
    c_h2.selectbox("If Jointly", ["Majority", "Individual", "Unanimous"], key="chca_jt")

    st.write("Spouse Healthcare Agents")
    edited_tables["s_hc_agents_data"] = render_dynamic_table("s_hc_agents_data", "shc_editor")
    s_h1, s_h2 = st.columns(2)
    s_h1.selectbox("Spouse how do you want the above healthcare agents to act", ["Separate", "Jointly"], key="s_hca_act")
    s_h2.selectbox("If Jointly", ["Majority", "Individual", "Unanimous"], key="shca_jt")

    st.markdown("---")
    st.subheader("Financial Power of Attorney Agents")
    st.write("Client POA Agents")
    edited_tables["c_poa_agents_data"] = render_dynamic_table("c_poa_agents_data", "cpoa_editor")
    c_p1, c_p2, c_p3 = st.columns(3)
    c_p1.selectbox("Client how do you want the above POA agents to act", ["Separate", "Jointly"], key="c_poa_act")
    c_p2.selectbox("If Jointly", ["Majority", "Individual", "Unanimous"], key="cpoa_jt")
    c_p3.radio("Client when do you want the power to take effect", ["Now", "Upon Your Incapacity"], key="c_poaw")
    st.radio("Client do you want your POA Agent to be able to make gifts on your behalf?", ["Yes", "No"], key="c_poag")

    st.write("Spouse POA Agents")
    edited_tables["s_poa_agents_data"] = render_dynamic_table("s_poa_agents_data", "spoa_editor")
    s_p1, s_p2, s_p3 = st.columns(3)
    s_p1.selectbox("Spouse how do you want the above POA agents to act", ["Separate", "Jointly"], key="s_poa_act")
    s_p2.selectbox("If Jointly", ["Majority", "Individual", "Unanimous"], key="spoa_jt")
    s_p3.radio("Spouse when do you want the power to take effect", ["Now", "Upon Your Incapacity"], key="s_poaw")
    st.radio("Spouse do you want your POA Agent to be able to make gifts on your behalf?", ["Yes", "No"], key="s_poag")

with t_fiduciaries:
    st.subheader("Guardians of the Person (Who will have physical custody)")
    edited_tables["gop_data"] = render_dynamic_table("gop_data", "gop_editor")
    gop_1, gop_2 = st.columns(2)
    gop_1.selectbox("GOP Act", ["Separate", "Jointly"], key="gop_act")
    gop_2.selectbox("If Jointly", ["Majority", "Individual", "Unanimous"], key="gopjt")

    st.subheader("Guardians of the Estate (Who will control the money)")
    edited_tables["goe_data"] = render_dynamic_table("goe_data", "goe_editor")
    goe_1, goe_2 = st.columns(2)
    goe_1.selectbox("GOE Act", ["Separate", "Jointly"], key="goe_act")
    goe_2.selectbox("If Jointly", ["Majority", "Individual", "Unanimous"], key="goejt")

    st.subheader("Trustee(s) (Who is in charge when you become incapacitated or die)")
    edited_tables["trustees_data"] = render_dynamic_table("trustees_data", "tst_editor")
    tst_1, tst_2 = st.columns(2)
    tst_1.selectbox("How should the above trustees act?", ["Separate", "Jointly"], key="tst_act")
    tst_2.selectbox("If Jointly", ["Majority", "Individual", "Unanimous"], key="tstjt")
    st.text_input("Do you want the trustee to be compensated; and if so, how? ($ Amount, Percentage, Reasonably, Hourly)", key="tst_comp")

with t_distrib:
    st.subheader("Beneficiaries")
    edited_tables["beneficiaries_data"] = render_dynamic_table("beneficiaries_data", "ben_editor")
    st.text_input("Pets Instructions", key="pets_instructions")

    st.subheader("Specific Gifts")
    edited_tables["gifts_data"] = render_dynamic_table("gifts_data", "gifts_editor")

    st.subheader("Disinheritance")
    st.multiselect(
        "Client if everyone listed dies, rather than the assets going to the state, would you rather the assets go to heirs, charity, or both:",
        ["Family", "Charity"],
        key="cd_fail",
    )
    st.multiselect(
        "Spouse if everyone listed dies, rather than the assets going to the state, would you rather the assets go to heirs, charity, or both:",
        ["Family", "Charity"],
        key="sd_fail",
    )

    edited_tables["disinherited_data"] = render_dynamic_table("disinherited_data", "dis_editor")
    st.text_input("What Charity or Charitable Purposes?", key="char_cause")

with t_admin:
    st.subheader("Contacts (Please list all of the following information for everyone you have named in this form (other than yourselves)):")
    edited_tables["contacts_data"] = render_dynamic_table("contacts_data", "contacts_editor")

    st.subheader("General Information")
    st.text_input("Who Should we Thank for Referring You to Us?", key="ref_src")

    # --- Build Latest Full Snapshot (for both Draft Saving and Final Email Backup) ---
    def build_current_snapshot():
        snapshot = {}
        for k in DEFAULT_KEYS:
            if k in TABLE_KEYS:
                snapshot[k] = sanitize_table_rows(edited_tables.get(k), DEFAULT_KEYS[k], drop_empty=False)
            else:
                snapshot[k] = st.session_state.get(k, DEFAULT_KEYS[k])
        return snapshot

    # --- SUBMIT BUTTON ---
    st.markdown("---")
    st.subheader("Submit Questionnaire")

    submit = st.button("Generate Documents & Email Results", type="primary")

    if submit:
        with st.spinner("Generating document and emailing securely..."):
            ctx = {}

            # General string mappings straight from session_state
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
                "gop_act", "gopjt", "goe_act", "goejt", "tst_act", "tstjt"
            ]
            for k in text_keys:
                ctx[k] = st.session_state.get(k, "")

            # Logic Checkboxes / Radios
            ctx['cb_c_male'] = cb(st.session_state.get('c_gen') == "Male")
            ctx['cb_c_female'] = cb(st.session_state.get('c_gen') == "Female")
            ctx['cb_c_cit_y'] = cb(st.session_state.get('c_cit') == "Yes")
            ctx['cb_c_cit_n'] = cb(st.session_state.get('c_cit') == "No")
            ctx['cb_c_wid_y'] = cb(st.session_state.get('c_wid') == "Yes")
            ctx['cb_c_wid_n'] = cb(st.session_state.get('c_wid') == "No")
            ctx['cb_c_63_y'] = cb(st.session_state.get('c_63') == "Yes")
            ctx['cb_c_63_n'] = cb(st.session_state.get('c_63') == "No")
            ctx['cb_s_male'] = cb(st.session_state.get('s_gen') == "Male")
            ctx['cb_s_female'] = cb(st.session_state.get('s_gen') == "Female")
            ctx['cb_s_cit_y'] = cb(st.session_state.get('s_cit') == "Yes")
            ctx['cb_s_cit_n'] = cb(st.session_state.get('s_cit') == "No")
            ctx['cb_s_wid_y'] = cb(st.session_state.get('s_wid') == "Yes")
            ctx['cb_s_wid_n'] = cb(st.session_state.get('s_wid') == "No")
            ctx['cb_s_63_y'] = cb(st.session_state.get('s_63') == "Yes")
            ctx['cb_s_63_n'] = cb(st.session_state.get('s_63') == "No")
            ctx['cb_prior_trust_y'] = cb(st.session_state.get('prior_trust') == "Yes")
            ctx['cb_prior_trust_n'] = cb(st.session_state.get('prior_trust') == "No")
            ctx['cb_li_rev_y'] = cb(st.session_state.get('li_rev') == "Yes")
            ctx['cb_li_rev_n'] = cb(st.session_state.get('li_rev') in ["No", "Not Applicable"])
            ctx['cb_inv_rev_y'] = cb(st.session_state.get('inv_rev') == "Yes")
            ctx['cb_inv_rev_n'] = cb(st.session_state.get('inv_rev') in ["No", "Not Applicable"])
            ctx['cb_hs_y'] = cb(st.session_state.get('hs_decl') == "Yes")
            ctx['cb_hs_n'] = cb(st.session_state.get('hs_decl') == "No")
            ctx['cb_inh_y'] = cb(st.session_state.get('inh') == "Yes")
            ctx['cb_inh_n'] = cb(st.session_state.get('inh') == "No")
            ctx['cb_ip_y'] = cb(st.session_state.get('ip') == "Yes")
            ctx['cb_ip_n'] = cb(st.session_state.get('ip') == "No")
            ctx['cb_c_pn_y'] = cb(st.session_state.get('c_pn') == "Yes")
            ctx['cb_c_pn_n'] = cb(st.session_state.get('c_pn') == "No")
            ctx['cb_s_pn_y'] = cb(st.session_state.get('s_pn') == "Yes")
            ctx['cb_s_pn_n'] = cb(st.session_state.get('s_pn') == "No")
            ctx['cb_c_res_y'] = cb(st.session_state.get('c_res') == "Yes")
            ctx['cb_c_res_n'] = cb(st.session_state.get('c_res') == "No")
            ctx['cb_s_res_y'] = cb(st.session_state.get('s_res') == "Yes")
            ctx['cb_s_res_n'] = cb(st.session_state.get('s_res') == "No")
            ctx['cb_c_d_h'] = cb(st.session_state.get('c_d') == "Home")
            ctx['cb_c_d_f'] = cb(st.session_state.get('c_d') == "Facility")
            ctx['cb_s_d_h'] = cb(st.session_state.get('s_d') == "Home")
            ctx['cb_s_d_f'] = cb(st.session_state.get('s_d') == "Facility")
            ctx['cb_c_sp_y'] = cb(st.session_state.get('c_sp') == "Yes")
            ctx['cb_c_sp_n'] = cb(st.session_state.get('c_sp') == "No")
            ctx['cb_s_sp_y'] = cb(st.session_state.get('s_sp') == "Yes")
            ctx['cb_s_sp_n'] = cb(st.session_state.get('s_sp') == "No")
            ctx['cb_c_bur'] = cb(st.session_state.get('c_bur') == "Buried")
            ctx['cb_c_crem'] = cb(st.session_state.get('c_bur') == "Cremated")
            ctx['cb_s_bur'] = cb(st.session_state.get('s_bur') == "Buried")
            ctx['cb_s_crem'] = cb(st.session_state.get('s_bur') == "Cremated")
            ctx['cb_c_o_all'] = cb(st.session_state.get('c_org') == "All")
            ctx['cb_c_o_non'] = cb(st.session_state.get('c_org') == "None")
            ctx['cb_c_o_cer'] = cb(st.session_state.get('c_org') == "Certain")
            ctx['cb_s_o_all'] = cb(st.session_state.get('s_org') == "All")
            ctx['cb_s_o_non'] = cb(st.session_state.get('s_org') == "None")
            ctx['cb_s_o_cer'] = cb(st.session_state.get('s_org') == "Certain")
            ctx['cb_c_op_t'] = cb(st.session_state.get('c_op') == "Transplant")
            ctx['cb_c_op_r'] = cb(st.session_state.get('c_op') == "Research")
            ctx['cb_c_op_s'] = cb(st.session_state.get('c_op') == "Stem Cell/Cloning")
            ctx['cb_c_op_e'] = cb(st.session_state.get('c_op') == "Education")
            ctx['cb_s_op_t'] = cb(st.session_state.get('s_op') == "Transplant")
            ctx['cb_s_op_r'] = cb(st.session_state.get('s_op') == "Research")
            ctx['cb_s_op_s'] = cb(st.session_state.get('s_op') == "Stem Cell/Cloning")
            ctx['cb_s_op_e'] = cb(st.session_state.get('s_op') == "Education")
            ctx['cb_c_sui_y'] = cb(st.session_state.get('c_sui') == "Yes")
            ctx['cb_c_sui_n'] = cb(st.session_state.get('c_sui') == "No")
            ctx['cb_s_sui_y'] = cb(st.session_state.get('s_sui') == "Yes")
            ctx['cb_s_sui_n'] = cb(st.session_state.get('s_sui') == "No")
            ctx['cb_c_out_y'] = cb(st.session_state.get('c_out') == "Yes")
            ctx['cb_c_out_n'] = cb(st.session_state.get('c_out') == "No")
            ctx['cb_s_out_y'] = cb(st.session_state.get('s_out') == "Yes")
            ctx['cb_s_out_n'] = cb(st.session_state.get('s_out') == "No")
            ctx['cb_c_oth_y'] = cb(st.session_state.get('c_oth') == "Yes")
            ctx['cb_c_oth_n'] = cb(st.session_state.get('c_oth') == "No")
            ctx['cb_s_oth_y'] = cb(st.session_state.get('s_oth') == "Yes")
            ctx['cb_s_oth_n'] = cb(st.session_state.get('s_oth') == "No")
            ctx['cb_ls1_c'] = cb(st.session_state.get('ls_c') == LIFE_SUPPORT_OPTIONS[0])
            ctx['cb_ls2_c'] = cb(st.session_state.get('ls_c') == LIFE_SUPPORT_OPTIONS[1])
            ctx['cb_ls3_c'] = cb(st.session_state.get('ls_c') == LIFE_SUPPORT_OPTIONS[2])
            ctx['cb_ls1_s'] = cb(st.session_state.get('ls_s') == LIFE_SUPPORT_OPTIONS[0])
            ctx['cb_ls2_s'] = cb(st.session_state.get('ls_s') == LIFE_SUPPORT_OPTIONS[1])
            ctx['cb_ls3_s'] = cb(st.session_state.get('ls_s') == LIFE_SUPPORT_OPTIONS[2])

            # Fiduciary Checkboxes
            ctx['cb_c_hca_sep'] = cb(st.session_state.get('c_hca_act') == "Separate")
            ctx['cb_c_hca_jt'] = cb(st.session_state.get('c_hca_act') == "Jointly")
            ctx['cb_c_hca_maj'] = cb(st.session_state.get('chca_jt') == "Majority")
            ctx['cb_c_hca_ind'] = cb(st.session_state.get('chca_jt') == "Individual")
            ctx['cb_c_hca_un'] = cb(st.session_state.get('chca_jt') == "Unanimous")

            ctx['cb_s_hca_sep'] = cb(st.session_state.get('s_hca_act') == "Separate")
            ctx['cb_s_hca_jt'] = cb(st.session_state.get('s_hca_act') == "Jointly")
            ctx['cb_s_hca_maj'] = cb(st.session_state.get('shca_jt') == "Majority")
            ctx['cb_s_hca_ind'] = cb(st.session_state.get('shca_jt') == "Individual")
            ctx['cb_s_hca_un'] = cb(st.session_state.get('shca_jt') == "Unanimous")

            ctx['cb_c_poa_sep'] = cb(st.session_state.get('c_poa_act') == "Separate")
            ctx['cb_c_poa_jt'] = cb(st.session_state.get('c_poa_act') == "Jointly")
            ctx['cb_c_poa_maj'] = cb(st.session_state.get('cpoa_jt') == "Majority")
            ctx['cb_c_poa_ind'] = cb(st.session_state.get('cpoa_jt') == "Individual")
            ctx['cb_c_poa_un'] = cb(st.session_state.get('cpoa_jt') == "Unanimous")

            ctx['cb_s_poa_sep'] = cb(st.session_state.get('s_poa_act') == "Separate")
            ctx['cb_s_poa_jt'] = cb(st.session_state.get('s_poa_act') == "Jointly")
            ctx['cb_s_poa_maj'] = cb(st.session_state.get('spoa_jt') == "Majority")
            ctx['cb_s_poa_ind'] = cb(st.session_state.get('spoa_jt') == "Individual")
            ctx['cb_s_poa_un'] = cb(st.session_state.get('spoa_jt') == "Unanimous")

            ctx['cb_gop_sep'] = cb(st.session_state.get('gop_act') == "Separate")
            ctx['cb_gop_jt'] = cb(st.session_state.get('gop_act') == "Jointly")
            ctx['cb_gop_maj'] = cb(st.session_state.get('gopjt') == "Majority")
            ctx['cb_gop_ind'] = cb(st.session_state.get('gopjt') == "Individual")
            ctx['cb_gop_un'] = cb(st.session_state.get('gopjt') == "Unanimous")

            ctx['cb_goe_sep'] = cb(st.session_state.get('goe_act') == "Separate")
            ctx['cb_goe_jt'] = cb(st.session_state.get('goe_act') == "Jointly")
            ctx['cb_goe_maj'] = cb(st.session_state.get('goejt') == "Majority")
            ctx['cb_goe_ind'] = cb(st.session_state.get('goejt') == "Individual")
            ctx['cb_goe_un'] = cb(st.session_state.get('goejt') == "Unanimous")

            ctx['cb_tst_sep'] = cb(st.session_state.get('tst_act') == "Separate")
            ctx['cb_tst_jt'] = cb(st.session_state.get('tst_act') == "Jointly")
            ctx['cb_tst_maj'] = cb(st.session_state.get('tstjt') == "Majority")
            ctx['cb_tst_ind'] = cb(st.session_state.get('tstjt') == "Individual")
            ctx['cb_tst_un'] = cb(st.session_state.get('tstjt') == "Unanimous")

            ctx['cb_c_poaw_n'] = cb(st.session_state.get('c_poaw') == "Now")
            ctx['cb_c_poaw_i'] = cb(st.session_state.get('c_poaw') == "Upon Incapacity")
            ctx['cb_c_poag_y'] = cb(st.session_state.get('c_poag') == "Yes")
            ctx['cb_c_poag_n'] = cb(st.session_state.get('c_poag') == "No")
            ctx['cb_s_poaw_n'] = cb(st.session_state.get('s_poaw') == "Now")
            ctx['cb_s_poaw_i'] = cb(st.session_state.get('s_poaw') == "Upon Incapacity")
            ctx['cb_s_poag_y'] = cb(st.session_state.get('s_poag') == "Yes")
            ctx['cb_s_poag_n'] = cb(st.session_state.get('s_poag') == "No")

            ctx['cb_cd_fam'] = cb("Family" in st.session_state.get('cd_fail', []))
            ctx['cb_cd_char'] = cb("Charity" in st.session_state.get('cd_fail', []))
            ctx['cb_sd_fam'] = cb("Family" in st.session_state.get('sd_fail', []))
            ctx['cb_sd_char'] = cb("Charity" in st.session_state.get('sd_fail', []))

            for doc_key in [
                "doc_t", "doc_w", "doc_a", "doc_p", "doc_n", "doc_ub", "doc_nb",
                "doc_h", "doc_hd", "doc_nhd", "doc_tax", "doc_biz", "doc_ap", "doc_oth"
            ]:
                ctx[f'cb_{doc_key}'] = cb(st.session_state.get(doc_key, False))

            ctx['cb_am1_y'] = cb(False)
            ctx['cb_am1_n'] = cb(False)
            ctx['cb_buy_y'] = cb(False)
            ctx['cb_buy_n'] = cb(False)
            ctx['sst_age'] = ""
            ctx['cost_fee'] = ""
            ctx['rel_plan'] = ""
            ctx['cons_date'] = ""
            ctx['sign_dc'] = ""
            ctx['trust_type'] = ""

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
                    edited_tables.get(state_key),
                    DEFAULT_KEYS[state_key],
                    drop_empty=True,
                )

            # File Processing
            input_template = "EP Q (with Fields) - Rev 7-17-26.docx"
            safe_name = (
                st.session_state.get('c_id', 'Client').strip().replace(" ", "_")
                if st.session_state.get('c_id', '').strip()
                else "Client"
            )
            timestamp = datetime.now().strftime("%Y%m%d_%H%M")
            output_filename = f"{safe_name}_EP_Questionnaire_{timestamp}.docx"
            temp_path = output_filename

            try:
                doc = DocxTemplate(input_template)
                doc.render(context=ctx)
                doc.save(temp_path)

                msg = EmailMessage()
                msg['Subject'] = f"New EP Intake: {output_filename}"
                msg['From'] = SENDER_EMAIL
                msg['To'] = ", ".join(RECEIVER_EMAILS)

                body_text = (
                    "A new client intake questionnaire has been completed.\n\n"
                    "Please find two files attached:\n"
                    "1. The generated Word document.\n"
                    "2. A JSON data file containing all of the client's form inputs "
                    "(upload this back into the sidebar of the app to restore/edit the answers if needed)."
                )
                msg.set_content(body_text)

                with open(temp_path, 'rb') as f:
                    msg.add_attachment(
                        f.read(),
                        maintype='application',
                        subtype='vnd.openxmlformats-officedocument.wordprocessingml.document',
                        filename=output_filename,
                    )

                email_json_data = json.dumps(build_current_snapshot(), indent=4)
                json_name = f"EP_Client_Data_{safe_name}.json"
                msg.add_attachment(
                    email_json_data.encode('utf-8'),
                    maintype='application',
                    subtype='json',
                    filename=json_name,
                )

                with smtplib.SMTP_SSL('smtp.gmail.com', 465) as smtp:
                    smtp.login(SENDER_EMAIL, SENDER_PASSWORD)
                    smtp.send_message(msg)

                if os.path.exists(temp_path):
                    os.remove(temp_path)
                st.success("✅ Success! The completed questionnaire and JSON backup have been securely emailed to your office.")

            except Exception as e:
                if os.path.exists(temp_path):
                    os.remove(temp_path)
                st.error(f"Error compiling document: {e}")

# --- Populate Sidebar Save Draft Button with Latest Table & Form Edits ---
current_snapshot = {}
for k in DEFAULT_KEYS:
    if k in TABLE_KEYS:
        current_snapshot[k] = sanitize_table_rows(edited_tables.get(k), DEFAULT_KEYS[k], drop_empty=False)
    else:
        current_snapshot[k] = st.session_state.get(k, DEFAULT_KEYS[k])

json_data = json.dumps(current_snapshot, indent=4)
client_fname = (
    st.session_state["c_id"].strip().replace(" ", "_")
    if st.session_state.get("c_id", "").strip()
    else "Client"
)

save_draft_placeholder.download_button(
    label="⬇️ Save Draft to Computer",
    data=json_data,
    file_name=f"EP_Draft_{client_fname}.json",
    mime="application/json",
    type="primary",
)
