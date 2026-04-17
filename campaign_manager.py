"""
Sarthi Campaign Intake — Streamlit App
======================================

Purpose:
    Collects campaign submissions from Bigul campaign managers and emails them
    to growth@bigul.co using the locally installed Microsoft Outlook client.

Usage:
    streamlit run app.py

Requirements:
    Windows machine with Outlook installed and configured.
    pip install streamlit pandas openpyxl pywin32

Output:
    1. Sends a standardized email to growth@bigul.co with JSON metadata block
       and the uploaded vendor report attached.
    2. Saves a local backup folder under ./submissions/<submission_id>/
       containing metadata.json + the original vendor file.
"""

import streamlit as st
import pandas as pd
import json
import traceback
from datetime import datetime
from pathlib import Path

# Outlook binding — only works on Windows with Outlook installed
try:
    import win32com.client
    OUTLOOK_AVAILABLE = True
except ImportError:
    OUTLOOK_AVAILABLE = False


# =============================================================================
# CONFIGURATION — edit these lists to change the dropdowns
# =============================================================================

GROWTH_INBOX = "growth@bigul.co"
BACKUP_DIR = Path("./submissions")

# Campaign manager master. Format: "Display Name | email@bigul.co"
# Edit this list to add / remove managers.
CAMPAIGN_MANAGERS = [
    "Campaign Manager 1 | cm1@bigul.co",
    "Campaign Manager 2 | cm2@bigul.co",
    "Campaign Manager 3 | cm3@bigul.co",
]

CHANNELS = [
    "whatsapp", "sms", "email", "push", "rcs", "ai_call", "rm_call",
]

TOPICS = [
    "onboarding_pending", "esign_pending", "kyc_pending",
    "first_login_push", "funded_no_trade", "first_trade_push",
    "order_rejection_recovery", "margin_shortfall_nudge",
    "reactivation_dormant", "winback_churned",
    "mf_awareness", "mf_sip_push", "fno_activation",
    "research_consumption", "basket_awareness",
    "quant_strategy_awareness", "ipo_push",
    "payout_prevention", "feature_education", "support_followup",
]

OBJECTIVES = [
    "complete_onboarding", "complete_esign", "first_login",
    "first_fund_add", "first_trade", "retry_after_rejection",
    "prevent_payout", "revive_dormant", "winback",
    "cross_sell_mf", "cross_sell_fno", "cross_sell_research",
    "educate_nurture",
]

PRIORITIES = ["high", "medium", "low"]


# =============================================================================
# HELPERS
# =============================================================================

def generate_submission_id(manager_email: str) -> str:
    """Format: CS-YYYYMMDD-HHMMSS-<initials>"""
    ts = datetime.now().strftime("%Y%m%d-%H%M%S")
    local = manager_email.split("@")[0]
    parts = local.replace(".", "_").split("_")
    initials = "".join(p[0].upper() for p in parts if p)[:3] or "XX"
    return f"CS-{ts}-{initials}"


def count_rows(uploaded_file) -> int:
    """Count data rows (excluding header) in uploaded CSV/XLSX."""
    try:
        name = uploaded_file.name.lower()
        uploaded_file.seek(0)
        if name.endswith(".csv"):
            df = pd.read_csv(uploaded_file)
        elif name.endswith((".xlsx", ".xls")):
            df = pd.read_excel(uploaded_file)
        else:
            return -1
        return len(df)
    except Exception:
        return -1
    finally:
        try:
            uploaded_file.seek(0)
        except Exception:
            pass


def save_backup(submission_id: str, metadata: dict,
                file_name: str, file_bytes: bytes) -> Path:
    """Save a local backup: metadata.json + original file."""
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    folder = BACKUP_DIR / submission_id
    folder.mkdir(exist_ok=True)

    with open(folder / "metadata.json", "w", encoding="utf-8") as f:
        json.dump(metadata, f, indent=2, ensure_ascii=False)

    attachment_path = folder / file_name
    with open(attachment_path, "wb") as f:
        f.write(file_bytes)

    return attachment_path


def build_email_subject(metadata: dict) -> str:
    return (f"[SARTHI-INTAKE] {metadata['submission_id']} | "
            f"{metadata['channel']} | {metadata['send_date']}")


def build_email_body(metadata: dict) -> str:
    json_block = json.dumps(metadata, indent=2, ensure_ascii=False)
    return f"""SARTHI CAMPAIGN SUBMISSION
==========================

Submission ID : {metadata['submission_id']}
Submitted by  : {metadata['manager_email']}
Submitted at  : {metadata['submitted_at']}

Campaign      : {metadata['campaign_name']}
Channel       : {metadata['channel']} (vendor: {metadata['vendor_name']})
Topic         : {metadata['topic']}
Objective     : {metadata['objective']}
Send date/time: {metadata['send_date']} {metadata['send_time']}
Priority      : {metadata['priority']}
Recipients    : {metadata['total_recipients']}

Target segment:
{metadata['target_segment']}

Remarks:
{metadata.get('remarks', '') or '-'}

Attachment    : {metadata['attachment_filename']}

---SARTHI-METADATA-START---
{json_block}
---SARTHI-METADATA-END---

(This email was generated by the Sarthi Campaign Intake app.
Do not edit the metadata block above — it is parsed automatically.)
"""


def send_via_outlook(sender_email: str, to_email: str, subject: str,
                     body: str, attachment_path: Path):
    """
    Send email via locally installed Outlook.
    If sender_email matches one of the Outlook accounts, that account is used.
    Otherwise the default account is used.
    Returns (ok: bool, message: str, used_account: str).
    """
    if not OUTLOOK_AVAILABLE:
        return False, "pywin32 not installed. Run: pip install pywin32", ""

    try:
        outlook = win32com.client.Dispatch("Outlook.Application")
        mail = outlook.CreateItem(0)  # 0 = olMailItem
        mail.To = to_email
        mail.Subject = subject
        mail.Body = body
        mail.Attachments.Add(str(attachment_path.resolve()))

        # Try to send from the account matching sender_email
        matched_account = None
        for account in outlook.Session.Accounts:
            try:
                if account.SmtpAddress.lower() == sender_email.lower():
                    matched_account = account
                    break
            except Exception:
                continue

        if matched_account is not None:
            # SendUsingAccount is read-only in the type library; use OLE dispid
            mail._oleobj_.Invoke(*(64209, 0, 8, 0, matched_account))
            used = matched_account.SmtpAddress
        else:
            used = "default Outlook account (sender email did not match any "\
                   "configured Outlook account)"

        mail.Send()
        return True, "Email queued for send by Outlook.", used

    except Exception as e:
        return False, f"Outlook error: {e}\n\n{traceback.format_exc()}", ""


# =============================================================================
# STREAMLIT UI
# =============================================================================

st.set_page_config(
    page_title="Sarthi Campaign Intake",
    page_icon="📮",
    layout="centered",
)

# Session state
if "stage" not in st.session_state:
    st.session_state.stage = "form"
if "form_data" not in st.session_state:
    st.session_state.form_data = {}
if "uploaded_file_bytes" not in st.session_state:
    st.session_state.uploaded_file_bytes = None
if "uploaded_file_name" not in st.session_state:
    st.session_state.uploaded_file_name = None
if "last_result" not in st.session_state:
    st.session_state.last_result = {}

st.title("📮 Sarthi Campaign Intake")
st.caption(f"Submit campaign reports to {GROWTH_INBOX}")

if not OUTLOOK_AVAILABLE:
    st.error(
        "**pywin32 is not installed.** This app uses the locally installed "
        "Outlook to send mail. Install with:\n\n`pip install pywin32`\n\n"
        "Then restart the app."
    )
    st.stop()


# -----------------------------------------------------------------------------
# STAGE 1 — FORM
# -----------------------------------------------------------------------------
if st.session_state.stage == "form":

    with st.form("intake_form", clear_on_submit=False):

        st.markdown("#### 1. Who is submitting")

        manager_choice = st.selectbox(
            "Campaign manager",
            options=CAMPAIGN_MANAGERS,
            help="Pick your name. Ask admin to add you if not listed."
        )
        default_email = (
            manager_choice.split("|")[-1].strip() if manager_choice else ""
        )
        manager_email_input = st.text_input(
            "Your email (must match an Outlook account on this machine) *",
            value=default_email,
            help="Outlook will send from this account if configured here. "
                 "Otherwise mail goes from the default Outlook account."
        )

        st.markdown("#### 2. Campaign details")

        campaign_name = st.text_input(
            "Campaign name *",
            placeholder="e.g., Funded No Trade Sprint Apr W3",
            help="Use a consistent naming style — this is how you'll find "
                 "the campaign in future reports."
        )

        col1, col2 = st.columns(2)
        with col1:
            channel = st.selectbox("Channel *", options=CHANNELS)
        with col2:
            vendor_name = st.text_input(
                "Vendor panel name *",
                placeholder="e.g., Gupshup, Route Mobile, Netcore"
            )

        col3, col4 = st.columns(2)
        with col3:
            topic = st.selectbox("Topic *", options=TOPICS)
        with col4:
            objective = st.selectbox("Objective *", options=OBJECTIVES)

        col5, col6, col7 = st.columns([1, 1, 1])
        with col5:
            send_date = st.date_input("Send date *", value=datetime.now())
        with col6:
            send_time = st.time_input("Send time *", value=datetime.now().time())
        with col7:
            priority = st.selectbox("Priority *", options=PRIORITIES, index=1)

        target_segment = st.text_area(
            "Target segment description *",
            placeholder="Who was this sent to? "
                        "e.g., Clients funded in last 7 days with 0 trades",
            height=80,
        )

        remarks = st.text_area(
            "Remarks (optional)",
            placeholder="Any additional notes — A/B test details, "
                        "override reasons, etc.",
            height=60,
        )

        st.markdown("#### 3. Vendor report")

        uploaded_file = st.file_uploader(
            "Upload vendor dump (CSV or Excel) *",
            type=["csv", "xlsx", "xls"],
            help="Raw export from vendor panel — delivery / read / click data"
        )

        st.markdown("---")
        submitted = st.form_submit_button(
            "Preview submission  →",
            type="primary",
            use_container_width=True,
        )

    if submitted:
        # Validate
        errors = []
        if not manager_email_input.strip():
            errors.append("Manager email is required.")
        elif "@" not in manager_email_input:
            errors.append("Manager email looks invalid.")
        if not campaign_name.strip():
            errors.append("Campaign name is required.")
        if not vendor_name.strip():
            errors.append("Vendor name is required.")
        if not target_segment.strip():
            errors.append("Target segment description is required.")
        if uploaded_file is None:
            errors.append("Vendor report file is required.")

        if errors:
            for e in errors:
                st.error(e)
        else:
            total_recipients = count_rows(uploaded_file)

            uploaded_file.seek(0)
            st.session_state.uploaded_file_bytes = uploaded_file.read()
            st.session_state.uploaded_file_name = uploaded_file.name

            submission_id = generate_submission_id(manager_email_input.strip())

            metadata = {
                "submission_id": submission_id,
                "submitted_at": datetime.now().isoformat(timespec="seconds"),
                "manager_email": manager_email_input.strip(),
                "campaign_name": campaign_name.strip(),
                "channel": channel,
                "vendor_name": vendor_name.strip(),
                "topic": topic,
                "objective": objective,
                "send_date": send_date.isoformat(),
                "send_time": send_time.strftime("%H:%M"),
                "priority": priority,
                "target_segment": target_segment.strip(),
                "total_recipients": total_recipients,
                "attachment_filename": uploaded_file.name,
                "remarks": remarks.strip(),
            }

            st.session_state.form_data = metadata
            st.session_state.stage = "preview"
            st.rerun()


# -----------------------------------------------------------------------------
# STAGE 2 — PREVIEW
# -----------------------------------------------------------------------------
elif st.session_state.stage == "preview":
    meta = st.session_state.form_data
    subject = build_email_subject(meta)
    body = build_email_body(meta)

    st.info(f"Review before sending — Submission ID: **{meta['submission_id']}**")

    c1, c2 = st.columns(2)
    with c1:
        st.markdown("**To**")
        st.code(GROWTH_INBOX, language="text")
        st.markdown("**From (Outlook account)**")
        st.code(meta["manager_email"], language="text")
    with c2:
        st.markdown("**Subject**")
        st.code(subject, language="text")
        st.markdown("**Attachment**")
        st.code(meta["attachment_filename"], language="text")

    if meta["total_recipients"] >= 0:
        st.success(f"Detected **{meta['total_recipients']:,}** rows in "
                   f"the vendor file.")
    else:
        st.warning(
            "Could not auto-count rows (unsupported format or parsing error). "
            "The file will still be sent as-is."
        )

    with st.expander("▸ Show full email body"):
        st.code(body, language="text")

    st.markdown("---")
    cc1, cc2 = st.columns(2)
    with cc1:
        if st.button("← Edit", use_container_width=True):
            st.session_state.stage = "form"
            st.rerun()
    with cc2:
        if st.button("✉ Confirm & Send", type="primary",
                     use_container_width=True):
            with st.spinner("Saving backup & sending via Outlook..."):
                attachment_path = save_backup(
                    meta["submission_id"], meta,
                    st.session_state.uploaded_file_name,
                    st.session_state.uploaded_file_bytes,
                )
                ok, msg, used = send_via_outlook(
                    sender_email=meta["manager_email"],
                    to_email=GROWTH_INBOX,
                    subject=subject,
                    body=body,
                    attachment_path=attachment_path,
                )

            if ok:
                st.session_state.last_result = {
                    "ok": True,
                    "msg": msg,
                    "used": used,
                    "submission_id": meta["submission_id"],
                    "backup_path": str(attachment_path.parent.resolve()),
                }
                st.session_state.stage = "success"
                st.rerun()
            else:
                st.error("Send failed.")
                st.code(msg)
                st.info(
                    "Your submission was backed up locally at:\n\n"
                    f"`{attachment_path.parent.resolve()}`\n\n"
                    "You can press Confirm & Send to retry, or manually "
                    f"forward the backup folder contents to {GROWTH_INBOX}."
                )


# -----------------------------------------------------------------------------
# STAGE 3 — SUCCESS
# -----------------------------------------------------------------------------
elif st.session_state.stage == "success":
    r = st.session_state.last_result
    st.success(
        f"✓ Submission **{r.get('submission_id')}** handed to Outlook for "
        f"send to {GROWTH_INBOX}."
    )
    st.caption(f"Sent from: {r.get('used','')}")
    st.caption(f"Local backup: {r.get('backup_path','')}")
    st.markdown("---")
    if st.button("Submit another campaign", type="primary"):
        st.session_state.stage = "form"
        st.session_state.form_data = {}
        st.session_state.uploaded_file_bytes = None
        st.session_state.uploaded_file_name = None
        st.rerun()
