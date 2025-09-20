import os
import re
import pandas as pd
import streamlit as st
import smtplib
from email.message import EmailMessage

st.set_page_config(page_title="📧 Vendor Email Sender", layout="centered")

st.title("📧 Vendor Email Sender (Streamlit Version)")

# ---------------------- Upload files ----------------------
st.subheader("Step 1: Upload Mapping Excel")
mapping_file = st.file_uploader("Upload mapping Excel file", type=["xlsx"])

st.subheader("Step 2: Upload Vendor Attachment Files")
uploaded_files = st.file_uploader("Upload attachment files", type=["xlsx"], accept_multiple_files=True)

st.subheader("Step 3: SMTP Configuration")
smtp_user = st.text_input("Your email (SMTP username)")
smtp_pass = st.text_input("Your email password / app password", type="password")

# ---------------------- Load mapping ----------------------
def load_mapping_excel(file):
    df = pd.read_excel(file, dtype=str)
    df.columns = df.columns.str.strip()
    required_cols = {'Code', 'To', 'Subject', 'Content'}
    if not required_cols.issubset(df.columns):
        st.error(f"❌ Excel file must contain: {', '.join(required_cols)}")
        return {}
    df = df.fillna('')
    df['Code'] = df['Code'].astype(str).str.strip()
    return dict(zip(
        df['Code'],
        zip(df['To'], df.get('CC',''), df['Subject'], df['Content'])
    ))

# ---------------------- Send email ----------------------
def send_email(to_email, cc_email, subject, body_text, attachments, smtp_user, smtp_pass):
    msg = EmailMessage()
    msg['From'] = smtp_user
    msg['To'] = to_email
    if cc_email:
        msg['Cc'] = cc_email
    msg['Subject'] = subject
    msg.set_content(body_text)

    # Attach files
    for file in attachments:
        content = file.read()
        msg.add_attachment(content, maintype="application", subtype="octet-stream", filename=file.name)

    # Send via Outlook SMTP (Office365)
    with smtplib.SMTP("smtp.office365.com", 587) as server:
        server.starttls()
        server.login(smtp_user, smtp_pass)
        server.send_message(msg)

# ---------------------- Main Logic ----------------------
if st.button("🚀 Send Emails"):
    if not (mapping_file and uploaded_files and smtp_user and smtp_pass):
        st.warning("⚠️ Please upload files and enter SMTP login info.")
    else:
        vendor_map = load_mapping_excel(mapping_file)
        sent, skipped = 0, 0
        log_msgs = []

        for code, (to_email, cc_email, subject, body) in vendor_map.items():
            matched = [f for f in uploaded_files if re.search(rf"\b{code}\b", f.name)]
            if matched:
                try:
                    subject = subject or f"[Auto] Report for Vendor {code}"
                    body = body or f"Dear {code},\n\nPlease find your reports attached.\n\nRegards,\nSCM Team"
                    send_email(to_email, cc_email, subject, body, matched, smtp_user, smtp_pass)
                    sent += 1
                    log_msgs.append(f"✅ Sent to {code} ({to_email})")
                except Exception as e:
                    log_msgs.append(f"❌ Error sending to {code}: {e}")
            else:
                skipped += 1
                log_msgs.append(f"⏭ Skipped {code} (no attachment)")

        st.success(f"✅ Done! Sent: {sent} | Skipped: {skipped}")
        st.text_area("Logs", "\n".join(log_msgs), height=300)
