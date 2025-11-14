import os
import pandas as pd
from glob import glob
import smtplib
from email.message import EmailMessage
from email.utils import formatdate
import subprocess
from datetime import datetime

# ----------------------- SETTINGS -----------------------
EMAIL_FROM = "donotreply@18wheels.ca"
EMAIL_TO = "raymond.li@18wheels.ca"
SMTP_SERVER = "smtp.office365.com"
SMTP_PORT = 587
SMTP_USER = "donotreply@18wheels.ca"
SMTP_PASS = "E@B9KCE7Z**ejRq"

RAW_FOLDER = r"C:\Users\RaymondLi\OneDrive - 18wheels.ca\downloads may 30 2023\test6\nov 2025 2\rh01 date filter test"
REPO_PATH = r"C:\Users\RaymondLi\GitHub\rh01test"
OUTPUT_FILE = os.path.join(REPO_PATH, "Filtered_Piece_Report.xlsx")
LOG_FILE = os.path.join(REPO_PATH, "filter_and_push.log")
# ---------------------------------------------------------

def log(message):
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with open(LOG_FILE, "a") as f:
        f.write(f"[{timestamp}] {message}\n")
    print(message)

def send_email(subject, body, attachment_path=None):
    msg = EmailMessage()
    msg["From"] = EMAIL_FROM
    msg["To"] = EMAIL_TO
    msg["Date"] = formatdate(localtime=True)
    msg["Subject"] = subject
    msg.set_content(body)

    if attachment_path and os.path.exists(attachment_path):
        with open(attachment_path, "rb") as f:
            file_data = f.read()
        msg.add_attachment(
            file_data,
            maintype="application",
            subtype="octet-stream",
            filename=os.path.basename(attachment_path)
        )

    try:
        with smtplib.SMTP(SMTP_SERVER, SMTP_PORT) as server:
            server.starttls()
            server.login(SMTP_USER, SMTP_PASS)
            server.send_message(msg)
        return True, "Email sent successfully."
    except Exception as e:
        return False, str(e)

def get_latest_piece_file(folder):
    files = glob(os.path.join(folder, "*Piece*.xlsx"))
    if not files:
        return None
    files.sort(key=os.path.getmtime, reverse=True)
    return files[0]

def push_to_github(repo_path, commit_message):
    try:
        subprocess.run(["git", "-C", repo_path, "add", "."], check=True)
        subprocess.run(["git", "-C", repo_path, "commit", "-m", commit_message], check=True)
        subprocess.run(["git", "-C", repo_path, "push"], check=True)
        return True, "Git push successful."
    except subprocess.CalledProcessError as e:
        return False, f"Git push failed: {e}"

def process_file():
    latest_file = get_latest_piece_file(RAW_FOLDER)

    if latest_file is None:
        error_msg = f"❌ NO FILE FOUND: No XLSX containing 'Piece' in {RAW_FOLDER}"
        send_email("Piece Report FAILED", error_msg)
        log(error_msg)
        return

    try:
        df = pd.read_excel(latest_file)

        # Convert datetime columns to date only
        for col in df.columns:
            if pd.api.types.is_datetime64_any_dtype(df[col]):
                df[col] = df[col].dt.date

        # Filter rows
        df = df[df["Inv Status"].notna() & (df["Inv Status"].astype(str).str.strip() != "")]
        df = df[df["Quantity"] > 0]

        # Save filtered file
        df.to_excel(OUTPUT_FILE, index=False)

        # Push to GitHub
        success, git_msg = push_to_github(REPO_PATH, f"Update filtered report from {os.path.basename(latest_file)}")

        # Send email
        email_body = (
            f"✅ Successfully processed file:\n{os.path.basename(latest_file)}\n"
            f"Filtered rows: {len(df)}\nGit push status: {git_msg}"
        )
        send_email("Piece Report Filtered Successfully", email_body, attachment_path=OUTPUT_FILE)

        log(email_body)

    except Exception as e:
        error_msg = f"❌ ERROR processing file {latest_file}:\n{str(e)}"
        send_email("Piece Report FAILED", error_msg)
        log(error_msg)

if __name__ == "__main__":
    process_file()
