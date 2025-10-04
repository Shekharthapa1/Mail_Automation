import pandas as pd
import smtplib
import ssl
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from email.mime.application import MIMEApplication
import os
import time

# Constants
EXCEL_FILE = r"D:\MailAutomationSystem\HrData.xlsx"
ATTACHMENT_PATH = r"D:\MailAutomationSystem\DAResumeS_P.pdf"
SENDER_EMAIL = "thapashekhar7999@gmail.com"
SENDER_PASSWORD = "cbbqgrwxvotobcyu"  # App Password; generate in Google settings
SMTP_SERVER = "smtp.gmail.com"
SMTP_PORT = 465
EMAIL_SUBJECT = "Application for Data Analyst Position at {Company}"

EMAIL_BODY = """Dear {Name},

I hope you are doing well. My name is Shekhar Thapa, and I am writing to express my interest in the Data Analyst position at {Company}. With a Master of Business Administration (majoring in Data Science and minoring in Business Analytics) from Roorkee Institute of Technology and extensive hands‑on experience in data analytics, business intelligence, and statistical modeling, I am confident in my ability to contribute meaningfully to your analytics team and support {Company} data‑driven decision‑making initiatives.

Over the past two years, I have honed my analytical and technical skills through a series of internships and projects:

Data Analysis & Visualization: Developed interactive dashboards and reports in Power BI and Tableau to track key performance indicators (KPIs) and uncover actionable insights—enabling stakeholders to optimize marketing campaigns and operational workflows.

Statistical Modeling & Predictive Analytics: Built regression, classification, and time‑series forecasting models in Python (using libraries such as pandas, scikit‑learn, and Prophet) to predict customer churn and sales trends, achieving over 85% accuracy on validation datasets.

SQL & Database Management: Designed and optimized complex SQL queries on large-scale transactional databases (MySQL, PostgreSQL) to extract, transform, and load (ETL) data, reducing query run times by up to 40%.

Advanced Excel & Automation: Automated repetitive reporting tasks using VBA and Google Apps Script, saving over 10 hours per week in manual effort and ensuring data accuracy.

Collaborative Problem Solving: Partnered with cross‑functional teams—including marketing, operations, and product—to translate business requirements into analytic solutions, present findings through clear visual storytelling, and recommend data‑backed strategies.

In addition to these technical competencies, I bring strong critical thinking, communication, and project‑management skills—qualities that have enabled me to drive end‑to‑end analytics projects from data collection through to implementation. I am particularly drawn to {Company} innovative use of data to enhance customer experiences and streamline supply‑chain operations, and I am eager to contribute to these efforts.

I have attached my resume for your review. I would welcome the opportunity to discuss how my background, skills, and passion for data analytics align with the needs of your team. Thank you for considering my application. I look forward to the possibility of contributing to {Company} continued growth and success.

Warm regards,

Shekhar Thapa
+91‑7999360676
thapashekhar7999@gmail.com
LinkedIn: linkedin.com/in/shekhar-thapa
"""

def load_recipients(filepath):
    """Load and validate recipient information from Excel."""
    if not os.path.exists(filepath):
        raise FileNotFoundError(f"Excel file not found: {filepath}")
    df = pd.read_excel(filepath)
    for column in ["Email", "Company", "Name"]:
        if column not in df.columns:
            raise ValueError(f"Missing required column: {column}")
    return df

def create_email(recipient_email, company, attachment_path, name):
    """Create a MIME email message."""
    msg = MIMEMultipart()
    msg["From"] = SENDER_EMAIL
    msg["To"] = recipient_email
    msg["Subject"] = EMAIL_SUBJECT.format(Company=company)
    body = EMAIL_BODY.format(Company=company, Name=name)
    msg.attach(MIMEText(body, "plain"))

    # Attach resume
    if not os.path.exists(attachment_path):
        print(f"Attachment not found: {attachment_path}")
        return None
    with open(attachment_path, "rb") as f:
        part = MIMEApplication(f.read(), Name=os.path.basename(attachment_path))
    part["Content-Disposition"] = f'attachment; filename="{os.path.basename(attachment_path)}"'
    msg.attach(part)
    return msg

def send_email(message):
    """Send a MIME email message via Gmail SMTP."""
    try:
        context = ssl.create_default_context()
        with smtplib.SMTP_SSL(SMTP_SERVER, SMTP_PORT, context=context) as server:
            server.login(SENDER_EMAIL, SENDER_PASSWORD)
            server.send_message(message)
        return True
    except Exception as e:
        print(f"Error sending email: {e}")
        return False

def main():
    try:
        recipients = load_recipients(EXCEL_FILE)
    except Exception as e:
        print(f"Failed to load recipients: {e}")
        return

    success, total = 0, len(recipients)
    for idx, row in recipients.iterrows():
        email = str(row.get("Email", "")).strip()
        company = str(row.get("Company", "")).strip() or "Company"
        name = str(row.get("Name", "")).strip() or "Hiring Manager"

        if pd.isna(email) or not email or email.lower() == "nan":
            print(f"Skipping row {idx} due to missing email.")
            continue

        print(f"Sending to {email} ({company}) [{idx+1}/{total}]...")
        msg = create_email(email, company, ATTACHMENT_PATH, name)
        if not msg:
            print(" -- Failed (attachment missing)")
            continue

        if send_email(msg):
            print(" -- Success")
            success += 1
        else:
            print(" -- Failed")

        time.sleep(1)

    print(f"Sent {success}/{total} emails successfully.")

if __name__ == "__main__":
    main()