import smtplib
import pandas as pd
import os
import time
from datetime import datetime
from email.message import EmailMessage

# ===== CONFIGURATION =====
EMAIL_ADDRESS = 'egbewandeseun@gmail.com'      # Replace with your Gmail
EMAIL_PASSWORD = 'wrkr zdlr nloj lmse'        # Use a Gmail App Password
PAYSLIP_FOLDER = './payslips/'              # Folder where all PDFs are stored
EXCEL_FILE = 'staff_emails.xlsx'            # Excel file with staff details
LOG_FILE = 'email_log.csv'                  # Log file
DELAY_SECONDS = 5                           # Delay between emails in seconds

# ===== LOAD EXCEL =====
df = pd.read_excel(EXCEL_FILE)

# ===== INIT LOG FILE =====
log_entries = []

# ===== GET MONTH FOR SUBJECT =====
current_month = datetime.now().strftime("%B %Y")
subject_line = f"Your Payslip for {current_month}"

sent_count = 0
fail_count = 0

# ===== SEND EMAIL TO EACH STAFF =====
for index, row in df.iterrows():
    file_no = str(row['File_No']).strip()
    name = row['Name']
    email = row['Email']
    filename = f"{file_no}.pdf"
    filepath = os.path.join(PAYSLIP_FOLDER, filename)

    if not os.path.exists(filepath):
        print(f"[!] Payslip not found for {file_no} ({name}), skipping.")
        log_entries.append([file_no, name, email, "Not Found", datetime.now()])
        fail_count += 1
        continue

    # Compose the email
    msg = EmailMessage()
    msg['Subject'] = subject_line
    msg['From'] = EMAIL_ADDRESS
    msg['To'] = email
    msg.set_content(f"""Dear {name},

Please find attached your payslip for {current_month}.

Best regards.
""")

    # Attach PDF
    try:
        with open(filepath, 'rb') as f:
            msg.add_attachment(f.read(), maintype='application', subtype='pdf', filename=filename)

        # Send Email
        with smtplib.SMTP_SSL('smtp.gmail.com', 465) as smtp:
            smtp.login(EMAIL_ADDRESS, EMAIL_PASSWORD)
            smtp.send_message(msg)

        print(f"[✓] Sent payslip to {name} ({email})")
        log_entries.append([file_no, name, email, "Sent", datetime.now()])
        sent_count += 1

    except Exception as e:
        print(f"[✗] Failed to send to {email}: {e}")
        log_entries.append([file_no, name, email, f"Failed: {e}", datetime.now()])
        fail_count += 1

    time.sleep(DELAY_SECONDS)

# ===== SAVE LOG FILE =====
log_df = pd.DataFrame(log_entries, columns=["File_No", "Name", "Email", "Status", "Timestamp"])
log_df.to_csv(LOG_FILE, index=False)

# ===== SUMMARY =====
print("\n=== SUMMARY ===")
print(f"Total Sent: {sent_count}")
print(f"Total Failed: {fail_count}")
print(f"Log saved to {LOG_FILE}")