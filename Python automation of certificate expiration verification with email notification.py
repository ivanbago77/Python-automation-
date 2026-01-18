import pandas as pd                                      # Importing pandas library for working with tabular data
from datetime import datetime                            # Importing datetime for working with dates
import smtplib                                           # SMTP module for sending emails
from email.mime.text import MIMEText                     # MIMEText for email text content
from email.mime.multipart import MIMEMultipart           # MIMEMultipart for multi-part messages (e.g., HTML + attachments)

# --------------------------------------------------------------------------
# 🧠 FUNCTION: Check whether a certificate needs renewal
# --------------------------------------------------------------------------
def je_za_obnovu(expiry_date, danas=None):
    if danas is None:                                    # If today's date is not provided...
        danas = datetime.today().date()                  # ...use the current system date
    preostalo_dana = (expiry_date - danas).days          # Calculate how many days remain until certificate expiration
    return 0 <= preostalo_dana <= 30                     # Return True if certificate expires within 30 days

# --------------------------------------------------------------------------
# 📂 LOADING THE EXCEL FILE
# --------------------------------------------------------------------------
try:
    df = pd.read_excel("Certifikati.xlsx", engine='openpyxl')  # Loading Excel file
except FileNotFoundError:
    raise SystemExit("❌ Error: File 'Certifikati.xlsx' not found in the current directory.")

# 🔎 Check that the file contains required columns
required_columns = {"Datum_isteka", "Email", "Skrbnik"}
if not required_columns.issubset(df.columns):
    raise ValueError(f"❌ Missing required columns in the Excel file! Required: {required_columns}")

# --------------------------------------------------------------------------
# 📅 DATE PROCESSING
# --------------------------------------------------------------------------
df["Datum_isteka"] = pd.to_datetime(df["Datum_isteka"], errors='coerce').dt.date
# ⚠️ errors='coerce' automatically converts invalid values to NaT (empty)
#    If there is an empty cell in the date column, it will not cause an error

datum = datetime.today().date()                          # Getting today's date

# --------------------------------------------------------------------------
# ➕ ADDING NEW COLUMNS
# --------------------------------------------------------------------------
df["preostalo_dana"] = df["Datum_isteka"].apply(lambda x: (x - datum).days if pd.notnull(x) else None)
# ⚠️ Added "pd.notnull(x)" check — prevents errors if the date is empty

df["za_obnovu"] = df["Datum_isteka"].apply(lambda x: je_za_obnovu(x, datum) if pd.notnull(x) else False)

# --------------------------------------------------------------------------
# 🔍 FILTERING CERTIFICATES THAT REQUIRE RENEWAL
# --------------------------------------------------------------------------
df_za_obnovu = df[df["za_obnovu"] == True]               # Extract only certificates that need renewal

print("📋 All certificates:")
print(df.to_string(index=False))                         # Print all certificates

print("\n🕒 Certificates requiring renewal (within 30 days):")
if df_za_obnovu.empty:
    print("No certificates require renewal in the next 30 days.")
else:
    print(df_za_obnovu.to_string(index=False))

# 💾 Saving to a new Excel file
df_za_obnovu.to_excel("certifikati_za_obnovu.xlsx", index=False)
print("\n✅ Data saved to 'certifikati_za_obnovu.xlsx'.")

# --------------------------------------------------------------------------
# 📧 EMAIL SENDING SETTINGS
# --------------------------------------------------------------------------
SMTP_SERVER = "smtp.sabank.hr"                           # SMTP server
SMTP_PORT = 465                                          # Port (465 for SSL)
SMTP_USER = "ivan.bago@sabank.hr"                        # Your email address
SMTP_PASS = "********"                                   # ⚠️ Password – never store it directly in code!
                                                         #    → Recommended: use .env file or Windows Credential Manager

# --------------------------------------------------------------------------
# ✉️ FUNCTION: SEND EMAIL
# --------------------------------------------------------------------------
def posalji_email(primaoc, predmet, poruka_html):
    msg = MIMEMultipart()
    msg['From'] = SMTP_USER                              # Sender
    msg['To'] = primaoc                                  # Recipient
    msg['Subject'] = predmet                             # Email subject
    msg.attach(MIMEText(poruka_html, 'html'))            # HTML message body

    try:
        with smtplib.SMTP_SSL(SMTP_SERVER, SMTP_PORT) as server:
            server.login(SMTP_USER, SMTP_PASS)           # ⚠️ Authentication required – otherwise most servers will reject sending
            server.send_message(msg)
        print(f"✅ Email sent: {primaoc}")
    except Exception as e:
        print(f"❌ Error sending email to {primaoc}: {e}")

# --------------------------------------------------------------------------
# 📤 SENDING EMAILS
# --------------------------------------------------------------------------
if df_za_obnovu.empty:
    print("\n📭 No emails to send.")
else:
    potvrda = input(f"\nDo you want to send {len(df_za_obnovu)} emails? (yes/no): ").lower()
    if potvrda == "da":
        for _, red in df_za_obnovu.iterrows():
            email = red["Email"]
            skrbnik = red["Skrbnik"]
            datum_isteka = red["Datum_isteka"]

            if not isinstance(email, str) or "@" not in email:
                print(f"⚠️ Skipping {skrbnik} — invalid email: {email}")
                continue

            predmet = "Certificate Expiration Notice"
            poruka = f"""
            <html>
            <body>
            <p>Dear {skrbnik},</p>
            <p>Your <b>certificate</b> expires on <b>{datum_isteka}</b>.</p>
            <p>Please initiate the certificate renewal process.</p>
            <p>Kind regards,<br><b>IT Department</b></p>
            </body>
            </html>
            """
            posalji_email(email, predmet, poruka)
    else:
        print("❎ Email sending cancelled.")

print("\n✅ Program finished.")
