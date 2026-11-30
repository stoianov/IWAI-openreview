import os, random, textwrap
import time
from io import BytesIO
from pypdf import PdfReader, PdfWriter
from reportlab.lib.pagesizes import A4, landscape
from reportlab.pdfgen import canvas
from openpyxl import load_workbook
from reportlab.lib.colors import Color, black, white
import pandas as pd
import smtplib
from email.message import EmailMessage
import config_ivo as c

YEAR = "2026"
VENUE = "IWAI"+YEAR

DIR = os.path.join(YEAR)
OUTDIR = os.path.join(YEAR,"certificates")
BASECERTIF = os.path.join(OUTDIR,"BASE",f"{VENUE}-Certificate-of-Attendance.pdf")
PARTICIPANTS = os.path.join(YEAR,f"{VENUE}-Participants-Final.xlsx")
CERTIFICATES = os.path.join(YEAR,f"{VENUE}-Certificates.xlsx")

NAME_X = 490
NAME_Y = 146
FONT_SIZE = 21

def iwai_certificates():
    # A list of participants. Columns: Name, Email, Affiliation, ..
    wb = load_workbook(filename=PARTICIPANTS)
    ws = wb["Participants"]
    results = []
    for row in ws.iter_rows(min_row=2, values_only=True):  # skip header
        name, email, affil = row[:3]
        if name is not None:
            output_path = certificate_maker(name)
            print(f"Created: {output_path}")
            results.append({"Name": name, "Email": email, "Certificate": output_path})

    df = pd.DataFrame(results)
    df.to_excel(CERTIFICATES, index=False)

    return results

def certificate_maker(name):
    # Load a base page
    reader = PdfReader(BASECERTIF, strict=False)  # To ignore minor warnings
    base_page = reader.pages[0]

    # Add the name of the author on top of this page
    # Create a temporary PDF with the participant name
    packet = BytesIO()
    can = canvas.Canvas(packet, pagesize=landscape(A4))

    # You can change font here (Helvetica-Bold, Times-Roman, etc.)
    can.setFont("Helvetica-Bold", FONT_SIZE)
    can.setFillColor(black)

    # Write the participant name, adding "Dr."
    can.drawCentredString(NAME_X, NAME_Y, name)

    can.save()
    packet.seek(0)

    # Merge the name PDF onto the base certificate
    overlay = PdfReader(packet)
    overlay_page = overlay.pages[0]


    # Make a new pdf with this page
    writer = PdfWriter()
    base_page.merge_page(overlay_page)
    writer.add_page(base_page)

    safe_name = "".join(c for c in name if c.isalnum() or c in " _-").strip()
    output_path = os.path.join(OUTDIR, f"Certificate-IWAI{YEAR}-{safe_name}.pdf")
    with open(output_path, "wb") as fout:
        writer.write(fout)
    writer.close()

    return output_path

def send_certificates():
    SBJ = f"IWAI {YEAR} - Certificate of Attendance"
    MSG = """Dear {name},

Thank you for participating in the 7th International Conference on Active Inference, IWAI 2026 (Madrid, 14-16 October 2026).
Please find attached your Certificate of Attendance.

IWAI continues its journey around the globe: the next edition will be held in Kyoto, Japan, 13-16 October 2027. See you there!

Kind regards,

Ivilin Stoianov,
IWAI 2026 Technical Program Char
"""
    df = pd.read_excel(CERTIFICATES)
    server = smtplib.SMTP(c.smtp_server,c.smtp_port)
    server.starttls()
    server.login(c.smtp_usr,c.smtp_pwd)

    for idx, row in df.iterrows():
        name = row.get("Name")
        email = row.get("Email")
        cert_path = row.get("Certificate")
        if not (email and os.path.exists(cert_path)):
            print(f"⚠️ Skipping {name} ({email})")
            continue

        EM = EmailMessage()
        EM['From']=c.smtp_usr
        EM['To']=email
        EM['Subject']=SBJ
        EM.set_content(MSG.format(name=name))
        with open(cert_path,'rb') as f:
            file_data=f.read()
            file_name=os.path.basename(cert_path)
            EM.add_attachment(file_data,maintype='application',subtype='pdf',filename=file_name)

        try:
            server.send_message(EM)
            print(f"Sent to {name} ({email})")
        except Exception as e:
            print(f"❌ Error sending to {name} ({email}): {e}")
        time.sleep(0.5)

    print(" -- ALL CERIFICATES SENT -- ")
    server.quit()

if __name__ == '__main__':
    #iwai_certificates()
    #send_certificates()