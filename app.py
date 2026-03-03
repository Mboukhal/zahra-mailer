import pandas as pd
import smtplib
from email.message import EmailMessage
import os
from PyPDF2 import PdfReader

import configparser

config = configparser.ConfigParser()
config.read("config.ini")

# ---- CONFIG ----
GMAIL_USER = config["EMAIL"]["user"]
GMAIL_PASS = config["EMAIL"]["password"]
EXEL_PATH = config["FILES"]["excel_path"]
PDF_DIR = config["FILES"]["pdf_dir"]
EMAIL_COL = config["EXCEL"]["email_col"]
FULL_NAME_COL = config["EXCEL"]["full_name_col"]

MESSAGE_SUBJECT = config["EMAIL"]["subject"]
MESSAGE_BODY = config["EMAIL"]["message"]

SMTP_SERVER = "smtp.gmail.com"
SMTP_PORT = 465

# ---- HELPER FUNCTION ----


def col_letter_to_index(letter):
    '''Convert Excel column letter (A, B, C, ..., Z, AA, AB, ...) to 0-based index.'''
    letter = letter.upper()
    result = 0
    for char in letter:
        result = result * 26 + (ord(char) - ord('A') + 1)
    return result - 1


# ---- PDF FUNCTION ----


def get_pdf_texts():
    '''
    Reads all PDF files from PDF_DIR and returns a list of (filename, text) tuples.
    '''
    pdf_texts = []
    for filename in sorted(os.listdir(PDF_DIR)):
        if filename.endswith('.pdf'):
            filepath = os.path.join(PDF_DIR, filename)
            reader = PdfReader(filepath)
            text = ''
            for page in reader.pages:
                text += page.extract_text() or ''
            pdf_texts.append((filename, text))
    return pdf_texts


# ---- EXCEL FUNCTION ----


def get_excel_data():
    '''
    Reads the Excel file and returns email and full name columns.
    Uses Excel column letters (A, B, C, etc.) from config.
    '''
    # Convert column letters to indices (A=0, B=1, etc.)
    col_indices = [col_letter_to_index(
        EMAIL_COL), col_letter_to_index(FULL_NAME_COL)]
    df = pd.read_excel(EXEL_PATH, usecols=col_indices, header=None)
    return df.values.tolist()


def send_email(to_email, name, file_path):
    '''
    Sends an email using Gmail SMTP server.
    '''
    msg = EmailMessage()
    msg['From'] = GMAIL_USER
    msg['To'] = to_email
    msg['Subject'] = MESSAGE_SUBJECT.replace("{name}", name)
    msg.set_content(MESSAGE_BODY.replace("{name}", name))

    # Read PDF file as binary
    with open(file_path, 'rb') as f:
        file_data = f.read()

    msg.add_attachment(file_data, maintype='application',
                       subtype='pdf', filename=f'{name}.pdf')

    with smtplib.SMTP_SSL(SMTP_SERVER, SMTP_PORT) as smtp:
        smtp.login(GMAIL_USER, GMAIL_PASS)
        smtp.send_message(msg)


def is_name_in_pdf(name, pdf_texts):
    '''
    Checks if the given name is present in any of the PDF texts.
    Returns the filename of the PDF that contains the name, or None if not found.
    '''
    for filename, text in pdf_texts:
        if name.lower() in text.lower():
            return filename
    return None


if __name__ == "__main__":
    excel_data = get_excel_data()
    # print(excel_data)  # Print the first column (email)

    # Print PDF texts one by one
    pdf_texts = get_pdf_texts()

    for user in excel_data:
        name = user[0]  # Assuming full name is in the first column (index 0)
        email = user[1]  # Assuming email is in the second column (index 1)
        print(f"Processing user: {name} ({email})")
        filename = is_name_in_pdf(name, pdf_texts)
        if filename:
            file_path = os.path.join(PDF_DIR, filename)
            send_email(email, name, file_path)
            print(f"Found PDF for name '{name}': {filename}")
        # else:
        #     print(f"No PDF found for name '{name}'")
