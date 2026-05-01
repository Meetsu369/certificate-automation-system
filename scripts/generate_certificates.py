import pandas as pd
from pptx import Presentation
import win32com.client
import os
import traceback
import sys

# Force stdout to use UTF-8 if possible, or just avoid emojis
# sys.stdout.reconfigure(encoding='utf-8') # Only works in Python 3.7+

# ==============================
# CONFIG (Adapted for project structure)
# ==============================
INPUT_FILE = "data/data.csv"
TEMPLATE_FILE = "templates/certificate_template.pptx"
OUTPUT_FOLDER = "certificates"
LOG_FILE = "scripts/error_log.txt"

# ==============================
# SETUP
# ==============================
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

# Clear old log
with open(LOG_FILE, "w", encoding="utf-8") as f:
    f.close()

# ==============================
# LOAD DATA
# ==============================
try:
    data = pd.read_csv(INPUT_FILE)
    data.columns = data.columns.str.strip()
except Exception as e:
    print(f"Error: Failed to read CSV: {e}")
    exit()

# ==============================
# VALIDATE COLUMN
# ==============================
if "name" not in data.columns:
    print("Error: Column 'name' not found in CSV")
    print("Available columns:", list(data.columns))
    exit()

# ==============================
# HELPERS
# ==============================
def format_name(name):
    return " ".join(word.capitalize() for word in str(name).strip().split())

def log_error(msg):
    with open(LOG_FILE, "a", encoding="utf-8") as f:
        f.write(msg + "\n")

def replace_text(shape, name):
    if not shape.has_text_frame:
        return
    
    for paragraph in shape.text_frame.paragraphs:
        full_text = "".join(run.text for run in paragraph.runs)
        
        if "<<name>>" in full_text:
            new_text = full_text.replace("<<name>>", name)
            
            if paragraph.runs:
                for run in paragraph.runs:
                    run.text = ""
                paragraph.runs[0].text = new_text

# ==============================
# START POWERPOINT SAFELY
# ==============================
try:
    ppt = win32com.client.Dispatch("PowerPoint.Application")
except Exception as e:
    print(f"Error: PowerPoint not available: {e}")
    exit()

# ==============================
# PROCESS LOOP
# ==============================
success_count = 0
fail_count = 0

for i, row in data.iterrows():
    try:
        raw_name = row["name"]
        
        if pd.isna(raw_name):
            raise ValueError("Name is empty")

        name = format_name(raw_name)
        safe_name = name.replace(" ", "_")

        pptx_file = os.path.abspath(os.path.join(OUTPUT_FOLDER, f"temp_{safe_name}.pptx"))
        pdf_file = os.path.abspath(os.path.join(OUTPUT_FOLDER, f"certificate_{safe_name}.pdf"))

        # ==============================
        # CREATE PPT
        # ==============================
        prs = Presentation(TEMPLATE_FILE)

        for slide in prs.slides:
            for shape in slide.shapes:
                replace_text(shape, name)

        prs.save(pptx_file)

        # ==============================
        # CONVERT TO PDF (SAFE)
        # ==============================
        try:
            presentation = ppt.Presentations.Open(pptx_file, WithWindow=False)
            presentation.SaveAs(pdf_file, FileFormat=32)
            presentation.Close()
        except Exception as e:
            raise Exception(f"PPT to PDF conversion failed: {e}")

        # Remove temp file
        if os.path.exists(pptx_file):
            os.remove(pptx_file)

        print(f"Generated: {pdf_file}")
        success_count += 1

    except Exception as e:
        fail_count += 1
        error_msg = f"Error: Row {i+1} failed: {e}"
        print(error_msg)
        log_error(error_msg)
        log_error(traceback.format_exc())

# ==============================
# CLEANUP
# ==============================
try:
    ppt.Quit()
except:
    pass

# ==============================
# FINAL REPORT
# ==============================
print("\n" + "="*30)
print(f"Success: {success_count}")
print(f"Failed: {fail_count}")
print(f"Check '{LOG_FILE}' for details")
print("="*30)
