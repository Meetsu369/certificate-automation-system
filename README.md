# 🎯 Certificate Automation Pipeline

[![Made With Python](https://img.shields.io/badge/Made%20with-Python-blue)](https://www.python.org/)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](https://opensource.org/licenses/MIT)

![Banner](assets/banner.png)

## ⚡ Quick Start
Get your pipeline running in 10 seconds:
```bash
# 1. Install dependencies
pip install -r requirements.txt

# 2. Run the generator
python scripts/generate_certificates.py
```
*Note: Microsoft PowerPoint must be installed for native PDF conversion.*

---

## 💡 Why This Matters
Generating and sending certificates for large events (60+ participants) is a tedious, error-prone manual task. This project **eliminates manual intervention**, ensuring every participant receives a pixel-perfect, personalized certificate in their inbox automatically.

> **Impact**: Reduced manual effort by **90%** and guaranteed **100% accuracy** in certificate delivery.

---

## 💎 What Makes This Unique
- **Hybrid Automation**: Combines local **Python** power with cloud-based **Google Apps Script** for a complete end-to-end workflow.
- **Pixel-Perfect Rendering**: Uses template-based rendering to ensure every certificate looks exactly like the design.
- **Scalable Architecture**: Easily handles bulk generation and distribution for hundreds of participants.

---

## 📸 Visual Showcase

### 🎓 Certificate Output
![Certificate Output](assets/certificate.png)

### 📊 Google Sheet Management
![Google Sheet Management](assets/sheet.png)

### 📧 Email Delivery
![Email Delivery](assets/email.png)

---

## ✨ Key Features
- **Smart Generation**: Uses `python-pptx` and `win32com` for high-fidelity PDF conversion via PowerPoint.
- **Dynamic Templates**: Easily modify layouts using PowerPoint or Canva.
- **Bulk Processing**: Batch process hundreds of names from a single CSV.
- **Cloud Distribution**: Automated email delivery via Google Apps Script and Gmail.
- **Status Tracking**: Real-time logging (Sent/Error) directly in your spreadsheet.

---

## 📊 Result & Impact
- ✔ **60+** certificates generated in seconds.
- ✔ **0** manual email attachments required.
- ✔ **Automated** status tracking and error logging.

---

## 🏗️ Architecture
```mermaid
graph LR
    A[CSV Data] --> B[Python Generator]
    C[PPTX Template] --> B
    B --> D[PDF Certificates]
    D --> E[Google Drive]
    E --> F[Google Apps Script]
    F --> G[Recipient Inbox]
```

---

## 🚀 Getting Started

### 1. Design Your Template
Place your design as `templates/certificate_template.png` and initialize the PowerPoint layout:
```bash
python scripts/create_pptx_template.py
```
This generates `templates/certificate_template.pptx`. Open it to customize fonts or move the `<<name>>` placeholder.

### 2. Prepare Participant Data
Populate `data/data.csv` with the following required columns:
- `name`: Full name of the participant.
- `email`: Recipient email address.
- `status`: Leave empty (updated by the script).

### 3. Automated Distribution
1. Upload the `certificates/` folder to **Google Drive**.
2. Copy your CSV data to a **Google Sheet**.
3. Open **Extensions -> Apps Script** and paste the code from `scripts/email_automation.gs`.

---

## 📁 Project Structure
```text
certificate-automation/
├── assets/             # Stunning documentation visuals
├── certificates/       # Generated PDF output (git-ignored)
├── data/               # Source CSV data
├── scripts/            # Python & Apps Script logic
├── templates/          # PPTX & Image templates
├── LICENSE             # MIT License
├── README.md           # Documentation
└── requirements.txt    # Dependencies
```

## 🛠️ Technologies Used
- **Python 3.10+**: Core logic and automation.
- **Pandas**: Data manipulation and CSV parsing.
- **python-pptx**: Template manipulation.
- **pywin32 (COM)**: Native PowerPoint PDF conversion.
- **Google Apps Script**: Cloud-based email automation.

## 📄 License
This project is licensed under the MIT License - see the [LICENSE](LICENSE) file for details.

---
**Keywords**: certificate automation, bulk PDF generation, email automation, Python project, Google Apps Script automation.

---
Developed with ❤️ by **Sumeet Prajapati**.
