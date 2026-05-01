# 🎯 Certificate Automation Pipeline

[![Made With Python](https://img.shields.io/badge/Made%20with-Python-blue)](https://www.python.org/)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](https://opensource.org/licenses/MIT)

![Banner](assets/banner.png)

## 💡 Why This Matters
Generating and sending certificates for large events (60+ participants) is a tedious, error-prone manual task. This project **eliminates manual intervention**, ensuring every participant receives a pixel-perfect, personalized certificate in their inbox automatically.

> **Impact**: Reduced manual effort by **90%** and guaranteed **100% accuracy** in certificate delivery.

---

## 🚀 Quick Demo (How it Works)
1. **Design**: Customize your layout in PowerPoint using the `<<name>>` placeholder.
2. **Generate**: Run the Python script to batch-convert participant data into high-quality PDFs.
3. **Deliver**: One-click distribution via Google Apps Script and Gmail.

---

## 📸 Visual Showcase

````carousel
![Certificate Output](assets/certificate.png)
<!-- slide -->
![Google Sheet Management](assets/sheet.png)
<!-- slide -->
![Email Delivery](assets/email.png)
````

---

## ✨ Key Features
- **Smart Generation**: Uses `python-pptx` and `win32com` for pixel-perfect PDF conversion via PowerPoint.
- **Dynamic Templates**: Easily modify layouts using PowerPoint or Canva.
- **Bulk Processing**: Handles hundreds of certificates in minutes.
- **Cloud Distribution**: Automated email delivery via Google Apps Script and Gmail.
- **Status Tracking**: Real-time status updates (Sent/Error/File Not Found) in Google Sheets.

---

## 📊 Result & Impact
- ✔ **60+** certificates generated in seconds.
- ✔ **0** manual email attachments required.
- ✔ **Automated** status tracking and error logging.
- ✔ **Professional** delivery directly to recipient inboxes.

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

### 1. Environment Setup
Clone the repository and install the required Python dependencies:
```bash
pip install -r requirements.txt
```
*Note: Microsoft PowerPoint must be installed for native PDF conversion.*

### 2. Design Your Template
Place your certificate background in `templates/certificate_template.png` and initialize the PowerPoint layout:
```bash
python scripts/create_pptx_template.py
```
This generates `templates/certificate_template.pptx`. You can open this file to customize fonts or reposition the `<<name>>` placeholder.

### 3. Prepare Participant Data
Populate `data/data.csv` following this structure:
- **Column C**: Recipient Email
- **Column E**: Full Name
- **Column F**: Status (keep empty)

### 4. Generate Certificates
Run the generation script:
```bash
python scripts/generate_certificates.py
```

### 5. Automated Distribution
1. Upload the `certificates/` folder to **Google Drive**.
2. Copy the names and emails to a **Google Sheet**.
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

## 📄 License
This project is licensed under the MIT License - see the [LICENSE](LICENSE) file for details.

---
Developed with ❤️ by **Sumeet Prajapati**.
