# 🎯 Certificate Automation Pipeline

![Banner](assets/banner.png)

## 📌 Overview
An end-to-end professional automation system designed to streamline the generation and distribution of digital certificates. This pipeline integrates **Python**, **Microsoft PowerPoint**, and **Google Apps Script** to transform raw participant data into elegant, personalized PDF certificates delivered directly to their inboxes.

## ✨ Key Features
- **Smart Generation**: Uses `python-pptx` and `win32com` for pixel-perfect PDF conversion via PowerPoint.
- **Dynamic Templates**: Easily modify layouts using PowerPoint or Canva.
- **Bulk Processing**: Handles hundreds of certificates in minutes.
- **Cloud Distribution**: Automated email delivery via Google Apps Script and Gmail.
- **Status Tracking**: Real-time status updates (Sent/Error/File Not Found) in Google Sheets.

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
PDFs will be generated in the `certificates/` directory.

### 5. Automated Distribution
1. Upload the `certificates/` folder to **Google Drive**.
2. Copy the names and emails to a **Google Sheet**.
3. Open **Extensions -> Apps Script** and paste the code from `scripts/email_automation.gs`.
4. Update the `folderId` in the script and click **Run**.

---

## 📁 Project Structure
```text
certificate-automation/
├── assets/             # Documentation assets
├── certificates/       # Generated PDF output (git-ignored)
├── data/               # Source CSV data
├── scripts/            # Python & Apps Script logic
├── templates/          # PPTX & Image templates
├── LICENSE             # MIT License
├── README.md           # Documentation
└── requirements.txt    # Dependencies
```

## 🛠️ Technologies Used
- **Python 3.10+**: Core processing logic.
- **Pandas**: Data manipulation.
- **python-pptx**: Template manipulation.
- **pywin32**: PowerPoint COM integration.
- **Google Apps Script**: Email automation & Drive integration.

## 📄 License
This project is licensed under the MIT License - see the [LICENSE](LICENSE) file for details.

---
---
Developed with ❤️ by **Sumeet Prajapati**.
