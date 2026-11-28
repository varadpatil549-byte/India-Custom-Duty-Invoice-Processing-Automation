# Custom Duty Invoice Processing Automation

> A Python-based automation solution for processing Invoice & BOE documents, performing PO/customer-part matching, generating structured Excel outputs, and maintaining processing logs, validation, and exception handling.

---

## 📌 Overview

The **Custom Duty Invoice Processing Automation** streamlines the processing of customs-duty invoice batches by combining document extraction, PO matching, data validation, automated output generation, and structured file management.

The solution is designed around a simple workflow:

**Input Documents → Python Processing → PO Matching → Data Validation → Excel/CSV Output → Processing Logs → Archive**

The application provides a lightweight interface for initiating processing and monitoring the current processing state.

---

## 🖥️ Application Snapshot

The application provides a centralized workspace to:

- Start invoice batch processing
- Monitor batches waiting for processing
- Check PO database availability
- View the latest PO database selected for processing
- Access generated output files
- Monitor the last processing run
- Track application readiness and processing status

![Application Snapshot](107c4a21-fdcb-4cc3-a578-422c10f83189.png)

---

## 📂 Folder Structure

The automation uses a structured folder-based workflow so that input, output, processed files, failures, and supporting reference data remain separated.

![Folder Structure Overview](assets/folder-structure-overview.png)

### Folder Overview

| Folder | Purpose |
|---|---|
| **Invoice & BOE** | Input folder where Invoice PDF and BOE PDF files are placed for processing. |
| **Output** | Stores generated Excel/CSV outputs and final processing results. |
| **Processed** | Stores successfully processed invoice and BOE files after completion. |
| **Failed** | Stores files that could not be processed because of missing, invalid, unreadable, or unsupported data. |
| **Logs** | Maintains execution information, processing status, errors, and troubleshooting details. |
| **SQL PO Database** | Contains PO/reference data used for validation, matching, and data enrichment. |
| **GitRepo** | Repository-related project files and source-control material. |

---

## 🔄 Processing Workflow

```text
Invoice + BOE PDFs
        │
        ▼
Invoice & BOE Folder
        │
        ▼
Python Automation
        │
        ├── Read Documents
        │
        ├── Extract Required Data
        │
        ├── Match PO / Customer Part
        │
        ├── Validate Data
        │
        └── Handle Exceptions
        │
        ▼
Generate Excel / CSV Output
        │
        ├───────────────┐
        ▼               ▼
   Successful        Failed
        │               │
        ▼               ▼
   Processed         Failed
        │
        ▼
      Logs
```

---

## ⚙️ Key Capabilities

### 📄 Invoice & BOE Processing
Processes invoice and Bill of Entry PDF documents from the designated input folder.

### 🔎 Data Extraction
Extracts required information from source documents for downstream processing and output generation.

### 🔗 PO Matching
Uses the PO reference database to support PO and customer-part matching during processing.

### 📊 Automated Output Generation
Creates structured Excel/CSV output files containing the processed information.

### 📁 Automated File Management
Automatically separates successfully processed files from files requiring exception handling.

### 📝 Logging & Validation
Maintains processing logs and validation information to support monitoring and troubleshooting.

### ⚠️ Exception Handling
Files that cannot be processed successfully are separated into the `Failed` folder for review.

---

## 🛠️ Technology Stack

- **Python**
- **PDF processing**
- **Pandas**
- **OpenPyXL**
- **PySide6**
- **Pillow**
- **SQL/reference data**
- **Excel/CSV**
- **Python-based automation**

---

## 📋 Requirements

- Windows operating system
- Python 3.10 or newer
- Access to the required PO/reference database
- Invoice and BOE PDF files following the expected document structure
- Required Python packages listed in `requirements.txt`

Install the dependencies using:

```bash
pip install -r requirements.txt
```

---

## 🚀 Getting Started

### 1. Clone the repository

```bash
git clone https://github.com/<your-username>/custom-duty-invoice-processing-automation.git
```

```bash
cd custom-duty-invoice-processing-automation
```

### 2. Create a virtual environment

```bash
python -m venv .venv
```

Activate it on Windows:

```powershell
.venv\Scripts\activate
```

### 3. Install dependencies

```bash
pip install -r requirements.txt
```

### 4. Prepare the folder structure

Ensure the required folders are available:

```text
Invoice & BOE/
Failed/
Logs/
Output/
Processed/
SQL PO Database/
```

### 5. Add input documents

Place the required:

- Invoice PDF
- BOE PDF

inside:

```text
Invoice & BOE/
```

### 6. Run the automation

Run the application's main Python entry point.

```bash
python <main_script>.py
```

> Replace `<main_script>.py` with the project's actual entry-point filename.

---

## 📤 Output

After successful processing, the automation generates the required structured output files under:

```text
Output/
```

Successfully completed source documents are moved/archived under:

```text
Processed/
```

Any documents that cannot be processed are routed to:

```text
Failed/
```

Execution and exception information is maintained under:

```text
Logs/
```

---

## 🔐 Data & Security

This repository is intended to demonstrate the automation architecture and implementation approach.

Do **not** commit:

- Confidential invoice documents
- Customer/vendor information
- Production PO databases
- Credentials
- API keys
- Environment files
- Personally identifiable information
- Internal business data

Use sample or anonymized documents when demonstrating the solution.

---

## 📈 Future Enhancements

Potential enhancements include:

- Additional document formats
- Advanced OCR capabilities
- Expanded validation rules
- Improved exception dashboards
- Database/API integration
- Automated notification workflows
- Enhanced audit reporting
- Packaged executable deployment

---

## 📄 License

This project is released under the MIT License.

See [`LICENSE`](LICENSE) for details.

---

## 👨‍💻 Author

Developed as a Python-based process automation and invoice-processing solution.

**Built with Python • Automation • Data Processing • Document Intelligence**
