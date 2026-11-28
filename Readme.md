# Custom Duty Invoice Processing Automation

> A Python-based automation solution for processing Invoice and BOE documents, performing PO and customer-part matching, generating structured outputs, and managing the complete document-processing workflow.

---

## 📌 Overview

**Custom Duty Invoice Processing Automation** is a Python-based solution designed to automate the processing of customs-duty invoice batches.

The solution brings together document processing, PO database matching, validation, Excel output generation, logging, batch processing, and exception handling into a structured workflow.

Instead of manually processing individual invoice and BOE documents, users can place the required documents into the designated input folder and allow the automation to handle the downstream processing.

### Core Workflow

**Invoice & BOE → Document Processing → PO Matching → Validation → Output Generation → File Management → Logs**

---

## 🖥️ Application Overview

The application provides a centralized interface for initiating invoice processing and monitoring the current state of the automation.

Key areas available through the application include:

- Processing status
- Batch queue monitoring
- PO database status
- Latest PO database information
- Automation execution
- Last-run information
- Generated output access
- Overall system readiness

![Application Overview](ProductSample/107c4a21-fdcb-4cc3-a578-422c10f83189.png)

---

## 📂 Folder Structure

The automation follows a structured folder-based workflow to keep input documents, generated outputs, processed files, failed files, logs, and reference data organized.

![Folder Structure](ProductSample/c5f3c1ae-2730-4822-aede-6c07702f32b2.png)

### Folder Overview

| Folder | Purpose |
|---|---|
| **Invoice & BOE** | Input location where Invoice and BOE PDF documents are placed for processing. |
| **Output** | Stores the generated Excel/CSV outputs and final processing results. |
| **Processed** | Stores documents that have been successfully processed. |
| **Failed** | Stores documents that could not be processed successfully and require review. |
| **Logs** | Maintains processing logs, execution information, validation results, and exception details. |
| **SQL PO Database** | Contains PO/reference information used during matching and validation. |
| **GitRepo** | Contains the source code and repository-related project files. |

---

## 🔄 Processing Workflow

```text
                    ┌──────────────────────┐
                    │    Invoice & BOE     │
                    │     Input Folder     │
                    └──────────┬───────────┘
                               │
                               ▼
                    ┌──────────────────────┐
                    │   Python Automation  │
                    └──────────┬───────────┘
                               │
             ┌─────────────────┼─────────────────┐
             ▼                 ▼                 ▼
      Read Documents      Extract Data       Validate
             │                 │                 │
             └─────────────────┼─────────────────┘
                               ▼
                    ┌──────────────────────┐
                    │     PO Matching      │
                    │ PO + Customer Part   │
                    └──────────┬───────────┘
                               │
                               ▼
                    ┌──────────────────────┐
                    │   Output Generation  │
                    │   Excel / CSV Files  │
                    └──────────┬───────────┘
                               │
                ┌──────────────┼──────────────┐
                ▼              ▼              ▼
           Processed        Failed          Logs
             Files          Files        & Status
```

---

## ⚙️ Key Capabilities

### 📄 Invoice & BOE Processing

Processes Invoice and Bill of Entry PDF documents placed in the designated input folder.

### 🔎 Document Data Extraction

Reads required information from source documents and prepares the extracted information for downstream processing.

### 🔗 PO Matching

Uses the available PO database to support PO and customer-part matching during invoice processing.

### 📊 Automated Output Generation

Generates structured Excel/CSV outputs containing the processed information required for downstream activities.

### ⚡ Batch Processing

Allows invoice batches to be processed through a centralized automation workflow instead of relying on individual manual processing.

### 📁 Automated File Management

Maintains separate locations for:

- Pending input files
- Successfully processed files
- Failed files
- Generated outputs
- Processing logs

### 📝 Logging & Validation

Maintains processing information to support monitoring, validation, troubleshooting, and auditability.

### ⚠️ Exception Handling

Documents that cannot be processed successfully are separated into the `Failed` folder for further investigation.

---

## 🖥️ Application Capabilities

The application interface provides visibility into the automation process.

### Processing Status

Provides visibility into:

- Batches waiting for processing
- Completed batches
- PO database readiness

### PO Database

Displays the latest PO database selected for processing and provides access to relevant PO information.

### Automation Execution

The **Run Automation** action initiates processing of the selected invoice batches.

### Output Access

The **Open Output** functionality provides quick access to the generated processing files.

### System Status

Displays the current readiness state of the application and indicates whether the required processing environment is ready.

---

## 🛠️ Technology Stack

The solution is built primarily using Python and supporting data-processing libraries.

### Core Technologies

- **Python**
- **Pandas**
- **OpenPyXL**
- **pdfplumber**
- **PySide6**
- **Pillow**
- **Excel / CSV**
- **PO reference/database data**

---

## 📋 Requirements

Before running the automation, ensure the following are available:

- Windows operating system
- Python 3.10 or newer
- Required Python packages
- Required PO/reference database
- Invoice PDF documents
- BOE PDF documents
- Appropriate folder structure

Install the required Python dependencies using:

```bash
pip install -r requirements.txt
```

---

## 🚀 Getting Started

### 1. Clone the Repository

```bash
git clone https://github.com/<your-username>/<repository-name>.git
```

Navigate into the repository:

```bash
cd <repository-name>
```

---

### 2. Create a Virtual Environment

```bash
python -m venv .venv
```

Activate the environment on Windows:

```powershell
.venv\Scripts\activate
```

---

### 3. Install Dependencies

```bash
pip install -r requirements.txt
```

---

### 4. Prepare the Folder Structure

Ensure the required processing folders are available:

```text
Invoice & BOE/
Failed/
Logs/
Output/
Processed/
SQL PO Database/
```

---

### 5. Add Input Documents

Place the required Invoice and BOE PDF documents inside:

```text
Invoice & BOE/
```

The automation will use these documents as the processing input.

---

### 6. Run the Application

Run the project's main Python application:

```bash
python <main_script>.py
```

> Replace `<main_script>.py` with the appropriate application entry-point file from the repository.

---

## 📤 Output

After processing is completed, the automation organizes the resulting files into the appropriate folders.

### Successful Processing

Processed source documents are maintained under:

```text
Processed/
```

### Generated Results

Generated Excel/CSV files are maintained under:

```text
Output/
```

### Failed Processing

Documents that could not be processed successfully are maintained under:

```text
Failed/
```

### Execution Logs

Processing and exception information is maintained under:

```text
Logs/
```

---

## 🔐 Data & Security

This repository is intended to demonstrate the implementation and architecture of the automation.

**Do not commit confidential or production data to the repository.**

The following should not be uploaded:

- Production invoice documents
- Production BOE documents
- Confidential customer information
- Vendor information
- Production PO databases
- Credentials
- API keys
- Passwords
- Environment files
- Personally identifiable information
- Other confidential business information

Use anonymized or sample data when demonstrating the solution.

---

## 📈 Potential Enhancements

The solution can be further extended with:

- OCR-based document extraction
- Additional document formats
- Advanced validation rules
- Automated exception dashboards
- Database/API integration
- Automated email notifications
- Enhanced audit reporting
- Additional document classification
- Packaged executable deployment
- Centralized monitoring and reporting

---

## 📁 Repository Structure

```text
Custom-Duty-Invoice-Processing-Automation/
│
├── ProductSample/
│   ├── 107c4a21-fdcb-4cc3-a578-422c10f83189.png
│   └── c5f3c1ae-2730-4822-aede-6c07702f32b2.png
│
├── code/
│   └── Python automation scripts
│
├── Invoice & BOE/
├── Failed/
├── Logs/
├── Output/
├── Processed/
├── SQL PO Database/
│
├── README.md
├── requirements.txt
├── LICENSE.txt
└── .gitignore
```

---

## 📄 License

This project is licensed under the **MIT License**.

See [`LICENSE.txt`](LICENSE.txt) for more information.

---

## 👨‍💻 Project

**Custom Duty Invoice Processing Automation**

Built with:

**Python • Document Processing • Data Automation • PO Matching • Excel Automation • Exception Handling**
