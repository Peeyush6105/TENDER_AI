Please note that response times may vary due to the free Groq API tier and the AI model's processing capabilities.


# TenderAI – Intelligent Tender Analysis System

TenderAI is an AI-powered tender analysis application that extracts pump specifications, bidding conditions, technical requirements, and important clauses from tender documents.

Upload a tender pack containing PDF (including scanned PDFs), XLSX, PNG/JPG, or DOCX files and get structured results through an interactive screen view, downloadable Excel report, and JSON output.

## 🚀 Live Demo

**Deployed Application:** [https://tenderai-vudkmjgkj3kwdhh25hzkjy.streamlit.app/]

## ✨ Key Features

- Supports PDF, scanned PDF, XLSX, DOCX, PNG, and JPG files.
- Extracts individual pump specifications and technical requirements.
- Identifies bidding conditions and flags critical clauses.
- Detects amendments and applies updated tender information.
- Extracts site and fluid data.
- Identifies other equipment apart from pumps.
- Highlights missing information as `NOT STATED IN TENDER`.
- Generates downloadable Excel and JSON reports.
- Includes an issues-for-review section for information requiring verification.

## 🛠️ Tech Stack

- **Frontend & Application:** Streamlit
- **Programming Language:** Python
- **AI & LLM:** Groq API
- **PDF Processing:** PyMuPDF
- **Data Processing:** Pandas
- **Excel Generation:** OpenPyXL
- **Word Document Processing:** Python-docx
- **Configuration:** Python-dotenv
- **Deployment:** Streamlit Community Cloud

## ⚙️ Installation & Execution

### 1. Clone the Repository

```bash
git clone <your-repository-url>
cd TenderAI
```

### 2. Create a Virtual Environment (Optional but Recommended)

```bash
python -m venv venv
```

Activate it:

**Windows:**
```bash
venv\Scripts\activate
```

**Linux / macOS:**
```bash
source venv/bin/activate
```

### 3. Install Dependencies

```bash
pip install -r requirements.txt
```

### 4. Configure API Key

Copy `.env.example` to `.env` and add your Groq API key:

```env
GROQ_API_KEY=your_groq_api_key
```

Alternatively, enter the API key through the application's sidebar or configure it using Streamlit Secrets when deploying.

### 5. Run the Application

```bash
streamlit run app.py
```

Open the local URL displayed in your terminal, usually:

`http://localhost:8501`

## 🔄 Application Workflow

1. **Upload Tender Pack:** Upload all relevant tender documents, including technical specifications, BOQ, drawings, and amendments.
2. **Document Processing:** The application extracts text and relevant data from supported document formats, including scanned PDFs.
3. **AI-Powered Analysis:** Groq processes the extracted information to identify pump specifications, bidding conditions, technical requirements, and amendments.
4. **Data Normalisation:** Numeric pump parameters are normalised into standard units while retaining their original written values.
5. **Validation & Review:** Critical conditions are flagged, amendments are tracked, and missing information is marked as `NOT STATED IN TENDER`.
6. **Results & Export:** View the extracted information on screen and download structured Excel and JSON reports.

## 📊 Output Structure

The generated JSON follows **schema_version 1.0** and contains:

- `pumps` – One entry per pump type, with normalised numeric values and original values.
- `conditions` – Bidding conditions, categories, critical flags, clauses, sources, and amendment status.
- `site_fluid_data` – Site and fluid-related information.
- `other_equipment_not_pumps` – Equipment other than pumps.
- `amendments_applied` – Identified and applied tender amendments.
- `issues_for_review` – Items requiring manual verification.

**Standard Units:** m³/h, m, kW, rpm, and °C.

## 📁 Sample Files

Sample tender documents are provided in the repository for testing and demonstration.

You can use these sample files to upload a tender pack, test the extraction process, and explore the generated results without needing your own tender documents.

## ⚠️ Important Notes

- A valid Groq API key is required for AI-powered analysis.
- Keep your API key private. Never commit `.env` or Streamlit secrets to GitHub.
- AI-extracted information should be reviewed against the original tender documents before making bidding decisions.
- Information not available in the uploaded documents is explicitly reported as `NOT STATED IN TENDER`.

---

**TenderAI – Simplifying Tender Analysis Through AI.**
