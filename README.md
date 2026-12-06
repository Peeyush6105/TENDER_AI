TenderAI

Upload a tender pack (PDF incl. scanned, XLSX, PNG/JPG, DOCX) and get every pump's requirements plus all bidding conditions (critical ones flagged), as screen view, Excel and JSON.

Run
pip install -r requirements.txt
Copy .env.example to .env and put your Groq key (or paste it under Advanced in the sidebar, or set GROQ_API_KEY in Streamlit secrets when hosting).
streamlit run app.py, upload all files, click Analyze.
Output (JSON schema_version 1.0)

pumps (one per type; numeric values normalised in code to m3/h, m, kW, rpm, degC, with as_written kept), conditions (category, critical flag, clause, source, amendment status), site_fluid_data, other_equipment_not_pumps, amendments_applied, issues_for_review. Anything not in the tender is shown as NOT STATED IN TENDER.