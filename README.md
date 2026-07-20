# Docx → PDF (Template)

This workspace contains a minimal React-style frontend and an Express backend that accepts a `.docx` upload and generates a 25-page PDF report matching the specified template.

Structure:
- `server/` — Express server (run `npm install` here)
- `client/` — static frontend (open `client/index.html`) or served by the server
- `convert_worker.py` — Python wrapper that calls the existing `generate_full_report.py` to produce the templated PDF
- `generate_full_report.py` — existing generator used by the worker

Quick start (Windows):

1. Install Node dependencies

```powershell
cd "report generation/server"
npm install
```

2. Install Python requirements (optional if already installed)

```powershell
C:/Python314/python.exe -m pip install --user -r server/requirements.txt
```

3. Start the server

```powershell
node server/index.js
```

4. Open the frontend in a browser:

- Visit `http://localhost:3000/` and upload your `.docx` file. The server will run the Python generator and return the PDF.

Notes:
- The Python environment used is `C:/Python314/python.exe` (adjust server/index.js if different).
- The worker copies the uploaded file to `client_responses.docx` and invokes `generate_full_report.py` which writes `Rienzie_Discovery_Report_Full.pdf` then the worker returns it.
- For production, secure and sanitize uploads and consider queueing/async processing for large files.
