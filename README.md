# Doc Extract & Report

An end-to-end research copilot that lets analysts scrape public webpages (including YouTube transcripts), ingest uploaded documents, summarize them with Google Gemini, and stitch curated summaries into an executive-ready report - entirely inside a Streamlit workspace.

## Key Features

- **Multi-source ingestion** – Crawl arbitrary URLs via Crawl4AI or upload PDF/DOCX/TXT/MD files for processing.
- **Financial-grade summarization** – Gemini prompts tuned for extracting financial metrics, strategy signals, and outlook commentary.
- **User management** – Lightweight login/register flow backed by `users.txt` for gated access.
- **History & statefulness** – Persist raw extracts, processed summaries, and generated reports with download buttons for each artifact.
- **Report builder** – Combine any subset of processed summaries (and prior reports) into a new synthesized deliverable with Markdown and DOCX exports.

## Tech Stack

- **UI** - Streamlit
- **Crawling** - Crawl4AI, `youtube-transcript-api`
- **LLM** - `google-generativeai` (Gemini models)
- **Document parsing** - `PyPDF2`, `python-docx`
- **Packaging** - `requirements.txt` pinned for Python ≥3.11


## Prerequisites

1. **Python** 3.11 or newer (project tested on Windows/WSL; Linux/macOS also work).
2. **Google AI Studio API key** with access to Gemini `generateContent`.
3. (Optional) Git for cloning the repository.

## Configuration

- **`GOOGLE_API_KEY`**
  - **Required** for Gemini.
  - Set before running the app.
  - `line 382 main.py`

- **`summarization_prompt.txt` / `reporting_prompt.txt`**
  - Automatically created if missing.
  - Can be edited via Streamlit UI or manually for shared defaults.

## How to Download and Install Python

### Windows

1. Go to the official download page: https://www.python.org/downloads/
2. Download the latest **Python 3.11+ installer** for Windows.
3. Run the installer.
4. **Important:** Check the box **“Add Python to PATH”**.
5. Click **Install Now**.
6. After installation, verify by running in PowerShell:
   ```sh
   python --version
   ```

## Installation and Running the System

1. Clone the repository
   ```bash
   git clone <repo-url>
   cd doc-extract-and-report
   ```
2. Create a virtual environment
   ```bash
   python -m venv .venv
   ```
3. Activate venv
   ```bash
   # Windows (PowerShell)
   .venv\Scripts\Activate.ps1
   ```
   ```bash
   # macOS/Linux
   source .venv/bin/activate
   ```
4. Install dependencies
   ```bash
   pip install -r requirements.txt
   ```
5. Run Streamlit UI
   ```bash
   streamlit run app.py
   ```
Access `http://localhost:8501`, log in or register, and begin extracting content.

> ⚠️ The dependency list targets recent releases (Streamlit 1.51, Crawl4AI 0.7.6, Gemini SDK 0.8.5). Building inside a clean virtual env avoids DLL/version conflicts.

## Using the Application

1. **Authenticate**
   - Register with name, email, org, and password (stored as SHA-256 hash) or log in with existing credentials.

2. **Ingest data**
   - **Add URL**: Paste a URL, optionally tweak the summarization prompt, and click *Extract*. Duplicate URLs trigger a replace confirmation.
   - **Upload files**: Send PDF, DOCX, TXT, or Markdown files. Each file becomes a pseudo-URL (`file://filename`) so it appears in history.

3. **Review outputs**
   - The app saves both the raw scrape (`extracted_data/`) and the Gemini summary (`processed_data/`). Each entry provides download buttons and collapsible previews.

4. **Build reports**
   - Head to *Build Report*, select any processed summaries (filtered per logged-in user), optionally include previously generated reports, customize the reporting prompt, and click *Generate Report*.
   - Outputs render inline, persist under `generated_reports/`, and offer Markdown + DOCX downloads. Sources are tracked for each report to maintain provenance.

5. **Customize prompts**
   - Both summarization and reporting prompts can be edited via the UI and saved back to disk, letting teams steer the LLM output toward their playbooks.

## Data & Folder Layout

```
.
├── app.py                  # Streamlit UI & workflow orchestration
├── main.py                 # Crawling, summarization, persistence helpers
├── requirements.txt        # Locked dependencies
├── users.txt               # Seed user records (TSV)
├── extracted_data/         # Raw markdown + index.txt
├── processed_data/         # Gemini summaries + index.txt
├── uploaded_files/         # Source uploads + index.txt
├── generated_reports/      # Saved reports + index.txt
├── summarization_prompt.txt
└── reporting_prompt.txt
```

All data folders are per-user aware—the indices keep `user_id` columns so each account sees only its own artifacts.

## Troubleshooting

- **`RuntimeError: GOOGLE_API_KEY not set`**
  - Check the key in `main.py`.

- **Crawl fails with headless browser errors**
  - Playwright browsers may be missing.
  - Run: `playwright install`
  - Ensure outbound HTTPS access if Crawl4AI requires it.

- **Summaries come back empty**
  - Gemini may throttle or reject prompts.
  - Check API quota or simplify instructions.
  - Inspect any `st.warning` output in the UI.

- **Uploaded DOCX/PDF returns garbled text**
  - File may be encrypted.
  - `python-docx` and `PyPDF2` are best-effort and may fail on complex formatting.

- **Duplicate URLs not updating**
  - You must click **Re-extract and Replace**.
  - The app intentionally prevents silent overwrites.