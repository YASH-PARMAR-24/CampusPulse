# CampusPulse — Campus Intelligence Dashboard

A dark-mode Streamlit application built around the supplied CampusPulse student dataset.

## Included features

- Five sections: Executive Overview, Student Experience, Service Performance, Campus Life, and AI Copilot & Reports.
- Reads the five analytical sheets directly from `CampusPulse_Student_Dataset.xlsx`.
- Interactive filters, Plotly charts, drill-down tables, and CSV downloads.
- Executive PDF summary download.
- Built-in evidence-based local chatbot answers and dashboard navigation actions.
- Optional Gemini integration for natural-language analysis. The app remains usable without an API key.
- Workbook upload control to replace the default workbook with an updated version using the same sheet structure.

## Run on Windows

1. Extract the ZIP file.
2. Make sure Python 3.10 or newer is installed.
3. Double-click `run_app.bat`, or open Command Prompt in this folder and run:

   ```bash
   python -m pip install -r requirements.txt
   python -m streamlit run app.py
   ```

4. Streamlit will show a local URL, normally `http://localhost:8501`.

## Enable Gemini

The app has a deterministic local analysis mode even without Gemini. To enable Gemini:

1. Create a `.streamlit/secrets.toml` file in this project folder.
2. Add:

   ```toml
   GEMINI_API_KEY = "your_api_key_here"
   ```

3. Restart the app.

Alternatively, set an environment variable named `GEMINI_API_KEY` before launching. Never commit or share your API key.

## Workbook requirements

The workbook must contain these sheets with the original column headers:

- `Student Survey`
- `Annual Investment`
- `Service Usage`
- `Complaints`
- `Campus Activities`

`READ ME` and `Data Dictionary` are retained in the supplied source workbook but are not used as dashboard fact tables.

## Analytical cautions built into the app

- The two survey years are independent samples, not repeated observations of the same students.
- Service usage metrics have different units; they should not be summed across service areas.
- Mean resolution time is an unweighted average of service-month mean values, not complaint-weighted case-level resolution time.
- The dataset is synthetic. Charts show descriptive patterns and do not establish cause and effect.
- Teaching has no corresponding Service Usage row, so the app does not invent usage values for Teaching.

## Main files

- `app.py` — Streamlit application.
- `CampusPulse_Student_Dataset.xlsx` — supplied workbook.
- `requirements.txt` — Python dependencies.
- `run_app.bat` — Windows launch helper.
