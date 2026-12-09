# AI Job Search Agent

This project builds a LangChain-based job search agent that:

- takes a natural-language prompt such as "entry level finance roles in Dallas"
- converts it into structured search criteria using OpenAI
- searches live job listings through the Adzuna API
- exports the results into an Excel workbook and optionally a Google Sheet

## Project structure

- `job_search_agents.py` – core intake/search/export logic
- `main.py` – simple CLI runner for entering a prompt
- `.env.example` – sample environment config
- `requirements.txt` – required Python packages

## Setup

1. Create a virtual environment and install dependencies:

   ```bash
   python3 -m venv .venv
   source .venv/bin/activate
   pip install -r requirements.txt
   ```

2. Copy `.env.example` to `.env` and fill in your keys:

   ```bash
   cp .env.example .env
   ```

   Required values:
   - `OPENAI_API_KEY`
   - `MODEL_NAME` (optional, defaults to `gpt-4o-mini`)
   - `ADZUNA_APP_ID`
   - `ADZUNA_API_KEY`
   - `EXCEL_EXPORT_PATH` (optional)
   - `GOOGLE_SHEET_ID` (optional for Google Sheets export)
   - `GOOGLE_SERVICE_ACCOUNT_JSON` (optional)

3. Run the app:

   ```bash
   python main.py
   ```

4. Enter a prompt such as:

   ```text
   I am looking for entry level finance roles in Dallas
   ```

5. The script will:
   - parse the prompt with OpenAI
   - search Adzuna for open roles
   - save job results to `jobs_output.xlsx`
   - optionally push the same rows to Google Sheets if configured

## Excel columns saved

The output file contains these columns:

- `job_name`
- `job_company`
- `job_description`
- `experience_required`
- `minimum_salary`
- `maximum_salary`
- `job_application_link`
- `posted_date`
- `job_application_due_date`

## Notes

- The system is designed for live job search via Adzuna.
- Google Sheets export is optional and requires a service-account JSON config.
- Adzuna may return fewer or more jobs depending on your filters and region.
