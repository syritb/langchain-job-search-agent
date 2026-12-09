import json
import os
from datetime import datetime
from typing import Any, Dict, List, Optional

import pandas as pd
import requests
from dotenv import load_dotenv
from langchain_core.prompts import ChatPromptTemplate
from langchain_openai import ChatOpenAI
from pydantic import BaseModel, Field

load_dotenv()


class SearchCriteria(BaseModel):
    title: str = Field(description="Primary job title or role to search for.")
    keywords: List[str] = Field(default_factory=list, description="Relevant keywords for the role.")
    location: str = Field(default="United States", description="City, state, or region to search within.")
    experience_level: str = Field(default="entry level", description="Experience level like entry level, mid level, senior.")
    remote: bool = Field(default=False, description="Whether remote-only jobs should be included.")
    country: str = Field(default="us", description="Country code for job search, such as us or gb.")
    salary_min: Optional[int] = Field(default=None, description="Optional minimum annual salary in USD.")
    salary_max: Optional[int] = Field(default=None, description="Optional maximum annual salary in USD.")
    max_results: int = Field(default=10, ge=1, le=50)


class JobRecord(BaseModel):
    job_name: str
    job_company: str
    job_description: str
    experience_required: str
    minimum_salary: Optional[int]
    maximum_salary: Optional[int]
    job_application_link: str
    posted_date: str
    job_application_due_date: str


class PromptIntakeAgent:
    """Parses a user request into a structured job search query using OpenAI."""

    def __init__(self, model_name: Optional[str] = None):
        self.api_key = os.getenv("OPENAI_API_KEY")
        if not self.api_key:
            raise ValueError("OPENAI_API_KEY is missing. Add it to your .env file.")

        llm = ChatOpenAI(
            model=model_name or os.getenv("MODEL_NAME", "gpt-4o-mini"),
            api_key=self.api_key,
            temperature=0,
        )

        prompt = ChatPromptTemplate.from_messages(
            [
                (
                    "system",
                    """You convert a user's job search request into a clean JSON query.

                    Extract:
                    - job title or role
                    - relevant keywords for that role
                    - location (city or metro area)
                    - experience level (such as entry level, mid level, senior)
                    - whether remote-only jobs are preferred
                    - salary range if mentioned
                    - country code to use in the job search
                    - max number of results to return

                    Return only valid JSON matching the schema.
                    """,
                ),
                ("human", "{user_prompt}"),
            ]
        )

        self.chain = prompt | llm.with_structured_output(SearchCriteria)

    def parse_prompt(self, user_prompt: str) -> SearchCriteria:
        response = self.chain.invoke({"user_prompt": user_prompt})
        return response


class AdzunaJobSearcher:
    """Searches live job postings using the Adzuna API."""

    def __init__(self):
        self.app_id = os.getenv("ADZUNA_APP_ID")
        self.api_key = os.getenv("ADZUNA_API_KEY")
        if not self.app_id or not self.api_key:
            raise ValueError("ADZUNA_APP_ID and ADZUNA_API_KEY are missing. Add them to your .env file.")

    def _extract_text(self, value: Any) -> str:
        if value is None:
            return ""
        if isinstance(value, str):
            return value.strip()
        return str(value)

    def _normalize_salary(self, value: Any) -> Optional[int]:
        if value is None:
            return None
        try:
            return int(float(value))
        except (TypeError, ValueError):
            return None

    def _guess_experience(self, title: str, description: str, fallback: str) -> str:
        text = f"{title} {description}".lower()
        if "senior" in text:
            return "senior"
        if "lead" in text:
            return "lead"
        if "mid" in text or "intermediate" in text:
            return "mid level"
        if "entry" in text or "junior" in text or "associate" in text:
            return "entry level"
        return fallback

    def search(self, criteria: SearchCriteria) -> List[Dict[str, Any]]:
        query_title = criteria.title.strip() or " ".join(criteria.keywords) or "jobs"
        query_keywords = " ".join(criteria.keywords) if criteria.keywords else query_title

        if criteria.experience_level:
            query_title = f"{criteria.experience_level} {query_title}".strip()

        region = (criteria.country or "us").lower()
        params = {
            "app_id": self.app_id,
            "app_key": self.api_key,
            "what": query_title,
            "where": criteria.location,
            "results_per_page": min(criteria.max_results, 50),
            "sort_by": "date",
        }

        if criteria.remote:
            params["remote_only"] = "1"

        url = f"https://api.adzuna.com/v1/api/jobs/{region}/search/1"
        try:
            response = requests.get(url, params=params, timeout=30)
            response.raise_for_status()
        except requests.HTTPError as exc:
            raise RuntimeError(
                f"Adzuna request failed for region '{region}' with query '{query_title}' in '{criteria.location}'. "
                f"Status: {response.status_code}. Response: {response.text[:500]}"
            ) from exc

        payload = response.json()

        results = payload.get("results", [])
        jobs: List[Dict[str, Any]] = []

        for result in results:
            title = self._extract_text(result.get("title"))
            company = self._extract_text(result.get("company", {}).get("display_name")) or "Unknown Company"
            description = self._extract_text(result.get("description"))
            posted_date = self._extract_text(result.get("created"))
            link = self._extract_text(result.get("redirect_url") or result.get("url"))
            due_date = self._extract_text(result.get("created") or "")
            salary_min = self._normalize_salary(result.get("salary_min"))
            salary_max = self._normalize_salary(result.get("salary_max"))

            job_entry = {
                "job_name": title,
                "job_company": company,
                "job_description": description,
                "experience_required": self._guess_experience(title, description, criteria.experience_level),
                "minimum_salary": salary_min,
                "maximum_salary": salary_max,
                "job_application_link": link,
                "posted_date": posted_date,
                "job_application_due_date": due_date,
            }

            if criteria.salary_min is not None:
                min_salary = job_entry["minimum_salary"]
                if min_salary is not None and min_salary < criteria.salary_min:
                    continue
            if criteria.salary_max is not None:
                max_salary = job_entry["maximum_salary"]
                if max_salary is not None and max_salary > criteria.salary_max:
                    continue

            jobs.append(job_entry)

        return jobs[: criteria.max_results]


class SpreadsheetIntegrationAgent:
    """Writes the job results to Excel and optionally Google Sheets."""

    def __init__(self, export_path: Optional[str] = None):
        self.export_path = export_path or os.getenv("EXCEL_EXPORT_PATH", "jobs_output.xlsx")
        self.google_sheet_id = os.getenv("GOOGLE_SHEET_ID")
        self.google_service_account = os.getenv("GOOGLE_SERVICE_ACCOUNT_JSON")
        self.google_service_account_path = os.getenv("GOOGLE_SERVICE_ACCOUNT_PATH")

    def _get_google_service_account_info(self) -> Optional[Dict[str, Any]]:
        raw_json = self.google_service_account
        if not raw_json and self.google_service_account_path:
            if os.path.exists(self.google_service_account_path):
                with open(self.google_service_account_path, "r", encoding="utf-8") as f:
                    raw_json = f.read()
            else:
                raise FileNotFoundError(
                    f"Google service account JSON file not found: {self.google_service_account_path}"
                )

        if not raw_json:
            return None

        cleaned = raw_json.strip().strip("'\"")
        return json.loads(cleaned)

    def _standardize_record(self, record: Dict[str, Any]) -> Dict[str, Any]:
        return {
            "job_name": record.get("job_name", ""),
            "job_company": record.get("job_company", ""),
            "job_description": record.get("job_description", ""),
            "experience_required": record.get("experience_required", ""),
            "minimum_salary": record.get("minimum_salary", ""),
            "maximum_salary": record.get("maximum_salary", ""),
            "job_application_link": record.get("job_application_link", ""),
            "posted_date": record.get("posted_date", ""),
            "job_application_due_date": record.get("job_application_due_date", ""),
        }

    def save_to_excel(self, jobs: List[Dict[str, Any]]) -> str:
        df = pd.DataFrame([self._standardize_record(job) for job in jobs])

        os.makedirs(os.path.dirname(self.export_path) or ".", exist_ok=True)
        df.to_excel(self.export_path, index=False)
        return self.export_path

    def save_to_google_sheet(self, jobs: List[Dict[str, Any]], worksheet_name: str = "Jobs") -> Optional[str]:
        if not self.google_sheet_id:
            return None

        try:
            import gspread
            from google.oauth2 import service_account
        except ImportError as exc:
            raise ImportError("Google Sheets dependencies are missing. Install the project requirements first.") from exc

        info = self._get_google_service_account_info()
        if not info:
            raise ValueError(
                "Google Sheets is enabled, but no service account credentials were found. "
                "Set GOOGLE_SERVICE_ACCOUNT_JSON or GOOGLE_SERVICE_ACCOUNT_PATH in your .env file."
            )

        credentials = service_account.Credentials.from_service_account_info(
            info,
            scopes=["https://spreadsheets.google.com/feeds", "https://www.googleapis.com/auth/drive"],
        )

        client = gspread.authorize(credentials)
        sheet = client.open_by_key(self.google_sheet_id)

        try:
            worksheet = sheet.worksheet(worksheet_name)
        except gspread.exceptions.WorksheetNotFound:
            worksheet = sheet.add_worksheet(title=worksheet_name, rows="1000", cols="20")

        records = [self._standardize_record(job) for job in jobs]
        df = pd.DataFrame(records)
        headers = list(df.columns)
        values = df.values.tolist()

        worksheet.clear()
        worksheet.append_row(headers)
        if values:
            worksheet.append_rows(values)

        return self.google_sheet_id

    def save_jobs(self, jobs: List[Dict[str, Any]], push_to_google: bool = True) -> Dict[str, str]:
        excel_path = self.save_to_excel(jobs)
        google_result = self.save_to_google_sheet(jobs) if push_to_google else None
        return {
            "excel_path": excel_path,
            "google_sheet_id": google_result or "",
        }


def run_job_search(user_prompt: str) -> Dict[str, Any]:
    intake_agent = PromptIntakeAgent()
    criteria = intake_agent.parse_prompt(user_prompt)

    searcher = AdzunaJobSearcher()
    jobs = searcher.search(criteria)

    sheet_agent = SpreadsheetIntegrationAgent()
    output = sheet_agent.save_jobs(jobs)

    print(f"Parsed search criteria: {criteria.model_dump()}")
    print(f"Found {len(jobs)} jobs.")
    print(f"Saved Excel file: {output['excel_path']}")
    if output["google_sheet_id"]:
        print(f"Saved Google Sheet: {output['google_sheet_id']}")

    return {"criteria": criteria.model_dump(), "jobs": jobs, "output": output}


if __name__ == "__main__":
    sample_prompt = "I am looking for entry level finance roles in Dallas"
    run_job_search(sample_prompt)
