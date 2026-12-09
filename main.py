from job_search_agents import run_job_search


if __name__ == "__main__":
    prompt = input("Describe the job search you want:\n> ")
    result = run_job_search(prompt)

    print("\nJobs saved successfully.")
    print(f"Excel output: {result['output']['excel_path']}")
    if result["output"]["google_sheet_id"]:
        print(f"Google Sheet ID: {result['output']['google_sheet_id']}")
    print("\nTop matching jobs:")
    for idx, job in enumerate(result["jobs"][:5], start=1):
        print(f"{idx}. {job['job_name']} @ {job['job_company']}")
        print(f"   Salary: {job['minimum_salary']} - {job['maximum_salary']}")
        print(f"   Link: {job['job_application_link']}")
