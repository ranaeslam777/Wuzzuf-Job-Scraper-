import requests
from bs4 import BeautifulSoup
import time
import re
import pandas as pd

search_query = input("Enter the job title you want to search for: ")
formatted_query = search_query.strip().replace(" ", "+")


all_jobs_data = []
total_jobs_found = 0

page_num = 0
while True:
    print(f"Scraping Page {page_num + 1}...")

    url = f"https://wuzzuf.net/search/jobs/?q={formatted_query}&start={page_num}"

    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
    }

    response = requests.get(url, headers=headers)
    if response.status_code != 200:
        print(f"Failed to load Page {page_num + 1} or reached the end.")
        break

    soup = BeautifulSoup(response.text, 'html.parser')

    job_cards = soup.find_all('div', class_='css-ghe2tq')

    if not job_cards:
        print("Reached the last page. Stopping scraper.")
        break

    for card in job_cards:
        total_jobs_found += 1

        title_tag = card.select_one('h2 a')
        job_title = title_tag.text.strip() if title_tag else "N/A"

        info_div = card.find('div', class_='css-d7j1kk') or card.find('div')
        if info_div:
            raw_text = info_div.text.strip()
            clean_text = raw_text.replace(job_title, "").strip()

            company_part = clean_text.split('-')[0].strip()
            company_name = re.sub(r'[\s–\-]+$', '', company_part).strip()
            if not company_name or company_name.isspace():
                company_name = "Confidential"

            job_type_match = re.search(
                r'(Full Time|Part Time|Remote|Hybrid|Internship)', clean_text, re.IGNORECASE)
            job_type = job_type_match.group(0) if job_type_match else "N/A"

            date_match = re.search(
                r'(\d+\s+(days|day|months|month|weeks|week)\s+ago)', clean_text, re.IGNORECASE)
            posted_date = date_match.group(0) if date_match else "N/A"

            exp_match = re.search(
                r'(\d+[\s\-+]*\d*\s*Yrs?\s*of\s*Exp|\d+\+\s*Yrs?)', clean_text, re.IGNORECASE)
            experience_required = exp_match.group(0) if exp_match else "N/A"

            skills_part = clean_text.split(
                '·')[-1].strip() if '·' in clean_text else "N/A"
            skills = skills_part if len(
                skills_part) > 5 and job_title not in skills_part else "N/A"

        else:
            company_name = "N/A"
            job_type = "N/A"
            posted_date = "N/A"
            experience_required = "N/A"
            skills = "N/A"

        print(
            f"Job {total_jobs_found}: {job_title} | {company_name} | {job_type} | {posted_date}")

        all_jobs_data.append({
            "Job Title": job_title,
            "Company Name": company_name,
            "Job Type": job_type,
            "Date Posted": posted_date,
            "Experience Required": experience_required,
            "Skills Required": skills
        })

    print(f"Page {page_num + 1} fully processed and structured!")

    page_num += 1

    time.sleep(1.5)

if all_jobs_data:
    print("Converting data to Excel format...")
    df = pd.DataFrame(all_jobs_data)

    excel_filename = f"Wuzzuf_{search_query.replace(' ', '_')}_Jobs.xlsx"

    df.to_excel(excel_filename, index=False)

    print("-"*50)
    print(f"SUCCESS! File saved as: {excel_filename}")
    print(f"Total Jobs Exported: {total_jobs_found}")
else:
    print("No data extracted to save.")
