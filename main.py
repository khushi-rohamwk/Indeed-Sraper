import time
import random
import os
import re
import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException


class IndeedScraper:
    def __init__(self, company_url, company_name, pages=5):
        self.company_url = company_url
        self.company_name = company_name
        self.pages = pages
        self.output_file = "indeed_company_jobs.xlsx"
        self.driver = self.setup_driver()
        self.wait = WebDriverWait(self.driver, 20)

    def setup_driver(self):
        options = Options()
        # options.add_argument("--headless=new")  # Uncomment when debugging is done
        options.add_argument("--disable-blink-features=AutomationControlled")
        options.add_argument("--window-size=1920,1080")
        options.add_argument("--no-sandbox")
        options.add_argument("--disable-dev-shm-usage")
        return webdriver.Chrome(service=Service(), options=options)

    def scrape(self):
        all_jobs = []
        for page in range(self.pages):
            paged_url = f"{self.company_url}?start={page * 10}"
            print(f"\n Opening page {page + 1}: {paged_url}")
            self.driver.get(paged_url)
            time.sleep(random.uniform(3, 5))
            job_links = self.get_job_links()

            for idx, job_url in enumerate(job_links, start=1):
                print(f"\n Scraping job {idx}/{len(job_links)}: {job_url}")
                job_data = self.scrape_job(job_url)
                if job_data:
                    all_jobs.append(job_data)

        self.save_to_excel(all_jobs)

    def get_job_links(self):
        try:
            job_cards = self.wait.until(
                EC.visibility_of_all_elements_located((By.XPATH, "//a[contains(@id, 'job_')]"))
            )
            print(f"✅ Found {len(job_cards)} job cards")
            return [card.get_attribute("href") for card in job_cards if card.get_attribute("href")]
        except TimeoutException:
            print("⚠️ Timeout while waiting for job cards")
            return []

    def scrape_job(self, job_url):
        self.driver.get(job_url)
        time.sleep(random.uniform(2, 4))
        self.handle_tabs()

        try:
            self.wait.until(
                EC.visibility_of_element_located(
                    (By.XPATH, "//h1[@data-testid='jobsearch-JobInfoHeader-title']/span")
                )
            )
        except TimeoutException:
            print("⚠️ Timeout waiting for job details to load, skipping this job.")
            self.close_extra_tab()
            return None

        #  Salary
                
        raw_salary = self.extract_text("//div[@id='salaryInfoAndJobType']/span")
        min_salary, max_salary = "", ""
        if raw_salary:
            clean_salary = raw_salary.replace("a month", "").strip()
            numbers = re.findall(r"[\d,]+", clean_salary)
            if len(numbers) == 2:
                min_salary, max_salary = [n.replace(",", "") for n in numbers]
            elif len(numbers) == 1:
                val = numbers[0].replace(",", "")
                min_salary = max_salary = val


        #  Employment Type  
        raw_emp_type = self.extract_text("//p[contains(text(),'Job Type')]")
        et1 = ""
        if raw_emp_type:
            emp_type = raw_emp_type.replace("Job Type:", "").strip().lower()
            if "full" in emp_type:
                et1 = "Full Time"
            

        job_data = {
            "Job Role": self.extract_text("//h1[@data-testid='jobsearch-JobInfoHeader-title']/span"),
            "Company": self.company_name,
            "Location": self.extract_text("//div[@data-testid='inlineHeader-companyLocation']/div"),
            "Min Salary": min_salary,
            "Max Salary": max_salary,
            "Employment Type ": et1,
            "Key Skills": self.extract_list("//p[b/text()='Preferred Skills']/following-sibling::ul"),
            "Job Description (Raw HTML)": self.extract_html("//div[@id='jobDescriptionText']"),
            "Job URL": job_url,
        }

        self.close_extra_tab()
        return job_data

    def handle_tabs(self):
        if len(self.driver.window_handles) > 1:
            self.driver.switch_to.window(self.driver.window_handles[1])
            print("✅ Switched to job detail tab")

    def close_extra_tab(self):
        if len(self.driver.window_handles) > 1:
            self.driver.close()
            self.driver.switch_to.window(self.driver.window_handles[0])
            print("✅ Closed job detail tab and switched back")

    def extract_text(self, xpath):
        try:
            return self.driver.find_element(By.XPATH, xpath).text.strip()
        except:
            return ""

    def extract_html(self, xpath):
        try:
            return self.driver.find_element(By.XPATH, xpath).get_attribute("innerHTML").strip()
        except:
            return ""

    def extract_list(self, xpath):
        try:
            element = self.driver.find_element(By.XPATH, xpath)
            return element.text.strip()
        except:
            return ""

    def save_to_excel(self, jobs):
        if not jobs:
            print("⚠️ No jobs scraped.")
            return
        df = pd.DataFrame(jobs)
        mode = "a" if os.path.exists(self.output_file) else "w"
        with pd.ExcelWriter(self.output_file, engine="openpyxl", mode=mode) as writer:
            df.to_excel(writer, sheet_name=self.company_name[:30], index=False)
        print(f"\n✅ Saved {len(jobs)} jobs for {self.company_name} to {self.output_file}")

    def close(self):
        self.driver.quit()
        print("\n✅ Browser closed.")


def main():
    company_url = input("Enter company jobs URL (e.g., https://in.indeed.com/cmp/Accenture/jobs): ").strip()
    company_name = input("Enter company name (e.g., Accenture): ").strip()
    scraper = IndeedScraper(company_url, company_name)
    try:
        scraper.scrape()
    finally:
        scraper.close()


if __name__ == "__main__":
    main()
