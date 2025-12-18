import time
import openpyxl

from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from webdriver_manager.chrome import ChromeDriverManager


# -----------------------------
# USER INPUTS
# -----------------------------
job_role = input("Enter job role (e.g Frontend Developer): ")
location = input("Enter location (e.g Chennai): ")
max_jobs = int(input("How many jobs to collect?: "))


# -----------------------------
# EXCEL SETUP
# -----------------------------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Applied Jobs"
ws.append(["Company", "Job Title", "Location", "Job Link"])


# -----------------------------
# SELENIUM SETUP (CORRECT)
# -----------------------------
options = Options()
options.add_argument("--start-maximized")
options.add_argument(
    "user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0 Safari/537.36"
)

service = Service(ChromeDriverManager().install())
driver = webdriver.Chrome(service=service, options=options)


# -----------------------------
# OPEN INDEED
# -----------------------------
search_url = (
    f"https://www.indeed.com/jobs?q={job_role.replace(' ', '+')}"
    f"&l={location.replace(' ', '+')}"
)

driver.get(search_url)
time.sleep(5)

print("🔐 If login/CAPTCHA appears, complete it manually.")
input("Press ENTER after login/search page is visible...")


# -----------------------------
# JOB COLLECTION
# -----------------------------
collected = 0
page = 1

while collected < max_jobs:
    print(f"📄 Reading page {page}")

    jobs = driver.find_elements(By.CSS_SELECTOR, ".tapItem")

    for job in jobs:
        if collected >= max_jobs:
            break

        try:
            job.click()
            time.sleep(2)

            title = driver.find_element(By.CSS_SELECTOR, "h2.jobsearch-JobInfoHeader-title").text
            company = driver.find_element(By.CSS_SELECTOR, "[data-testid='inlineHeader-companyName']").text
            job_location = driver.find_element(By.CSS_SELECTOR, "[data-testid='inlineHeader-companyLocation']").text
            job_link = driver.current_url

            ws.append([company, title, job_location, job_link])
            wb.save("applied_jobs.xlsx")

            collected += 1
            print(f"✅ Saved ({collected}): {company} | {title}")

        except Exception as e:
            print("⚠️ Skipped one job:", e)
            continue

    # Next page
    try:
        next_btn = driver.find_element(By.CSS_SELECTOR, "[aria-label='Next Page']")
        next_btn.click()
        page += 1
        time.sleep(4)
    except:
        print("🚫 No more pages.")
        break


# -----------------------------
# CLEANUP
# -----------------------------
driver.quit()
wb.save("applied_jobs.xlsx")

print("\n🎉 DONE! Data saved to applied_jobs.xlsx")
