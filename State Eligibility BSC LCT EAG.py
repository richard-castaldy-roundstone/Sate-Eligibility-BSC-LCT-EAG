from selenium import webdriver
from selenium.webdriver.firefox.service import Service
from selenium.webdriver.firefox.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.common.by import By
from selenium.webdriver.common.action_chains import ActionChains
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support.ui import Select
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.firefox import GeckoDriverManager
from bs4 import BeautifulSoup
import pandas as pd
import numpy as np
import time as time_module
from datetime import datetime, timedelta, time, date
from openpyxl import load_workbook
from dotenv import load_dotenv
import os
import yagmail
load_dotenv()
APP_USERNAME = os.getenv("APP_USERNAME")
APP_PASSWORD = os.getenv("APP_PASSWORD")
APP_PASSWORD2 = os.getenv("APP_PASSWORD2")
EMAIL_ADDRESS = os.getenv("EMAIL_USERNAME")
EMAIL_PASSWORD = os.getenv("EMAIL_APP_PASSWORD")
RECIPIENT_EMAIL = os.getenv("EMAIL_USERNAME")
def force_click_checkbox(driver, value):
    try:
        checkbox = WebDriverWait(driver, 10).until(
            EC.presence_of_element_located((By.CSS_SELECTOR, f"input.MultiSampleIdCheckbox[value='{value}']"))
        )
        label = checkbox.find_element(By.XPATH, "./ancestor::label")
        driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", label)
        driver.execute_script("arguments[0].click();", label)
    except Exception as e:
        print(f"Failed to click checkbox for '{value}': {e}")
def click_all_states_checkbox(driver, all_value):
    try:
        checkbox = WebDriverWait(driver, 10).until(
            EC.presence_of_element_located((By.CSS_SELECTOR, f"input.MultiSampleIdCheckbox[value='{all_value}']"))
        )
        label = checkbox.find_element(By.XPATH, "./ancestor::label")
        driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", label)
        driver.execute_script("arguments[0].click();", label)
    except Exception as e:
        print(f"Failed to click checkbox for '{all_value}': {e}")
def send_failure_email(script_name, error_message):
    """Sends an email with failure details using yagmail."""
    if not all([EMAIL_ADDRESS, EMAIL_PASSWORD, RECIPIENT_EMAIL]):
        print("Email configuration missing. Cannot send failure email.")
        return
    subject = f"Automated Report Script Failed: {script_name}"
    body = f"""
    The scheduled Python script failed after multiple retries.
    **Script:** {script_name}
    **Time of Failure:** {time_module.ctime()}
    **Error Details:**
    {error_message}
    Please check the script and logs, and run it manually if necessary.
    """
    try:
        yag = yagmail.SMTP(EMAIL_ADDRESS, EMAIL_PASSWORD)
        yag.send(to=RECIPIENT_EMAIL, subject=subject, contents=body)
        print(f"Failure email sent to {RECIPIENT_EMAIL}")
    except Exception as e:
        print(f"FATAL: Failed to send email: {e}")
def report(url, login_url, username, password, report_id, login_type='LoginTypeCorporate', columns=5, state_list=None, all_list=None):
    firefox_options = Options()
    firefox_options.add_argument("--headless")
    firefox_options.add_argument("--no-sandbox")
    firefox_options.add_argument("--disable-dev-shm-usage")
    service = Service(GeckoDriverManager().install())
    driver = None
    try:
        driver = webdriver.Firefox(service=service, options=firefox_options)
        driver.get(login_url)
        wait = WebDriverWait(driver, 60)
        username_input = wait.until(EC.presence_of_element_located((By.NAME, 'ctl00$maincontent$Username')))
        password_input = driver.find_element(By.NAME, 'ctl00$maincontent$Password')
        username_input.send_keys(username)
        password_input.send_keys(password)
        login_button = driver.find_element(By.NAME, 'ctl00$maincontent$LoginButton')
        login_button.click()
        login_type_url = f'{url}/LoginSetType.aspx'
        driver.get(login_type_url)
        wait.until(EC.presence_of_element_located((By.NAME, 'ctl00$maincontent$LoginType'))).send_keys(login_type)
        driver.find_element(By.NAME, 'ctl00$maincontent$LoginButton').click()
        report_url = f'{url}/reports/LoansReport.aspx?reportid={report_id}'
        driver.get(report_url)
        wait.until(EC.presence_of_element_located((By.NAME, '__VIEWSTATE')))
        WebDriverWait(driver, 60).until(EC.element_to_be_clickable((By.NAME, 'ctl00$maincontent$CustomerCustomFieldsRepeater$ctl00$CustomerCustomFieldDropdown$checkboxMode'))).click()
        WebDriverWait(driver, 60).until(EC.element_to_be_clickable((By.XPATH, '//input[@class="MultiSampleIdCheckbox" and @value="N/A"]'))).click()
        WebDriverWait(driver, 60).until(EC.element_to_be_clickable((By.NAME, 'ctl00$maincontent$CustomerStates$checkboxMode'))).click()
        time_module.sleep(5)
        if state_list:
            for state in state_list:
                force_click_checkbox(driver, state)
        checkbox = WebDriverWait(driver, 60).until(
        EC.presence_of_element_located((By.NAME, 'ctl00$maincontent$ShowFullReport')))
        driver.execute_script("arguments[0].scrollIntoView(true);", checkbox)
        driver.execute_script("arguments[0].click();", checkbox)
        checkbox2 = WebDriverWait(driver, 60).until(
        EC.presence_of_element_located((By.NAME, 'ctl00$maincontent$Button')))
        driver.execute_script("arguments[0].scrollIntoView(true);", checkbox2)
        driver.execute_script("arguments[0].click();", checkbox2)
        time_module.sleep(10)
        WebDriverWait(driver, 60).until(
            EC.presence_of_element_located((By.XPATH, '//input[@type="checkbox" and @onclick="allUpdateCustomerCustomFieldCheckboxesClicked(this)"]'))
        ).click()
        driver.find_element(By.NAME, 'ctl00$maincontent$CustomerCustomFieldId').send_keys('State Eligibility')
        driver.find_element(By.NAME, 'ctl00$maincontent$UpdateCustomerCustomFieldsRepeater$ctl01$CustomerCustomFieldDropdown').send_keys('N/A')
        WebDriverWait(driver, 60).until(EC.element_to_be_clickable((By.NAME, 'ctl00$maincontent$ctl1014'))).click()
        ok_button = WebDriverWait(driver, 30).until(
            EC.element_to_be_clickable((By.XPATH, '//div[@id="modalWindow"]//a[@class="AButton close modal-link" and @data-value="ok"]'))
        )
        ok_button.click()
        time_module.sleep(5)
        WebDriverWait(driver, 60).until(EC.element_to_be_clickable((By.NAME, 'ctl00$maincontent$CustomerCustomFieldsRepeater$ctl00$CustomerCustomFieldDropdown$checkboxMode'))).click()
        driver.find_element(By.NAME, 'ctl00$maincontent$CustomerCustomFieldsRepeater$ctl00$CustomerCustomFieldDropdown$SingleValue').send_keys('N/A')
        if all_list:
            for state in all_list:
                force_click_checkbox(driver, state)
        time_module.sleep(10)
        driver.find_element(By.NAME, 'ctl00$maincontent$Button').click()
        time_module.sleep(10)
        WebDriverWait(driver, 60).until(
            EC.presence_of_element_located((By.XPATH, '//input[@type="checkbox" and @onclick="allUpdateCustomerCustomFieldCheckboxesClicked(this)"]'))
        ).click()
        driver.find_element(By.NAME, 'ctl00$maincontent$CustomerCustomFieldId').send_keys('State Eligibility')
        driver.find_element(By.NAME, 'ctl00$maincontent$UpdateCustomerCustomFieldsRepeater$ctl01$CustomerCustomFieldDropdown').send_keys('Customer State Not Allowed / Bad Recovery State')
        WebDriverWait(driver, 60).until(EC.element_to_be_clickable((By.NAME, 'ctl00$maincontent$ctl1014'))).click()
        ok_button = WebDriverWait(driver, 30).until(
            EC.element_to_be_clickable((By.XPATH, '//div[@id="modalWindow"]//a[@class="AButton close modal-link" and @data-value="ok"]'))
        )
        ok_button.click()
        time_module.sleep(5)
        driver.find_element(By.NAME, 'ctl00$maincontent$CustomerCustomFieldsRepeater$ctl00$CustomerCustomFieldDropdown$SingleValue').send_keys('Customer State Not Allowed')
        driver.find_element(By.NAME, 'ctl00$maincontent$Button').click()
        time_module.sleep(10)
        WebDriverWait(driver, 60).until(
            EC.presence_of_element_located((By.XPATH, '//input[@type="checkbox" and @onclick="allUpdateCustomerCustomFieldCheckboxesClicked(this)"]'))
        ).click()
        driver.find_element(By.NAME, 'ctl00$maincontent$CustomerCustomFieldId').send_keys('State Eligibility')
        driver.find_element(By.NAME, 'ctl00$maincontent$UpdateCustomerCustomFieldsRepeater$ctl01$CustomerCustomFieldDropdown').send_keys('Customer State Not Allowed / Bad Recovery State')
        WebDriverWait(driver, 60).until(EC.element_to_be_clickable((By.NAME, 'ctl00$maincontent$ctl1014'))).click()
        ok_button = WebDriverWait(driver, 30).until(
            EC.element_to_be_clickable((By.XPATH, '//div[@id="modalWindow"]//a[@class="AButton close modal-link" and @data-value="ok"]'))
        )
        ok_button.click()
        time_module.sleep(5)
        return True
    except Exception as e:
        print(f"Report execution failed: {e}")
        return str(e)
    finally:
        if driver:
            driver.quit()
MAX_RETRIES = 3
bsc_states = ['AK', 'AR', 'CT', 'DC', 'IL', 'MA', 'MD', 'ME', 'MN', 'NC', 'NH', 'NJ', 'NM', 'NY', 'PA', 'SC', 'VA', 'VT', 'WV']
all_states = ['AK', 'AL', 'AR', 'AS', 'AZ', 'CA', 'CO', 'CT', 'DC', 'DE', 'FL', 'FM', 'GA', 'GU', 'HI', 'IA', 'ID', 'IL', 'IN', 'KS', 'KY',
              'LA', 'MA', 'MD', 'ME', 'MH', 'MI', 'MN', 'MO', 'MP', 'MS', 'MT', 'NC', 'ND', 'NE', 'NH', 'NJ', 'NM', 'NV', 'NY', 'OH', 'OK', 'OR', 'PA',
              'PR', 'PW', 'RI', 'SC', 'SD', 'TN', 'TX', 'UT', 'VA', 'VI', 'VT', 'WA', 'WI', 'WV', 'WY']
# Report IDs and URLs
bsc_report_id = 55
lct_report_id = 53
eag_report_id = 48
bsc_url = 'https://www.bisoncash.net/plm.net'
bsc_login_url = 'https://www.bisoncash.net/plm.net/LoginPage.aspx'
lct_url = 'https://www.lucentcash.net/plm.net'
lct_login_url = 'https://www.lucentcash.net/plm.net/LoginSetType.aspx'
eag_url = 'https://apply.eagleadvance.com/plm.net/'
eag_login_url = 'https://apply.eagleadvance.com/plm.net/LoginSetType.aspx'
reports_to_run = [
    {
        "name": "BSC",
        "url": bsc_url,
        "login_url": bsc_login_url,
        "username": APP_USERNAME,
        "password": APP_PASSWORD,
        "report_id": bsc_report_id,
        "state_list": bsc_states,
        "all_list": all_states,
    },
    {
        "name": "LCT",
        "url": lct_url,
        "login_url": lct_login_url,
        "username": APP_USERNAME,
        "password": APP_PASSWORD,
        "report_id": lct_report_id,
        "state_list": bsc_states,
        "all_list": all_states,
    },
    {
        "name": "EAG",
        "url": eag_url,
        "login_url": eag_login_url,
        "username": APP_USERNAME,
        "password": APP_PASSWORD,
        "report_id": eag_report_id,
        "state_list": bsc_states,
        "all_list": all_states,
    },
]
for report_config in reports_to_run:
    report_name = report_config["name"]
    print(f"--- Starting {report_name} report execution ---")
    final_result = None
    for attempt in range(MAX_RETRIES):
        print(f"Attempt {attempt + 1} of {MAX_RETRIES} for {report_name}...")
        result = report(
            report_config["url"],
            report_config["login_url"],
            report_config["username"],
            report_config["password"],
            report_config["report_id"],
            state_list=report_config["state_list"],
            all_list=report_config["all_list"]
        )
        if result is True:
            final_result = True
            print(f"{report_name} complete on attempt {attempt + 1}")
            break
        else:
            final_result = result
            print(f"{report_name} failed on attempt {attempt + 1}. Retrying in 5 seconds...")
            time_module.sleep(5)
    if final_result is not True:
        print(f"{report_name} failed after {MAX_RETRIES} attempts.")
        send_failure_email(f"Report: {report_name}", final_result)
    else:
        print(f"{report_name} successfully finished.")