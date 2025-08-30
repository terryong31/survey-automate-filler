from selenium import webdriver
from selenium.webdriver.edge.options import Options
from selenium.webdriver.edge.service import Service
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.by import By
import pandas as pd
import time
import sys, os

# Kill all console garbage
sys.stderr = open(os.devnull, 'w')  # Hide Edge spam

# Load data once
df = pd.read_excel("survey_responses_simulated_indexed.xlsx", sheet_name="Sheet1")

def wait_click(driver, xpath, timeout=10):
    WebDriverWait(driver, timeout).until(
        EC.element_to_be_clickable((By.XPATH, xpath))
    ).click()

def click_next(driver):
    wait_click(driver, "//span[text()='Next']")

def click_submit(driver):
    wait_click(driver, "//span[text()='Submit']")

def consent_page(driver):
    print("Doing consent page.")
    click_next(driver)
    print("Consent page done.")

def first_page(driver, first):
    print("Doing page 1.")
    time.sleep(2)
    WebDriverWait(driver, 10).until(
        EC.presence_of_all_elements_located((By.XPATH, "//div[@role='checkbox']"))
    )
    conditions = [bool(i) for i in first]
    checkboxes = driver.find_elements(By.XPATH, "//div[@role='checkbox']")

    for i in range(len(checkboxes)):
        if conditions[i]:
            checkboxes[i].click()
            time.sleep(0.8)

    click_next(driver)
    print("Page 1 done.")

def second_to_sixth(driver, second, third, fourth, fifth, sixth):
    time.sleep(2)
    pages = [second, third, fourth, fifth, sixth]
    for turns in range(5):
        print(f'Doing page {turns + 2}.')
        WebDriverWait(driver, 10).until(
            EC.presence_of_all_elements_located((By.XPATH, "//div[@role='radio']"))
        )
        conditions = [int(i) for i in pages[turns]]
        radio_buttons = driver.find_elements(By.XPATH, "//div[@role='radio']")

        for i, value in enumerate(conditions):
            index = i * 5 + (value - 1)
            if index < len(radio_buttons):
                if radio_buttons[index].get_attribute("aria-checked") == "false":
                    driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", radio_buttons[index])
                    radio_buttons[index].click()
                    time.sleep(0.8)
        print(f'Page {turns + 2} done.')
        click_next(driver)

def last_page(driver, seventh):
    print("Doing final page.")
    time.sleep(2)
    WebDriverWait(driver, 10).until(
        EC.presence_of_all_elements_located((By.XPATH, '//div[@role="radiogroup"]'))
    )
    demographics = [int(i) for i in seventh]
    question_groups = driver.find_elements(By.XPATH, '//div[@role="radiogroup"]')
    
    for i, group in enumerate(question_groups):
        options = group.find_elements(By.XPATH, './/div[@role="radio"]')
        if demographics[i] < len(options):
            selected = options[demographics[i]]
            if selected.get_attribute("aria-checked") == "false":
                selected.click()
                time.sleep(0.8)

    click_submit(driver)
    print("Final page done.")
    time.sleep(3)

def main(i):
    # Extract form data
    first = df.iloc[i, [0,1,2,3,4,5,6,7]]
    second = df.iloc[i, [8,9,10,11]]
    third = df.iloc[i, [12,13,14,15]]
    fourth = df.iloc[i, [16,17,18,19]]
    fifth = df.iloc[i, [20,21,22,23]]
    sixth = df.iloc[i, [24,25,26,27]]
    seventh = df.iloc[i, [28,29,30,31,32]]

    # Headless Edge setup
    edge_options = Options()
    edge_options.use_chromium = True
    edge_options.add_argument("--disable-gpu")
    edge_options.add_argument("--log-level=3")
    edge_options.add_argument("--disable-logging")
    edge_options.add_argument("--disable-breakpad")
    edge_options.add_argument("--disable-crash-reporter")

    service = Service(
        executable_path="C:/Users/terry.ong/Downloads/edgedriver_win64/msedgedriver.exe",
        log_path="nul"
    )

    driver = webdriver.Edge(service=service, options=edge_options)

    try:
        print(f"Starting excel row {i+2}.")
        driver.get("https://docs.google.com/forms/d/e/1FAIpQLSdPPUQTsul0OINZ3pXoh5j5ffF6c9aVL7IwQSH-jMD11uAa2A/viewform?usp=header")

        consent_page(driver)
        first_page(driver, first)
        second_to_sixth(driver, second, third, fourth, fifth, sixth)
        last_page(driver, seventh)

        print(f"Completed row {i+2} in Excel.")
        return True

    except Exception as e:
        print(f"Error on excel row {i+2}: {str(e)}")
        return False

    finally:
        driver.quit()
        driver = None  # Prevent accidental reuse

# Loop through form rows
i = int(input("Enter your excel starting row: "))
while i - 2 < 110:
    success = main(i - 2)
    if success:
        i += 1
    else:
        print(f"Retrying row {i} in excel...\n")
        time.sleep(2)