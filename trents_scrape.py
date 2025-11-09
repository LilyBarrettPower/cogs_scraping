# CODE FOR LOGGING INTO BIDFOOD:

from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
import pandas as pd
import openpyxl
from openpyxl.cell.cell import MergedCell
import time
import re

# Set up ChromeDriver path
service = Service("/Users/lilybarrett-power/Desktop/BSS/chromedriver-mac-arm64/chromedriver")
driver = webdriver.Chrome(service=service)

# Step 1: Go to the product search page (this forces a login)
driver.get("https://online.trents.co.nz/Trents/TCC_SiteLogin")

try:
    # Step 2: Wait for login inputs (check correct field ID: "UserName" not "Username")
    username_input = WebDriverWait(driver, 20).until(
        EC.presence_of_element_located((By.ID, "tcc_sitelogin:loginForm:username"))
    )
    password_input = driver.find_element(By.ID, "tcc_sitelogin:loginForm:password")

    # Step 3: Enter your login details
    username_input.send_keys("info@hororatacafe.com")
    password_input.send_keys("Clandeb-corban1")
    password_input.send_keys(Keys.RETURN)

    print("Login submitted... waiting for redirect")

    WebDriverWait(driver, 15).until(
    EC.presence_of_element_located((By.ID, "uxSearchCode"))  # This is the search box by code
    )
    print("Login successful! Ready to search for products.")

except Exception as e:
    print("Login or redirect failed:", e)


def search_trents_for_code(driver, item_code):
    try:
        # Perform search
        search_input = WebDriverWait(driver, 10).until(
            EC.presence_of_element_located((By.ID, "searchText"))
        )
        search_input.clear()
        search_input.send_keys(item_code)
        search_input.send_keys(Keys.ENTER)
        print(f"Searching for: {item_code}")

        # Wait for updated results with a price containing $
        WebDriverWait(driver, 10).until(
            lambda d: "$" in d.find_element(By.CLASS_NAME, "product-list-price").text
        )

        # RE-FIND ELEMENTS after page update (this is critical!)
        price_container = driver.find_element(By.CLASS_NAME, "product-list-price")
        price_text = price_container.text.strip()
        price_raw = next((line.strip().split()[0] for line in price_text.splitlines() if "$" in line), "N/A")
        print("Raw price block text:", repr(price_text))

        name_element = driver.find_element(By.CSS_SELECTOR, "a.productName")
        name = name_element.text.strip()

        print(f"Found product: {name} | Price: {price_raw}")
        return price_raw, name

    except Exception as e:
        print(f"Error during search for {item_code}: {e}")
        return "N/A", "N/A"


# === Load Excel File and Sheet ===
wb = openpyxl.load_workbook("COGS_scraping.xlsx")
ws = wb["Food"]

# Load DataFrame (starting from row 5 because of header=4)
df = pd.read_excel("COGS_scraping.xlsx", sheet_name="Food", header=4)

# Loop through each row in the dataframe
for i, row in df.iterrows():
    code = row.get("Trents Code")
    if pd.notna(code):
        try:
            code_str = str(int(float(code)))  # Clean up code
            price, name = search_trents_for_code(driver, code_str)

            excel_row = i + 6  # +6 accounts for header row and 1-based indexing

            # Target cells
            item_cell = ws[f"J{excel_row}"]   # "T Item" is column C
            price_cell = ws[f"N{excel_row}"]  # "T Cost pre GST" is column G

            # Avoid merged cells
            if isinstance(item_cell, MergedCell) or isinstance(price_cell, MergedCell):
                print(f"Skipping row {excel_row} (merged cell)")
                continue

            item_cell.value = name
            price_cell.value = price

        except Exception as e:
            print(f"Error on row {i}: {e}")
            continue

# Save changes directly to the original file
wb.save("COGS_scraping.xlsx")
print("Existing spreadsheet updated in-place.")
