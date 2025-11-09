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

# Set up ChromeDriver path
service = Service("/Users/lilybarrett-power/Desktop/BSS/chromedriver-mac-arm64/chromedriver")
driver = webdriver.Chrome(service=service)

# Step 1: Go to the product search page (this forces a login)
driver.get("https://www.mybidfood.co.nz/search?q=test")

try:
    # Step 2: Wait for login inputs (check correct field ID: "UserName" not "Username")
    username_input = WebDriverWait(driver, 20).until(
        EC.presence_of_element_located((By.ID, "UserName"))
    )
    password_input = driver.find_element(By.ID, "Password")

    # Step 3: Enter your login details
    username_input.send_keys("BID366197")
    password_input.send_keys("Clandeb-corban1")
    password_input.send_keys(Keys.RETURN)

    print("Login submitted... waiting for redirect")

    # Tick the over 18 box 
    try:
        age_button = WebDriverWait(driver, 5).until(
            EC.element_to_be_clickable((By.XPATH, "//button[contains(text(), 'Yes') or contains(text(), 'I am over')]"))
        )
        age_button.click()
        print("Age verification clicked.")
    except:
        print("No age popup found (continuing).")



    # Wait for the post-login page to load (e.g., wait for logout link or search bar)
    WebDriverWait(driver, 10).until(
        EC.presence_of_element_located((By.ID, "search-text-input"))
    )
    print("Login successful! You're on the search page.")


except Exception as e:
    print("Login or redirect failed:", e)

# === SCRAPER FUNCTION ===

def scrape_price_for_code(driver, item_code):
    search_url = f"https://www.mybidfood.co.nz/#/products/search/?searchTerm={item_code}&category=All&page=1&useUrlParams=true"
    driver.get("https://www.mybidfood.co.nz")  # reset
    driver.get(search_url)

    try:
        # Wait until the item code appears in page source
        WebDriverWait(driver, 10).until(lambda d: item_code in d.page_source)

        # Extract price
        price_element = WebDriverWait(driver, 15).until(
            EC.presence_of_element_located((By.CLASS_NAME, "price"))
        )
        price_text = price_element.text.strip()

        # Extract product name
        name_element = driver.find_element(By.CSS_SELECTOR, 'a[data-cy="product-link"]')
        name_text = name_element.text.strip()

        # Extract brand
        brand_element = driver.find_element(By.CLASS_NAME, "productBrand")
        brand_text = brand_element.text.strip()

        print(f"Found price for {item_code}: {price_text} | Name: {name_text} | Brand: {brand_text}")
        return price_text, name_text, brand_text


    except Exception as e:
        print(f"Price or name not found for {item_code} ({e})")
        return "N/A", "N/A", "N/A"



# === Load Spreadsheet ===
df = pd.read_excel("COGS_scraping.xlsx", sheet_name="Food", header=4)

print("Columns loaded:")
print(df.columns.tolist())

print(df.head())

# Clean and format the Code column
def clean_code(val):
    try:
        return str(int(float(val)))  # handles "88999.0" and "88999"
    except:
        return None


#df["Item"] = None  # Add this above the loop if it's not already in the file

for i, row in df.iterrows():
    code = row["Code"]
    if pd.notna(code):
        try:
            item_code = str(int(float(code)))
            price_str, name_str, brand_str = scrape_price_for_code(driver, item_code)
            price = float(price_str.replace("$", "")) if price_str.startswith("$") else None

            df.at[i, "Cost pre GST"] = price
            df.at[i, "Item"] = name_str
            #df.at[i, "Brand"] = brand_str
        except:
            continue

# Load the workbook and select the sheet
wb = openpyxl.load_workbook("COGS_scraping.xlsx")
ws = wb["Food"]  # or use wb["YourSheetName"] if needed

# Update 'Cost pre GST' and 'Item' columns in-place
for i, row in df.iterrows():
    excel_row = i + 6  # Adjust to your actual row start

    price = row["Cost pre GST"]
    name = row["Item"]
    # brand = row["Brand"]

    price_cell = ws[f"F{excel_row}"]  # Column G: Cost pre GST
    name_cell = ws[f"B{excel_row}"]   # Column B: Item
    # brand_cell = ws[f"D{excel_row}"]  # Column D: Brand

    if isinstance(price_cell, MergedCell) or isinstance(name_cell, MergedCell):
        print(f"Skipping row {excel_row} (merged cell)")
        continue

    price_cell.value = price
    name_cell.value = name
    # brand_cell.value = brand

wb.save("COGS_scraping.xlsx")
print("Updated only the 'Cost pre GST' column in-place.")

driver.quit()

