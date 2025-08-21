from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from webdriver_manager.chrome import ChromeDriverManager

# Set up Chrome options
chrome_options = Options()
# chrome_options.add_argument("--headless")  # Run in headless mode (no GUI)
chrome_options.add_argument("--no-sandbox")
chrome_options.add_argument("--disable-dev-shm-usage")

# Initialize the Chrome WebDriver
driver = webdriver.Chrome(
    service=Service(ChromeDriverManager().install()),
    options=chrome_options
)

print("WebDriver created successfully")

#  go to https://www.tcmb.gov.tr/wps/wcm/connect/tr/tcmb+tr/main+menu/istatistikler/doviz+kurlari/gosterge+niteligindeki+merkez+bankasi+kurlarii
driver.get("https://www.tcmb.gov.tr/wps/wcm/connect/tr/tcmb+tr/main+menu/istatistikler/doviz+kurlari/gosterge+niteligindeki+merkez+bankasi+kurlarii")
# find button with value Gönder
button = driver.find_element("xpath", "/html/body/main/div/div[2]/div[1]/div[2]/div[1]/div/div/input")

print(button)
button.click()  
CURRENCY = "EUR/TRY"
from bs4 import BeautifulSoup

# Parse the page source with BeautifulSoup
soup = BeautifulSoup(driver.page_source, "html.parser")

# find all the tables
tables = soup.find_all("table")

for table in tables:
    rows = table.find_all("tr")
    for row in rows:
        cols = row.find_all("td")
        data = [col.text.strip() for col in cols]
        if data:
            if data[0] == CURRENCY:
                curr = data[4]

curr = float(curr)

import datetime

# get today's date
today = datetime.date.today()
# make it yesterday
today = today - datetime.timedelta(days=1)
print(f"Today's date: {today}")

# change date format to DD/MM/YYYY
today = today.strftime("%d/%m/%Y")

print(today)

import pandas as pd
from openpyxl import load_workbook
import os

# interact with excel find the today's date in B column
# Assuming the Excel file is in the current directory
# Change the filename as needed
excel_file = "your_excel_file.xlsx"

if os.path.exists(excel_file):
    # Load the workbook
    wb = load_workbook(excel_file)
    # Get the active sheet
    sheet = wb.active
    
    # Find today's date in column B
    row_found = None
    for row in range(1, sheet.max_row + 1):
        cell_value = sheet.cell(row=row, column=2).value
        # Convert cell value to string format if it's a date
        if isinstance(cell_value, datetime.datetime):
            cell_value = cell_value.strftime("%d/%m/%Y")
        
        if cell_value == today:
            row_found = row
            print(f"Found today's date ({today}) in row {row}")
            #  in the same row next column write curr
            sheet.cell(row=row, column=3).value = curr
            break
    
    if row_found is None:
        print(f"Today's date ({today}) was not found in column B")
else:
    print(f"Excel file '{excel_file}' not found")