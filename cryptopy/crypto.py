from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.options import Options
from webdriver_manager.chrome import ChromeDriverManager
import pandas as pd
from datetime import datetime
import os

# ----------------------------
# BROWSER SETUP
# ----------------------------

options = Options()

# Headless OFF (CoinMarketCap block avoid)
# options.add_argument("--headless")

options.add_argument("--window-size=1920,1080")
options.add_argument("--disable-blink-features=AutomationControlled")
options.add_argument("--disable-gpu")
options.add_argument("--no-sandbox")

driver = webdriver.Chrome(
    service=Service(ChromeDriverManager().install()),
    options=options
)

data = []

try:
    driver.get("https://coinmarketcap.com/")

    wait = WebDriverWait(driver, 20)
    wait.until(
        EC.presence_of_element_located((By.CSS_SELECTOR, "tbody tr"))
    )

    rows = driver.find_elements(By.CSS_SELECTOR, "tbody tr")[:10]

    for row in rows:
        try:
            rank = row.find_element(By.XPATH, ".//td[2]").text
            name = row.find_element(By.XPATH, ".//td[3]//p[1]").text
            price = row.find_element(By.XPATH, ".//td[4]").text
            change_24h = row.find_element(By.XPATH, ".//td[5]").text
            market_cap = row.find_element(By.XPATH, ".//td[8]").text

            data.append([rank, name, price, change_24h, market_cap])

        except:
            continue

finally:
    driver.quit()

# ----------------------------
# DATAFRAME CREATE
# ----------------------------

df = pd.DataFrame(data, columns=[
    "Rank", "Coin Name", "Price",
    "24h Change", "Market Cap"
])

if df.empty:
    print("⚠ No data scraped. Website may have blocked automation.")
    exit()

# Clean numeric columns
df["Price"] = df["Price"].str.replace('[$,]', '', regex=True)
df["Price"] = pd.to_numeric(df["Price"], errors='coerce')

df["24h Change (%)"] = df["24h Change"].str.replace('%', '', regex=False)
df["24h Change (%)"] = pd.to_numeric(df["24h Change (%)"], errors='coerce')

# Sort by highest gainer
df = df.sort_values(by="24h Change (%)", ascending=False)

# Add timestamp
timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
df["Timestamp"] = timestamp

# ----------------------------
# SUMMARY
# ----------------------------

summary = {
    "Highest Price": df["Price"].max(),
    "Lowest Price": df["Price"].min(),
    "Top Gainer": df["Coin Name"].iloc[0] if not df.empty else "N/A",
    "Average Price": df["Price"].mean(),
    "Timestamp": timestamp
}

summary_df = pd.DataFrame(list(summary.items()), columns=["Metric", "Value"])

# ----------------------------
# SAVE FILES (Excel + CSV)
# ----------------------------

timestamp_for_file = datetime.now().strftime('%Y%m%d_%H%M%S')

excel_file_name = f"crypto_data_{timestamp_for_file}.xlsx"
csv_file_name = f"crypto_data_{timestamp_for_file}.csv"

# Save Excel (with summary sheet)
with pd.ExcelWriter(excel_file_name) as writer:
    df.to_excel(writer, sheet_name="Top 10 Coins", index=False)
    summary_df.to_excel(writer, sheet_name="Summary", index=False)

# Save CSV (main data only)
df.to_csv(csv_file_name, index=False)

print("✅ Advanced Excel Report Created")
print("✅ CSV File Created")

# Auto open Excel file (Windows)
os.startfile(excel_file_name)