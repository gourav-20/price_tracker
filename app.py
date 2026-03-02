
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager

import pandas as pd
from datetime import datetime
import os
import re
import time

# =====================================================
# ================== CONFIG SECTION ===================
# =====================================================

# 🔴 CHANGE THIS TO YOUR PRODUCT QUERY
SEARCH_QUERY = "iphone 17"

EXCEL_FILE = "price_tracking_history.xlsx"   # 🔵 Excel file name
LOG_FILE = "alerts.log"                      # 🔵 Log file name

PRICE_ALERT_THRESHOLD = 50000  # Alert if price drops below this
PRICE_DROP_PERCENTAGE = 5      # Alert if price drops by X%


# =====================================================
# ================= ALERT FUNCTION ====================
# =====================================================
def send_alert(alert_message, alert_type="price_alert"):
    """Save alert only to log file"""
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    full_message = f"[{timestamp}] [{alert_type.upper()}] {alert_message}"

    try:
        with open(LOG_FILE, "a", encoding="utf-8") as f:
            f.write(full_message + "\n")
        print(f"✅ Alert Logged: {full_message}")
    except Exception as e:
        print(f"❌ Error writing to log: {e}")

# =====================================================
# ================== DRIVER SETUP =====================
# =====================================================

options = webdriver.ChromeOptions()
options.add_argument("--start-maximized")
options.add_argument("--disable-blink-features=AutomationControlled")
options.add_experimental_option("excludeSwitches", ["enable-automation"])
options.add_experimental_option("useAutomationExtension", False)

try:
    driver_path = ChromeDriverManager().install()
    driver = webdriver.Chrome(
        service=Service(driver_path),
        options=options
    )
except Exception as e:
    print(f"⚠️ Could not download ChromeDriver ({e}), attempting to use system driver")
    try:
        driver = webdriver.Chrome(options=options)
    except Exception as e2:
        print(f"❌ Failed to start Chrome with system driver: {e2}")
        raise

driver.execute_script("Object.defineProperty(navigator, 'webdriver', {get: () => undefined})")


# =====================================================
# ================= HELPER FUNCTION ===================
# =====================================================

def title_match(title, query):
    """Match product title with search query - More flexible matching"""
    query_words = query.lower().split()
    title_lower = title.lower()

    # Filter out common words
    common_words = {"and", "the", "a", "in", "on", "for", "of", "with", "5g", "4g"}
    query_words = [w for w in query_words if w not in common_words]

    if not query_words:
        return True

    # Normalize variations
    title_normalized = title_lower
    title_normalized = title_normalized.replace(" gb", "gb").replace(" gb)", "gb)")

    # Count matches
    match_count = 0
    for word in query_words:
        # Check for exact word or as part of a larger word
        if word in title_normalized:
            match_count += 1
        # Also check for partial matches (e.g., "256" matches "256gb")
        elif any(word in w for w in title_normalized.split()):
            match_count += 1

    match_percentage = (match_count / len(query_words)) * 100

    # Accept if 40% or more keywords match (more lenient than before)
    return match_percentage >= 40


# minimum acceptable product price (used to filter out EMI/instalment values)
# raise this if you're only interested in full-device prices (phones, laptops, etc.)
# accessories below this threshold (e.g. cases, headphones) will be ignored.
MIN_PRODUCT_PRICE = 5000

def validate_price(price_value, text_context=None):
    """Validate if a price is reasonable and not an EMI figure.

    Optionally takes surrounding text so we can skip prices that are clearly
    installments (e.g. "₹399/mo", "₹1,299 per month", etc.).
    """
    try:
        p = int(price_value)
    except:
        return False

    if p < MIN_PRODUCT_PRICE or p > 1000000:
        return False

    if text_context:
        low = text_context.lower()
        # skip common EMI phrases
        if "mo" in low or "month" in low or "per" in low or "emi" in low:
            return False
    return True


# =====================================================
# ================= AMAZON SCRAPER ====================
# =====================================================

def scrape_amazon():
    """Scrape prices from Amazon based on SEARCH_QUERY"""
    prices = []

    print(f"\n🔍 Searching Amazon for: {SEARCH_QUERY}")

    try:
        driver.get("https://www.amazon.in")
        time.sleep(4)

        wait = WebDriverWait(driver, 15)

        search = wait.until(
            EC.presence_of_element_located((By.ID, "twotabsearchtextbox"))
        )
        search.clear()
        search.send_keys(SEARCH_QUERY)
        search.send_keys(Keys.RETURN)

        time.sleep(3)

        wait.until(
            EC.presence_of_element_located(
                (By.CSS_SELECTOR, "div[data-component-type='s-search-result']")
            )
        )

        products = driver.find_elements(
            By.CSS_SELECTOR,
            "div[data-component-type='s-search-result']"
        )

        print(f"📊 Amazon products found: {len(products)}")

        for idx, product in enumerate(products[:35]):
            try:
                # Extract title with fallback options
                title = None
                try:
                    title = product.find_element(By.CSS_SELECTOR, "h2 span").text.strip()
                except:
                    try:
                        title = product.find_element(By.CSS_SELECTOR, "h2").text.strip()
                    except:
                        try:
                            title = product.find_element(By.XPATH, ".//span[@class='a-size-base-plus']").text.strip()
                        except:
                            try:
                                # Fallback: get all text from product and take first 100 chars
                                all_text = product.text[:100]
                                title = all_text
                            except:
                                continue

                if not title or len(title) < 3:
                    continue

                print(f"  📦 Title: {title[:70]}")

                # 🔥 Use title matching - only process matching products
                if not title_match(title, SEARCH_QUERY):
                    print(f"     ❌ Did not match query")
                    continue

                # Skip refurbished/renewed items
                if "renewed" in title.lower() or "refurbished" in title.lower():
                    print(f"     ❌ Refurbished/Renewed item skipped")
                    continue

                print(f"  ✅ Matched: {title[:70]}")
                price = None

                # Strategy 1: Look for price elements
                try:
                    # Try to find any element with price-related classes
                    price_elements = product.find_elements(By.XPATH, ".//span[contains(@class, 'price')]")
                    for elem in price_elements:
                        text = elem.text.strip()
                        if text:
                            nums = re.findall(r"(?:₹|Rs\.?\s*)?(\d+[,\d]*)", text)
                            if nums:
                                for num_str in nums:
                                    p = int(num_str.replace(",", ""))
                                    if validate_price(p, text_context=text):
                                        price = p
                                        print(f"    💰 Price found: ₹{price}")
                                        prices.append(price)
                                        break
                            if price:
                                break
                except:
                    pass

                # Strategy 2: Search entire product text for price patterns
                if not price:
                    try:
                        all_text = product.text
                        # Look for rupee symbol followed by numbers
                        price_matches = re.findall(r"₹\s*(\d+[,\d]*)", all_text)
                        if not price_matches:
                            price_matches = re.findall(r"Rs\.?\s*(\d+[,\d]*)", all_text)

                        if price_matches:
                            for p_str in price_matches:
                                p = int(p_str.replace(",", ""))
                                if validate_price(p, text_context=all_text):
                                    price = p
                                    print(f"    💰 Price found (text extract): ₹{price}")
                                    prices.append(price)
                                    break
                    except:
                        pass

                if not price:
                    print(f"    ⚠️ No price found for this product")

            except Exception as e:
                continue

        if prices:
            min_price = min(prices)
            print(f"💰 Amazon Lowest Price: ₹{min_price}")
            return min_price, "In Stock"
        else:
            print("⚠️ No valid prices found on Amazon (prices may be hidden or dynamically loaded)")
            return None, "Out of Stock"

    except Exception as e:
        print(f"❌ Amazon Error: {e}")
        return None


# =====================================================
# ================= FLIPKART SCRAPER ==================
# =====================================================

def scrape_flipkart():
    """Scrape prices from Flipkart based on SEARCH_QUERY"""
    prices = []

    print(f"\n🔍 Searching Flipkart for: {SEARCH_QUERY}")

    try:
        driver.get("https://www.flipkart.com")
        time.sleep(4)

        # Close popup if exists
        try:
            close_btn = driver.find_element(By.XPATH, "//button[contains(text(),'✕')]")
            close_btn.click()
            time.sleep(1)
        except:
            pass

        search = driver.find_element(By.NAME, "q")
        search.clear()
        search.send_keys(SEARCH_QUERY)
        search.send_keys(Keys.RETURN)

        time.sleep(4)

        products = driver.find_elements(By.XPATH, "//div[@data-id]")

        print(f"📊 Flipkart products found: {len(products)}")

        for idx, product in enumerate(products[:20]):
            try:
                title = product.text.lower()

                # Skip refurbished items
                if "refurbished" in title:
                    continue

                # Match with query
                if not title_match(title, SEARCH_QUERY):
                    continue

                # Extract price
                try:
                    price_text = product.find_element(
                        By.XPATH,
                        ".//div[contains(text(),'₹')]"
                    ).text
                except:
                    continue

                price = int(re.sub(r"[^\d]", "", price_text))

                if validate_price(price):
                    print(f"  ✓ {title[:60]}: ₹{price}")
                    prices.append(price)

            except Exception as e:
                continue

        if prices:
            min_price = min(prices)
            print(f"💰 Flipkart Lowest Price: ₹{min_price}")
            return min_price, "In Stock"
        else:
            print("⚠️ No valid prices found on Flipkart")
            return None, "Out of Stock"

    except Exception as e:
        print(f"❌ Flipkart Error: {e}")
        send_alert(f"Flipkart scraping failed: {e}", "error")
        return None

# =====================================================
# ================= RUN SCRAPING ======================
# =====================================================

print("\n" + "= " *60)
print("🤖 STARTING PRICE TRACKING AUTOMATION")
print("= " *60)
print(f"🔍 Product Query: {SEARCH_QUERY}")
print(f"📅 Start Time: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
print("= " *60)

try:
    # Validate search query
    if not SEARCH_QUERY or len(SEARCH_QUERY.strip()) < 3:
        print("❌ Invalid search query. Please set SEARCH_QUERY in config.")
        exit()

    amazon_price, amazon_avail = scrape_amazon()
    flipkart_price, flipkart_avail = scrape_flipkart()

finally:
    driver.quit()
    print("\n🛑 Browser closed")

# Prepare data
data = []

# Always append a row for each website with availability info (price may be None)
data.append(["Amazon", amazon_price if amazon_price is not None else None, amazon_avail])
data.append(["Flipkart", flipkart_price if flipkart_price is not None else None, flipkart_avail])

if not data:
    print("\n❌ No prices found on both websites. Please check:")
    print("  1. Your internet connection")
    print("  2. The SEARCH_QUERY is correct")
    print("  3. Websites are accessible")
    send_alert("No prices found on any website", "warning")
    exit()

new_df = pd.DataFrame(data, columns=["Website", "Price", "Availability"])
new_df["Product"] = SEARCH_QUERY
new_df["Date"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

# =====================================================
# ================= LOAD OLD HISTORY ==================
# =====================================================

if os.path.exists(EXCEL_FILE):
    try:
        old_df = pd.read_excel(EXCEL_FILE, sheet_name="History")
        print(f"\n📂 Loaded {len(old_df)} historical records from {EXCEL_FILE}")
    except Exception as e:
        print(f"⚠️ Could not load history: {e}")
        old_df = pd.DataFrame(columns=["Website", "Price", "Product", "Date", "Action", "Availability"])
else:
    print(f"\n📝 Creating new price tracking file: {EXCEL_FILE}")
    old_df = pd.DataFrame(columns=["Website", "Price", "Product", "Date", "Action", "Availability"])

# Ensure old_df has Availability column
if "Availability" not in old_df.columns:
    old_df["Availability"] = old_df["Price"].apply(lambda x: "In Stock" if pd.notna(x) else "Out of Stock")
if "Action" not in old_df.columns:
    old_df["Action"] = ""


# =====================================================
# ================= ACTION LOGIC ======================
# =====================================================

def calculate_action_and_alert(website, current_price, current_avail, old_df):
    """
    Determine action and generate alerts based on price changes
    Returns: (action, alert_message)
    """
    prev = old_df[old_df["Website"] == website]
    alert_msg = None

    if prev.empty:
        action = "📊 Observe"
        # Do not alert on first observation
        alert_msg = None
    else:
        last_price = prev.iloc[-1]["Price"] if pd.notna(prev.iloc[-1]["Price"]) else None
        last_avail = prev.iloc[-1].get("Availability", "Unknown")

        # If currently out of stock
        if current_avail == "Out of Stock":
            action = "❌ Out of Stock"
            alert_msg = None
        else:
            # If last was out of stock and now in stock -> alert
            if last_avail == "Out of Stock" and current_avail == "In Stock":
                action = "📊 Back In Stock"
                alert_msg = (f"🔔 BACK IN STOCK: {website} - {SEARCH_QUERY}\n"
                             f"   Current: ₹{current_price}")
            elif last_price is not None and current_price is not None:
                price_diff = last_price - current_price
                price_drop_pct = (price_diff / last_price * 100) if last_price > 0 else 0
                if current_price < last_price:
                    action = "🎉 BUY NOW" if price_drop_pct >= PRICE_DROP_PERCENTAGE else "📈 Monitor"
                    alert_msg = (f"🚨 PRICE DROP: {website} - {SEARCH_QUERY}\n"
                                 f"   Previous: ₹{last_price} → Current: ₹{current_price}\n"
                                 f"   Saved: ₹{price_diff} ({price_drop_pct:.1f}%)")
                elif current_price > last_price:
                    action = "⏳ Wait"
                    alert_msg = None
                else:
                    action = "🎯 Same Price"
                    alert_msg = None
            else:
                # No previous price but previous availability was in stock or unknown
                action = "📊 Observe"
                alert_msg = None

    return action, alert_msg


actions = []
alert_messages = []

for _, row in new_df.iterrows():
    action, alert_msg = calculate_action_and_alert(row["Website"], row["Price"], row.get("Availability", "In Stock"), old_df)
    actions.append(action)

    if alert_msg:
        alert_messages.append(alert_msg)
        # Log critical alerts
        send_alert(alert_msg, "price_alert")

new_df["Action"] = actions

final_df = pd.concat([old_df, new_df], ignore_index=True)


# =====================================================
# ================= SUMMARY SHEET =====================
# =====================================================

# Calculate statistics for each website (used for separate sheet)
summary_data = []

for website in final_df["Website"].unique():
    website_data = final_df[final_df["Website"] == website]

    if len(website_data) > 0:
        current_price = website_data.iloc[-1]["Price"]
        lowest_price = website_data["Price"].min()
        highest_price = website_data["Price"].max()
        avg_price = website_data["Price"].mean()
        price_change = website_data.iloc[-1]["Price"] - \
            (website_data.iloc[0]["Price"] if len(website_data) > 1 else website_data.iloc[-1]["Price"])
        total_observations = len(website_data)

        summary_data.append({
            "Website": website,
            "Current Price": f"₹{current_price:,}",
            "Lowest Price": f"₹{lowest_price:,}",
            "Highest Price": f"₹{highest_price:,}",
            "Avg Price": f"₹{avg_price:,.0f}",
            "Total Observations": total_observations,
            "Price Trend": "📉 Down" if price_change < 0 else ("📈 Up" if price_change > 0 else "➡️ Same"),
            "Last Updated": final_df[final_df["Website"] == website].iloc[-1]["Date"]
        })

website_summary_df = pd.DataFrame(summary_data)

# Overall summary (simplified to match user screenshot)
overall_df = pd.DataFrame({
    "Product": [SEARCH_QUERY],
    "Lowest Price": [final_df['Price'].min()],
    "Best Website": [final_df.loc[final_df["Price"].idxmin(), "Website"]],
    "Last Checked": [datetime.now().strftime("%Y-%m-%d %H:%M:%S")]
})

# =====================================================
# ================= SAVE TO EXCEL =====================
# =====================================================

try:
    with pd.ExcelWriter(EXCEL_FILE, engine="openpyxl") as writer:
        # Sheet 1: Full History
        final_df.to_excel(writer, sheet_name="History", index=False)

        # Sheet 2: Website Summary (Price trends by website)
        website_summary_df.to_excel(writer, sheet_name="Website Summary", index=False)

        # Sheet 3: Summary (overall best data)
        overall_df.to_excel(writer, sheet_name="Summary", index=False)

        # Sheet 4: Alerts Log (if any)
        if alert_messages:
            alerts_df = pd.DataFrame({
                "Timestamp": [datetime.now().strftime("%Y-%m-%d %H:%M:%S")] * len(alert_messages),
                "Alert Message": alert_messages
            })
            alerts_df.to_excel(writer, sheet_name="Alerts", index=False)

    print("\n" + "=" * 60)
    print("✅ PRICE TRACKING COMPLETED SUCCESSFULLY")
    print("=" * 60)
    print(f"📁 Excel File: {EXCEL_FILE}")
    print(f"📊 Total Records: {len(final_df)}")
    print(f"🏪 Websites Tracked: {', '.join(final_df['Website'].unique())}")
    # display full history as requested
    print("\n📜 FULL HISTORY:")
    print(final_df.to_string(index=False))

    print("\n📈 SUMMARY:")
    print(overall_df.to_string(index=False))
    print("\n💰 WEBSITE SUMMARY:")
    print(website_summary_df.to_string(index=False))
    print("=" * 60)

except Exception as e:
    print(f"❌ Error saving to Excel: {e}")
    send_alert(f"Failed to save Excel file: {e}", "critical")