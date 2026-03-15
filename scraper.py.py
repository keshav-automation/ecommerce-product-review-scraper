import random
import time
import requests 
from bs4 import BeautifulSoup
from datetime import datetime
import pandas as pd 
from openpyxl import load_workbook
from openpyxl.styles import Font 
import re
from urllib.parse import urljoin

# ============================================================================
# CONFIGURATION SETTINGS
# ============================================================================

# User-Agent header to mimic a real browser request
HEADER = { "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"}

# Target website for scraping (demo site for practice) 
DEMO_SITE = "https://books.toscrape.com/"

# Request timeout in seconds 
TIMEOUT = 10


def scrape_books():
    start_time = datetime.now()   # ⬅ Start timer here
    try: 
        # Random delay to avoid bot detection
        time.sleep(random.uniform(1, 3))
        
        # Send HTTP GET request to fetch webpage content 
        response = requests.get(DEMO_SITE,headers=HEADER,timeout=TIMEOUT)
        print("\n Fetching page...")
        
        # Check if request was successful
        if response.status_code != 200:
            print(f"ERROR: Could not access the site (status:{response.status_code})")
            return None
        
        # Raise exception for HTTP errors (4xx, 5xx)
        response.raise_for_status()
        
        # Parse HTML content
        soup = BeautifulSoup(response.text, "html.parser")
        
        # STEP 1 → Get all category links
        categories = soup.select(".side_categories ul ul li a")
        print(f"Found {len(categories)} categories.")

        all_books = []
        category_id = 1

        # ONLY SCRAPE FIRST  CATEGORIES 
        for cat in categories[:1]:

            category_name = cat.text.strip()
            category_url = DEMO_SITE + cat["href"]

            print(f"\n Scraping category {category_id}: {category_name}")

            # Get product links for this category
            product_links = scrape_category_pages(category_url)
            print(f" Found {len(product_links)} books in the category.")

            # STEP 2 → PROCESS EACH PRODUCT
            for idx, product_url in enumerate(product_links):
                print(f" Book {idx+1}: {product_url}")

                book_data = scrape_product_detail(product_url)

                 # Attach the category name
                book_data["Category"] = category_name
                all_books.append(book_data)

            category_id += 1
            
        # Convert to DataFrame        
        df = pd.DataFrame(all_books)
        
        # ====================================================================
        # DATA ANALYSIS (GROUPBY + AGGREGATION)
        # ====================================================================
        
        # Rating summary
        rating_summary = df.groupby("Rating")["Title"].count().reset_index()
        rating_summary.columns = ["Rating","Total Books"]
        
        # Category summary
        category_summary = df.groupby("Category")["Title"].count().reset_index()
        category_summary.columns = ["Category","Total Books"]        
        
        # Price statistics (aggregation)
        price_status = df["Price"].agg(["min","max","mean"]).reset_index()
        price_status.columns = ["Statistic","Value"]
        
        
        # Save Excel  report
        create_excel_report(df, rating_summary, category_summary, price_status)
        
        print("\nScraping completed successfully.")
        print("Total runtime:", datetime.now() - start_time)
    
    except Exception as e:
      print(f"Unexcepted Error: {e}")
      
      
# ============================================================================
# CATEGORY PAGE SCRAPING (container → item links)
# ============================================================================


def scrape_category_pages(category_url):        
    products_links = []
    
    while True:
        time.sleep(random.uniform(1,3))
        soup = get_soup(category_url)

        product_card = soup.find_all("article", class_="product_pod")
        print(f"Found {len(product_card)} containers on page.")

        for card in product_card:
            link = card.find("h3").find("a")["href"]
            """
            full_url = DEMO_SITE + "catalogue/" + link.replace("../", "")
            """
            full_url = urljoin(category_url , link)
            products_links.append(full_url)

        # FIXED INDENTATION
        nxt_btn = soup.select_one(".next > a")
        if not nxt_btn:
            break

        category_url = category_url.rsplit("/", 1)[0] + "/" + nxt_btn["href"]

    return products_links

# ============================================================================
# UTILITY
# ============================================================================

def get_soup(url):
    time.sleep(random.uniform(1,3))
    response = requests.get(url,headers=HEADER,timeout=TIMEOUT)
    response.encoding = "utf-8"
    response.raise_for_status()
    return BeautifulSoup(response.text,"html.parser")

# ============================================================================
# PRODUCT DETAIL SCRAPING
# ============================================================================

def scrape_product_detail(url):
    soup = get_soup(url)

    # Product title container
    title = soup.find("h1").get_text(strip=True)

    price_tag = soup.select_one(".price_color")
    price = price_tag.get_text(strip=True)

    # Remove currency symbols and non-digit characters
    price = re.sub(r"[^\d\.]", "", price)

    price = float(price)
    
    availability_tag = soup.select_one(".instock.availability")
    availability = availability_tag.get_text(strip=True) if availability_tag else "Unknown"
    
    # Description
    description = "No description available."
    
    desc = soup.find("div", id= "product_description")
    if desc:
        description = desc.find_next_sibling("p").get_text(strip=True)

    #Star rating 
    rating_tag = soup.select_one(".star-rating")
    rating = rating_tag.get("class") [1] if rating_tag else "None"
    
    # Image URL
    img = soup.select_one("#product_gallery img")["src"]
    img_url = DEMO_SITE + img.replace("../","")
    
    return {
        "Title": title,
        "Price": price,
        "Availability": availability,
        "Description": description,
        "Rating": rating,
        "Img URL": img_url,
        "Product URL": url,
        "Scraped Date": datetime.now().strftime("%Y-%m-%d")
    }
        

# ============================================================================
# EXCEL REPORTING
# ============================================================================

def excel_format(file):
    wb = load_workbook(file)

    for sheet in wb.sheetnames:
        ws = wb[sheet]

        # Auto column width
        for column in ws.columns:
            max_len = 0
            col_letter = column[0].column_letter

            for cell in column:
                if cell.value:
                    max_len = max(max_len, len(str(cell.value)))

            ws.column_dimensions[col_letter].width = max_len + 2

        # Bold header row
        for cell in ws[1]:
            cell.font = Font(bold=True)

    wb.save(file)

def create_excel_report(df,rating_summary,category_summary,price_status):
    filename = f"Books_Scraping_Report_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    
    with pd.ExcelWriter(filename,engine="openpyxl") as writer: 
        
        df.to_excel(writer,sheet_name = "All Books", index=False)
        
        rating_summary.to_excel(writer,sheet_name =  "Rating Summary",index = False)
        
        category_summary.to_excel(writer,sheet_name = "Category Summary", index = False)
        
        price_status.to_excel(writer,sheet_name = "Price Statistics",index = False)
        
    excel_format(filename) 
    print(f"\nExcel report saved : {filename}")   
       
# =========================================================
# SCRIPT EXECUTION
# =========================================================

if __name__ == "__main__":
    scrape_books()
    