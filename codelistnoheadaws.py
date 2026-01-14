import pandas as pd
from bs4 import BeautifulSoup
import time
import random
import os
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager

def create_driver():
    """
    Create a new Chrome driver in headless mode for AWS
    """
    options = webdriver.ChromeOptions()
    
    # Critical AWS settings - must come first
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--disable-gpu")
    
    # Headless mode - use old syntax for AWS compatibility
    options.add_argument("--headless")
    options.add_argument("--window-size=1920,1080")
    
    # User agent
    options.add_argument("user-agent=Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/130.0.0.0 Safari/537.36")
    
    # Performance and stability optimizations
    options.add_argument("--disable-blink-features=AutomationControlled")
    options.add_argument("--disable-extensions")
    options.add_argument("--disable-plugins")
    options.add_argument("--disable-images")
    options.add_argument("--disable-sync")
    options.add_argument("--disable-background-networking")
    options.add_argument("--disable-background-timer-throttling")
    options.add_argument("--disable-breakpad")
    options.add_argument("--disable-client-side-phishing-detection")
    options.add_argument("--disable-default-apps")
    options.add_argument("--disable-preconnect")
    options.add_argument("--disable-component-extensions-with-background-pages")
    options.add_argument("--disable-component-update")
    
    # AWS EC2 specific
    options.add_argument("--disable-setuid-sandbox")
    
    service = Service(ChromeDriverManager().install())
    driver = webdriver.Chrome(service=service, options=options)
    
    return driver

def extract_product_links_from_page(driver, page_num):
    """
    Extract product image links from a single page
    """
    products = []
    
    try:
        # Wait for page to load - shorter timeout
        WebDriverWait(driver, 15).until(
            EC.presence_of_element_located((By.CLASS_NAME, "catalog-product"))
        )
        
        # Extra wait to ensure content is rendered
        time.sleep(2)
        
        soup = BeautifulSoup(driver.page_source, 'html.parser')
        
        # Find all product containers
        product_containers = soup.find_all('div', class_='catalog-product')
        
        for product in product_containers:
            product_data = {}
            
            # Find the product image link
            image_link = product.find('a', class_='product-image-link')
            
            if image_link:
                # Extract href (relative URL)
                href = image_link.get('href', '')
                if href:
                    # Convert to absolute URL
                    base_url = 'https://g.oempartsonline.com/wheels'
                    product_data['product-image-link href'] = base_url + href if href.startswith('/') else href
                
                # Extract image src
                img_tag = image_link.find('img')
                if img_tag:
                    img_src = img_tag.get('src', '')
                    # Handle protocol-relative URLs
                    if img_src.startswith('//'):
                        img_src = 'https:' + img_src
                    product_data['product-image-link src'] = img_src
                
                # Extract product title for reference
                title_elem = product.find('h2')
                if title_elem:
                    product_data['Product Title'] = title_elem.text.strip()
                
                # Extract part number for reference
                part_num = product.find('a', title=True)
                if part_num:
                    product_data['Part Number'] = part_num.get('title', '').strip()
                
                products.append(product_data)
        
        print(f"  ✓ Extracted {len(products)} products from page {page_num}")
        return products
        
    except Exception as e:
        print(f"  ✗ Error extracting products from page {page_num}: {e}")
        return []

def ensure_output_directory(output_dir):
    """
    Ensure output directory exists, create if it doesn't
    """
    if not os.path.exists(output_dir):
        try:
            os.makedirs(output_dir, exist_ok=True)
            print(f"✓ Created output directory: {output_dir}")
        except Exception as e:
            print(f"✗ Error creating directory {output_dir}: {e}")
            return False
    return True

def scrape_all_pages(base_url, output_file, start_page=1, max_pages=600):
    """
    Scrape all pages until no more products, save to Excel, using headless Chrome
    
    Args:
        base_url: The URL to scrape
        output_file: Path to save the Excel file
        start_page: Starting page number (default 1)
        max_pages: Maximum pages to scrape (default 600)
    """
    # Ensure output directory exists
    output_dir = os.path.dirname(output_file)
    if output_dir and not ensure_output_directory(output_dir):
        print("Failed to create output directory. Exiting.")
        return None
    
    all_products = []
    page_num = start_page
    
    # If starting from a page > 1, try to load existing data
    if start_page > 1 and os.path.exists(output_file):
        try:
            existing_df = pd.read_excel(output_file)
            all_products = existing_df.to_dict('records')
            print(f"✓ Loaded {len(all_products)} existing products from {output_file}")
        except Exception as e:
            print(f"⚠ Could not load existing file: {e}")
            all_products = []
    
    while page_num <= max_pages:
        # Random delay between pages (3-7 seconds)
        if page_num > 1:
            delay = random.uniform(3, 7)
            print(f"\nWaiting {delay:.2f} seconds before next page...")
            time.sleep(delay)
        
        print(f"\nProcessing page {page_num}...")
        driver = create_driver()
        
        try:
            page_url = base_url if page_num == 1 else f"{base_url}?page={page_num}"
            print(f"  Fetching: {page_url}")
            
            driver.get(page_url)
            time.sleep(5)  # Longer wait for AWS
            
            # Extract products
            products = extract_product_links_from_page(driver, page_num)
            
            if not products:
                print(f"No more products found on page {page_num}. Stopping.")
                break
            
            all_products.extend(products)
            
            # Save progress every 5 pages
            if page_num % 5 == 0:
                df_temp = pd.DataFrame(all_products)
                df_temp.to_excel(output_file, index=False)
                print(f"  ✓ Progress saved: {len(all_products)} products so far")
            
            # Additional random delay
            time.sleep(random.uniform(3, 6))
        
        except Exception as e:
            print(f"✗ Error processing page {page_num}: {e}")
            # Continue to next page instead of breaking
            page_num += 1
            time.sleep(5)
            continue
        
        finally:
            driver.quit()
        
        page_num += 1
    
    # Final save
    if all_products:
        df_final = pd.DataFrame(all_products)
        df_final.to_excel(output_file, index=False)
        print(f"\n✓ Scraping completed! Total products extracted: {len(all_products)}")
        print(f"✓ Data saved to {output_file}")
        print(f"✓ File permissions: {oct(os.stat(output_file).st_mode)[-3:]}")
    else:
        print("\n✗ No products extracted.")
    
    return df_final if all_products else None

# Main execution
if __name__ == "__main__":
    # Base URL for the search
    base_url = "https://g.oempartsonline.com/wheels"
    
    # Output file path for AWS (Linux path)
    output_dir = "/home/ubuntu/gm"
    output_file = os.path.join(output_dir, "wheelslist.xlsx")
    
    # ===== CONFIGURATION =====
    # Change these values to control scraping
    START_PAGE = 201          # Set to 201 to resume from page 201
    MAX_PAGES = 600         # Maximum pages to scrape (550+)
    # ========================
    
    print("=" * 60)
    print("Starting GM Parts listing scraper (AWS Headless Mode)...")
    print("=" * 60)
    print(f"Target: {base_url}")
    print(f"Output: {output_file}")
    print(f"Start Page: {START_PAGE}")
    print(f"Max Pages: {MAX_PAGES}")
    print(f"System: AWS EC2 Instance")
    print("=" * 60)
    print()
    
    scrape_all_pages(base_url, output_file, start_page=START_PAGE, max_pages=MAX_PAGES)
    print("\nProcess completed!")