"""
Web Scraper using Selenium (Browser-based)
Scrapes member directory from a website using Safari browser and exports to Excel.
"""

from selenium import webdriver
from selenium.webdriver.safari.options import Options as SafariOptions
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException, NoSuchElementException
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from datetime import datetime
import logging
import time
import sys

# ============================================================================
# CONFIGURATION - Update these values for your target website
# ============================================================================
BASE_URL = "https://example.com"  # Replace with your target website
MEMBERS_ENDPOINT = "/members"  # Replace with the members page endpoint

# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler('scraper.log'),
        logging.StreamHandler(sys.stdout)
    ]
)
logger = logging.getLogger(__name__)


class MembersScraper:
    """Scraper using Selenium with Safari browser."""
    
    def __init__(self, headless=True, base_url=BASE_URL, members_endpoint=MEMBERS_ENDPOINT):
        self.base_url = base_url
        self.members_url = f"{self.base_url}{members_endpoint}"
        self.driver = self._setup_driver(headless)
        self.all_members = []
        
    def _setup_driver(self, headless):
        """Setup Safari WebDriver."""
        try:
            # Safari WebDriver comes built-in with macOS, no installation needed
            # Note: Safari doesn't support true headless mode, but we can hide the window
            driver = webdriver.Safari()
            logger.info("✅ Safari WebDriver initialized")
            
            if headless:
                logger.warning("⚠️  Safari doesn't support headless mode. Running with visible browser.")
            
            return driver
        except Exception as e:
            logger.error(f"❌ Failed to initialize Safari WebDriver: {e}")
            logger.info("💡 To enable Safari WebDriver, run this command in Terminal:")
            logger.info("   safaridriver --enable")
            sys.exit(1)
    
    def scrape_member_links(self, url):
        """
        Scrape all member links from a page.
        
        Args:
            url (str): URL to scrape
            
        Returns:
            list: List of tuples (member_name, member_url)
        """
        members = []
        
        try:
            logger.info(f"📄 Scraping page: {url}")
            self.driver.get(url)
            
            # Wait for member links to load
            wait = WebDriverWait(self.driver, 10)
            wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, "div.news-list a")))
            
            # Find all member links
            member_links = self.driver.find_elements(By.CSS_SELECTOR, "div.news-list a")
            
            for link in member_links:
                try:
                    name = link.get_attribute("title") or link.text
                    href = link.get_attribute("href")
                    
                    if name and href:
                        members.append((name.strip(), href))
                except Exception as e:
                    logger.warning(f"⚠️  Error extracting link: {e}")
                    continue
            
            logger.info(f"✅ Found {len(members)} members on this page")
            
        except TimeoutException:
            logger.error(f"⏱️  Timeout loading {url}")
        except Exception as e:
            logger.error(f"❌ Error scraping page: {e}")
        
        return members
    
    def scrape_all_member_links(self):
        """
        Scrape member links from all alphabetical pages and trending page.
        
        Returns:
            list: List of all member links (name, url)
        """
        all_links = []
        
        # Scrape trending page
        logger.info("🔥 Scraping trending page...")
        trending_members = self.scrape_member_links(self.members_url)
        all_links.extend(trending_members)
        
        # Scrape alphabetical pages (a-z)
        letters = 'abcdefghijklmnopqrstuvwxyz'
        for letter in letters:
            url = f"{self.members_url}?l={letter}"
            members = self.scrape_member_links(url)
            all_links.extend(members)
            time.sleep(0.5)  # Be polite to the server
        
        # Remove duplicates while preserving order
        seen = set()
        unique_links = []
        for name, url in all_links:
            if url not in seen:
                seen.add(url)
                unique_links.append((name, url))
        
        logger.info(f"📊 Total unique members found: {len(unique_links)}")
        return unique_links
    
    def scrape_member_details(self, member_url):
        """
        Scrape detailed information from a member's page.
        
        Args:
            member_url (str): URL of the member's detail page
            
        Returns:
            dict: Dictionary containing member details
        """
        details = {
            'Member URL': member_url
        }
        
        try:
            self.driver.get(member_url)
            wait = WebDriverWait(self.driver, 10)
            
            # Wait for content to load
            wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, "div.container")))
            
            # Extract member name (from page title or h1)
            try:
                name = self.driver.find_element(By.CSS_SELECTOR, "h1, h2.page-title, .page-title h1").text
                details['Member Name'] = name.strip()
            except:
                details['Member Name'] = ""
            
            # Extract all visible text content
            try:
                content_div = self.driver.find_element(By.CSS_SELECTOR, "div.container")
                
                # Look for common patterns in member details
                text_content = content_div.text
                
                # Try to extract specific fields (adjust selectors based on actual page structure)
                # These are common fields that might appear on detail pages
                
                # Address
                try:
                    address_elem = self.driver.find_element(By.XPATH, 
                        "//*[contains(text(), 'Address') or contains(text(), 'Location')]/../following-sibling::*")
                    details['Address'] = address_elem.text.strip()
                except:
                    details['Address'] = ""
                
                # Phone
                try:
                    phone_elem = self.driver.find_element(By.XPATH, 
                        "//*[contains(text(), 'Phone') or contains(text(), 'Tel') or contains(text(), 'Contact')]/../following-sibling::*")
                    details['Phone'] = phone_elem.text.strip()
                except:
                    details['Phone'] = ""
                
                # Email
                try:
                    email_elem = self.driver.find_element(By.XPATH, "//*[contains(text(), 'Email') or contains(text(), 'E-mail')]/../following-sibling::*")
                    details['Email'] = email_elem.text.strip()
                except:
                    details['Email'] = ""
                
                # Website
                try:
                    website_elem = self.driver.find_element(By.XPATH, "//*[contains(text(), 'Website') or contains(text(), 'Web')]/../following-sibling::*")
                    details['Website'] = website_elem.text.strip()
                except:
                    details['Website'] = ""
                
                # Membership Number/ID
                try:
                    member_id = member_url.split('/')[-1]
                    details['Member ID'] = member_id
                except:
                    details['Member ID'] = ""
                
                # Store full page text as fallback
                details['Full Details'] = text_content[:500]  # First 500 chars
                
            except Exception as e:
                logger.warning(f"⚠️  Error extracting content: {e}")
            
        except TimeoutException:
            logger.error(f"⏱️  Timeout loading member page: {member_url}")
        except Exception as e:
            logger.error(f"❌ Error scraping member details: {e}")
        
        return details
    
    def scrape_all_members(self, max_members=None):
        """
        Scrape all member details.
        
        Args:
            max_members (int): Maximum number of members to scrape (for testing)
        """
        logger.info("🚀 Starting TAAN members scraping...")
        
        # Get all member links
        member_links = self.scrape_all_member_links()
        
        if max_members:
            member_links = member_links[:max_members]
            logger.info(f"🎯 Limiting to {max_members} members for testing")
        
        total = len(member_links)
        
        # Scrape each member's details
        for idx, (name, url) in enumerate(member_links, 1):
            logger.info(f"📝 Scraping {idx}/{total}: {name}")
            
            details = self.scrape_member_details(url)
            details['List Name'] = name  # Name from the list page
            
            self.all_members.append(details)
            
            # Progress update every 50 members
            if idx % 50 == 0:
                logger.info(f"✅ Progress: {idx}/{total} members scraped")
            
            # Small delay to be polite
            time.sleep(0.3)
        
        logger.info(f"🎉 Completed scraping {len(self.all_members)} members!")
    
    def save_to_excel(self, filename):
        """Save scraped data to Excel with formatting."""
        if not self.all_members:
            logger.warning("⚠️  No data to save")
            return
        
        try:
            wb = Workbook()
            ws = wb.active
            ws.title = "Members Data"
            
            # Define headers (all possible fields)
            headers = ['Member ID', 'List Name', 'Member Name', 'Address', 
                      'Phone', 'Email', 'Website', 'Member URL', 'Full Details']
            
            # Add headers with formatting
            ws.append(headers)
            header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
            header_font = Font(bold=True, color="FFFFFF", size=11)
            
            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal='center', vertical='center')
            
            # Add data rows
            for member in self.all_members:
                row = [member.get(header, "") for header in headers]
                ws.append(row)
            
            # Auto-adjust column widths
            for column in ws.columns:
                max_length = 0
                column_letter = column[0].column_letter
                
                for cell in column:
                    try:
                        if cell.value and len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                
                adjusted_width = min(max_length + 2, 60)
                ws.column_dimensions[column_letter].width = adjusted_width
            
            # Add metadata sheet
            meta_ws = wb.create_sheet("Metadata")
            meta_ws.append(["Scrape Date", datetime.now().strftime("%Y-%m-%d %H:%M:%S")])
            meta_ws.append(["Total Members", len(self.all_members)])
            meta_ws.append(["Source", self.members_url])
            meta_ws.append(["Fields", ", ".join(headers)])
            
            # Style metadata
            for row in meta_ws.iter_rows(min_row=1, max_row=4):
                row[0].font = Font(bold=True)
            
            wb.save(filename)
            logger.info(f"💾 Data saved to {filename}")
            logger.info(f"📊 Total records: {len(self.all_members)}")
            
        except Exception as e:
            logger.error(f"❌ Error saving to Excel: {e}")
    
    def close(self):
        """Close the WebDriver."""
        if self.driver:
            self.driver.quit()
            logger.info("🔒 Browser closed")


# ==============================================================================
# MAIN EXECUTION
# ==============================================================================

if __name__ == "__main__":
    
    # Configuration
    HEADLESS = True  # Set to False to see the browser
    TEST_MODE = False  # Set to True to test with first 10 members only
    MAX_TEST_MEMBERS = 10
    
    # Initialize scraper
    scraper = MembersScraper(headless=HEADLESS)
    
    try:
        # Scrape all members
        if TEST_MODE:
            logger.info("🧪 Running in TEST MODE - scraping first 10 members only")
            scraper.scrape_all_members(max_members=MAX_TEST_MEMBERS)
        else:
            logger.info("🚀 Running in FULL MODE - scraping ALL members")
            scraper.scrape_all_members()
        
        # Save to Excel
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        filename = f"Members_Data_{timestamp}.xlsx"
        scraper.save_to_excel(filename)
        
        logger.info("✅ SCRAPING COMPLETED SUCCESSFULLY!")
        
    except KeyboardInterrupt:
        logger.info("⚠️  Scraping interrupted by user")
    except Exception as e:
        logger.error(f"❌ Fatal error: {e}")
    finally:
        scraper.close()


# ==============================================================================
# USAGE INSTRUCTIONS
# ==============================================================================
"""
QUICK START:
1. Install requirements:
   pip install selenium openpyxl webdriver-manager

2. Run the script:
   python taan_scraper.py

3. The script will:
   - Scrape all 2293 members
   - Extract available details from each member page
   - Save everything to an Excel file with timestamp

TESTING:
- Set TEST_MODE = True to scrape only first 10 members
- Set HEADLESS = False to see the browser in action

OUTPUT:
- Excel file named: TAAN_Members_YYYYMMDD_HHMMSS.xlsx
- Log file: taan_scraper.log

FEATURES:
✅ Scrapes ALL alphabetical pages (a-z) + trending
✅ Removes duplicate members automatically
✅ Extracts detailed info from each member page
✅ Formatted Excel output with metadata
✅ Progress tracking and logging
✅ Error handling and recovery
✅ Polite scraping with delays

ESTIMATED TIME:
- Test mode (10 members): ~30 seconds
- Full scrape (2293 members): ~20-30 minutes

NOTE: The script adapts to whatever fields are available on each member's
detail page. If the member pages have specific fields, the script will
attempt to extract them.
"""