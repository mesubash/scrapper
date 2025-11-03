"""
Web Scraper - Simple Version
Uses requests + BeautifulSoup (no browser required!)
Scrapes member directory from a website and exports to Excel.
"""

import requests
from bs4 import BeautifulSoup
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
    """Simple scraper using requests + BeautifulSoup."""
    
    def __init__(self, base_url=BASE_URL, members_endpoint=MEMBERS_ENDPOINT):
        self.base_url = base_url
        self.members_url = f"{self.base_url}{members_endpoint}"
        self.session = requests.Session()
        self.session.headers.update({
            'User-Agent': 'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36'
        })
        self.all_members = []
        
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
            response = self.session.get(url, timeout=10)
            response.raise_for_status()
            
            soup = BeautifulSoup(response.content, 'html.parser')
            
            # Find the news-list div
            news_list = soup.find('div', class_='news-list')
            if news_list:
                # Find all links in the news-list
                links = news_list.find_all('a')
                
                for link in links:
                    name = link.get('title') or link.text.strip()
                    href = link.get('href')
                    
                    if name and href:
                        full_url = href if href.startswith('http') else f"{self.base_url}{href}"
                        members.append((name, full_url))
            
            logger.info(f"✅ Found {len(members)} members on this page")
            
        except requests.exceptions.RequestException as e:
            logger.error(f"❌ Error scraping page {url}: {e}")
        except Exception as e:
            logger.error(f"❌ Unexpected error: {e}")
        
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
            time.sleep(0.2)  # Reduced delay for faster scraping
        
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
        details = {'Member URL': member_url}
        
        try:
            response = self.session.get(member_url, timeout=10)
            response.raise_for_status()
            
            soup = BeautifulSoup(response.content, 'html.parser')
            
            # Extract page title (organization name)
            page_title = soup.find('div', class_='page-title')
            if page_title:
                h1 = page_title.find('h1')
                if h1:
                    details['Organization Name'] = h1.text.strip()
            
            # Find the list-group with all details
            list_items = soup.find_all('li', class_='list-group-item')
            
            for item in list_items:
                # Get the label (strong tag)
                strong = item.find('strong')
                if strong:
                    label = strong.text.strip()
                    
                    # Get the value (everything after the colon)
                    text = item.get_text(strip=True)
                    # Remove the icon and label to get just the value
                    value = text.split(':', 1)[-1].strip() if ':' in text else ''
                    
                    # Store in dictionary
                    details[label] = value
            
            # Extract member ID from URL
            try:
                member_id = member_url.split('/')[-1]
                details['Member ID'] = member_id
            except:
                details['Member ID'] = ""
                
        except requests.exceptions.RequestException as e:
            logger.error(f"❌ Error scraping {member_url}: {e}")
        except Exception as e:
            logger.error(f"❌ Unexpected error scraping {member_url}: {e}")
        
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
            logger.info(f"📝 Scraping {idx}/{total}")
            
            details = self.scrape_member_details(url)
            details['SN'] = idx  # Add serial number
            
            self.all_members.append(details)
            
            # Progress update every 50 members
            if idx % 50 == 0:
                logger.info(f"✅ Progress: {idx}/{total} members scraped")
            
            # Reduced delay for faster scraping (0.1s instead of 0.2s)
            time.sleep(0.1)
        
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
            
            # Get all unique keys from all members
            all_keys = set()
            for member in self.all_members:
                all_keys.update(member.keys())
            
            # Define preferred order for columns
            preferred_order = [
                'SN', 'Member ID', 'Organization Name', 'Reg. No', 'Vat No',
                'Address', 'Country', 'Website URL', 'Email', 'Telephone number',
                'Mobile number', 'Fax', 'PO Box', 'Key Person', 'Establishment Date',
                'Member URL'
            ]
            
            # Create headers list with preferred order first, then remaining
            headers = [h for h in preferred_order if h in all_keys]
            remaining = [k for k in sorted(all_keys) if k not in headers]
            headers.extend(remaining)
            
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


# ==============================================================================
# MAIN EXECUTION
# ==============================================================================

if __name__ == "__main__":
    
    # Configuration
    TEST_MODE = False  # Set to True to test with first 10 members only
    MAX_TEST_MEMBERS = 10
    
    # Initialize scraper
    scraper = MembersScraper()
    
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


# ==============================================================================
# USAGE INSTRUCTIONS
# ==============================================================================
"""
QUICK START:
1. Install requirements:
   pip install requests beautifulsoup4 openpyxl

2. Run the script:
   python simple_scraper.py

3. The script will:
   - Scrape all 2293 members (much faster than browser!)
   - Extract all available details from each member page
   - Save everything to an Excel file with timestamp

TESTING:
- Set TEST_MODE = True to scrape only first 10 members
- Set TEST_MODE = False to scrape all members

OUTPUT:
- Excel file named: TAAN_Members_YYYYMMDD_HHMMSS.xlsx
- Log file: taan_scraper.log

ADVANTAGES OVER SELENIUM:
✅ No browser required
✅ 5-10x faster
✅ More reliable
✅ Uses less memory
✅ Simpler code

ESTIMATED TIME:
- Test mode (10 members): ~5 seconds
- Full scrape (2293 members): ~5-10 minutes (much faster!)
"""
