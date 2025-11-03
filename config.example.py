# Configuration Template
# Copy this file to config.py and update with your actual values
# DO NOT commit config.py to version control!

# Target Website Configuration
BASE_URL = "https://example.com"
MEMBERS_ENDPOINT = "/members"

# Scraping Settings
TEST_MODE = True  # Set to False for full scrape
MAX_TEST_MEMBERS = 10
HEADLESS = True  # Browser visibility (Selenium only)

# Delays (in seconds)
PAGE_DELAY = 0.2  # Delay between pages
MEMBER_DELAY = 0.1  # Delay between member detail requests

# Output Settings
OUTPUT_PREFIX = "Members_Data"
LOG_FILE = "scraper.log"

# User Agent
USER_AGENT = "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36"

# Instructions:
# 1. Copy this file: cp config.example.py config.py
# 2. Edit config.py with your actual website URL
# 3. Import in your scraper: from config import BASE_URL, MEMBERS_ENDPOINT
