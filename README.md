# Web Scraper - Member Directory Data Extraction

A comprehensive web scraping solution with two different approaches: a fast lightweight scraper using `requests` + `BeautifulSoup`, and a browser-based scraper using `Selenium`. Both export data to formatted Excel files.

## 📋 Table of Contents

- [Features](#features)
- [Project Structure](#project-structure)
- [Installation](#installation)
- [Configuration](#configuration)
- [Usage](#usage)
- [Comparison: Simple vs Selenium](#comparison-simple-vs-selenium)
- [Output](#output)
- [Troubleshooting](#troubleshooting)
- [Best Practices](#best-practices)

---

## ✨ Features

- **Two scraping methods**: Choose between lightweight HTTP requests or full browser automation
- **Excel export**: Beautifully formatted Excel files with auto-adjusted columns
- **Configurable**: Easy to adapt for different websites
- **Progress tracking**: Real-time logging of scraping progress
- **Error handling**: Robust error handling and recovery
- **Metadata tracking**: Includes scraping date, source, and field information
- **Test mode**: Test with limited records before full scrape
- **Polite scraping**: Built-in delays to respect server resources

---

## 📁 Project Structure

```
scrapping/
├── README.md                    # This file
├── simple_scraper.py           # Fast scraper (requests + BeautifulSoup)
├── script.py                   # Browser-based scraper (Selenium + Safari)
├── requirements.txt            # Python dependencies (optional)
├── scraper.log                 # Log file (auto-generated)
├── Members_Data_YYYYMMDD_HHMMSS.xlsx  # Output files (auto-generated)
└── env/                        # Virtual environment (recommended)
```

---

## 🚀 Installation

### Prerequisites

- Python 3.7 or higher
- pip (Python package manager)

### Step 1: Clone or Download

```bash
git clone <your-repo-url>
cd scrapping
```

### Step 2: Create Virtual Environment (Recommended)

```bash
# Create virtual environment
python3 -m venv env

# Activate virtual environment
# On macOS/Linux:
source env/bin/activate
# On Windows:
env\Scripts\activate
```

### Step 3: Install Dependencies

**For Simple Scraper (Recommended):**
```bash
pip install requests beautifulsoup4 openpyxl
```

**For Selenium Scraper:**
```bash
pip install selenium openpyxl
```

**Or install all at once:**
```bash
pip install requests beautifulsoup4 selenium openpyxl
```

### Step 4: Safari Setup (Selenium Only)

If using the Selenium scraper, enable Safari WebDriver:

```bash
safaridriver --enable
```

*(You'll need to enter your password)*

---

## ⚙️ Configuration

Before running, configure the target website in both files:

### In `simple_scraper.py`:

```python
# Line 17-18
BASE_URL = "https://example.com"        # Replace with target website
MEMBERS_ENDPOINT = "/members"            # Replace with members page path
```

### In `script.py`:

```python
# Line 21-22
BASE_URL = "https://example.com"        # Replace with target website
MEMBERS_ENDPOINT = "/members"            # Replace with members page path
```

### Additional Configuration Options:

```python
# Test mode (scrape only 10 members for testing)
TEST_MODE = True   # Set to False for full scrape

# Number of test members
MAX_TEST_MEMBERS = 10

# Headless mode (Selenium only - not supported by Safari)
HEADLESS = True
```

---

## 📖 Usage

### Method 1: Simple Scraper (Recommended - Faster)

```bash
python simple_scraper.py
```

**Advantages:**
- ⚡ 5-10x faster than Selenium
- 🚫 No browser required
- 💾 Uses less memory
- 🎯 More reliable

**Best for:** Static websites where content loads without JavaScript

### Method 2: Selenium Scraper (Browser-based)

```bash
python script.py
```

**Advantages:**
- 🌐 Handles JavaScript-heavy websites
- 👁️ Visual debugging (can see browser actions)
- 🔄 Better for dynamic content

**Best for:** Websites that require JavaScript to load content

---

## 📊 Comparison: Simple vs Selenium

| Feature | Simple Scraper | Selenium Scraper |
|---------|---------------|------------------|
| **Speed** | ⚡⚡⚡⚡⚡ Very Fast | ⚡⚡⚡ Moderate |
| **Memory** | 💾 Low (10-50 MB) | 💾💾💾 High (200+ MB) |
| **Setup** | ✅ Easy | ⚠️ Requires browser setup |
| **JavaScript** | ❌ No | ✅ Yes |
| **Reliability** | ⭐⭐⭐⭐⭐ | ⭐⭐⭐⭐ |
| **Browser Required** | ❌ No | ✅ Yes (Safari) |
| **Best Use Case** | Static HTML | Dynamic JS content |

### When to use which?

**Use Simple Scraper if:**
- Website content is in static HTML
- Speed is important
- Running on a server without GUI
- Want minimal resource usage

**Use Selenium Scraper if:**
- Content loads dynamically with JavaScript
- Need to interact with the page (clicks, scrolling)
- Website blocks non-browser requests
- Need to debug visually

---

## 📤 Output

Both scrapers generate Excel files with the following features:

### File Naming
```
Members_Data_20251103_123456.xlsx
```
Format: `Members_Data_YYYYMMDD_HHMMSS.xlsx`

### Excel Structure

**Sheet 1: Members Data**
- Formatted headers (blue background, white text)
- Auto-adjusted column widths
- Serial number (SN) in the first column
- All extracted member fields

**Sheet 2: Metadata**
- Scrape date and time
- Total number of records
- Source URL
- List of all fields extracted

### Sample Data Structure

| SN | Member ID | Organization Name | Reg. No | Vat No | Address | Email | Phone | ... |
|----|-----------|-------------------|---------|--------|---------|-------|-------|-----|
| 1  | 1234      | Example Corp      | 12345   | 98765  | City    | email | phone | ... |
| 2  | 1235      | Another Co        | 12346   | 98766  | Town    | email | phone | ... |

---

## 🛠️ Troubleshooting

### Common Issues

#### 1. **Import Errors**
```
ModuleNotFoundError: No module named 'requests'
```
**Solution:** Install missing packages
```bash
pip install requests beautifulsoup4 openpyxl
```

#### 2. **Virtual Environment Issues**
```
Error: externally-managed-environment
```
**Solution:** Use virtual environment's pip directly
```bash
/path/to/env/bin/pip install <package>
```

#### 3. **Safari WebDriver Error (Selenium)**
```
SessionNotCreatedException: Could not create a session
```
**Solution:** Enable Safari WebDriver
```bash
safaridriver --enable
```

#### 4. **Slow Scraping**
**Solution:** Adjust delays in the code
```python
# In scrape_all_member_links (line ~101)
time.sleep(0.1)  # Reduce from 0.2

# In scrape_all_members (line ~186)
time.sleep(0.05)  # Reduce from 0.1
```

#### 5. **Missing Data**
**Solution:** Increase timeout
```python
response = self.session.get(url, timeout=20)  # Increase from 10
```

---

## 🎯 Best Practices

### 1. **Respect the Website**
- Don't scrape too fast (keep delays)
- Check `robots.txt` before scraping
- Consider API if available
- Don't overload the server

### 2. **Test First**
Always test with `TEST_MODE = True` before running full scrape:
```python
TEST_MODE = True
MAX_TEST_MEMBERS = 10
```

### 3. **Handle Errors Gracefully**
The scrapers include error handling, but monitor logs:
```bash
tail -f scraper.log
```

### 4. **Regular Backups**
Save your Excel files regularly:
```bash
mkdir backups
cp Members_Data_*.xlsx backups/
```

### 5. **Update User-Agent**
Use a real browser user-agent (already configured):
```python
'User-Agent': 'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) ...'
```

---

## 📝 Customization

### Modify Data Fields

To extract different fields, modify the `scrape_member_details` method:

```python
def scrape_member_details(self, member_url):
    # Add your custom selectors here
    details['Custom Field'] = soup.find('div', class_='custom').text
    return details
```

### Change Excel Formatting

Modify colors and styles in `save_to_excel` method:

```python
# Change header color
header_fill = PatternFill(start_color="4472C4", ...)  # Blue
header_fill = PatternFill(start_color="00FF00", ...)  # Green
```

### Add More Pages

To scrape additional page types:

```python
def scrape_extra_data(self):
    url = f"{self.base_url}/extra-page"
    # Your scraping logic here
```

---

## 📜 License

This project is provided as-is for educational purposes. Please ensure you have permission to scrape the target website and comply with their Terms of Service and `robots.txt`.

---

## 🤝 Contributing

Feel free to:
- Report bugs
- Suggest new features
- Submit pull requests
- Improve documentation

---

## 📞 Support

If you encounter issues:
1. Check the [Troubleshooting](#troubleshooting) section
2. Review the log file (`scraper.log`)
3. Ensure all dependencies are installed
4. Verify your Python version (3.7+)

---

## ⚡ Quick Start Checklist

- [ ] Python 3.7+ installed
- [ ] Virtual environment created and activated
- [ ] Dependencies installed (`pip install requests beautifulsoup4 openpyxl`)
- [ ] URLs configured in script files
- [ ] Test mode enabled (`TEST_MODE = True`)
- [ ] Safari WebDriver enabled (if using Selenium)
- [ ] Ready to run: `python simple_scraper.py`

---

**Happy Scraping! 🚀**

*Last updated: November 2025*
