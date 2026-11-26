# Dice Job Scraper (GUI Version)

Important Note: doenload the Portable chrome before launcing the project
and set the path as given the codes; 
https://portableapps.com/apps/internet/google_chrome_portable

A Python script with a user-friendly graphical interface that automates job searching on Dice.com. Simply enter your credentials and search preferences through the GUI - no need to edit code!

## Features

- ✅ **User-Friendly GUI** - No code editing required, just fill in the form
- ✅ Password field masking for security
- ✅ Automated login to Dice.com
- ✅ Custom job keyword and location search
- ✅ Scrapes multiple pages of results
- ✅ Real-time progress updates
- ✅ Stop button to cancel mid-scrape
- ✅ Extracts job title, company, location, posted date, and direct link
- ✅ Exports to Excel with timestamps
- ✅ Configurable page limits
- ✅ Optional headless mode (run without showing browser)

## Prerequisites

- Python 3.7 or higher
- Google Chrome browser installed
- A Dice.com account (free to create at https://www.dice.com)

## Installation

1. **Clone or download this repository**

2. **Install required packages:**
   ```bash
   pip install -r requirements.txt
   ```

   Or install manually:
   ```bash
   pip install selenium pandas openpyxl webdriver-manager
   ```

## Usage

Simply run the script:

```bash
python dice_job_scraper.py
```

A GUI window will appear with the following fields:

### **Login Credentials**
- **Dice Email**: Your Dice.com account email
- **Password**: Your Dice.com password (masked for security)

### **Search Parameters**
- **Job Keyword**: Job title or keyword (e.g., "Python Developer", "Data Scientist")
- **Location**: Geographic location (e.g., "New York, NY", "Remote")
- **Max Pages**: Maximum number of pages to scrape (leave empty or enter 0 for all pages)
- **Output File**: Excel filename for results (use Browse button to choose location)

### **Options**
- **Run in headless mode**: Check this to run without showing the browser window

### **Actions**
1. Fill in all the fields
2. Click **"Start Scraping"** to begin
3. Watch the progress bar and status updates
4. Click **"Stop"** if you need to cancel mid-scrape
5. When complete, find your results in the specified Excel file

## Screenshot

```
┌─────────────────────────────────────────┐
│      🔍 Dice Job Scraper                │
│                                         │
│  Login Credentials                      │
│  Dice Email:    [________________]      │
│  Password:      [••••••••••••••••]      │
│                                         │
│  ─────────────────────────────────────  │
│                                         │
│  Search Parameters                      │
│  Job Keyword:   [Python Developer ]     │
│  Location:      [New York, NY     ]     │
│  Max Pages:     [10              ]      │
│  Output File:   [dice_jobs.xlsx  ] 📁   │
│                                         │
│  ☐ Run in headless mode                 │
│                                         │
│  ─────────────────────────────────────  │
│                                         │
│  Status: Scraping Page 3...             │
│  [████████░░░░░░░░░░░░] In Progress     │
│                                         │
│  [ Start Scraping ]  [ Stop ]           │
└─────────────────────────────────────────┘
```

## Output

The Excel file will contain the following columns:
- **Job Title** - Title of the position
- **Company** - Company name
- **Location** - Job location
- **Posted Date** - When the job was posted
- **Job Link** - Direct URL to the job posting
- **Scraped Date** - When you scraped this data

## How It Works

The GUI application:
1. Collects your input through the form
2. Opens Chrome browser (visible or headless)
3. Logs into Dice.com
4. Searches for your specified jobs
5. Extracts job information from each page
6. Provides real-time progress updates
7. Saves everything to an Excel file
8. Closes the browser

## Customization Options

### Run Without GUI (Command Line)
If you prefer to hardcode values and run without the GUI, you can modify the script to skip the GUI initialization.

### Scrape All Pages
In the GUI, leave the "Max Pages" field empty or enter 0 to scrape all available pages (be careful with rate limiting).

### Change Browser
To use Firefox instead of Chrome, replace the Chrome setup with:
```python
from selenium.webdriver.firefox.service import Service
from webdriver_manager.firefox import GeckoDriverManager

self.driver = webdriver.Firefox(
    service=Service(GeckoDriverManager().install())
)
```

## Troubleshooting

### GUI doesn't appear
- Make sure tkinter is installed (it comes with Python by default)
- On Linux, you may need to install: `sudo apt-get install python3-tk`
- On macOS with Homebrew Python: `brew install python-tk`

### "Login failed" error
- Double-check your email and password in the GUI
- Dice may have changed their login page structure - update selectors if needed
- Uncheck "headless mode" to see what's happening in the browser

### "ChromeDriver not found" error
- The script should auto-download ChromeDriver via webdriver-manager
- Make sure you have internet connection
- Ensure Chrome browser is installed

### "No jobs found" error
- Try different search keywords in the GUI
- Make sure the location is valid
- Check if Dice's HTML structure has changed (may need to update CSS selectors)
- Watch the browser (disable headless mode) to see what's happening

### Captcha or Bot Detection
- Dice may detect automation. Try:
  - Running with browser visible (uncheck headless mode)
  - Running slower (increase sleep times in code)
  - Using different user agents
  - Taking breaks between scraping sessions

### Progress bar stuck
- Be patient - some pages take time to load
- If stuck for >2 minutes, click "Stop" and restart
- Try disabling headless mode to see what's happening

## Important Notes

⚠️ **Web Scraping Ethics:**
- Use responsibly and respect Dice's Terms of Service
- Don't overload their servers - use reasonable delays
- Consider using Dice's official API if available
- This is for personal use and learning purposes

⚠️ **Rate Limiting:**
- The script includes delays to avoid overwhelming the server
- If you get blocked, wait before trying again
- Consider scraping during off-peak hours

⚠️ **Maintenance:**
- Websites change frequently
- You may need to update CSS selectors if Dice updates their site
- Use browser DevTools to inspect elements and find new selectors

## Selectors Reference

If Dice updates their site, you may need to update these CSS selectors:

```python
Email field: By.ID, "email"
Password field: By.ID, "password"
Keyword search: By.ID, "typeaheadInput"
Location search: By.ID, "google-location-search"
Job cards: By.CSS_SELECTOR, "div[data-cy='card']"
Job title link: By.CSS_SELECTOR, "a[data-cy='card-title-link']"
Company name: By.CSS_SELECTOR, "a[data-cy='search-result-company-name']"
```

## License

This project is for educational purposes. Use at your own risk and ensure compliance with Dice.com's Terms of Service.

## Contributing

Feel free to fork, modify, and improve this script!

## Support

If you encounter issues:
1. Check that all dependencies are installed
2. Verify your credentials are correct
3. Try running with browser visible to debug
4. Check Dice.com hasn't changed their site structure