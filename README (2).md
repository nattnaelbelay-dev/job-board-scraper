# Job Board Scraper with Selenium (Python)

A Python tool that opens a real Chrome browser, collects job listings from a job board,
and delivers a **clean, customer-ready Excel report** with summaries and charts.

Demo site: [Real Python Fake Jobs](https://realpython.github.io/fake-jobs/) (a practice site made for scraping).

## What the customer gets

One Excel file (`job_report.xlsx`) with 4 sheets:

| Sheet | What it shows |
|---|---|
| **Summary** | Total jobs, unique companies, unique locations, oldest/newest posting, most common job title, number of jobs that mention Python |
| **Jobs** | Every job: title, company, location, date posted, clickable **Apply link**. Filter buttons on every column |
| **By Job Title** | Top 10 job titles + bar chart |
| **By Region** | Number of jobs per region + bar chart |

A screenshot of the scraped page (`website_screenshot.png`) is also saved as proof.

## Features

- Real browser automation with **Selenium** (works on pages that need JavaScript, clicks or waiting)
- Smart waiting: the script waits until the page is loaded before reading it
- Optional **keyword filter** (e.g. only "engineer" jobs)
- Duplicate removal and date cleaning with **Pandas**
- Professional Excel formatting with **openpyxl** (colored headers, frozen header row, auto column width, charts)
- Runs in the background (headless) or visible, so you can watch it work

## Tech stack

Python 3.10+ · Selenium · Pandas · openpyxl · Google Chrome

## How to run

1. Install [Google Chrome](https://www.google.com/chrome/) and Python.
2. Install the libraries:
   ```bash
   pip install -r requirements.txt
   ```
3. Run:
   ```bash
   python job_scraper.py
   ```

Settings are at the top of `job_scraper.py`:

```python
URL = "https://realpython.github.io/fake-jobs/"
KEYWORD = ""          # example: "engineer". Empty = all jobs
SHOW_BROWSER = False  # True = watch Chrome work
OUTPUT_FILE = "job_report.xlsx"
```

## Sample output

**Summary sheet**

![Summary sheet](summary.PNG)

**Jobs sheet**

![Jobs sheet](jobs.PNG)

**Top 10 job titles**

![Top 10 job titles](by-job-title.PNG)

**Jobs per region**

![Jobs per region](<by Region.PNG>)

## Adapting it for your project

The workflow is the same for most job, real-estate or directory websites:
open the page, wait for it to load, read each listing, clean the data, export a report.
For a new website only the `URL` and the CSS selectors in STEP 3 need to change.
Extra steps such as clicking "Load more", scrolling, typing in a search box or
moving to the next page can be added with Selenium (`click()`, `send_keys()`, scrolling).

## Note

Only scrape websites that allow it. This demo uses a practice site made for that purpose.
