# Job Board Scraper (Selenium)
# Flow: open browser -> wait for page -> read every job -> clean -> Excel report

import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Font, PatternFill

# ---------- SETTINGS (change these) ----------
URL = "https://realpython.github.io/fake-jobs/"
KEYWORD = ""          # example: "engineer". Leave empty "" to get ALL jobs.
SHOW_BROWSER = False  # True = you can watch Chrome work. False = runs in background.
OUTPUT_FILE = "job_report.xlsx"
# ---------------------------------------------

# STEP 1: Open the browser (this is the robot that clicks and reads for us)
options = Options()
options.add_argument("--window-size=1280,1600")   # bigger window = better screenshot
if not SHOW_BROWSER:
    options.add_argument("--headless=new")
driver = webdriver.Chrome(options=options)

jobs = []   # empty box for the jobs we find

try:
    # STEP 2: Go to the website and WAIT until the job cards are on the page
    driver.get(URL)
    WebDriverWait(driver, 15).until(
        EC.presence_of_element_located((By.CSS_SELECTOR, "div.card-content"))
    )
    driver.save_screenshot("website_screenshot.png")   # proof for the customer

    # STEP 3: Read every job card
    cards = driver.find_elements(By.CSS_SELECTOR, "div.card-content")
    print("Job cards found:", len(cards))

    for card in cards:
        jobs.append({
            "title": card.find_element(By.CSS_SELECTOR, "h2.title").text,
            "company": card.find_element(By.CSS_SELECTOR, "h3.company").text,
            "location": card.find_element(By.CSS_SELECTOR, "p.location").text,
            "date_posted": card.find_element(By.TAG_NAME, "time").text,
            "apply_link": card.find_element(By.LINK_TEXT, "Apply").get_attribute("href"),
        })
finally:
    driver.quit()   # always close the browser, even if there was an error

# STEP 4: Put jobs in a table and clean it
df = pd.DataFrame(jobs)
df["date_posted"] = pd.to_datetime(df["date_posted"])
df["region"] = df["location"].str.split(", ").str[-1]   # "Stewartbury, AA" -> "AA"
df = df.drop_duplicates(subset="apply_link")

if KEYWORD:                                              # optional filter
    df = df[df["title"].str.contains(KEYWORD, case=False)]
if df.empty:
    raise SystemExit("No jobs found. Try a different KEYWORD.")

# STEP 5: Make the small summary tables the customer will read first
summary = pd.DataFrame({
    "Metric": ["Total jobs", "Unique companies", "Unique locations",
               "Oldest posting", "Newest posting", "Most common job title",
               "Jobs that mention Python"],
    "Value": [len(df), df["company"].nunique(), df["location"].nunique(),
              df["date_posted"].min().strftime("%Y-%m-%d"),
              df["date_posted"].max().strftime("%Y-%m-%d"),
              df["title"].mode()[0],
              int(df["title"].str.contains("python", case=False).sum())],
})
by_title = df["title"].value_counts().head(10).reset_index()
by_title.columns = ["Job title", "Number of jobs"]
by_region = df["region"].value_counts().reset_index()
by_region.columns = ["Region code", "Number of jobs"]

jobs_table = df[["title", "company", "location", "date_posted", "apply_link"]].copy()
jobs_table["date_posted"] = jobs_table["date_posted"].dt.date
jobs_table.columns = ["Job title", "Company", "Location", "Date posted", "Apply link"]

# STEP 6: Write the Excel file (one sheet per table)
with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
    summary.to_excel(writer, sheet_name="Summary", index=False)
    jobs_table.to_excel(writer, sheet_name="Jobs", index=False)
    by_title.to_excel(writer, sheet_name="By Job Title", index=False)
    by_region.to_excel(writer, sheet_name="By Region", index=False)
    workbook = writer.book

    # make every sheet look professional
    for sheet in workbook.worksheets:
        for cell in sheet[1]:                                   # header row
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="1F4E78")
        sheet.freeze_panes = "A2"                               # header stays visible
        for column in sheet.columns:                            # fit column width
            longest = max(len(str(c.value or "")) for c in column)
            sheet.column_dimensions[column[0].column_letter].width = min(longest + 5, 60)

    # filter buttons + clickable links on the Jobs sheet
    jobs_sheet = workbook["Jobs"]
    jobs_sheet.auto_filter.ref = jobs_sheet.dimensions
    for row in jobs_sheet.iter_rows(min_row=2, min_col=5, max_col=5):
        for cell in row:
            cell.hyperlink = cell.value
            cell.style = "Hyperlink"

    # a bar chart on each "By ..." sheet
    for name, title, horizontal in [("By Job Title", "Top 10 job titles", True),
                                    ("By Region", "Jobs per region", False)]:
        sheet = workbook[name]
        last = sheet.max_row
        chart = BarChart()
        chart.type = "bar" if horizontal else "col"   # horizontal bars = easy to read long titles
        chart.title = title
        chart.legend = None
        chart.x_axis.delete = False                   # show the names
        chart.y_axis.delete = False 
        chart.y_axis.scaling.min = 0                  # show the numbers
        chart.add_data(Reference(sheet, min_col=2, min_row=1, max_row=last), titles_from_data=True)
        chart.set_categories(Reference(sheet, min_col=1, min_row=2, max_row=last))
        chart.series[0].graphicalProperties.solidFill = "1F4E78"   # one clean color
        if horizontal:
            chart.x_axis.scaling.orientation = "maxMin"            # biggest at the top
            chart.y_axis.crosses = "max"                           # numbers go to the bottom
            chart.y_axis.majorUnit = 1                             # whole numbers only (1, 2, 3)
        chart.width, chart.height = 18, 9
        sheet.add_chart(chart, "D2")

print(f"Done! {len(df)} jobs saved to {OUTPUT_FILE}")
