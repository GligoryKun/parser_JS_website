# Wildberries Product Scraper (Selenium)

##  Description
Python-based web scraper for collecting product data from a dynamic e-commerce website (Wildberries).

The scraper uses **Selenium WebDriver** to handle JavaScript-rendered content, perform infinite scrolling, wait for elements, and bypass basic anti-bot mechanisms.

Collected data is exported to multiple formats for further processing.

---
(Data in Russian language)

## Technologies
- Python 3.10+
- Selenium
- WebDriver Manager
- OpenPyXL
- CSV / JSON
- Logging

---

## Data Collected
- Product name
- Discount
- Price
- Brand
- Rating
- Product link

---

##  Features
- JavaScript-rendered pages support
- Infinite scroll implementation
- Explicit waits (WebDriverWait)
- Error handling and logging
- Data export to **Excel**, **CSV**, and **JSON**
- Headless browser mode
- Desktop notifications on completion

![SCREENSHOT](csv_data.png)
![SCREENSHOT](excel_data.png)
![SCREENSHOT](json_data.png)

---

##  How to Run

```bash
pip install -r requirements.txt
python main.py



