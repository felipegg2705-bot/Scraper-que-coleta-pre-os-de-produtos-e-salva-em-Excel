# 🚀 Price Scraper — Automated Product Price Collector

A powerful and lightweight Python tool that automatically collects product data from websites and exports it into a well-structured Excel spreadsheet.

---

## 📌 Overview

**Price Scraper** is designed for developers, analysts, and e-commerce professionals who want to monitor product prices efficiently.

With minimal setup, you can track multiple product pages and generate organized reports in seconds.

---

## ⚙️ Features

* 🔍 Scrapes product data from web pages:

  * Product name
  * Price
  * Availability
  * Rating

* 📊 Generates a clean Excel report with:

  * Styled formatting
  * Color-coded data
  * Automatic summaries

* 📈 Built-in analytics:

  * Average price
  * Cheapest product
  * Most expensive product

* ⚡ Easy to use and fully customizable

* 🕒 Ready for automation (cron jobs / task scheduler)

---

## 🛠️ Tech Stack

* **Python 3.10+**
* **requests** — HTTP requests
* **BeautifulSoup4** — HTML parsing
* **lxml** — Fast parser
* **openpyxl** — Excel file creation

---

## 📦 Installation

### 1. Clone the repository

```bash
git clone https://github.com/your-username/price-scraper.git
cd price-scraper
```

### 2. Install dependencies

```bash
pip install -r requirements.txt
```

---

## ▶️ Usage

### 1. Add product URLs

Open `scraper.py` and update the list:

```python
URLS_TO_MONITOR = [
    "https://your-store.com/product-1",
    "https://your-store.com/product-2",
]
```

### 2. Run the script

```bash
python scraper.py
```

---

## 📁 Output

After execution, an Excel file will be generated:

📄 **`product_prices.xlsx`**

### Included columns:

| Column       | Description                |
| ------------ | -------------------------- |
| Product      | Full product name          |
| Price        | Price in original currency |
| Availability | In stock / Out of stock    |
| Rating       | Star rating (1–5)          |
| URL          | Original product page      |
| Date         | Collection timestamp       |

---

## 💡 Use Cases

* 🛒 Competitor price monitoring
* 📉 Price tracking over time
* 📊 Business intelligence reports
* 🧠 Data analysis for decision making

---

## 🔄 Automation (Optional)

You can automate execution using:

* **Windows Task Scheduler**
* **Linux/macOS cron jobs**

Example (cron):

```bash
0 9 * * * python /path/to/scraper.py
```

---

## ⚠️ Disclaimer

This tool is intended for educational and personal use.
Make sure to respect each website’s **Terms of Service** and **robots.txt** policies before scraping.

---

## 👨‍💻 Author

Developed by Felipe Gabriel

---

## ⭐ Contributing

Contributions are welcome!

1. Fork the project
2. Create your feature branch
3. Commit your changes
4. Push to the branch
5. Open a Pull Request

---

## 📄 License

This project is licensed under the **MIT License**.
