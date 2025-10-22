# Python Generic Web Scraper

This project is a [Python-based] web scraper that collects publicly available data and exports clean .xlsx spreadsheet files.

**Features**
- Customizable target URLs (edit in `scraper.py`)
- Scrapes tables, lists, or product/catalog pages
- Cleans, deduplicates, and structures data
- Outputs as Excel (`.xlsx`)

## Usage

1. Install dependencies:

    ```
    pip install -r requirements.txt
    ```

2. Edit `scraper.py` to specify your target URLs & selectors.
3. Run the script:

    ```
    python scraper.py
    ```

4. Find your results in `firms_scraped_clean.xlsx`.

**Note:**  
- Created for demo/educational use. Please comply with target website policies and scraping laws.

