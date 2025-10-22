import os
import re
import time
import random
from urllib.parse import urljoin

import requests
import pandas as pd
from bs4 import BeautifulSoup
import urllib3

KURZY_BASE = "https://rejstrik-firem.kurzy.cz/"
INPUT_FILES = ["blank1.xlsx", "blank2.xlsx"]  
OUTPUT_FILE = "firms_scraped_clean.xlsx"       
USER_AGENTS = [
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/128.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 13_6) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/17.6 Safari/605.1.15",
    "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/127.0.0.0 Safari/537.36",
]
HEADERS_BASE = {"Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8"}
PSC_RE = re.compile(r"\b\d{3}\s?\d{2}\b")   


MIN_DELAY = 3.5
MAX_DELAY = 6.5
LONG_BREAK_EVERY = 10
LONG_BREAK_MIN = 8
LONG_BREAK_MAX = 14


urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)


def find_column(df, names):
    cols = list(df.columns)
    upper_cols = [str(c).strip().upper() for c in cols]
    names_up = [n.upper() for n in names]
    for i, cu in enumerate(upper_cols):
        if cu in names_up:
            return cols[i]
    return None


def read_input_preserve_order(files):
    rows = []
    for path in files:
        if not os.path.exists(path):
            print("WARNING: input file missing:", path)
            continue
        xl = pd.ExcelFile(path)
        for sheet in xl.sheet_names:
            df = pd.read_excel(path, sheet_name=sheet, dtype=str)
            ico_col = find_column(df, ["IČ", "IČO", "ICO"])
            name_col = find_column(df, ["Firma", "FIRMA", "NÁZEV", "NAZEV", "Name"])
            if not ico_col:
                continue
            if not name_col:
                df["__AutoName__"] = ""
                name_col = "__AutoName__"
            for _, r in df.iterrows():
                original_name = "" if pd.isna(r.get(name_col)) else str(r.get(name_col))
                input_ico_raw = "" if pd.isna(r.get(ico_col)) else str(r.get(ico_col))
                digits = re.sub(r"\D", "", input_ico_raw)
                if digits == "":
                    status = "blank"
                    clean_ico = ""
                else:
                    padded = digits.zfill(8)
                    if len(padded) != 8:
                        status = "invalid_length"
                        clean_ico = digits
                    else:
                        status = "ok"
                        clean_ico = padded
                rows.append({
                    "original_name": original_name,
                    "input_ico": input_ico_raw,
                    "clean_ico": clean_ico,
                    "status": status
                })
    return rows


def polite_sleep(i):
    time.sleep(random.uniform(MIN_DELAY, MAX_DELAY))
    if i % LONG_BREAK_EVERY == 0:
        tb = random.uniform(LONG_BREAK_MIN, LONG_BREAK_MAX)
        print(f"    -> long break {tb:.1f}s")
        time.sleep(tb)


def fetch_html_for_ico(ico_clean):
    if not ico_clean or not ico_clean.isdigit() or len(ico_clean) != 8:
        return None, "Invalid IČO"
    url = urljoin(KURZY_BASE, f"{ico_clean}/")
    headers = HEADERS_BASE.copy()
    headers["User-Agent"] = random.choice(USER_AGENTS)
    headers["Referer"] = KURZY_BASE
    try:
        r = requests.get(url, headers=headers, timeout=25, verify=False)
        r.raise_for_status()
        return r.text, None
    except requests.exceptions.HTTPError as e:
        code = getattr(e.response, "status_code", None)
        if code == 404:
            return None, "404 Not Found"
        return None, f"HTTP {code}"
    except Exception as e:
        return None, f"Network Error: {e}"


def grab_label_fallback(text, label):
    m = re.search(rf"{label}\s*:\s*(.+?)(?=\s+[A-ZÁČĎÉĚÍŇÓŘŠŤÚŮÝŽ]{{2,}}[^:]*:|$)", text, re.I)
    return m.group(1).strip() if m else ""


def get_full_address_dom_first(soup, text_fallback):
    label = soup.find(lambda t: t.name in ["td", "div", "strong", "b"] and re.fullmatch(r"\s*ADRESA\s*:\s*", t.get_text(" ", strip=True), re.I))
    if label:
        parent = label.find_parent("tr") or label.parent
        if parent:
            tds = parent.find_all("td")
            for i, td in enumerate(tds):
                if "ADRESA" in td.get_text(" ", strip=True).upper():
                    if i + 1 < len(tds):
                        return tds[i + 1].get_text(" ", strip=True)
    return grab_label_fallback(text_fallback, "ADRESA")


def split_cz_address(one_line):
    if not one_line:
        return "", "", "", ""
    s = re.sub(r"\s+", " ", one_line.strip()).rstrip(",").strip()
    parts = [p.strip() for p in s.split(",") if p.strip()]
    street, district, psc, city = "", "", "", ""
    if len(parts) >= 3:
        street = parts[0]
        district = parts[1]
        tail = parts[2]
    elif len(parts) == 2:
        street = parts[0]
        tail = parts[1]
    else:
        tail = s
    m = PSC_RE.search(tail)
    if m:
        psc = m.group(0)
        city = tail.replace(psc, "").strip().strip(",")
        if not city and len(parts) >= 2:
            city = parts[-1]
    else:
        if len(parts) == 2:
            city = parts[1]
        elif len(parts) >= 3:
            city = parts[2]
        else:
            city = tail
    return street.strip(), district.strip(), psc.strip(), city.strip().strip(",")


def find_contacts_table(soup):
    h = soup.find(lambda tag: tag.name in ["h2", "h3", "h4"] and "Kontakty v katalogu Živéfirmy" in tag.get_text())
    if h:
        return h.find_next("table")
    tables = soup.find_all("table")
    for t in tables:
        if "TELEFON" in t.get_text(" ", strip=True).upper():
            return t
    return None


def extract_phone_from_contacts(table):
    if not table:
        return ""
    for tr in table.find_all("tr"):
        tds = tr.find_all(["td", "th"])
        if len(tds) >= 2:
            label = tds[0].get_text(" ", strip=True).upper().replace(":", "")
            if label == "TELEFON":
                return tds[1].get_text(" ", strip=True)
    return ""


def scrape_entry(entry):
    out = {
        "ICO": entry["clean_ico"] if entry["clean_ico"] else "",
        "Original Name": entry["original_name"] if entry["original_name"] else "",
        "Adress": "",
        "District": "",
        "PSC": "",
        "City": "",
        "Contact": ""
    }
    if entry["status"] != "ok":
        if entry["status"] == "invalid_length" and entry["clean_ico"]:
            out["ICO"] = entry["clean_ico"]
        return out
    html, err = fetch_html_for_ico(entry["clean_ico"])
    if not html:
        return out
    soup = BeautifulSoup(html, "lxml")
    text = soup.get_text(" ", strip=True)
    address_full = get_full_address_dom_first(soup, text)
    street, district, psc, city = split_cz_address(address_full)
    contacts_table = find_contacts_table(soup)
    phone = extract_phone_from_contacts(contacts_table)
    out["Adress"] = street
    out["District"] = district
    out["PSC"] = psc
    out["City"] = city
    out["Contact"] = phone
    return out


def main():
    print("Reading input files and preserving order...")
    entries = read_input_preserve_order(INPUT_FILES)
    total = len(entries)
    if total == 0:
        print("No entries found in input files. Exiting.")
        return

    print(f"Scraping ALL {total} entries...")

    results = []
    for i, e in enumerate(entries, start=1):
        print(f"[{i}/{len(entries)}] ICO='{e['input_ico']}' status={e['status']} -> clean='{e['clean_ico']}'")
        row = scrape_entry(e)
        results.append(row)
        polite_sleep(i)

    df = pd.DataFrame(results, columns=["ICO", "Original Name", "Adress", "District", "PSC", "City", "Contact"])
    df.to_excel(OUTPUT_FILE, index=False, engine="openpyxl")
    print("Wrote:", OUTPUT_FILE)


if __name__ == "__main__":
    main()
