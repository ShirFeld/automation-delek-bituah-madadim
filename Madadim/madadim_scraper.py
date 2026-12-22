import os
import random
import time
from datetime import datetime, time as dt_time

import requests
from bs4 import BeautifulSoup
from selenium import webdriver
from selenium.webdriver.common.action_chains import ActionChains
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.chrome.options import Options
from selenium.common.exceptions import TimeoutException

import sys
sys.path.append(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import config

class MadadimScraper:
    def __init__(self):
        # קודי המדדים מאתר הלמ"ס
        self.cbs_indicators = {
            "מחירים לצרכן": "120010",
            "תשומה בבניה": "200010", 
            "תשומה בסלילה": "240010",
            "תשומה בחקלאות": "260010",
            "מחירים סיטונאיים(תפוקות בתעשיה)": "170010",
            "רכב פרטי ואחזקתו": "121360",
            "ביטוח רכב": "140720",
            "דלק ושמנים": "140690",
            "תיקונים וחלפים לרכב": "140725",
            "תשומה באוטובוסים": "440010",
            "תשומה בבניה למסחר ולמשרדים": "800010"
        }
        self.vehicle_price_line = "מחיר רכב : 116.7000"
        self.vehicle_price_before = "רכב פרטי ואחזקתו"

        self.cbs_api_url = config.CBS_API_URL
        self.bls_url = config.BLS_URL
        self.us_inflation_cpi_url = getattr(
            config,
            "US_INFLATION_CPI_URL",
            "https://www.usinflationcalculator.com/inflation/"
            "consumer-price-index-and-annual-percent-changes-from-1913-to-2008/",
        )
        self.cbs_api_headers = {
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
            "Accept": "application/json",
        }
        
        # נתיב יעד לקבצים - משתמש בנתיב מקובץ הקונפיג
        self.target_path = config.MADADIM_OUTPUT_PATH
        
        # הגדרות selenium
        self.driver = None
        self.wait = None
        self._driver_error = None
    

    def get_previous_period(self):
        """מחזיר (year, month) של החודש הקודם לפי לוגיקת 15 בחודש / 18:30"""
        today = datetime.today()
        current_time = today.time()

        if today.month == 1:
            prev_month = 12
            prev_year = today.year - 1
        else:
            prev_month = today.month - 1
            prev_year = today.year

        if today.day <= 15 and current_time < dt_time(18, 30):
            prev_month -= 1
            if prev_month == 0:
                prev_month = 12
                prev_year -= 1

        return prev_year, prev_month

    def get_previous_month_filename(self):
        """חישוב שם הקובץ לפי החודש הקודם"""
        prev_year, prev_month = self.get_previous_period()
        month_str = f"{prev_month:02d}"
        year_str = f"{prev_year % 100:02d}"
        return f"madadim{month_str}{year_str}.txt"

    
    def get_file_path(self):
        """קבלת נתיב מלא לקובץ"""
        filename = self.get_previous_month_filename()
        return os.path.join(self.target_path, filename)
    
    def create_data_file(self):
        """יצירת קובץ הנתונים עם המבנה הבסיסי"""
        file_path = self.get_file_path()
        
        # וידוא שהתיקייה קיימת
        os.makedirs(self.target_path, exist_ok=True)
        
        with open(file_path, 'w', encoding='utf-8') as f:
            f.write(f"מדדים לחודש קודם - {self.get_previous_month_filename()[7:9]}/{self.get_previous_month_filename()[9:11]}\n")
            f.write("=" * 50 + "\n\n")
            
            # כתיבת כותרות המדדים מ-CBS
            f.write("מדדים מאתר הלמ\"ס:\n")
            f.write("-" * 20 + "\n")
            for indicator_name, code in self.cbs_indicators.items():
                if indicator_name == self.vehicle_price_before:
                    f.write(f"{self.vehicle_price_line}\n")
                f.write(f"{indicator_name} ({code}): \n")
            
            f.write("\nמדד מאתר BLS:\n")
            f.write("-" * 15 + "\n")
            f.write("Consumer Price Index (CUUR0000SA0): \n")
        
        print(f"Created file: {file_path}")
        return file_path
    
    def setup_driver(self):
        """הגדרת דפדפן Chrome עם הגנות מרביות. מחזיר True בהצלחה."""
        self._driver_error = None
        options = Options()
        
        # הגדרות אנטי-זיהוי מתקדמות
        options.add_argument('--no-sandbox')
        options.add_argument('--disable-dev-shm-usage')
        options.add_argument('--disable-blink-features=AutomationControlled')
        options.add_experimental_option("excludeSwitches", ["enable-automation"])
        options.add_experimental_option('useAutomationExtension', False)
        
        # הגנות נוספות
        options.add_argument('--disable-extensions-file-access-check')
        options.add_argument('--disable-extensions-http-throttling')
        options.add_argument('--disable-background-networking')
        options.add_argument('--disable-sync')
        options.add_argument('--disable-default-apps')
        
        # user agent מציאותי
        options.add_argument('--user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36')
        
        # הגדרות נוספות לייצוב
        options.add_argument('--disable-background-timer-throttling')
        options.add_argument('--disable-backgrounding-occluded-windows')
        options.add_argument('--disable-renderer-backgrounding')
        options.add_argument('--disable-features=TranslateUI')
        options.add_argument('--disable-ipc-flooding-protection')
        
        # השבתת crash reporting שיכול לגרום לסגירה
        options.add_argument('--disable-crash-reporter')
        options.add_argument('--disable-in-process-stack-traces')
        
        try:
            print("Creating Chrome driver...")
            self.driver = webdriver.Chrome(options=options)
            print("OK: Chrome driver created")
            print("OK: Chrome driver created")
            
            # הסרת כל המאפיינים שמסגירים אוטומציה - גרסה מתקדמת
            stealth_js = """
        // הסתרת webdriver
        Object.defineProperty(navigator, 'webdriver', {get: () => undefined});
        
        // הוספת plugins מזויפים מציאותיים
        Object.defineProperty(navigator, 'plugins', {
            get: () => [
                {name: 'Chrome PDF Plugin', description: 'Portable Document Format', filename: 'internal-pdf-viewer'},
                {name: 'Chromium PDF Plugin', description: 'Portable Document Format', filename: 'mhjfbmdgcfjbbpaeojofohoefgiehjai'},
                {name: 'Microsoft Edge PDF Plugin', description: 'Portable Document Format', filename: 'pdfium.dll'},
                {name: 'WebKit built-in PDF', description: 'Portable Document Format', filename: 'webkit-pdf'}
            ]
        });
        
        // שפות
        Object.defineProperty(navigator, 'languages', {get: () => ['he-IL', 'he', 'en-US', 'en']});
        Object.defineProperty(navigator, 'language', {get: () => 'he-IL'});
        
        // chrome object מתקדם
        window.chrome = {
            runtime: {
                onConnect: null,
                onMessage: null
            },
            loadTimes: function() {
                return {
                    commitLoadTime: Date.now() - Math.random() * 1000,
                    connectionInfo: 'h2',
                    finishDocumentLoadTime: Date.now() + Math.random() * 1000,
                    finishLoadTime: Date.now() + Math.random() * 1000,
                    firstPaintAfterLoadTime: 0,
                    firstPaintTime: Date.now() + Math.random() * 1000,
                    navigationType: 'Other',
                    npnNegotiatedProtocol: 'h2',
                    requestTime: Date.now() - Math.random() * 2000,
                    startLoadTime: Date.now() - Math.random() * 1000,
                    wasAlternateProtocolAvailable: false,
                    wasFetchedViaSpdy: true,
                    wasNpnNegotiated: true
                };
            }
        };
        
        // הרשאות
        Object.defineProperty(navigator, 'permissions', {
            get: () => ({
                query: () => Promise.resolve({state: 'granted'})
            })
        });
        
        // הסתרת מאפיינים של selenium
        delete navigator.__proto__.webdriver;
        
        // הוספת מאפיינים של דפדפן אמיתי
        Object.defineProperty(navigator, 'hardwareConcurrency', {get: () => 8});
        Object.defineProperty(navigator, 'deviceMemory', {get: () => 8});
        Object.defineProperty(navigator, 'maxTouchPoints', {get: () => 0});
        
        // החלפת setTimeout להיראות יותר טבעי
        const originalSetTimeout = window.setTimeout;
        window.setTimeout = function(callback, delay) {
            return originalSetTimeout(callback, delay + Math.random() * 50);
        };
            """
            self.driver.execute_script(stealth_js)
            print("OK: Anti-detection protections enabled")
            
            # הגדרת חלון
            self.driver.set_window_size(1936, 1048)  # גודל ספציפי שעבד
            print("OK: Window size set")
            
            self.wait = WebDriverWait(self.driver, 20)  # זמן המתנה ארוך יותר
            print("OK: WebDriverWait configured")
            
            print("OK: Chrome driver ready")
            return True
            
        except Exception as e:
            self._driver_error = str(e)
            print(f"ERROR: Browser setup failed: {e}")
            self.driver = None
            self.wait = None
            return False
        
    def close_driver(self):
        """סגירת הדפדפן"""
        if self.driver:
            self.driver.quit()
            self.driver = None
            self.wait = None

    def get_previous_month_number(self):
        """קבלת מספר החודש הקודם"""
        _, prev_month = self.get_previous_period()
        return prev_month

    def _format_cbs_value(self, value):
        """המרת ערך המדד למחרוזת בלי עיגול נוסף"""
        if value is None:
            return None
        if isinstance(value, float):
            return format(value, '.10f').rstrip('0').rstrip('.')
        return str(value)

    def scrape_cbs_indicator(self, indicator_name, indicator_code):
        """שליפת מדד בודד מ-API הלמ"ס"""
        target_year, target_month = self.get_previous_period()
        period = f"{target_month:02d}-{target_year}"
        params = {
            "id": indicator_code,
            "format": "json",
            "download": "false",
            "startPeriod": period,
            "endPeriod": period,
        }
        print(f"Fetching index: {indicator_name} (code: {indicator_code}) for {period}")
        try:
            response = requests.get(
                self.cbs_api_url,
                params=params,
                headers=self.cbs_api_headers,
                timeout=30,
            )
            response.raise_for_status()
            data = response.json()
        except Exception as e:
            print(f"ERROR: CBS API call failed for index {indicator_name}: {e}")
            return None

        month_blocks = data.get("month") or []
        dates = []
        for block in month_blocks:
            dates.extend(block.get("date") or [])

        matching = next(
            (
                item for item in dates
                if item.get("year") == target_year and item.get("month") == target_month
            ),
            None,
        )
        if not matching:
            print(f"ERROR: No value for {period} in index {indicator_name}")
            return None

        curr_base = matching.get("currBase") or {}
        value = curr_base.get("value")
        if value is None:
            print(f"ERROR: No currBase.value for index {indicator_name} in {period}")
            return None

        formatted = self._format_cbs_value(value)
        print(f"OK: Index {indicator_name} for {period}: '{formatted}'")
        return formatted

    def missing_cbs_indicators(self, cbs_values):
        """שמות מדדי הלמ\"ס שאין להם ערך לשליפה הנוכחית"""
        values = cbs_values or {}
        return [name for name in self.cbs_indicators if not values.get(name)]

    def save_complete_cbs_file(self, cbs_values, bls_value=None):
        """
        יוצר/מעדכן את קובץ ה-TXT רק אם כל 11 מדדי הלמ\"ס וגם BLS קיימים.
        מחזיר (נשמר, רשימת_חסרים).
        """
        missing = self.missing_cbs_indicators(cbs_values)
        if not bls_value:
            missing.append("Consumer Price Index (BLS)")
        if missing:
            print(
                f"ERROR: Missing {len(missing)} of {len(self.cbs_indicators) + 1} "
                f"indices - no file created: {', '.join(missing)}"
            )
            return False, missing

        self.create_data_file()
        self.update_data_file_with_values(cbs_values, bls_value)
        return True, []

    def scrape_all_cbs_indicators(self):
        """שליפת כל המדדים: למ\"ס דרך API, BLS דרך דפדפן"""
        results = {}
        bls_value = None

        for indicator_name, indicator_code in self.cbs_indicators.items():
            value = self.scrape_cbs_indicator(indicator_name, indicator_code)
            if value:
                results[indicator_name] = value

        missing = self.missing_cbs_indicators(results)
        if missing:
            print(
                f"WARNING: Missing CBS indices ({len(missing)}/{len(self.cbs_indicators)}) "
                f"- skipping BLS, not creating a file"
            )
            return results, None

        try:
            print("\nStarting BLS fetch...")
            if not self.setup_driver():
                err = self._driver_error or "Could not start Chrome"
                print(f"ERROR: Cannot fetch BLS: {err}")
            else:
                bls_value = self.scrape_bls_cpi()
                if bls_value:
                    print(f"OK: BLS value fetched: {bls_value}")
                else:
                    print("ERROR: Failed to fetch BLS value")

            if not bls_value:
                print("WARNING: BLS not updated / failed - trying US Inflation Calculator...")
                bls_value = self.scrape_us_inflation_cpi()
                if bls_value:
                    print(f"OK: CPI from fallback: {bls_value}")
                else:
                    print("ERROR: Fallback site also returned no CPI value")
        finally:
            self.close_driver()

        return results, bls_value


    def _act_like_human(self):
        """גלילה ותזוזת עכבר קלה כדי לעבור בדיקת בוטים ב-BLS"""
        if not self.driver:
            return
        try:
            dx = random.randint(8, 40)
            dy = random.randint(8, 30)
            ActionChains(self.driver).move_by_offset(dx, dy).pause(random.uniform(0.3, 0.8)).perform()
            ActionChains(self.driver).move_by_offset(-dx, -dy).perform()
        except Exception:
            pass
        try:
            self.driver.execute_script(f"window.scrollBy(0, {random.randint(120, 320)});")
            time.sleep(random.uniform(0.6, 1.4))
            self.driver.execute_script(f"window.scrollBy(0, -{random.randint(40, 120)});")
        except Exception:
            pass

    def _parse_cpi_number(self, text):
        """מחזיר מחרוזת ערך CPI או None אם זה לא מספר (אחוז / Avail / כוכבית)"""
        if not text:
            return None
        cleaned = text.strip().replace(",", "").replace("*", "")
        if not cleaned:
            return None
        lowered = cleaned.lower()
        if any(token in lowered for token in ("avail", "n/a", "na")):
            return None
        try:
            float(cleaned)
        except ValueError:
            return None
        return cleaned

    def _read_bls_month_value(self, prev_year, period):
        """קורא מהטבלה ב-BLS את ערך החודש היעד, אם כבר הופיע"""
        rows = self.driver.find_elements(By.CSS_SELECTOR, "table tr")
        for row in rows:
            cells = row.find_elements(By.TAG_NAME, "td")
            if len(cells) < 4:
                continue
            year_cell = cells[0].text.strip()
            period_cell = cells[1].text.strip()
            value_cell = cells[3].text.strip()
            if year_cell == str(prev_year) and period_cell == period:
                parsed = self._parse_cpi_number(value_cell)
                if parsed:
                    return parsed
        return None

    def scrape_bls_cpi(self):
        """שליפת CPI מאתר BLS: ממתין לנתון ועושה פעולות שנראות אנושיות."""
        timeout = getattr(config, "BLS_FETCH_TIMEOUT_SECONDS", 90)
        started = time.monotonic()
        prev_year, prev_month = self.get_previous_period()
        period = f"M{prev_month:02d}"

        try:
            try:
                self.driver.current_url
            except Exception:
                print("ERROR: Browser window was closed, opening a new one...")
                if not self.setup_driver():
                    return None

            print(f"Fetching CPI from BLS (waiting up to {timeout} seconds)...")
            self.driver.set_page_load_timeout(timeout)
            self.driver.set_script_timeout(timeout)

            try:
                self.driver.get(self.bls_url)
            except TimeoutException:
                print("WARNING: BLS page load timed out - continuing with what loaded")

            print(f"Looking for data for month: {period}, year: {prev_year}")
            while time.monotonic() - started < timeout:
                self._act_like_human()
                value = self._read_bls_month_value(prev_year, period)
                if value:
                    print(f"OK: CPI value fetched from BLS: '{value}'")
                    return value
                time.sleep(random.uniform(1.0, 2.0))

            print(f"ERROR: No value for {period}/{prev_year} on BLS within {timeout} seconds")
            return None

        except Exception as e:
            print(f"ERROR: BLS fetch failed: {e}")
            import traceback
            traceback.print_exc()
            return None

    def scrape_us_inflation_cpi(self):
        """גיבוי: ערך CPI (לא אחוז) מטבלת US Inflation Calculator לחודש היעד."""
        prev_year, prev_month = self.get_previous_period()
        html = None
        try:
            print(f"Fetching CPI from fallback: {self.us_inflation_cpi_url}")
            response = requests.get(
                self.us_inflation_cpi_url,
                timeout=30,
                headers={
                    "User-Agent": (
                        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                        "(KHTML, like Gecko) Chrome/129.0.0.0 Safari/537.36"
                    ),
                    "Accept-Language": "en-US,en;q=0.9",
                },
            )
            response.raise_for_status()
            html = response.text
        except Exception as e:
            print(f"WARNING: Fallback HTTP request failed: {e}")
            if self.driver:
                try:
                    self.driver.get(self.us_inflation_cpi_url)
                    time.sleep(3)
                    html = self.driver.page_source
                except Exception as selenium_err:
                    print(f"ERROR: Fallback via Selenium also failed: {selenium_err}")
                    return None
            else:
                return None

        soup = BeautifulSoup(html, "html.parser")
        year_text = str(prev_year)
        for table in soup.find_all("table"):
            for row in table.find_all("tr"):
                cells = [cell.get_text(" ", strip=True) for cell in row.find_all(["td", "th"])]
                if len(cells) <= prev_month:
                    continue
                if cells[0] != year_text:
                    continue
                parsed = self._parse_cpi_number(cells[prev_month])
                if parsed:
                    print(f"OK: Fallback CPI for {prev_month:02d}/{prev_year}: '{parsed}'")
                    return parsed
                print(f"ERROR: Fallback has no numeric value for {prev_month:02d}/{prev_year}: '{cells[prev_month]}'")
                return None

        print(f"ERROR: Row for {prev_year} not found in fallback table")
        return None
    
    def update_data_file_with_values(self, cbs_values, bls_value=None):
        """עדכון קובץ הנתונים עם הערכים שנשלפו"""
        file_path = self.get_file_path()
        
        print(f"Updating file: {file_path}")
        print(f"CBS values to update: {len(cbs_values) if cbs_values else 0}")
        
        # קריאת הקובץ הקיים
        with open(file_path, 'r', encoding='utf-8') as f:
            lines = f.readlines()
        
        # עדכון הערכים - עובדים ישירות על רשימת השורות
        for indicator_name, value in cbs_values.items():
            # חיפוש השורה עם השם והקוד
            pattern = f"{indicator_name} ({self.cbs_indicators[indicator_name]}): "
            print(f"Looking for pattern: '{pattern}' with value: {value}")
            
            for i, line in enumerate(lines):
                if line.startswith(pattern):
                    # החלפת השורה
                    lines[i] = f"{pattern}{value}\n"
                    print(f"OK: Updated line {i}: {indicator_name} = {value}")
                    break
            else:
                print(f"WARNING: Pattern not found: '{pattern}'")
        
        if bls_value:
            bls_pattern = "Consumer Price Index (CUUR0000SA0): "
            print(f"Looking for BLS pattern: '{bls_pattern}' with value: {bls_value}")
            
            for i, line in enumerate(lines):
                if line.startswith(bls_pattern):
                    lines[i] = f"{bls_pattern}{bls_value}\n"
                    print(f"OK: Updated line {i}: BLS = {bls_value}")
                    break
            else:
                print(f"WARNING: BLS pattern not found: '{bls_pattern}'")
        
        # כתיבה חזרה לקובץ
        with open(file_path, 'w', encoding='utf-8') as f:
            f.writelines(lines)
        
        print(f"OK: File updated successfully: {file_path}")

if __name__ == "__main__":
    scraper = MadadimScraper()
    print(f"Previous-month file name: {scraper.get_previous_month_filename()}")

    print("\nFetching all indices...")
    print(f"CBS indices: {len(scraper.cbs_indicators)}")

    cbs_results, bls_value = scraper.scrape_all_cbs_indicators()
    saved, missing = scraper.save_complete_cbs_file(cbs_results, bls_value)

    if saved:
        print(f"\nOK: Results summary:")
        print(f"CBS indices fetched: {len(cbs_results)}")
        for name, value in cbs_results.items():
            print(f"  - {name}: {value}")
        if bls_value:
            print(f"BLS index: {bls_value}")
    else:
        print("ERROR: No file created - not all indices are published yet")
        for name in missing:
            print(f"  - Missing: {name}")

    print("Done fetching all indices")
