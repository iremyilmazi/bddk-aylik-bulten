"""
BDDK Haftalik Bulten - Mevduat-Kamu Bankalari (Windows)

Selenium ile BDDK haftalik bulten indirmelerini yapar ve Excel COM ile
calisma kitaplarini formatlarini koruyarak tek XLSX dosyasinda birlestirir.
"""

from datetime import date, datetime, timedelta, timezone
from pathlib import Path
import argparse
import csv
import html
import io
import os
import shutil
import tempfile
import xml.etree.ElementTree as ET
from contextlib import contextmanager
from zipfile import ZipFile, BadZipFile
import re
import sys
import time
from selenium.webdriver.edge.service import Service

from bddk_project import WEEKLY_DEPOSIT_PUBLIC_DIR, WEEKLY_DEPOSIT_PUBLIC_FILE_NAME

URL = "https://www.bddk.org.tr/BultenHaftalik"
CLOSE_BROWSER_AT_END = True
DOWNLOAD_DIR = WEEKLY_DEPOSIT_PUBLIC_DIR
COMBINED_FILE_NAME = WEEKLY_DEPOSIT_PUBLIC_FILE_NAME

BILGI_ITEMS = [
    "Krediler",
    "Takipteki Alacaklar",
    "Menkul Değerler",
    "Mevduat",
    "Diğer Bilanço Kalemleri",
    "Bilanço Dışı İşlemler",
]

OUTPUT_NAMES = {
    ("Krediler", "TL"): "Krediler",
    ("Krediler", "USD"): "Krediler YP",
    ("Takipteki Alacaklar", "TL"): "Takipteki Alacaklar",
    ("Takipteki Alacaklar", "USD"): "Takipteki Alacaklar YP",
    ("Menkul Değerler", "TL"): "Menkul Değerler",
    ("Menkul Değerler", "USD"): "Menkul Değerler YP",
    ("Mevduat", "TL"): "Mevduat",
    ("Mevduat", "USD"): "Mevduat YP",
    ("Diğer Bilanço Kalemleri", "TL"): "Diğer Bilanço Kalemleri",
    ("Diğer Bilanço Kalemleri", "USD"): "Diğer Bilanço Kalemleri YP",
    ("Bilanço Dışı İşlemler", "TL"): "Bilanço Dışı İşlemler",
    ("Bilanço Dışı İşlemler", "USD"): "Bilanço Dışı İşlemler YP",
}

MONTHS_TR = {
    "ocak": 1,
    "subat": 2,
    "şubat": 2,
    "mart": 3,
    "nisan": 4,
    "mayis": 5,
    "mayıs": 5,
    "haziran": 6,
    "temmuz": 7,
    "agustos": 8,
    "ağustos": 8,
    "eylul": 9,
    "eylül": 9,
    "ekim": 10,
    "kasim": 11,
    "kasım": 11,
    "aralik": 12,
    "aralık": 12,
}


def load_dependencies():
    try:
        import win32com.client as win32
        from selenium import webdriver
        from selenium.common.exceptions import (
            StaleElementReferenceException,
            WebDriverException,
        )
        from selenium.webdriver.edge.options import Options
        from selenium.webdriver.common.by import By
        from selenium.webdriver.support import expected_conditions as EC
        from selenium.webdriver.support.ui import Select, WebDriverWait
    except ImportError as error:
        raise SystemExit(
            "Eksik Python bagimliligi var. run_bddk.cmd ile calistirin veya "
            "'pip install -r requirements.txt' komutunu uygulayin.\n"
            f"Ayrinti: {error}"
        ) from error

    return {
        "EC": EC,
        "By": By,
        "Options": Options,
        "Select": Select,
        "StaleElementReferenceException": StaleElementReferenceException,
        "WebDriverException": WebDriverException,
        "WebDriverWait": WebDriverWait,
        "webdriver": webdriver,
        "win32": win32,
    }


DEPS = None


def deps():
    global DEPS
    if DEPS is None:
        DEPS = load_dependencies()
    return DEPS


def ensure_runtime_folders():
    DOWNLOAD_DIR.mkdir(parents=True, exist_ok=True)


def build_driver(download_dir: Path):
    runtime = deps()
    edge_options = runtime["Options"]()
    prefs = {
        "download.default_directory": str(download_dir.resolve()),
        "download.prompt_for_download": False,
        "download.directory_upgrade": True,
        "safebrowsing.enabled": True,
    }
    edge_options.add_experimental_option("prefs", prefs)

    driver_path= Path(__file__).resolve().parent / "msedgedriver.exe"
    service= Service(executable_path=str(driver_path))

    driver = runtime["webdriver"].Edge(service=service,options=edge_options)
    driver.maximize_window()
    return driver


def wait_clickable(wait, xpath: str):
    runtime = deps()
    return wait.until(runtime["EC"].element_to_be_clickable((runtime["By"].XPATH, xpath)))


def click_xpath(wait, xpath: str, attempts: int = 5):
    runtime = deps()
    last_error = None
    driver = wait._driver

    for _ in range(attempts):
        try:
            element = wait_clickable(wait, xpath)
            try:
                element.click()
                return
            except (
                runtime["StaleElementReferenceException"],
                runtime["WebDriverException"],
            ) as error:
                last_error = error
                try:
                    driver.execute_script(
                        "arguments[0].scrollIntoView({block:'center'});", element
                    )
                    driver.execute_script("arguments[0].click();", element)
                    return
                except Exception as js_error:
                    last_error = js_error
                    time.sleep(0.7)
        except Exception as error:
            last_error = error
            time.sleep(0.7)

    raise last_error


def parse_donem_to_date(donem_text: str, year: int):
    match = re.search(r"([A-Za-zÇĞİÖŞÜçğıöşü]+)/\s*(\d{1,2})", donem_text)
    if not match:
        return None
    month_num = MONTHS_TR.get(match.group(1).strip().lower().replace("\u0307", ""))
    if not month_num:
        return None
    try:
        return date(year, month_num, int(match.group(2)))
    except ValueError:
        return None


def parse_heading_date(heading_text: str):
    match = re.search(
        r"Tarih:\s*(\d{1,2})\s+([A-Za-zÇĞİÖŞÜçğıöşü]+)\s+(\d{4})",
        heading_text,
    )
    if not match:
        return None
    month_num = MONTHS_TR.get(match.group(2).strip().lower().replace("\u0307", ""))
    if not month_num:
        return None
    try:
        return date(int(match.group(3)), month_num, int(match.group(1)))
    except ValueError:
        return None


CALENDAR_URL = "https://www.bddk.org.tr/Veri/Detay/71"
TURKEY_TZ = timezone(timedelta(hours=3))


def turkey_now():
    return datetime.now(TURKEY_TZ)


def parse_publication_calendar(rows):
    """Parse both HTML table rows and visible page text."""
    schedule = {}
    pattern = re.compile(
        r"Haftal[ıiİI]k\s+Bankac[ıiİI]l[ıiİI]k\s+Sekt[oö]r[uü]\s+Verileri\s+"
        r"(\d{1,2})\.?\s*Hafta\s+(\d{4})\s+"
        r"(\d{1,2}[./]\d{1,2}[./]\d{4})\s+(\d{1,2}[:.]\d{2})",
        re.I,
    )
    for row in rows:
        normalized = " ".join(row.split())
        for match in pattern.finditer(normalized):
            week, year = int(match[1]), int(match[2])
            if not 1 <= week <= 53:
                continue
            try:
                published = datetime.strptime(
                    f"{match[3].replace('/', '.')} {match[4].replace('.', ':')}",
                    "%d.%m.%Y %H:%M",
                ).replace(tzinfo=TURKEY_TZ)
            except ValueError:
                continue
            key = (year, week)
            schedule[key] = max(schedule.get(key, published), published)
    return schedule


def load_publication_calendar(driver):
    """Calendar is optional; the live bulletin is the safe fallback."""
    runtime = deps()
    def read_schedule(current_driver):
        rows = current_driver.find_elements(runtime["By"].CSS_SELECTOR, "tr")
        texts = [row.get_attribute("textContent") or "" for row in rows]
        bodies = current_driver.find_elements(runtime["By"].TAG_NAME, "body")
        texts.extend(body.get_attribute("innerText") or "" for body in bodies)
        schedule = parse_publication_calendar(texts)
        now = turkey_now()
        eligible = [published for published in schedule.values() if published <= now]
        if eligible and now - max(eligible) <= timedelta(days=21):
            return schedule
        return False

    try:
        driver.set_page_load_timeout(20)
        for url in (CALENDAR_URL, "https://www.bddk.gov.tr/Veri/Detay/71"):
            try:
                driver.get(url)
                schedule = runtime["WebDriverWait"](driver, 10).until(read_schedule)
                print(f"BDDK yayim takvimi okundu: {len(schedule)} haftalik kayit.")
                return schedule
            except Exception as exc:
                print(f"[WARNING] Takvim okunamadi ({url}): {type(exc).__name__}")
    finally:
        driver.set_page_load_timeout(60)
    print("[WARNING] Takvim kullanilamiyor. Varsayilan canli bulten tarihi esas alinacak.")
    return {}


def period_calendar_key(label, year, report_date):
    explicit = re.search(r"(?<!\d)(\d{1,2})\.?\s*Hafta\b", label, re.I)
    if explicit:
        return year, int(explicit[1])
    iso = report_date.isocalendar()
    return iso[0], iso[1]


def select_latest_period(driver, schedule=None, before_date=None, published_ceiling=None):
    runtime = deps()
    now = turkey_now()
    schedule = schedule or {}
    if not schedule and published_ceiling is None:
        raise RuntimeError("Yayim takvimi veya dogrulanmis canli bulten tarihi gerekli.")
    year_select = runtime["Select"](driver.find_element(runtime["By"].ID, "Yil"))
    years = sorted({int(opt.text.strip()) for opt in year_select.options
                    if opt.text.strip().isdigit()}, reverse=True)
    years = [year for year in years if now.year - 1 <= year <= now.year]
    for year in years:
        year_select = runtime["Select"](driver.find_element(runtime["By"].ID, "Yil"))
        if year_select.first_selected_option.text.strip() != str(year):
            old_select = runtime["Select"](driver.find_element(runtime["By"].ID, "Donem"))
            old_options = [(opt.text, opt.get_attribute("value")) for opt in old_select.options]
            year_select.select_by_visible_text(str(year))
            def refreshed(d):
                current = runtime["Select"](d.find_element(runtime["By"].ID, "Donem"))
                options = [(opt.text, opt.get_attribute("value")) for opt in current.options]
                return options and options != old_options
            runtime["WebDriverWait"](driver, 20).until(refreshed)
        periods = runtime["Select"](driver.find_element(runtime["By"].ID, "Donem"))
        candidates = []
        for index, option in enumerate(periods.options):
            label = option.text.strip()
            report_date = parse_donem_to_date(label, year)
            if report_date is None or report_date > now.date():
                continue
            if before_date is not None and report_date >= before_date:
                continue
            if published_ceiling is not None and report_date > published_ceiling:
                continue
            key = period_calendar_key(label, year, report_date)
            published = schedule.get(key)
            if published is not None:
                if published > now or not timedelta(0) <= published.date() - report_date <= timedelta(days=21):
                    continue
            elif published_ceiling is None:
                continue
            candidates.append((report_date, index, label, published, key))
        if candidates:
            report_date, index, label, published, key = max(candidates, key=lambda item: item[0])
            periods.select_by_index(index)
            evidence = f"takvim: {published:%d.%m.%Y %H:%M} TSI" if published else "canli bulten tarihi"
            print(f"Donem secildi: {key[0]} / {key[1]}. hafta ({report_date}); {evidence}")
            return year, index, label, report_date
    raise RuntimeError("Dogrulanabilir yayinlanmis donem bulunamadi.")


def select_taraf_mevduat_kamu(wait):
    click_xpath(
        wait,
        "//h4[normalize-space()='Taraf']/following::td[contains(@class,'tarafListesiItem')]"
        "//span[normalize-space()='Mevduat'][1]",
    )
    click_xpath(
        wait,
        "//h4[normalize-space()='Taraf']/following::td[contains(@class,'tarafListesiItem')]"
        "//span[normalize-space()='Mevduat - Kamu'][1]",
    )


def select_bilgi(wait, bilgi_text: str):
    click_xpath(
        wait,
        f"//h4[normalize-space()='Bilgi']/following::td[contains(@class,'tabloListesiItem')]"
        f"//span[normalize-space()='{bilgi_text}'][1]",
    )


def get_para_select(wait):
    runtime = deps()
    return wait.until(
        runtime["EC"].presence_of_element_located(
            (
                runtime["By"].XPATH,
                "//select[@id='ParaBirimi'] | //select[@name='para'] | "
                "//select[contains(@id,'Para') or contains(@name,'para')]",
            )
        )
    )


def select_currency(wait, currency: str, attempts: int = 5):
    runtime = deps()
    target_candidates = {
        "TL": ["TL", "TP", "TRY", "Türk Lirası"],
        "USD": ["USD", "YP", "Yabancı Para"],
    }[currency]
    last_error = None

    for _ in range(attempts):
        try:
            para_select = runtime["Select"](get_para_select(wait))
            options = [option.text.strip() for option in para_select.options]

            def normalized(label):
                return " ".join(label.strip().casefold().replace("\u0307", "").split())
            aliases = {normalized(candidate) for candidate in target_candidates}
            matches = [option.text for option in para_select.options if normalized(option.text) in aliases]
            if len(matches) == 1:
                para_select.select_by_visible_text(matches[0])
                time.sleep(1)
                return matches[0]
            if len(matches) > 1:
                raise RuntimeError(f"Birden fazla para birimi eslesmesi: {currency}: {matches}")

            raise RuntimeError(
                f"Para birimi bulunamadi. Istenen: {currency}, Mevcut: {options}"
            )
        except (
            runtime["StaleElementReferenceException"],
            runtime["WebDriverException"],
        ) as error:
            last_error = error
            time.sleep(1)

    raise last_error


def click_getir(wait):
    click_xpath(
        wait,
        "//button[contains(., 'Getir')] | //input[@type='button' and contains(@value,'Getir')]",
    )


def click_excel_download(wait):
    click_xpath(
        wait,
        "//button[@title='Excel'] | //a[@title='Excel'] | //button[contains(., 'Excel')]",
    )


def get_visible_heading_text(wait):
    runtime = deps()
    heading = wait.until(
        runtime["EC"].presence_of_element_located(
            (
                runtime["By"].XPATH,
                "//h5[contains(., 'Tarih:') and contains(., 'Birim:')]",
            )
        )
    )
    return heading.text.strip()


def visible_report_snapshot(driver):
    """Require a visible report heading and actual nonzero numeric table data."""
    return driver.execute_script(r"""
        const visible = e => e.getClientRects().length > 0 &&
            getComputedStyle(e).visibility !== 'hidden';
        const headings = [...document.querySelectorAll('h5')].filter(e =>
            visible(e) && /Tarih\s*:/i.test(e.innerText) && /Birim\s*:/i.test(e.innerText));
        if (headings.length !== 1) return null;
        const number = /^[-+]?\d[\d.,\s]*%?$/;
        const reports = [];
        for (const table of document.querySelectorAll('table')) {
            if (!visible(table)) continue;
            const rows = [];
            for (const row of table.rows) {
                if (!visible(row)) continue;
                const cells = [...row.cells].filter(e => visible(e) && e.tagName === 'TD');
                const values = cells.map(e => e.innerText.trim());
                if (values.length < 2) continue;
                const labels = values.some(v => /[A-Za-zÇĞİÖŞÜçğıöşü]/.test(v));
                const nums = values.slice(1).filter(v => number.test(v));
                if (labels && nums.length && nums.some(v => /[1-9]/.test(v))) {
                    rows.push(values.join('|'));
                }
            }
            if (rows.length >= 2) reports.push(rows.join('\n'));
        }
        if (!reports.length) return null;
        return [headings[0].innerText.trim(), reports.sort((a,b) => b.length-a.length)[0]];
    """)


def read_default_published_date(wait):
    """Use only the initial BDDK report, before changing any period filter."""
    def check(driver):
        snapshot = visible_report_snapshot(driver)
        if not snapshot:
            return False
        reported = parse_heading_date(snapshot[0])
        now = turkey_now()
        if reported and timedelta(0) <= now.date() - reported <= timedelta(days=35):
            return reported
        return False
    try:
        published = wait.until(check)
        print(f"Canli bulten varsayilan veri tarihi: {published:%d.%m.%Y}")
        return published
    except Exception as exc:
        raise RuntimeError("Takvim yok ve varsayilan bulten verisi dogrulanamadi. Eski rapor korundu.") from exc


def show_selected_and_reported_period(wait, selected_label: str, expected_date):
    if expected_date is None:
        raise RuntimeError(f"Secilen tarih okunamadi: {selected_label}")
    click_getir(wait)
    time.sleep(2)
    deadline = time.monotonic() + 20
    previous = None
    heading_text, reported_date = "", None
    while time.monotonic() < deadline:
        snapshot = visible_report_snapshot(wait._driver)
        if snapshot:
            heading_text = snapshot[0]
            reported_date = parse_heading_date(heading_text)
            if reported_date == expected_date and snapshot == previous:
                print(f"Secilen donem: {selected_label}")
                print(f"Ekrandaki tarih: {heading_text}; tablo dolu.")
                return True, heading_text, reported_date
        previous = snapshot
        time.sleep(1)
    print(f"[WARNING] Veri dogrulanamadi: {selected_label}; ekran: {heading_text}")
    return False, heading_text, reported_date


def cleanup_previous_outputs(download_dir: Path):
    """Compatibility hook for the old fast launcher.

    It must not continue with unverified dates or delete the prior report.
    The existing launcher catches this and runs the guarded Selenium path.
    """
    raise RuntimeError(
        "V3.2: Eski Fast path devre disi. Guvenli Selenium yoluna gecin; "
        "onceki rapor silinmedi."
    )


def is_final_download_file(path: Path) -> bool:
    lower_name = path.name.lower()
    if lower_name.endswith(".crdownload") or lower_name.endswith(".tmp"):
        return False
    return lower_name.endswith((".xls", ".xlsx", ".csv", ".html", ".htm"))


def wait_new_download(download_dir: Path, before_files: set, timeout: int = 120) -> Path:
    deadline = time.monotonic() + timeout
    previous = None
    stable = 0
    last_error = None
    while time.monotonic() < deadline:
        new = [p for p in download_dir.iterdir() if p not in before_files and p.is_file()]
        partial = any(p.name.lower().endswith((".crdownload", ".tmp", ".part", ".download")) for p in new)
        candidates = [p for p in new if is_final_download_file(p)]
        if len(candidates) > 1:
            raise RuntimeError("Tek tiklamada birden fazla yeni rapor indi.")
        if len(candidates) == 1 and not partial:
            candidate = candidates[0]
            try:
                stat = candidate.stat()
                signature = (candidate, stat.st_size, stat.st_mtime_ns)
                stable = stable + 1 if signature == previous else 0
                previous = signature
                if stable >= 2:
                    classify_download(candidate)
                    return candidate
            except (OSError, RuntimeError, ValueError, csv.Error) as exc:
                last_error = exc
        else:
            previous, stable = None, 0
        time.sleep(1)
    raise TimeoutError(f"Tam ve gecerli rapor beklenen surede inmedi. Son hata: {last_error}")


def publish_downloads(local_dir: Path, download_dir: Path, downloaded_files: list):
    # All 12 sources are already downloaded and validated. Mark any interrupted
    # publication so --combine-existing cannot silently mix different weeks.
    marker = download_dir / ".bddk_sources_incomplete"
    with tempfile.TemporaryDirectory(prefix=".bddk_sources_", dir=download_dir) as stage:
        stage = Path(stage)
        for _, _, filename in downloaded_files:
            shutil.copy2(local_dir / filename, stage / filename)
            classify_download(stage / filename)
        marker.write_text("Kaynak dosya aktarimi tamamlanmadi. Normal indirmeyi tekrar calistirin.", encoding="utf-8")
        for _, _, filename in downloaded_files:
            target = download_dir / filename
            os.replace(stage / filename, target)
            for old in download_dir.iterdir():
                if old.is_file() and old != target and old.stem == target.stem and old.suffix.lower() in {".xls", ".xlsx", ".csv", ".html", ".htm"}:
                    old.unlink()
        marker.unlink()


def safe_rename(src: Path, dst_base_name: str) -> Path:
    extension = src.suffix or ".xlsx"
    dst = src.with_name(f"{dst_base_name}{extension}")
    if src == dst:
        return src
    if dst.exists():
        raise RuntimeError(f"Ayni rapor adi ikinci kez indirildi: {dst.name}")
    src.rename(dst)
    return dst


def xlsx_sheet_names(archive):
    root = ET.fromstring(archive.read("xl/workbook.xml"))
    sheets = root.find("{*}sheets")
    if sheets is None or not len(sheets):
        raise ValueError("XLSX sayfa listesi bulunamadi.")
    return [sheet.attrib["name"] for sheet in sheets]


def validate_xlsx(path: Path):
    """Reject incomplete downloads and non-XLSX files before Excel opens them."""
    try:
        with ZipFile(path) as archive:
            for required in ("[Content_Types].xml", "xl/workbook.xml", "xl/_rels/workbook.xml.rels"):
                archive.getinfo(required)
            if len(archive.namelist()) != len(set(archive.namelist())):
                raise ValueError("Tekrarlanan ZIP girdileri var.")
            bad = archive.testzip()
            if bad:
                raise ValueError(f"ZIP CRC hatasi: {bad}")
            return xlsx_sheet_names(archive)
    except (BadZipFile, KeyError, ET.ParseError, ValueError, OSError, RuntimeError) as exc:
        raise RuntimeError(f"Gecersiz/eksik XLSX: {path.name}: {exc}") from exc


def source_sheet_name(name: str, used: set) -> str:
    # Keep a trailing report period (YYYY_MM or YYYY_MM_DD) when shortening.
    clean = re.sub(r"[\[\]:*?/\\\x00-\x1f]", "_", name).strip(" '") or "Sheet"
    period = re.search(r"([_ -]\d{4}[_-]\d{1,2}(?:[_-]\d{1,2})?)$", clean)
    tail = period.group(1) if period else ""
    head = clean[:-len(tail)] if tail else clean
    counter = 0
    while True:
        suffix = f"_{counter}" if counter else ""
        candidate = head[:31-len(suffix)-len(tail)].rstrip(" '") + suffix + tail
        if candidate and candidate.casefold() not in used and candidate.casefold() != "history":
            used.add(candidate.casefold())
            return candidate
        counter += 1


def prepare_source_xlsx(source: Path, destination: Path) -> Path:
    """Repair only workbook sheet-name attributes, preserving all other ZIP parts.

    Never rewrite cell data, styles, cached values or formulas. If a renamed
    sheet is referenced elsewhere, stop rather than risk broken references.
    """
    names = validate_xlsx(source)
    def valid(name):
        return (0 < len(name) <= 31 and not re.search(r"[\[\]:*?/\\\x00-\x1f]", name)
                and not name.startswith("'") and not name.endswith("'")
                and name.casefold() != "history")
    used = set()
    changes = {}
    pending = []
    for name in names:
        if valid(name) and name.casefold() not in used:
            used.add(name.casefold())
        else:
            pending.append(name)
    if len(set(names)) != len(names):
        raise RuntimeError(f"Ayni sayfa adi birden fazla kez kullanilmis: {source.name}")
    for name in pending:
        changes[name] = source_sheet_name(name, used)
    if not changes:
        shutil.copy2(source, destination)
        return destination

    # Patch only the name attribute in the original XML, preserving namespace
    # declarations, markup compatibility attributes and all unrelated bytes.
    tag_pattern = re.compile(rb"<(?:[\w.-]+:)?sheet(?=\s)[^>]*>")
    attr_pattern = re.compile(rb"(?<![\w:.-])name\s*=\s*(['\"])(.*?)\1", re.DOTALL)
    with ZipFile(source) as archive:
        original = archive.read("xl/workbook.xml")
        seen = []
        def patch_tag(match):
            tag = match.group(0)
            def patch_attr(attr):
                old = html.unescape(attr.group(2).decode("utf-8"))
                if old not in changes:
                    return attr.group(0)
                seen.append(old)
                new = html.escape(changes[old], quote=True).encode("utf-8")
                return attr.group(0)[:attr.start(2)-attr.start()] + new + attr.group(1)
            return attr_pattern.sub(patch_attr, tag, count=1)
        patched = tag_pattern.sub(patch_tag, original)
        if sorted(seen) != sorted(changes):
            raise RuntimeError(f"Sayfa adi XML duzeltmesi dogrulanamadi: {source.name}")
        # Fail closed on literal sheet-name references in formulas, defined
        # names, charts, hyperlinks, etc. Also reject dynamic INDIRECT formulas.
        for info in archive.infolist():
            if not info.filename.lower().endswith((".xml", ".rels", ".vml")):
                continue
            content = patched if info.filename == "xl/workbook.xml" else archive.read(info)
            decoded = html.unescape(content.decode("utf-8-sig")).casefold()
            for old in changes:
                if old.casefold() in decoded or old.replace("'", "''").casefold() in decoded:
                    raise RuntimeError(f"Sayfa adi referansi bulundu ({info.filename}): {old}. Manuel kontrol gerekli.")
            if re.search(r"\bindirect\s*\(", decoded):
                raise RuntimeError(f"Dinamik INDIRECT referansi bulundu: {source.name}. Manuel kontrol gerekli.")
        with ZipFile(destination, "w") as repaired:
            repaired.comment = archive.comment
            for info in archive.infolist():
                repaired.writestr(info, patched if info.filename == "xl/workbook.xml" else archive.read(info))
    expected = [changes.get(name, name) for name in names]
    if validate_xlsx(destination) != expected:
        raise RuntimeError(f"Duzeltilmis sayfa adlari dogrulanamadi: {source.name}")
    for old, new in changes.items():
        print(f"[FIX] {source.name}: {old!r} -> {new!r}")
    return destination


def classify_download(path: Path) -> str:
    """Weekly BDDK downloads may be HTML tables with an .xls extension."""
    if not path.is_file() or path.stat().st_size == 0:
        raise RuntimeError(f"Bos veya eksik dosya: {path.name}")
    with path.open("rb") as stream:
        head = stream.read(65536)
    if head.startswith(b"PK"):
        validate_xlsx(path)
        return "xlsx"
    if head.startswith(bytes.fromhex("D0CF11E0A1B11AE1")):
        if path.stat().st_size < 512:
            raise RuntimeError(f"Eksik XLS dosyasi: {path.name}")
        return "xls"
    encoding = "utf-16" if head.startswith((b"\xff\xfe", b"\xfe\xff")) else "utf-8-sig"
    sample = head.decode(encoding, errors="replace")
    if re.search(r"<table(?:\s|>)", sample, re.I):
        # Read complete HTML to distinguish a data table from an error/login page.
        text = path.read_bytes().decode(encoding, errors="replace")
        if not re.search(r"<tr(?:\s|>)", text, re.I) or not re.search(r"<t[dh](?:\s|>)", text, re.I):
            raise RuntimeError(f"HTML tablo verisi bulunamadi: {path.name}")
        if not re.search(r"</table\s*>", text, re.I):
            raise RuntimeError(f"HTML tablo tamamlanmamis: {path.name}")
        if re.search(r"<form(?:\s|>)|<input[^>]+type\s*=\s*['\"]?password", text, re.I):
            raise RuntimeError(f"HTML giris/form sayfasi reddedildi: {path.name}")
        return "html"
    if path.suffix.lower() == ".csv" and not re.search(r"<\s*(?:html|!doctype|script|body|\?xml)\b", sample, re.I):
        if b"\x00" not in head or encoding == "utf-16":
            for delimiter in (";", ",", "\t"):
                rows = list(csv.reader(io.StringIO(sample), delimiter=delimiter))
                if sum(len(row) > 1 for row in rows) >= 2:
                    return "csv"
    raise RuntimeError(f"Beklenmeyen veya bozuk dosya bicimi: {path.name}")


def prepare_weekly_source(source: Path, local_dir: Path, index: int) -> Path:
    kind = classify_download(source)
    suffix = ".xls" if kind == "html" else "." + kind
    destination = local_dir / f"source_{index}{suffix}"
    if kind == "xlsx":
        return prepare_source_xlsx(source, destination)
    shutil.copy2(source, destination)
    return destination


@contextmanager
def exclusive_run(download_dir: Path):
    """Do not let simultaneous runs mix files in a shared output folder."""
    lock = download_dir / ".bddk_weekly.lock"
    try:
        lock.mkdir()
    except FileExistsError as exc:
        raise RuntimeError(f"Baska calisma var veya eski kilit kalmis: {lock}. Aktif islem yoksa silin.") from exc
    try:
        yield
    finally:
        lock.rmdir()


def sanitize_sheet_name(name: str) -> str:
    return source_sheet_name(name, set())


def make_unique_sheet_name(name: str, used_names: set) -> str:
    return source_sheet_name(name, used_names)


def make_excel_app():
    runtime = deps()

    def create_excel():
        # DispatchEx avoids attaching to a stale or user-open Excel instance.
        return runtime["win32"].DispatchEx("Excel.Application")

    try:
        excel = create_excel()
        excel.Visible = False
        return excel
    except AttributeError:
        import shutil

        try:
            shutil.rmtree(runtime["win32"].gencache.GetGeneratePath(), ignore_errors=True)
        except Exception:
            pass
        excel = create_excel()
        excel.Visible = False
        return excel


def copy_source_sheet_to_combined(source_ws, combined_wb, sheet_name: str, used_names: set):
    """
    Copy cells from BDDK's HTML-backed .xls files into a real worksheet.

    Worksheet.Copy is unreliable for these HTML table downloads: depending on
    the Excel build it can silently skip the copy or rearrange copied sheets.
    """
    target_after = combined_wb.Worksheets(combined_wb.Worksheets.Count)
    source_range = source_ws.UsedRange
    copied_ws = combined_wb.Worksheets.Add(After=target_after)
    source_range.Copy(Destination=copied_ws.Range("A1"))

    for column_idx in range(1, source_range.Columns.Count + 1):
        copied_ws.Columns(column_idx).ColumnWidth = source_ws.Columns(
            column_idx
        ).ColumnWidth

    copied_ws.Name = make_unique_sheet_name(sheet_name, used_names)
    return copied_ws


def consolidate_with_excel_com(download_dir: Path, downloaded_files: list, output_dir: Path = None) -> Path:
    output_dir = output_dir or download_dir
    output_combined_file = output_dir / COMBINED_FILE_NAME
    expected = list(OUTPUT_NAMES)
    actual = [(bilgi, currency) for bilgi, currency, _ in downloaded_files]
    if actual != expected or len({filename.casefold() for _, _, filename in downloaded_files}) != len(expected):
        raise RuntimeError("12 beklenen raporun tam ve sirali listesi gerekli; eksik rapor uretilmeyecek.")
    excel = make_excel_app()
    combined_wb = None
    try:
        excel.DisplayAlerts = False
        excel.AskToUpdateLinks = False
        excel.ScreenUpdating = False
        excel.EnableEvents = False
        excel.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
        combined_wb = excel.Workbooks.Add()
        while combined_wb.Worksheets.Count > 1:
            combined_wb.Worksheets(combined_wb.Worksheets.Count).Delete()
        temporary_ws = combined_wb.Worksheets(1)
        temporary_name = temporary_ws.Name.casefold()
        used_sheet_names = {temporary_name}
        copied_count = 0
        with tempfile.TemporaryDirectory(prefix="bddk_weekly_excel_") as local:
            local = Path(local)
            for index, (bilgi, currency, filename) in enumerate(downloaded_files):
                if Path(filename).name != filename or Path(filename).stem != OUTPUT_NAMES[(bilgi, currency)]:
                    raise RuntimeError(f"Beklenmeyen rapor adi: {filename}")
                file_path = download_dir / filename
                print(f"Birlestiriliyor: {filename}")
                local_path = prepare_weekly_source(file_path, local, index)
                try:
                    source_wb = excel.Workbooks.Open(
                        str(local_path.resolve()), UpdateLinks=0, ReadOnly=True,
                        IgnoreReadOnlyRecommended=True, Local=True, CorruptLoad=0,
                    )
                except Exception as error:
                    raise RuntimeError(f"Rapor acilamadi: {filename}. Eski konsolide korundu.") from error
                try:
                    if source_wb.Worksheets.Count < 1:
                        raise RuntimeError(f"Sayfa bulunamadi: {filename}")
                    for source_ws in source_wb.Worksheets:
                        if excel.WorksheetFunction.CountA(source_ws.UsedRange) == 0:
                            raise RuntimeError(f"Bos sayfa: {filename} / {source_ws.Name}")
                        copy_source_sheet_to_combined(source_ws, combined_wb, file_path.stem, used_sheet_names)
                        copied_count += 1
                finally:
                    source_wb.Close(SaveChanges=False)
            if copied_count < len(expected) or combined_wb.Worksheets.Count != copied_count + 1:
                raise RuntimeError("Kopyalanan sayfa sayisi uyumsuz.")
            temporary_ws.Delete()
            expected_names = [ws.Name for ws in combined_wb.Worksheets]
            local_output = local / "consolidated.xlsx"
            combined_wb.SaveAs(str(local_output.resolve()), FileFormat=51)
            combined_wb.Close(SaveChanges=False)
            combined_wb = None
            if validate_xlsx(local_output) != expected_names:
                raise RuntimeError("Cikti sayfalari dogrulanamadi.")
            with tempfile.TemporaryDirectory(prefix=".bddk_output_", dir=output_dir) as stage:
                staged = Path(stage) / output_combined_file.name
                shutil.copy2(local_output, staged)
                if validate_xlsx(staged) != expected_names:
                    raise RuntimeError("Aktarilan cikti dogrulanamadi.")
                try:
                    os.replace(staged, output_combined_file)
                except PermissionError as error:
                    raise RuntimeError(f"Cikti dosyasi acik veya yazma izni yok: {output_combined_file}") from error
        print(f"\nTek Excel dosyasi olusturuldu: {output_combined_file.resolve()}")
        return output_combined_file
    finally:
        try:
            if combined_wb is not None:
                combined_wb.Close(SaveChanges=False)
        except Exception:
            pass
        try:
            excel.Quit()
        except Exception:
            pass


def smoke_check():
    ensure_runtime_folders()
    deps()
    excel = make_excel_app()
    try:
        version = excel.Version
    finally:
        excel.Quit()
    print("Bagimlilik kontrolu tamam.")
    print(f"Indirme klasoru: {DOWNLOAD_DIR.resolve()}")
    print(f"Excel COM hazir. Excel surumu: {version}")


def find_existing_downloads(download_dir: Path):
    if (download_dir / ".bddk_sources_incomplete").exists():
        raise RuntimeError("Kaynak aktarimi tamamlanmamis. Normal indirmeyi tekrar calistirin.")
    downloaded_files = []
    for bilgi, currency in OUTPUT_NAMES:
        stem = OUTPUT_NAMES[(bilgi, currency)]
        candidates = [
            download_dir / f"{stem}{suffix}"
            for suffix in (".xls", ".xlsx", ".csv", ".html", ".htm")
            if (download_dir / f"{stem}{suffix}").exists()
        ]
        if not candidates:
            raise RuntimeError(f"Mevcut indirme bulunamadi: {stem}")
        if len(candidates) != 1:
            raise RuntimeError(f"Birden fazla kaynak bulundu: {stem}. Normal indirmeyi tekrar calistirin.")
        classify_download(candidates[0])
        downloaded_files.append((bilgi, currency, candidates[0].name))
    return downloaded_files


def combine_existing():
    ensure_runtime_folders()
    with exclusive_run(DOWNLOAD_DIR):
        downloaded_files = find_existing_downloads(DOWNLOAD_DIR)
        print("[WARNING] Mevcut dosyalarin donemi web uzerinden dogrulanmaz.")
        output_file = consolidate_with_excel_com(DOWNLOAD_DIR, downloaded_files)
    print(f"Mevcut indirmeler birlestirildi: {output_file.resolve()}")


def main():
    ensure_runtime_folders()
    with exclusive_run(DOWNLOAD_DIR), tempfile.TemporaryDirectory(prefix="bddk_weekly_download_") as local:
        run_downloads(Path(local))


def run_downloads(local_dir: Path):
    runtime = deps()
    driver = build_driver(local_dir)
    wait = runtime["WebDriverWait"](driver, 30)

    try:
        schedule = load_publication_calendar(driver)
        driver.get(URL)
        try:
            cookie_btn = runtime["WebDriverWait"](driver, 5).until(
                runtime["EC"].element_to_be_clickable(
                    (
                        runtime["By"].XPATH,
                        "//button[contains(.,'Kabul') or contains(.,'Accept') or contains(.,'Tamam')]",
                    )
                )
            )
            cookie_btn.click()
        except Exception:
            pass

        published_ceiling = None
        if not schedule:
            published_ceiling = read_default_published_date(wait)
        before_date = None
        for attempt in range(4):
            selected_year, selected_idx, selected_text, selected_date = select_latest_period(
                driver, schedule, before_date=before_date,
                published_ceiling=published_ceiling,
            )
            select_taraf_mevduat_kamu(wait)
            print("Taraf secildi: Mevduat-Kamu")
            select_bilgi(wait, BILGI_ITEMS[0])
            select_currency(wait, "TL")
            selected_label = f"{selected_year} - {selected_text}"
            matched, heading_text, _reported_date = show_selected_and_reported_period(
                wait, selected_label, selected_date
            )
            if matched:
                break
            before_date = selected_date
            print(f"[WARNING] Veri dogrulanamadi: {selected_label}. Onceki hafta deneniyor.")
        else:
            raise RuntimeError("Son 4 uygun haftada veri tarihi dogrulanamadi. Eski rapor korundu.")

        downloaded_files = []
        for bilgi in BILGI_ITEMS:
            for currency in ["TL", "USD"]:
                select_bilgi(wait, bilgi)
                time.sleep(1)
                selected_currency = select_currency(wait, currency)
                before = set(local_dir.glob("*"))
                matched, heading_text, _ = show_selected_and_reported_period(wait, selected_label, selected_date)
                if not matched:
                    raise RuntimeError(f"Donem uyusmazligi: {bilgi} / {currency}")
                click_excel_download(wait)
                downloaded = wait_new_download(local_dir, before)
                renamed = safe_rename(downloaded, OUTPUT_NAMES[(bilgi, currency)])
                downloaded_files.append((bilgi, currency, renamed.name))
                print(f"Indirildi: {renamed.name} ({selected_currency})")

        print("\nIndirme islemleri tamamlandi.")
        publish_downloads(local_dir, DOWNLOAD_DIR, downloaded_files)
        output_combined_file = consolidate_with_excel_com(DOWNLOAD_DIR, downloaded_files)
        print("\nIslem tamamlandi.")
        print(f"Secili donem: {selected_label}")
        print(f"Ekrandaki tarih ozeti: {heading_text}")
        print(f"Kayit klasoru: {DOWNLOAD_DIR.resolve()}")
        print(f"Konsolide Excel: {output_combined_file.resolve()}")
    finally:
        try:
            if CLOSE_BROWSER_AT_END:
                driver.quit()
            else:
                driver.close()
        except Exception:
            pass


def parse_args():
    parser = argparse.ArgumentParser(description="BDDK Mevduat-Kamu Haftalik Bulten indirici")
    parser.add_argument(
        "--check",
        action="store_true",
        help="Selenium/pywin32 ve Excel COM bagimliliklarini kontrol eder.",
    )
    parser.add_argument(
        "--combine-existing",
        action="store_true",
        help="Mevcut indirilen dosyalari yeniden birlestirir.",
    )
    return parser.parse_args()


if __name__ == "__main__":
    arguments = parse_args()
    if arguments.check:
        smoke_check()
        sys.exit(0)
    if arguments.combine_existing:
        combine_existing()
        sys.exit(0)
    main()
