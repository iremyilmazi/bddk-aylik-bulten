"""
BDDK Aylik Bulten - Mevduat (Windows)

BDDK aylik bulten endpoint'inden Mevduat taraf filtresi ile istenen
raporlari indirir ve Excel COM ile tek XLSX dosyasinda birlestirir.
"""

from pathlib import Path
from urllib.parse import urlencode
import argparse
import html
import os
import tempfile
import xml.etree.ElementTree as ET
from zipfile import ZipFile, BadZipFile
import re
import shutil
import sys
import time

import win32com.client as win32
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.edge.options import Options
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.edge.service import Service

from bddk_project import MONTHLY_DEPOSIT_DIR, MONTHLY_DEPOSIT_FILE_NAME

REQUESTED_PAGE_URL = "http://bddk.gov.tr/bultenaylik"
FALLBACK_PAGE_URL = "https://www.bddk.org.tr/BultenAylik"
BASE_URL = "https://www.bddk.org.tr"
EXCEL_EXPORT_PATH = "/BultenAylik/tr/Home/BasitExceleAktar"

DOWNLOAD_DIR = MONTHLY_DEPOSIT_DIR
COMBINED_FILE_NAME = MONTHLY_DEPOSIT_FILE_NAME

TARAF_MEVduAT_VALUE = "10002"
TARAF_SEKTOR_VALUE = "10001"
DEFAULT_CURRENCY = "TL"

REPORTS = [
    {"table_no": "1", "output_name": "Bilanco"},
    {"table_no": "2", "output_name": "Kar Zarar"},
    {"table_no": "4", "output_name": "Tuketici"},
    {"table_no": "14", "output_name": "Bilanco Ds Islemler"},
    {"table_no": "10", "output_name": "Mevduat Vade Itibariyla"},
    {"table_no": "16", "output_name": "Diger", "taraf_value": TARAF_SEKTOR_VALUE},
    {"table_no": "12", "output_name": "Sermaye"},
    {"table_no": "14", "output_name": "Offbalance"},
    {"table_no": "6", "output_name": "SME"},
    {"table_no": "9", "output_name": "Mevduat Turler"},
]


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


def make_edge_driver(download_dir: Path = DOWNLOAD_DIR):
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


def fetch_monthly_page(driver) -> str:
    driver.get(FALLBACK_PAGE_URL)
    WebDriverWait(driver, 60).until(EC.presence_of_element_located((By.ID, "ddlYil")))
    WebDriverWait(driver, 60).until(EC.presence_of_element_located((By.ID, "ddlAy")))
    return driver.page_source


def selected_option_value(page_html: str, select_id: str) -> str:
    select_match = re.search(
        rf'<select[^>]*id="{re.escape(select_id)}"[\s\S]*?</select>',
        page_html,
        flags=re.IGNORECASE,
    )
    if not select_match:
        raise RuntimeError(f"Select alani bulunamadi: {select_id}")

    selected_match = re.search(
        r'<option[^>]*selected="selected"[^>]*value="([^"]+)"',
        select_match.group(0),
        flags=re.IGNORECASE,
    )
    if selected_match:
        return selected_match.group(1)

    first_match = re.search(
        r'<option[^>]*value="([^"]+)"',
        select_match.group(0),
        flags=re.IGNORECASE,
    )
    if not first_match:
        raise RuntimeError(f"Select alaninda secenek bulunamadi: {select_id}")
    return first_match.group(1)


def get_selected_period(driver=None):
    owns_driver = driver is None
    if owns_driver:
        driver = make_edge_driver()
    try:
        page_html = fetch_monthly_page(driver)
        year = selected_option_value(page_html, "ddlYil")
        month = selected_option_value(page_html, "ddlAy")
        return year, month
    finally:
        if owns_driver:
            driver.quit()


def cleanup_previous_outputs():
    expected_names = {report["output_name"] for report in REPORTS}
    expected_suffixes = {".xls", ".xlsx", ".csv", ".html", ".htm"}

    for path in DOWNLOAD_DIR.iterdir():
        if path.is_file() and path.stem in expected_names and path.suffix.lower() in expected_suffixes:
            path.unlink()

    # Preserve the last successful consolidated report until a new one is ready.


def build_excel_url(table_no: str, year: str, month: str, taraf_value: str = TARAF_MEVduAT_VALUE) -> str:
    params = {
        "tabloNo": table_no,
        "yil": year,
        "ay": month,
        "paraBirimi": DEFAULT_CURRENCY,
        "taraf[0]": taraf_value,
    }
    return f"{BASE_URL}{EXCEL_EXPORT_PATH}?{urlencode(params)}"


def is_final_download_file(path: Path) -> bool:
    lower_name = path.name.lower()
    if lower_name.endswith(".crdownload") or lower_name.endswith(".tmp"):
        return False
    return lower_name.endswith((".xls", ".xlsx", ".csv"))


def wait_new_download(download_dir: Path, before_files: set, timeout: int = 120) -> Path:
    end_time = time.time() + timeout
    while time.time() < end_time:
        current_files = set(download_dir.glob("*"))
        new_files = [
            path
            for path in current_files - before_files
            if path.is_file() and is_final_download_file(path)
        ]
        if new_files:
            newest = max(new_files, key=lambda path: path.stat().st_mtime)
            first_size = newest.stat().st_size
            time.sleep(1)
            if first_size == newest.stat().st_size:
                return newest
        time.sleep(1)
    raise RuntimeError("Excel indirme zaman asimina ugradi.")


def download_report(driver, report: dict, year: str, month: str) -> Path:
    url = build_excel_url(report["table_no"], year, month, report.get("taraf_value", TARAF_MEVduAT_VALUE))
    before_files = set(DOWNLOAD_DIR.glob("*"))
    driver.get(url)
    downloaded = wait_new_download(DOWNLOAD_DIR, before_files)
    validate_xlsx(downloaded)
    output_path = DOWNLOAD_DIR / f"{report['output_name']}.xlsx"
    if output_path.exists():
        output_path.unlink()
    downloaded.replace(output_path)
    print(f"Indirildi: {output_path.name}")
    return output_path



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
    # Keep a trailing report period (YYYY_MM or YYYY_M) when shortening.
    clean = re.sub(r"[\[\]:*?/\\\x00-\x1f]", "_", name).strip().strip("'") or "Sheet"
    period = re.search(r"([_ -]\d{4}[_-]\d{1,2})$", clean)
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


def sanitize_sheet_name(name: str) -> str:
    name = re.sub(r"[\[\]:\*\?/\\]", "_", name).strip() or "Sheet"
    return name[:31]


def make_unique_sheet_name(name: str, used_names: set) -> str:
    base = sanitize_sheet_name(name)
    sheet_name = base
    counter = 1
    while sheet_name.casefold() in used_names:
        suffix = f"_{counter}"
        sheet_name = sanitize_sheet_name(base[: 31 - len(suffix)] + suffix)
        counter += 1
    used_names.add(sheet_name.casefold())
    return sheet_name


def make_excel_app():
    try:
        excel = win32.DispatchEx("Excel.Application")
        excel.Visible = False
        return excel
    except AttributeError:
        shutil.rmtree(win32.gencache.GetGeneratePath(), ignore_errors=True)
        excel = win32.DispatchEx("Excel.Application")
        excel.Visible = False
        return excel


def copy_sheet(source_ws, combined_wb, sheet_name: str, used_names: set):
    before_count = combined_wb.Worksheets.Count
    target_after = combined_wb.Worksheets(before_count)

    try:
        source_ws.Copy(After=target_after)
    except Exception:
        pass

    if combined_wb.Worksheets.Count > before_count:
        copied_ws = combined_wb.Worksheets(combined_wb.Worksheets.Count)
    else:
        source_range = source_ws.UsedRange
        copied_ws = combined_wb.Worksheets.Add(After=target_after)
        source_range.Copy(Destination=copied_ws.Range("A1"))
        for column_idx in range(1, source_range.Columns.Count + 1):
            copied_ws.Columns(column_idx).ColumnWidth = source_ws.Columns(column_idx).ColumnWidth

    copied_ws.Name = make_unique_sheet_name(sheet_name, used_names)


def consolidate_with_excel_com(downloaded_files: list[Path]) -> Path:
    output_file = DOWNLOAD_DIR / COMBINED_FILE_NAME
    excel = make_excel_app()
    excel.DisplayAlerts = False
    excel.AskToUpdateLinks = False
    excel.ScreenUpdating = False
    combined_wb = None

    try:
        combined_wb = excel.Workbooks.Add()
        while combined_wb.Worksheets.Count > 1:
            combined_wb.Worksheets(combined_wb.Worksheets.Count).Delete()
        temporary_ws = combined_wb.Worksheets(1)

        used_sheet_names = set()
        # Keep original report names for the consolidated workbook.
        # Work on local temporary files, never alter the downloaded originals.
        with tempfile.TemporaryDirectory(prefix="bddk_excel_") as local_dir:
            local_dir = Path(local_dir)
            for index, file_path in enumerate(reversed(downloaded_files)):
                print(f"Birlestiriliyor: {file_path.name}")
                local_path = prepare_source_xlsx(file_path, local_dir / f"source_{index}.xlsx")
                source_wb = excel.Workbooks.Open(
                    str(local_path.resolve()),
                    UpdateLinks=0,
                    ReadOnly=True,
                    IgnoreReadOnlyRecommended=True,
                    Local=True,
                    CorruptLoad=0,
                )
                try:
                    for source_ws in source_wb.Worksheets:
                        copy_sheet(source_ws, combined_wb, file_path.stem, used_sheet_names)
                finally:
                    source_wb.Close(SaveChanges=False)

            if combined_wb.Worksheets.Count <= 1:
                raise RuntimeError("Birlestirilecek sayfa bulunamadi.")
            temporary_ws.Delete()
            local_output = local_dir / "consolidated.xlsx"
            combined_wb.SaveAs(str(local_output), FileFormat=51)
            combined_wb.Close(SaveChanges=False)
            combined_wb = None
            validate_xlsx(local_output)
            # Stage on the destination volume before replacing the old report.
            with tempfile.TemporaryDirectory(prefix=".bddk_stage_", dir=DOWNLOAD_DIR) as stage_dir:
                staged = Path(stage_dir) / output_file.name
                shutil.copy2(local_output, staged)
                validate_xlsx(staged)
                try:
                    os.replace(staged, output_file)
                except PermissionError as exc:
                    raise RuntimeError(f"{output_file.name} Excel'de acik olabilir. Once kapatin.") from exc

        print(f"Tek Excel dosyasi olusturuldu: {output_file.resolve()}")
        return output_file
    finally:
        try:
            if combined_wb is not None:
                combined_wb.Close(SaveChanges=False)
        except Exception:
            pass
        try:
            excel.ScreenUpdating = True
            excel.DisplayAlerts = True
            excel.Quit()
        except Exception:
            pass


def check_environment():
    ensure_runtime_folders()
    driver = make_edge_driver()
    try:
        year, month = get_selected_period(driver)
    finally:
        driver.quit()
    excel = make_excel_app()
    try:
        version = excel.Version
    finally:
        excel.Quit()
    print("Kontrol tamam.")
    print(f"Secili aylik donem: {year}/{month}")
    print(f"Indirme klasoru: {DOWNLOAD_DIR.resolve()}")
    print(f"Excel COM hazir. Excel surumu: {version}")


def main():
    ensure_runtime_folders()
    cleanup_previous_outputs()
    driver = make_edge_driver()
    try:
        year, month = get_selected_period(driver)
        print(f"Secili aylik donem: {year}/{month}")
        print("Taraf filtresi: Mevduat")
        print(f"Para birimi: {DEFAULT_CURRENCY}")

        downloaded_files = [download_report(driver, report, year, month) for report in REPORTS]
    finally:
        driver.quit()
    output_file = consolidate_with_excel_com(downloaded_files)
    print("Islem tamamlandi.")
    print(f"Konsolide Excel: {output_file.resolve()}")


def parse_args():
    parser = argparse.ArgumentParser(description="BDDK aylik Mevduat bulten indirici")
    parser.add_argument("--check", action="store_true", help="Ortam ve secili donem kontrolu yapar.")
    return parser.parse_args()


if __name__ == "__main__":
    args = parse_args()
    if args.check:
        check_environment()
        sys.exit(0)
    main()
