"""
BDDK Haftalik Bulten - Mevduat-Kamu Bankalari (Windows)

Selenium ile BDDK haftalik bulten indirmelerini yapar ve Excel COM ile
calisma kitaplarini formatlarini koruyarak tek XLSX dosyasinda birlestirir.
"""

from datetime import date
from pathlib import Path
import argparse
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
    month_num = MONTHS_TR.get(match.group(1).strip().lower())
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
    month_num = MONTHS_TR.get(match.group(2).strip().lower())
    if not month_num:
        return None
    try:
        return date(int(match.group(3)), month_num, int(match.group(1)))
    except ValueError:
        return None


def select_latest_period(driver):
    runtime = deps()
    yil_select = runtime["Select"](driver.find_element(runtime["By"].ID, "Yil"))
    yil_options = [
        opt.text.strip()
        for opt in yil_select.options
        if opt.text.strip().isdigit()
    ]
    if not yil_options:
        raise RuntimeError("Yil secenekleri okunamadi.")

    selected_year_text = max(yil_options, key=lambda text: int(text))
    yil_select.select_by_visible_text(selected_year_text)
    print(f"Yil secildi: {selected_year_text}")
    time.sleep(2)

    donem_select = runtime["Select"](driver.find_element(runtime["By"].ID, "Donem"))
    donem_options = [opt.text.strip() for opt in donem_select.options if opt.text.strip()]
    if not donem_options:
        raise RuntimeError("Donem secenekleri okunamadi.")

    selected_idx = 0
    selected_text = donem_options[selected_idx]
    donem_select.select_by_index(selected_idx)
    print(f"Donem secildi: {selected_text}")

    selected_year = int(selected_year_text)
    return (
        selected_year,
        selected_idx,
        selected_text,
        parse_donem_to_date(selected_text, selected_year),
    )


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

            for candidate in target_candidates:
                for option in para_select.options:
                    if option.text.strip().lower() == candidate.lower():
                        para_select.select_by_visible_text(option.text)
                        time.sleep(1)
                        return option.text

            for candidate in target_candidates:
                for option in para_select.options:
                    if candidate.lower() in option.text.strip().lower():
                        para_select.select_by_visible_text(option.text)
                        time.sleep(1)
                        return option.text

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


def show_selected_and_reported_period(wait, selected_label: str, expected_date):
    click_getir(wait)
    time.sleep(2)
    heading_text = get_visible_heading_text(wait)
    reported_date = parse_heading_date(heading_text)

    print(f"Secilen donem: {selected_label}")
    print(f"Ekrandaki tarih: {heading_text}")
    if expected_date and reported_date and reported_date != expected_date:
        return False, heading_text, reported_date
    return True, heading_text, reported_date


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
    raise TimeoutError("Yeni Excel dosyasi beklenen surede inmedi.")


def cleanup_previous_outputs(download_dir: Path):
    expected_stems = set(OUTPUT_NAMES.values())
    suffixes = {".xls", ".xlsx", ".csv", ".html", ".htm"}
    for path in download_dir.iterdir():
        if path.is_file() and path.stem in expected_stems and path.suffix.lower() in suffixes:
            try:
                path.unlink()
            except Exception as error:
                print(f"Eski dosya silinemedi: {path.name} ({error})")

    combined = download_dir / COMBINED_FILE_NAME
    if combined.exists():
        try:
            combined.unlink()
        except PermissionError as error:
            raise RuntimeError(
                f"'{COMBINED_FILE_NAME}' acik olabilir. Excel'de kapatip tekrar deneyin."
            ) from error


def safe_rename(src: Path, dst_base_name: str) -> Path:
    extension = src.suffix or ".xlsx"
    dst = src.with_name(f"{dst_base_name}{extension}")
    counter = 1
    while dst.exists():
        dst = src.with_name(f"{dst_base_name}_{counter}{extension}")
        counter += 1
    src.rename(dst)
    return dst


def sanitize_sheet_name(name: str) -> str:
    name = re.sub(r"[\[\]:\*\?/\\]", "_", name).strip() or "Sheet"
    return name[:31]


def make_unique_sheet_name(name: str, used_names: set) -> str:
    base = sanitize_sheet_name(name)
    sheet_name = base
    counter = 1
    while sheet_name in used_names:
        suffix = f"_{counter}"
        sheet_name = sanitize_sheet_name(base[: 31 - len(suffix)] + suffix)
        counter += 1
    used_names.add(sheet_name)
    return sheet_name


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


def consolidate_with_excel_com(download_dir: Path, downloaded_files: list) -> Path:
    output_combined_file = download_dir / COMBINED_FILE_NAME
    if output_combined_file.exists():
        try:
            output_combined_file.unlink()
        except PermissionError as error:
            raise RuntimeError(f"Cikti dosyasi acik olabilir: {output_combined_file}") from error

    excel = make_excel_app()
    excel.DisplayAlerts = False
    excel.AskToUpdateLinks = False
    excel.ScreenUpdating = False
    combined_wb = None
    skipped = []

    try:
        combined_wb = excel.Workbooks.Add()
        while combined_wb.Worksheets.Count > 1:
            combined_wb.Worksheets(combined_wb.Worksheets.Count).Delete()
        temporary_ws = combined_wb.Worksheets(1)

        used_sheet_names = set()
        copied_any = False
        for _bilgi, _currency, filename in downloaded_files:
            file_path = download_dir / filename
            if not file_path.exists():
                skipped.append(filename)
                print(f"Dosya bulunamadi, atlandi: {filename}")
                continue

            print(f"Birlestiriliyor: {filename}")
            try:
                source_wb = excel.Workbooks.Open(
                    str(file_path.resolve()),
                    UpdateLinks=0,
                    ReadOnly=True,
                    IgnoreReadOnlyRecommended=True,
                    Local=True,
                )
            except Exception as error:
                skipped.append(filename)
                print(f"  -> Acilamadi, atlandi: {error}")
                continue

            try:
                for source_ws in source_wb.Worksheets:
                    copy_source_sheet_to_combined(
                        source_ws,
                        combined_wb,
                        file_path.stem,
                        used_sheet_names,
                    )
                    copied_any = True
            finally:
                source_wb.Close(SaveChanges=False)

        if not copied_any:
            raise RuntimeError("Birlestirilecek gecerli Excel dosyasi bulunamadi.")
        if combined_wb.Worksheets.Count > 1:
            temporary_ws.Delete()

        combined_wb.SaveAs(str(output_combined_file.resolve()), FileFormat=51)
        combined_wb.Close(SaveChanges=False)
        combined_wb = None
        print(f"\nTek Excel dosyasi olusturuldu: {output_combined_file.resolve()}")
        if skipped:
            print("\nAtlanan dosyalar:")
            for skipped_file in skipped:
                print(f"  - {skipped_file}")
        return output_combined_file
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
    downloaded_files = []
    for bilgi, currency in OUTPUT_NAMES:
        stem = OUTPUT_NAMES[(bilgi, currency)]
        candidates = [
            download_dir / f"{stem}{suffix}"
            for suffix in (".xls", ".xlsx", ".csv")
            if (download_dir / f"{stem}{suffix}").exists()
        ]
        if not candidates:
            raise RuntimeError(f"Mevcut indirme bulunamadi: {stem}")
        downloaded_files.append((bilgi, currency, candidates[0].name))
    return downloaded_files


def combine_existing():
    ensure_runtime_folders()
    downloaded_files = find_existing_downloads(DOWNLOAD_DIR)
    output_file = consolidate_with_excel_com(DOWNLOAD_DIR, downloaded_files)
    print(f"Mevcut indirmeler birlestirildi: {output_file.resolve()}")


def main():
    ensure_runtime_folders()
    cleanup_previous_outputs(DOWNLOAD_DIR)
    runtime = deps()
    driver = build_driver(DOWNLOAD_DIR)
    wait = runtime["WebDriverWait"](driver, 30)

    try:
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

        selected_year, selected_idx, selected_text, selected_date = select_latest_period(
            driver
        )
        select_taraf_mevduat_kamu(wait)
        print("Taraf secildi: Mevduat-Kamu")

        selected_label = f"{selected_year} - {selected_text}"
        matched, heading_text, _reported_date = show_selected_and_reported_period(
            wait, selected_label, selected_date
        )
        if not matched:
            fallback_idx = selected_idx + 1
            donem_select = runtime["Select"](
                driver.find_element(runtime["By"].ID, "Donem")
            )
            if fallback_idx < len(donem_select.options):
                fallback_text = donem_select.options[fallback_idx].text.strip()
                donem_select.select_by_index(fallback_idx)
                print(
                    "Uyumsuzluk bulundu, bir onceki hafta denendi: "
                    f"{selected_year} - {fallback_text}"
                )
                selected_label = f"{selected_year} - {fallback_text}"
                selected_date = parse_donem_to_date(fallback_text, selected_year)
                matched, heading_text, _reported_date = show_selected_and_reported_period(
                    wait, selected_label, selected_date
                )
            else:
                print("Bir onceki hafta denenecek baska secenek yok.")

        downloaded_files = []
        for bilgi in BILGI_ITEMS:
            for currency in ["TL", "USD"]:
                select_bilgi(wait, bilgi)
                time.sleep(1)
                selected_currency = select_currency(wait, currency)
                before = set(DOWNLOAD_DIR.glob("*"))
                click_getir(wait)
                time.sleep(2)
                click_excel_download(wait)
                downloaded = wait_new_download(DOWNLOAD_DIR, before)
                renamed = safe_rename(downloaded, OUTPUT_NAMES[(bilgi, currency)])
                downloaded_files.append((bilgi, selected_currency, renamed.name))
                print(f"Indirildi: {renamed.name}")

        print("\nIndirme islemleri tamamlandi.")
        output_combined_file = consolidate_with_excel_com(
            DOWNLOAD_DIR, downloaded_files
        )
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
