import glob
import json
import os
import re
from datetime import date, datetime, time, timezone
from openpyxl import load_workbook
from playwright.sync_api import sync_playwright

LOGIN_URL = "https://mjerenje.hep.hr"
DOWNLOAD_DIR = "downloads"
OUTPUT_FILE = "podaci.json"
HISTORY_FILE = "povijest_salda.json"

# Tarifni parametri prema računu (HEPI bijeli / E-K-N-BIJ1, PDV 13%)
CIJENA_OPSKRBA_VT = 0.097189
CIJENA_OPSKRBA_NT = 0.047688
CIJENA_DISTR_VT = 0.044446
CIJENA_DISTR_NT = 0.020514
CIJENA_PRIJENOS_VT = 0.021256
CIJENA_PRIJENOS_NT = 0.008175
CIJENA_OIE = 0.013239
CIJENA_SOLIDARNA = 0.003982
UKLJUCI_POPUST_SOLIDARNA = True

# Otkupna cijena viška predane energije (prema računu 08/2026: 59,79 € / 769 kWh)
CIJENA_OTKUPA_EUR_KWH = 0.077751

# Ulazni saldo s kojim se ušlo u SALDO_OD_MJESECA (2026-12)
POCETNI_SALDO_EUR = 219.48
SALDO_OD_MJESECA = "2026-12"

FIKS_OPSKRBA_MJ = 0.982
FIKS_MJERNA_MJ = 1.983
PDV_STOPA = 0.13

# Limit preuzete energije (P+) po ciklusu (01.10. - 31.03. i 01.04. - 30.09.)
LIMIT_CIKLU_PREUZETO_KWH = 3000.0
POCETNI_CIKLU_PREUZETO_KWH: dict[str, float] = {}


def _find_download_button(page):
    p_select = page.locator("ng-select").filter(has_text="P+").last
    if p_select.count() == 0:
        p_select = page.locator("ng-select").filter(has_text="P-").last
    if p_select.count() > 0:
        header_box = p_select.locator("xpath=ancestor::*[2]")
        btn = header_box.locator("button, a, [role='button']").first
        if btn.count() > 0:
            return btn
    return (
        page.locator("button")
        .filter(has_not_text="KRIVULJE")
        .filter(has_not_text="REGISTRI")
        .filter(has_not_text="OBRAČUN")
        .first
    )


def _click_p_minus_and_download(page):
    dropdown = page.locator("ng-select").filter(has_text="P+").last
    if dropdown.count() == 0:
        dropdown = page.locator("ng-select").filter(has_text="P-").last
    if dropdown.count() == 0:
        dropdown = page.locator("ng-select").last
    if dropdown.count() == 0:
        print("Napomena kod P-: nije pronađen ng-select za odabir P-.")
        return

    dropdown.scroll_into_view_if_needed(timeout=5000)
    dropdown.click(timeout=8000)
    page.wait_for_timeout(600)

    option = (
        page.locator(".ng-dropdown-panel .ng-option, [role='option'], .ng-option")
        .filter(has_text="P-")
        .first
    )
    if option.count() == 0:
        page.keyboard.press("ArrowDown")
        page.wait_for_timeout(300)
        page.keyboard.press("Enter")
    else:
        option.click(timeout=8000)

    page.wait_for_timeout(3500)
    try:
        page.wait_for_load_state("networkidle", timeout=8000)
    except Exception:
        pass

    btn = _find_download_button(page)
    btn.wait_for(state="visible", timeout=20000)
    with page.expect_download(timeout=25000) as dl2_info:
        btn.click()
    dl2 = dl2_info.value
    dl2.save_as(os.path.join(DOWNLOAD_DIR, "proizvodnja_P_minus.xlsx"))
    print("Skinuto P-:", dl2.suggested_filename)


def download_hep_files(user: str, password: str, omm: str):
    os.makedirs(DOWNLOAD_DIR, exist_ok=True)
    target_omm = omm.strip().lstrip("0")

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        context = browser.new_context(accept_downloads=True)
        page = context.new_page()

        page.goto(LOGIN_URL, wait_until="networkidle")
        page.locator('input[type="text"], input[name*="user"], input[id*="user"]').first.fill(user)
        page.locator('input[type="password"]').first.fill(password)
        page.locator('button[type="submit"], input[type="submit"]').first.click()
        page.wait_for_load_state("networkidle")

        page.get_by_text("Datum", exact=False).first.wait_for(timeout=20000)
        page.wait_for_timeout(2000)

        omm_item = page.locator(f"text=/{target_omm}/").first
        if omm_item.count() > 0:
            try:
                omm_item.click(timeout=5000)
                page.wait_for_timeout(1500)
            except Exception:
                pass

        download_btn = _find_download_button(page)
        download_btn.wait_for(state="visible", timeout=15000)
        with page.expect_download(timeout=25000) as dl1_info:
            download_btn.click()
        dl1 = dl1_info.value
        dl1.save_as(os.path.join(DOWNLOAD_DIR, "potrosnja_P_plus.xlsx"))
        print("Skinuto P+:", dl1.suggested_filename)

        try:
            _click_p_minus_and_download(page)
        except Exception as e:
            print("Napomena kod P-:", e)


def parse_number(val) -> float:
    if val is None:
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().replace(" ", "")
    if not s:
        return 0.0
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return 0.0


def _last_sunday_of_month(year: int, month: int) -> date:
    if month == 12:
        next_month_first = date(year + 1, 1, 1)
    else:
        next_month_first = date(year, month + 1, 1)
    last_day = next_month_first.fromordinal(next_month_first.toordinal() - 1)
    offset = (last_day.weekday() + 1) % 7
    return last_day.fromordinal(last_day.toordinal() - offset)


def _is_dst_hr(dt: datetime) -> bool:
    d = dt.date()
    dst_start = _last_sunday_of_month(d.year, 3)
    dst_end = _last_sunday_of_month(d.year, 10)
    return dst_start <= d < dst_end


def _parse_hep_date(raw_date) -> date | None:
    if raw_date is None:
        return None
    if isinstance(raw_date, datetime):
        return raw_date.date()
    if isinstance(raw_date, date):
        return raw_date
    if isinstance(raw_date, float) and raw_date.is_integer():
        s = str(int(raw_date))
    elif isinstance(raw_date, int):
        s = str(raw_date)
    else:
        s = str(raw_date).strip()

    if not s:
        return None

    if s.isdigit():
        if len(s) == 7:
            day, month, year = int(s[0]), int(s[1:3]), int(s[3:7])
            try:
                return date(year, month, day)
            except ValueError:
                return None
        if len(s) == 8:
            day, month, year = int(s[0:2]), int(s[2:4]), int(s[4:8])
            try:
                return date(year, month, day)
            except ValueError:
                return None

    for fmt in ("%d.%m.%Y", "%d.%m.%y", "%Y-%m-%d"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue

    m = re.search(r"(\d{1,2})\.(\d{1,2})\.(\d{2,4})", s)
    if m:
        day = int(m.group(1))
        month = int(m.group(2))
        year_raw = int(m.group(3))
        year = 2000 + year_raw if year_raw < 100 else year_raw
        try:
            return date(year, month, day)
        except ValueError:
            return None
    return None


def _parse_datum_time(raw_datum, raw_vrijeme=None) -> datetime | None:
    if isinstance(raw_datum, datetime):
        return raw_datum

    d = _parse_hep_date(raw_datum)
    if d is None and raw_datum is not None:
        s = str(raw_datum).strip()
        for fmt in (
            "%d.%m.%Y %H:%M:%S",
            "%d.%m.%Y %H:%M",
            "%d.%m.%y %H:%M:%S",
            "%d.%m.%y %H:%M",
            "%Y-%m-%d %H:%M:%S",
            "%Y-%m-%d %H:%M",
            "%Y-%m-%dT%H:%M:%S",
            "%Y-%m-%dT%H:%M",
        ):
            try:
                return datetime.strptime(s, fmt)
            except ValueError:
                continue

    if d is None:
        return None

    if isinstance(raw_vrijeme, datetime):
        return datetime.combine(d, raw_vrijeme.time())
    if isinstance(raw_vrijeme, time):
        return datetime.combine(d, raw_vrijeme)

    if raw_vrijeme is not None:
        t_str = str(raw_vrijeme).strip()
        for fmt in ("%H:%M:%S", "%H:%M"):
            try:
                return datetime.combine(d, datetime.strptime(t_str, fmt).time())
            except ValueError:
                continue
        m = re.search(r"(\d{1,2}):(\d{2})(?::(\d{2}))?", t_str)
        if m:
            h = int(m.group(1))
            mi = int(m.group(2))
            sec = int(m.group(3)) if m.group(3) else 0
            try:
                return datetime.combine(d, time(h, mi, sec))
            except ValueError:
                pass
    return datetime.combine(d, time(0, 0))


def _odredi_tarifu(obis: str, dt: datetime | None) -> str:
    obis_up = obis.upper()
    if "_T2" in obis_up or "NT" in obis_up:
        return "NT"
    if "_T1" in obis_up or "VT" in obis_up:
        return "VT"

    if dt is not None:
        minutes_from_midnight = dt.hour * 60 + dt.minute
        if _is_dst_hr(dt):
            if minutes_from_midnight >= 22 * 60 or minutes_from_midnight < 8 * 60:
                return "NT"
            return "VT"
        else:
            if minutes_from_midnight >= 21 * 60 or minutes_from_midnight < 7 * 60:
                return "NT"
            return "VT"
    return "VT"


def _izracunaj_trosak(potrosnja_vt: float, potrosnja_nt: float, proizvodnja_vt: float, proizvodnja_nt: float):
    diff_vt = potrosnja_vt - proizvodnja_vt
    diff_nt = potrosnja_nt - proizvodnja_nt

    neto_vt = round(max(0.0, diff_vt), 3)
    neto_nt = round(max(0.0, diff_nt), 3)
    neto_kwh = round(neto_vt + neto_nt, 3)

    visak_vt = round(max(0.0, -diff_vt), 3)
    visak_nt = round(max(0.0, -diff_nt), 3)
    visak_kwh = round(visak_vt)
