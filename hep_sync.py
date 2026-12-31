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
ARCHIVE_FILE = "kalendar_arhiva.json"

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
    visak_kwh = round(visak_vt + visak_nt, 3)

    sol_efektivna = 0.0 if UKLJUCI_POPUST_SOLIDARNA else CIJENA_SOLIDARNA
    jed_vt_bez_pdv = CIJENA_OPSKRBA_VT + CIJENA_DISTR_VT + CIJENA_PRIJENOS_VT + CIJENA_OIE + sol_efektivna
    jed_nt_bez_pdv = CIJENA_OPSKRBA_NT + CIJENA_DISTR_NT + CIJENA_PRIJENOS_NT + CIJENA_OIE + sol_efektivna

    jed_vt_sa_pdv = jed_vt_bez_pdv * (1.0 + PDV_STOPA)
    jed_nt_sa_pdv = jed_nt_bez_pdv * (1.0 + PDV_STOPA)

    trosak_vt_eur = round(neto_vt * jed_vt_sa_pdv, 2)
    trosak_nt_eur = round(neto_nt * jed_nt_sa_pdv, 2)
    fiksni_trosak_eur = round((FIKS_OPSKRBA_MJ + FIKS_MJERNA_MJ) * (1.0 + PDV_STOPA), 2)
    ukupni_trosak_sa_pdv_eur = round(trosak_vt_eur + trosak_nt_eur + fiksni_trosak_eur, 2)

    otkup_vt_eur = round(visak_vt * CIJENA_OTKUPA_EUR_KWH, 2)
    otkup_nt_eur = round(visak_nt * CIJENA_OTKUPA_EUR_KWH, 2)
    otkup_ukupno_eur = round(otkup_vt_eur + otkup_nt_eur, 2)

    bilanca_eur = round(otkup_ukupno_eur - ukupni_trosak_sa_pdv_eur, 2)

    return {
        "neto_kwh": neto_kwh,
        "neto_vt_kwh": neto_vt,
        "neto_nt_kwh": neto_nt,
        "visak_kwh": visak_kwh,
        "visak_vt_kwh": visak_vt,
        "visak_nt_kwh": visak_nt,
        "cijena_vt_eur_kwh": round(jed_vt_sa_pdv, 6),
        "cijena_nt_eur_kwh": round(jed_nt_sa_pdv, 6),
        "cijena_otkupa_eur_kwh": CIJENA_OTKUPA_EUR_KWH,
        "trosak_vt_eur": trosak_vt_eur,
        "trosak_nt_eur": trosak_nt_eur,
        "fiksni_trosak_eur": fiksni_trosak_eur,
        "ukupni_trosak_sa_pdv_eur": ukupni_trosak_sa_pdv_eur,
        "otkup_vt_eur": otkup_vt_eur,
        "otkup_nt_eur": otkup_nt_eur,
        "otkup_ukupno_eur": otkup_ukupno_eur,
        "bilanca_eur": bilanca_eur,
    }


def _pronadi_tablicu(ws):
    for idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
        row_str = [str(c).strip() if c is not None else "" for c in row]
        if any("datum" in c.lower() for c in row_str) and any(
            "energija" in c.lower()
            or "value" in c.lower()
            or "vrijednost" in c.lower()
            or "količina" in c.lower()
            for c in row_str
        ):
            obis_col = next(
                (i for i, h in enumerate(row_str) if "obis" in h.lower() or "registar" in h.lower() or "šifra" in h.lower()),
                None,
            )
            val_col = next((i for i, h in enumerate(row_str) if "energija" in h.lower()), None)
            if val_col is None:
                val_col = next(
                    (
                        i
                        for i, h in enumerate(row_str)
                        if ("vrijednost" in h.lower() and "snaga" not in h.lower())
                        or "value" in h.lower()
                        or "količina" in h.lower()
                    ),
                    None,
                )
            datum_col = next((i for i, h in enumerate(row_str) if "datum" in h.lower()), None)
            vrijeme_col = next((i for i, h in enumerate(row_str) if "vrijeme" in h.lower()), None)
            if val_col is not None:
                return idx, obis_col, val_col, datum_col, vrijeme_col
    return None


def read_xlsx_files(folder: str):
    files = glob.glob(os.path.join(folder, "*.xlsx"))
    potrosnja_vt = 0.0
    potrosnja_nt = 0.0
    proizvodnja_vt = 0.0
    proizvodnja_nt = 0.0
    datoteke_info = []
    unrecognized_logged = 0
    zadnji_datum: date | None = None

    for path in sorted(files):
        wb = load_workbook(path, data_only=True)
        ws = wb["Data"] if "Data" in wb.sheetnames else wb.active

        parsed_meta = _pronadi_tablicu(ws)
        if not parsed_meta:
            continue
        header_row_idx, obis_col, val_col, datum_col, vrijeme_col = parsed_meta

        file_sums = {}
        for row in ws.iter_rows(min_row=header_row_idx + 1, values_only=True):
            if not row or val_col >= len(row):
                continue
            val = parse_number(row[val_col])
            if val == 0.0:
                continue

            obis = (
                str(row[obis_col]).strip()
                if obis_col is not None and obis_col < len(row) and row[obis_col]
                else "NEPOZNATO"
            )
            raw_datum = row[datum_col] if datum_col is not None and datum_col < len(row) else None
            raw_vrijeme = row[vrijeme_col] if vrijeme_col is not None and vrijeme_col < len(row) else None
            dt = _parse_datum_time(raw_datum, raw_vrijeme)

            if dt is not None:
                if zadnji_datum is None or dt.date() > zadnji_datum:
                    zadnji_datum = dt.date()
            elif unrecognized_logged < 3:
                print("NEPREPOZNAT DATUM:", repr(raw_datum), repr(raw_vrijeme), "datoteka:", os.path.basename(path))
                unrecognized_logged += 1

            tarifa = _odredi_tarifu(obis, dt)

            key = (obis, tarifa)
            if key not in file_sums:
                file_sums[key] = {"kwh": 0.0, "count": 0}
            file_sums[key]["kwh"] += val
            file_sums[key]["count"] += 1

            is_minus = (
                ("A-" in obis.upper())
                or ("P-" in obis.upper())
                or ("minus" in os.path.basename(path).lower())
            )
            if is_minus:
                if tarifa == "NT":
                    proizvodnja_nt += val
                else:
                    proizvodnja_vt += val
            else:
                if tarifa == "NT":
                    potrosnja_nt += val
                else:
                    potrosnja_vt += val

        for (obis, tarifa), stats in file_sums.items():
            datoteke_info.append(
                {
                    "datoteka": os.path.basename(path),
                    "obis": obis,
                    "tarifa": tarifa,
                    "kwh": round(stats["kwh"], 3),
                    "zapisa": stats["count"],
                }
            )

    potrosnja_kwh = round(potrosnja_vt + potrosnja_nt, 3)
    proizvodnja_kwh = round(proizvodnja_vt + proizvodnja_nt, 3)
    obracun = _izracunaj_trosak(potrosnja_vt, potrosnja_nt, proizvodnja_vt, proizvodnja_nt)

    referentni_datum = zadnji_datum or datetime.now(timezone.utc).date()
    mjesec_kljuc = f"{referentni_datum.year:04d}-{referentni_datum.month:02d}"

    return {
        "mjesec": mjesec_kljuc,
        "zadnji_datum": referentni_datum.isoformat(),
        "potrosnja_kwh": potrosnja_kwh,
        "potrosnja_vt_kwh": round(potrosnja_vt, 3),
        "potrosnja_nt_kwh": round(potrosnja_nt, 3),
        "proizvodnja_kwh": proizvodnja_kwh,
        "proizvodnja_vt_kwh": round(proizvodnja_vt, 3),
        "proizvodnja_nt_kwh": round(proizvodnja_nt, 3),
        "razlika_plus_minus_kwh": round(potrosnja_kwh - proizvodnja_kwh, 3),
        **obracun,
        "izvori": datoteke_info,
    }


def azuriraj_kalendar_arhivu(folder: str):
    arhiva = {}
    if os.path.exists(ARCHIVE_FILE):
        try:
            with open(ARCHIVE_FILE, "r", encoding="utf-8") as f:
                loaded = json.load(f)
                if isinstance(loaded, dict):
                    arhiva = loaded
        except Exception:
            arhiva = {}

    dnevni_sati: dict[date, dict[str, list[float]]] = {}
    files = glob.glob(os.path.join(folder, "*.xlsx"))

    for path in sorted(files):
        wb = load_workbook(path, data_only=True)
        ws = wb["Data"] if "Data" in wb.sheetnames else wb.active
        parsed_meta = _pronadi_tablicu(ws)
        if not parsed_meta:
            continue
        header_row_idx, obis_col, val_col, datum_col, vrijeme_col = parsed_meta

        for row in ws.iter_rows(min_row=header_row_idx + 1, values_only=True):
            if not row or val_col >= len(row):
                continue
            val = parse_number(row[val_col])
            if val == 0.0:
                continue

            obis = (
                str(row[obis_col]).strip()
                if obis_col is not None and obis_col < len(row) and row[obis_col]
                else "NEPOZNATO"
            )
            raw_datum = row[datum_col] if datum_col is not None and datum_col < len(row) else None
            raw_vrijeme = row[vrijeme_col] if vrijeme_col is not None and vrijeme_col < len(row) else None
            dt = _parse_datum_time(raw_datum, raw_vrijeme)
            if dt is None:
                continue

            dan_obj = dt.date()
            sat_idx = max(0, min(23, dt.hour))

            if dan_obj not in dnevni_sati:
                dnevni_sati[dan_obj] = {
                    "p_plus": [0.0] * 24,
                    "p_minus": [0.0] * 24,
                }

            is_minus = (
                ("A-" in obis.upper())
                or ("P-" in obis.upper())
                or ("minus" in os.path.basename(path).lower())
            )
            if is_minus:
                dnevni_sati[dan_obj]["p_minus"][sat_idx] += val
            else:
                dnevni_sati[dan_obj]["p_plus"][sat_idx] += val

    for dan_obj in sorted(dnevni_sati.keys()):
        g_str = f"{dan_obj.year:04d}"
        m_str = f"{dan_obj.month:02d}"
        d_str = f"{dan_obj.day:02d}"

        p_plus_arr = [round(x, 3) for x in dnevni_sati[dan_obj]["p_plus"]]
        p_minus_arr = [round(x, 3) for x in dnevni_sati[dan_obj]["p_minus"]]

        arhiva.setdefault(g_str, {})
        arhiva[g_str].setdefault(m_str, {})
        arhiva[g_str][m_str][d_str] = {
            "datum": dan_obj.isoformat(),
            "p_minus": p_minus_arr,
            "p_minus_ukupno": round(sum(p_minus_arr), 3),
            "p_plus": p_plus_arr,
            "p_plus_ukupno": round(sum(p_plus_arr), 3),
        }

    with open(ARCHIVE_FILE, "w", encoding="utf-8") as f:
        json.dump(arhiva, f, ensure_ascii=False, indent=2, sort_keys=True)


def _izracunaj_ciklus(ref_date: date, povijest: dict) -> dict:
    if (ref_date.month, ref_date.day) >= (10, 1):
        naziv = "Zimski ciklus"
        raspon = "01.10. – 31.03."
        start_d = date(ref_date.year, 10, 1)
        end_d = date(ref_date.year + 1, 4, 1)
        ciklus_id = f"{ref_date.year}-10_{ref_date.year + 1}-03"
    elif (ref_date.month, ref_date.day) < (4, 1):
        naziv = "Zimski ciklus"
        raspon = "01.10. – 31.03."
        start_d = date(ref_date.year - 1, 10, 1)
        end_d = date(ref_date.year, 4, 1)
        ciklus_id = f"{ref_date.year - 1}-10_{ref_date.year}-03"
    else:
        naziv = "Ljetni ciklus"
        raspon = "01.04. – 30.09."
        start_d = date(ref_date.year, 4, 1)
        end_d = date(ref_date.year, 10, 1)
        ciklus_id = f"{ref_date.year}-04_{ref_date.year}-09"

    pocetno = float(POCETNI_CIKLU_PREUZETO_KWH.get(ciklus_id, 0.0) or 0.0)
    saldo_ciklusa = pocetno

    for m_kljuc, stavka in povijest.items():
        if not isinstance(stavka, dict):
            continue
        try:
            god, mj = map(int, str(m_kljuc).split("-"))
            prvi_dan_mj = date(god, mj, 1)
        except Exception:
            continue
        if start_d <= prvi_dan_mj < end_d:
            preuzeto_mj = float(stavka.get("preuzeto_kwh", stavka.get("potrosnja_kwh", 0.0)) or 0.0)
            predano_mj = float(stavka.get("predano_kwh", stavka.get("proizvodnja_kwh", 0.0)) or 0.0)
            saldo_ciklusa += max(0.0, preuzeto_mj - predano_mj)

    preuzeto_ciklus = round(max(0.0, saldo_ciklusa), 3)
    visak_ciklusa = round(max(0.0, -saldo_ciklusa), 3)
    preostalo = round(max(0.0, LIMIT_CIKLU_PREUZETO_KWH - preuzeto_ciklus), 3)
    prekoracenje = round(max(0.0, preuzeto_ciklus - LIMIT_CIKLU_PREUZETO_KWH), 3)
    postotak_stvarni = round((preuzeto_ciklus / LIMIT_CIKLU_PREUZETO_KWH) * 100.0, 1)
    postotak_bar = round(min(100.0, max(0.0, postotak_stvarni)), 1)
    preostalo_dana = max(0, (end_d - ref_date).days)

    return {
        "id": ciklus_id,
        "naziv": naziv,
        "raspon": raspon,
        "od_datum": start_d.isoformat(),
        "do_datum": end_d.isoformat(),
        "limit_kwh": LIMIT_CIKLU_PREUZETO_KWH,
        "preuzeto_kwh": preuzeto_ciklus,
        "visak_ciklusa_kwh": visak_ciklusa,
        "preostalo_kwh": preostalo,
        "prekoracenje_kwh": prekoracenje,
        "postotak": postotak_stvarni,
        "postotak_bar": postotak_bar,
        "preostalo_dana": preostalo_dana,
        "prekoraceno": prekoracenje > 0.0,
    }


def _azuriraj_povijest_i_saldo(summary: dict) -> tuple[dict, float]:
    povijest = {}
    if os.path.exists(HISTORY_FILE):
        try:
            with open(HISTORY_FILE, "r", encoding="utf-8") as f:
                loaded = json.load(f)
                if isinstance(loaded, dict):
                    povijest = loaded
        except Exception:
            povijest = {}

    mjesec = summary["mjesec"]
    povijest[mjesec] = {
        "zadnji_datum": summary["zadnji_datum"],
        "preuzeto_kwh": summary["potrosnja_kwh"],
        "predano_kwh": summary["proizvodnja_kwh"],
        "bilanca_eur": summary["bilanca_eur"],
        "trosak_eur": summary["ukupni_trosak_sa_pdv_eur"],
        "otkup_eur": summary["otkup_ukupno_eur"],
        "visak_kwh": summary["visak_kwh"],
        "neto_kwh": summary["neto_kwh"],
    }

    with open(HISTORY_FILE, "w", encoding="utf-8") as f:
        json.dump(povijest, f, ensure_ascii=False, indent=2, sort_keys=True)

    kumulativni_saldo = float(POCETNI_SALDO_EUR)
    for k in sorted(povijest.keys()):
        if str(k) >= SALDO_OD_MJESECA:
            b = float(povijest[k].get("bilanca_eur", 0.0))
            kumulativni_saldo = max(0.0, round(kumulativni_saldo + b, 2))

    ukupni_saldo = round(kumulativni_saldo, 2)
    return povijest, ukupni_saldo


def main():
    user = os.environ.get("HEP_USER", "").strip()
    password = os.environ.get("HEP_PASS", "").strip()
    omm = os.environ.get("OMM", "900237175").strip()

    if not user or not password:
        raise RuntimeError("Nedostaju HEP_USER ili HEP_PASS environment varijable.")

    download_hep_files(user, password, omm)
    summary = read_xlsx_files(DOWNLOAD_DIR)
    azuriraj_kalendar_arhivu(DOWNLOAD_DIR)
    povijest, ukupni_saldo = _azuriraj_povijest_i_saldo(summary)

    ref_date = date.fromisoformat(summary["zadnji_datum"])
    ciklus_info = _izracunaj_ciklus(ref_date, povijest)

    payload = {
        "omm": omm,
        **summary,
        "pocetni_saldo_eur": POCETNI_SALDO_EUR,
        "saldo_od_mjeseca": SALDO_OD_MJESECA,
        "ukupni_saldo_eur": ukupni_saldo,
        "ciklus": ciklus_info,
        "povijest_mjeseci": povijest,
        "azurirano_utc": datetime.now(timezone.utc).isoformat(),
    }

    with open(OUTPUT_FILE, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)

    print("Gotovo:", json.dumps(payload, ensure_ascii=False))


if __name__ == "__main__":
    main()
