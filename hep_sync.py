import glob
import json
import os
import re
from datetime import date, datetime, time, timedelta, timezone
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


def _normaliziraj_interval_dt(dt: datetime) -> tuple[date, int]:
    """Vraća (kalendarski_dan, sat_0_23); ponoćni 00:00:00 pripisuje prethodnom danu (sat 23)."""
    if dt.hour == 0 and dt.minute == 0 and dt.second == 0:
        return dt.date() - timedelta(days=1), 23

    total_min = dt.hour * 60 + dt.minute
    hour_idx = max(0, min(23, (total_min - 1) // 60))
    return dt.date(), hour_idx


def _wait_portal_settled(page, ms: int = 2000):
    page.wait_for_timeout(ms)
    try:
        page.wait_for_load_state("networkidle", timeout=8000)
    except Exception:
        pass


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


def _select_register_and_download(page, register_label: str, filename: str, label_log: str):
    dropdown = page.locator("ng-select").filter(has_text="P+").last
    if dropdown.count() == 0:
        dropdown = page.locator("ng-select").filter(has_text="P-").last
    if dropdown.count() == 0:
        dropdown = page.locator("ng-select").last
    if dropdown.count() == 0:
        print(f"Napomena kod {register_label}: nije pronađen ng-select.")
        return

    current_txt = (dropdown.inner_text() or "").strip()
    if register_label not in current_txt:
        dropdown.scroll_into_view_if_needed(timeout=5000)
        dropdown.click(timeout=8000)
        page.wait_for_timeout(600)

        option = (
            page.locator(".ng-dropdown-panel .ng-option, [role='option'], .ng-option")
            .filter(has_text=register_label)
            .first
        )
        if option.count() == 0:
            page.keyboard.press("ArrowDown")
            page.wait_for_timeout(300)
            page.keyboard.press("Enter")
        else:
            option.click(timeout=8000)

        _wait_portal_settled(page, 3500)

    btn = _find_download_button(page)
    btn.wait_for(state="visible", timeout=20000)
    with page.expect_download(timeout=25000) as dl_info:
        btn.click()
    dl = dl_info.value
    dl.save_as(os.path.join(DOWNLOAD_DIR, filename))
    print(f"Skinuto {label_log}:", dl.suggested_filename)


def _try_select_previous_month(page) -> bool:
    """Pokuša odabrati prethodni mjesec u ng-selectu ako postoji izbor mjeseca/godine."""
    today = datetime.now(timezone.utc).date()
    prev_y, prev_m = (today.year - 1, 12) if today.month == 1 else (today.year, today.month - 1)
    targets = [f"{prev_m:02d}.{prev_y}", f"{prev_m}/{prev_y}", f"{prev_y}-{prev_m:02d}"]

    selects = page.locator("ng-select")
    for i in range(selects.count()):
        dd = selects.nth(i)
        txt = (dd.inner_text() or "").strip()
        if "P+" in txt or "P-" in txt:
            continue
        if re.search(r"\b\d{1,2}[./-]\d{4}\b|\b\d{4}-\d{2}\b", txt):
            try:
                dd.scroll_into_view_if_needed(timeout=3000)
                dd.click(timeout=5000)
                page.wait_for_timeout(500)
                for t in targets:
                    opt = page.locator(".ng-dropdown-panel .ng-option, [role='option'], .ng-option").filter(has_text=t).first
                    if opt.count() > 0:
                        opt.click(timeout=5000)
                        _wait_portal_settled(page, 3500)
                        print("Odabran prethodni mjesec na portalu:", t)
                        return True
                page.keyboard.press("Escape")
            except Exception:
                pass
    return False


def download_hep_files(user: str, password: str, omm: str):
    os.makedirs(DOWNLOAD_DIR, exist_ok=True)
    for old_f in glob.glob(os.path.join(DOWNLOAD_DIR, "*.xlsx")):
        try:
            os.remove(old_f)
        except Exception:
            pass

    target_omm = omm.strip().lstrip("0")
    today = datetime.now(timezone.utc).date()
    current_ym_dot = f"{today.month:02d}.{today.year}"
    current_ym_dash = f"{today.year}-{today.month:02d}"

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        context = browser.new_context(accept_downloads=True)
        page = context.new_page()

        page.goto(LOGIN_URL, wait_until="networkidle")
        page.locator('input[type="text"], input[name*="user"], input[id*="user"]').first.fill(user)
        page.locator('input[type="password"]').first.fill(password)
        page.locator('button[type="submit"], input[type="submit"]').first.click()
        _wait_portal_settled(page, 2500)

        page.get_by_text("Datum", exact=False).first.wait_for(timeout=20000)
        _wait_portal_settled(page, 2500)

        omm_item = page.locator(f"text=/{target_omm}/").first
        if omm_item.count() > 0:
            try:
                omm_item.click(timeout=5000)
                _wait_portal_settled(page, 2500)
            except Exception:
                pass

        # 1) Zadani pogled na portalu (P+ pa P-)
        download_btn = _find_download_button(page)
        download_btn.wait_for(state="visible", timeout=15000)
        with page.expect_download(timeout=25000) as dl1_info:
            download_btn.click()
        dl1 = dl1_info.value
        dl1.save_as(os.path.join(DOWNLOAD_DIR, "potrosnja_P_plus.xlsx"))
        print("Skinuto P+:", dl1.suggested_filename)

        try:
            _select_register_and_download(page, "P-", "proizvodnja_P_minus.xlsx", "P-")
        except Exception as e:
            print("Napomena kod P-:", e)

        # 2) Ako je na portalu otvoren tekući mjesec, pokušaj povući i prethodni mjesec
        fname1 = dl1.suggested_filename or ""
        is_current_month_view = (
            current_ym_dot in fname1
            or current_ym_dash in fname1
            or today.day <= 5
        )
        if is_current_month_view and _try_select_previous_month(page):
            try:
                _select_register_and_download(
                    page, "P+", "potrosnja_P_plus_prev.xlsx", "P+ (prethodni mjesec)"
                )
                _select_register_and_download(
                    page, "P-", "proizvodnja_P_minus_prev.xlsx", "P- (prethodni mjesec)"
                )
            except Exception as e:
                print("Napomena kod prethodnog mjeseca:", e)

        browser.close()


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


def _napravi_mjesecni_summary(ym: str, bucket: dict) -> dict:
    p_vt = round(bucket["p_vt"], 3)
    p_nt = round(bucket["p_nt"], 3)
    g_vt = round(bucket["g_vt"], 3)
    g_nt = round(bucket["g_nt"], 3)

    potrosnja_kwh = round(p_vt + p_nt, 3)
    proizvodnja_kwh = round(g_vt + g_nt, 3)
    obracun = _izracunaj_trosak(p_vt, p_nt, g_vt, g_nt)
    ref_d = bucket["zadnji_datum"] or datetime.now(timezone.utc).date()

    izvori = [
        {
            "datoteka": f_name,
            "obis": obis_s,
            "tarifa": tar_s,
            "kwh": round(st["kwh"], 3),
            "zapisa": st["count"],
        }
        for (f_name, obis_s, tar_s), st in sorted(bucket["file_sums"].items())
    ]

    return {
        "mjesec": ym,
        "zadnji_datum": ref_d.isoformat(),
        "potrosnja_kwh": potrosnja_kwh,
        "potrosnja_vt_kwh": p_vt,
        "potrosnja_nt_kwh": p_nt,
        "proizvodnja_kwh": proizvodnja_kwh,
        "proizvodnja_vt_kwh": g_vt,
        "proizvodnja_nt_kwh": g_nt,
        "max_snaga_plus_kw": round(float(bucket.get("max_snaga_plus_kw", 0.0) or 0.0), 4),
        "max_snaga_minus_kw": round(float(bucket.get("max_snaga_minus_kw", 0.0) or 0.0), 4),
        "razlika_plus_minus_kwh": round(potrosnja_kwh - proizvodnja_kwh, 3),
        **obracun,
        "izvori": izvori,
    }


def read_xlsx_by_month(folder: str) -> dict[str, dict]:
    files = glob.glob(os.path.join(folder, "*.xlsx"))
    buckets: dict[str, dict] = {}
    unrecognized_logged = 0

    def ensure_bucket(ym: str) -> dict:
        if ym not in buckets:
            buckets[ym] = {
                "p_vt": 0.0,
                "p_nt": 0.0,
                "g_vt": 0.0,
                "g_nt": 0.0,
                "max_snaga_plus_kw": 0.0,
                "max_snaga_minus_kw": 0.0,
                "zadnji_datum": None,
                "file_sums": {},
            }
        return buckets[ym]

    for path in sorted(files):
        wb = load_workbook(path, data_only=True)
        ws = wb["Data"] if "Data" in wb.sheetnames else wb.active

        headers = []
        header_row_idx = None
        for idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
            row_str = [str(c).strip() if c is not None else "" for c in row]
            if any("datum" in c.lower() for c in row_str) and any(
                "energija" in c.lower()
                or "snaga" in c.lower()
                or "value" in c.lower()
                or "vrijednost" in c.lower()
                or "količina" in c.lower()
                for c in row_str
            ):
                headers = row_str
                header_row_idx = idx
                break

        if not headers:
            continue

        obis_col = next(
            (i for i, h in enumerate(headers) if "obis" in h.lower() or "registar" in h.lower() or "šifra" in h.lower()),
            None,
        )
        val_col = next((i for i, h in enumerate(headers) if "energija" in h.lower()), None)
        if val_col is None:
            val_col = next(
                (
                    i
                    for i, h in enumerate(headers)
                    if ("vrijednost" in h.lower() and "snaga" not in h.lower())
                    or "value" in h.lower()
                    or "količina" in h.lower()
                ),
                None,
            )
        snaga_col = next((i for i, h in enumerate(headers) if "snaga" in h.lower()), None)
        datum_col = next((i for i, h in enumerate(headers) if "datum" in h.lower()), None)
        vrijeme_col = next((i for i, h in enumerate(headers) if "vrijeme" in h.lower()), None)

        if val_col is None and snaga_col is None:
            continue

        fname = os.path.basename(path)
        file_min_d: date | None = None
        file_max_d: date | None = None

        for row in ws.iter_rows(min_row=header_row_idx + 1, values_only=True):
            if not row:
                continue
            val = parse_number(row[val_col]) if (val_col is not None and val_col < len(row)) else 0.0
            snaga_val = parse_number(row[snaga_col]) if (snaga_col is not None and snaga_col < len(row)) else 0.0
            raw_datum = row[datum_col] if datum_col is not None and datum_col < len(row) else None
            raw_vrijeme = row[vrijeme_col] if vrijeme_col is not None and vrijeme_col < len(row) else None
            dt = _parse_datum_time(raw_datum, raw_vrijeme)

            if dt is None:
                if (val != 0.0 or snaga_val != 0.0) and unrecognized_logged < 3:
                    print("NEPREPOZNAT DATUM:", repr(raw_datum), repr(raw_vrijeme), "datoteka:", fname)
                    unrecognized_logged += 1
                continue

            d, _ = _normaliziraj_interval_dt(dt)
            if file_min_d is None or d < file_min_d:
                file_min_d = d
            if file_max_d is None or d > file_max_d:
                file_max_d = d

            if val == 0.0 and snaga_val == 0.0:
                continue

            ym = f"{d.year:04d}-{d.month:02d}"
            b = ensure_bucket(ym)
            if b["zadnji_datum"] is None or d > b["zadnji_datum"]:
                b["zadnji_datum"] = d

            obis = (
                str(row[obis_col]).strip()
                if obis_col is not None and obis_col < len(row) and row[obis_col]
                else "NEPOZNATO"
            )
            tarifa = _odredi_tarifu(obis, dt)
            is_minus = (
                ("A-" in obis.upper())
                or ("P-" in obis.upper())
                or ("minus" in fname.lower())
            )

            if is_minus:
                if snaga_val > b["max_snaga_minus_kw"]:
                    b["max_snaga_minus_kw"] = snaga_val
            else:
                if snaga_val > b["max_snaga_plus_kw"]:
                    b["max_snaga_plus_kw"] = snaga_val

            if val != 0.0:
                f_key = (fname, obis, tarifa)
                if f_key not in b["file_sums"]:
                    b["file_sums"][f_key] = {"kwh": 0.0, "count": 0}
                b["file_sums"][f_key]["kwh"] += val
                b["file_sums"][f_key]["count"] += 1

                if is_minus:
                    if tarifa == "NT":
                        b["g_nt"] += val
                    else:
                        b["g_vt"] += val
                else:
                    if tarifa == "NT":
                        b["p_nt"] += val
                    else:
                        b["p_vt"] += val

        print(f"Datoteka {fname}: raspon datuma {file_min_d} .. {file_max_d}")

    return {ym: _napravi_mjesecni_summary(ym, buckets[ym]) for ym in sorted(buckets.keys())}


def _azuriraj_kalendar_arhivu(folder: str) -> dict:
    """Učita kalendar_arhiva.json i ažurira satne (0-23) i dnevne vrijednosti (energija i snaga) iz .xlsx datoteka."""
    arhiva: dict = {}
    if os.path.exists(ARCHIVE_FILE):
        try:
            with open(ARCHIVE_FILE, "r", encoding="utf-8") as f:
                loaded = json.load(f)
                if isinstance(loaded, dict):
                    arhiva = loaded
        except Exception:
            arhiva = {}

    files = glob.glob(os.path.join(folder, "*.xlsx"))
    interval_energy_map: dict[tuple[str, str, str], float] = {}
    interval_power_map: dict[tuple[str, str, str], float] = {}

    for path in sorted(files):
        wb = load_workbook(path, data_only=True)
        ws = wb["Data"] if "Data" in wb.sheetnames else wb.active

        headers = []
        header_row_idx = None
        for idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
            row_str = [str(c).strip() if c is not None else "" for c in row]
            if any("datum" in c.lower() for c in row_str) and any(
                "energija" in c.lower()
                or "snaga" in c.lower()
                or "value" in c.lower()
                or "vrijednost" in c.lower()
                or "količina" in c.lower()
                for c in row_str
            ):
                headers = row_str
                header_row_idx = idx
                break

        if not headers:
            continue

        obis_col = next(
            (i for i, h in enumerate(headers) if "obis" in h.lower() or "registar" in h.lower() or "šifra" in h.lower()),
            None,
        )
        val_col = next((i for i, h in enumerate(headers) if "energija" in h.lower()), None)
        if val_col is None:
            val_col = next(
                (
                    i
                    for i, h in enumerate(headers)
                    if ("vrijednost" in h.lower() and "snaga" not in h.lower())
                    or "value" in h.lower()
                    or "količina" in h.lower()
                ),
                None,
            )
        snaga_col = next((i for i, h in enumerate(headers) if "snaga" in h.lower()), None)
        datum_col = next((i for i, h in enumerate(headers) if "datum" in h.lower()), None)
        vrijeme_col = next((i for i, h in enumerate(headers) if "vrijeme" in h.lower()), None)

        if val_col is None and snaga_col is None:
            continue

        fname = os.path.basename(path)
        for row in ws.iter_rows(min_row=header_row_idx + 1, values_only=True):
            if not row:
                continue
            val = parse_number(row[val_col]) if (val_col is not None and val_col < len(row)) else 0.0
            snaga_val = parse_number(row[snaga_col]) if (snaga_col is not None and snaga_col < len(row)) else 0.0
            raw_datum = row[datum_col] if datum_col is not None and datum_col < len(row) else None
            raw_vrijeme = row[vrijeme_col] if vrijeme_col is not None and vrijeme_col < len(row) else None
            dt = _parse_datum_time(raw_datum, raw_vrijeme)
            if dt is None:
                continue

            obis = (
                str(row[obis_col]).strip()
                if obis_col is not None and obis_col < len(row) and row[obis_col]
                else ""
            )
            is_minus = (
                ("A-" in obis.upper())
                or ("P-" in obis.upper())
                or ("minus" in fname.lower())
            )
            smjer = "minus" if is_minus else "plus"

            d, hour_idx = _normaliziraj_interval_dt(dt)
            v_key = f"{dt.hour:02d}:{dt.minute:02d}:{dt.second:02d}"
            key = (d.isoformat(), smjer, f"{v_key}_{hour_idx}")
            interval_energy_map[key] = val
            interval_power_map[key] = max(interval_power_map.get(key, 0.0), snaga_val)

    dnevni_satni: dict[str, dict] = {}
    all_keys = set(interval_energy_map.keys()) | set(interval_power_map.keys())
    for (d_iso, smjer, slot_key) in all_keys:
        hour_idx = int(slot_key.rsplit("_", 1)[1])
        rec = dnevni_satni.setdefault(
            d_iso,
            {
                "p_plus": [0.0] * 24,
                "p_plus_ukupno": 0.0,
                "p_minus": [0.0] * 24,
                "p_minus_ukupno": 0.0,
                "snaga_plus": [0.0] * 24,
                "snaga_minus": [0.0] * 24,
                "max_snaga_plus_kw": 0.0,
                "max_snaga_minus_kw": 0.0,
            },
        )
        e_val = interval_energy_map.get((d_iso, smjer, slot_key), 0.0)
        p_val = interval_power_map.get((d_iso, smjer, slot_key), 0.0)
        if smjer == "minus":
            rec["p_minus"][hour_idx] += e_val
            if p_val > rec["snaga_minus"][hour_idx]:
                rec["snaga_minus"][hour_idx] = p_val
        else:
            rec["p_plus"][hour_idx] += e_val
            if p_val > rec["snaga_plus"][hour_idx]:
                rec["snaga_plus"][hour_idx] = p_val

    for d_iso, rec in sorted(dnevni_satni.items()):
        p_sum_raw = sum(rec["p_plus"])
        m_sum_raw = sum(rec["p_minus"])
        sp_max_raw = max(rec["snaga_plus"]) if rec["snaga_plus"] else 0.0
        sm_max_raw = max(rec["snaga_minus"]) if rec["snaga_minus"] else 0.0
        if d_iso.endswith("-01-01") and (p_sum_raw + m_sum_raw + sp_max_raw + sm_max_raw) == 0.0:
            continue

        rec["p_plus"] = [round(float(x), 4) for x in rec["p_plus"]]
        rec["p_minus"] = [round(float(x), 4) for x in rec["p_minus"]]
        rec["p_plus_ukupno"] = round(sum(rec["p_plus"]), 4)
        rec["p_minus_ukupno"] = round(sum(rec["p_minus"]), 4)
        rec["snaga_plus"] = [round(float(x), 4) for x in rec["snaga_plus"]]
        rec["snaga_minus"] = [round(float(x), 4) for x in rec["snaga_minus"]]
        rec["max_snaga_plus_kw"] = round(max(rec["snaga_plus"]), 4)
        rec["max_snaga_minus_kw"] = round(max(rec["snaga_minus"]), 4)

        y_s, m_s, d_s = d_iso.split("-")
        arhiva.setdefault(y_s, {}).setdefault(m_s, {})[d_s] = rec

    with open(ARCHIVE_FILE, "w", encoding="utf-8") as f:
        json.dump(arhiva, f, ensure_ascii=False, indent=2, sort_keys=True)

    return arhiva


def _odaberi_aktivni_mjesec(monthly_summaries: dict[str, dict], povijest: dict) -> dict:
    mjeseci_sa_prometom = [
        ym
        for ym in sorted(monthly_summaries.keys())
        if (monthly_summaries[ym]["potrosnja_kwh"] + monthly_summaries[ym]["proizvodnja_kwh"]) > 0.5
    ]
    if mjeseci_sa_prometom:
        return monthly_summaries[mjeseci_sa_prometom[-1]]

    for k in reversed(sorted(povijest.keys())):
        st = povijest[k]
        if isinstance(st, dict):
            p = float(st.get("preuzeto_kwh", 0.0) or 0.0)
            g = float(st.get("predano_kwh", 0.0) or 0.0)
            if (p + g) > 0.0:
                obracun = _izracunaj_trosak(p, 0.0, g, 0.0)
                return {
                    "mjesec": str(k),
                    "zadnji_datum": str(st.get("zadnji_datum") or datetime.now(timezone.utc).date().isoformat()),
                    "potrosnja_kwh": round(p, 3),
                    "potrosnja_vt_kwh": round(p, 3),
                    "potrosnja_nt_kwh": 0.0,
                    "proizvodnja_kwh": round(g, 3),
                    "proizvodnja_vt_kwh": round(g, 3),
                    "proizvodnja_nt_kwh": 0.0,
                    "max_snaga_plus_kw": round(float(st.get("max_snaga_plus_kw", 0.0) or 0.0), 4),
                    "max_snaga_minus_kw": round(float(st.get("max_snaga_minus_kw", 0.0) or 0.0), 4),
                    "razlika_plus_minus_kwh": round(p - g, 3),
                    **obracun,
                    "izvori": [],
                }

    today_str = datetime.now(timezone.utc).date().isoformat()
    return {
        "mjesec": today_str[:7],
        "zadnji_datum": today_str,
        "potrosnja_kwh": 0.0,
        "potrosnja_vt_kwh": 0.0,
        "potrosnja_nt_kwh": 0.0,
        "proizvodnja_kwh": 0.0,
        "proizvodnja_vt_kwh": 0.0,
        "proizvodnja_nt_kwh": 0.0,
        "max_snaga_plus_kw": 0.0,
        "max_snaga_minus_kw": 0.0,
        "razlika_plus_minus_kwh": 0.0,
        **_izracunaj_trosak(0.0, 0.0, 0.0, 0.0),
        "izvori": [],
    }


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


def _azuriraj_povijest_i_saldo(monthly_summaries: dict[str, dict]) -> tuple[dict, float]:
    povijest = {}
    if os.path.exists(HISTORY_FILE):
        try:
            with open(HISTORY_FILE, "r", encoding="utf-8") as f:
                loaded = json.load(f)
                if isinstance(loaded, dict):
                    povijest = loaded
        except Exception:
            povijest = {}

    for ym, m_sum in sorted(monthly_summaries.items()):
        novi_p = float(m_sum["potrosnja_kwh"])
        novi_g = float(m_sum["proizvodnja_kwh"])
        if (novi_p + novi_g) == 0.0:
            continue

        postojeci = povijest.get(ym)
        if isinstance(postojeci, dict):
            stari_p = float(postojeci.get("preuzeto_kwh", 0.0) or 0.0)
            stari_g = float(postojeci.get("predano_kwh", 0.0) or 0.0)
            stari_datum = str(postojeci.get("zadnji_datum", ""))
            novi_datum = str(m_sum["zadnji_datum"])
            if (novi_p + novi_g) < (stari_p + stari_g) and novi_datum <= stari_datum:
                continue

        stari_sp = float(postojeci.get("max_snaga_plus_kw", 0.0) or 0.0) if isinstance(postojeci, dict) else 0.0
        stari_sm = float(postojeci.get("max_snaga_minus_kw", 0.0) or 0.0) if isinstance(postojeci, dict) else 0.0

        povijest[ym] = {
            "zadnji_datum": m_sum["zadnji_datum"],
            "preuzeto_kwh": m_sum["potrosnja_kwh"],
            "predano_kwh": m_sum["proizvodnja_kwh"],
            "max_snaga_plus_kw": round(max(stari_sp, float(m_sum.get("max_snaga_plus_kw", 0.0) or 0.0)), 4),
            "max_snaga_minus_kw": round(max(stari_sm, float(m_sum.get("max_snaga_minus_kw", 0.0) or 0.0)), 4),
            "bilanca_eur": m_sum["bilanca_eur"],
            "trosak_eur": m_sum["ukupni_trosak_sa_pdv_eur"],
            "otkup_eur": m_sum["otkup_ukupno_eur"],
            "visak_kwh": m_sum["visak_kwh"],
            "neto_kwh": m_sum["neto_kwh"],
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
    monthly_summaries = read_xlsx_by_month(DOWNLOAD_DIR)
    _azuriraj_kalendar_arhivu(DOWNLOAD_DIR)
    povijest, ukupni_saldo = _azuriraj_povijest_i_saldo(monthly_summaries)
    active_summary = _odaberi_aktivni_mjesec(monthly_summaries, povijest)

    ref_date = date.fromisoformat(active_summary["zadnji_datum"])
    ciklus_info = _izracunaj_ciklus(ref_date, povijest)

    payload = {
        "omm": omm,
        **active_summary,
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
