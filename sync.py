import re
import glob
import json
import os
from datetime import datetime, timezone
import pandas as pd
from playwright.sync_api import sync_playwright

LOGIN_URL = "https://mjerenje.hep.hr/mjerenja/login"
DOWNLOAD_DIR = "downloads"


def parse_datum(val):
    s = str(val).strip().zfill(8)
    return pd.to_datetime(s, format="%d%m%Y", errors="coerce")


def classify_tariff_winter(t_str):
    # 15-minutni interval završava u vremenu t_str; početak je 15 min ranije
    t = pd.to_datetime(str(t_str).strip(), format="%H:%M:%S", errors="coerce")
    if pd.isna(t):
        return "VT"
    start = t - pd.Timedelta(minutes=15)
    minutes_from_midnight = start.hour * 60 + start.minute
    # Zimski režim: VT 07:00 (420 min) do 21:00 (1260 min), ostalo NT
    if 420 <= minutes_from_midnight < 1260:
        return "VT"
    return "NT"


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

        # Pričekaj da se učita tablica i mjerno mjesto
        page.get_by_text("Datum", exact=False).first.wait_for(timeout=20000)
        page.wait_for_timeout(2000)

        # Ako postoji više mjernih mjesta na listi, klikni ono koje odgovara OMM-u
        omm_item = page.locator("text=/0?900237175/").first
        if omm_item.count() > 0:
            try:
                omm_item.click(timeout=5000)
                page.wait_for_timeout(1500)
            except Exception:
                pass

        # Pronađi gumb za preuzimanje iznad tablice (blizu 'P+' / 'P-')
        p_toggle = page.locator("button, [role='button'], div").filter(has_text=re.compile(r"^P\+$")).first
        # Gumb za download je prethodni/susjedni gumb ili ikona u istom retku
        row_buttons = p_toggle.locator("xpath=ancestor::*[2]//button").all()
        download_btn = row_buttons[0] if len(row_buttons) >= 2 else page.locator("button").filter(has_not_text="KRIVULJE").filter(has_not_text="REGISTRI").filter(has_not_text="OBRAČUN").nth(1)

        # 1. Preuzmi P+ (potrošnja)
        with page.expect_download(timeout=20000) as dl1_info:
            download_btn.click()
        dl1 = dl1_info.value
        dl1.save_as(os.path.join(DOWNLOAD_DIR, "potrosnja_P_plus.xlsx"))
        print("Skinuto P+:", dl1.suggested_filename)

      # 2. Prebaci na P- (proizvodnja) i preuzmi drugu datoteku
    try:
        p_select = page.locator("ng-select").filter(has_text="P+").last
        if p_select.count() > 0:
            p_select.locator(".ng-arrow-wrapper, .ng-value-container, input[role='combobox']").first.click(timeout=5000)
        else:
            page.get_by_text("P+", exact=True).last.click(timeout=5000, force=True)

        page.wait_for_timeout(600)

        minus_opt = page.locator(".ng-dropdown-panel .ng-option").filter(has_text="P-").first
        if minus_opt.count() == 0:
            minus_opt = page.get_by_role("option", name=re.compile(r"P-", re.I)).first
        minus_opt.click(timeout=5000)
        page.wait_for_timeout(2500)

        with page.expect_download(timeout=15000) as dl2_info:
            download_btn.click()
        dl2 = dl2_info.value
        dl2.save_as(os.path.join(DOWNLOAD_DIR, "proizvodnja_P_minus.xlsx"))
        print("Skinuto P-:", dl2.suggested_filename)
    except Exception as e:
        print("Napomena kod P-:", e)

        try:
            context.close()
            browser.close()
        except Exception:
            pass

def read_xlsx_files(folder: str):
    files = glob.glob(os.path.join(folder, "*.xlsx"))
    potrosnja_vt = 0.0
    potrosnja_nt = 0.0
    proizvodnja_vt = 0.0
    proizvodnja_nt = 0.0
    datoteke_info = []

    for f in files:
        xls = pd.ExcelFile(f)
        if "Data" not in xls.sheet_names:
            continue
        df = pd.read_excel(f, sheet_name="Data")
        if df.empty or "OBIS" not in df.columns or "Vrijednost energija" not in df.columns:
            continue

        konst = df["Konstanta"] if "Konstanta" in df.columns else 1
        df["kwh"] = pd.to_numeric(df["Vrijednost energija"], errors="coerce").fillna(0) * pd.to_numeric(
            konst, errors="coerce"
        ).fillna(1)
        df["tarifa"] = df["Vrijeme"].apply(classify_tariff_winter) if "Vrijeme" in df.columns else "VT"

        basename = os.path.basename(f).lower()
        is_all_places = basename.startswith("sva mjerna mjesta")

        for (obis, tarifa), grp in df.groupby(["OBIS", "tarifa"]):
            obis_clean = str(obis).strip()
            tarifa_clean = str(tarifa).strip()
            suma = float(grp["kwh"].sum())

            if not is_all_places:
                if obis_clean == "LP: A+_T0":
                    if tarifa_clean == "NT":
                        potrosnja_nt += suma
                    else:
                        potrosnja_vt += suma
                elif obis_clean == "LP: A-_T0":
                    if tarifa_clean == "NT":
                        proizvodnja_nt += suma
                    else:
                        proizvodnja_vt += suma

            datoteke_info.append({
                "datoteka": os.path.basename(f),
                "obis": obis_clean,
                "tarifa": tarifa_clean,
                "kwh": round(suma, 3),
                "zapisa": int(len(grp)),
            })

    potrosnja_ukupno = round(potrosnja_vt + potrosnja_nt, 3)
    proizvodnja_ukupno = round(proizvodnja_vt + proizvodnja_nt, 3)

    return {
        "omm": os.environ.get("OMM", "900237175"),
        "potrosnja_kwh": potrosnja_ukupno,
        "potrosnja_vt_kwh": round(potrosnja_vt, 3),
        "potrosnja_nt_kwh": round(potrosnja_nt, 3),
        "proizvodnja_kwh": proizvodnja_ukupno,
        "proizvodnja_vt_kwh": round(proizvodnja_vt, 3),
        "proizvodnja_nt_kwh": round(proizvodnja_nt, 3),
        "razlika_plus_minus_kwh": round(potrosnja_ukupno - proizvodnja_ukupno, 3),
        "azurirano_utc": datetime.now(timezone.utc).isoformat(),
        "izvori": datoteke_info,
    }


def main():
    user = os.environ.get("HEP_USER", "")
    password = os.environ.get("HEP_PASS", "")

    if user and password:
        download_hep_files(user, password, os.environ.get("OMM", "900237175"))

    result = read_xlsx_files(DOWNLOAD_DIR)
    with open("podaci.json", "w", encoding="utf-8") as out:
        json.dump(result, out, ensure_ascii=False, indent=2)
    print("Gotovo:", json.dumps(result, ensure_ascii=False))


if __name__ == "__main__":
    main()
