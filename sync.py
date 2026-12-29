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
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        context = browser.new_context(accept_downloads=True)
        page = context.new_page()

        page.goto(LOGIN_URL, wait_until="networkidle")
        page.locator('input[type="text"], input[name*="user"], input[id*="user"]').first.fill(user)
        page.locator('input[type="password"]').first.fill(password)
        page.locator('button[type="submit"], input[type="submit"]').first.click()
        page.wait_for_load_state("networkidle")
        page.wait_for_timeout(3000)

        print("URL nakon prijave:", page.url)
        print("Naslov stranice:", page.title())

        controls = page.locator("select, input, button, a, [role='button'], [role='tab']").all()
            ctrl_info = []
            for el in controls[:60]:
                try:
                    tag = el.evaluate("e => e.tagName.toLowerCase()")
                    role = el.get_attribute("role") or ""
                    name = el.get_attribute("name") or el.get_attribute("id") or el.get_attribute("placeholder") or ""
                    txt = re.sub(r"\s+", " ", (el.inner_text() or "")).strip()
                    ctrl_info.append(f"{tag}[role={role}][name={name}]: '{txt}'")
                except Exception:
                    pass
            print("Kontrole na stranici:", ctrl_info)

        browser.close()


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
