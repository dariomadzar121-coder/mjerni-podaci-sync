import glob
import json
import os
import re
from datetime import datetime, timezone
from openpyxl import load_workbook
from playwright.sync_api import sync_playwright

LOGIN_URL = "https://mjerenje.hep.hr"
DOWNLOAD_DIR = "downloads"
OUTPUT_FILE = "podaci.json"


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
        omm_item = page.locator(f"text=/{target_omm}/").first
        if omm_item.count() > 0:
            try:
                omm_item.click(timeout=5000)
                page.wait_for_timeout(1500)
            except Exception:
                pass

       # Pronađi gumb za preuzimanje iznad tablice (pored P+ izbornika)
        p_select = page.locator("ng-select").filter(has_text="P+").last
        if p_select.count() > 0:
            # Gumb za preuzimanje nalazi se neposredno lijevo/ispred ng-select komponente u istom kontejneru
            download_btn = p_select.locator("xpath=preceding::button[1] | xpath=preceding::*[self::a or self::div or self::span][@role='button' or contains(@class,'btn') or contains(@class,'download')][1]").first
        else:
            download_btn = page.locator("button").filter(has_not_text="KRIVULJE").filter(has_not_text="REGISTRI").filter(has_not_text="OBRAČUN").first

        download_btn.wait_for(state="visible", timeout=10000)

        # Preuzmi datoteku za P+ (potrošnja)
        with page.expect_download(timeout=25000) as dl1_info:
            download_btn.click()
        dl1 = dl1_info.value
        dl1.save_as(os.path.join(DOWNLOAD_DIR, "potrosnja_P_plus.xlsx"))
        print("Skinuto P+:", dl1.suggested_filename)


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


def read_xlsx_files(folder: str):
    files = glob.glob(os.path.join(folder, "*.xlsx"))
    potrosnja_vt = 0.0
    potrosnja_nt = 0.0
    proizvodnja_vt = 0.0
    proizvodnja_nt = 0.0
    datoteke_info = []

    for path in sorted(files):
        wb = load_workbook(path, data_only=True)
        ws = wb.active

        headers = []
        header_row_idx = None
        for idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
            row_str = [str(c).strip() if c is not None else "" for c in row]
            if any("datum" in c.lower() for c in row_str) and any(
                "value" in c.lower() or "vrijednost" in c.lower() or "količina" in c.lower()
                for c in row_str
            ):
                headers = row_str
                header_row_idx = idx
                break

        if not headers:
            continue

        obis_col = next((i for i, h in enumerate(headers) if "registar" in h.lower() or "obis" in h.lower() or "šifra" in h.lower()), None)
        val_col = next((i for i, h in enumerate(headers) if "value" in h.lower() or "vrijednost" in h.lower() or "količina" in h.lower()), None)
        datum_col = next((i for i, h in enumerate(headers) if "datum" in h.lower()), None)

        if val_col is None:
            continue

        file_sums = {}
        for row in ws.iter_rows(min_row=header_row_idx + 1, values_only=True):
            if not row or val_col >= len(row):
                continue
            val = parse_number(row[val_col])
            if val == 0.0:
                continue

            obis = str(row[obis_col]).strip() if obis_col is not None and obis_col < len(row) and row[obis_col] else "NEPOZNATO"
            datum_str = str(row[datum_col]).strip() if datum_col is not None and datum_col < len(row) and row[datum_col] else ""

            # Odredi VT / NT prema tarifi ili vremenu ako nema oznake tarife
            tarifa = "VT"
            if "_T2" in obis or "NT" in obis.upper():
                tarifa = "NT"
            elif "_T1" in obis or "VT" in obis.upper():
                tarifa = "VT"
            else:
                m = re.search(r"(\d{1,2}):(\d{2})", datum_str)
                if m:
                    sat = int(m.group(1))
                    # Zimsko/standardno okvirno NT vs VT ako nije eksplicitno navedeno
                    if sat >= 22 or sat < 7:
                        tarifa = "NT"

            key = (obis, tarifa)
            if key not in file_sums:
                file_sums[key] = {"kwh": 0.0, "count": 0}
            file_sums[key]["kwh"] += val
            file_sums[key]["count"] += 1

            is_minus = ("A-" in obis.upper()) or ("P-" in obis.upper()) or ("minus" in os.path.basename(path).lower())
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

    return {
        "potrosnja_kwh": potrosnja_kwh,
        "potrosnja_vt_kwh": round(potrosnja_vt, 3),
        "potrosnja_nt_kwh": round(potrosnja_nt, 3),
        "proizvodnja_kwh": proizvodnja_kwh,
        "proizvodnja_vt_kwh": round(proizvodnja_vt, 3),
        "proizvodnja_nt_kwh": round(proizvodnja_nt, 3),
        "razlika_plus_minus_kwh": round(potrosnja_kwh - proizvodnja_kwh, 3),
        "izvori": datoteke_info,
    }


def main():
    user = os.environ.get("HEP_USER", "").strip()
    password = os.environ.get("HEP_PASS", "").strip()
    omm = os.environ.get("OMM", "900237175").strip()

    if not user or not password:
        raise RuntimeError("Nedostaju HEP_USER ili HEP_PASS environment varijable.")

    download_hep_files(user, password, omm)
    summary = read_xlsx_files(DOWNLOAD_DIR)

    payload = {
        "omm": omm,
        **summary,
        "azurirano_utc": datetime.now(timezone.utc).isoformat(),
    }

    with open(OUTPUT_FILE, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)

    print("Gotovo:", json.dumps(payload, ensure_ascii=False))


if __name__ == "__main__":
    main()
