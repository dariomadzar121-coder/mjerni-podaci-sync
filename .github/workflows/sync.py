import json
import os
from datetime import datetime
from pathlib import Path

DATA_FILE = Path("data.json")
HEP_DATA_FILE = Path("podaci.json")


def load_json(path: Path) -> dict:
    if path.exists():
        try:
            with path.open("r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, dict):
                    return data
        except Exception as e:
            print(f"Upozorenje pri čitanju {path}: {e}")
    return {}


def build_hep_summary(hep_raw: dict) -> dict | None:
    if not hep_raw:
        return None
    return {
        "omm": hep_raw.get("omm"),
        "mjesec": hep_raw.get("mjesec"),
        "zadnji_datum": hep_raw.get("zadnji_datum"),
        "preuzeto_kwh": hep_raw.get("potrosnja_kwh"),
        "predano_kwh": hep_raw.get("proizvodnja_kwh"),
        "visak_kwh": hep_raw.get("visak_kwh"),
        "bilanca_eur": hep_raw.get("bilanca_eur"),
        "ukupni_saldo_eur": hep_raw.get("ukupni_saldo_eur"),
    }


def update_dashboard_data(path: Path = DATA_FILE) -> None:
    data = load_json(path)

    if not isinstance(data.get("solarman"), dict):
        data["solarman"] = {
            "plant_name": "Madžar Dario",
            "plant_id": os.getenv("SOLARMAN_PLANT_ID"),
            "capacity_kwp": 7.2,
            "today_kwh": None,
            "month_kwh": None,
            "total_mwh": None,
            "daily_kwh": [],
            "monthly_kwh": [],
            "updated_at": None,
        }

    hep_summary = build_hep_summary(load_json(HEP_DATA_FILE))
    if hep_summary is not None:
        data["hep"] = hep_summary

    data["updated_at"] = datetime.now().isoformat(timespec="minutes")

    with path.open("w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


if __name__ == "__main__":
    update_dashboard_data()
1
Zamijeni sadržaj sync.py na GitHubu
.github/workflows/sync.py
Otvori .github/workflows/sync.py, klikni olovčicu za uređivanje, zalijepi kod iznad i spremi (Commit changes).
Verification: Datoteka se sprema bez sintaktičkih grešaka i više ne uvozi playwright ni requests.

2
Ukloni Playwright instalaciju i SOLARMAN_* tajne
.github/workflows/sync.yml
U .github/workflows/sync.yml makni playwright / playwright install ... i SOLARMAN_* linije iz env:, te obriši SOLARMAN_* tajne u Settings → Secrets and variables → Actions.
Verification: Workflow se pokreće znatno brže i završava sa zelenim statusom bez pokušaja prijave na Solarman.
