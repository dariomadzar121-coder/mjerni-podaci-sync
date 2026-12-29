import hashlib
import json
import os
from datetime import datetime
from pathlib import Path
import requests

DATA_FILE = Path("data.json")
HEP_DATA_FILE = Path("podaci.json")
BASE_URL = "https://home.solarmanpv.com"
TOKEN_URL = f"{BASE_URL}/mdc-eu/oauth2-s/oauth/token"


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


def _extract_generation_value(payload: dict) -> float | None:
    if not isinstance(payload, dict):
        return None
    stats = payload.get("statistics")
    if isinstance(stats, list) and stats and isinstance(stats[0], dict):
        val = stats[0].get("generationValue")
        if val is not None:
            return float(val)
    if isinstance(stats, dict):
        val = stats.get("generationValue")
        if val is not None:
            return float(val)
    return None


def fetch_solarman_data() -> dict | None:
    email = os.getenv("SOLARMAN_EMAIL")
    password = os.getenv("SOLARMAN_PASSWORD")
    plant_id = os.getenv("SOLARMAN_PLANT_ID")

    if not email or not password or not plant_id:
        print("Nedostaju SOLARMAN_EMAIL, SOLARMAN_PASSWORD ili SOLARMAN_PLANT_ID.")
        return None

    now = datetime.now()
    year = now.year
    month = now.month
    day = now.day

    session = requests.Session()
    session.headers.update({
        "User-Agent": "Mozilla/5.0",
        "Accept": "application/json, text/plain, */*",
    })

    # 1. Prijava na Solarman (Form data + SHA-256 lozinka)
    password_sha256 = hashlib.sha256(password.encode("utf-8")).hexdigest()
    login_payload = {
        "grant_type": "mdc_password",
        "username": email,
        "clear_text_pwd": password,
        "password": password_sha256,
        "identity_type": "2",
        "client_id": "test",
        "system": "SOLARMAN",
        "area": "HR",
    }

    login_resp = session.post(
        TOKEN_URL,
        data=login_payload,
        timeout=20,
    )
    login_resp.raise_for_status()
    login_json_data = login_resp.json()

    token = (
        login_json_data.get("access_token")
        or (login_json_data.get("data") or {}).get("access_token")
        or (login_json_data.get("data") or {}).get("token")
    )
    if token:
        session.headers["Authorization"] = f"Bearer {token}"

    # 2. Dnevna proizvodnja (record -> statistics[0].generationValue)
    record_url = f"{BASE_URL}/maintain-s/history/power/{plant_id}/record"
    record_resp = session.get(
        record_url,
        params={"year": year, "month": month, "day": day},
        timeout=20,
    )
    record_resp.raise_for_status()
    today_kwh = _extract_generation_value(record_resp.json())

    # 3. Mjesečna proizvodnja + dnevni niz za graf (stats/month)
    month_url = f"{BASE_URL}/maintain-s/history/power/{plant_id}/stats/month"
    month_resp = session.get(
        month_url,
        params={"year": year, "month": month},
        timeout=20,
    )
    month_resp.raise_for_status()
    month_json = month_resp.json()

    month_kwh = _extract_generation_value(month_json)

    raw_records = month_json.get("records") if isinstance(month_json, dict) else []
    daily_points = []
    if isinstance(raw_records, list):
        for item in raw_records:
            if not isinstance(item, dict):
                continue
            d = item.get("day")
            gv = item.get("generationValue")
            if d is not None and gv is not None:
                daily_points.append({"day": int(d), "kwh": float(gv)})
    daily_kwh = sorted(daily_points, key=lambda x: x["day"])

    # 4. Ukupna proizvodnja (total_mwh) i mjesečni niz (monthly_kwh)
    # Dopunjujemo čim potvrdiš polje za ukupnu proizvodnju i godišnji endpoint
    total_mwh = None
    monthly_kwh = []

    return {
        "plant_name": "Madžar Dario",
        "plant_id": str(plant_id),
        "capacity_kwp": 7.2,
        "today_kwh": today_kwh,
        "month_kwh": month_kwh,
        "total_mwh": total_mwh,
        "daily_kwh": daily_kwh,
        "monthly_kwh": monthly_kwh,
    }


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
    previous_solarman = data.get("solarman") if isinstance(data.get("solarman"), dict) else {}

    try:
        fresh_solarman = fetch_solarman_data()
    except Exception as e:
        print(f"Greška pri dohvaćanju Solarman podataka: {e}")
        fresh_solarman = None

    if fresh_solarman:
        fresh_solarman["updated_at"] = datetime.now().isoformat(timespec="minutes")
        if fresh_solarman.get("total_mwh") is None and previous_solarman.get("total_mwh") is not None:
            fresh_solarman["total_mwh"] = previous_solarman["total_mwh"]
        if not fresh_solarman.get("monthly_kwh") and previous_solarman.get("monthly_kwh"):
            fresh_solarman["monthly_kwh"] = previous_solarman["monthly_kwh"]
        data["solarman"] = fresh_solarman
    elif previous_solarman:
        data["solarman"] = previous_solarman
    else:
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

    with path.open("w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


if __name__ == "__main__":
    update_dashboard_data()
