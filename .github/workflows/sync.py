import json
import os
from datetime import datetime
from pathlib import Path
import requests
from playwright.sync_api import sync_playwright

DATA_FILE = Path("data.json")
HEP_DATA_FILE = Path("podaci.json")
BASE_URL = "https://home.solarmanpv.com"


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


def _dismiss_cookie_banner(page) -> None:
    cookie_selectors = [
        '.igen-cookie-consent button:has-text("Accept")',
        '.igen-cookie-consent button:has-text("Agree")',
        '.igen-cookie-consent button:has-text("OK")',
        '.igen-cookie-consent button:has-text("Got it")',
        '.igen-cookie-consent button',
        'button:has-text("Accept All")',
        'button:has-text("Accept all")',
        'button:has-text("Allow all")',
        'button:has-text("Prihvati")',
    ]
    for sel in cookie_selectors:
        try:
            btn = page.locator(sel).first
            if btn.is_visible(timeout=1500):
                btn.click(force=True, timeout=3000)
                page.wait_for_timeout(500)
                return
        except Exception:
            pass


def _dismiss_modal_dialog(page) -> None:
    modal_selectors = [
        '.ant-modal-wrap button:has-text("OK")',
        '.ant-modal-wrap button:has-text("Ok")',
        '.ant-modal-wrap button:has-text("Confirm")',
        '.ant-modal-wrap button:has-text("Agree")',
        '.ant-modal-wrap button:has-text("Accept")',
        '.ant-modal-wrap button:has-text("Got it")',
        '.ant-modal-wrap button:has-text("I understand")',
        '.ant-modal-wrap button.ant-btn-primary',
        '.ant-modal-wrap .ant-modal-close',
        '.ant-modal-wrap button',
    ]
    for _ in range(3):
        try:
            wrap = page.locator(".ant-modal-wrap").first
            if not wrap.is_visible(timeout=1000):
                return
        except Exception:
            return

        clicked = False
        for sel in modal_selectors:
            try:
                btn = page.locator(sel).first
                if btn.is_visible(timeout=1000):
                    print(f"[Solarman debug] Zatvaram modal preko selektora: {sel}")
                    btn.click(force=True, timeout=3000)
                    page.wait_for_timeout(800)
                    clicked = True
                    break
            except Exception:
                pass

        if not clicked:
            try:
                page.keyboard.press("Escape")
                page.wait_for_timeout(600)
            except Exception:
                break


def _get_solarman_token_via_browser(email: str, password: str) -> str:
    captured_token: dict[str, str] = {}

    with sync_playwright() as p:
        browser = p.chromium.launch(
            headless=True,
            args=[
                "--disable-blink-features=AutomationControlled",
                "--no-sandbox",
            ],
        )
        context = browser.new_context(
            user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
            viewport={"width": 1366, "height": 768},
        )
        page = context.new_page()

        def handle_response(response):
            if "/oauth/token" in response.url:
                print(f"[Solarman debug] /oauth/token status: {response.status}")
                if response.status == 200:
                    try:
                        body = response.json()
                        tok = (
                            body.get("access_token")
                            or (body.get("data") or {}).get("access_token")
                            or (body.get("data") or {}).get("token")
                        )
                        if tok:
                            captured_token["access_token"] = tok
                        else:
                            print(f"[Solarman debug] Ključevi u odgovoru: {list(body.keys())}")
                    except Exception as e:
                        print(f"[Solarman debug] Greška pri parsiranju /oauth/token: {e}")

        page.on("response", handle_response)
        page.goto(f"{BASE_URL}/login", wait_until="domcontentloaded", timeout=45000)
        page.wait_for_timeout(3000)

        _dismiss_cookie_banner(page)
        _dismiss_modal_dialog(page)

        user_input = page.locator(
            'input[placeholder*="email" i], input[placeholder*="username" i], input[type="text"], input[type="email"]'
        ).first
        pass_input = page.locator('input[placeholder*="Password" i], input[type="password"]').first

        user_input.wait_for(state="visible", timeout=20000)
        user_input.click(force=True)
        user_input.fill(email)

        pass_input.wait_for(state="visible", timeout=20000)
        pass_input.click(force=True)
        pass_input.fill(password)

        _dismiss_cookie_banner(page)
        _dismiss_modal_dialog(page)

        submit_btn = page.locator(
            '#xmzd\\ login\\ btn, button:has-text("Log in"), button[type="submit"]'
        ).first
        submit_btn.wait_for(state="visible", timeout=15000)

        for i in range(25):
            cls = submit_btn.get_attribute("class") or ""
            disabled_attr = submit_btn.get_attribute("disabled")
            has_success = page.locator('text="Success!"').count() > 0
            if has_success and "disabled" not in cls and "disable" not in cls and disabled_attr is None:
                print(f"[Solarman debug] Cloudflare Success! i gumb aktivan nakon {i+1}s")
                break
            if "disabled" not in cls and "disable" not in cls and disabled_attr is None and i >= 5:
                break
            page.wait_for_timeout(1000)

        print(f"[Solarman debug] Klasa gumba prije klika: {submit_btn.get_attribute('class')}")
        submit_btn.click(force=True, timeout=15000)

        page.wait_for_timeout(12000)
        print(f"[Solarman debug] URL nakon prijave: {page.url}")

        if not captured_token.get("access_token"):
            storage_info = page.evaluate("""() => {
                const found = [];
                for (const store of [window.localStorage, window.sessionStorage]) {
                    for (let i = 0; i < store.length; i++) {
                        const k = store.key(i);
                        const v = store.getItem(k) || '';
                        if (k && (k.toLowerCase().includes('token') || k.toLowerCase().includes('auth') || k.toLowerCase().includes('user'))) {
                            found.push({key: k, len: v.length, sample: v.slice(0, 30)});
                        }
                    }
                }
                return found;
            }""")
            print(f"[Solarman debug] Storage stavke: {storage_info}")

            for item in storage_info:
                if "token" in item["key"].lower() and item["len"] > 20:
                    val = page.evaluate(
                        """(k) => (window.localStorage.getItem(k) || window.sessionStorage.getItem(k) || '').replace(/^"|"$/g, '')""",
                        item["key"],
                    )
                    if val:
                        captured_token["access_token"] = val
                        break

        browser.close()

    token = captured_token.get("access_token")
    if not token:
        raise RuntimeError("Nije uspjelo dohvatiti Solarman access_token putem preglednika.")
    return token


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

    token = _get_solarman_token_via_browser(email, password)

    session = requests.Session()
    session.headers.update({
        "User-Agent": "Mozilla/5.0",
        "Accept": "application/json, text/plain, */*",
        "Authorization": f"Bearer {token}",
    })

    # 1. Dnevna proizvodnja (record -> statistics[0].generationValue)
    record_url = f"{BASE_URL}/maintain-s/history/power/{plant_id}/record"
    record_resp = session.get(
        record_url,
        params={"year": year, "month": month, "day": day},
        timeout=20,
    )
    record_resp.raise_for_status()
    today_kwh = _extract_generation_value(record_resp.json())

    # 2. Mjesečna proizvodnja + dnevni niz za graf (stats/month)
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

    # 3. Ukupna proizvodnja (total_mwh) i mjesečni niz (monthly_kwh)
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
