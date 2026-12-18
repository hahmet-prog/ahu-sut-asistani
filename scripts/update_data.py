import re
import json
import datetime
import unicodedata
from pathlib import Path
from urllib.parse import urljoin

import requests
from bs4 import BeautifulSoup

BASE_DIR = Path(__file__).resolve().parent.parent
DATA_DIR = BASE_DIR / "data"
STATUS_PATH = DATA_DIR / "status.json"

TITCK_URL = "https://www.titck.gov.tr/dinamikmodul/43"
SGK_URL = "https://www.sgk.gov.tr/Duyuru"

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "tr-TR,tr;q=0.9,en;q=0.8",
}

TR_MONTHS = {
    "ocak": 1, "subat": 2, "mart": 3, "nisan": 4, "mayis": 5, "haziran": 6,
    "temmuz": 7, "agustos": 8, "eylul": 9, "ekim": 10, "kasim": 11, "aralik": 12,
}


def normalize_tr(text):
    s = str(text or "").replace("\r", " ").replace("\n", " ")
    s = s.replace("İ", "i").replace("I", "ı").lower()
    s = unicodedata.normalize("NFKD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    for src, dst in (("ı", "i"), ("ş", "s"), ("ğ", "g"), ("ü", "u"), ("ö", "o"), ("ç", "c")):
        s = s.replace(src, dst)
    return re.sub(r"\s+", " ", s).strip()


def extract_latest_date(text):
    raw = str(text or "")
    norm = normalize_tr(raw)
    max_future = datetime.date.today() + datetime.timedelta(days=30)
    dates = []

    for d, m, y in re.findall(r"(?<!\d)(\d{1,2})[./\-_](\d{1,2})[./\-_](20\d{2})(?!\d)", raw):
        try:
            dt = datetime.date(int(y), int(m), int(d))
            if datetime.date(2020, 1, 1) <= dt <= max_future:
                dates.append(dt)
        except ValueError:
            pass

    for d, mon, y in re.findall(r"(?<!\d)(\d{1,2})\s+([a-z]{3,10})\s+(20\d{2})(?!\d)", norm):
        m = TR_MONTHS.get(mon)
        if m:
            try:
                dt = datetime.date(int(y), m, int(d))
                if datetime.date(2020, 1, 1) <= dt <= max_future:
                    dates.append(dt)
            except ValueError:
                pass

    return max(dates) if dates else None


def check_titck(prev):
    result = {
        "page_url": TITCK_URL,
        "latest_date": prev.get("latest_date", ""),
        "latest_label": prev.get("latest_label", "TİTCK Detaylı İlaç Fiyat Listesi"),
        "check_ok": False,
    }
    try:
        resp = requests.get(TITCK_URL, headers=HEADERS, timeout=25)
        resp.raise_for_status()
        soup = BeautifulSoup(resp.text, "html.parser")
        for tag in soup.find_all(["header", "nav", "footer"]):
            tag.decompose()

        best_dt = None
        for a in soup.find_all("a", href=True):
            href = a["href"].lower()
            if not (".xlsx" in href or ".zip" in href):
                continue
            row = a.find_parent(["tr", "li"])
            ctx = (row.get_text(" ", strip=True) if row else a.get_text(" ", strip=True)) + " " + a["href"]
            norm = normalize_tr(ctx)
            if any(b in norm for b in ("kozmetik", "biyosidal", "etik kurul", "referans")):
                continue
            dt = extract_latest_date(ctx)
            if dt and (best_dt is None or dt > best_dt):
                best_dt = dt

        if best_dt:
            result["latest_date"] = best_dt.strftime("%d.%m.%Y")
        result["check_ok"] = True
        print(f"TİTCK kontrol edildi: son tarih={result['latest_date'] or 'bulunamadı'}", flush=True)
    except Exception as e:
        print(f"TİTCK kontrol uyarısı (önceki durum korundu): {e}", flush=True)
    return result


def check_sgk(prev):
    result = {
        "page_url": SGK_URL,
        "latest_date": prev.get("latest_date", ""),
        "latest_label": prev.get("latest_label", "SGK SUT / EK-4/A Duyuruları"),
        "check_ok": False,
    }
    try:
        resp = requests.get(SGK_URL, headers=HEADERS, timeout=25)
        resp.raise_for_status()
        soup = BeautifulSoup(resp.text, "html.parser")
        for tag in soup.find_all(["header", "nav", "footer"]):
            tag.decompose()

        best_dt = None
        for a in soup.find_all("a", href=True):
            row = a.find_parent(["tr", "li", "div"])
            ctx = row.get_text(" ", strip=True) if row else a.get_text(" ", strip=True)
            norm = normalize_tr(ctx)
            if not any(k in norm for k in ("ek-4", "ek4", "bedeli odenecek", "sut", "saglik uygulama tebligi")):
                continue
            dt = extract_latest_date(ctx)
            if dt and (best_dt is None or dt > best_dt):
                best_dt = dt

        if best_dt:
            result["latest_date"] = best_dt.strftime("%d.%m.%Y")
        result["check_ok"] = True
        print(f"SGK kontrol edildi: son tarih={result['latest_date'] or 'bulunamadı'}", flush=True)
    except Exception as e:
        print(f"SGK kontrol uyarısı (önceki durum korundu): {e}", flush=True)
    return result


def main():
    DATA_DIR.mkdir(exist_ok=True)
    prev = {}
    if STATUS_PATH.exists():
        try:
            prev = json.loads(STATUS_PATH.read_text(encoding="utf-8"))
        except Exception:
            prev = {}

    today_str = datetime.date.today().strftime("%d.%m.%Y")
    payload = {
        "checked_at": today_str,
        "titck": check_titck(prev.get("titck", {})),
        "sgk": check_sgk(prev.get("sgk", {})),
    }

    STATUS_PATH.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    print("data/status.json başarıyla güncellendi.", flush=True)


if __name__ == "__main__":
    main()
