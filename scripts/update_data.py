import os
import re
import json
import time
import hashlib
import tempfile
import datetime
from pathlib import Path
from urllib.parse import urljoin
import requests
import pandas as pd
from bs4 import BeautifulSoup

BASE_DIR = Path(__file__).resolve().parent.parent
DATA_DIR = BASE_DIR / "data"
MANUAL_DIR = BASE_DIR / "manual_uploads"
DB_PATH = DATA_DIR / "drugs_db.json"
LOG_PATH = DATA_DIR / "update_log.json"

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
    "Accept-Language": "tr-TR,tr;q=0.9,en;q=0.8",
}

TITCK_PRICE_PAGE = "https://www.titck.gov.tr/dinamikmodul/100"
SGK_DUYURU_PAGE = "https://www.sgk.gov.tr/Duyuru"


def fetch_with_retry(url, retries=3, timeout=25):
    for i in range(retries):
        try:
            resp = requests.get(url, headers=HEADERS, timeout=timeout)
            resp.raise_for_status()
            return resp
        except Exception as e:
            if i == retries - 1:
                raise RuntimeError(f"Erişim hatası ({url}): {e}")
            time.sleep(2 ** i)


def find_latest_excel_link(page_url, keyword=""):
    resp = fetch_with_retry(page_url)
    soup = BeautifulSoup(resp.text, "html.parser")
    for a in soup.find_all("a", href=True):
        href = a["href"]
        text = (a.get_text() or "").lower()
        if ".xlsx" in href.lower() and (not keyword or keyword.lower() in text or keyword.lower() in href.lower()):
            return urljoin(page_url, href)
    return None


def detect_header_row(excel_path, expected_keywords):
    preview = pd.read_excel(excel_path, nrows=15, header=None, engine="openpyxl")
    for idx, row in preview.iterrows():
        row_str = " ".join(str(x).lower() for x in row.values if pd.notna(x))
        if any(k in row_str for k in expected_keywords):
            return int(idx)
    return 0


def normalize_barcode(val):
    if pd.isna(val):
        return ""
    s = re.sub(r"\D", "", str(val).split(".")[0])
    return s.lstrip("0")


def parse_tr_price(val):
    if pd.isna(val):
        return None
    if isinstance(val, (int, float)):
        return round(float(val), 2) if val > 0 else None
    s = re.sub(r"[^\d.,]", "", str(val).strip())
    if not s:
        return None
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        num = round(float(s), 2)
        return num if num > 0 else None
    except ValueError:
        return None


def extract_dose_and_pack(drug_name):
    name_upper = str(drug_name).upper()
    dose_match = re.search(
        r"(\d+(?:[.,]\d+)?(?:/\d+(?:[.,]\d+)?)?\s*(?:MG|MCG|G|ML|IU))",
        name_upper,
    )
    pack_match = re.search(
        r"(\d+)\s*(?:ADET\s*)?(?:FİLM|FILM|ENTERİK|ENTERIK|KAPLI|UZATILMIŞ|SALIMLI|ÇİĞNEME|EFERVESAN|SERT|YUMUŞAK|\s)*(?:TB|TABLET|KAPSUL|KAPSÜL|AMPUL|FLAKON|SASE|ŞASE|POŞET|İNJ|ENJEKTÖR)",
        name_upper,
    )
    dose = re.sub(r"\s+", " ", dose_match.group(1)).lower() if dose_match else "Standart"
    pack = int(pack_match.group(1)) if pack_match else 1
    return dose, max(pack, 1)


def resolve_excel_files(tmp_dir):
    MANUAL_DIR.mkdir(exist_ok=True)
    manual_titck = sorted(MANUAL_DIR.glob("*titck*.xlsx"), key=os.path.getmtime, reverse=True)
    manual_sgk = sorted(MANUAL_DIR.glob("*ek4*.xlsx"), key=os.path.getmtime, reverse=True)

    titck_path = manual_titck[0] if manual_titck else None
    sgk_path = manual_sgk[0] if manual_sgk else None

    if not titck_path:
        link = find_latest_excel_link(TITCK_PRICE_PAGE)
        if not link:
            raise RuntimeError("TİTCK güncel Excel linki bulunamadı (WAF veya sayfa değişikliği).")
        titck_path = Path(tmp_dir) / "titck.xlsx"
        titck_path.write_bytes(fetch_with_retry(link).content)

    if not sgk_path:
        try:
            link = find_latest_excel_link(SGK_DUYURU_PAGE, keyword="ek-4")
            if link:
                sgk_path = Path(tmp_dir) / "sgk_ek4a.xlsx"
                sgk_path.write_bytes(fetch_with_retry(link).content)
        except Exception as e:
            print(f"Uyarı: SGK EK-4/A indirilemedi, önceki aktiflik durumları korunacak. ({e})")

    return titck_path, sgk_path


def parse_and_merge(titck_path, sgk_path, old_map):
    h_titck = detect_header_row(titck_path, ["barkod", "ilaç adı", "perakende"])
    df_titck = pd.read_excel(titck_path, header=h_titck, engine="openpyxl")
    df_titck.columns = [str(c).strip().lower() for c in df_titck.columns]

    col_barcode = next((c for c in df_titck.columns if "barkod" in c), None)
    col_name = next((c for c in df_titck.columns if "ilaç" in c and "ad" in c), None)
    col_active = next((c for c in df_titck.columns if "etkin" in c or "etken" in c), None)
    col_atc = next((c for c in df_titck.columns if "atc" in c), None)
    col_price = next((c for c in df_titck.columns if "perakende" in c or "psf" in c), None)

    if not all([col_barcode, col_name, col_price]):
        raise RuntimeError("TİTCK Excel sütun yapısı beklenen formatta değil.")

    active_barcodes = None
    if sgk_path and sgk_path.exists():
        h_sgk = detect_header_row(sgk_path, ["barkod", "ilaç"])
        df_sgk = pd.read_excel(sgk_path, header=h_sgk, engine="openpyxl")
        df_sgk.columns = [str(c).strip().lower() for c in df_sgk.columns]
        sgk_bc_col = next((c for c in df_sgk.columns if "barkod" in c), None)
        if sgk_bc_col:
            active_barcodes = set(df_sgk[sgk_bc_col].apply(normalize_barcode))

    drugs_by_bc = {}
    for _, row in df_titck.iterrows():
        bc = normalize_barcode(row[col_barcode])
        if not bc:
            continue
        psf = parse_tr_price(row[col_price])
        if psf is None:
            continue

        name = str(row[col_name]).strip()
        active_ing = str(row[col_active]).strip() if col_active and pd.notna(row[col_active]) else ""
        atc = str(row[col_atc]).strip() if col_atc and pd.notna(row[col_atc]) else ""
        dose, pack = extract_dose_and_pack(name)
        is_combo = "+" in active_ing or "komb" in active_ing.lower()

        if active_barcodes is not None:
            is_active = bc in active_barcodes
        else:
            is_active = old_map.get(bc, {}).get("is_active", True)

        drugs_by_bc[bc] = {
            "barcode": bc,
            "name": name,
            "active_ingredient": active_ing,
            "atc": atc,
            "dose": dose,
            "pack_size": pack,
            "is_combo": is_combo,
            "is_active": is_active,
            "psf": psf,
        }

    return list(drugs_by_bc.values())


def compute_hash(data_obj):
    raw = json.dumps(data_obj, sort_keys=True, ensure_ascii=False).encode("utf-8")
    return hashlib.sha256(raw).hexdigest()


def main():
    DATA_DIR.mkdir(exist_ok=True)
    today_str = datetime.date.today().strftime("%d.%m.%Y")
    old_db = json.loads(DB_PATH.read_text(encoding="utf-8")) if DB_PATH.exists() else {"drugs": []}
    old_map = {d["barcode"]: d for d in old_db.get("drugs", [])}

    with tempfile.TemporaryDirectory() as tmp_dir:
        titck_path, sgk_path = resolve_excel_files(tmp_dir)
        new_drugs = parse_and_merge(titck_path, sgk_path, old_map)

    if not new_drugs:
        raise RuntimeError("Ayrıştırılan ilaç listesi boş; mevcut veritabanı korunuyor.")

    if compute_hash(old_db.get("drugs", [])) == compute_hash(new_drugs):
        print("Değişiklik yok, commit atlanıyor.")
        return

    new_payload = {
        "meta": {
            "last_updated": today_str,
            "sut_notice_date": today_str,
            "has_new_sut_alert": False,
            "source": "TİTCK & SGK EK-4/A" if sgk_path else "TİTCK (SGK Önceki Aktiflik Korundu)",
        },
        "drugs": new_drugs,
    }

    new_map = {d["barcode"]: d for d in new_drugs}
    added = len(set(new_map) - set(old_map))
    removed = len(set(old_map) - set(new_map))
    price_changed = sum(1 for bc in set(new_map) & set(old_map) if new_map[bc]["psf"] != old_map[bc]["psf"])

    DB_PATH.write_text(json.dumps(new_payload, ensure_ascii=False, separators=(",", ":")), encoding="utf-8")

    history = json.loads(LOG_PATH.read_text(encoding="utf-8")) if LOG_PATH.exists() else []
    if not isinstance(history, list):
        history = [history]
    history.insert(0, {
        "date": today_str,
        "total_drugs": len(new_drugs),
        "added": added,
        "removed": removed,
        "price_changed": price_changed,
    })
    LOG_PATH.write_text(json.dumps(history[:20], ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"Güncelleme tamamlandı: +{added}, -{removed}, fiyat değişen: {price_changed}")


if __name__ == "__main__":
    main()
