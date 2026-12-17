import os
import re
import math
import json
import time
import hashlib
import tempfile
import datetime
import unicodedata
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


def normalize_tr(text):
    """Türkçe İ/I harflerini ve satır sonlarını hatasız normalize eder."""
    s = str(text or "").replace("\r", " ").replace("\n", " ")
    s = s.replace("İ", "i").replace("I", "ı")
    s = s.lower()
    s = unicodedata.normalize("NFKD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    for src, dst in (("ı", "i"), ("ş", "s"), ("ğ", "g"), ("ü", "u"), ("ö", "o"), ("ç", "c")):
        s = s.replace(src, dst)
    return re.sub(r"\s+", " ", s).strip()


def fetch_with_retry(url, retries=3, timeout=30):
    for i in range(retries):
        try:
            resp = requests.get(url, headers=HEADERS, timeout=timeout)
            resp.raise_for_status()
            return resp
        except Exception as e:
            if i == retries - 1:
                raise RuntimeError(f"Erişim hatası ({url}): {e}")
            time.sleep(2 ** i)


def find_candidate_excel_links(page_url, keyword=""):
    resp = fetch_with_retry(page_url)
    soup = BeautifulSoup(resp.text, "html.parser")
    seen = set()
    candidates = []
    kw_norm = normalize_tr(keyword)

    for a in soup.find_all("a", href=True):
        href = a["href"].strip()
        if ".xlsx" not in href.lower():
            continue
        full_url = urljoin(page_url, href)
        if full_url in seen:
            continue
        seen.add(full_url)

        text_norm = normalize_tr(a.get_text(" ", strip=True))
        href_norm = normalize_tr(href)
        combined = f"{text_norm} {href_norm}"

        if kw_norm and kw_norm not in combined:
            continue

        score = 0
        if "fiyat" in combined:
            score += 5
        if any(k in combined for k in ("perakende", "psf")):
            score += 4
        if any(k in combined for k in ("aktif", "tum", "guncel")):
            score += 3
        if any(k in combined for k in ("ilac", "urun", "skrs", "liste")):
            score += 2
        if any(k in combined for k in ("degis", "fark", "pasif", "iptal", "uretilmeyen", "arsiv", "eski")):
            score -= 4

        candidates.append((score, full_url, a.get_text(" ", strip=True)))

    candidates.sort(key=lambda x: x[0], reverse=True)
    return candidates


def pick_best_titck_columns(norm_cols):
    col_barcode = next((i for i, c in enumerate(norm_cols) if "barkod" in c or "gtin" in c), None)

    name_exclude = ("firma", "uretici", "ingilizce", "etkin", "etken", "atc", "sinif", "grup", "tarih", "kod", "barkod")
    col_name = next(
        (
            i for i, c in enumerate(norm_cols)
            if any(k in c for k in ("ilac", "mustahzar", "urun"))
            and "ad" in c
            and not any(ex in c for ex in ("firma", "uretici", "ingilizce", "etkin", "etken", "atc"))
        ),
        None,
    )
    if col_name is None:
        col_name = next(
            (i for i, c in enumerate(norm_cols) if "ilac" in c and not any(ex in c for ex in name_exclude)),
            None,
        )
    if col_name is None:
        col_name = next(
            (i for i, c in enumerate(norm_cols) if ("urun" in c or "mustahzar" in c) and not any(ex in c for ex in name_exclude)),
            None,
        )

    col_active = next(
        (i for i, c in enumerate(norm_cols) if ("etkin" in c or "etken" in c) and "kod" not in c),
        None,
    )
    if col_active is None:
        col_active = next((i for i, c in enumerate(norm_cols) if "etkin" in c or "etken" in c), None)

    col_atc = next((i for i, c in enumerate(norm_cols) if "atc" in c and "kod" in c), None)
    if col_atc is None:
        col_atc = next((i for i, c in enumerate(norm_cols) if "atc" in c), None)

    price_rules = [
        lambda c: "perakende" in c and "kdv" in c and "haric" not in c and "eski" not in c,
        lambda c: "perakende" in c and "haric" not in c and "eski" not in c,
        lambda c: "perakende" in c and "eski" not in c,
        lambda c: "psf" in c and "eski" not in c,
        lambda c: "satis" in c and "fiyat" in c and not any(x in c for x in ("depocu", "imalat", "eski", "haric", "tarih", "fark")),
        lambda c: "fiyat" in c and not any(x in c for x in ("depocu", "imalat", "fabrika", "eski", "esdeger", "referans", "kamu", "haric", "tarih", "fark", "aciklama", "oran", "tur")),
    ]
    col_price = None
    for pred in price_rules:
        col_price = next((i for i, c in enumerate(norm_cols) if pred(c)), None)
        if col_price is not None:
            break

    return col_barcode, col_name, col_active, col_atc, col_price


def inspect_excel_for_titck(excel_path):
    """Tüm sayfaları ve ilk 25 satırı tarayarak en uygun sayfa/başlık satırını ve sütun indekslerini bulur."""
    xls = pd.ExcelFile(excel_path, engine="openpyxl")
    best = None
    diagnostics = []

    for sheet in xls.sheet_names:
        preview = pd.read_excel(xls, sheet_name=sheet, nrows=25, header=None)
        sheet_best = None
        for idx, row in preview.iterrows():
            norm_cols = [normalize_tr(x) if pd.notna(x) else "" for x in row.values]
            bc, nm, act, atc, pr = pick_best_titck_columns(norm_cols)
            found = int(bc is not None) + int(nm is not None) + int(pr is not None)
            score = found * 10 + int(act is not None) * 2 + int(atc is not None)
            if sheet_best is None or score > sheet_best[0]:
                sheet_best = (
                    score,
                    found,
                    int(idx),
                    sheet,
                    (bc, nm, act, atc, pr),
                    [str(x).replace("\n", " ").strip() for x in row.values if pd.notna(x)],
                )

        if sheet_best:
            diagnostics.append({
                "sheet": sheet,
                "best_header_row": sheet_best[2],
                "matched_required": f"{sheet_best[1]}/3",
                "sample_headers": sheet_best[5][:15],
            })
            if sheet_best[1] == 3:
                if best is None or sheet_best[0] > best[0]:
                    best = sheet_best

    return best, diagnostics, xls.sheet_names


def extract_sgk_active_barcodes(sgk_path):
    """SGK EK-4/A Excel dosyasının tüm sayfalarını tarayıp barkod kümesi döndürür."""
    xls = pd.ExcelFile(sgk_path, engine="openpyxl")
    barcodes = set()
    for sheet in xls.sheet_names:
        preview = pd.read_excel(xls, sheet_name=sheet, nrows=20, header=None)
        header_row = None
        bc_idx = None
        for idx, row in preview.iterrows():
            norm_cols = [normalize_tr(x) if pd.notna(x) else "" for x in row.values]
            found_bc = next((i for i, c in enumerate(norm_cols) if "barkod" in c or "gtin" in c), None)
            if found_bc is not None:
                header_row = int(idx)
                bc_idx = found_bc
                break
        if header_row is None:
            continue
        df_sheet = pd.read_excel(xls, sheet_name=sheet, header=header_row)
        if bc_idx < len(df_sheet.columns):
            sheet_bcs = df_sheet.iloc[:, bc_idx].apply(normalize_barcode)
            barcodes.update(b for b in sheet_bcs if b)
    return barcodes


def normalize_barcode(val):
    if pd.isna(val):
        return ""
    s = re.sub(r"\D", "", str(val).split(".")[0])
    return s.lstrip("0")


def parse_tr_price(val):
    if pd.isna(val):
        return None
    if isinstance(val, (int, float)):
        fval = float(val)
        if math.isnan(fval) or math.isinf(fval) or fval <= 0:
            return None
        return round(fval, 2)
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
        return num if num > 0 and not math.isnan(num) else None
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


def resolve_titck_excel(tmp_dir):
    """Önce manual_uploads kontrol edilir; yoksa TİTCK sayfasındaki en uygun Excel indirilir ve doğrulanır."""
    MANUAL_DIR.mkdir(exist_ok=True)
    manual_titck = sorted(MANUAL_DIR.glob("*titck*.xlsx"), key=os.path.getmtime, reverse=True)
    if manual_titck:
        path = manual_titck[0]
        print(f"Manuel TİTCK dosyası bulundu: {path.name}", flush=True)
        best, diag, sheets = inspect_excel_for_titck(path)
        if not best:
            raise RuntimeError(f"Manuel TİTCK Excel sütun yapısı eşleşmedi. Sayfalar: {sheets} | Önizleme: {diag}")
        return path, best, f"Manuel ({path.name})"

    candidates = find_candidate_excel_links(TITCK_PRICE_PAGE)
    print(f"TİTCK sayfasında {len(candidates)} adet .xlsx linki bulundu:", flush=True)
    for score, url, text in candidates[:10]:
        print(f"  [skor={score}] {text[:80]} -> {url}", flush=True)

    if not candidates:
        raise RuntimeError("TİTCK sayfasında hiç .xlsx linki bulunamadı (WAF veya sayfa değişikliği).")

    all_diags = []
    for idx, (score, url, text) in enumerate(candidates[:5]):
        try:
            target = Path(tmp_dir) / f"titck_{idx}.xlsx"
            target.write_bytes(fetch_with_retry(url).content)
            best, diag, sheets = inspect_excel_for_titck(target)
            if best:
                print(f"Uygun TİTCK dosyası seçildi: {text[:80]} | Sayfa: '{best[3]}' | Başlık satırı: {best[2]}", flush=True)
                return target, best, url
            all_diags.append({"url": url, "text": text[:60], "sheets": sheets, "diag": diag})
        except Exception as e:
            print(f"Aday dosya okunamadı ({url}): {e}", flush=True)
            all_diags.append({"url": url, "error": str(e)})

    raise RuntimeError(
        "TİTCK Excel sütun yapısı beklenen formatta değil. İncelenen dosyalar: "
        + json.dumps(all_diags[:2], ensure_ascii=False)
    )


def resolve_sgk_excel(tmp_dir):
    MANUAL_DIR.mkdir(exist_ok=True)
    manual_sgk = sorted(MANUAL_DIR.glob("*ek4*.xlsx"), key=os.path.getmtime, reverse=True)
    if manual_sgk:
        print(f"Manuel SGK EK-4/A dosyası bulundu: {manual_sgk[0].name}", flush=True)
        return manual_sgk[0]

    try:
        candidates = find_candidate_excel_links(SGK_DUYURU_PAGE, keyword="ek-4")
        if candidates:
            target = Path(tmp_dir) / "sgk_ek4a.xlsx"
            target.write_bytes(fetch_with_retry(candidates[0][1]).content)
            print(f"SGK EK-4/A indirildi: {candidates[0][1]}", flush=True)
            return target
    except Exception as e:
        print(f"Uyarı: SGK EK-4/A indirilemedi, önceki aktiflik durumları korunacak. ({e})", flush=True)
    return None


def parse_and_merge(titck_path, titck_match, sgk_path, old_map):
    _, _, header_row, sheet_name, col_indices, _ = titck_match
    col_barcode, col_name, col_active, col_atc, col_price = col_indices

    df_titck = pd.read_excel(titck_path, sheet_name=sheet_name, header=header_row, engine="openpyxl")
    print(f"TİTCK sütunları ({len(df_titck.columns)}): {[str(c).replace(chr(10), ' ') for c in df_titck.columns[:12]]}", flush=True)

    active_barcodes = None
    if sgk_path and sgk_path.exists():
        try:
            parsed_bcs = extract_sgk_active_barcodes(sgk_path)
            if parsed_bcs:
                active_barcodes = parsed_bcs
                print(f"SGK EK-4/A'dan {len(active_barcodes)} aktif barkod okundu.", flush=True)
            else:
                print("Uyarı: SGK EK-4/A dosyasından barkod okunamadı, önceki aktiflik korunacak.", flush=True)
        except Exception as e:
            print(f"Uyarı: SGK EK-4/A ayrıştırılamadı, önceki aktiflik korunacak. ({e})", flush=True)

    drugs_by_bc = {}
    ncols = len(df_titck.columns)
    for _, row in df_titck.iterrows():
        if col_barcode >= ncols or col_name >= ncols or col_price >= ncols:
            continue
        bc = normalize_barcode(row.iloc[col_barcode])
        if not bc:
            continue
        psf = parse_tr_price(row.iloc[col_price])
        if psf is None:
            continue

        raw_name = row.iloc[col_name]
        if pd.isna(raw_name):
            continue
        name = str(raw_name).strip()
        if not name:
            continue

        active_ing = ""
        if col_active is not None and col_active < ncols and pd.notna(row.iloc[col_active]):
            active_ing = str(row.iloc[col_active]).strip()

        atc = ""
        if col_atc is not None and col_atc < ncols and pd.notna(row.iloc[col_atc]):
            atc = str(row.iloc[col_atc]).strip()

        dose, pack = extract_dose_and_pack(name)
        act_norm = normalize_tr(active_ing)
        is_combo = "+" in active_ing or "komb" in act_norm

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
        titck_path, titck_match, source_info = resolve_titck_excel(tmp_dir)
        sgk_path = resolve_sgk_excel(tmp_dir)
        new_drugs = parse_and_merge(titck_path, titck_match, sgk_path, old_map)

    if not new_drugs:
        raise RuntimeError("Ayrıştırılan ilaç listesi boş; mevcut veritabanı korunuyor.")

    if compute_hash(old_db.get("drugs", [])) == compute_hash(new_drugs):
        print("Değişiklik yok, commit atlanıyor.", flush=True)
        return

    new_payload = {
        "meta": {
            "last_updated": today_str,
            "sut_notice_date": today_str,
            "has_new_sut_alert": False,
            "source": f"TİTCK & SGK EK-4/A ({source_info})" if sgk_path else f"TİTCK - SGK önceki aktiflik korundu ({source_info})",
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
    print(f"Güncelleme tamamlandı: toplam={len(new_drugs)}, +{added}, -{removed}, fiyat değişen={price_changed}", flush=True)


if __name__ == "__main__":
    main()
