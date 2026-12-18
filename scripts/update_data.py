import io
import os
import re
import math
import json
import time
import hashlib
import zipfile
import tempfile
import datetime
import unicodedata
from decimal import Decimal, InvalidOperation
from pathlib import Path
from urllib.parse import urljoin, urlparse

import openpyxl
import requests
from bs4 import BeautifulSoup

BASE_DIR = Path(__file__).resolve().parent.parent
DATA_DIR = BASE_DIR / "data"
MANUAL_DIR = BASE_DIR / "manual_uploads"
DB_PATH = DATA_DIR / "drugs_db.json"
LOG_PATH = DATA_DIR / "update_log.json"

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "tr-TR,tr;q=0.9,en;q=0.8",
}

TITCK_HOME = "https://www.titck.gov.tr/"
# TİTCK dinamikmodul/43: Detaylı İlaç Fiyat Listesi (TL)
# dinamikmodul/100 sadece Euro Referans Bazlı Fiyat Listesi olduğu için kullanılmaz.
TITCK_SEED_PAGES = [
    "https://www.titck.gov.tr/dinamikmodul/43",
    "https://www.titck.gov.tr/dinamikmodul/85",
]
SGK_DUYURU_PAGE = "https://www.sgk.gov.tr/Duyuru"

MIN_FULL_LIST_DRUGS = 300

TR_MONTHS = {
    "ocak": 1, "oca": 1,
    "subat": 2, "sub": 2,
    "mart": 3, "mar": 3,
    "nisan": 4, "nis": 4,
    "mayis": 5, "may": 5,
    "haziran": 6, "haz": 6,
    "temmuz": 7, "tem": 7,
    "agustos": 8, "agu": 8,
    "eylul": 9, "eyl": 9,
    "ekim": 10, "eki": 10,
    "kasim": 11, "kas": 11,
    "aralik": 12, "ara": 12,
}

NON_DRUG_KEYWORDS = (
    "kozmetik", "biyosidal", "tibbi cihaz", "etik kurul", "gmp",
    "denetlenmis", "degerlendirici", "veteriner", "dezenfektan",
    "maske", "mesul mudur", "eczane", "ecza deposu", "klinik arastirma",
)


def normalize_tr(text):
    """Türkçe İ/I harflerini, aksanları ve satır sonlarını hatasız ASCII-küçük harfe çevirir."""
    if text is None:
        return ""
    s = str(text).replace("\r", " ").replace("\n", " ")
    s = s.replace("İ", "i").replace("I", "ı")
    s = s.lower()
    s = unicodedata.normalize("NFKD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    for src, dst in (("ı", "i"), ("ş", "s"), ("ğ", "g"), ("ü", "u"), ("ö", "o"), ("ç", "c")):
        s = s.replace(src, dst)
    return re.sub(r"\s+", " ", s).strip()


def clean_ingredient_case(text):
    """TAMAMI BÜYÜK HARF gelen etken madde adlarını (örn. ATORVASTATIN) düzenli yazıma çevirir."""
    s = re.sub(r"\s+", " ", str(text or "")).strip()
    if not s:
        return ""
    letters = [ch for ch in s if ch.isalpha()]
    if not letters or not all(ch.isupper() for ch in letters):
        return s

    def cap_word(w):
        if len(w) <= 2 and w.isalpha():
            return w
        lower = w.replace("İ", "i").replace("I", "i").lower()
        return lower[0].upper() + lower[1:] if lower else lower

    parts = re.split(r"(\s+|(?:\+)|(?:/)|(?:-)|(?:,))", s)
    return "".join(cap_word(p) if p and p[0].isalpha() else p for p in parts)


def _valid_date_tuple(y, m, d):
    try:
        dt = datetime.date(int(y), int(m), int(d))
    except ValueError:
        return None
    max_future = datetime.date.today() + datetime.timedelta(days=60)
    if dt < datetime.date(2005, 1, 1) or dt > max_future:
        return None
    return (dt.year, dt.month, dt.day)


def extract_date_key(text):
    """Metin veya URL'den en güncel geçerli tarihi (YYYY, MM, DD) döndürür."""
    raw = str(text or "")
    norm = normalize_tr(raw)
    best = (0, 0, 0)

    for d, m, y in re.findall(r"(?<!\d)(\d{1,2})[._/\-](\d{1,2})[._/\-](20\d{2})(?!\d)", raw):
        valid = _valid_date_tuple(y, m, d)
        if valid and valid > best:
            best = valid

    for y, m, d in re.findall(r"(?<!\d)(20\d{2})[._/\-](\d{1,2})[._/\-](\d{1,2})(?!\d)", raw):
        valid = _valid_date_tuple(y, m, d)
        if valid and valid > best:
            best = valid

    for d, mon_str, y in re.findall(r"(?<!\d)(\d{1,2})\s+([a-z]{3,10})\s+(20\d{2})(?!\d)", norm):
        m = TR_MONTHS.get(mon_str)
        if m:
            valid = _valid_date_tuple(y, m, d)
            if valid and valid > best:
                best = valid

    for y, m, d in re.findall(r"(?<!\d)(20\d{2})(0[1-9]|1[0-2])(0[1-9]|[12]\d|3[01])(?!\d)", raw):
        valid = _valid_date_tuple(y, m, d)
        if valid and valid > best:
            best = valid

    if best == (0, 0, 0):
        max_year = datetime.date.today().year + 1
        years = [int(y) for y in re.findall(r"(?<!\d)(20\d{2})(?!\d)", raw) if 2005 <= int(y) <= max_year]
        if years:
            best = (max(years), 0, 0)

    return best


def get_link_context(a_tag):
    """Bağlantı metni sadece 'XLSX' ise üst tablo satırı/liste öğesinden gerçek açıklamayı okur."""
    parts = []
    title_attr = a_tag.get("title")
    if title_attr:
        parts.append(str(title_attr))
    link_text = a_tag.get_text(" ", strip=True)
    if link_text:
        parts.append(link_text)

    row = a_tag.find_parent(["tr", "li"])
    if row is not None:
        row_text = row.get_text(" ", strip=True)
        if row_text:
            parts.append(row_text)
    else:
        parent = a_tag.parent
        for _ in range(3):
            if parent is None:
                break
            t = parent.get_text(" ", strip=True)
            if t and len(t) <= 600:
                parts.append(t)
                break
            parent = parent.parent

    cleaned = []
    for p in parts:
        c = re.sub(r"\s+", " ", p).strip()
        if c and c not in cleaned:
            cleaned.append(c)
    return " | ".join(cleaned)[:600]


def fetch_with_retry(url, retries=3, timeout=45):
    last_err = None
    for i in range(retries):
        try:
            resp = requests.get(url, headers=HEADERS, timeout=timeout, allow_redirects=True)
            resp.raise_for_status()
            return resp
        except Exception as e:
            last_err = e
            if i < retries - 1:
                time.sleep(2 ** i)
    raise RuntimeError(f"Erişim hatası ({url}): {last_err}")


def discover_titck_price_pages():
    """TİTCK ana sayfasındaki menüden tüm ilaç fiyat listesi sayfalarını otomatik keşfeder."""
    discovered = []
    seen = set()

    def add_page(url, score, label):
        clean_url = url.split("#")[0].rstrip("/")
        if clean_url in seen:
            return
        seen.add(clean_url)
        discovered.append((score, clean_url, label))

    try:
        resp = fetch_with_retry(TITCK_HOME, retries=2, timeout=30)
        soup = BeautifulSoup(resp.text, "html.parser")
        for a in soup.find_all("a", href=True):
            href = a["href"].strip()
            full_url = urljoin(TITCK_HOME, href)
            parsed = urlparse(full_url)
            if "titck.gov.tr" not in (parsed.netloc or "").lower():
                continue
            path_lower = parsed.path.lower()
            if path_lower.endswith((".xlsx", ".xls", ".pdf", ".doc", ".docx", ".zip")):
                continue
            is_dyn = "/dinamikmodul/" in path_lower
            is_ilac_page = "/ilac" in path_lower or "fiyat" in path_lower
            if not (is_dyn or is_ilac_page):
                continue

            label = a.get_text(" ", strip=True) or get_link_context(a)
            norm = normalize_tr(f"{label} {href}")

            if any(bad in norm for bad in NON_DRUG_KEYWORDS):
                continue
            if "referans" in norm or path_lower.rstrip("/").endswith("/dinamikmodul/100"):
                continue

            score = 0
            if "detayli" in norm and "fiyat" in norm:
                score += 65
            elif "fiyat" in norm and ("ilac" in norm or "liste" in norm):
                score += 45
            elif "fiyat" in norm:
                score += 30
            if "perakende" in norm:
                score += 20
            if "aktif" in norm or "guncel" in norm:
                score += 10
            if is_dyn:
                score += 5
            if "degis" in norm or "fark" in norm or "pasif" in norm:
                score -= 25

            if score > 0:
                add_page(full_url, score, label[:100])
    except Exception as e:
        print(f"Uyarı: TİTCK ana sayfa menüsü taranamadı, bilinen adresler kullanılacak. ({e})", flush=True)

    add_page(TITCK_SEED_PAGES[0], 55, "TİTCK Detaylı İlaç Fiyat Listesi (dinamikmodul/43)")
    for seed in TITCK_SEED_PAGES[1:]:
        add_page(seed, 5, f"Yedek TİTCK modülü ({seed})")

    discovered.sort(key=lambda x: x[0], reverse=True)
    return discovered


def extract_page_excel_candidates(page_url, html_text, keyword=""):
    """Sayfadaki menü/footer çöpünü temizleyip yalnızca ilgili Excel/ZIP eklerini tarih sırasıyla döndürür."""
    full_soup = BeautifulSoup(html_text, "html.parser")
    content_soup = BeautifulSoup(html_text, "html.parser")
    for tag in content_soup.find_all(["header", "nav", "footer"]):
        tag.decompose()

    def collect_from(soup_obj, require_dynamic_attachment=False):
        seen = set()
        items = []
        kw_norm = normalize_tr(keyword)
        for dom_idx, a in enumerate(soup_obj.find_all("a", href=True)):
            href = a["href"].strip()
            href_lower = href.lower()
            if not (".xlsx" in href_lower or ".zip" in href_lower):
                continue
            if require_dynamic_attachment and "dynamicmodulesattachment" not in href_lower:
                continue

            full_url = urljoin(page_url, href)
            if full_url in seen:
                continue
            seen.add(full_url)

            context = get_link_context(a)
            combined = f"{normalize_tr(context)} {normalize_tr(href)}"

            if kw_norm and kw_norm not in combined:
                continue
            if any(bad in combined for bad in NON_DRUG_KEYWORDS):
                continue

            is_reference_euro = any(
                k in combined for k in ("referans", "ref_", "grf", "gkf", "kaynak fiyat", "referansbaz")
            )
            if is_reference_euro:
                continue

            is_dynamic = "dynamicmodulesattachment" in href_lower
            is_diff_or_passive = any(
                k in combined for k in (
                    "fiyati degisen", "degisen urun", "degisiklik listesi", "fiyat degis",
                    "fark listesi", "pasif urun", "pasif liste", "iptal", "uretilmeyen",
                    "eklenen", "cikarilan",
                )
            )
            # TİTCK tüm güncel 2026 dosyalarını /storage/Archive/2026/ altında tutar; bu URL yolu arşiv DEĞİLDİR.
            date_key = extract_date_key(f"{context} {href}")

            score = 0
            if "detayli" in combined:
                score += 12
            if any(k in combined for k in ("perakende", "psf", "kdv")):
                score += 10
            if "fiyat listesi" in combined or "fiyat_listesi" in combined or "fiyatlistesi" in combined:
                score += 8
            elif "fiyat" in combined:
                score += 4
            if any(k in combined for k in ("aktif", "guncel", "tum")):
                score += 3
            if ".xlsx" in href_lower:
                score += 2
            if is_diff_or_passive:
                score -= 12

            items.append({
                "is_dynamic": is_dynamic,
                "is_full": not is_diff_or_passive,
                "date_key": date_key,
                "score": score,
                "dom_idx": dom_idx,
                "url": full_url,
                "ctx": context,
                "is_zip": ".zip" in href_lower and ".xlsx" not in href_lower,
            })

        items.sort(
            key=lambda c: (c["is_dynamic"], c["is_full"], c["date_key"], c["score"], -c["dom_idx"]),
            reverse=True,
        )
        return items

    candidates = collect_from(content_soup, require_dynamic_attachment=False)
    if not candidates:
        candidates = collect_from(full_soup, require_dynamic_attachment=True)
    if not candidates:
        candidates = collect_from(full_soup, require_dynamic_attachment=False)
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

    col_atc_name = next((i for i, c in enumerate(norm_cols) if "atc" in c and "ad" in c), None)

    col_atc_code = next((i for i, c in enumerate(norm_cols) if "atc" in c and "kod" in c), None)
    if col_atc_code is None:
        col_atc_code = next((i for i, c in enumerate(norm_cols) if "atc" in c and "ad" not in c), None)

    bad_price_terms = (
        "depocu", "imalat", "fabrika", "eczaci", "eski", "esdeger", "referans", "kaynak",
        "grf", "gkf", "eur", "euro", "€", "dolar", "usd", "kamu", "haric",
        "tarih", "fark", "aciklama", "oran", "tur",
    )
    bad_retail_terms = ("haric", "eski", "eur", "euro", "€", "dolar", "usd", "tarih", "fark")
    bad_retail_fallback = ("eski", "eur", "euro", "€", "dolar", "usd", "tarih", "fark")

    price_rules = [
        lambda c: "perakende" in c and "kdv" in c and not any(x in c for x in bad_retail_terms),
        lambda c: "perakende" in c and not any(x in c for x in bad_retail_terms),
        lambda c: "psf" in c and not any(x in c for x in bad_retail_terms),
        lambda c: "satis" in c and "fiyat" in c and not any(x in c for x in bad_price_terms),
        lambda c: "fiyat" in c and not any(x in c for x in bad_price_terms),
        lambda c: "perakende" in c and not any(x in c for x in bad_retail_fallback),
    ]
    col_price = None
    for pred in price_rules:
        col_price = next((i for i, c in enumerate(norm_cols) if pred(c)), None)
        if col_price is not None:
            break

    return col_barcode, col_name, col_active, col_atc_name, col_atc_code, col_price


def _sheet_name_bonus(sheet_name):
    sn = normalize_tr(sheet_name)
    bonus = 0
    if "aktif" in sn:
        bonus += 8
    if "fiyat" in sn or "guncel" in sn:
        bonus += 2
    if any(bad in sn for bad in ("pasif", "iptal", "arsiv", "referans", "degis", "fark", "eski", "kapak", "ozet")):
        bonus -= 12
    return bonus


def inspect_excel_for_titck(excel_path):
    """openpyxl read_only modunda tüm sayfaları ve ilk 35 satırı hızla tarayıp en uygun sayfayı/sütunları bulur."""
    wb = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
    best = None
    diagnostics = []
    sheet_names = list(wb.sheetnames)

    try:
        for sheet in sheet_names:
            ws = wb[sheet]
            ws.reset_dimensions()
            sheet_bonus = _sheet_name_bonus(sheet)
            sheet_best = None

            for idx, row in enumerate(ws.iter_rows(max_row=35, values_only=True)):
                if not row:
                    continue
                norm_cols = [normalize_tr(x) if x is not None else "" for x in row]
                bc, nm, act, atc_nm, atc_cd, pr = pick_best_titck_columns(norm_cols)
                found = int(bc is not None) + int(nm is not None) + int(pr is not None)
                score = (
                    found * 20
                    + int(act is not None or atc_nm is not None) * 3
                    + int(atc_cd is not None) * 2
                    + sheet_bonus
                )
                raw_headers = [
                    str(x).replace("\r", " ").replace("\n", " ").strip()
                    for x in row if x is not None and str(x).strip()
                ]

                if sheet_best is None or score > sheet_best["score"]:
                    sheet_best = {
                        "score": score,
                        "found": found,
                        "header_row": idx,
                        "sheet": sheet,
                        "cols": (bc, nm, act, atc_nm, atc_cd, pr),
                        "headers": raw_headers,
                    }

            if sheet_best:
                diagnostics.append({
                    "sheet": sheet,
                    "best_header_row": sheet_best["header_row"],
                    "matched_required": f"{sheet_best['found']}/3",
                    "sample_headers": sheet_best["headers"][:15],
                })
                if sheet_best["found"] == 3:
                    if best is None or sheet_best["score"] > best["score"]:
                        best = sheet_best
    finally:
        wb.close()

    return best, diagnostics, sheet_names


def materialize_xlsx(content, out_path):
    """İndirilen ham içerik .xlsx ise doğrudan, .zip ise içindeki en büyük .xlsx dosyasını çıkarıp kaydeder."""
    if len(content) < 100 or content[:2] != b"PK":
        raise RuntimeError("Geçerli XLSX/ZIP dosyası değil (muhtemelen HTML hata sayfası döndü).")

    with zipfile.ZipFile(io.BytesIO(content)) as zf:
        names = zf.namelist()
        if any(n.lower() == "xl/workbook.xml" or n.lower().endswith("/workbook.xml") for n in names):
            out_path.write_bytes(content)
            return out_path
        xlsx_members = [n for n in names if n.lower().endswith(".xlsx") and not n.startswith("__MACOSX")]
        if not xlsx_members:
            raise RuntimeError(f"ZIP arşivi içinde .xlsx dosyası bulunamadı: {names[:5]}")
        xlsx_members.sort(key=lambda n: zf.getinfo(n).file_size, reverse=True)
        out_path.write_bytes(zf.read(xlsx_members[0]))
        return out_path


def normalize_barcode(val):
    if val is None or isinstance(val, bool):
        return ""
    if isinstance(val, int):
        s = str(val)
    elif isinstance(val, float):
        if math.isnan(val) or math.isinf(val) or val <= 0:
            return ""
        s = str(int(round(val)))
    else:
        raw = str(val).strip()
        if not raw:
            return ""
        if re.match(r"^\d+(?:[.,]\d+)?[eE][+\-]?\d+$", raw):
            try:
                s = str(int(Decimal(raw.replace(",", "."))))
            except (InvalidOperation, ValueError):
                s = ""
        else:
            s = re.sub(r"\D", "", raw.split(".")[0])
    s = s.lstrip("0")
    return s if len(s) >= 6 else ""


def parse_tr_price(val):
    if val is None or isinstance(val, bool):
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
        if s.count(",") > 1:
            parts = s.split(",")
            s = "".join(parts[:-1]) + "." + parts[-1]
        else:
            s = s.replace(",", ".")
    elif "." in s:
        if s.count(".") > 1:
            parts = s.split(".")
            if len(parts[-1]) <= 2:
                s = "".join(parts[:-1]) + "." + parts[-1]
            else:
                s = "".join(parts)

    try:
        num = round(float(s), 2)
        if math.isnan(num) or math.isinf(num) or num <= 0:
            return None
        return num
    except ValueError:
        return None


def extract_dose_and_pack(drug_name):
    norm = normalize_tr(drug_name)
    dose_match = re.search(
        r"(\d+(?:[.,]\d+)?(?:/\d+(?:[.,]\d+)?)?\s*(?:mg|mcg|g|ml|iu|u|mmol|%))",
        norm,
    )
    modifiers = (
        r"(?:adet|x|film|enterik|kapli|mikropellet|pellet|uzatilmis|kontrollu|"
        r"yavas|modifiye|salimli|cigneme|agizda|dagilan|efervesan|sert|yumusak|"
        r"jelatin|blister|kullanima|hazir|dolu|tek|dozluk|cam|plastik|oral|"
        r"enjektabl|liyofilize|f\.|\s)*"
    )
    units = (
        r"(?:tablet|tab|tb|kapsul|kap|draje|ampul|amp|flakon|"
        r"sase|poset|enjektor|kalem|kartus|siringa|doz|inhaler|sprey|sise|"
        r"tup|fitil|supozituvar|ovul|bant|flaster|pastil|paket|blister)"
    )
    pack_match = re.search(rf"(?<!\d)(\d{{1,4}})\s*{modifiers}{units}\b", norm)

    dose = re.sub(r"\s+", " ", dose_match.group(1)).replace(",", ".") if dose_match else "Standart"
    pack = int(pack_match.group(1)) if pack_match else 1
    return dose, max(pack, 1)


def extract_sgk_active_barcodes(sgk_path):
    """SGK EK-4/A Excel dosyasının tüm sayfalarını tarayıp aktif barkod kümesi döndürür."""
    wb = openpyxl.load_workbook(sgk_path, read_only=True, data_only=True)
    barcodes = set()
    try:
        for sheet in wb.sheetnames:
            ws = wb[sheet]
            ws.reset_dimensions()
            header_row = None
            bc_idx = None
            for idx, row in enumerate(ws.iter_rows(max_row=25, values_only=True)):
                if not row:
                    continue
                norm_cols = [normalize_tr(x) if x is not None else "" for x in row]
                found_bc = next((i for i, c in enumerate(norm_cols) if "barkod" in c or "gtin" in c), None)
                if found_bc is not None:
                    header_row = idx
                    bc_idx = found_bc
                    break
            if header_row is None:
                continue
            for row in ws.iter_rows(min_row=header_row + 2, values_only=True):
                if row and bc_idx < len(row):
                    bc = normalize_barcode(row[bc_idx])
                    if bc:
                        barcodes.add(bc)
    finally:
        wb.close()
    return barcodes


def parse_titck_sheet(titck_path, titck_match):
    """Seçilen TİTCK sayfasını openpyxl read_only modunda okuyup ilaç kayıtlarını döndürür."""
    header_row = titck_match["header_row"]
    sheet_name = titck_match["sheet"]
    col_barcode, col_name, col_active, col_atc_name, col_atc_code, col_price = titck_match["cols"]

    wb = openpyxl.load_workbook(titck_path, read_only=True, data_only=True)
    drugs_by_bc = {}
    try:
        ws = wb[sheet_name]
        ws.reset_dimensions()
        for row in ws.iter_rows(min_row=header_row + 2, values_only=True):
            if not row:
                continue
            ncols = len(row)
            if col_barcode >= ncols or col_name >= ncols or col_price >= ncols:
                continue

            bc = normalize_barcode(row[col_barcode])
            if not bc:
                continue
            psf = parse_tr_price(row[col_price])
            if psf is None:
                continue

            raw_name = row[col_name]
            if raw_name is None:
                continue
            name = re.sub(r"\s+", " ", str(raw_name)).strip()
            if not name:
                continue

            active_ing = ""
            if col_active is not None and col_active < ncols and row[col_active] is not None:
                active_ing = clean_ingredient_case(row[col_active])
            if not active_ing and col_atc_name is not None and col_atc_name < ncols and row[col_atc_name] is not None:
                active_ing = clean_ingredient_case(row[col_atc_name])

            atc = ""
            if col_atc_code is not None and col_atc_code < ncols and row[col_atc_code] is not None:
                atc = re.sub(r"\s+", " ", str(row[col_atc_code])).strip()

            dose, pack = extract_dose_and_pack(name)
            act_norm = normalize_tr(active_ing)
            is_combo = "+" in active_ing or "komb" in act_norm or "comb" in act_norm

            drugs_by_bc[bc] = {
                "barcode": bc,
                "name": name,
                "active_ingredient": active_ing,
                "atc": atc,
                "dose": dose,
                "pack_size": pack,
                "is_combo": is_combo,
                "psf": psf,
            }
    finally:
        wb.close()

    return drugs_by_bc


def find_manual_file(keywords):
    MANUAL_DIR.mkdir(exist_ok=True)
    matches = []
    for p in MANUAL_DIR.iterdir():
        if not p.is_file() or p.suffix.lower() != ".xlsx":
            continue
        nm = normalize_tr(p.name)
        if any(k in nm for k in keywords):
            matches.append(p)
    matches.sort(key=os.path.getmtime, reverse=True)
    return matches[0] if matches else None


def resolve_titck_drugs(tmp_dir):
    """Önce manual_uploads kontrol edilir; yoksa TİTCK TL perakende fiyat listesi otomatik keşfedilip indirilir."""
    manual_path = find_manual_file(("titck", "fiyat"))
    if manual_path:
        print(f"Manuel TİTCK dosyası bulundu: {manual_path.name}", flush=True)
        best, diag, sheets = inspect_excel_for_titck(manual_path)
        if not best:
            raise RuntimeError(f"Manuel TİTCK Excel sütun yapısı eşleşmedi. Sayfalar: {sheets} | Önizleme: {diag}")
        drugs_by_bc = parse_titck_sheet(manual_path, best)
        if not drugs_by_bc:
            raise RuntimeError(f"Manuel TİTCK dosyasından geçerli ilaç okunamadı: {manual_path.name}")
        return drugs_by_bc, f"Manuel ({manual_path.name})", True

    pages = discover_titck_price_pages()
    print(f"TİTCK üzerinde {len(pages)} adet aday fiyat listesi sayfası bulundu:", flush=True)
    for score, p_url, label in pages[:8]:
        print(f"  [sayfa_skor={score}] {label} -> {p_url}", flush=True)

    all_diags = []
    small_fallback = None
    file_counter = 0

    for page_score, page_url, page_label in pages[:6]:
        try:
            resp = fetch_with_retry(page_url, retries=2, timeout=35)
            candidates = extract_page_excel_candidates(page_url, resp.text)
            print(f"Sayfa tarandı ({page_url}): {len(candidates)} aday dosya bulundu.", flush=True)
            for c in candidates[:5]:
                print(
                    f"  [dinamik={c['is_dynamic']}, tam={c['is_full']}, tarih={c['date_key']}, skor={c['score']}] "
                    f"{c['ctx'][:90]} -> {c['url']}",
                    flush=True,
                )
        except Exception as e:
            print(f"Sayfa okunamadı ({page_url}): {e}", flush=True)
            all_diags.append({"page": page_url, "error": str(e)})
            continue

        for cand in candidates[:5]:
            url = cand["url"]
            file_counter += 1
            try:
                content = fetch_with_retry(url, retries=2, timeout=45).content
                target = Path(tmp_dir) / f"titck_{file_counter}.xlsx"
                materialize_xlsx(content, target)

                best, diag, sheets = inspect_excel_for_titck(target)
                if not best:
                    all_diags.append({"page": page_url, "url": url, "ctx": cand["ctx"][:80], "sheets": sheets, "diag": diag})
                    continue

                drugs_by_bc = parse_titck_sheet(target, best)
                count = len(drugs_by_bc)
                print(
                    f"Dosya ayrıştırıldı: {cand['ctx'][:80]} | Sayfa: '{best['sheet']}' | "
                    f"Başlık satırı: {best['header_row']} | İlaç sayısı: {count}",
                    flush=True,
                )

                if count >= MIN_FULL_LIST_DRUGS:
                    print(f"Güncel tam TİTCK TL fiyat listesi seçildi ({count} ilaç): {url}", flush=True)
                    return drugs_by_bc, url, False

                if count > 0 and (small_fallback is None or count > len(small_fallback[0])):
                    small_fallback = (drugs_by_bc, url)
                all_diags.append({"page": page_url, "url": url, "sheet": best["sheet"], "parsed_count": count})
            except Exception as e:
                print(f"Aday dosya okunamadı ({url}): {e}", flush=True)
                all_diags.append({"page": page_url, "url": url, "error": str(e)})

    if small_fallback is not None:
        return small_fallback[0], small_fallback[1], False

    raise RuntimeError(
        "Güncel TİTCK TL perakende fiyat Excel'i bulunamadı. "
        f"Taranan sayfalar: {[p[1] for p in pages[:6]]} | "
        f"Özet: {json.dumps(all_diags[:4], ensure_ascii=False)}"
    )


def resolve_sgk_active_barcodes(tmp_dir):
    manual_sgk = find_manual_file(("ek4", "ek-4", "ek_4", "sgk"))
    if manual_sgk:
        print(f"Manuel SGK EK-4/A dosyası bulundu: {manual_sgk.name}", flush=True)
        bcs = extract_sgk_active_barcodes(manual_sgk)
        print(f"Manuel SGK EK-4/A'dan {len(bcs)} aktif barkod okundu.", flush=True)
        return (bcs if bcs else None), f"Manuel ({manual_sgk.name})"

    try:
        resp = fetch_with_retry(SGK_DUYURU_PAGE, retries=2, timeout=30)
        soup = BeautifulSoup(resp.text, "html.parser")

        direct_files = []
        detail_pages = []
        for a in soup.find_all("a", href=True):
            href = a["href"].strip()
            full_url = urljoin(SGK_DUYURU_PAGE, href)
            ctx = get_link_context(a)
            comb = f"{normalize_tr(ctx)} {normalize_tr(href)}"
            is_ek4 = any(k in comb for k in ("ek-4", "ek4", "ek 4", "bedeli odenecek"))
            if not is_ek4:
                continue
            if ".xlsx" in href.lower() or ".zip" in href.lower():
                direct_files.append(full_url)
            elif "/duyuru/" in href.lower():
                detail_pages.append(full_url)

        if not direct_files:
            for d_url in list(dict.fromkeys(detail_pages))[:3]:
                try:
                    d_resp = fetch_with_retry(d_url, retries=2, timeout=25)
                    d_soup = BeautifulSoup(d_resp.text, "html.parser")
                    for a in d_soup.find_all("a", href=True):
                        href = a["href"].strip()
                        if not (".xlsx" in href.lower() or ".zip" in href.lower()):
                            continue
                        comb = f"{normalize_tr(get_link_context(a))} {normalize_tr(href)}"
                        if any(k in comb for k in ("ek-4a", "ek-4/a", "ek4a", "ek_4a", "ek-4", "bedeli")):
                            direct_files.append(urljoin(d_url, href))
                    if direct_files:
                        break
                except Exception:
                    continue

        for idx, x_url in enumerate(list(dict.fromkeys(direct_files))[:3]):
            try:
                content = fetch_with_retry(x_url, retries=2, timeout=45).content
                target = Path(tmp_dir) / f"sgk_ek4a_{idx}.xlsx"
                materialize_xlsx(content, target)
                bcs = extract_sgk_active_barcodes(target)
                if bcs:
                    print(f"SGK EK-4/A indirildi ve {len(bcs)} aktif barkod okundu: {x_url}", flush=True)
                    return bcs, x_url
            except Exception:
                continue
    except Exception as e:
        print(f"Uyarı: SGK EK-4/A indirilemedi, önceki aktiflik durumları korunacak. ({e})", flush=True)

    return None, None


def load_json_safe(path, default):
    if not path.exists():
        return default
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return default


def compute_hash(data_obj):
    raw = json.dumps(data_obj, sort_keys=True, ensure_ascii=False, allow_nan=False).encode("utf-8")
    return hashlib.sha256(raw).hexdigest()


def main():
    DATA_DIR.mkdir(exist_ok=True)
    today_str = datetime.date.today().strftime("%d.%m.%Y")
    old_db = load_json_safe(DB_PATH, {"drugs": []})
    old_drugs = old_db.get("drugs", []) if isinstance(old_db, dict) else []
    old_map = {d["barcode"]: d for d in old_drugs if isinstance(d, dict) and d.get("barcode")}

    with tempfile.TemporaryDirectory() as tmp_dir:
        titck_drugs_by_bc, titck_source, is_manual_titck = resolve_titck_drugs(tmp_dir)
        active_barcodes, sgk_source = resolve_sgk_active_barcodes(tmp_dir)

    if not titck_drugs_by_bc:
        raise RuntimeError("Ayrıştırılan ilaç listesi boş; mevcut veritabanı korunuyor.")

    if not is_manual_titck and len(old_map) >= 1000 and len(titck_drugs_by_bc) < len(old_map) * 0.5:
        raise RuntimeError(
            f"Güvenlik koruması: Yeni listede sadece {len(titck_drugs_by_bc)} ilaç bulundu "
            f"(mevcut: {len(old_map)}). Tam liste yerine değişiklik/ek dosya indirilmiş olabilir; "
            "mevcut veritabanı korundu."
        )

    new_drugs = []
    for bc, item in sorted(titck_drugs_by_bc.items()):
        if active_barcodes is not None:
            is_active = bc in active_barcodes
        else:
            is_active = old_map.get(bc, {}).get("is_active", True)
        item["is_active"] = bool(is_active)
        new_drugs.append(item)

    if compute_hash(old_drugs) == compute_hash(new_drugs):
        print("Değişiklik yok, commit atlanıyor.", flush=True)
        return

    source_desc = (
        f"TİTCK & SGK EK-4/A ({titck_source})"
        if active_barcodes is not None
        else f"TİTCK - SGK önceki aktiflik korundu ({titck_source})"
    )

    new_payload = {
        "meta": {
            "last_updated": today_str,
            "sut_notice_date": today_str,
            "has_new_sut_alert": False,
            "source": source_desc,
            "sgk_source": sgk_source or "",
        },
        "drugs": new_drugs,
    }

    new_map = {d["barcode"]: d for d in new_drugs}
    added = len(set(new_map) - set(old_map))
    removed = len(set(old_map) - set(new_map))
    price_changed = sum(1 for bc in set(new_map) & set(old_map) if new_map[bc]["psf"] != old_map[bc]["psf"])

    DB_PATH.write_text(
        json.dumps(new_payload, ensure_ascii=False, separators=(",", ":"), allow_nan=False),
        encoding="utf-8",
    )

    history = load_json_safe(LOG_PATH, [])
    if not isinstance(history, list):
        history = [history]
    history.insert(0, {
        "date": today_str,
        "total_drugs": len(new_drugs),
        "added": added,
        "removed": removed,
        "price_changed": price_changed,
    })
    LOG_PATH.write_text(json.dumps(history[:20], ensure_ascii=False, indent=2, allow_nan=False), encoding="utf-8")
    print(f"Güncelleme tamamlandı: toplam={len(new_drugs)}, +{added}, -{removed}, fiyat değişen={price_changed}", flush=True)


if __name__ == "__main__":
    main()
