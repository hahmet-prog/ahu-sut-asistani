const DB_NAME = "ahu_sut_local_v1";
const DB_STORE = "kv";
const LS_META_KEY = "ahu_sut_user_meta_v1";
const TITCK_FRESH_DAYS = 7;
const SGK_FRESH_DAYS = 14;
const NLM_FRESH_DAYS = 14;

const DEFAULT_TITCK_URL = "https://www.titck.gov.tr/dinamikmodul/43";
const DEFAULT_SGK_URL = "https://www.sgk.gov.tr/Duyuru";
const DEFAULT_NLM_URL = "https://notebooklm.google.com/";

let rulesData = [];
let drugsData = [];
let remoteStatus = null;
let userMeta = loadUserMeta();

let currentIngredient = null;
let selectedDose = "Tümü";
let sortByUnit = false;
let showInactive = false;

/* ==================== YARDIMCI FONKSİYONLAR ==================== */

const normalizeTR = (str) =>
  String(str ?? "")
    .replace(/[\r\n]+/g, " ")
    .replace(/İ/g, "i")
    .replace(/I/g, "ı")
    .toLowerCase()
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/ı/g, "i")
    .replace(/ş/g, "s")
    .replace(/ğ/g, "g")
    .replace(/ü/g, "u")
    .replace(/ö/g, "o")
    .replace(/ç/g, "c")
    .replace(/\s+/g, " ")
    .trim();

const escapeHTML = (str) =>
  String(str ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");

function cleanIngredientCase(str) {
  const s = String(str ?? "").replace(/\s+/g, " ").trim();
  if (!s) return "";
  const letters = s.match(/[A-Za-zÇĞİÖŞÜçğıöşü]/g);
  if (!letters || !letters.every((ch) => ch === ch.toUpperCase())) return s;
  return s
    .split(/(\s+|\+|\/|-|,)/)
    .map((part) => {
      if (!part || !/[A-Za-zÇĞİÖŞÜçğıöşü]/.test(part[0])) return part;
      if (part.length <= 2) return part;
      const lower = part.replace(/İ/g, "i").replace(/I/g, "i").toLowerCase();
      return lower[0].toUpperCase() + lower.slice(1);
    })
    .join("");
}

function todayTR() {
  const d = new Date();
  const dd = String(d.getDate()).padStart(2, "0");
  const mm = String(d.getMonth() + 1).padStart(2, "0");
  return `${dd}.${mm}.${d.getFullYear()}`;
}

function parseDateTR(str) {
  if (!str) return null;
  const m = String(str).match(/(\d{1,2})\.(\d{1,2})\.(20\d{2})/);
  if (!m) return null;
  const dt = new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1]));
  return Number.isNaN(dt.getTime()) ? null : dt;
}

function daysSince(dateStr) {
  const dt = parseDateTR(dateStr);
  if (!dt) return Infinity;
  const now = new Date();
  const todayMid = new Date(now.getFullYear(), now.getMonth(), now.getDate());
  return Math.floor((todayMid - dt) / 86400000);
}

function isRemoteNewer(remoteDateStr, localDateStr) {
  const r = parseDateTR(remoteDateStr);
  if (!r) return false;
  const l = parseDateTR(localDateStr);
  if (!l) return true;
  return r.getTime() > l.getTime();
}

function showToast(msg = "Kopyalandı!") {
  const t = document.getElementById("toast");
  t.textContent = msg;
  t.classList.remove("hidden");
  clearTimeout(window._toastTimer);
  window._toastTimer = setTimeout(() => t.classList.add("hidden"), 2300);
}

function copyTextSyncFriendly(text) {
  let done = false;
  try {
    const ta = document.createElement("textarea");
    ta.value = text;
    ta.setAttribute("readonly", "");
    ta.style.position = "fixed";
    ta.style.opacity = "0";
    ta.style.left = "-9999px";
    document.body.appendChild(ta);
    ta.select();
    ta.setSelectionRange(0, text.length);
    done = document.execCommand("copy");
    document.body.removeChild(ta);
  } catch {
    done = false;
  }
  if (!done && navigator.clipboard && window.isSecureContext) {
    navigator.clipboard.writeText(text).catch(() => {});
    return true;
  }
  return done;
}

function showImportStatus(msg, type = "info") {
  const bar = document.getElementById("import-status-bar");
  bar.textContent = msg;
  bar.className = "import-status-bar";
  if (type === "error") bar.classList.add("is-error");
  if (type === "success") bar.classList.add("is-success");
}

/* ==================== YEREL DEPOLAMA (localStorage + IndexedDB) ==================== */

function loadUserMeta() {
  try {
    const raw = localStorage.getItem(LS_META_KEY);
    return raw ? JSON.parse(raw) : {};
  } catch {
    return {};
  }
}

function saveUserMeta() {
  try {
    localStorage.setItem(LS_META_KEY, JSON.stringify(userMeta));
  } catch {
    // Sessiz geç
  }
}

function openIDB() {
  return new Promise((resolve, reject) => {
    if (!("indexedDB" in window)) {
      reject(new Error("Tarayıcı IndexedDB desteklemiyor."));
      return;
    }
    const req = indexedDB.open(DB_NAME, 1);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(DB_STORE)) {
        db.createObjectStore(DB_STORE);
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error || new Error("IndexedDB açılamadı."));
  });
}

async function idbGet(key) {
  try {
    const db = await openIDB();
    return await new Promise((resolve, reject) => {
      const tx = db.transaction(DB_STORE, "readonly");
      const req = tx.objectStore(DB_STORE).get(key);
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
  } catch {
    return null;
  }
}

async function idbSet(key, value) {
  try {
    const db = await openIDB();
    await new Promise((resolve, reject) => {
      const tx = db.transaction(DB_STORE, "readwrite");
      tx.objectStore(DB_STORE).put(value, key);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
    return true;
  } catch {
    return false;
  }
}

/* ==================== VERİ İNDEKSLEME ==================== */

function prepareDrugs(list) {
  return (list || []).map((d) => ({
    ...d,
    _normName: normalizeTR(d.name),
    _normIng: normalizeTR(d.active_ingredient),
  }));
}

/* ==================== TARAYICI İÇİ EXCEL AYRIŞTIRICI (SheetJS) ==================== */

function normalizeBarcode(val) {
  if (val === null || val === undefined || typeof val === "boolean") return "";
  let s = "";
  if (typeof val === "number") {
    if (!Number.isFinite(val) || val <= 0) return "";
    s = String(Math.round(val));
  } else {
    const raw = String(val).trim();
    if (!raw) return "";
    if (/^\d+(?:[.,]\d+)?[eE][+\-]?\d+$/.test(raw)) {
      const num = Number(raw.replace(",", "."));
      s = Number.isFinite(num) && num > 0 ? String(Math.round(num)) : "";
    } else {
      s = raw.split(".")[0].replace(/\D/g, "");
    }
  }
  s = s.replace(/^0+/, "");
  return s.length >= 6 ? s : "";
}

function parseTRPrice(val) {
  if (val === null || val === undefined || typeof val === "boolean") return null;
  if (typeof val === "number") {
    return Number.isFinite(val) && val > 0 ? Math.round(val * 100) / 100 : null;
  }
  let s = String(val).trim().replace(/[^\d.,]/g, "");
  if (!s) return null;
  if (s.includes(",") && s.includes(".")) {
    if (s.lastIndexOf(",") > s.lastIndexOf(".")) {
      s = s.replace(/\./g, "").replace(",", ".");
    } else {
      s = s.replace(/,/g, "");
    }
  } else if (s.includes(",")) {
    const parts = s.split(",");
    s = parts.length > 2 ? parts.slice(0, -1).join("") + "." + parts[parts.length - 1] : s.replace(",", ".");
  } else if (s.includes(".")) {
    const parts = s.split(".");
    if (parts.length > 2) {
      s = parts[parts.length - 1].length <= 2
        ? parts.slice(0, -1).join("") + "." + parts[parts.length - 1]
        : parts.join("");
    }
  }
  const num = Number(s);
  return Number.isFinite(num) && num > 0 ? Math.round(num * 100) / 100 : null;
}

function extractDoseAndPack(drugName) {
  const norm = normalizeTR(drugName);
  const doseMatch = norm.match(/(\d+(?:[.,]\d+)?(?:\/\d+(?:[.,]\d+)?)?\s*(?:mg|mcg|g|ml|iu|u|mmol|%))/);
  const packMatch = norm.match(
    /(?:^|[^\d])(\d{1,4})\s*(?:adet|x|film|enterik|kapli|mikropellet|pellet|uzatilmis|kontrollu|yavas|modifiye|salimli|cigneme|agizda|dagilan|efervesan|sert|yumusak|jelatin|blister|kullanima|hazir|dolu|tek|dozluk|cam|plastik|oral|enjektabl|liyofilize|f\.|\s)*(?:tablet|tab|tb|kapsul|kap|draje|ampul|amp|flakon|sase|poset|enjektor|kalem|kartus|siringa|doz|inhaler|sprey|sise|tup|fitil|supozituvar|ovul|bant|flaster|pastil|paket|blister)\b/
  );
  const dose = doseMatch ? doseMatch[1].replace(/\s+/g, " ").replace(",", ".") : "Standart";
  const pack = packMatch ? Math.max(parseInt(packMatch[1], 10) || 1, 1) : 1;
  return { dose, pack };
}

function pickTitckColumns(normCols) {
  const findIdx = (pred) => {
    const i = normCols.findIndex(pred);
    return i >= 0 ? i : null;
  };

  const colBarcode = findIdx((c) => c.includes("barkod") || c.includes("gtin"));

  const nameExclude = ["firma", "uretici", "ingilizce", "etkin", "etken", "atc", "sinif", "grup", "tarih", "kod", "barkod"];
  let colName = findIdx(
    (c) =>
      (c.includes("ilac") || c.includes("mustahzar") || c.includes("urun")) &&
      c.includes("ad") &&
      !["firma", "uretici", "ingilizce", "etkin", "etken", "atc"].some((x) => c.includes(x))
  );
  if (colName === null) {
    colName = findIdx((c) => c.includes("ilac") && !nameExclude.some((x) => c.includes(x)));
  }
  if (colName === null) {
    colName = findIdx((c) => (c.includes("urun") || c.includes("mustahzar")) && !nameExclude.some((x) => c.includes(x)));
  }

  let colActive = findIdx((c) => (c.includes("etkin") || c.includes("etken")) && !c.includes("kod"));
  if (colActive === null) colActive = findIdx((c) => c.includes("etkin") || c.includes("etken"));

  const colAtcName = findIdx((c) => c.includes("atc") && c.includes("ad"));
  let colAtcCode = findIdx((c) => c.includes("atc") && c.includes("kod"));
  if (colAtcCode === null) colAtcCode = findIdx((c) => c.includes("atc") && !c.includes("ad"));

  const badPrice = [
    "depocu", "imalat", "fabrika", "eczaci", "eski", "esdeger", "referans", "kaynak",
    "grf", "gkf", "eur", "euro", "€", "dolar", "usd", "kamu", "haric",
    "tarih", "fark", "aciklama", "oran", "tur",
  ];
  const badRetail = ["haric", "eski", "eur", "euro", "€", "dolar", "usd", "tarih", "fark"];
  const badRetailFallback = ["eski", "eur", "euro", "€", "dolar", "usd", "tarih", "fark"];

  const priceRules = [
    (c) => c.includes("perakende") && c.includes("kdv") && !badRetail.some((x) => c.includes(x)),
    (c) => c.includes("perakende") && !badRetail.some((x) => c.includes(x)),
    (c) => c.includes("psf") && !badRetail.some((x) => c.includes(x)),
    (c) => c.includes("satis") && c.includes("fiyat") && !badPrice.some((x) => c.includes(x)),
    (c) => c.includes("fiyat") && !badPrice.some((x) => c.includes(x)),
    (c) => c.includes("perakende") && !badRetailFallback.some((x) => c.includes(x)),
  ];

  let colPrice = null;
  for (const rule of priceRules) {
    colPrice = findIdx(rule);
    if (colPrice !== null) break;
  }

  return { colBarcode, colName, colActive, colAtcName, colAtcCode, colPrice };
}

function sheetNameBonus(name) {
  const sn = normalizeTR(name);
  let bonus = 0;
  if (sn.includes("aktif")) bonus += 8;
  if (sn.includes("fiyat") || sn.includes("guncel")) bonus += 2;
  if (["pasif", "iptal", "arsiv", "referans", "degis", "fark", "eski", "kapak", "ozet"].some((b) => sn.includes(b))) {
    bonus -= 12;
  }
  return bonus;
}

function parseTitckWorkbook(workbook, existingDrugs) {
  let best = null;
  const sheetDebug = [];

  for (const sheetName of workbook.SheetNames) {
    const ws = workbook.Sheets[sheetName];
    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null, raw: true });
    const bonus = sheetNameBonus(sheetName);
    let sheetBest = null;

    const scanLimit = Math.min(rows.length, 35);
    for (let r = 0; r < scanLimit; r++) {
      const row = rows[r];
      if (!Array.isArray(row) || row.length === 0) continue;
      const normCols = row.map((cell) => normalizeTR(cell));
      const cols = pickTitckColumns(normCols);
      const found = Number(cols.colBarcode !== null) + Number(cols.colName !== null) + Number(cols.colPrice !== null);
      const score =
        found * 20 +
        Number(cols.colActive !== null || cols.colAtcName !== null) * 3 +
        Number(cols.colAtcCode !== null) * 2 +
        bonus;

      if (!sheetBest || score > sheetBest.score) {
        sheetBest = {
          score,
          found,
          headerRow: r,
          sheetName,
          cols,
          rows,
          sampleHeaders: row.filter((x) => x !== null && String(x).trim() !== "").slice(0, 10),
        };
      }
    }

    if (sheetBest) {
      sheetDebug.push(`${sheetName} (${sheetBest.found}/3)`);
      if (sheetBest.found === 3 && (!best || sheetBest.score > best.score)) {
        best = sheetBest;
      }
    }
  }

  if (!best) {
    throw new Error(
      `Bu dosyada Barkod, İlaç Adı ve TL Perakende Fiyat sütunları bulunamadı. (Taranan sayfalar: ${sheetDebug.join(", ") || "yok"}). Lütfen Euro Referans listesi değil, TİTCK Detaylı İlaç Fiyat Listesi dosyasını seçin.`
    );
  }

  const oldActiveMap = new Map((existingDrugs || []).map((d) => [d.barcode, d.is_active]));
  const hasPreviousSgk = Boolean(userMeta.sgkImportedAt);
  const { colBarcode, colName, colActive, colAtcName, colAtcCode, colPrice } = best.cols;
  const byBarcode = new Map();

  for (let i = best.headerRow + 1; i < best.rows.length; i++) {
    const row = best.rows[i];
    if (!Array.isArray(row)) continue;

    const bc = normalizeBarcode(row[colBarcode]);
    if (!bc) continue;
    const psf = parseTRPrice(row[colPrice]);
    if (psf === null) continue;

    const rawName = row[colName];
    if (rawName === null || rawName === undefined) continue;
    const name = String(rawName).replace(/\s+/g, " ").trim();
    if (!name) continue;

    let activeIng = "";
    if (colActive !== null && row[colActive] != null) {
      activeIng = cleanIngredientCase(row[colActive]);
    }
    if (!activeIng && colAtcName !== null && row[colAtcName] != null) {
      activeIng = cleanIngredientCase(row[colAtcName]);
    }
    const atc = colAtcCode !== null && row[colAtcCode] != null ? String(row[colAtcCode]).trim() : "";

    const { dose, pack } = extractDoseAndPack(name);
    const actNorm = normalizeTR(activeIng);
    const isCombo = activeIng.includes("+") || actNorm.includes("komb") || actNorm.includes("comb");
    const isActive = hasPreviousSgk ? (oldActiveMap.has(bc) ? oldActiveMap.get(bc) : true) : true;

    byBarcode.set(bc, {
      barcode: bc,
      name,
      active_ingredient: activeIng,
      atc,
      dose,
      pack_size: pack,
      is_combo: isCombo,
      is_active: Boolean(isActive),
      psf,
    });
  }

  const result = Array.from(byBarcode.values());
  if (!result.length) {
    throw new Error(`'${best.sheetName}' sayfasında geçerli fiyatlı ilaç satırı bulunamadı.`);
  }
  return { drugs: result, sheetName: best.sheetName };
}

function parseSgkWorkbook(workbook) {
  const barcodes = new Set();

  for (const sheetName of workbook.SheetNames) {
    const ws = workbook.Sheets[sheetName];
    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null, raw: true });
    let headerRow = -1;
    let bcIdx = -1;

    const scanLimit = Math.min(rows.length, 30);
    for (let r = 0; r < scanLimit; r++) {
      const row = rows[r];
      if (!Array.isArray(row)) continue;
      const idx = row.findIndex((c) => {
        const n = normalizeTR(c);
        return n.includes("barkod") || n.includes("gtin");
      });
      if (idx >= 0) {
        headerRow = r;
        bcIdx = idx;
        break;
      }
    }

    if (headerRow < 0) continue;
    for (let i = headerRow + 1; i < rows.length; i++) {
      const row = rows[i];
      if (!Array.isArray(row)) continue;
      const bc = normalizeBarcode(row[bcIdx]);
      if (bc) barcodes.add(bc);
    }
  }

  if (barcodes.size === 0) {
    throw new Error("Bu dosyada 'Barkod' sütunu veya geçerli barkod bulunamadı. Lütfen SGK EK-4/A Excel dosyasını seçin.");
  }
  return barcodes;
}

/* ==================== DURUM KARTLARI (YEŞİL / KIRMIZI) ==================== */

function setCardState(cardId, badgeId, isGreen, badgeText) {
  const card = document.getElementById(cardId);
  const badge = document.getElementById(badgeId);
  card.classList.toggle("state-green", isGreen);
  card.classList.toggle("state-red", !isGreen);
  badge.textContent = badgeText;
}

function updateSourceDashboard() {
  const rTitck = remoteStatus?.titck || {};
  const rSgk = remoteStatus?.sgk || {};

  // Resmi sayfa linkleri
  document.getElementById("link-titck").href = rTitck.page_url || DEFAULT_TITCK_URL;
  document.getElementById("link-sgk").href = rSgk.page_url || DEFAULT_SGK_URL;
  const savedNlmUrl = userMeta.nlmUrl || DEFAULT_NLM_URL;
  document.getElementById("link-nlm").href = savedNlmUrl;

  // 1) TİTCK Durumu
  const hasRealTitck = Boolean(userMeta.titckImportedAt && (userMeta.titckCount || 0) >= 50);
  const titckRemoteNewer = hasRealTitck && isRemoteNewer(rTitck.latest_date, userMeta.titckImportedAt);
  const titckExpired = hasRealTitck && daysSince(userMeta.titckImportedAt) > TITCK_FRESH_DAYS;
  const titckGreen = hasRealTitck && !titckRemoteNewer && !titckExpired;

  setCardState(
    "card-titck",
    "badge-titck",
    titckGreen,
    titckGreen ? "Güncel" : !hasRealTitck ? "Yüklenmedi" : "Güncelleme Var"
  );

  const metaTitckEl = document.getElementById("meta-titck");
  if (hasRealTitck) {
    metaTitckEl.textContent = `Yüklü: ${userMeta.titckImportedAt} (${userMeta.titckCount.toLocaleString("tr-TR")} ilaç)`;
  } else {
    metaTitckEl.textContent = "Örnek başlangıç listesi aktif. TİTCK'ten indirip Excel'i buraya yükleyin.";
  }

  const remoteTitckEl = document.getElementById("remote-titck");
  if (rTitck.latest_date) {
    remoteTitckEl.classList.remove("hidden");
    remoteTitckEl.textContent = titckRemoteNewer
      ? `Yeni resmi liste tespit edildi: ${rTitck.latest_date}`
      : `Son resmi TİTCK tarihi: ${rTitck.latest_date}`;
  } else {
    remoteTitckEl.classList.add("hidden");
  }

  // 2) SGK EK-4/A Durumu
  const hasSgk = Boolean(userMeta.sgkImportedAt);
  const sgkRemoteNewer = hasSgk && isRemoteNewer(rSgk.latest_date, userMeta.sgkImportedAt);
  const sgkExpired = hasSgk && daysSince(userMeta.sgkImportedAt) > SGK_FRESH_DAYS;
  const sgkGreen = hasSgk && !sgkRemoteNewer && !sgkExpired;

  setCardState(
    "card-sgk",
    "badge-sgk",
    sgkGreen,
    sgkGreen ? "Güncel" : !hasSgk ? "Yüklenmedi" : "Güncelleme Var"
  );

  const metaSgkEl = document.getElementById("meta-sgk");
  if (hasSgk) {
    metaSgkEl.textContent = `Yüklü: ${userMeta.sgkImportedAt} (${(userMeta.sgkCount || 0).toLocaleString("tr-TR")} aktif barkod)`;
  } else {
    metaSgkEl.textContent = "Ödenen / ödenmeyen ilaç ayrımı için SGK EK-4/A Excel'i yükleyin.";
  }

  const remoteSgkEl = document.getElementById("remote-sgk");
  if (rSgk.latest_date) {
    remoteSgkEl.classList.remove("hidden");
    remoteSgkEl.textContent = sgkRemoteNewer
      ? `Yeni SGK duyurusu: ${rSgk.latest_date}`
      : `Son SGK duyuru tarihi: ${rSgk.latest_date}`;
  } else {
    remoteSgkEl.classList.add("hidden");
  }

  // 3) NotebookLM SUT Durumu
  const hasNlmUrl = Boolean(userMeta.nlmUrl);
  const hasNlmConfirmed = Boolean(userMeta.nlmUpdatedAt);
  const nlmRemoteNewer = hasNlmConfirmed && isRemoteNewer(rSgk.latest_date, userMeta.nlmUpdatedAt);
  const nlmExpired = hasNlmConfirmed && daysSince(userMeta.nlmUpdatedAt) > NLM_FRESH_DAYS;
  const nlmGreen = hasNlmUrl && hasNlmConfirmed && !nlmRemoteNewer && !nlmExpired;

  setCardState(
    "card-nlm",
    "badge-nlm",
    nlmGreen,
    nlmGreen ? "Güncel" : !hasNlmUrl ? "Link Ayarlanmadı" : "SUT Kontrol Et"
  );

  const metaNlmEl = document.getElementById("meta-nlm");
  if (hasNlmUrl && hasNlmConfirmed) {
    metaNlmEl.textContent = `Defter bağlı • Son SUT güncellemesi: ${userMeta.nlmUpdatedAt}`;
  } else if (hasNlmUrl) {
    metaNlmEl.textContent = "Defter bağlı • Güncel SUT PDF'ini yükleyince '✓ Güncel'e basın.";
  } else {
    metaNlmEl.textContent = "SUT PDF'ini NotebookLM'e yükleyip ⚙️ Link ile defterinizi bağlayın.";
  }

  const remoteNlmEl = document.getElementById("remote-nlm");
  if (rSgk.latest_date && nlmRemoteNewer) {
    remoteNlmEl.classList.remove("hidden");
    remoteNlmEl.textContent = `SGK'da yeni SUT/EK-4 duyurusu (${rSgk.latest_date}) — PDF'i güncelleyin.`;
  } else {
    remoteNlmEl.classList.add("hidden");
  }

  // Üst Genel Durum Butonu & Banner
  const greenCount = Number(titckGreen) + Number(sgkGreen) + Number(nlmGreen);
  const allGreen = greenCount === 3;
  const overallBtn = document.getElementById("toggle-sources-btn");
  overallBtn.classList.toggle("status-green", allGreen);
  overallBtn.classList.toggle("status-red", !allGreen);
  document.getElementById("overall-status-text").textContent = allGreen
    ? "Tümü Güncel (3/3)"
    : `Güncelleme (${greenCount}/3)`;

  const banner = document.getElementById("version-banner");
  const totalCount = drugsData.length.toLocaleString("tr-TR");
  banner.textContent = hasRealTitck
    ? `${totalCount} ilaç yüklü • Son fiyat: ${userMeta.titckImportedAt}${hasSgk ? ` • EK-4/A: ${userMeta.sgkImportedAt}` : ""}`
    : `${totalCount} örnek ilaç yüklü • Gerçek liste için yukarıdan TİTCK Excel yükleyin.`;
}

/* ==================== NOTEBOOKLM HIZLI SORGU ==================== */

function askInNotebookLM(ingredientName) {
  const prompt = `${ingredientName} için güncel SGK SUT'a göre Aile Hekimliği Uzmanı rapor çıkarabilir mi? Rapor başlangıç ve idame şartları, geçerli ICD-10 tanı kodları, uzman/doz kısıtlamaları ve MEDULA rapor açıklama kuralları nelerdir?`;
  copyTextSyncFriendly(prompt);
  const url = userMeta.nlmUrl || DEFAULT_NLM_URL;
  window.open(url, "_blank", "noopener,noreferrer");
  showToast("SUT sorusu kopyalandı! Açılan NotebookLM'de yapıştırın.");
}

/* ==================== ARAMA VE DETAY ==================== */

function renderResults(query) {
  const q = normalizeTR(query);
  const container = document.getElementById("search-results");
  container.innerHTML = "";

  // key: normalizeTR(ing) -> { label, hasRule, ruleRef, sampleDrug }
  const matched = new Map();

  for (const r of rulesData) {
    const nr = normalizeTR(r.active_ingredient);
    if (!q || nr.includes(q)) {
      matched.set(nr, {
        label: r.active_ingredient,
        ruleRef: r.sut_reference,
        hasRule: true,
      });
    }
  }

  if (q) {
    for (const d of drugsData) {
      if (d._normName.includes(q) || d._normIng.includes(q)) {
        const parts = d.active_ingredient
          ? d.active_ingredient.split("+").map((p) => p.trim()).filter(Boolean)
          : [d.name];
        for (const p of parts) {
          const np = normalizeTR(p);
          if (!np || matched.has(np)) continue;
          const rule = rulesData.find((r) => normalizeTR(r.active_ingredient) === np);
          matched.set(np, {
            label: rule ? rule.active_ingredient : p,
            ruleRef: rule ? rule.sut_reference : "Piyasa listesi • SUT için NotebookLM'e tek tıkla sor",
            hasRule: Boolean(rule),
          });
          if (matched.size >= 25) break;
        }
      }
      if (matched.size >= 25) break;
    }
  }

  const list = Array.from(matched.values()).slice(0, 20);
  if (q && list.length === 0) {
    container.innerHTML = `<div class="result-item"><div><strong>Sonuç bulunamadı</strong><small>Farklı bir yazım deneyin veya güncel TİTCK Excel dosyasını yükleyin.</small></div></div>`;
    return;
  }

  list.forEach((item) => {
    const el = document.createElement("div");
    el.className = "result-item";
    el.innerHTML = `
      <div>
        <strong>${escapeHTML(item.label)}</strong>
        <small>${escapeHTML(item.ruleRef)}</small>
      </div>
      <span>›</span>
    `;
    el.addEventListener("click", () => {
      currentIngredient = item.label;
      selectedDose = "Tümü";
      renderDetail();
      container.innerHTML = "";
    });
    container.appendChild(el);
  });
}

function renderDetail() {
  const box = document.getElementById("drug-detail");
  box.classList.remove("hidden");

  const normIng = normalizeTR(currentIngredient);
  const rule = rulesData.find((r) => normalizeTR(r.active_ingredient) === normIng);
  const relatedDrugs = drugsData.filter(
    (d) => (d._normIng && d._normIng.includes(normIng)) || d._normName.includes(normIng)
  );
  const doses = ["Tümü", ...new Set(relatedDrugs.map((d) => d.dose || "Standart"))];

  let filtered = relatedDrugs.filter((d) => (showInactive ? true : d.is_active));
  if (selectedDose !== "Tümü") {
    filtered = filtered.filter((d) => (d.dose || "Standart") === selectedDose);
  }

  filtered.sort((a, b) => {
    const pA = Number(a.psf) || 0;
    const pB = Number(b.psf) || 0;
    const uA = pA / Math.max(Number(a.pack_size) || 1, 1);
    const uB = pB / Math.max(Number(b.pack_size) || 1, 1);
    return sortByUnit ? uA - uB : pA - pB;
  });

  box.innerHTML = `
    <div class="card">
      <div class="card-head-row">
        <h2>${escapeHTML(currentIngredient)} — Rapor Şartları</h2>
        <button id="ask-nlm-btn" class="btn btn-sm btn-nlm" type="button">🤖 NotebookLM'de SUT'a Sor</button>
      </div>
      ${rule?.dose_or_branch_warning ? `<div class="warning-box">⚠️ ${escapeHTML(rule.dose_or_branch_warning)}</div>` : ""}
      ${
        rule
          ? `<p style="font-size:0.82rem;color:#64748b;margin-bottom:8px;"><strong>Kaynak:</strong> ${escapeHTML(rule.sut_reference)}</p>
             <ul class="conditions-list">${rule.conditions.map((c) => `<li>${escapeHTML(c)}</li>`).join("")}</ul>`
          : `<p style="font-size:0.88rem;color:#475569;line-height:1.45;">Bu etken madde için hazır kısa özet eklenmemiş. Yukarıdaki <strong>🤖 NotebookLM'de SUT'a Sor</strong> butonuna basarak güncel SUT PDF defterinizden anında yanıt alabilirsiniz.</p>`
      }
    </div>

    ${
      rule
        ? `
    <div class="card">
      <h2>Geçerli ICD-10 Tanı Kodları</h2>
      ${rule.icd10_codes
        .map(
          (ic) => `
        <div class="icd-row">
          <span><strong>${escapeHTML(ic.code)}</strong> — ${escapeHTML(ic.desc)}</span>
          <button class="btn btn-sm js-copy-icd" type="button" data-code="${escapeHTML(ic.code)}">Kopyala</button>
        </div>`
        )
        .join("")}
    </div>

    <div class="card">
      <h2>Hazır MEDULA Açıklama Şablonu</h2>
      <textarea id="medula-text" class="medula-box">${escapeHTML(rule.medula_template)}</textarea>
      <button id="copy-medula-btn" class="btn btn-full" type="button">📋 Açıklamayı Kopyala</button>
    </div>`
        : ""
    }

    <div class="card">
      <h2>Piyasa Preparatları (${filtered.length} sonuç • Ucuzdan Pahalıya)</h2>
      <div class="filter-bar">
        ${doses
          .map(
            (d) =>
              `<button class="pill js-dose-btn ${d === selectedDose ? "active" : ""}" type="button" data-dose="${escapeHTML(d)}">${escapeHTML(d)}</button>`
          )
          .join("")}
      </div>
      <div class="filter-bar">
        <button id="sort-pack-btn" class="pill ${!sortByUnit ? "active" : ""}" type="button">Kutu Fiyatı</button>
        <button id="sort-unit-btn" class="pill ${sortByUnit ? "active" : ""}" type="button">Birim (1 Adet) Fiyatı</button>
        <button id="toggle-inactive-btn" class="pill ${showInactive ? "active" : ""}" type="button">Ödenmeyenleri Göster</button>
      </div>
      <div>
        ${
          filtered.length
            ? filtered
                .slice(0, 100)
                .map((d) => {
                  const psf = Number(d.psf) || 0;
                  const pack = Math.max(Number(d.pack_size) || 1, 1);
                  return `
                  <div class="prep-card ${d.is_active ? "" : "inactive"}">
                    <div>
                      <strong>${escapeHTML(d.name)}</strong><br/>
                      <small style="color:#64748b">${d.is_combo ? "Kombinasyon • " : ""}${pack} adet ${d.is_active ? "" : "• ÖDEME DIŞI"}</small>
                    </div>
                    <div class="price-col">
                      <div class="price-main">${psf.toFixed(2)} ₺</div>
                      <div class="price-unit">${(psf / pack).toFixed(2)} ₺ / adet</div>
                    </div>
                  </div>`;
                })
                .join("")
            : "<p style='font-size:0.9rem;color:#64748b'>Bu filtrede preparat bulunamadı.</p>"
        }
      </div>
    </div>
  `;

  document.getElementById("ask-nlm-btn").addEventListener("click", () => askInNotebookLM(currentIngredient));
  box.querySelectorAll(".js-copy-icd").forEach((btn) =>
    btn.addEventListener("click", () => {
      copyTextSyncFriendly(btn.dataset.code);
      showToast(`${btn.dataset.code} kopyalandı!`);
    })
  );
  const copyMedula = document.getElementById("copy-medula-btn");
  if (copyMedula) {
    copyMedula.addEventListener("click", () => {
      copyTextSyncFriendly(document.getElementById("medula-text").value);
      showToast("MEDULA açıklaması kopyalandı!");
    });
  }
  box.querySelectorAll(".js-dose-btn").forEach((btn) =>
    btn.addEventListener("click", () => {
      selectedDose = btn.dataset.dose;
      renderDetail();
    })
  );
  document.getElementById("sort-pack-btn").addEventListener("click", () => {
    sortByUnit = false;
    renderDetail();
  });
  document.getElementById("sort-unit-btn").addEventListener("click", () => {
    sortByUnit = true;
    renderDetail();
  });
  document.getElementById("toggle-inactive-btn").addEventListener("click", () => {
    showInactive = !showInactive;
    renderDetail();
  });
}

/* ==================== EXCEL YÜKLEME İŞLEYİCİLERİ ==================== */

async function handleExcelUpload(file, mode) {
  if (!file) return;
  if (typeof XLSX === "undefined") {
    showImportStatus(
      "Excel okuyucu kütüphanesi henüz yüklenmedi. İnternet bağlantınız varken sayfayı bir kez yenileyin.",
      "error"
    );
    return;
  }

  showImportStatus(`${file.name} okunuyor, lütfen bekleyin...`, "info");

  // Tarayıcının yükleme mesajını çizmesine fırsat ver
  await new Promise((r) => setTimeout(r, 40));

  try {
    const buffer = await file.arrayBuffer();
    const workbook = XLSX.read(buffer, { type: "array" });

    if (mode === "titck") {
      const { drugs, sheetName } = parseTitckWorkbook(workbook, drugsData);
      drugsData = prepareDrugs(drugs);

      // Eğer daha önce SGK aktif barkodları yüklendiyse hemen uygula
      const savedSgk = await idbGet("sgk_barcodes");
      if (Array.isArray(savedSgk) && savedSgk.length > 0) {
        const activeSet = new Set(savedSgk);
        drugsData.forEach((d) => {
          d.is_active = activeSet.has(d.barcode);
        });
      }

      const persisted = await idbSet(
        "drugs",
        drugsData.map(({ _normName, _normIng, ...clean }) => clean)
      );

      userMeta.titckImportedAt = todayTR();
      userMeta.titckCount = drugsData.length;
      userMeta.titckFileName = file.name;
      saveUserMeta();

      updateSourceDashboard();
      renderResults(document.getElementById("search-input").value);
      if (currentIngredient) renderDetail();

      showImportStatus(
        `✅ ${drugsData.length.toLocaleString("tr-TR")} ilaç '${sheetName}' sayfasından başarıyla yüklendi${persisted ? " ve çevrimdışı kaydedildi." : " (bu oturum için aktif)."}`,
        "success"
      );
      showToast(`${drugsData.length.toLocaleString("tr-TR")} ilaç güncellendi!`);
    } else if (mode === "sgk") {
      const activeSet = parseSgkWorkbook(workbook);
      await idbSet("sgk_barcodes", Array.from(activeSet));

      let activeMatches = 0;
      drugsData.forEach((d) => {
        d.is_active = activeSet.has(d.barcode);
        if (d.is_active) activeMatches++;
      });

      if (userMeta.titckImportedAt) {
        await idbSet(
          "drugs",
          drugsData.map(({ _normName, _normIng, ...clean }) => clean)
        );
      }

      userMeta.sgkImportedAt = todayTR();
      userMeta.sgkCount = activeSet.size;
      saveUserMeta();

      updateSourceDashboard();
      if (currentIngredient) renderDetail();

      showImportStatus(
        `✅ SGK EK-4/A işlendi: ${activeSet.size.toLocaleString("tr-TR")} aktif barkod okundu (${activeMatches.toLocaleString("tr-TR")} ilaç ödenir olarak işaretlendi).`,
        "success"
      );
      showToast("SGK EK-4/A ödeme listesi güncellendi!");
    }
  } catch (err) {
    console.error(err);
    showImportStatus(`❌ Hata: ${err.message || "Excel dosyası okunamadı."}`, "error");
  }
}

/* ==================== OLAY BAĞLANTILARI VE BAŞLATMA ==================== */

function bindEvents() {
  const toggleBtn = document.getElementById("toggle-sources-btn");
  const panel = document.getElementById("sources-panel");
  toggleBtn.addEventListener("click", () => {
    const isHidden = panel.classList.toggle("hidden");
    toggleBtn.setAttribute("aria-expanded", String(!isHidden));
  });

  // TİTCK Excel yükleme
  const titckInput = document.getElementById("input-titck-file");
  document.getElementById("btn-upload-titck").addEventListener("click", () => titckInput.click());
  titckInput.addEventListener("change", (e) => {
    const f = e.target.files?.[0];
    titckInput.value = "";
    handleExcelUpload(f, "titck");
  });

  // SGK EK-4/A Excel yükleme
  const sgkInput = document.getElementById("input-sgk-file");
  document.getElementById("btn-upload-sgk").addEventListener("click", () => sgkInput.click());
  sgkInput.addEventListener("change", (e) => {
    const f = e.target.files?.[0];
    sgkInput.value = "";
    handleExcelUpload(f, "sgk");
  });

  // NotebookLM Link Ayarlama
  const cfgBox = document.getElementById("nlm-config-box");
  const urlInput = document.getElementById("nlm-url-input");
  document.getElementById("btn-nlm-config").addEventListener("click", () => {
    urlInput.value = userMeta.nlmUrl || "";
    cfgBox.classList.toggle("hidden");
    if (!cfgBox.classList.contains("hidden")) urlInput.focus();
  });

  document.getElementById("btn-nlm-cancel").addEventListener("click", () => {
    cfgBox.classList.add("hidden");
  });

  document.getElementById("btn-nlm-save").addEventListener("click", () => {
    const raw = urlInput.value.trim();
    if (!raw) {
      delete userMeta.nlmUrl;
      saveUserMeta();
      cfgBox.classList.add("hidden");
      updateSourceDashboard();
      showToast("NotebookLM linki sıfırlandı.");
      return;
    }
    try {
      const parsed = new URL(raw);
      if (!["http:", "https:"].includes(parsed.protocol)) throw new Error("Geçersiz protokol");
      userMeta.nlmUrl = parsed.toString();
      if (!userMeta.nlmUpdatedAt) userMeta.nlmUpdatedAt = todayTR();
      saveUserMeta();
      cfgBox.classList.add("hidden");
      updateSourceDashboard();
      showToast("NotebookLM defter linki kaydedildi!");
    } catch {
      showToast("Lütfen https:// ile başlayan geçerli bir link girin.");
    }
  });

  document.getElementById("btn-nlm-confirm").addEventListener("click", () => {
    if (!userMeta.nlmUrl) {
      cfgBox.classList.remove("hidden");
      urlInput.focus();
      showToast("Önce kendi NotebookLM defter linkinizi kaydedin.");
      return;
    }
    userMeta.nlmUpdatedAt = todayTR();
    saveUserMeta();
    updateSourceDashboard();
    showToast("NotebookLM SUT güncelliği onaylandı ✓");
  });

  // Arama
  document.getElementById("search-input").addEventListener("input", (e) => renderResults(e.target.value));
}

async function init() {
  if ("serviceWorker" in navigator) {
    navigator.serviceWorker.register("sw.js").catch(() => {});
  }
  bindEvents();

  try {
    const [rulesRes, dbRes, statusRes] = await Promise.all([
      fetch("data/sut_rules.json"),
      fetch("data/drugs_db.json"),
      fetch("data/status.json").catch(() => null),
    ]);

    if (rulesRes.ok) {
      const rulesJson = await rulesRes.json();
      rulesData = rulesJson.rules || [];
    }

    if (statusRes && statusRes.ok) {
      remoteStatus = await statusRes.json().catch(() => null);
    }

    // Önce cihazda kayıtlı (IndexedDB) tam Excel verisi var mı kontrol et
    const localDrugs = await idbGet("drugs");
    if (Array.isArray(localDrugs) && localDrugs.length > 0) {
      drugsData = prepareDrugs(localDrugs);
    } else if (dbRes.ok) {
      const dbJson = await dbRes.json();
      drugsData = prepareDrugs(dbJson.drugs || []);
    }

    updateSourceDashboard();

    // Tümü güncelse üst kaynak panelini kompakt tut (tek tıkla açılır)
    const allGreen = document.getElementById("toggle-sources-btn").classList.contains("status-green");
    if (allGreen) {
      document.getElementById("sources-panel").classList.add("hidden");
      document.getElementById("toggle-sources-btn").setAttribute("aria-expanded", "false");
    }

    renderResults("");
  } catch (err) {
    console.error(err);
    document.getElementById("version-banner").textContent = "Veriler yüklenemedi. Sayfayı yenileyin.";
  }
}

init();
