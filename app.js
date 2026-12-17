let rulesData = [];
let drugsData = [];
let currentIngredient = null;
let selectedDose = "Tümü";
let sortByUnit = false;
let showInactive = false;

const normalizeTR = (str) =>
  String(str || "")
    .toLocaleLowerCase("tr-TR")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/ı/g, "i");

const escapeHTML = (str) =>
  String(str || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");

function showToast(msg = "Kopyalandı!") {
  const t = document.getElementById("toast");
  t.textContent = msg;
  t.classList.remove("hidden");
  clearTimeout(window._toastTimer);
  window._toastTimer = setTimeout(() => t.classList.add("hidden"), 1800);
}

async function copyText(text) {
  try {
    if (navigator.clipboard && window.isSecureContext) {
      await navigator.clipboard.writeText(text);
    } else {
      throw new Error("Fallback");
    }
    showToast("Panoya kopyalandı!");
  } catch {
    const ta = document.createElement("textarea");
    ta.value = text;
    ta.style.position = "fixed";
    ta.style.opacity = "0";
    document.body.appendChild(ta);
    ta.focus();
    ta.select();
    try {
      document.execCommand("copy");
      showToast("Panoya kopyalandı!");
    } catch {
      showToast("Kopyalama başarısız, manuel seçin.");
    }
    document.body.removeChild(ta);
  }
}

async function init() {
  if ("serviceWorker" in navigator) {
    navigator.serviceWorker.register("sw.js").catch(() => {});
  }
  const banner = document.getElementById("version-banner");
  try {
    const [rulesRes, dbRes] = await Promise.all([
      fetch("data/sut_rules.json"),
      fetch("data/drugs_db.json"),
    ]);
    if (!rulesRes.ok || !dbRes.ok) throw new Error("Veri dosyaları okunamadı.");

    const rulesJson = await rulesRes.json();
    const dbJson = await dbRes.json();

    rulesData = rulesJson.rules || [];
    drugsData = dbJson.drugs || [];

    const meta = dbJson.meta || {};
    banner.textContent = `Son sürüm, ${meta.last_updated || "-"} tarihinde yayımlanan SGK SUT / EK-4/A ve TİTCK Fiyat Listesi baz alınarak güncellenmiştir.`;
    renderResults("");
  } catch (err) {
    banner.textContent = "Veriler yüklenemedi. İnternet bağlantınızı kontrol edip sayfayı yenileyin.";
    console.error(err);
  }
}

function renderResults(query) {
  const q = normalizeTR(query.trim());
  const container = document.getElementById("search-results");
  container.innerHTML = "";

  const matchedIngredients = new Set();

  rulesData.forEach((r) => {
    if (!q || normalizeTR(r.active_ingredient).includes(q)) {
      matchedIngredients.add(r.active_ingredient);
    }
  });

  if (q) {
    drugsData.forEach((d) => {
      if (normalizeTR(d.name).includes(q) || normalizeTR(d.active_ingredient).includes(q)) {
        d.active_ingredient.split("+").forEach((part) => {
          const clean = part.trim();
          if (clean) matchedIngredients.add(clean);
        });
      }
    });
  }

  Array.from(matchedIngredients).slice(0, 15).forEach((ing) => {
    const rule = rulesData.find((r) => normalizeTR(r.active_ingredient) === normalizeTR(ing));
    const el = document.createElement("div");
    el.className = "result-item";
    el.innerHTML = `
      <div>
        <strong>${escapeHTML(ing)}</strong>
        <small>${escapeHTML(rule ? rule.sut_reference : "SUT kuralı tanımlanmamış (sadece fiyat listesi)")}</small>
      </div>
      <span>›</span>
    `;
    el.addEventListener("click", () => {
      currentIngredient = ing;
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
  const relatedDrugs = drugsData.filter((d) => normalizeTR(d.active_ingredient).includes(normIng));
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
      <h2>${escapeHTML(currentIngredient)} — Rapor Şartları</h2>
      ${rule?.dose_or_branch_warning ? `<div class="warning-box">⚠️ ${escapeHTML(rule.dose_or_branch_warning)}</div>` : ""}
      ${rule ? `<p style="font-size:0.82rem;color:#64748b;margin-bottom:8px;"><strong>Kaynak:</strong> ${escapeHTML(rule.sut_reference)}</p>
        <ul class="conditions-list">${rule.conditions.map((c) => `<li>${escapeHTML(c)}</li>`).join("")}</ul>` : "<p>Bu etken madde için henüz SUT kural şablonu eklenmemiş.</p>"}
    </div>

    ${rule ? `
    <div class="card">
      <h2>Geçerli ICD-10 Tanı Kodları</h2>
      ${rule.icd10_codes.map((ic) => `
        <div class="icd-row">
          <span><strong>${escapeHTML(ic.code)}</strong> — ${escapeHTML(ic.desc)}</span>
          <button class="btn btn-sm js-copy-icd" data-code="${escapeHTML(ic.code)}">Kopyala</button>
        </div>
      `).join("")}
    </div>

    <div class="card">
      <h2>Hazır MEDULA Açıklama Şablonu</h2>
      <textarea id="medula-text" class="medula-box">${escapeHTML(rule.medula_template)}</textarea>
      <button id="copy-medula-btn" class="btn btn-full">📋 Açıklamayı Kopyala</button>
    </div>` : ""}

    <div class="card">
      <h2>Piyasa Preparatları (Ucuzdan Pahalıya)</h2>
      <div class="filter-bar">
        ${doses.map((d) => `<button class="pill js-dose-btn ${d === selectedDose ? "active" : ""}" data-dose="${escapeHTML(d)}">${escapeHTML(d)}</button>`).join("")}
      </div>
      <div class="filter-bar">
        <button id="sort-pack-btn" class="pill ${!sortByUnit ? "active" : ""}">Kutu Fiyatı</button>
        <button id="sort-unit-btn" class="pill ${sortByUnit ? "active" : ""}">Birim (1 Tb) Fiyatı</button>
        <button id="toggle-inactive-btn" class="pill ${showInactive ? "active" : ""}">Ödenmeyenleri Göster</button>
      </div>
      <div>
        ${filtered.length ? filtered.map((d) => {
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
        }).join("") : "<p style='font-size:0.9rem;color:#64748b'>Bu filtrede preparat bulunamadı.</p>"}
      </div>
    </div>
  `;

  box.querySelectorAll(".js-copy-icd").forEach((btn) =>
    btn.addEventListener("click", () => copyText(btn.dataset.code))
  );
  const copyMedula = document.getElementById("copy-medula-btn");
  if (copyMedula) {
    copyMedula.addEventListener("click", () => copyText(document.getElementById("medula-text").value));
  }
  box.querySelectorAll(".js-dose-btn").forEach((btn) =>
    btn.addEventListener("click", () => { selectedDose = btn.dataset.dose; renderDetail(); })
  );
  document.getElementById("sort-pack-btn").addEventListener("click", () => { sortByUnit = false; renderDetail(); });
  document.getElementById("sort-unit-btn").addEventListener("click", () => { sortByUnit = true; renderDetail(); });
  document.getElementById("toggle-inactive-btn").addEventListener("click", () => { showInactive = !showInactive; renderDetail(); });
}

document.getElementById("search-input").addEventListener("input", (e) => renderResults(e.target.value));
init();
