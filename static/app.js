/* 昆虫標本ラベル作成ツール（ローカル保存・試用版）
 * - 完全ローカル保存（ブラウザ localStorage ＋ PC Chrome/Edge はローカルExcel直結上書き対応）
 * - GPS / 座標逆引き・標高・ヘボン式マクロン・難読地名マイ辞書
 * - はがき横向き 9列×12行（108マス）まとめ印刷 Word (.docx) 出力
 */

const ROMAN_MONTHS = ["", "I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX", "X", "XI", "XII"];

const DEFAULT_COLLECTOR = { label: "Tarō Tanaka", abbr: "T. Tanaka", orig: "Taro Tanaka" };
const STORAGE_KEYS = {
  rows: "ilm_ledger_rows_v1",
  collectorCurrent: "ilm_collector_current_v1",
  collectorPresets: "ilm_collector_presets_v1",
  customReadings: "ilm_custom_readings_v1",
};

const SHEET_COLORS = [
  "#1f7a53", "#2563eb", "#d97706", "#dc2626", "#7c3aed",
  "#0891b2", "#db2777", "#65a30d", "#ea580c", "#4f46e5",
  "#0d9488", "#9333ea", "#b91c1c", "#0284c7", "#4d7c0f",
];
const MAX_SHEET_LABELS = 108;

const state = {
  prefectures: [],
  rows: [],             // Browser-local label ledger rows (oldest -> newest)
  selectedMethod: "",
  jaOnelineDirty: false,
  localityOrigDirty: false,
  coordSource: "manual",
  autoMemoParts: [],
  customReadings: {},   // { "祖谷": "Iya", ... }
  collectorPresets: [], // [{ label, abbr, orig }]
  lastSavedId: null,
  fsFileHandle: null,   // PC Chrome/Edge FileSystemFileHandle for direct Excel overwrite
  fsFileName: "",
  sheetSelected: [],    // [{ label_id, rowObj, copies }]
  sheetSortBy: "date_desc",
};

const $ = (id) => document.getElementById(id);

function escapeHtml(s) {
  return String(s ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function showToast(msg, ms = 2600) {
  const el = $("toast");
  if (!el) return;
  el.textContent = msg;
  el.hidden = false;
  clearTimeout(showToast._t);
  showToast._t = setTimeout(() => { el.hidden = true; }, ms);
}

function setFeedback(id, msg, type = "info") {
  const el = $(id);
  if (!el) return;
  if (!msg) {
    el.hidden = true;
    el.textContent = "";
    return;
  }
  el.textContent = msg;
  el.className = `feedback ${type}`;
  el.hidden = false;
}

// ---------- Local Storage Helpers ----------

function loadLocalData() {
  try {
    const rawRows = localStorage.getItem(STORAGE_KEYS.rows);
    state.rows = rawRows ? JSON.parse(rawRows) : [];
    if (!Array.isArray(state.rows)) state.rows = [];
  } catch (_) {
    state.rows = [];
  }

  try {
    const rawRd = localStorage.getItem(STORAGE_KEYS.customReadings);
    state.customReadings = rawRd ? JSON.parse(rawRd) : {};
    if (!state.customReadings || typeof state.customReadings !== "object") state.customReadings = {};
  } catch (_) {
    state.customReadings = {};
  }

  try {
    const rawPr = localStorage.getItem(STORAGE_KEYS.collectorPresets);
    state.collectorPresets = rawPr ? JSON.parse(rawPr) : [];
    if (!Array.isArray(state.collectorPresets)) state.collectorPresets = [];
  } catch (_) {
    state.collectorPresets = [];
  }
}

function persistRows() {
  try {
    localStorage.setItem(STORAGE_KEYS.rows, JSON.stringify(state.rows));
  } catch (e) {
    showToast("ブラウザの保存容量が不足しています。Excelへダウンロード保存してください。", 4000);
  }
}

function persistCustomReadings() {
  try {
    localStorage.setItem(STORAGE_KEYS.customReadings, JSON.stringify(state.customReadings));
  } catch (_) {}
}

function persistCollectorState() {
  try {
    localStorage.setItem(
      STORAGE_KEYS.collectorCurrent,
      JSON.stringify({
        label: $("collector-label").value.trim(),
        abbr: $("collector-abbr").value.trim(),
        orig: $("collector-orig").value.trim(),
      })
    );
    localStorage.setItem(STORAGE_KEYS.collectorPresets, JSON.stringify(state.collectorPresets));
  } catch (_) {}
}

// ---------- Date & Collector Helpers ----------

function formatDateToRoman(startStr, endStr, useRange) {
  if (!startStr) return "";
  const [y1, m1, d1] = startStr.split("-").map((n) => parseInt(n, 10));
  if (!y1 || !m1 || !d1) return "";
  if (!useRange || !endStr || endStr === startStr) {
    return `${d1}.${ROMAN_MONTHS[m1]}.${y1}`;
  }
  const [y2, m2, d2] = endStr.split("-").map((n) => parseInt(n, 10));
  if (!y2 || !m2 || !d2) return `${d1}.${ROMAN_MONTHS[m1]}.${y1}`;
  if (y1 === y2 && m1 === m2) return `${d1}–${d2}.${ROMAN_MONTHS[m1]}.${y1}`;
  if (y1 === y2) return `${d1}.${ROMAN_MONTHS[m1]}–${d2}.${ROMAN_MONTHS[m2]}.${y1}`;
  return `${d1}.${ROMAN_MONTHS[m1]}.${y1}–${d2}.${ROMAN_MONTHS[m2]}.${y2}`;
}

function stripMacrons(str) {
  return (str || "")
    .replace(/ō/g, "o").replace(/Ō/g, "O")
    .replace(/ū/g, "u").replace(/Ū/g, "U")
    .replace(/ā/g, "a").replace(/Ā/g, "A")
    .replace(/ī/g, "i").replace(/Ī/g, "I")
    .replace(/ē/g, "e").replace(/Ē/g, "E");
}

function autoAbbreviateCollector(fullName) {
  const clean = stripMacrons(fullName).trim();
  if (!clean) return "";
  const parts = clean.split(/\s+/);
  if (parts.length === 1) return parts[0];
  const last = parts[parts.length - 1];
  const initials = parts.slice(0, -1).map((p) => (p[0] ? `${p[0].toUpperCase()}.` : "")).join(" ");
  return `${initials} ${last}`.trim();
}

function getCollectingMethodText() {
  return state.selectedMethod === "__custom__" ? $("method-custom").value.trim() : state.selectedMethod;
}

function renderCollectorChips() {
  const wrap = $("collector-chips");
  if (!wrap) return;
  const curLabel = $("collector-label").value.trim();
  const list = [
    { ...DEFAULT_COLLECTOR, isDefault: true },
    ...state.collectorPresets.filter((p) => p.label && p.label !== DEFAULT_COLLECTOR.label),
  ];
  wrap.innerHTML = list
    .map((c, i) => {
      const active = curLabel === c.label ? " active" : "";
      const tag = c.isDefault ? `${escapeHtml(c.label)}（サンプル）` : escapeHtml(c.label);
      const del = c.isDefault ? "" : `<span class="chip-del" data-del-col="${i - 1}" title="候補から削除">×</span>`;
      return `<button type="button" class="chip${active}" data-col-idx="${i}">${tag}${del}</button>`;
    })
    .join("");

  wrap.querySelectorAll("[data-del-col]").forEach((sp) => {
    sp.addEventListener("click", (e) => {
      e.stopPropagation();
      const idx = Number(sp.getAttribute("data-del-col"));
      state.collectorPresets.splice(idx, 1);
      persistCollectorState();
      renderCollectorChips();
    });
  });

  wrap.querySelectorAll("[data-col-idx]").forEach((btn) => {
    btn.addEventListener("click", () => {
      const c = list[Number(btn.getAttribute("data-col-idx"))];
      if (!c) return;
      $("collector-label").value = c.label;
      $("collector-abbr").value = c.abbr || autoAbbreviateCollector(c.label);
      $("collector-orig").value = c.orig || stripMacrons(c.label);
      persistCollectorState();
      renderCollectorChips();
      renderPreview();
    });
  });
}

// ---------- Label Data & Live Preview ----------

function getLabelOptions() {
  return {
    alt_prefix: $("opt-alt-prefix").value,
    coord_digits: parseInt($("opt-coord-digits").value, 10) || 4,
    method_line: $("opt-method-line").value,
    include_ja: $("opt-include-ja").checked,
  };
}

function buildLabelData() {
  const countryBold = $("country-label").value.trim();
  const prefEnLabel = $("pref-en-label").value.trim();
  const muniEn = $("muni-en").value.trim();
  const detailEn = $("detail-en").value.trim();

  const locParts = [prefEnLabel, muniEn, detailEn].filter(Boolean);
  let line1Rest = "";
  if (countryBold && locParts.length) line1Rest = `: ${locParts.join(", ")},`;
  else if (locParts.length) line1Rest = `${locParts.join(", ")},`;
  else if (countryBold) line1Rest = ":";

  const digits = parseInt($("opt-coord-digits").value, 10) || 4;
  const latNum = parseFloat($("lat").value);
  const lonNum = parseFloat($("lon").value);
  const elevStr = $("elevation").value.trim();
  const altPrefix = $("opt-alt-prefix").value;

  const line2Parts = [];
  if (!Number.isNaN(latNum) && !Number.isNaN(lonNum)) {
    line2Parts.push(`${latNum.toFixed(digits)}, ${lonNum.toFixed(digits)}`);
  }
  if (elevStr !== "") line2Parts.push(`${altPrefix}${elevStr}m`);
  const line2 = line2Parts.length ? `${line2Parts.join(", ")},` : "";

  const dateRoman = $("date-roman").value.trim();
  const collector = $("collector-label").value.trim();
  const method = getCollectingMethodText();
  const methodLine = $("opt-method-line").value;

  const dc = [dateRoman, collector].filter(Boolean).join(", ");
  let line3a = dc;
  let line3b = "";
  if (method) {
    if (methodLine === "newline") line3b = method;
    else line3a = dc ? `${dc}, ${method}` : method;
  }

  const line4 = $("opt-include-ja").checked ? $("ja-oneline").value.trim() : "";

  return {
    country_bold: countryBold,
    line1_rest: line1Rest,
    line2,
    line3: line3b ? `${line3a}\n${line3b}` : line3a,
    line3_a: line3a,
    line3_b: line3b,
    line4,
  };
}

function buildLabelFromRow(r) {
  const countryBold = (r.country_label || "JAPAN").trim();
  const locParts = [r.pref_en_label, r.muni_en, r.detail_en].filter(Boolean);
  const line1Rest = countryBold
    ? (locParts.length ? `: ${locParts.join(", ")},` : ":")
    : (locParts.length ? `${locParts.join(", ")},` : "");

  const line2Parts = [];
  if (r.lat !== "" && r.lat !== null && r.lat !== undefined && r.lon !== "" && r.lon !== null && r.lon !== undefined) {
    const la = parseFloat(r.lat);
    const lo = parseFloat(r.lon);
    if (!Number.isNaN(la) && !Number.isNaN(lo)) line2Parts.push(`${la.toFixed(4)}, ${lo.toFixed(4)}`);
  }
  if (r.elevation !== "" && r.elevation !== null && r.elevation !== undefined) {
    line2Parts.push(`alt. ${r.elevation}m`);
  }
  const line2 = line2Parts.length ? `${line2Parts.join(", ")},` : "";

  const dc = [r.date_roman, r.collector_label || r.collector_abbr].filter(Boolean).join(", ");
  const line3 = r.method_text ? (dc ? `${dc}, ${r.method_text}` : r.method_text) : dc;
  const line4 = r.ja_oneline || "";

  return { country_bold: countryBold, line1_rest: line1Rest, line2, line3, line4 };
}

function renderPreview() {
  const d = buildLabelData();
  const el = $("label-preview");
  const lines = [];
  if (d.country_bold || d.line1_rest) {
    lines.push(`<div class="lp-line"><strong>${escapeHtml(d.country_bold)}</strong>${escapeHtml(d.line1_rest)}</div>`);
  }
  if (d.line2) lines.push(`<div class="lp-line">${escapeHtml(d.line2)}</div>`);
  if (d.line3_a) lines.push(`<div class="lp-line">${escapeHtml(d.line3_a)}</div>`);
  if (d.line3_b) lines.push(`<div class="lp-line">${escapeHtml(d.line3_b)}</div>`);
  if (d.line4) lines.push(`<div class="lp-line lp-ja">${escapeHtml(d.line4)}</div>`);
  el.innerHTML = lines.join("") || '<div style="color:#999;">GPSまたは座標を入力してください</div>';

  const mapLinks = $("map-links");
  if (mapLinks) {
    const latNum = parseFloat($("lat").value);
    const lonNum = parseFloat($("lon").value);
    if (!Number.isNaN(latNum) && !Number.isNaN(lonNum)) {
      if ($("link-gmaps")) $("link-gmaps").href = `https://www.google.com/maps?q=${latNum},${lonNum}`;
      if ($("link-gsi")) $("link-gsi").href = `https://maps.gsi.go.jp/#15/${latNum}/${lonNum}/`;
      mapLinks.hidden = false;
    } else {
      mapLinks.hidden = true;
    }
  }
}

function syncDerivedLocalityFields(force = false) {
  const prefJaFull = $("pref-select").value || ($("pref-ja-short").value ? `${$("pref-ja-short").value}県` : "");
  const muniJa = $("muni-ja").value.trim();
  const detailJa = $("detail-ja").value.trim();
  const prefEnLabel = $("pref-en-label").value.trim();
  const muniEn = $("muni-en").value.trim();
  const detailEn = $("detail-en").value.trim();

  if (force || !state.jaOnelineDirty) {
    $("ja-oneline").value = [prefJaFull, muniJa, detailJa].filter(Boolean).join("").replace(/\s+/g, "");
  }
  if (force || !state.localityOrigDirty) {
    $("locality-original").value = [prefEnLabel, muniEn, detailEn].filter(Boolean).join(", ");
  }
}

// ---------- GPS, Reverse Geocode & Custom Reading Dictionary ----------

function showGpsAccuracyBar(accM) {
  const bar = $("gps-accuracy-bar");
  if (!bar) return;
  if (accM === null || accM === undefined || Number.isNaN(accM)) {
    bar.hidden = true;
    return;
  }
  const r = Math.max(1, Math.round(accM));
  bar.hidden = false;
  if (r <= 20) {
    bar.className = "gps-acc-bar ok";
    bar.textContent = `🛰 GPS精度: ±${r}m（良好）`;
  } else if (r <= 50) {
    bar.className = "gps-acc-bar warn";
    bar.textContent = `🛰 GPS精度: ±${r}m（やや広め・樹冠や谷間の影響）`;
  } else {
    bar.className = "gps-acc-bar bad";
    bar.textContent = `🛰 GPS精度: ±${r}m（粗い精度 — 空が開けた場所でもう一度取得すると向上します）`;
  }
}

function acquireGpsLocation() {
  if (!navigator.geolocation) {
    setFeedback("lookup-feedback", "このブラウザはGPSに対応していません。", "error");
    return;
  }
  const btn = $("btn-gps");
  btn.disabled = true;
  btn.textContent = "🛰 高精度GPSを計測中（最大3秒）...";

  let bestPos = null;
  let finished = false;
  let watchId = null;

  const finalize = async (err) => {
    if (finished) return;
    finished = true;
    if (watchId !== null) navigator.geolocation.clearWatch(watchId);
    clearTimeout(timer);
    btn.disabled = false;
    btn.textContent = "📍 現在地（GPS）をワンタップ取得";

    if (!bestPos) {
      const msg =
        err && err.code === 1
          ? "位置情報の許可が必要です（ブラウザ設定から許可してください）"
          : "GPSの取得に失敗しました。屋外や窓際でもう一度お試しください。";
      setFeedback("lookup-feedback", msg, "error");
      return;
    }

    const lat = Number(bestPos.coords.latitude.toFixed(6));
    const lon = Number(bestPos.coords.longitude.toFixed(6));
    const acc = bestPos.coords.accuracy;
    const alt = bestPos.coords.altitude;

    $("lat").value = lat;
    $("lon").value = lon;
    $("coord-raw").value = `${lat}, ${lon}`;
    state.coordSource = "gps";
    if (alt !== null && !Number.isNaN(alt)) $("elevation").value = Math.round(alt);
    if (acc && $("coord-error")) $("coord-error").value = `${Math.max(1, Math.round(acc))}m`;
    showGpsAccuracyBar(acc);
    renderPreview();

    if (navigator.onLine) {
      await lookupCoordinates(true);
    } else {
      setFeedback("lookup-feedback", `📡 圏外GPSを取得しました（${lat}, ${lon} / 精度±${Math.round(acc || 0)}m）。このまま保存すれば電波復帰後に住所・標高を自動補完できます。`, "warn");
    }
  };

  const timer = setTimeout(() => finalize(null), 3200);
  watchId = navigator.geolocation.watchPosition(
    (pos) => {
      if (!bestPos || (pos.coords.accuracy || 9999) < (bestPos.coords.accuracy || 9999)) {
        bestPos = pos;
        showGpsAccuracyBar(pos.coords.accuracy);
      }
      if (pos.coords.accuracy && pos.coords.accuracy <= 12) finalize(null);
    },
    (err) => { if (!bestPos) finalize(err); },
    { enableHighAccuracy: true, timeout: 12000, maximumAge: 0 }
  );
}

async function lookupCoordinates(fromGps = false) {
  const raw = $("coord-raw").value.trim();
  const lat = $("lat").value.trim();
  const lon = $("lon").value.trim();
  if (!raw && (!lat || !lon)) {
    setFeedback("lookup-feedback", "座標またはGoogleマップURLを入力してください", "warn");
    return;
  }
  if (!navigator.onLine) {
    setFeedback("lookup-feedback", "現在オフラインです。座標のまま保存すれば電波復帰後に自動補完できます。", "warn");
    return;
  }

  const btn = $("btn-lookup");
  btn.disabled = true;
  btn.textContent = "取得中...";
  try {
    const isTokyo = $("coord-tokyo-datum") ? $("coord-tokyo-datum").checked : false;
    const res = await fetch("/api/lookup", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        raw_text: raw || undefined,
        lat: raw ? undefined : lat,
        lon: raw ? undefined : lon,
        tokyo_datum: isTokyo,
        custom_readings: state.customReadings,
      }),
    });
    const data = await res.json();
    if (!res.ok) throw new Error(data.error || "住所・標高の取得に失敗しました");

    if (!fromGps) {
      state.coordSource = "manual";
      showGpsAccuracyBar(null);
    }
    state.autoMemoParts = Array.isArray(data.auto_memo_parts) ? [...data.auto_memo_parts] : [];
    applyLookupResultToForm(data);

    const elevSrc = data.elevation_source ? ` (${data.elevation_source})` : "";
    const baseMsg = `取得完了: ${data.ja_oneline || data.locality_original} ／ 標高 ${data.elevation ?? "不明"}m${elevSrc}`;
    const warns = Array.isArray(data.warnings) ? data.warnings.filter(Boolean) : [];
    if (warns.length) {
      setFeedback("lookup-feedback", `${baseMsg}\n⚠ ${warns.join("\n⚠ ")}`, "warn");
    } else {
      setFeedback("lookup-feedback", baseMsg, "info");
    }
    renderReadingSaveBar(data.uncertain_readings || []);
  } catch (err) {
    setFeedback("lookup-feedback", err.message, "error");
  } finally {
    btn.disabled = false;
    btn.textContent = "住所・標高を取得";
  }
}

function applyLookupResultToForm(data) {
  $("lat").value = data.lat ?? "";
  $("lon").value = data.lon ?? "";
  if (data.elevation !== null && data.elevation !== undefined) $("elevation").value = data.elevation;
  $("country-label").value = data.country_label || "";
  $("country-en").value = data.country_en || "";
  $("country-ja").value = data.country_ja || "";

  $("pref-select").value = data.pref_ja_full || "";
  $("pref-en-label").value = data.pref_en_label || "";
  $("pref-en-excel").value = data.pref_en_excel || "";
  $("pref-ja-short").value = data.pref_ja_short || "";

  $("muni-ja").value = data.muni_ja || "";
  $("muni-en").value = data.muni_en || "";
  $("detail-ja").value = data.detail_ja || "";
  $("detail-en").value = data.detail_en || "";

  const memo = $("field-memo-ja").value.trim();
  if (memo && !($("detail-ja").value || "").includes(memo)) {
    $("detail-ja").value = `${$("detail-ja").value}${memo}`;
  }

  state.jaOnelineDirty = false;
  state.localityOrigDirty = false;
  syncDerivedLocalityFields(true);
  if (data.ja_oneline && !memo) $("ja-oneline").value = data.ja_oneline;
  renderPreview();
}

function renderReadingSaveBar(uncertainList) {
  const bar = $("reading-save-bar");
  if (!bar) return;
  if (!uncertainList || !uncertainList.length) {
    bar.hidden = true;
    bar.innerHTML = "";
    return;
  }
  bar.hidden = false;
  bar.innerHTML = uncertainList
    .map(
      (u, idx) =>
        `<button type="button" class="btn-save-rd" data-rd-idx="${idx}">💾 「${escapeHtml(u.ja)}」の今の英語表記をマイ辞書に記憶</button>`
    )
    .join("");
  bar.querySelectorAll("[data-rd-idx]").forEach((btn) => {
    btn.addEventListener("click", () => {
      const u = uncertainList[Number(btn.getAttribute("data-rd-idx"))];
      if (!u) return;
      const curEn = u.kind === "市区町村" ? $("muni-en").value.trim() : $("detail-en").value.trim();
      const targetEn = curEn || u.en;
      if (!targetEn) return showToast("英語表記を入力してから押してください");
      state.customReadings[u.ja] = targetEn;
      persistCustomReadings();
      renderCustomReadings();
      btn.remove();
      if (!bar.children.length) bar.hidden = true;
      showToast(`マイ辞書に記憶しました: ${u.ja} → ${targetEn}`);
    });
  });
}

function renderCustomReadings() {
  const listEl = $("rd-list");
  if (!listEl) return;
  const entries = Object.entries(state.customReadings || {});
  if (!entries.length) {
    listEl.innerHTML = '<div style="padding:10px;text-align:center;color:#777;font-size:12px;">まだ登録がありません（難読地名を直して「記憶」を押すとここに蓄積されます）</div>';
    return;
  }
  listEl.innerHTML = entries
    .map(
      ([ja, en]) => `
      <div class="reading-row">
        <div class="rd-pair">
          <span class="rd-ja">${escapeHtml(ja)}</span>
          <span>→</span>
          <span class="rd-en">${escapeHtml(en)}</span>
        </div>
        <button type="button" class="btn-mini" data-del-rd="${escapeHtml(ja)}">削除</button>
      </div>`
    )
    .join("");
  listEl.querySelectorAll("[data-del-rd]").forEach((btn) => {
    btn.addEventListener("click", () => {
      const ja = btn.getAttribute("data-del-rd");
      if (ja && state.customReadings[ja]) {
        delete state.customReadings[ja];
        persistCustomReadings();
        renderCustomReadings();
        showToast(`マイ辞書から削除しました: ${ja}`);
      }
    });
  });
}

async function convertJaFieldToRomaji(srcId, dstId) {
  const text = $(srcId).value.trim();
  if (!text) return;
  try {
    const res = await fetch("/api/romaji", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        text,
        pref_hint: $("pref-select").value || "",
        custom_readings: state.customReadings,
      }),
    });
    const data = await res.json();
    if (res.ok && data.romaji) {
      $(dstId).value = data.romaji;
      syncDerivedLocalityFields(false);
      renderPreview();
      showToast("ローマ字に変換しました");
    }
  } catch (_) {
    showToast("ローマ字変換に失敗しました");
  }
}

// ---------- Clipboard Copy ----------

function getPlainLabelText() {
  const d = buildLabelData();
  return [`${d.country_bold}${d.line1_rest}`, d.line2, d.line3_a, d.line3_b, d.line4].filter(Boolean).join("\n");
}

function getWordHtmlLabel() {
  const d = buildLabelData();
  const pStyle = "margin:0;padding:0;line-height:1.0;font-family:'PT Sans Narrow','ヒラギノ角ゴシック W3',sans-serif;font-size:3.5pt;";
  const parts = [];
  if (d.country_bold || d.line1_rest) parts.push(`<p style="${pStyle}"><b>${escapeHtml(d.country_bold)}</b>${escapeHtml(d.line1_rest)}</p>`);
  if (d.line2) parts.push(`<p style="${pStyle}">${escapeHtml(d.line2)}</p>`);
  if (d.line3_a) parts.push(`<p style="${pStyle}">${escapeHtml(d.line3_a)}</p>`);
  if (d.line3_b) parts.push(`<p style="${pStyle}">${escapeHtml(d.line3_b)}</p>`);
  if (d.line4) parts.push(`<p style="${pStyle}">${escapeHtml(d.line4)}</p>`);
  return `<html><body><!--StartFragment-->${parts.join("")}<!--EndFragment--></body></html>`;
}

async function copyRichLabel() {
  const plain = getPlainLabelText();
  const html = getWordHtmlLabel();
  if (!plain) return showToast("コピーするラベル内容がありません");
  try {
    if (window.ClipboardItem && navigator.clipboard && navigator.clipboard.write) {
      await navigator.clipboard.write([
        new ClipboardItem({
          "text/html": new Blob([html], { type: "text/html" }),
          "text/plain": new Blob([plain], { type: "text/plain" }),
        }),
      ]);
      showToast("Word用にコピーしました（太字つき）");
      return;
    }
  } catch (_) {}
  await copyPlainLabel();
}

async function copyPlainLabel() {
  const plain = getPlainLabelText();
  if (!plain) return showToast("コピーするラベル内容がありません");
  try {
    await navigator.clipboard.writeText(plain);
    showToast("テキストをコピーしました");
  } catch (_) {
    const ta = document.createElement("textarea");
    ta.value = plain;
    document.body.appendChild(ta);
    ta.select();
    document.execCommand("copy");
    ta.remove();
    showToast("テキストをコピーしました");
  }
}

// ---------- Local Ledger Save, Direct PC Excel Sync & Import/Export ----------

function nextLabelIdForDate(dateIso) {
  const compact = (dateIso || new Date().toISOString().slice(0, 10)).replace(/-/g, "");
  const prefix = `LBL-${compact}-`;
  let maxSeq = 0;
  state.rows.forEach((r) => {
    const id = String(r.label_id || "");
    if (id.startsWith(prefix)) {
      const n = parseInt(id.slice(prefix.length), 10);
      if (!Number.isNaN(n)) maxSeq = Math.max(maxSeq, n);
    }
  });
  return `${prefix}${String(maxSeq + 1).padStart(3, "0")}`;
}

async function buildExcelBlobFromState() {
  const res = await fetch("/api/excel/build", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ rows: state.rows, filename: state.fsFileName || "採集ラベル台帳.xlsx" }),
  });
  if (!res.ok) {
    const err = await res.json().catch(() => ({}));
    throw new Error(err.error || "Excelファイルの生成に失敗しました");
  }
  return await res.blob();
}

async function syncLinkedLocalExcel() {
  if (!state.fsFileHandle) return false;
  if (!navigator.onLine) return false;
  try {
    const blob = await buildExcelBlobFromState();
    const writable = await state.fsFileHandle.createWritable();
    await writable.write(blob);
    await writable.close();
    return true;
  } catch (err) {
    setFeedback("ledger-feedback", `ローカルExcel自動上書きエラー: ${err.message}`, "warn");
    return false;
  }
}

function updateFsLinkUI() {
  const box = $("fs-link-box");
  const pill = $("save-target-pill");
  const supportsFs = typeof window.showOpenFilePicker === "function" && typeof window.showSaveFilePicker === "function";
  if (box) box.hidden = !supportsFs;
  if (!supportsFs) {
    if (pill) pill.textContent = "ブラウザ内保存（Excel出力可）";
    return;
  }
  if (state.fsFileHandle) {
    box.classList.add("linked");
    $("fs-link-status").textContent = `✅ ローカルExcel直結中: ${state.fsFileName}（保存のたびに自動上書き）`;
    $("btn-fs-unlink").hidden = false;
    if (pill) pill.textContent = `💻 直結: ${state.fsFileName}`;
  } else {
    box.classList.remove("linked");
    $("fs-link-status").textContent = "💻 PCローカルExcel直結（Chrome / Edge対応）";
    $("btn-fs-unlink").hidden = true;
    if (pill) pill.textContent = "ブラウザ内保存（Excel直結可）";
  }
}

async function linkExistingLocalExcel() {
  try {
    const [handle] = await window.showOpenFilePicker({
      types: [{ description: "Excel Workbook", accept: { "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": [".xlsx"] } }],
      multiple: false,
    });
    const file = await handle.getFile();
    const imported = await importExcelFileObject(file);
    state.fsFileHandle = handle;
    state.fsFileName = file.name;
    updateFsLinkUI();
    setFeedback("ledger-feedback", `✅ 「${file.name}」（${imported}件）を直結しました。今後の保存・削除はこのExcelへ自動上書きされます！`, "info");
    showToast(`ローカルExcel「${file.name}」と直結しました`);
  } catch (err) {
    if (err && err.name !== "AbortError") setFeedback("ledger-feedback", err.message, "error");
  }
}

async function linkNewLocalExcel() {
  try {
    const handle = await window.showSaveFilePicker({
      suggestedName: "採集ラベル台帳.xlsx",
      types: [{ description: "Excel Workbook", accept: { "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": [".xlsx"] } }],
    });
    state.fsFileHandle = handle;
    state.fsFileName = handle.name || "採集ラベル台帳.xlsx";
    const ok = await syncLinkedLocalExcel();
    updateFsLinkUI();
    if (ok) {
      setFeedback("ledger-feedback", `✅ 新規ファイル「${state.fsFileName}」を作成・直結しました！今後の保存はすべて自動上書きされます。`, "info");
      showToast(`ローカルExcel「${state.fsFileName}」を作成・直結しました`);
    }
  } catch (err) {
    if (err && err.name !== "AbortError") setFeedback("ledger-feedback", err.message, "error");
  }
}

async function importExcelFileObject(file) {
  const b64 = await new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(String(reader.result).split(",")[1]);
    reader.onerror = reject;
    reader.readAsDataURL(file);
  });
  const res = await fetch("/api/excel/import", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ data_base64: b64 }),
  });
  const data = await res.json();
  if (!res.ok) throw new Error(data.error || "Excelの読み込みに失敗しました");
  state.rows = (data.rows || []).map((r) => ({
    ...r,
    label: r.label || buildLabelFromRow(r),
  }));
  persistRows();
  renderLedgerUI();
  renderSheetComposer();
  return state.rows.length;
}

async function downloadExcelLedger() {
  if (!state.rows.length) return showToast("保存済みのラベルがありません");
  try {
    const blob = await buildExcelBlobFromState();
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = state.fsFileName || "採集ラベル台帳.xlsx";
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
    showToast(`採集ラベル台帳 (${state.rows.length}件) をダウンロードしました`);
  } catch (err) {
    setFeedback("ledger-feedback", err.message, "error");
  }
}

async function handleSaveLabel() {
  const lat = $("lat").value.trim();
  const lon = $("lon").value.trim();
  const muniJa = $("muni-ja").value.trim();
  const detailJa = $("detail-ja").value.trim();
  const memoJa = $("field-memo-ja").value.trim();

  if (!lat && !muniJa && !detailJa && !memoJa) {
    setFeedback("autosave-feedback", "先に「📍 現在地GPSを取得」または座標・地名を入力してください", "warn");
    return;
  }

  const dateIso = $("date-start").value || new Date().toISOString().slice(0, 10);
  const labelId = nextLabelIdForDate(dateIso);
  const labelData = buildLabelData();
  const labelText = getPlainLabelText();
  const hasAddress = Boolean(muniJa || detailJa || $("pref-en-label").value.trim());

  const rec = {
    label_id: labelId,
    date_iso: dateIso,
    date_roman: $("date-roman").value.trim(),
    country_label: $("country-label").value.trim(),
    country_en: $("country-en").value.trim(),
    country_ja: $("country-ja").value.trim(),
    pref_ja_full: $("pref-select").value || "",
    pref_en_label: $("pref-en-label").value.trim(),
    pref_en_excel: $("pref-en-excel").value.trim(),
    pref_ja_short: $("pref-ja-short").value.trim(),
    muni_ja: muniJa,
    muni_en: $("muni-en").value.trim(),
    detail_ja: detailJa,
    detail_en: $("detail-en").value.trim(),
    ja_oneline: $("ja-oneline").value.trim(),
    locality_original: $("locality-original").value.trim(),
    lat,
    lon,
    coord_error: $("coord-error").value.trim(),
    elevation: $("elevation").value.trim(),
    collector_label: $("collector-label").value.trim(),
    collector_abbr: $("collector-abbr").value.trim(),
    collector_original: $("collector-orig").value.trim(),
    method_text: getCollectingMethodText(),
    label_text: labelText,
    memo_ja: memoJa,
    needs_lookup: Boolean(lat && lon && !hasAddress),
    label: {
      country_bold: labelData.country_bold,
      line1_rest: labelData.line1_rest,
      line2: labelData.line2,
      line3: labelData.line3,
      line4: labelData.line4,
    },
  };

  state.rows.push(rec);
  state.lastSavedId = labelId;
  persistRows();
  persistCollectorState();

  const syncedFile = await syncLinkedLocalExcel();
  renderLedgerUI();
  renderSheetComposer();

  const where = syncedFile ? `ローカルExcel「${state.fsFileName}」へ直接上書き済` : "この端末の台帳へ保存済";
  const offNote = rec.needs_lookup ? "（圏外のため住所未補完・電波復帰後に上部ボタンで自動補完できます）" : "";
  setFeedback("autosave-feedback", `✅ 保存完了（${labelId} ／ ${where}）${offNote}`, rec.needs_lookup ? "warn" : "info");
  $("btn-undo-save").hidden = false;
  $("btn-undo-save").textContent = `↩️ いま保存した1件（${labelId}）を取り消す`;
  showToast(`保存しました: ${labelId}`);
}

async function resolvePendingOfflineRows() {
  const pending = state.rows.filter((r) => r.needs_lookup && r.lat && r.lon);
  if (!pending.length) return;
  if (!navigator.onLine) return showToast("オンラインに接続してからお試しください");
  const btn = $("btn-resolve-pending");
  btn.disabled = true;
  btn.textContent = "補完中...";
  let resolved = 0;
  for (const r of pending) {
    try {
      const res = await fetch("/api/lookup", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ lat: r.lat, lon: r.lon, custom_readings: state.customReadings }),
      });
      if (!res.ok) continue;
      const d = await res.json();
      r.country_label = d.country_label || r.country_label;
      r.country_en = d.country_en || r.country_en;
      r.country_ja = d.country_ja || r.country_ja;
      r.pref_ja_full = d.pref_ja_full || "";
      r.pref_en_label = d.pref_en_label || "";
      r.pref_en_excel = d.pref_en_excel || "";
      r.pref_ja_short = d.pref_ja_short || "";
      r.muni_ja = d.muni_ja || "";
      r.muni_en = d.muni_en || "";
      r.detail_ja = r.memo_ja && !(d.detail_ja || "").includes(r.memo_ja) ? `${d.detail_ja || ""}${r.memo_ja}` : (d.detail_ja || "");
      r.detail_en = d.detail_en || "";
      r.ja_oneline = [r.pref_ja_full, r.muni_ja, r.detail_ja].filter(Boolean).join("").replace(/\s+/g, "");
      r.locality_original = [r.pref_en_label, r.muni_en, r.detail_en].filter(Boolean).join(", ");
      if (d.elevation !== null && d.elevation !== undefined) r.elevation = String(d.elevation);
      r.needs_lookup = false;
      r.label = buildLabelFromRow(r);
      r.label_text = [
        `${r.label.country_bold}${r.label.line1_rest}`,
        r.label.line2,
        r.label.line3,
        r.label.line4,
      ].filter(Boolean).join("\n");
      resolved++;
    } catch (_) {}
  }
  persistRows();
  await syncLinkedLocalExcel();
  renderLedgerUI();
  renderSheetComposer();
  btn.disabled = false;
  btn.textContent = "今すぐ住所・標高を自動補完";
  showToast(`${resolved} 件の圏外記録に住所・標高を補完しました！`);
}

function renderLedgerUI() {
  $("ledger-count").textContent = String(state.rows.length);

  // Offline pending banner
  const pendingCount = state.rows.filter((r) => r.needs_lookup && r.lat && r.lon).length;
  $("offline-pending-banner").hidden = pendingCount === 0;
  $("offline-pending-text").textContent = `📦 圏外で保存した未補完の記録が ${pendingCount} 件あります`;

  const tbody = $("recent-tbody");
  if (!state.rows.length) {
    tbody.innerHTML = '<tr><td colspan="5" style="text-align:center;color:#777;">まだ記録がありません（左の保存ボタンで蓄積されます）</td></tr>';
    return;
  }
  const latest = state.rows.slice(-8).reverse();
  tbody.innerHTML = latest
    .map((r) => {
      const loc = r.ja_oneline || r.locality_original || (r.lat ? `${r.lat}, ${r.lon} (未補完)` : "地名なし");
      return `
        <tr>
          <td>${escapeHtml(r.date_roman || r.date_iso)}</td>
          <td>${escapeHtml(loc)}</td>
          <td>${r.elevation ? `${escapeHtml(r.elevation)}m` : "-"}</td>
          <td>${escapeHtml(r.collector_label || r.collector_abbr)}</td>
          <td><button type="button" class="btn-mini" data-del-lid="${escapeHtml(r.label_id)}">削除</button></td>
        </tr>`;
    })
    .join("");

  tbody.querySelectorAll("[data-del-lid]").forEach((btn) => {
    btn.addEventListener("click", async () => {
      const lid = btn.getAttribute("data-del-lid");
      const idx = state.rows.findIndex((x) => x.label_id === lid);
      if (idx >= 0) {
        state.rows.splice(idx, 1);
        state.sheetSelected = state.sheetSelected.filter((s) => s.label_id !== lid);
        persistRows();
        await syncLinkedLocalExcel();
        renderLedgerUI();
        renderSheetComposer();
        showToast("1件削除しました");
      }
    });
  });
}

// ---------- TAB 2: 108-CELL HAGAKI SHEET COMPOSER ----------

const JP_PREF_ORDER = [
  "北海道", "青森", "岩手", "宮城", "秋田", "山形", "福島",
  "茨城", "栃木", "群馬", "埼玉", "千葉", "東京", "神奈川",
  "新潟", "富山", "石川", "福井", "山梨", "長野", "岐阜", "静岡", "愛知",
  "三重", "滋賀", "京都", "大阪", "兵庫", "奈良", "和歌山",
  "鳥取", "島根", "岡山", "広島", "山口",
  "徳島", "香川", "愛媛", "高知",
  "福岡", "佐賀", "長崎", "熊本", "大分", "宮崎", "鹿児島", "沖縄",
];
const ROMAN_TO_MONTH = {
  I: 1, II: 2, III: 3, IV: 4, V: 5, VI: 6,
  VII: 7, VIII: 8, IX: 9, X: 10, XI: 11, XII: 12,
};

function getSheetRowDateKey(r) {
  if (!r) return "";
  const iso = String(r.date_iso || "").trim();
  const mIso = iso.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  if (mIso) {
    return `${mIso[1]}-${mIso[2].padStart(2, "0")}-${mIso[3].padStart(2, "0")}`;
  }
  const rom = String(r.date_roman || "").trim();
  const mRom = rom.match(/^(\d{1,2})(?:[–\-]\d{1,2})?\.(XII|XI|X|IX|VIII|VII|VI|V|IV|III|II|I)(?:[–\-]\d{1,2}\.(?:XII|XI|X|IX|VIII|VII|VI|V|IV|III|II|I))?\.(\d{4})/i);
  if (mRom) {
    const d = String(parseInt(mRom[1], 10)).padStart(2, "0");
    const mo = String(ROMAN_TO_MONTH[mRom[2].toUpperCase()] || 0).padStart(2, "0");
    return `${mRom[3]}-${mo}-${d}`;
  }
  const mYmd = rom.match(/(\d{4})[./-](\d{1,2})[./-](\d{1,2})/);
  if (mYmd) {
    return `${mYmd[1]}-${mYmd[2].padStart(2, "0")}-${mYmd[3].padStart(2, "0")}`;
  }
  const mYr = (iso || rom).match(/(\d{4})/);
  return mYr ? `${mYr[1]}-00-00` : "";
}

function getSheetRowPrefShort(r) {
  if (!r) return "";
  const raw = String(r.pref_ja_short || r.pref_ja_full || "").trim().replace(/[都府県]$/, "");
  if (raw && JP_PREF_ORDER.includes(raw)) return raw;
  const line = String(r.ja_oneline || "").trim();
  for (const p of JP_PREF_ORDER) {
    if (line.startsWith(p)) return p;
  }
  return raw;
}

function getSheetPrefRank(r) {
  const p = getSheetRowPrefShort(r);
  const idx = JP_PREF_ORDER.indexOf(p);
  return idx >= 0 ? idx : 99;
}

function getSheetElevNum(r) {
  if (!r || r.elevation === null || r.elevation === undefined || r.elevation === "") return null;
  const n = parseFloat(String(r.elevation).replace(/[^\d.-]/g, ""));
  return Number.isFinite(n) ? n : null;
}

function compareSheetRows(a, b, mode, idxMap) {
  const regA = idxMap ? (idxMap.get(a.label_id) ?? 0) : 0;
  const regB = idxMap ? (idxMap.get(b.label_id) ?? 0) : 0;
  if (mode === "reg_desc") return regB - regA;
  if (mode === "reg_asc") return regA - regB;
  if (mode === "date_desc" || mode === "date_asc") {
    const da = getSheetRowDateKey(a);
    const db = getSheetRowDateKey(b);
    if (!da && !db) return regB - regA;
    if (!da) return 1;
    if (!db) return -1;
    if (da !== db) return mode === "date_desc" ? db.localeCompare(da) : da.localeCompare(db);
    return mode === "date_desc" ? regB - regA : regA - regB;
  }
  if (mode === "loc_asc" || mode === "loc_desc") {
    const ra = getSheetPrefRank(a);
    const rb = getSheetPrefRank(b);
    const mul = mode === "loc_asc" ? 1 : -1;
    if (ra !== rb) return (ra - rb) * mul;
    const la = String(a.ja_oneline || a.locality_original || "");
    const lb = String(b.ja_oneline || b.locality_original || "");
    const cmp = la.localeCompare(lb, "ja");
    if (cmp !== 0) return cmp * mul;
    return getSheetRowDateKey(b).localeCompare(getSheetRowDateKey(a));
  }
  if (mode === "elev_desc" || mode === "elev_asc") {
    const ea = getSheetElevNum(a);
    const eb = getSheetElevNum(b);
    if (ea === null && eb === null) return regB - regA;
    if (ea === null) return 1;
    if (eb === null) return -1;
    if (ea !== eb) return mode === "elev_desc" ? eb - ea : ea - eb;
    return getSheetRowDateKey(b).localeCompare(getSheetRowDateKey(a));
  }
  if (mode === "coll_asc") {
    const ca = `${a.collector_label || a.collector_abbr || ""} ${a.method_text || ""}`.trim();
    const cb = `${b.collector_label || b.collector_abbr || ""} ${b.method_text || ""}`.trim();
    const cmp = ca.localeCompare(cb, "ja");
    if (cmp !== 0) return cmp;
    return getSheetRowDateKey(b).localeCompare(getSheetRowDateKey(a));
  }
  return regB - regA;
}

function updateSheetSortHeaders() {
  const mode = state.sheetSortBy || "date_desc";
  if ($("sheet-sort") && $("sheet-sort").value !== mode) {
    $("sheet-sort").value = mode;
  }
  const table = $("sheet-picker-table");
  if (!table) return;
  table.querySelectorAll("th.sortable-th").forEach((th) => {
    const col = th.getAttribute("data-sort-col");
    const ind = th.querySelector(".sort-ind");
    let sym = "";
    let active = false;
    if (col === "date" && (mode === "date_desc" || mode === "date_asc")) {
      active = true;
      sym = mode === "date_desc" ? "▼" : "▲";
    } else if (col === "loc" && (mode === "loc_asc" || mode === "loc_desc")) {
      active = true;
      sym = mode === "loc_asc" ? "▲" : "▼";
    } else if (col === "elev" && (mode === "elev_desc" || mode === "elev_asc")) {
      active = true;
      sym = mode === "elev_desc" ? "▼" : "▲";
    } else if (col === "coll" && mode === "coll_asc") {
      active = true;
      sym = "▲";
    }
    th.classList.toggle("sort-active", active);
    if (ind) ind.textContent = sym;
  });
}

function getSelectedEntry(lid) {
  return state.sheetSelected.find((s) => s.label_id === lid);
}

function getOtherSelectedTotal(excludeLid) {
  return state.sheetSelected
    .filter((s) => s.label_id !== excludeLid)
    .reduce((acc, s) => acc + s.copies, 0);
}

function setLabelCopies(rowObj, copiesVal) {
  const otherTotal = getOtherSelectedTotal(rowObj.label_id);
  const maxAllowed = Math.max(0, MAX_SHEET_LABELS - otherTotal);
  let n = Math.max(0, parseInt(copiesVal, 10) || 0);
  if (n > maxAllowed) {
    n = maxAllowed;
    showToast(`上限は合計${MAX_SHEET_LABELS}枚（はがき1枚分）までです`);
  }
  const idx = state.sheetSelected.findIndex((s) => s.label_id === rowObj.label_id);
  if (n === 0) {
    if (idx >= 0) state.sheetSelected.splice(idx, 1);
  } else if (idx >= 0) {
    state.sheetSelected[idx].copies = n;
    state.sheetSelected[idx].rowObj = rowObj;
  } else {
    state.sheetSelected.push({ label_id: rowObj.label_id, rowObj, copies: n });
  }
  renderSheetComposer();
}

function populateSheetFilters() {
  const sel = $("sheet-year-filter");
  if (sel) {
    const prev = sel.value;
    const years = Array.from(
      new Set(
        state.rows
          .map((r) => getSheetRowDateKey(r).slice(0, 4))
          .filter((y) => /^\d{4}$/.test(y))
      )
    ).sort().reverse();
    sel.innerHTML = '<option value="">すべての年</option>' + years.map((y) => `<option value="${y}">${y}年</option>`).join("");
    if (prev && years.includes(prev)) sel.value = prev;
  }
  const pSel = $("sheet-pref-filter");
  if (pSel) {
    const prevP = pSel.value;
    const prefs = Array.from(new Set(state.rows.map((r) => getSheetRowPrefShort(r)).filter(Boolean)));
    prefs.sort((a, b) => {
      const ia = JP_PREF_ORDER.indexOf(a);
      const ib = JP_PREF_ORDER.indexOf(b);
      if (ia >= 0 && ib >= 0) return ia - ib;
      if (ia >= 0) return -1;
      if (ib >= 0) return 1;
      return a.localeCompare(b, "ja");
    });
    pSel.innerHTML = '<option value="">すべての都道府県</option>' + prefs.map((p) => `<option value="${escapeHtml(p)}">${escapeHtml(p)}</option>`).join("");
    if (prevP && prefs.includes(prevP)) pSel.value = prevP;
  }
}

function renderSheetComposer() {
  populateSheetFilters();
  updateSheetSortHeaders();
  const tbody = $("sheet-rows-tbody");
  const idxMap = new Map(state.rows.map((r, i) => [r.label_id, i]));
  const allRows = state.rows.slice();

  // Filter & sort table
  const q = ($("sheet-search").value || "").trim().toLowerCase();
  const yr = $("sheet-year-filter").value || "";
  const pref = $("sheet-pref-filter") ? $("sheet-pref-filter").value || "" : "";
  const dFrom = $("sheet-date-from") ? $("sheet-date-from").value || "" : "";
  const dTo = $("sheet-date-to") ? $("sheet-date-to").value || "" : "";
  const onlySel = $("sheet-only-selected").checked;

  const hasFilter = Boolean(q || yr || pref || dFrom || dTo || onlySel);
  if ($("btn-sheet-filter-reset")) $("btn-sheet-filter-reset").hidden = !hasFilter;

  const filtered = allRows
    .filter((r) => {
      const dk = getSheetRowDateKey(r);
      if (yr && (!dk || !dk.startsWith(yr))) return false;
      if (pref && getSheetRowPrefShort(r) !== pref) return false;
      if (dFrom && (!dk || dk < dFrom)) return false;
      if (dTo && (!dk || dk > dTo)) return false;
      if (onlySel && !getSelectedEntry(r.label_id)) return false;
      if (q) {
        const hay = `${r.date_roman} ${r.date_iso} ${r.ja_oneline} ${r.locality_original} ${r.collector_label} ${r.method_text}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    })
    .sort((a, b) => compareSheetRows(a, b, state.sheetSortBy, idxMap));

  if ($("sheet-filter-count")) {
    $("sheet-filter-count").textContent = !allRows.length
      ? ""
      : hasFilter
      ? `表示: ${filtered.length} / ${allRows.length} 件`
      : `全 ${allRows.length} 件`;
  }

  const totalUsed = state.sheetSelected.reduce((acc, s) => acc + s.copies, 0);
  const remainingAll = Math.max(0, MAX_SHEET_LABELS - totalUsed);

  if (!allRows.length) {
    tbody.innerHTML = '<tr><td colspan="5" style="text-align:center;color:#777;padding:20px;">「📍 採集入力」でラベルを保存するかExcelを読み込むとここに並びます</td></tr>';
  } else if (!filtered.length) {
    tbody.innerHTML = '<tr><td colspan="5" style="text-align:center;color:#777;padding:14px;">条件に一致するラベルがありません</td></tr>';
  } else {
    tbody.innerHTML = filtered
      .slice(0, 200)
      .map((r) => {
        const sel = getSelectedEntry(r.label_id);
        const qty = sel ? sel.copies : 0;
        const otherTotal = totalUsed - qty;
        const rowMax = Math.max(0, MAX_SHEET_LABELS - otherTotal);
        const canAdd = remainingAll > 0;
        const canSet108 = otherTotal === 0 && qty < MAX_SHEET_LABELS;
        const elevTxt = r.elevation ? `${r.elevation}m` : "-";
        const collTxt = `${r.collector_label || r.collector_abbr || ""}${r.method_text ? ` / ${r.method_text}` : ""}`;
        return `
          <tr class="${qty > 0 ? "row-selected" : ""}" data-lid="${escapeHtml(r.label_id)}">
            <td>${escapeHtml(r.date_roman || r.date_iso)}</td>
            <td title="${escapeHtml(r.label_text || "")}">${escapeHtml(r.ja_oneline || r.locality_original || "-")}</td>
            <td>${escapeHtml(elevTxt)}</td>
            <td>${escapeHtml(collTxt)}</td>
            <td style="text-align:center;">
              <div class="qty-ctrl">
                <button type="button" class="qty-btn" data-delta="-1" ${qty <= 0 ? "disabled" : ""}>−</button>
                <input type="number" class="qty-input" value="${qty}" min="0" max="${rowMax}" inputmode="numeric" />
                <button type="button" class="qty-btn" data-delta="1" ${!canAdd ? "disabled" : ""}>＋</button>
                <button type="button" class="qty-btn" data-delta="5" ${!canAdd ? "disabled" : ""}>+5</button>
                <button type="button" class="qty-btn" data-delta="10" ${!canAdd ? "disabled" : ""}>+10</button>
                <button type="button" class="qty-btn" data-set="108" ${!canSet108 ? "disabled" : ""}>108枚</button>
              </div>
            </td>
          </tr>`;
      })
      .join("");

    tbody.querySelectorAll("tr[data-lid]").forEach((tr) => {
      const lid = tr.getAttribute("data-lid");
      const rowObj = state.rows.find((x) => x.label_id === lid);
      if (!rowObj) return;
      const inp = tr.querySelector(".qty-input");
      inp.addEventListener("change", () => setLabelCopies(rowObj, inp.value));
      tr.querySelectorAll("[data-delta]").forEach((btn) => {
        btn.addEventListener("click", () => {
          const cur = (getSelectedEntry(lid) || { copies: 0 }).copies;
          setLabelCopies(rowObj, cur + parseInt(btn.getAttribute("data-delta"), 10));
        });
      });
      tr.querySelectorAll("[data-set]").forEach((btn) => {
        btn.addEventListener("click", () => setLabelCopies(rowObj, parseInt(btn.getAttribute("data-set"), 10)));
      });
    });
  }

  // Meter & progress bar
  const pct = Math.min(100, (totalUsed / MAX_SHEET_LABELS) * 100);
  $("sheet-meter-text").textContent = `現在 ${totalUsed} / ${MAX_SHEET_LABELS} 枚（残り ${remainingAll} マス）`;
  $("sheet-page-badge").textContent = totalUsed === MAX_SHEET_LABELS ? "ちょうど満タン（108枚）" : "はがき 1 枚（上限108枚）";
  const fill = $("sheet-progress-fill");
  fill.style.width = `${pct}%`;
  fill.className = `sheet-progress-fill${totalUsed === MAX_SHEET_LABELS ? " full" : ""}`;

  // Visual 9x12 grid
  const cells = [];
  state.sheetSelected.forEach((s, idx) => {
    const col = SHEET_COLORS[idx % SHEET_COLORS.length];
    for (let k = 0; k < s.copies && cells.length < MAX_SHEET_LABELS; k++) {
      cells.push({ col, num: idx + 1 });
    }
  });
  const gridHtml = [];
  for (let i = 0; i < MAX_SHEET_LABELS; i++) {
    const c = cells[i];
    if (c) gridHtml.push(`<div class="hagaki-cell" style="background:${c.col};border-color:${c.col};">${c.num}</div>`);
    else gridHtml.push('<div class="hagaki-cell"></div>');
  }
  $("sheet-mini-grid").innerHTML = gridHtml.join("");

  // Selected placement list
  const ul = $("sheet-selected-list");
  if (!state.sheetSelected.length) {
    ul.innerHTML = '<li style="font-size:12px;color:#777;text-align:center;padding:8px;">左の一覧で枚数を入力するとここに配置されます</li>';
  } else {
    ul.innerHTML = state.sheetSelected
      .map((s, idx) => {
        const col = SHEET_COLORS[idx % SHEET_COLORS.length];
        const loc = s.rowObj.ja_oneline || s.rowObj.locality_original || s.label_id;
        return `
          <li class="batch-item">
            <span style="display:flex;align-items:center;gap:6px;min-width:0;">
              <span class="color-dot" style="background:${col};"></span>
              <span style="overflow:hidden;text-overflow:ellipsis;white-space:nowrap;"><strong>${idx + 1}.</strong> ${escapeHtml(s.rowObj.date_roman)} ${escapeHtml(loc)}（<strong>${s.copies}枚</strong>）</span>
            </span>
            <span style="display:inline-flex;gap:3px;flex-shrink:0;">
              <button type="button" class="btn-mini" data-sh-up="${idx}" ${idx === 0 ? "disabled" : ""}>↑</button>
              <button type="button" class="btn-mini" data-sh-dn="${idx}" ${idx === state.sheetSelected.length - 1 ? "disabled" : ""}>↓</button>
              <button type="button" class="btn-mini" data-sh-del="${idx}">×</button>
            </span>
          </li>`;
      })
      .join("");
    ul.querySelectorAll("[data-sh-up]").forEach((b) => {
      b.addEventListener("click", () => {
        const i = Number(b.getAttribute("data-sh-up"));
        if (i > 0) {
          [state.sheetSelected[i - 1], state.sheetSelected[i]] = [state.sheetSelected[i], state.sheetSelected[i - 1]];
          renderSheetComposer();
        }
      });
    });
    ul.querySelectorAll("[data-sh-dn]").forEach((b) => {
      b.addEventListener("click", () => {
        const i = Number(b.getAttribute("data-sh-dn"));
        if (i < state.sheetSelected.length - 1) {
          [state.sheetSelected[i + 1], state.sheetSelected[i]] = [state.sheetSelected[i], state.sheetSelected[i + 1]];
          renderSheetComposer();
        }
      });
    });
    ul.querySelectorAll("[data-sh-del]").forEach((b) => {
      b.addEventListener("click", () => {
        state.sheetSelected.splice(Number(b.getAttribute("data-sh-del")), 1);
        renderSheetComposer();
      });
    });
  }

  $("btn-sheet-dl-docx").disabled = totalUsed === 0;
}

async function exportComposedSheetDocx() {
  if (!state.sheetSelected.length) return;
  const totalLabels = state.sheetSelected.reduce((a, s) => a + s.copies, 0);
  const today = new Date().toISOString().slice(0, 10).replace(/-/g, "");
  const filename = `標本ラベルまとめ_${today}_${totalLabels}枚.docx`;
  const items = state.sheetSelected.map((s) => ({
    label: s.rowObj.label || buildLabelFromRow(s.rowObj),
    copies: s.copies,
  }));
  const btn = $("btn-sheet-dl-docx");
  btn.disabled = true;
  btn.textContent = "Wordファイルを生成中...";
  try {
    const res = await fetch("/api/docx/sheet", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ items, filename }),
    });
    if (!res.ok) {
      const err = await res.json().catch(() => ({}));
      throw new Error(err.error || "Word出力に失敗しました");
    }
    const blob = await res.blob();
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
    setFeedback("sheet-feedback", `✅ まとめ印刷 Word（${filename}）を出力しました！`, "info");
    showToast(`Word出力完了: ${totalLabels}枚`);
  } catch (err) {
    setFeedback("sheet-feedback", err.message, "error");
  } finally {
    btn.disabled = false;
    btn.textContent = "⬇ まとめ印刷 Word (.docx) を出力";
  }
}

// ---------- Tab Switching & Init ----------

function switchTab(tabName) {
  document.querySelectorAll(".nav-tab").forEach((b) => {
    b.classList.toggle("active", b.getAttribute("data-tab") === tabName);
  });
  document.querySelectorAll(".tab-view").forEach((v) => {
    v.hidden = v.id !== `tab-${tabName}`;
  });
  if (tabName === "print") renderSheetComposer();
}

function updateNetworkStatus() {
  const pill = $("net-status");
  if (navigator.onLine) {
    pill.textContent = "オンライン";
    pill.className = "status-pill status-ok";
  } else {
    pill.textContent = "圏外オフライン";
    pill.className = "status-pill status-offline";
  }
}

async function initPrefectures() {
  try {
    const res = await fetch("/api/prefectures");
    const data = await res.json();
    state.prefectures = data.prefectures || [];
    const sel = $("pref-select");
    state.prefectures.forEach((p) => {
      const opt = document.createElement("option");
      opt.value = p.ja_full;
      opt.textContent = `${p.ja_full} (${p.en_label})`;
      sel.appendChild(opt);
    });
  } catch (_) {}
}

function bindEvents() {
  document.querySelectorAll(".nav-tab").forEach((b) => {
    b.addEventListener("click", () => switchTab(b.getAttribute("data-tab")));
  });
  $("btn-goto-print-tab").addEventListener("click", () => switchTab("print"));
  $("btn-goto-field-tab").addEventListener("click", () => switchTab("field"));

  // GPS & Lookup
  $("btn-gps").addEventListener("click", acquireGpsLocation);
  $("btn-lookup").addEventListener("click", () => lookupCoordinates(false));
  $("coord-raw").addEventListener("keydown", (e) => {
    if (e.key === "Enter") { e.preventDefault(); lookupCoordinates(false); }
  });

  // Dates
  const todayStr = new Date().toISOString().slice(0, 10);
  $("date-start").value = todayStr;
  $("date-roman").value = formatDateToRoman(todayStr, "", false);
  const onDateChange = () => {
    const useRange = $("date-range-toggle").checked;
    $("date-end").hidden = !useRange;
    $("date-roman").value = formatDateToRoman($("date-start").value, $("date-end").value, useRange);
    renderPreview();
  };
  $("date-start").addEventListener("change", onDateChange);
  $("date-end").addEventListener("change", onDateChange);
  $("date-range-toggle").addEventListener("change", onDateChange);

  // Collector (restore saved or default to Tarō Tanaka)
  try {
    const savedCol = JSON.parse(localStorage.getItem(STORAGE_KEYS.collectorCurrent) || "null");
    if (savedCol && savedCol.label) {
      $("collector-label").value = savedCol.label;
      $("collector-abbr").value = savedCol.abbr || autoAbbreviateCollector(savedCol.label);
      $("collector-orig").value = savedCol.orig || stripMacrons(savedCol.label);
    } else {
      $("collector-label").value = DEFAULT_COLLECTOR.label;
      $("collector-abbr").value = DEFAULT_COLLECTOR.abbr;
      $("collector-orig").value = DEFAULT_COLLECTOR.orig;
    }
  } catch (_) {}
  renderCollectorChips();

  $("collector-label").addEventListener("input", () => {
    const val = $("collector-label").value;
    $("collector-abbr").value = autoAbbreviateCollector(val);
    $("collector-orig").value = stripMacrons(val);
    persistCollectorState();
    renderCollectorChips();
    renderPreview();
  });
  ["collector-abbr", "collector-orig"].forEach((id) => {
    $(id).addEventListener("input", persistCollectorState);
  });
  $("btn-save-collector-preset").addEventListener("click", () => {
    const label = $("collector-label").value.trim();
    if (!label) return showToast("採集者名を入力してください");
    const entry = {
      label,
      abbr: $("collector-abbr").value.trim() || autoAbbreviateCollector(label),
      orig: $("collector-orig").value.trim() || stripMacrons(label),
    };
    const existIdx = state.collectorPresets.findIndex((p) => p.label === label);
    if (existIdx >= 0) state.collectorPresets[existIdx] = entry;
    else state.collectorPresets.push(entry);
    persistCollectorState();
    renderCollectorChips();
    showToast(`「${label}」をワンタップ候補に追加しました`);
  });

  // Method chips
  $("method-chips").querySelectorAll(".chip").forEach((btn) => {
    btn.addEventListener("click", () => {
      $("method-chips").querySelectorAll(".chip").forEach((el) => el.classList.remove("active"));
      btn.classList.add("active");
      state.selectedMethod = btn.getAttribute("data-method") || "";
      const customEl = $("method-custom");
      customEl.hidden = state.selectedMethod !== "__custom__";
      if (!customEl.hidden) customEl.focus();
      renderPreview();
    });
  });

  // Prefecture
  $("pref-select").addEventListener("change", () => {
    const chosen = state.prefectures.find((p) => p.ja_full === $("pref-select").value);
    if (chosen) {
      $("pref-en-label").value = chosen.en_label;
      $("pref-en-excel").value = chosen.en_excel;
      $("pref-ja-short").value = chosen.ja_short;
      $("country-label").value = "JAPAN";
      $("country-en").value = "Japan";
      $("country-ja").value = "日本";
      syncDerivedLocalityFields(false);
      renderPreview();
    }
  });

  // Romaji & live preview
  $("btn-romaji-muni").addEventListener("click", () => convertJaFieldToRomaji("muni-ja", "muni-en"));
  $("btn-romaji-detail").addEventListener("click", () => convertJaFieldToRomaji("detail-ja", "detail-en"));
  $("btn-sync-oneline").addEventListener("click", () => { state.jaOnelineDirty = false; syncDerivedLocalityFields(true); renderPreview(); });
  $("btn-sync-orig").addEventListener("click", () => { state.localityOrigDirty = false; syncDerivedLocalityFields(true); renderPreview(); });
  $("ja-oneline").addEventListener("input", () => { state.jaOnelineDirty = true; renderPreview(); });
  $("locality-original").addEventListener("input", () => { state.localityOrigDirty = true; });

  [
    "lat", "lon", "elevation", "date-roman", "method-custom",
    "country-label", "country-en", "country-ja",
    "pref-en-label", "pref-en-excel", "pref-ja-short",
    "muni-ja", "muni-en", "detail-ja", "detail-en",
    "opt-alt-prefix", "opt-coord-digits", "opt-method-line", "opt-include-ja",
  ].forEach((id) => {
    $(id).addEventListener("input", () => {
      if (["muni-ja", "detail-ja", "pref-ja-short", "pref-en-label", "muni-en", "detail-en"].includes(id)) {
        syncDerivedLocalityFields(false);
      }
      renderPreview();
    });
    $(id).addEventListener("change", renderPreview);
  });

  $("btn-toggle-format").addEventListener("click", () => {
    const p = $("format-panel");
    p.hidden = !p.hidden;
    $("btn-toggle-format").textContent = p.hidden ? "書式設定 ▾" : "書式設定 ▴";
  });
  if ($("btn-toggle-excel-aux")) {
    $("btn-toggle-excel-aux").addEventListener("click", () => {
      const p = $("excel-aux-panel");
      p.hidden = !p.hidden;
      $("btn-toggle-excel-aux").textContent = p.hidden ? "Excel補助列 ▾" : "Excel補助列 ▴";
    });
  }

  $("btn-copy-rich").addEventListener("click", copyRichLabel);
  $("btn-copy-plain").addEventListener("click", copyPlainLabel);

  // Save & Undo
  $("btn-save-label").addEventListener("click", handleSaveLabel);
  $("btn-undo-save").addEventListener("click", async () => {
    if (!state.lastSavedId) return;
    const idx = state.rows.findIndex((r) => r.label_id === state.lastSavedId);
    if (idx >= 0) {
      const removed = state.rows.splice(idx, 1)[0];
      state.sheetSelected = state.sheetSelected.filter((s) => s.label_id !== removed.label_id);
      persistRows();
      await syncLinkedLocalExcel();
      renderLedgerUI();
      renderSheetComposer();
      setFeedback("autosave-feedback", `↩️ ${removed.label_id} を取り消しました`, "warn");
      showToast("直前の1件を取り消しました");
    }
    state.lastSavedId = null;
    $("btn-undo-save").hidden = true;
  });
  $("btn-resolve-pending").addEventListener("click", resolvePendingOfflineRows);

  // Local Excel Link & Import/Download
  $("btn-fs-open").addEventListener("click", linkExistingLocalExcel);
  $("btn-fs-new").addEventListener("click", linkNewLocalExcel);
  $("btn-fs-unlink").addEventListener("click", () => {
    state.fsFileHandle = null;
    state.fsFileName = "";
    updateFsLinkUI();
    showToast("ローカルExcelの直結を解除しました");
  });
  $("xlsx-import-input").addEventListener("change", async (e) => {
    const file = e.target.files[0];
    e.target.value = "";
    if (!file) return;
    try {
      const cnt = await importExcelFileObject(file);
      setFeedback("ledger-feedback", `✅ 「${file.name}」から ${cnt} 件を読み込みました`, "info");
      showToast(`${cnt} 件を読み込みました`);
    } catch (err) {
      setFeedback("ledger-feedback", err.message, "error");
    }
  });
  $("btn-download-xlsx").addEventListener("click", downloadExcelLedger);
  $("btn-clear-ledger").addEventListener("click", async () => {
    if (!state.rows.length) return;
    if (!window.confirm(`ブラウザ内に保存されている ${state.rows.length} 件のラベル台帳をすべて空にしますか？`)) return;
    state.rows = [];
    state.sheetSelected = [];
    persistRows();
    await syncLinkedLocalExcel();
    renderLedgerUI();
    renderSheetComposer();
    showToast("台帳をリセットしました");
  });

  // Sheet Composer
  $("sheet-search").addEventListener("input", renderSheetComposer);
  $("sheet-year-filter").addEventListener("change", renderSheetComposer);
  if ($("sheet-pref-filter")) $("sheet-pref-filter").addEventListener("change", renderSheetComposer);
  if ($("sheet-date-from")) $("sheet-date-from").addEventListener("change", renderSheetComposer);
  if ($("sheet-date-to")) $("sheet-date-to").addEventListener("change", renderSheetComposer);
  $("sheet-only-selected").addEventListener("change", renderSheetComposer);
  if ($("sheet-sort")) {
    $("sheet-sort").addEventListener("change", () => {
      state.sheetSortBy = $("sheet-sort").value || "date_desc";
      renderSheetComposer();
    });
  }
  if ($("btn-sheet-filter-reset")) {
    $("btn-sheet-filter-reset").addEventListener("click", () => {
      $("sheet-search").value = "";
      $("sheet-year-filter").value = "";
      if ($("sheet-pref-filter")) $("sheet-pref-filter").value = "";
      if ($("sheet-date-from")) $("sheet-date-from").value = "";
      if ($("sheet-date-to")) $("sheet-date-to").value = "";
      $("sheet-only-selected").checked = false;
      renderSheetComposer();
    });
  }
  if ($("sheet-picker-table")) {
    $("sheet-picker-table").querySelectorAll("th.sortable-th").forEach((th) => {
      th.addEventListener("click", () => {
        const col = th.getAttribute("data-sort-col");
        if (col === "date") {
          state.sheetSortBy = state.sheetSortBy === "date_desc" ? "date_asc" : "date_desc";
        } else if (col === "loc") {
          state.sheetSortBy = state.sheetSortBy === "loc_asc" ? "loc_desc" : "loc_asc";
        } else if (col === "elev") {
          state.sheetSortBy = state.sheetSortBy === "elev_desc" ? "elev_asc" : "elev_desc";
        } else if (col === "coll") {
          state.sheetSortBy = "coll_asc";
        }
        renderSheetComposer();
      });
    });
  }
  document.querySelectorAll("#tab-print [data-sel-sort]").forEach((btn) => {
    btn.addEventListener("click", () => {
      if (state.sheetSelected.length < 2) return;
      const mode = btn.getAttribute("data-sel-sort");
      const idxMap = new Map(state.rows.map((r, i) => [r.label_id, i]));
      state.sheetSelected.sort((a, b) => compareSheetRows(a.rowObj, b.rowObj, mode, idxMap));
      renderSheetComposer();
      const labelMap = { date_asc: "採集日：古い順", date_desc: "採集日：新しい順", loc_asc: "地名順（北→南）" };
      showToast(`印刷順を「${labelMap[mode] || mode}」に整列しました`);
    });
  });
  $("btn-sheet-clear").addEventListener("click", () => {
    state.sheetSelected = [];
    renderSheetComposer();
  });
  $("btn-sheet-dl-docx").addEventListener("click", exportComposedSheetDocx);

  // Custom Reading Dictionary Modal
  $("btn-open-settings").addEventListener("click", () => {
    renderCustomReadings();
    $("settings-modal").hidden = false;
  });
  $("btn-close-settings").addEventListener("click", () => { $("settings-modal").hidden = true; });
  $("settings-modal").addEventListener("click", (e) => {
    if (e.target === $("settings-modal")) $("settings-modal").hidden = true;
  });
  $("btn-rd-add").addEventListener("click", () => {
    const ja = $("rd-ja").value.trim();
    const en = $("rd-en").value.trim();
    if (!ja || !en) return showToast("日本語地名と英語表記の両方を入力してください");
    state.customReadings[ja] = en;
    persistCustomReadings();
    renderCustomReadings();
    $("rd-ja").value = "";
    $("rd-en").value = "";
    showToast(`マイ辞書に追加しました: ${ja} → ${en}`);
  });

  window.addEventListener("online", updateNetworkStatus);
  window.addEventListener("offline", updateNetworkStatus);
}

if ("serviceWorker" in navigator) {
  window.addEventListener("load", () => {
    navigator.serviceWorker.register("/sw.js").catch(() => {});
  });
}

(async function main() {
  loadLocalData();
  bindEvents();
  updateFsLinkUI();
  updateNetworkStatus();
  renderLedgerUI();
  renderSheetComposer();
  renderPreview();
  await initPrefectures();
})();
