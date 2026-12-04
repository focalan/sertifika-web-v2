import * as pdfjsLib from "../vendor/pdf.min.mjs";
import {
  CAP_RATIO, foldTr, normalizeLevelKey, cleanFilename, levelFilename, escapeHtml, el,
  downloadBlob, nextFrame, bytesToBase64, base64ToBytes, hashBytes,
} from "./util.js";
import { readTableFile } from "./table-reader.js";
import { loadSettings, saveSettings, idbAll, idbPut, idbDelete } from "./storage.js";
import { FontRegistry } from "./fonts.js";
import { buildPdf } from "./pdf-engine.js";

pdfjsLib.GlobalWorkerOptions.workerSrc = new URL("../vendor/pdf.worker.min.mjs", import.meta.url).href;

const $ = (id) => document.getElementById(id);
const COL_NAMES = {
  name: ["İSİM", "ISIM", "AD", "ADI", "ÖĞRENCİ ADI"],
  surname: ["SOYİSİM", "SOYISIM", "SOYAD", "SOYADI"],
  school: ["OKUL", "OKUL ADI"],
  level: ["SEVİYE", "SEVIYE", "SINIF", "SINIF SEVİYESİ"],
  principal: ["Okul Müdürü", "OKUL MÜDÜRÜ", "Müdür", "MUDUR"],
};
const COL_TITLES = { name: "İSİM", surname: "SOYİSİM", school: "OKUL", level: "SEVİYE" };

const S = {
  settings: loadSettings(),
  students: null,            // { headers, rows }
  cols: null,
  excelName: "",
  principalFromExcel: {},
  templates: [],             // { id, name, bytes }
  selectedRow: -1,
  selectedPrincipal: null,
  selectedMap: null,         // { level, id }
  fonts: new FontRegistry(),
  busy: false,
  testUrl: null,
  zipUrl: null,
};

/* ---------- Genel yardımcılar ---------- */
let toastTimer;
function toast(msg, isErr = false) {
  const t = $("toast");
  t.textContent = msg; t.className = "toast" + (isErr ? " err" : "");
  // popover: açık bir iletişim kutusunun da üstünde görünür
  try { if (t.matches(":popover-open")) t.hidePopover(); t.showPopover(); } catch { t.style.display = "block"; }
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => { try { t.hidePopover(); } catch { t.style.display = "none"; } }, isErr ? 9000 : 3500);
}
const setStatus = (msg) => { $("status").textContent = msg; };
function persist() {
  if (!saveSettings(S.settings)) toast("Ayarlar bu tarayıcıda saklanamadı (depolama dolu veya kapalı olabilir).", true);
}

function modal({ title, body, buttons }) {
  buttons ??= [{ label: "İptal", value: null }, { label: "Tamam", value: true, primary: true }];
  return new Promise((resolve) => {
    let result = null;
    const dlg = el("dialog", {});
    const foot = el("div", { class: "dlg-foot" });
    for (const b of buttons) {
      foot.append(el("button", {
        class: b.primary ? "primary" : "",
        onclick: () => {
          if (b.validate && b.validate() === false) return;
          result = typeof b.value === "function" ? b.value() : b.value;
          dlg.close();
        },
      }, b.label));
    }
    dlg.append(el("div", { class: "dlg-head" }, title), el("div", { class: "dlg-body" }, body), foot);
    dlg.addEventListener("close", () => { dlg.remove(); resolve(result); });
    document.body.append(dlg);
    dlg.showModal();
  });
}

/* ---------- Sütunlar ve öğrenci verisi ---------- */
function findCol(headers, candidates) {
  const wanted = candidates.map(foldTr);
  return headers.find((h) => wanted.includes(foldTr(h))) ?? null;
}
function resolveCols(headers) {
  const cols = {};
  for (const k of Object.keys(COL_NAMES)) cols[k] = findCol(headers, COL_NAMES[k]);
  return cols;
}
function missingCols() {
  if (!S.cols) return Object.values(COL_TITLES);
  return Object.entries(COL_TITLES).filter(([k]) => !S.cols[k]).map(([, v]) => v);
}
const fullName = (row) => `${row[S.cols.name] ?? ""} ${row[S.cols.surname] ?? ""}`.replace(/\s+/g, " ").trim();
const principalFor = (school) => (S.settings.principals[school] || "").trim() || S.principalFromExcel[school] || "";

async function loadExcelFile(file) {
  try {
    const table = await readTableFile(file);
    S.students = table;
    S.excelName = file.name;
    S.cols = resolveCols(table.headers);
    S.selectedRow = -1;
    S.principalFromExcel = {};
    if (S.cols.school && S.cols.principal) {
      for (const r of table.rows) {
        const sc = r[S.cols.school];
        if (sc && !S.principalFromExcel[sc] && r[S.cols.principal]) S.principalFromExcel[sc] = r[S.cols.principal];
      }
    }
    $("excelLabel").textContent = "Excel: " + file.name;
    renderData(); renderPrincipals(); renderPlan(); drawOverlay();
    const miss = missingCols();
    if (miss.length) toast("Excel'de gerekli sütunlar bulunamadı: " + miss.join(", "), true);
    else toast(`${table.rows.length} kayıt yüklendi.`);
    setStatus(`Excel yüklendi: ${table.rows.length} kayıt, ${table.headers.length} sütun.`);
  } catch (e) {
    toast("Excel okunamadı: " + e.message, true);
  }
}

function renderData() {
  const has = !!S.students;
  $("dataEmpty").hidden = has; $("dataWrap").hidden = !has;
  if (!has) return;
  const { headers, rows } = S.students;
  const table = $("dataTable");
  table.innerHTML = "";
  table.append(el("thead", {}, el("tr", {}, el("th", {}, "#"), headers.map((h) => el("th", {}, h)))));
  const tb = el("tbody");
  rows.slice(0, 1000).forEach((r, i) => {
    const tr = el("tr", { "data-i": i, class: i === S.selectedRow ? "sel" : "" },
      el("td", {}, i + 1), headers.map((h) => el("td", {}, r[h])));
    tr.addEventListener("click", () => {
      S.selectedRow = S.selectedRow === i ? -1 : i;
      tb.querySelectorAll("tr.sel").forEach((x) => x.classList.remove("sel"));
      if (S.selectedRow >= 0) tr.classList.add("sel");
      drawOverlay();
    });
    tb.append(tr);
  });
  table.append(tb);
  $("moreRows")?.remove();
  if (rows.length > 1000) table.after(el("p", { class: "muted", id: "moreRows" }, `İlk 1000 kayıt gösteriliyor (toplam ${rows.length}). Üretimde tüm kayıtlar kullanılır.`));
}

/* ---------- Okul müdürleri ---------- */
function schoolList() {
  if (!S.students || !S.cols?.school) return [];
  return [...new Set(S.students.rows.map((r) => r[S.cols.school]).filter(Boolean))];
}
function renderPrincipals() {
  const t = $("principalTable");
  t.innerHTML = "";
  t.append(el("thead", {}, el("tr", {}, ["Okul", "Excel'den Gelen Müdür", "Kullanılacak Müdür"].map((h) => el("th", {}, h)))));
  const tb = el("tbody");
  for (const school of schoolList()) {
    const excel = S.principalFromExcel[school] || "";
    const used = (S.settings.principals[school] || "").trim() || excel;
    const tr = el("tr", { class: school === S.selectedPrincipal ? "sel" : "" },
      el("td", {}, school), el("td", {}, excel), el("td", {}, used));
    tr.addEventListener("click", () => {
      S.selectedPrincipal = school;
      tb.querySelectorAll("tr.sel").forEach((x) => x.classList.remove("sel"));
      tr.classList.add("sel");
    });
    tr.addEventListener("dblclick", editPrincipal);
    tb.append(tr);
  }
  t.append(tb);
  $("noSchools")?.remove();
  if (!tb.children.length) t.after(el("p", { class: "muted", id: "noSchools" }, "Okul listesi için önce Excel yükleyin (OKUL sütunu gerekir)."));
}
async function editPrincipal() {
  const school = S.selectedPrincipal;
  if (!school) return toast("Önce listeden bir okul seçin.", true);
  const input = el("input", { type: "text", value: principalFor(school), style: { width: "100%" } });
  const ok = await modal({
    title: "Müdür ismini düzenle",
    body: [el("p", {}, `${school} için kullanılacak müdür:`), input],
    buttons: [{ label: "İptal", value: null }, { label: "Kaydet", value: true, primary: true, validate: () => {
      if (!input.value.trim()) { toast("Müdür ismi boş bırakılamaz.", true); return false; }
    } }],
  });
  if (!ok) return;
  const v = input.value.trim();
  if (v === (S.principalFromExcel[school] || "")) delete S.settings.principals[school];
  else S.settings.principals[school] = v;
  persist(); renderPrincipals(); drawOverlay();
}
function resetPrincipal() {
  const school = S.selectedPrincipal;
  if (!school) return toast("Önce listeden bir okul seçin.", true);
  delete S.settings.principals[school];
  persist(); renderPrincipals(); drawOverlay();
}

/* ---------- Şablon kitaplığı ---------- */
const currentTemplate = () => S.templates.find((t) => t.id === S.settings.currentTemplateId) || S.templates[0] || null;
const tplById = (id) => S.templates.find((t) => t.id === id);
const tplStem = (t) => t.name.replace(/\.pdf$/i, "");

async function addTemplateFile(file) {
  const bytes = new Uint8Array(await file.arrayBuffer());
  // Geçerli bir PDF mi?
  const task = pdfjsLib.getDocument({ data: bytes.slice() });
  let doc;
  try { doc = await task.promise; }
  catch { throw new Error(`'${file.name}' geçerli bir PDF değil veya parola korumalı.`); }
  const pages = doc.numPages;
  await task.destroy();
  if (!pages) throw new Error("PDF dosyasında sayfa bulunamadı.");
  const id = await hashBytes(bytes);
  let tpl = tplById(id);
  if (!tpl) {
    tpl = { id, name: file.name, bytes };
    await idbPut("templates", tpl);
    S.templates.push(tpl);
  }
  return tpl;
}

function refreshTemplateUi() {
  const sel = $("tplSelect");
  sel.innerHTML = "";
  for (const t of S.templates) sel.append(el("option", { value: t.id }, t.name));
  const cur = currentTemplate();
  if (cur) sel.value = cur.id;
  $("pdfLabel").textContent = cur ? `PDF şablonu: ${cur.name} (${S.templates.length} şablon)` : "PDF şablonu: Henüz eklenmedi";
  $("btnRemoveTpl").disabled = !cur;
}

async function removeCurrentTemplate() {
  const t = currentTemplate();
  if (!t) return;
  const ok = await modal({
    title: "Şablonu sil",
    body: el("p", {}, `'${t.name}' şablonu, konumları ve seviye eşleştirmeleri silinecek. Devam edilsin mi?`),
    buttons: [{ label: "İptal", value: null }, { label: "Sil", value: true, primary: true }],
  });
  if (!ok) return;
  await idbDelete("templates", t.id);
  S.templates = S.templates.filter((x) => x.id !== t.id);
  delete S.settings.layouts[t.id];
  for (const lv of Object.keys(S.settings.levelMap)) {
    S.settings.levelMap[lv] = (S.settings.levelMap[lv] || []).filter((id) => id !== t.id);
    if (!S.settings.levelMap[lv].length) delete S.settings.levelMap[lv];
  }
  S.settings.currentTemplateId = S.templates[0]?.id || "";
  persist(); refreshTemplateUi(); renderMap(); renderPlan(); renderDesign();
}

async function onPdfPicked(files) {
  try {
    let last;
    for (const f of files) last = await addTemplateFile(f);
    if (last) {
      S.settings.currentTemplateId = last.id;
      persist(); refreshTemplateUi(); renderMap(); renderPlan();
      switchTab("design");
      setStatus(`Şablon eklendi: ${last.name}`);
    }
  } catch (e) { toast(e.message, true); }
}

/* ---------- Yazı alanları (önizleme) ---------- */
const design = { id: null, loader: null, doc: null, page: null, base: null, task: null, k: 1, seq: 0 };
const FIELD_COLOR = { student: "#1479e8", principal: "#e04444" };
const FIELD_TITLE = { student: "Öğrenci Adı", principal: "Okul Müdürü Adı" };

function layoutFor(tplId, create = false) {
  if (!tplId) return {};
  if (create) return (S.settings.layouts[tplId] ??= {});
  return S.settings.layouts[tplId] || {};
}
const currentField = () => $("fieldSelect").value;

function sampleTexts() {
  let student = "Örnek Öğrenci Adı", principal = "Örnek Müdür Adı";
  const r = S.students && S.selectedRow >= 0 ? S.students.rows[S.selectedRow] : S.students?.rows[0];
  if (r && S.cols?.name && S.cols?.surname) {
    student = fullName(r) || student;
    const p = S.cols.school ? principalFor(r[S.cols.school]) : "";
    if (p) principal = p;
  }
  return { student, principal };
}

async function renderDesign() {
  const tpl = currentTemplate();
  $("stageEmpty").hidden = !!tpl; $("stageInner").hidden = !tpl;
  updateCoordInfo();
  if (!tpl) return;
  const seq = ++design.seq;
  if (design.id !== tpl.id) {
    design.task?.cancel();
    await design.loader?.destroy();
    design.loader = pdfjsLib.getDocument({ data: tpl.bytes.slice() });
    design.doc = await design.loader.promise;
    design.page = await design.doc.getPage(1);
    design.base = design.page.getViewport({ scale: 1 });
    design.id = tpl.id;
  }
  if (seq !== design.seq) return;
  const avail = Math.max(320, $("stage").clientWidth - 24);
  // Dikey (portre) şablonlar ekran yüksekliğini aşmasın
  const maxByHeight = window.innerHeight * 0.8 * (design.base.width / design.base.height);
  const cssW = Math.max(320, Math.min(avail, 1200, maxByHeight));
  design.k = cssW / design.base.width;
  const dpr = window.devicePixelRatio || 1;
  const vp = design.page.getViewport({ scale: design.k * dpr });
  const cv = $("pdfCanvas");
  design.task?.cancel();
  cv.width = Math.floor(vp.width); cv.height = Math.floor(vp.height);
  const cssH = design.base.height * design.k;
  for (const c of [cv, $("overlay")]) { c.style.width = cssW + "px"; c.style.height = cssH + "px"; }
  const task = design.page.render({ canvasContext: cv.getContext("2d"), viewport: vp });
  design.task = task;
  try { await task.promise; }
  catch (e) { if (e?.name === "RenderingCancelledException") return; throw e; }
  drawOverlay();
}

function drawOverlay() {
  const tpl = currentTemplate();
  const ov = $("overlay");
  if (!tpl || !design.base || design.id !== tpl.id) return;
  const dpr = window.devicePixelRatio || 1;
  const cssW = design.base.width * design.k, cssH = design.base.height * design.k;
  ov.width = Math.floor(cssW * dpr); ov.height = Math.floor(cssH * dpr);
  const ctx = ov.getContext("2d");
  ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
  ctx.clearRect(0, 0, cssW, cssH);

  if (S.settings.view.grid) {
    for (let i = 1; i < 10; i++) {
      const x = (cssW * i) / 10, y = (cssH * i) / 10, center = i === 5;
      ctx.strokeStyle = center ? "#f0a000" : "rgba(115,128,150,.85)";
      ctx.lineWidth = center ? 2 : 1;
      ctx.setLineDash(center ? [] : [3, 5]);
      ctx.beginPath(); ctx.moveTo(x, 0); ctx.lineTo(x, cssH); ctx.moveTo(0, y); ctx.lineTo(cssW, y); ctx.stroke();
    }
    ctx.setLineDash([]);
  }

  const layout = layoutFor(tpl.id);
  const samples = sampleTexts();
  const st = S.settings.style, vw = S.settings.view;
  const family = S.fonts.family(st.fontId);
  const k = design.k;
  for (const field of ["student", "principal"]) {
    const pos = layout[field];
    if (!pos) continue;
    const sx = pos.x * k, sy = pos.y * k;
    if (vw.showSample) {
      const base = field === "student" ? st.studentSize : st.principalSize;
      let size = base * k;
      ctx.font = `${size}px "${family}", sans-serif`;
      let w = ctx.measureText(samples[field]).width;
      const maxW = st.maxWidth * k;
      if (maxW > 0 && w > maxW) { size *= maxW / w; ctx.font = `${size}px "${family}", sans-serif`; }
      ctx.fillStyle = field === "student" ? vw.studentColor : vw.principalColor;
      ctx.textAlign = "center"; ctx.textBaseline = "alphabetic";
      ctx.fillText(samples[field], sx, sy + (CAP_RATIO * size) / 2);
    }
    const color = FIELD_COLOR[field], r = 7;
    ctx.lineWidth = 3; ctx.strokeStyle = "#fff"; ctx.beginPath(); ctx.arc(sx, sy, r, 0, 7); ctx.stroke();
    ctx.lineWidth = 2; ctx.strokeStyle = color; ctx.beginPath(); ctx.arc(sx, sy, r, 0, 7); ctx.stroke();
    ctx.beginPath(); ctx.moveTo(sx - 13, sy); ctx.lineTo(sx + 13, sy); ctx.moveTo(sx, sy - 13); ctx.lineTo(sx, sy + 13); ctx.stroke();
    ctx.font = "bold 12px 'Segoe UI', sans-serif"; ctx.textAlign = "left"; ctx.fillStyle = color;
    ctx.lineWidth = 3; ctx.strokeStyle = "rgba(255,255,255,.9)";
    ctx.strokeText(FIELD_TITLE[field], sx + 12, sy - 12); ctx.fillText(FIELD_TITLE[field], sx + 12, sy - 12);
  }
}

function updateCoordInfo() {
  const tpl = currentTemplate();
  const field = currentField();
  const pos = tpl ? layoutFor(tpl.id)[field] : null;
  $("coordInfo").textContent = pos
    ? `${FIELD_TITLE[field]}: X=${pos.x} · Y=${pos.y} punto`
    : `${FIELD_TITLE[field]}: Konum belirlenmedi; PDF üzerinde tıklayın.`;
  $("posX").value = pos ? pos.x : "";
  $("posY").value = pos ? pos.y : "";
}

function setPosition(x, y, save = true) {
  const tpl = currentTemplate();
  if (!tpl || !design.base) return;
  x = Math.min(Math.max(x, 0), design.base.width);
  y = Math.min(Math.max(y, 0), design.base.height);
  layoutFor(tpl.id, true)[currentField()] = { x: Math.round(x * 100) / 100, y: Math.round(y * 100) / 100 };
  updateCoordInfo(); drawOverlay();
  if (save) { persist(); renderPlan(); }
}

function bindOverlay() {
  const ov = $("overlay");
  let dragging = false;
  const toPt = (e) => {
    const r = ov.getBoundingClientRect();
    return [((e.clientX - r.left) / r.width) * design.base.width, ((e.clientY - r.top) / r.height) * design.base.height];
  };
  ov.addEventListener("pointerdown", (e) => {
    if (!design.base) return;
    dragging = true; ov.setPointerCapture(e.pointerId);
    setPosition(...toPt(e), false);
  });
  ov.addEventListener("pointermove", (e) => { if (dragging) setPosition(...toPt(e), false); });
  const end = () => { if (dragging) { dragging = false; persist(); renderPlan(); } };
  ov.addEventListener("pointerup", end);
  ov.addEventListener("pointercancel", end);
}

function bindDesignControls() {
  const st = S.settings.style, vw = S.settings.view;
  $("sizeStudent").value = st.studentSize;
  $("sizePrincipal").value = st.principalSize;
  $("maxWidth").value = st.maxWidth;
  $("colorStudent").value = vw.studentColor;
  $("colorPrincipal").value = vw.principalColor;
  $("gridToggle").checked = !!vw.grid;
  $("sampleToggle").checked = !!vw.showSample;

  const num = (id, apply) => $(id).addEventListener("input", () => {
    const v = parseFloat($(id).value);
    if (Number.isFinite(v) && v >= 0) { apply(v); persist(); drawOverlay(); }
  });
  num("sizeStudent", (v) => { if (v > 0) st.studentSize = v; });
  num("sizePrincipal", (v) => { if (v > 0) st.principalSize = v; });
  num("maxWidth", (v) => { st.maxWidth = v; });
  $("colorStudent").addEventListener("input", (e) => { vw.studentColor = e.target.value; persist(); drawOverlay(); });
  $("colorPrincipal").addEventListener("input", (e) => { vw.principalColor = e.target.value; persist(); drawOverlay(); });
  $("gridToggle").addEventListener("change", (e) => { vw.grid = e.target.checked; persist(); drawOverlay(); });
  $("sampleToggle").addEventListener("change", (e) => { vw.showSample = e.target.checked; persist(); drawOverlay(); });
  $("fieldSelect").addEventListener("change", updateCoordInfo);
  const manual = () => {
    const x = parseFloat($("posX").value), y = parseFloat($("posY").value);
    if (Number.isFinite(x) && Number.isFinite(y)) setPosition(x, y);
  };
  $("posX").addEventListener("change", manual);
  $("posY").addEventListener("change", manual);
  $("btnClearField").addEventListener("click", () => {
    const tpl = currentTemplate();
    if (!tpl) return;
    delete layoutFor(tpl.id, true)[currentField()];
    persist(); updateCoordInfo(); drawOverlay(); renderPlan();
  });
  $("tplSelect").addEventListener("change", (e) => {
    S.settings.currentTemplateId = e.target.value; persist();
    refreshTemplateUi(); renderDesign(); renderPlan();
  });
  $("btnRemoveTpl").addEventListener("click", removeCurrentTemplate);
  $("btnFont").addEventListener("click", openFontPicker);
}

/* ---------- Yazı tipi seçici ---------- */
function updateFontPreview() {
  const id = S.settings.style.fontId;
  const item = S.fonts.get(id);
  $("fontPreview").style.fontFamily = `"${S.fonts.family(id)}", sans-serif`;
  $("btnFont").textContent = (item ? item.label : "Yazı Tipi Seç") + " ▾";
}

async function openFontPicker() {
  let selected = S.settings.style.fontId;
  const list = el("div", { class: "fontlist" });
  const sample = el("div", { class: "sample-box" }, "AaBb ÇçĞğİıÖöŞşÜü 123 — İstanbul'da güzel bir gün.");
  const refresh = () => {
    list.innerHTML = "";
    for (const f of S.fonts.items) {
      if (!f.ready) continue;
      const row = el("div", { class: f.id === selected ? "sel" : "", style: { fontFamily: `"${f.family}", sans-serif` } },
        el("span", {}, f.label), f.user ? el("small", {}, "kendi yazı tipim") : null);
      row.addEventListener("click", () => { selected = f.id; refresh(); });
      row.addEventListener("dblclick", () => { selected = f.id; dlgCloseOk(); });
      list.append(row);
    }
    sample.style.fontFamily = `"${S.fonts.family(selected)}", sans-serif`;
  };
  let dlgCloseOk = () => {};
  const upload = el("input", { type: "file", accept: ".ttf,.otf", hidden: true });
  const upBtn = el("button", { onclick: () => upload.click() }, "＋ Kendi yazı tipimi yükle (.ttf)");
  upload.addEventListener("change", async () => {
    try {
      for (const f of upload.files) { const it = await S.fonts.addUserFont(f); selected = it.id; }
      refresh();
    } catch (e) { toast(e.message, true); }
    upload.value = "";
  });
  refresh();
  const hasLocal = "queryLocalFonts" in window;
  const localBtn = el("button", {
    disabled: !hasLocal, title: hasLocal ? "" : "Bu özellik Chrome ve Edge tarayıcılarında çalışır",
    onclick: async () => { const added = await pickLocalFonts(); if (added) { selected = added; refresh(); } },
  }, "＋ Bilgisayarımdaki yazı tiplerinden ekle");
  const body = [
    el("p", { class: "muted" }, "Yazı tipleri kendi karakter biçimleriyle gösterilir. Tüm hazır yazı tipleri Türkçe karakterleri destekler."),
    list, sample,
    el("div", { class: "row" }, localBtn, upBtn, upload),
    hasLocal ? null : el("p", { class: "muted" }, "Bilgisayardaki yazı tiplerini listelemek için Chrome veya Edge kullanın; diğer tarayıcılarda .ttf dosyasını elle yükleyebilirsiniz."),
  ];
  const p = modal({ title: "Yazı tipi seçin", body, buttons: [{ label: "İptal", value: null }, { label: "Seç", value: true, primary: true }] });
  dlgCloseOk = () => list.closest("dialog")?.querySelector(".dlg-foot .primary")?.click();
  if (!(await p)) return;
  S.settings.style.fontId = selected;
  persist(); updateFontPreview(); drawOverlay();
}

// Chrome/Edge "yerel yazı tipi erişimi": kullanıcının kendi bilgisayarındaki yazı tiplerinden seçim
async function pickLocalFonts() {
  let all;
  try { all = await window.queryLocalFonts(); }
  catch (e) { toast("Yazı tiplerine erişim izni verilmedi: " + (e.message || e), true); return null; }
  all = all.filter((f) => f.fullName).sort((a, b) => a.fullName.localeCompare(b.fullName, "tr"));
  const search = el("input", { type: "search", placeholder: "Ara… (ör. Arial, Times, Calibri)", style: { width: "100%" } });
  const list = el("div", { class: "checklist" });
  const checked = new Set();
  const draw = () => {
    const q = foldTr(search.value);
    list.innerHTML = "";
    const shown = all.filter((f) => !q || foldTr(f.fullName).includes(q)).slice(0, 200);
    for (const f of shown) {
      const cb = el("input", { type: "checkbox" });
      cb.checked = checked.has(f);
      cb.addEventListener("change", () => (cb.checked ? checked.add(f) : checked.delete(f)));
      list.append(el("label", { style: { fontFamily: `"${f.family}"` } }, cb, f.fullName));
    }
    if (!shown.length) list.append(el("p", { class: "muted" }, "Eşleşen yazı tipi yok."));
  };
  search.addEventListener("input", draw); draw();
  const ok = await modal({
    title: "Bilgisayarınızdaki yazı tipleri",
    body: [el("p", { class: "muted" }, `${all.length} yazı tipi bulundu. Eklemek istediklerinizi işaretleyin (yalnızca .ttf/TrueType olanlar eklenebilir). Eklenen yazı tipleri yalnızca bu tarayıcıda saklanır.`), search, list],
    buttons: [{ label: "İptal", value: null }, { label: "Ekle", value: true, primary: true, validate: () => {
      if (!checked.size) { toast("En az bir yazı tipi işaretleyin.", true); return false; }
    } }],
  });
  if (!ok) return null;
  let last = null; const errs = [];
  for (const f of checked) {
    try {
      if (S.fonts.hasUserLabel(f.fullName)) { last = S.fonts.items.find((x) => x.label === f.fullName + " (yüklenen)").id; continue; }
      const bytes = new Uint8Array(await (await f.blob()).arrayBuffer());
      last = (await S.fonts.addFontBytes(bytes, f.fullName)).id;
    } catch (e) { errs.push(`${f.fullName}: ${e.message}`); }
  }
  if (errs.length) toast(errs.slice(0, 3).join("\n"), true);
  return last;
}

/* ---------- Seviye – şablon eşleştirme ---------- */
function mapRows() {
  const rows = [];
  for (const [level, ids] of Object.entries(S.settings.levelMap).sort((a, b) => a[0].localeCompare(b[0], "tr", { numeric: true }))) {
    for (const id of ids || []) rows.push({ level, id });
  }
  return rows;
}
function renderMap() {
  const t = $("mapTable");
  t.innerHTML = "";
  t.append(el("thead", {}, el("tr", {}, el("th", {}, "Seviye"), el("th", {}, "PDF Şablonu"))));
  const tb = el("tbody");
  for (const r of mapRows()) {
    const tpl = tplById(r.id);
    const sel = S.selectedMap && S.selectedMap.level === r.level && S.selectedMap.id === r.id;
    const tr = el("tr", { class: sel ? "sel" : "" },
      el("td", {}, r.level), el("td", {}, tpl ? tpl.name : "⚠ Şablon bulunamadı (yeniden eşleştirin)"));
    tr.addEventListener("click", () => {
      S.selectedMap = r;
      tb.querySelectorAll("tr.sel").forEach((x) => x.classList.remove("sel"));
      tr.classList.add("sel");
    });
    tb.append(tr);
  }
  t.append(tb);
  $("noMap")?.remove();
  if (!tb.children.length) t.after(el("p", { class: "muted", id: "noMap" }, "Henüz eşleştirme yok."));
}

function levelCounts() {
  const m = new Map();
  if (S.students && S.cols?.level) for (const r of S.students.rows) { const l = r[S.cols.level]; if (l) m.set(l, (m.get(l) || 0) + 1); }
  return [...m.entries()].sort((a, b) => a[0].localeCompare(b[0], "tr", { numeric: true }));
}

async function addMapping() {
  if (!S.students || !S.cols?.level) return toast("Seviyeleri listeden seçebilmek için önce Excel dosyasını yükleyin.", true);
  const levels = levelCounts();
  if (!levels.length) return toast("Excel'de seviye bilgisi bulunamadı.", true);
  const boxes = levels.map(([lv, n]) => ({ lv, cb: el("input", { type: "checkbox" }), label: `${lv}  (${n} öğrenci)` }));
  const list = el("div", { class: "checklist" }, boxes.map((b) => el("label", {}, b.cb, b.label)));
  const select = el("select", { style: { width: "100%" } });
  const fill = (selId) => {
    select.innerHTML = "";
    for (const t of S.templates) select.append(el("option", { value: t.id }, t.name));
    if (selId) select.value = selId; else if (S.settings.currentTemplateId) select.value = S.settings.currentTemplateId;
  };
  fill();
  const file = el("input", { type: "file", accept: "application/pdf,.pdf", hidden: true });
  file.addEventListener("change", async () => {
    try { const t = await addTemplateFile(file.files[0]); fill(t.id); refreshTemplateUi(); }
    catch (e) { toast(e.message, true); }
    file.value = "";
  });
  const body = [
    el("p", {}, "Seçtiğiniz PDF şablonu hangi seviyelerde kullanılsın? Birden fazla seviye seçebilirsiniz."),
    list,
    el("p", {}, "PDF şablonu:"), select,
    el("div", { class: "row" }, el("button", { onclick: () => file.click() }, "＋ Yeni PDF şablonu yükle"), file),
  ];
  const ok = await modal({
    title: "PDF şablonunu seviyelere ata", body,
    buttons: [{ label: "İptal", value: null }, { label: "Ekle", value: true, primary: true, validate: () => {
      if (!boxes.some((b) => b.cb.checked)) { toast("En az bir seviye seçmelisiniz.", true); return false; }
      if (!select.value) { toast("Önce bir PDF şablonu seçin veya yükleyin.", true); return false; }
    } }],
  });
  if (!ok) return;
  let added = 0;
  const chosen = boxes.filter((b) => b.cb.checked);
  for (const b of chosen) {
    const arr = (S.settings.levelMap[b.lv] ||= []);
    if (!arr.includes(select.value)) { arr.push(select.value); added++; }
  }
  persist(); renderMap(); renderPlan();
  setStatus(`Şablon ${chosen.length} seviyeye atandı; ${added} yeni eşleştirme eklendi.`);
}

function deleteMapping() {
  const m = S.selectedMap;
  if (!m) return toast("Önce silmek istediğiniz seviye-şablon satırını seçin.", true);
  S.settings.levelMap[m.level] = (S.settings.levelMap[m.level] || []).filter((id) => id !== m.id);
  if (!S.settings.levelMap[m.level].length) delete S.settings.levelMap[m.level];
  S.selectedMap = null;
  persist(); renderMap(); renderPlan();
}
async function clearMappings() {
  if (!mapRows().length) return toast("Silinecek bir eşleştirme bulunmuyor.");
  const ok = await modal({
    title: "Tüm eşleştirmeleri sil",
    body: el("p", {}, "Bütün seviye-şablon eşleştirmeleri silinecek. Devam edilsin mi?"),
    buttons: [{ label: "İptal", value: null }, { label: "Sil", value: true, primary: true }],
  });
  if (!ok) return;
  S.settings.levelMap = {}; S.selectedMap = null;
  persist(); renderMap(); renderPlan();
}
function openMappedTemplate() {
  const m = S.selectedMap;
  if (!m) return toast("Önce açmak istediğiniz eşleştirme satırını seçin.", true);
  if (!tplById(m.id)) return toast("Şablon bulunamadı. Eşleştirmeyi yeniden yapın.", true);
  S.settings.currentTemplateId = m.id; persist();
  refreshTemplateUi(); switchTab("design");
  setStatus(`${m.level} seviyesi için seçilen şablon yazı alanlarında açıldı.`);
}

/* ---------- Üretim planı ---------- */
function templateIdsForLevel(level) {
  const key = normalizeLevelKey(level);
  const ids = [];
  let usable = false;
  for (const [ml, arr] of Object.entries(S.settings.levelMap)) {
    const a = (arr || []).filter(Boolean);
    if (a.length) usable = true;
    if (normalizeLevelKey(ml) === key) ids.push(...a);
  }
  const uniq = [...new Set(ids)];
  if (uniq.length) {
    for (const id of uniq) if (!tplById(id)) throw new Error(`'${level}' seviyesi için eşleştirilen şablon kitaplıkta yok. Eşleştirmeyi yeniden yapın.`);
    return uniq;
  }
  if (!usable) { const cur = currentTemplate(); return cur ? [cur.id] : []; }
  return [];
}

function computeGroups() {
  const groups = new Map();
  const skipped = new Set();
  let emptyRows = 0;
  const errors = [];
  if (!S.students || missingCols().length) return { groups, skipped, emptyRows, errors };
  for (const row of S.students.rows) {
    const school = row[S.cols.school], level = row[S.cols.level];
    if (!school || !level || !fullName(row)) { emptyRows++; continue; }
    let ids;
    try { ids = templateIdsForLevel(level); } catch (e) { errors.push(e.message); continue; }
    if (!ids.length) { skipped.add(level); continue; }
    for (const id of ids) {
      // '4. sınıf' ile '4.' aynı seviyedir: tek PDF'te birleşir
      const key = [school, normalizeLevelKey(level), id].join("\u0000");
      if (!groups.has(key)) groups.set(key, { school, level, id, rows: [] });
      groups.get(key).rows.push(row);
    }
  }
  return { groups, skipped, emptyRows, errors: [...new Set(errors)] };
}

function renderPlan() {
  const box = $("plan");
  box.innerHTML = "";
  const add = (txt, cls = "") => box.append(el("p", { class: cls }, txt));
  if (!S.students) return add("Önce Excel listesini yükleyin.", "muted");
  const miss = missingCols();
  if (miss.length) return add("Excel'de gerekli sütunlar bulunamadı: " + miss.join(", "), "warn");
  if (!S.templates.length) return add("Önce en az bir PDF şablonu ekleyin.", "muted");
  const { groups, skipped, emptyRows, errors } = computeGroups();
  const certs = [...groups.values()].reduce((n, g) => n + g.rows.length, 0);
  add(`${S.students.rows.length} öğrenci kaydından ${certs} sertifika üretilecek (${groups.size} PDF dosyası).`);
  const noPos = new Set();
  for (const g of groups.values()) if (!layoutFor(g.id).student) noPos.add(tplById(g.id)?.name || g.id);
  if (noPos.size) add("Öğrenci Adı konumu belirlenmemiş şablonlar (bunlar atlanır): " + [...noPos].join(", "), "warn");
  if (skipped.size) add("Şablon eşleştirilmediği için atlanacak seviyeler: " + [...skipped].join(", "), "warn");
  if (emptyRows) add(`${emptyRows} kayıtta ad, okul veya seviye boş olduğu için atlanacak.`, "warn");
  for (const e of errors) add(e, "warn");
}

/* ---------- Üretim ---------- */
async function getRunConfig() {
  if (!S.students) throw new Error("Önce Excel listesi yükleyin.");
  const miss = missingCols();
  if (miss.length) throw new Error("Excel'de gerekli sütunlar bulunamadı: " + miss.join(", "));
  if (!S.templates.length) throw new Error("Önce bir PDF şablonu ekleyin.");
  const st = S.settings.style;
  if (!(st.studentSize > 0) || !(st.principalSize > 0)) throw new Error("Punto değerleri geçerli bir sayı olmalıdır.");
  if (!S.fonts.get(st.fontId)?.ready) throw new Error("Lütfen PDF için bir yazı tipi seçin.");
  const fontBytes = await S.fonts.getBytes(st.fontId);
  return {
    fontBytes,
    style: { studentSize: st.studentSize, principalSize: st.principalSize, maxWidth: st.maxWidth },
    colors: { student: S.settings.view.studentColor, principal: S.settings.view.principalColor },
  };
}

function setBusy(b) {
  S.busy = b;
  $("btnTest").disabled = b; $("btnAll").disabled = b;
}
function setProgress(done, total, label) {
  $("progress").max = Math.max(total, 1); $("progress").value = done;
  $("progressLabel").textContent = label ?? `${done} / ${total} sertifika`;
}

async function createTest() {
  if (S.busy) return;
  setBusy(true);
  try {
    const cfg = await getRunConfig();
    const row = S.selectedRow >= 0 ? S.students.rows[S.selectedRow] : S.students.rows[0];
    if (!row) throw new Error("Excel listesinde test edilecek öğrenci bulunamadı.");
    const level = row[S.cols.level];
    if (!level) throw new Error("Seçili öğrencinin seviye bilgisi boş.");
    const ids = templateIdsForLevel(level);
    if (!ids.length) {
      const mapped = Object.keys(S.settings.levelMap).join(", ") || "Hiç eşleştirme yok";
      throw new Error(`Öğrencinin Excel'deki seviyesi: '${level}'. Bu seviye için kullanılabilir bir PDF şablonu bulunamadı. Kayıtlı eşleştirme seviyeleri: ${mapped}. Seviye-Şablon Eşleştirme sekmesinde bu seviyeye PDF atayın.`);
    }
    let tplId = ids[0];
    if (ids.length > 1) {
      const sel = el("select", { style: { width: "100%" } }, ids.map((id) => el("option", { value: id }, tplById(id).name)));
      const ok = await modal({ title: "Test şablonunu seçin", body: [el("p", {}, `${level} seviyesi için test sertifikasında kullanılacak şablon:`), sel],
        buttons: [{ label: "İptal", value: null }, { label: "Devam", value: true, primary: true }] });
      if (!ok) return;
      tplId = sel.value;
    }
    const tpl = tplById(tplId);
    const layout = layoutFor(tpl.id);
    if (!layout.student) throw new Error(`'${tpl.name}' şablonunda Öğrenci Adı konumu ayarlanmamış. Şablonu Yazı Alanları sekmesinde açıp konumu belirleyin.`);
    setProgress(0, 1, "Test sertifikası hazırlanıyor…");
    const bytes = await buildPdf({
      templateBytes: tpl.bytes, fontBytes: cfg.fontBytes, layout, style: cfg.style, colors: cfg.colors,
      items: [{ student: fullName(row), principal: principalFor(row[S.cols.school]) }],
    });
    const blob = new Blob([bytes], { type: "application/pdf" });
    const fname = `TEST - ${cleanFilename(fullName(row))} - ${cleanFilename(tplStem(tpl))}.pdf`;
    if (S.testUrl) URL.revokeObjectURL(S.testUrl);
    S.testUrl = URL.createObjectURL(blob);
    const info = $("outputInfo");
    info.innerHTML = "";
    info.append(`Test sertifikası oluşturuldu: ${fname}  `, el("a", { href: S.testUrl, download: fname }, "İndir"));
    const frame = $("testFrame"); frame.src = S.testUrl; frame.hidden = false;
    setProgress(1, 1, "Test sertifikası hazır");
    setStatus("Test sertifikası oluşturuldu.");
  } catch (e) {
    $("progressLabel").textContent = "Test oluşturulamadı";
    toast(e.message, true);
  } finally { setBusy(false); }
}

async function generateAll() {
  if (S.busy) return;
  setBusy(true);
  $("testFrame").hidden = true;
  try {
    const cfg = await getRunConfig();
    const { groups, skipped, emptyRows, errors: planErrors } = computeGroups();
    if (!groups.size) {
      throw new Error("Sertifika üretilecek eşleştirilmiş seviye bulunamadı. Atlanan seviyeler: " + ([...skipped].join(", ") || "uygun kayıt bulunamadı"));
    }
    const total = [...groups.values()].reduce((n, g) => n + g.rows.length, 0);
    let done = 0, made = 0;
    const errors = [...planErrors];
    const zip = new JSZip();
    const used = new Set();
    setProgress(0, total);
    for (const g of groups.values()) {
      const tpl = tplById(g.id);
      const layout = layoutFor(g.id);
      const label = `${g.school} / ${g.level} / ${tplStem(tpl)}`;
      if (!layout.student) {
        errors.push(`${label}: Şablonda Öğrenci Adı konumu ayarlanmamış.`);
        done += g.rows.length; setProgress(done, total); continue;
      }
      try {
        const base = done;
        const bytes = await buildPdf({
          templateBytes: tpl.bytes, fontBytes: cfg.fontBytes, layout, style: cfg.style, colors: cfg.colors,
          items: g.rows.map((r) => ({ student: fullName(r), principal: principalFor(g.school) })),
          onItem: async (i) => { if (i % 10 === 0) { setProgress(base + i, total); await nextFrame(); } },
        });
        let path = `${cleanFilename(g.school) || "Okul"}/${cleanFilename(tplStem(tpl))} (${cleanFilename(levelFilename(g.level))}).pdf`;
        for (let n = 2; used.has(path.toLowerCase()); n++) path = path.replace(/( \(\d+\))?\.pdf$/, ` (${n}).pdf`);
        used.add(path.toLowerCase());
        zip.file(path, bytes);
        made += g.rows.length;
      } catch (e) { errors.push(`${label}: ${e.message}`); }
      done += g.rows.length; setProgress(done, total); await nextFrame();
    }
    if (!made) throw new Error("Hiç sertifika üretilemedi.\n" + errors.slice(0, 10).join("\n"));
    $("progressLabel").textContent = "ZIP dosyası hazırlanıyor…";
    const blob = await zip.generateAsync({ type: "blob", compression: "STORE" });
    const day = new Date().toISOString().slice(0, 10);
    const fname = `Sertifikalar_${day}.zip`;
    if (S.zipUrl) URL.revokeObjectURL(S.zipUrl);
    S.zipUrl = URL.createObjectURL(blob);
    downloadBlob(blob, fname);
    let summary = `${made} sertifika oluşturuldu. ${groups.size} okul-seviye-şablon PDF grubu.`;
    if (skipped.size) summary += `\nAtlanan seviyeler (şablon eşleştirilmedi): ${[...skipped].join(", ")}`;
    if (emptyRows) summary += `\nAd, okul veya seviyesi boş olduğu için atlanan kayıt: ${emptyRows}`;
    if (errors.length) summary += "\n\nUyarılar / hatalar:\n" + errors.slice(0, 10).join("\n");
    const info = $("outputInfo");
    info.innerHTML = "";
    info.append(summary + "\n", el("a", { href: S.zipUrl, download: fname }, `${fname} dosyasını tekrar indir`));
    $("progressLabel").textContent = `Tamamlandı: ${done} / ${total}`;
    setStatus(`${made} sertifika oluşturuldu.`);
  } catch (e) {
    $("progressLabel").textContent = "İşlem tamamlanamadı";
    toast(e.message, true);
  } finally { setBusy(false); }
}

/* ---------- Yedekleme ---------- */
async function exportBackup() {
  try {
    const fontsOut = [];
    for (const f of S.fonts.items) if (f.user) fontsOut.push({ id: f.id, label: f.label.replace(/ \(yüklenen\)$/, ""), b64: bytesToBase64(await S.fonts.getBytes(f.id)) });
    const data = {
      app: "sertifika-web", version: 1, settings: S.settings,
      templates: S.templates.map((t) => ({ id: t.id, name: t.name, b64: bytesToBase64(t.bytes) })),
      fonts: fontsOut,
    };
    downloadBlob(new Blob([JSON.stringify(data)], { type: "application/json" }), `sertifika-yedek_${new Date().toISOString().slice(0, 10)}.json`);
  } catch (e) { toast("Yedek alınamadı: " + e.message, true); }
}
async function importBackup(file) {
  try {
    const data = JSON.parse(await file.text());
    if (data.app !== "sertifika-web") throw new Error("Bu dosya bir sertifika yedeği değil.");
    const ok = await modal({ title: "Yedekten yükle", body: el("p", {}, "Mevcut ayarlar, eşleştirmeler ve şablonlar yedekteki verilerle değiştirilecek. Devam edilsin mi?"),
      buttons: [{ label: "İptal", value: null }, { label: "Yükle", value: true, primary: true }] });
    if (!ok) return;
    for (const t of await idbAll("templates")) await idbDelete("templates", t.id);
    for (const f of await idbAll("fonts")) await idbDelete("fonts", f.id);
    for (const t of data.templates || []) await idbPut("templates", { id: t.id, name: t.name, bytes: base64ToBytes(t.b64) });
    for (const f of data.fonts || []) await idbPut("fonts", { id: f.id, label: f.label, bytes: base64ToBytes(f.b64) });
    saveSettings({ ...loadSettings(), ...data.settings });
    location.reload();
  } catch (e) { toast("Yedek yüklenemedi: " + e.message, true); }
}

/* ---------- Sekmeler ve başlangıç ---------- */
function switchTab(name) {
  document.querySelectorAll(".tab").forEach((b) => b.classList.toggle("active", b.dataset.tab === name));
  document.querySelectorAll(".panel").forEach((p) => p.classList.toggle("active", p.id === "tab-" + name));
  if (name === "design") renderDesign();
  if (name === "output") renderPlan();
}

function bindUi() {
  document.querySelectorAll(".tab").forEach((b) => b.addEventListener("click", () => switchTab(b.dataset.tab)));
  $("btnExcel").addEventListener("click", () => $("fileExcel").click());
  $("fileExcel").addEventListener("change", async (e) => { if (e.target.files[0]) await loadExcelFile(e.target.files[0]); e.target.value = ""; });
  $("btnPdf").addEventListener("click", () => $("filePdf").click());
  $("filePdf").addEventListener("change", async (e) => { if (e.target.files.length) await onPdfPicked([...e.target.files]); e.target.value = ""; });
  $("filePdf").multiple = true;
  $("btnEditPrincipal").addEventListener("click", editPrincipal);
  $("btnResetPrincipal").addEventListener("click", resetPrincipal);
  $("btnAddMap").addEventListener("click", addMapping);
  $("btnDelMap").addEventListener("click", deleteMapping);
  $("btnOpenMap").addEventListener("click", openMappedTemplate);
  $("btnClearMap").addEventListener("click", clearMappings);
  $("btnTest").addEventListener("click", createTest);
  $("btnAll").addEventListener("click", generateAll);
  $("btnExport").addEventListener("click", exportBackup);
  $("btnImport").addEventListener("click", () => $("fileBackup").click());
  $("fileBackup").addEventListener("change", (e) => { if (e.target.files[0]) importBackup(e.target.files[0]); e.target.value = ""; });
  let rt;
  window.addEventListener("resize", () => {
    clearTimeout(rt);
    rt = setTimeout(() => { if ($("tab-design").classList.contains("active")) renderDesign(); }, 150);
  });
  bindOverlay(); bindDesignControls();
}

async function init() {
  bindUi();
  await S.fonts.init();
  if (!S.fonts.items.some((f) => f.ready)) {
    toast("Yazı tipleri yüklenemedi. Uygulamayı dosyadan değil, bir web adresinden (ör. GitHub Pages) açın.", true);
  }
  if (!S.fonts.get(S.settings.style.fontId)?.ready) {
    S.settings.style.fontId = S.fonts.get("carlito")?.ready ? "carlito" : (S.fonts.items.find((f) => f.ready)?.id || "");
  }
  try { S.templates = await idbAll("templates"); }
  catch { toast("Tarayıcı depolaması kullanılamıyor; şablonlar kalıcı olarak saklanamayacak.", true); }
  if (!tplById(S.settings.currentTemplateId)) S.settings.currentTemplateId = S.templates[0]?.id || "";
  updateFontPreview(); refreshTemplateUi(); renderData(); renderPrincipals(); renderMap(); renderPlan(); updateCoordInfo();
  window.__app = S; // hata ayıklama için
}
init();
