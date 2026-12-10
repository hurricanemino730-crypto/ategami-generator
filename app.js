// 個別仕分け 宛紙メーカー
// 依頼書（PDF/画像）＋ 配布テーブル（xlsx）→ リーダーごとの宛紙（B5）

const MODEL = "claude-opus-5-5";
const LS_TABLE = "ategami.table.v2";
const LS_PW = "ategami.tablePw";
const LS_KEY = "ategami.apiKey";

// 配車情報がない宛紙の最下部に入れる連絡先
const CONTACT_LINES = [
  "連絡先",
  "㈱ヒガシ２１　　075-661-1208",
  "京都ﾘﾋﾞﾝｸﾞ新聞社ﾎﾟｽﾃｨﾝｸﾞｻｰﾋﾞｽ部　075-241-2122",
];

const $ = (id) => document.getElementById(id);
const state = {
  table: null,          // { name, rows: [{type, ban, group, leader, area, count, car}] }
  req: null,            // { name, mime, base64 }
  selectedGroups: new Set(),
  selectedTypes: new Set(),
};

if (window.pdfjsLib) {
  pdfjsLib.GlobalWorkerOptions.workerSrc =
    "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js";
}

/* ---------- helpers ---------- */
const toFull = (s) =>
  String(s ?? "").replace(/[A-Za-z0-9]/g, (c) => String.fromCharCode(c.charCodeAt(0) + 0xfee0));
const toHalf = (s) =>
  String(s ?? "").replace(/[Ａ-Ｚａ-ｚ０-９]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xfee0));
const clean = (v) => (v === null || v === undefined ? "" : String(v).trim());
const esc = (s) =>
  String(s).replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const groupKey = (v) => toHalf(clean(v)).replace(/\s/g, "");
const groupSort = (a, b) => (parseFloat(a) || 0) - (parseFloat(b) || 0) || a.localeCompare(b);

function readAsArrayBuffer(file) {
  return new Promise((ok, ng) => {
    const r = new FileReader();
    r.onload = () => ok(r.result);
    r.onerror = () => ng(r.error);
    r.readAsArrayBuffer(file);
  });
}
function bufToBase64(buf) {
  const bytes = new Uint8Array(buf);
  let bin = "";
  for (let i = 0; i < bytes.length; i += 0x8000) {
    bin += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
  }
  return btoa(bin);
}

/* ---------- 配布テーブル ---------- */
function parseTable(workbook) {
  const ws = workbook.Sheets[workbook.SheetNames[0]];
  return parseAoa(XLSX.utils.sheet_to_json(ws, { header: 1, defval: null, raw: true }));
}

function parseAoa(aoa) {
  const hIdx = aoa.findIndex((r) => r && r.some((c) => /グループ/.test(clean(c))));
  if (hIdx < 0) throw new Error("見出し行（配布グループNo を含む行）が見つかりません");
  const header = aoa[hIdx].map((c) => clean(c).replace(/\s/g, ""));
  const find = (pred) => header.findIndex(pred);
  const col = {
    type: find((h) => h === "配布"),
    ban: find((h) => h === "版"),
    group: find((h) => /グループ/.test(h)),
    leader: find((h) => /リーダー/.test(h)),
    area: find((h) => /^地区/.test(h)),
    count: find((h) => /部数/.test(h)),
    car: find((h) => /配車|号車/.test(h)),
  };
  const missing = Object.entries(col).filter(([k, v]) => v < 0 && k !== "car").map(([k]) => k);
  if (missing.length) throw new Error("必要な列が見つかりません: " + missing.join(", "));
  const rows = [];
  for (const r of aoa.slice(hIdx + 1)) {
    if (!r) continue;
    const group = groupKey(r[col.group]);
    if (!group) continue;
    rows.push({
      type: clean(r[col.type]),
      ban: clean(r[col.ban]),
      group,
      leader: clean(r[col.leader]),
      area: clean(r[col.area]),
      count: clean(r[col.count]),
      car: col.car >= 0 ? clean(r[col.car]) : "",
    });
  }
  return rows;
}

async function loadTableFile(file) {
  try {
    const wb = XLSX.read(await readAsArrayBuffer(file), { type: "array" });
    const rows = parseTable(wb);
    // 手動で選んだ表はこの画面でだけ使う（組み込みの表は上書きしない）
    state.table = { name: file.name + "（今回だけ使用）", rows };
    $("unlockBox").hidden = true;
    onTableReady();
  } catch (e) {
    setStatus("tableStatus", "読み込みエラー: " + e.message, "err");
  }
}

/* 組み込みの表（table.enc.json）: 初回だけパスワードで復号し、以後はこのブラウザに保存 */
let builtinFile = null;

async function initBuiltinTable() {
  try {
    const res = await fetch("table.enc.json", { cache: "no-cache" });
    if (!res.ok) throw new Error(res.status);
    builtinFile = await res.json();
  } catch {
    setStatus("tableStatus", "組み込みの表を読み込めませんでした。下の「別の表ファイルを使う」から選んでください。", "err");
    return;
  }
  let cached = null;
  try { cached = JSON.parse(localStorage.getItem(LS_TABLE) || "null"); } catch { /* ignore */ }
  if (cached && cached.version === builtinFile.updated && Array.isArray(cached.rows)) {
    state.table = { name: cached.name, rows: cached.rows };
    return onTableReady();
  }
  const pw = localStorage.getItem(LS_PW);
  if (pw && (await unlockBuiltin(pw, true))) return;
  $("unlockBox").hidden = false;
  setStatus("tableStatus", cached ? "表が更新されました。パスワードを入力してください。" : "初回だけパスワードを入力してください。");
}

async function unlockBuiltin(pw, silent) {
  if (!builtinFile) return false;
  try {
    const payload = await TableCrypto.decrypt(builtinFile, pw);
    const rows = parseAoa(payload.aoa);
    state.table = { name: payload.name || builtinFile.name, rows };
    localStorage.setItem(LS_TABLE, JSON.stringify({ version: builtinFile.updated, ...state.table }));
    localStorage.setItem(LS_PW, pw);
    $("unlockBox").hidden = true;
    onTableReady();
    return true;
  } catch {
    if (!silent) setStatus("tableStatus", "パスワードが違います", "err");
    else localStorage.removeItem(LS_PW);
    return false;
  }
}

function onTableReady() {
  const { name, rows } = state.table;
  const groups = new Set(rows.map((r) => r.group));
  setStatus("tableStatus", `${name}：${rows.length} 行／グループ ${groups.size} 件`, "ok");
  $("tableDrop").classList.add("ok");

  const types = [...new Set(rows.map((r) => r.type).filter(Boolean))];
  if (!state.selectedTypes.size) {
    state.selectedTypes = new Set(types.includes("通常") ? ["通常"] : types);
  }
  renderTypes(types);
  renderGroups();
  updateButtons();
}

function renderTypes(types) {
  $("typeBox").innerHTML = types
    .map(
      (t) =>
        `<label class="typechip"><input type="checkbox" value="${esc(t)}" ${
          state.selectedTypes.has(t) ? "checked" : ""
        }> ${esc(t)}</label>`
    )
    .join("");
  $("typeBox").querySelectorAll("input").forEach((cb) =>
    cb.addEventListener("change", () => {
      cb.checked ? state.selectedTypes.add(cb.value) : state.selectedTypes.delete(cb.value);
    })
  );
}

function renderGroups() {
  if (!state.table) return;
  const counts = {};
  for (const r of state.table.rows) counts[r.group] = (counts[r.group] || 0) + 1;
  const groups = Object.keys(counts).sort(groupSort);
  const box = $("groupBox");
  box.innerHTML = groups
    .map(
      (g) =>
        `<label class="chip ${state.selectedGroups.has(g) ? "on" : ""}" data-g="${esc(g)}">${esc(g)}</label>`
    )
    .join("");
  box.querySelectorAll(".chip").forEach((chip) =>
    chip.addEventListener("click", () => {
      const g = chip.dataset.g;
      state.selectedGroups.has(g) ? state.selectedGroups.delete(g) : state.selectedGroups.add(g);
      chip.classList.toggle("on");
    })
  );
}

function setGroupsFromList(list) {
  const inTable = new Set(state.table ? state.table.rows.map((r) => r.group) : []);
  const keys = list.map(groupKey).filter(Boolean);
  state.selectedGroups = new Set(keys.filter((g) => inTable.has(g)));
  const unmatched = keys.filter((g) => !inTable.has(g));
  $("unmatched").textContent = unmatched.length
    ? `テーブルに無いため宛紙を作らないグループNo：${[...new Set(unmatched)].sort(groupSort).join(", ")}`
    : "";
  renderGroups();
}

/* ---------- 依頼書 ---------- */
async function loadRequestFile(file) {
  const buf = await readAsArrayBuffer(file);
  const mime = file.type || (file.name.toLowerCase().endsWith(".pdf") ? "application/pdf" : "image/jpeg");
  state.req = { name: file.name, mime, base64: bufToBase64(buf) };
  setStatus("reqStatus", file.name, "ok");
  $("reqDrop").classList.add("ok");
  updateButtons();
  renderRequestPreview(buf, mime);
}

async function renderRequestPreview(buf, mime) {
  const box = $("reqPreview");
  box.innerHTML = "";
  if (mime === "application/pdf") {
    if (!window.pdfjsLib) {
      box.textContent = "PDFプレビューを表示できません（pdf.js を読み込めませんでした）";
      return;
    }
    const pdf = await pdfjsLib.getDocument({ data: new Uint8Array(buf.slice(0)) }).promise;
    for (let p = 1; p <= Math.min(pdf.numPages, 3); p++) {
      const page = await pdf.getPage(p);
      const vp = page.getViewport({ scale: 2 });
      const canvas = document.createElement("canvas");
      canvas.width = vp.width;
      canvas.height = vp.height;
      await page.render({ canvasContext: canvas.getContext("2d"), viewport: vp }).promise;
      box.appendChild(canvas);
    }
  } else {
    const img = document.createElement("img");
    img.src = `data:${mime};base64,${state.req.base64}`;
    box.appendChild(img);
  }
}

const EXTRACT_SCHEMA = {
  type: "object",
  properties: {
    month: { type: "integer", description: "配布日の月" },
    day: { type: "integer", description: "配布日の日" },
    sponsor: { type: "string", description: "スポンサー名または広告主。末尾の「様」は除く" },
    size: { type: "string", description: "チラシのサイズ。例: B4, A4, A3。変形なら 'B4変' のように" },
    distribution: {
      type: "string",
      enum: ["戸建", "集合", "リビング同配", "飛出折込", "指定なし"],
      description: "配布日の欄の右にある「戸建・集合・リビング同配・飛出折込」のうち丸で囲まれたもの",
    },
    group_numbers: {
      type: "array",
      items: { type: "integer" },
      description: "配布グループNo欄で丸で囲まれている（チェックが入っている）番号すべて",
    },
  },
  required: ["month", "day", "sponsor", "size", "distribution", "group_numbers"],
  additionalProperties: false,
};

const EXTRACT_PROMPT = `これは京都の「配布物依頼書」のスキャンです。次の項目を読み取ってください。

- month / day: 「配布日」欄の日付（例: 2026年11月7日号 → 11, 7）
- sponsor: 「スポンサー名」または「広告主」欄の名前。末尾の「様」は除く
- size: 「折込種別」のチラシ欄で丸がついている、または「その他サイズ」に手書きで書かれて丸がついているサイズ（例: B4）。手書きの「B」は「D」に見えることがありますが、用紙サイズは A か B です
- distribution: 「戸建・集合・リビング同配・飛出折込」のうち丸で囲まれたもの。どれにも丸がなければ「指定なし」
- group_numbers: 「配布グループNo.」欄で、丸で囲まれている番号（☑ が付いている番号）をすべて。□ のままで丸のない番号は含めない。3桁の番号は行の先頭番号の続きになっているので、かすれて読みにくい場合は同じ行の前後の番号から推測してください

一つずつ丁寧に確認してください。`;

async function extractWithClaude() {
  const apiKey = localStorage.getItem(LS_KEY) || $("apiKey").value.trim();
  if (!apiKey) {
    setStatus("extractStatus", "APIキーを設定してください（「依頼書の自動読み取り設定」）", "err");
    document.querySelector(".settings").open = true;
    return;
  }
  const btn = $("extractBtn");
  btn.disabled = true;
  setStatus("extractStatus", "読み取り中…（30秒〜1分ほどかかります）");
  try {
    const { default: Anthropic } = await import("https://esm.sh/@anthropic-ai/sdk");
    const client = new Anthropic({ apiKey, dangerouslyAllowBrowser: true });
    const fileBlock =
      state.req.mime === "application/pdf"
        ? { type: "document", source: { type: "base64", media_type: "application/pdf", data: state.req.base64 } }
        : { type: "image", source: { type: "base64", media_type: state.req.mime, data: state.req.base64 } };
    const params = {
      model: MODEL,
      max_tokens: 16000,
      output_config: { effort: "high", format: { type: "json_schema", schema: EXTRACT_SCHEMA } },
      messages: [{ role: "user", content: [fileBlock, { type: "text", text: EXTRACT_PROMPT }] }],
    };
    let resp;
    try {
      // 安全機能で断られた場合に別モデルで自動再実行するサーバー側フォールバック
      resp = await client.beta.messages.create({
        ...params,
        betas: ["server-side-fallback-2026-07-01"],
        fallbacks: "default",
      });
    } catch (e) {
      if (e && e.status === 400) resp = await client.messages.create(params);
      else throw e;
    }
    if (resp.stop_reason === "refusal") throw new Error("読み取りを断られました。手入力してください。");
    const text = resp.content.find((b) => b.type === "text")?.text;
    if (!text) throw new Error("読み取り結果が空でした");
    applyExtraction(JSON.parse(text));
    setStatus("extractStatus", "読み取りました。右の依頼書と見比べて確認してください。", "ok");
  } catch (e) {
    const msg = e?.status === 401 ? "APIキーが正しくありません" : e?.message || String(e);
    setStatus("extractStatus", "エラー: " + msg, "err");
  } finally {
    btn.disabled = false;
    updateButtons();
  }
}

function applyExtraction(d) {
  if (d.month) $("month").value = d.month;
  if (d.day) $("day").value = d.day;
  if (d.sponsor) $("brand").value = d.sponsor.replace(/様\s*$/, "").trim();
  if (d.size) $("size").value = toHalf(d.size).toUpperCase().replace(/\s/g, "");
  const typeMap = { 戸建: "戸建", 集合: "集合" };
  const t = typeMap[d.distribution] || "通常";
  if (state.table && state.table.rows.some((r) => r.type === t)) {
    state.selectedTypes = new Set([t]);
    renderTypes([...new Set(state.table.rows.map((r) => r.type).filter(Boolean))]);
  }
  setGroupsFromList((d.group_numbers || []).map(String));
}

/* ---------- 宛紙 ---------- */
function buildSheets() {
  if (!state.table) return setStatus("buildStatus", "配布テーブルを読み込んでください", "err");
  const month = $("month").value, day = $("day").value;
  if (!month || !day) return setStatus("buildStatus", "日付を入力してください", "err");
  if (!state.selectedGroups.size) return setStatus("buildStatus", "配布グループNoを選んでください", "err");
  if (!state.selectedTypes.size) return setStatus("buildStatus", "配布（通常・集合・戸建）を選んでください", "err");

  const header = {
    date: toFull(`${month}月${day}日号`),
    brand: $("brand").value.trim().replace(/様\s*$/, ""),
    size: toFull($("size").value.trim()),
  };
  const rows = state.table.rows.filter(
    (r) => state.selectedGroups.has(r.group) && state.selectedTypes.has(r.type)
  );
  const html = rows.map((r) => sheetHTML(header, r)).join("");
  $("sheets").innerHTML = html;
  fitLines();
  $("printBtn").disabled = rows.length === 0;
  setStatus(
    "buildStatus",
    rows.length ? `${rows.length} 枚の宛紙を作成しました（下に表示）` : "該当する行がありません",
    rows.length ? "ok" : "err"
  );
  if (rows.length) $("sheets").scrollIntoView({ behavior: "smooth" });
}

function sheetHTML(h, r) {
  const bottom = r.car
    ? `<div class="l car">${esc(r.car)}</div>`
    : `<div class="contact">${CONTACT_LINES.map((l) => `<div class="l">${esc(l)}</div>`).join("")}</div>`;
  return `<section class="sheet">
    <div class="l date">${esc(h.date)}</div>
    <div class="l brand">${esc(h.brand)}</div>
    <div class="l kind">${esc(r.type)}　${esc(h.size)}</div>
    <div class="l ban">${esc(r.ban)}</div>
    <div class="l group"><span class="lab">グループ№：</span><span class="v">${esc(r.group)}</span></div>
    <div class="l leader">${esc(r.leader)}<span class="sama">様</span></div>
    <div class="l area"><span class="lab">地区：</span><span class="v">${esc(r.area)}</span></div>
    <div class="l count"><span class="lab">部数：</span><span class="v">${esc(r.count)}</span></div>
    ${bottom}
  </section>`;
}

// 長いリーダー名などが用紙からはみ出さないよう縮小
function fitLines() {
  document.querySelectorAll(".sheet").forEach((sheet) => {
    const max = sheet.clientWidth - 2 * (parseFloat(getComputedStyle(sheet).paddingLeft) || 0);
    sheet.querySelectorAll(".l").forEach((el) => {
      el.style.zoom = "";
      const w = el.scrollWidth;
      if (w <= max) return;
      if (el.classList.contains("leader") && max / w < 0.6) {
        // とても長い名前は縮小しすぎず2行に折り返す
        Object.assign(el.style, { whiteSpace: "normal", width: "100%", fontSize: "26pt" });
        return;
      }
      el.style.zoom = (max / w).toFixed(3);
    });
  });
}

/* ---------- UI ---------- */
function setStatus(id, text, kind) {
  const el = $(id);
  el.textContent = text;
  el.className = "muted" + (kind === "ok" ? " status-ok" : kind === "err" ? " status-err" : "");
}
function updateButtons() {
  $("extractBtn").disabled = !state.req;
}
function wireDrop(labelId, inputId, handler) {
  const label = $(labelId), input = $(inputId);
  input.addEventListener("change", () => input.files[0] && handler(input.files[0]));
  ["dragenter", "dragover"].forEach((ev) =>
    label.addEventListener(ev, (e) => { e.preventDefault(); label.classList.add("over"); })
  );
  ["dragleave", "drop"].forEach((ev) =>
    label.addEventListener(ev, (e) => { e.preventDefault(); label.classList.remove("over"); })
  );
  label.addEventListener("drop", (e) => e.dataTransfer.files[0] && handler(e.dataTransfer.files[0]));
}

wireDrop("tableDrop", "tableFile", loadTableFile);
wireDrop("reqDrop", "reqFile", loadRequestFile);
$("extractBtn").addEventListener("click", extractWithClaude);
$("buildBtn").addEventListener("click", buildSheets);
$("printBtn").addEventListener("click", () => window.print());
$("selAll").addEventListener("click", () => {
  if (!state.table) return;
  state.selectedGroups = new Set(state.table.rows.map((r) => r.group));
  renderGroups();
});
$("selNone").addEventListener("click", () => {
  state.selectedGroups.clear();
  renderGroups();
});
$("applyGroupInput").addEventListener("click", () => {
  const list = $("groupInput").value.split(/[\s,、，]+/).filter(Boolean);
  setGroupsFromList(list);
});
$("saveKey").addEventListener("click", () => {
  const v = $("apiKey").value.trim();
  if (v) localStorage.setItem(LS_KEY, v);
  $("apiKey").value = "";
  $("apiKey").placeholder = v ? "保存済み" : "sk-ant-...";
});
$("clearKey").addEventListener("click", () => {
  localStorage.removeItem(LS_KEY);
  $("apiKey").value = "";
  $("apiKey").placeholder = "sk-ant-...";
});
if (localStorage.getItem(LS_KEY)) $("apiKey").placeholder = "保存済み";

const doUnlock = () => unlockBuiltin($("tablePw").value.trim(), false);
$("unlockBtn").addEventListener("click", doUnlock);
$("tablePw").addEventListener("keydown", (e) => e.key === "Enter" && doUnlock());
$("forgetTable").addEventListener("click", () => {
  localStorage.removeItem(LS_TABLE);
  localStorage.removeItem(LS_PW);
  location.reload();
});
localStorage.removeItem("ategami.table.v1"); // 旧版のキャッシュ
initBuiltinTable();
