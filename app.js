// 個別仕分け 宛紙メーカー
// 依頼書（PDF/画像）＋ 配布テーブル（xlsx）→ リーダーごとの宛紙（B5）

const MODEL = "claude-opus-5-5";
const LS_KEY = "ategami.apiKey"; // Claude のキー（従来の名前のまま）
const LS_OPENAI_KEY = "ategami.openaiKey";
const LS_OPENAI_MODEL = "ategami.openaiModel";
const LS_PROVIDER = "ategami.provider";
const DEFAULT_OPENAI_MODEL = "gpt-5";
const PROXY_URL = (window.ATEGAMI_PROXY_URL || "").trim();
const provider = () => PROXY_URL ? "proxy" :  (localStorage.getItem(LS_PROVIDER) === "openai" ? "openai" : "claude");
const keyName = () => (provider() === "openai" ? LS_OPENAI_KEY : LS_KEY);
const openaiModel = () => cleanKey($("openaiModel")?.value) || localStorage.getItem(LS_OPENAI_MODEL) || DEFAULT_OPENAI_MODEL;
const providerLabel = () => (provider() === "proxy" ? "読み取りサーバー" : provider() === "openai" ? "OpenAI API（api.openai.com）" : "Claude API（api.anthropic.com）");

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
    // 表は保存せず、この画面でだけ使う（個人名を含むため）
    state.table = { name: file.name, rows };
    onTableReady();
  } catch (e) {
    setStatus("tableStatus", "読み込みエラー: " + e.message, "err");
  }
}


function onTableReady() {
  const { name, rows } = state.table;
  const pending = state.lastExtraction; // 依頼書を先に読み込んでいた場合は、表に合わせて選び直す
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
  if (pending) applyExtraction(pending);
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
["noteRemarks", "noteProceed"].forEach((id) => $(id).addEventListener("input", renderNotes));

async function loadRequestFile(file) {
  const isPdf = file.type === "application/pdf" || /\.pdf$/i.test(file.name);
  const isExcel = /\.(xlsm|xlsx|xls)$/i.test(file.name);
  try {
    if (isExcel) {
      // Excel 版の依頼書は AI を使わず、ファイルから直接読み取る
      state.req = null;
      setStatus("reqStatus", "Excelを読み取り中…");
      const d = await ExcelRequest.parse(await readAsArrayBuffer(file));
      applyExtraction(d);
      const found = [
        d.month && d.day ? `${d.month}月${d.day}日号` : null,
        d.sponsor || null,
        d.size || null,
        `グループ ${d.group_numbers.length} 件`,
      ].filter(Boolean).join(" ／ ");
      setStatus("reqStatus", `${file.name}（Excelから読み取りました）`, "ok");
      setStatus("extractStatus", d.warnings.length ? "読み取りました。確認してください: " + d.warnings.join(" ／ ") : `読み取りました: ${found}。内容を確認してください。`, d.warnings.length ? "" : "ok");
      if (d.remarks || d.proceed_note) setStatus("extractStatus", $("extractStatus").textContent + " ／ ⚠ 備考・プロシード使用欄に書き込みがあります", "");
      $("reqPreview").innerHTML = `<p class="muted">Excelファイルから直接読み取りました（AIは使っていません）。<br>${esc(found)}</p>`;
    } else if (isPdf) {
      const buf = await readAsArrayBuffer(file);
      state.req = { name: file.name, mime: "application/pdf", base64: bufToBase64(buf) };
      setStatus("reqStatus", file.name, "ok");
      renderRequestPreview(buf, "application/pdf");
    } else {
      // 写真（HEIC など）は API が受け付ける JPEG に変換し、大きすぎない解像度に縮小する
      setStatus("reqStatus", "画像を変換中…");
      const blob = await imageToJpeg(file);
      state.req = { name: file.name, mime: "image/jpeg", base64: bufToBase64(await blob.arrayBuffer()) };
      setStatus("reqStatus", `${file.name}（JPEGに変換・${Math.round(blob.size / 1024)}KB）`, "ok");
      renderRequestPreview(null, "image/jpeg");
    }
    $("reqDrop").classList.add("ok");
  } catch (e) {
    state.req = null;
    setStatus("reqStatus", "読み込めませんでした: " + (e?.message || e), "err");
  }
  updateButtons();
}

const MAX_IMAGE_EDGE = 2400;
const isHeic = (file) => /hei[cf]/i.test(file.type) || /\.hei[cf]$/i.test(file.name);

async function decodeImage(file) {
  try {
    return await createImageBitmap(file); // Safari などは HEIC もそのまま読める
  } catch (e) {
    if (!isHeic(file)) throw new Error("画像として読み込めません");
  }
  // Chrome などは HEIC を読めないので変換ライブラリを使う（必要なときだけ読み込む）
  if (!window.heic2any) {
    await new Promise((ok, ng) => {
      const s = document.createElement("script");
      s.src = "https://cdn.jsdelivr.net/npm/heic2any@0.0.4/dist/heic2any.min.js";
      s.onload = ok;
      s.onerror = () => ng(new Error("HEIC変換ライブラリを読み込めませんでした"));
      document.head.appendChild(s);
    });
  }
  const out = await heic2any({ blob: file, toType: "image/jpeg", quality: 0.92 });
  return createImageBitmap(Array.isArray(out) ? out[0] : out);
}

async function imageToJpeg(file) {
  const bmp = await decodeImage(file);
  const scale = Math.min(1, MAX_IMAGE_EDGE / Math.max(bmp.width, bmp.height));
  const canvas = document.createElement("canvas");
  canvas.width = Math.round(bmp.width * scale);
  canvas.height = Math.round(bmp.height * scale);
  const ctx = canvas.getContext("2d");
  ctx.fillStyle = "#fff";
  ctx.fillRect(0, 0, canvas.width, canvas.height);
  ctx.drawImage(bmp, 0, 0, canvas.width, canvas.height);
  return new Promise((ok, ng) =>
    canvas.toBlob((b) => (b ? ok(b) : ng(new Error("JPEGに変換できませんでした"))), "image/jpeg", 0.9)
  );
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
    remarks: {
      type: "string",
      description: "「備考」欄の手書き・印字の文字を、見えるとおりそのまま書き写したもの。書き込みがなければ空文字",
    },
    proceed_note: {
      type: "string",
      description: "「プロシード使用欄」（左端の縦書き見出し）の手書き・印字の文字を、見えるとおりそのまま書き写したもの。書き込みがなければ空文字",
    },
  },
  required: ["month", "day", "sponsor", "size", "distribution", "group_numbers", "remarks", "proceed_note"],
  additionalProperties: false,
};

const EXTRACT_PROMPT = `これは京都の「配布物依頼書」のスキャンです。次の項目を読み取ってください。

- month / day: 「配布日」欄の日付（例: 2026年11月7日号 → 11, 7）
- sponsor: 「スポンサー名」または「広告主」欄の名前。末尾の「様」は除く
- size: 「折込種別」のチラシ欄で丸がついている、または「その他サイズ」に手書きで書かれて丸がついているサイズ（例: B4）。手書きの「B」は「D」に見えることがありますが、用紙サイズは A か B です
- distribution: 「戸建・集合・リビング同配・飛出折込」のうち丸で囲まれたもの。どれにも丸がなければ「指定なし」
- group_numbers: 「配布グループNo.」欄で、丸で囲まれている番号（☑ が付いている番号）をすべて。□ のままで丸のない番号は含めない。3桁の番号は行の先頭番号の続きになっているので、かすれて読みにくい場合は同じ行の前後の番号から推測してください

- remarks: 下部の「備考」欄に書かれている文字（手書きを含む）を、見えるとおりそのまま書き写す。「済」などの確認印・スタンプは含めない。何も書かれていなければ空文字
- proceed_note: 一番下の「プロシード使用欄」（縦書きの見出し）に書かれている文字（手書きを含む）を、見えるとおりそのまま書き写す。改行は改行のまま。何も書かれていなければ空文字
  ※備考とプロシード使用欄には「○○で調整」「No.420は600部、他は全数」などの重要な指示が書かれることがあります。数字や番号を読み落とさないでください。

一つずつ丁寧に確認してください。`;

async function extractFromRequest() {
  const apiKey = PROXY_URL ? "proxy" : cleanKey(localStorage.getItem(keyName()) || $("apiKey").value);
  if (!apiKey) {
    setStatus("extractStatus", "APIキーを設定してください（「依頼書の自動読み取り設定」）", "err");
    document.querySelector(".settings").open = true;
    return;
  }
  const btn = $("extractBtn");
  btn.disabled = true;
  const started = Date.now();
  const tick = () =>
    setStatus("extractStatus", `読み取り中… ${Math.round((Date.now() - started) / 1000)}秒（1〜2分ほどかかります）`);
  tick();
  const timer = setInterval(tick, 1000);
  const Anthropic = null;
  try {
    const text = provider() === "proxy" ? await extractOpenAI(null) : provider() === "openai" ? await extractOpenAI(apiKey) : await extractClaude(apiKey);
    if (!text) throw new Error("読み取り結果が空でした");
    applyExtraction(JSON.parse(text));
    setStatus("extractStatus", "読み取りました。右の依頼書と見比べて確認してください。" + ((state.lastExtraction && (state.lastExtraction.remarks || state.lastExtraction.proceed_note)) ? " ⚠ 備考・プロシード使用欄に書き込みがあります" : ""), "ok");
  } catch (e) {
    console.error(e);
    setStatus("extractStatus", `エラー（${Math.round((Date.now() - started) / 1000)}秒後）: ` + explainError(e, Anthropic), "err");
  } finally {
    clearInterval(timer);
    btn.disabled = false;
    updateButtons();
  }
}

async function extractClaude(apiKey) {
  const fileBlock =
    state.req.mime === "application/pdf"
      ? { type: "document", source: { type: "base64", media_type: "application/pdf", data: state.req.base64 } }
      : { type: "image", source: { type: "base64", media_type: state.req.mime, data: state.req.base64 } };
  const params = {
    model: MODEL,
    max_tokens: 8000,
    output_config: { effort: "high", format: { type: "json_schema", schema: EXTRACT_SCHEMA } },
    messages: [{ role: "user", content: [fileBlock, { type: "text", text: EXTRACT_PROMPT }] }],
  };
  let resp;
  try {
    // 安全機能で断られた場合に別モデルで自動再実行するサーバー側フォールバック（beta）
    resp = await rawMessages(apiKey, { ...params, fallbacks: "default" }, "server-side-fallback-2026-07-01");
  } catch (e) {
    if ((e?.status === 400 && /fallback/i.test(e.message || "")) || e instanceof TypeError) {
      // beta 機能が使えない／止められる環境では通常の送り方でやり直す
      console.warn("retrying without beta", e);
      resp = await rawMessages(apiKey, params);
    } else throw e;
  }
  if (resp.stop_reason === "refusal") throw new Error("読み取りを断られました。手入力してください。");
  return resp.content.find((b) => b.type === "text")?.text;
}

async function extractOpenAI(apiKey) {
  const fileBlock =
    state.req.mime === "application/pdf"
      ? { type: "file", file: { filename: state.req.name || "request.pdf", file_data: `data:application/pdf;base64,${state.req.base64}` } }
      : { type: "image_url", image_url: { url: `data:${state.req.mime};base64,${state.req.base64}`, detail: "high" } };
  const resp = await openaiChat(apiKey, {
    model: openaiModel(),
    messages: [{ role: "user", content: [fileBlock, { type: "text", text: EXTRACT_PROMPT }] }],
    response_format: { type: "json_schema", json_schema: { name: "request_form", strict: true, schema: EXTRACT_SCHEMA } },
  });
  const msg = resp.choices?.[0]?.message;
  if (msg?.refusal) throw new Error("読み取りを断られました。手入力してください。");
  return msg?.content;
}

// SDK を使わず Chat Completions API を直接呼ぶ
async function openaiChat(apiKey, body) {
  // 中継サーバー経由のときはキーもモデル名も送らない（サーバー側で付ける）
  const viaProxy = provider() === "proxy";
  const res = await fetch(viaProxy ? PROXY_URL : "https://api.openai.com/v1/chat/completions", {
    method: "POST",
    headers: viaProxy ? { "content-type": "application/json" } : { "content-type": "application/json", authorization: `Bearer ${apiKey}` },
    body: JSON.stringify(viaProxy ? { messages: body.messages, response_format: body.response_format } : body),
  });
  const data = await res.json().catch(() => ({}));
  if (!res.ok) {
    const err = new Error(data?.error?.message || `HTTP ${res.status}`);
    err.status = res.status;
    throw err;
  }
  return data;
}

// コピー時に紛れ込む空白・改行・全角文字などを取り除く
const cleanKey = (s) => String(s || "").replace(/[^\x21-\x7e]/g, "");

function explainError(e, Anthropic) {
  const status = e?.status;
  const detail = e?.error?.error?.message || e?.message || String(e);
  if (e instanceof TypeError || (Anthropic && e instanceof Anthropic.APIConnectionError)) {
    const cause = e.cause ? `${e.cause.name || ""} ${e.cause.message || ""}`.trim() : `${e.name}: ${e.message}`;
    return (
      providerLabel() + "に接続できませんでした。" +
      "Wi-Fi などのネットワーク、広告ブロックなどのブラウザ拡張機能、会社のセキュリティ設定で止められていないか確認し、もう一度お試しください。" +
      (provider() === "openai" ? "【GPTの場合】APIキーが間違っているときも、同じ表示になることがあります。キーとモデル名を確認してください。" : "") +
      (cause ? `（詳細: ${cause}）` : "")
    );
  }
  if (status === 401) return "APIキーが正しくありません。設定欄で入れ直してください。";
  if (status === 404 && provider() === "openai") return "モデル名が見つからないか、このキーでは使えません。設定欄のモデル名を確認してください: " + detail;
  if (status === 403) return "このAPIキーでは利用できません: " + detail;
  if (status === 413) return "ファイルが大きすぎます。ページ数の少ないPDFか、小さい画像にしてください。";
  if (status === 429) return "利用上限に達しました。少し待ってからお試しください（" + detail + "）";
  if (status === 529 || status === 503) return "API が混み合っています。少し待ってからお試しください。";
  if (status === 400) return "依頼書を送れませんでした: " + detail;
  if (/ISO-8859-1/.test(detail)) return "APIキーに使えない文字が含まれています。設定欄で入れ直してください。";
  return detail;
}

// SDK を使わず、必要最小限のヘッダーで Messages API を呼ぶ
async function rawMessages(apiKey, body, beta) {
  const headers = {
    "content-type": "application/json",
    "x-api-key": apiKey,
    "anthropic-version": "2023-06-01",
    "anthropic-dangerous-direct-browser-access": "true",
  };
  if (beta) headers["anthropic-beta"] = beta;
  const res = await fetch("https://api.anthropic.com/v1/messages", { method: "POST", headers, body: JSON.stringify(body) });
  const data = await res.json().catch(() => ({}));
  if (!res.ok) {
    const err = new Error(data?.error?.message || `HTTP ${res.status}`);
    err.status = res.status;
    throw err;
  }
  return data;
}

async function testConnection() {
  const apiKey = PROXY_URL ? "proxy" : cleanKey(localStorage.getItem(keyName()) || $("apiKey").value);
  const out = $("extractStatus");
  const lines = [];
  const show = (cls) => { setStatus("extractStatus", lines.join(" ／ ")); if (cls) out.className = "muted " + cls; };
  try {
    const t = Date.now();
    await fetch(provider() === "proxy" ? PROXY_URL : provider() === "openai" ? "https://api.openai.com/" : "https://api.anthropic.com/", { mode: "no-cors", cache: "no-store" });
    lines.push(`① 通信OK（${Date.now() - t}ms）`);
  } catch {
    lines.push("① 通信NG: " + providerLabel() + " に接続できません");
    return show("status-err");
  }
  show();
  if (!apiKey) { lines.push("APIキー未設定"); return show("status-err"); }
  const tries =
    provider() === "proxy" || provider() === "openai"
      ? [["② API呼び出し", () => openaiChat(apiKey, { model: openaiModel(), messages: [{ role: "user", content: "OKとだけ答えて" }] })]]
      : [
          ["② 最小ヘッダー", () => rawMessages(apiKey, { model: MODEL, max_tokens: 16, messages: [{ role: "user", content: "OKとだけ答えて" }] })],
          ["③ betaヘッダー付き", () => rawMessages(apiKey, { model: MODEL, max_tokens: 16, messages: [{ role: "user", content: "OKとだけ答えて" }] }, "server-side-fallback-2026-07-01")],
        ];
  let allOk = true;
  for (const [label, fn] of tries) {
    try {
      const t = Date.now();
      await fn();
      lines.push(`${label} OK（${Date.now() - t}ms）`);
    } catch (e) {
      allOk = false;
      const why = e instanceof TypeError ? "ブラウザに止められました" + (provider() === "openai" ? "（キーの間違いでも同じ表示になります）" : "（TypeError）") : explainError(e, null);
      lines.push(`${label} NG: ${why}`);
    }
    show();
  }
  show(allOk ? "status-ok" : "status-err");
}

function renderNotes() {
  const a = $("noteRemarks").value.trim(), b = $("noteProceed").value.trim();
  const has = !!(a || b);
  $("notesPanel").classList.toggle("has", has);
  $("notesPanel").classList.toggle("empty", !has);
  $("notesHint").textContent = has
    ? "書き込みがあります。宛紙の内容（部数など）に影響する指示でないか、必ず確認してください。読み間違いは直接修正できます。"
    : state.notesLoaded ? "備考・プロシード使用欄への書き込みはありません。" : "依頼書を読み込むと、ここに書き込みを表示します。読み間違いがあれば直接修正できます。";
  const banner = $("notesBanner");
  banner.hidden = !has;
  banner.textContent = has
    ? "⚠ 依頼書に書き込みがあります\n" + (a ? `【備考】${a}\n` : "") + (b ? `【プロシード使用欄】${b}` : "")
    : "";
}

function applyExtraction(d) {
  state.lastExtraction = d;
  state.notesLoaded = true;
  $("noteRemarks").value = (d.remarks || "").trim();
  $("noteProceed").value = (d.proceed_note || "").trim();
  renderNotes();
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
$("extractBtn").addEventListener("click", extractFromRequest);
$("testBtn").addEventListener("click", testConnection);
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
function refreshProviderUI() {
  if (PROXY_URL) { document.querySelector(".settings").hidden = true; return; }
  const openai = provider() === "openai";
  $("provider").value = provider();
  $("openaiModelRow").hidden = !openai;
  $("openaiModel").value = localStorage.getItem(LS_OPENAI_MODEL) || DEFAULT_OPENAI_MODEL;
  $("apiKey").value = "";
  $("apiKey").placeholder = localStorage.getItem(keyName()) ? "保存済み" : openai ? "sk-..." : "sk-ant-...";
  $("keyHelp").textContent = openai
    ? "OpenAI（GPT）のAPIキーを使います。キーはこのブラウザ内（localStorage）にだけ保存され、OpenAI の API 以外には送信されません。"
    : "Claude のAPIキーを使います。キーはこのブラウザ内（localStorage）にだけ保存され、Anthropic の API 以外には送信されません。";
}
$("provider").addEventListener("change", () => {
  localStorage.setItem(LS_PROVIDER, $("provider").value);
  refreshProviderUI();
});
$("openaiModel").addEventListener("change", () => {
  const v = cleanKey($("openaiModel").value);
  if (v) localStorage.setItem(LS_OPENAI_MODEL, v);
  else localStorage.removeItem(LS_OPENAI_MODEL);
});
$("saveKey").addEventListener("click", () => {
  const v = cleanKey($("apiKey").value);
  if (v) localStorage.setItem(keyName(), v);
  refreshProviderUI();
});
$("clearKey").addEventListener("click", () => {
  localStorage.removeItem(keyName());
  refreshProviderUI();
});
refreshProviderUI();

// 旧版のキャッシュを掃除
for (const k of ["ategami.table.v1", "ategami.table.v2", "ategami.tablePw"]) localStorage.removeItem(k);
