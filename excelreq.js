/* Excel 版「配布物依頼書」（.xlsm / .xlsx）を読み取る。AI は使わず、ファイルの中身から直接読む。
 *  - 日付      : C4 のセル（例「2026年 12月 3日号」）
 *  - スポンサー: C3 のセル
 *  - 配布グループNo: チェックボックス（フォームコントロール）の ON/OFF。番号は各チェックボックスの文字、
 *                    ON/OFF はリンク先セル（TRUE/FALSE）
 *  - サイズ・戸建/集合…: 「円/楕円」の図形が重なっている位置から判定
 */
const ExcelRequest = (() => {
  const EMU = 9525; // 1px
  const dec = (u8) => new TextDecoder("utf-8").decode(u8);
  const toHalfDigits = (s) => String(s ?? "").replace(/[０-９]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xfee0));

  /* ---- 最小限の zip 読み取り（ブラウザ標準の DecompressionStream を使う） ---- */
  async function unzip(buf) {
    const dv = new DataView(buf);
    const u8 = new Uint8Array(buf);
    let eocd = -1;
    for (let i = u8.length - 22; i >= Math.max(0, u8.length - 66000); i--) {
      if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
    }
    if (eocd < 0) throw new Error("Excelファイルとして読めません");
    const count = dv.getUint16(eocd + 10, true);
    let p = dv.getUint32(eocd + 16, true);
    const entries = {};
    for (let n = 0; n < count; n++) {
      if (dv.getUint32(p, true) !== 0x02014b50) break;
      const method = dv.getUint16(p + 10, true);
      const csize = dv.getUint32(p + 20, true);
      const nameLen = dv.getUint16(p + 28, true);
      const extraLen = dv.getUint16(p + 30, true);
      const cmtLen = dv.getUint16(p + 32, true);
      const lho = dv.getUint32(p + 42, true);
      const name = dec(u8.subarray(p + 46, p + 46 + nameLen));
      entries[name] = { method, csize, lho };
      p += 46 + nameLen + extraLen + cmtLen;
    }
    return {
      names: () => Object.keys(entries),
      has: (name) => name in entries,
      async read(name) {
        const e = entries[name];
        if (!e) return null;
        const nl = dv.getUint16(e.lho + 26, true), el = dv.getUint16(e.lho + 28, true);
        const start = e.lho + 30 + nl + el;
        const data = u8.subarray(start, start + e.csize);
        if (e.method === 0) return data;
        const ds = new DecompressionStream("deflate-raw");
        const out = new Response(new Blob([data]).stream().pipeThrough(ds));
        return new Uint8Array(await out.arrayBuffer());
      },
    };
  }

  /* ---- セルの位置計算（図形の位置からセルを特定する） ---- */
  function makeGrid(ws) {
    const cols = ws["!cols"] || [], rows = ws["!rows"] || [];
    const colW = (i) => Math.round((cols[i]?.wpx ?? 64)) * EMU;
    const rowH = (i) => Math.round((rows[i]?.hpx ?? 20)) * EMU;
    const colStart = [0], rowStart = [0];
    for (let i = 0; i < 200; i++) colStart.push(colStart[i] + colW(i));
    for (let i = 0; i < 200; i++) rowStart.push(rowStart[i] + rowH(i));
    return { colStart, rowStart };
  }
  const posX = (g, col, off) => g.colStart[col] + off;
  const posY = (g, row, off) => g.rowStart[row] + off;

  function cellRect(g, ws, c, r) {
    // 結合セルなら結合範囲全体を返す
    for (const m of ws["!merges"] || []) {
      if (c >= m.s.c && c <= m.e.c && r >= m.s.r && r <= m.e.r) {
        return { x0: g.colStart[m.s.c], x1: g.colStart[m.e.c + 1], y0: g.rowStart[m.s.r], y1: g.rowStart[m.e.r + 1], c: m.s.c, r: m.s.r };
      }
    }
    return { x0: g.colStart[c], x1: g.colStart[c + 1], y0: g.rowStart[r], y1: g.rowStart[r + 1], c, r };
  }

  function ovalCenters(drawingXml, g) {
    const doc = new DOMParser().parseFromString(drawingXml, "application/xml");
    const out = [];
    const anchors = [...doc.getElementsByTagNameNS("*", "twoCellAnchor"), ...doc.getElementsByTagNameNS("*", "oneCellAnchor")];
    for (const a of anchors) {
      const geom = a.getElementsByTagNameNS("*", "prstGeom")[0];
      if (!geom || geom.getAttribute("prst") !== "ellipse") continue;
      const num = (el, tag) => Number(el.getElementsByTagNameNS("*", tag)[0]?.textContent || 0);
      const from = a.getElementsByTagNameNS("*", "from")[0];
      const x0 = posX(g, num(from, "col"), num(from, "colOff")), y0 = posY(g, num(from, "row"), num(from, "rowOff"));
      let x1, y1;
      const to = a.getElementsByTagNameNS("*", "to")[0];
      if (to) { x1 = posX(g, num(to, "col"), num(to, "colOff")); y1 = posY(g, num(to, "row"), num(to, "rowOff")); }
      else {
        const ext = a.getElementsByTagNameNS("*", "ext")[0];
        x1 = x0 + Number(ext?.getAttribute("cx") || 0); y1 = y0 + Number(ext?.getAttribute("cy") || 0);
      }
      out.push({ cx: (x0 + x1) / 2, cy: (y0 + y1) / 2 });
    }
    return out;
  }

  const cellText = (ws, addr) => {
    const c = ws[addr];
    return c && c.v != null ? String(c.v).replace(/[\s　]+/g, " ").trim() : "";
  };
  const A1 = (c, r) => XLSX.utils.encode_cell({ c, r });

  /* ---- 本体 ---- */
  async function parse(buf) {
    const warnings = [];
    const wb = XLSX.read(buf, { type: "array" });
    const ws = wb.Sheets[wb.SheetNames[0]];
    if (!ws) throw new Error("シートが見つかりません");
    const result = { month: null, day: null, sponsor: "", size: "", distribution: "指定なし", group_numbers: [], remarks: "", proceed_note: "", warnings };

    // 日付
    const dateText = toHalfDigits(cellText(ws, "C4"));
    const m = dateText.match(/(\d{1,2})\s*月\s*(\d{1,2})\s*日/);
    if (m) { result.month = Number(m[1]); result.day = Number(m[2]); }
    else warnings.push("配布日（月・日）が入力されていません");

    // スポンサー
    result.sponsor = cellText(ws, "C3");

    // 備考（B36）・プロシード使用欄（B37）。書き込みは改行を残して読む
    const rawText = (addr) => (ws[addr] && ws[addr].v != null ? String(ws[addr].v).replace(/\r/g, "").trim() : "");
    result.remarks = rawText("B36");
    result.proceed_note = rawText("B37");
    if (!result.sponsor) warnings.push("スポンサー名が入力されていません");

    let zip;
    try { zip = await unzip(buf); } catch { throw new Error("Excelファイルとして読めません（.xlsm または .xlsx で保存してください）"); }

    // 配布グループNo（チェックボックス）
    const vmlName = zip.names().find((n) => /^xl\/drawings\/vmlDrawing\d*\.vml$/.test(n));
    if (!vmlName) {
      warnings.push("チェックボックスが見つかりません（マクロ付きの元の様式を使ってください）");
    } else {
      const vml = dec(await zip.read(vmlName));
      const groups = new Set();
      for (const sh of vml.match(/<v:shape [\s\S]*?<\/v:shape>/g) || []) {
        if (!/ObjectType="Checkbox"/.test(sh)) continue;
        const link = (sh.match(/<x:FmlaLink>([^<]*)</) || [])[1];
        const box = (sh.match(/<v:textbox[\s\S]*?<\/v:textbox>/) || [""])[0];
        const caption = toHalfDigits(box.replace(/<[^>]+>/g, "")).replace(/\s+/g, "");
        if (!link || !/^\d{2,4}$/.test(caption)) continue;
        const v = ws[link.replace(/\$/g, "")]?.v;
        const checked = v === true || v === 1 || /^true$/i.test(String(v));
        if (checked) groups.add(Number(caption));
      }
      result.group_numbers = [...groups].sort((a, b) => a - b);
      if (!result.group_numbers.length) warnings.push("チェックの入った配布グループNoがありません");
    }

    // サイズ・配布の種類（円/楕円の位置から判定）
    const drawName = zip.names().find((n) => /^xl\/drawings\/drawing\d*\.xml$/.test(n));
    if (drawName) {
      const g = makeGrid(ws);
      const ovals = ovalCenters(dec(await zip.read(drawName)), g);
      // 4行目（0始まりで3）のうち L〜P 列 = 「戸建・集合・リビング同配・飛出折込」
      const distRect = cellRect(g, ws, 11, 3);
      for (const o of ovals) {
        if (o.cx >= distRect.x0 && o.cx <= distRect.x1 && o.cy >= distRect.y0 - 8 * EMU && o.cy <= distRect.y1 + 8 * EMU) {
          const pos = ((o.cx - distRect.x0) / (distRect.x1 - distRect.x0)) * 18; // 全18文字
          result.distribution = pos < 2.5 ? "戸建" : pos < 5.5 ? "集合" : pos < 13.5 ? "リビング同配" : "飛出折込";
          continue;
        }
        // サイズ欄: C5:K7（0始まりで列2〜10・行4〜6）のどのセルに重なっているか
        for (let r = 4; r <= 6 && !result.size; r++) {
          for (let c = 2; c <= 10; c++) {
            const rect = cellRect(g, ws, c, r);
            if (o.cx >= rect.x0 && o.cx < rect.x1 && o.cy >= rect.y0 && o.cy < rect.y1) {
              const t = cellText(ws, A1(rect.c, rect.r));
              if (t && !/^マグネット/.test(t)) result.size = t.replace(/[\s　]+/g, "");
              break;
            }
          }
        }
      }
      if (!result.size) warnings.push("サイズに丸（楕円）が見つかりません。サイズを入力してください");
    }
    return result;
  }

  return { parse };
})();
