(() => {
  // public/ex-core.js
  var COLS = [["idx", "編號"], ["gb", "全球快遞編號"], ["date", "日期"], ["maker", "製表人"], ["owner", "叫件負責人"], ["no", "託運單號"], ["type", "叫件類別"], ["person", "收件/取件人"], ["kol", "藝人/KOL"], ["addr", "收件/取件地址"], ["caseNo", "案號"], ["client", "客戶"], ["item", "物件"], ["price", "價格"], ["actual", "實際金額"]];
  var X = (s) => String(s).replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g, "").replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" })[c]);
  var U = (s) => s.replace(/&(?:#x([0-9a-f]+)|#(\d+)|(\w+));/gi, (a, h, n, k) => h ? String.fromCodePoint(parseInt(h, 16)) : n ? String.fromCodePoint(+n) : { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" }[k] ?? a);
  var attr = (t, k) => {
    const m = t.match(new RegExp(`(?:^|\\s)${k}="([^"]*)"`));
    return m ? U(m[1]) : null;
  };
  var texts = (x) => [...x.replace(/<rPh[\s\S]*?<\/rPh>/g, "").matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)].map((m) => U(m[1])).join("");
  var cn = (s) => [...s].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
  var cl = (n) => {
    let s = "";
    while (n) {
      s = String.fromCharCode(65 + (n - 1) % 26) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  };
  var iso = (n, d1904) => new Date(Math.round((Math.floor(n) - (d1904 ? 24107 : 25569)) * 864e5)).toISOString().slice(0, 10);
  var serial = (s, d1904) => Date.parse(s + "T00:00:00Z") / 864e5 + (d1904 ? 24107 : 25569);
  var norm = (s) => String(s).replace(/\s/g, "").replace("／", "/");
  var today = () => /* @__PURE__ */ new Date();
  function toDate(v, d1904) {
    v = String(v).trim();
    if (!v) return "";
    if (/^\d+(\.\d+)?$/.test(v) && +v > 2e4 && +v < 8e4) return iso(+v, d1904);
    let m = v.match(/^(\d{4})[\/\-.年](\d{1,2})[\/\-.月](\d{1,2})日?/), y;
    if (m) y = m[1];
    else {
      m = v.match(/^(\d{1,2})[\/月](\d{1,2})日?$/);
      if (!m) return "";
      const t = today();
      y = t.getFullYear() - (+m[1] > t.getMonth() + 3 ? 1 : 0);
      m = [0, y, m[1], m[2]];
    }
    return `${y}-${String(m[2]).padStart(2, "0")}-${String(m[3]).padStart(2, "0")}`;
  }
  var rowRe = () => /<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g;
  var cellRe = () => /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
  function parse(get) {
    const wb = get("xl/workbook.xml");
    if (!wb) throw Error("不是 .xlsx 檔");
    const rel = Object.fromEntries([...get("xl/_rels/workbook.xml.rels").matchAll(/<Relationship\b[^>]*>/g)].map((m) => [attr(m[0], "Id"), attr(m[0], "Target")]));
    const sst = [...get("xl/sharedStrings.xml").matchAll(/<si\b[^>]*?(?:\/>|>([\s\S]*?)<\/si>)/g)].map((m) => texts(m[1] || "")), d1904 = /date1904="(1|true)"/.test(wb);
    const book = { d1904, sst, sheets: [] };
    for (const m of wb.matchAll(/<sheet\b[^>]*>/g)) {
      const t = rel[attr(m[0], "r:id")];
      if (!t || !/worksheets/.test(t)) continue;
      const path = t.startsWith("/") ? t.slice(1) : "xl/" + t, xml = get(path), grid = [];
      let last = 0;
      for (const r of xml.matchAll(rowRe())) {
        const n = +(attr(r[1], "r") || last + 1);
        last = n;
        const c = {};
        let pc = 0;
        for (const x of (r[2] || "").matchAll(cellRe())) {
          const ref = attr(x[1], "r"), col2 = ref ? cn(ref.replace(/\d+/, "")) : pc + 1;
          pc = col2;
          const ty = attr(x[1], "t"), b = x[2] || "", v = b.match(/<v[^>]*>([\s\S]*?)<\/v>/);
          const val = ty === "inlineStr" ? texts(b) : v ? ty === "s" ? sst[+v[1]] ?? "" : U(v[1]) : "";
          c[col2] = { v: ty === "e" ? "" : val, f: /<f\b/.test(b), t: ty || "n" };
        }
        grid.push({ r: n, c });
      }
      const h = grid.slice(0, 30).find((g) => {
        const s = Object.values(g.c).map((c) => norm(c.v));
        return s.includes("託運單號") && s.includes("日期");
      });
      if (!h) continue;
      const col = {};
      for (const [i, c] of Object.entries(h.c)) {
        const k = COLS.find((x) => x[1] === norm(c.v))?.[0];
        if (k && !col[k]) col[k] = +i;
      }
      const rows = [];
      for (const g of grid) {
        if (g.r <= h.r) continue;
        const v = {};
        for (const k in col) v[k] = (g.c[col[k]]?.v ?? "").trim();
        if (!v.no && !v.person && !v.addr && !v.date) continue;
        const raw = v.date;
        v.date = toDate(raw, d1904);
        if (raw && !v.date) v.badDate = raw;
        for (const k of ["price", "actual"]) if (/^-?\d+\.\d{6,}$/.test(v[k])) v[k] = String(+(+v[k]).toFixed(4));
        if (/^\d(\.\d+)?E\+?\d+$/i.test(v.no)) v.no = String(+v.no);
        v.no = v.no.replace(/\s/g, "").replace(/\.0$/, "").toUpperCase();
        rows.push({ r: g.r, v, c: g.c });
      }
      book.sheets.push({ name: attr(m[0], "name"), path, xml, col, head: h.r, rows, hidden: /hidden/i.test(attr(m[0], "state") || "") });
    }
    return book;
  }

  // sync/ex-sync.js
  var F = COLS.map((c) => c[0]).filter((k) => k !== "idx");
  var LABEL = Object.fromEntries(COLS);
  var S = (v) => String(v ?? "").trim();
  var NUM = ["price", "actual"];
  var same = (k, a, b) => {
    a = S(a);
    b = S(b);
    if (a === b) return true;
    if (NUM.includes(k) && a && b) {
      const x = +a.replace(/,/g, ""), y = +b.replace(/,/g, "");
      return x === y;
    }
    return false;
  };
  var pick = (v) => Object.fromEntries(F.map((k) => [k, S(v[k])]));
  var ID = ["date", "maker", "owner", "person", "kol", "addr", "caseNo", "client", "item"];
  var score = (a, b) => {
    let n = 0, t = 0;
    for (const k of ID) {
      if (!S(a[k]) && !S(b[k])) continue;
      t++;
      if (same(k, a[k], b[k])) n++;
    }
    return n >= 3 && n / t >= 0.6 ? n / t : 0;
  };
  function link(known, rows) {
    const by = /* @__PURE__ */ new Map(), used = /* @__PURE__ */ new Set(), left = [], count = {};
    for (const r of rows) if (r.v.no) count[r.v.no] = (count[r.v.no] || 0) + 1;
    const no = /* @__PURE__ */ new Map();
    for (const [id, v] of known) if (S(v.no)) no.set(S(v.no), id);
    for (const r of rows) {
      const id = r.v.no && count[r.v.no] === 1 ? no.get(r.v.no) : null;
      if (id && !used.has(id)) {
        by.set(r, id);
        used.add(id);
      } else left.push(r);
    }
    for (const r of left) {
      if (r.v.no && count[r.v.no] > 1) continue;
      const c = known.filter(([id, v]) => !used.has(id) && !(r.v.no && S(v.no) && count[S(v.no)])).map(([id, v]) => [id, F.every((k) => same(k, v[k], r.v[k])) ? 2 : score(v, r.v)]).filter((x) => x[1]).sort((a, b) => b[1] - a[1]);
      if (c.length && (c.length === 1 || c[0][1] > c[1][1])) {
        by.set(r, c[0][0]);
        used.add(c[0][0]);
      } else if (c.length) by.set(r, null);
    }
    return { by, dup: Object.keys(count).filter((n) => count[n] > 1) };
  }
  function merge({ base, web, rows, choice = {} }) {
    const o = { toWeb: [], addWeb: [], delWeb: [], toExcel: [], addExcel: [], delExcel: [], conflicts: [], warn: [], base: {}, stop: null };
    const known = [...Object.entries(base).map(([id, v]) => [id, v]), ...Object.entries(web).filter(([id]) => !base[id])];
    const alias = known.map(([id, v]) => [id, v]);
    const L = link(alias, rows);
    for (const [id, v] of Object.entries(web)) if (base[id] && S(v.no) && S(v.no) !== S(base[id].no) && ![...L.by.values()].includes(id)) {
      const r = rows.find((r2) => r2.v.no === S(v.no) && !L.by.get(r2));
      if (r) L.by.set(r, id);
    }
    const E = /* @__PURE__ */ new Map();
    for (const [r, id] of L.by) if (id) E.set(id, r);
    for (const n of L.dup) o.warn.push(`Excel 裡單號 ${n} 出現超過一次，這幾列先不同步。`);
    const skip = new Set(rows.filter((r) => L.dup.includes(r.v.no)));
    const dupId = (id) => L.dup.includes(S((web[id] || base[id] || {}).no));
    const gone = Object.keys(base).filter((id) => !E.has(id) && !dupId(id));
    if (gone.length > 5 && gone.length > Object.keys(base).length * 0.2) {
      o.stop = `Excel 一次少了 ${gone.length} 列，已暫停同步，請先確認檔案內容。`;
      o.base = base;
      return o;
    }
    const ask = (id, field, w, e, kind) => {
      const c = choice[id + "|" + field];
      if (c && S(c.web) === S(w) && S(c.excel) === S(e)) return c.pick;
      const v = web[id] || base[id] || {};
      o.conflicts.push({ id, field, kind: kind || "cell", no: S(v.no), person: S(v.person), web: S(w), excel: S(e) });
      return null;
    };
    for (const id of /* @__PURE__ */ new Set([...Object.keys(base), ...Object.keys(web)])) {
      if (dupId(id)) {
        if (base[id]) o.base[id] = base[id];
        continue;
      }
      const b = base[id], w = web[id], r = E.get(id), e = r && { ...pick(r.v) };
      if (r && r.v.badDate) {
        e.date = S(b ? b.date : w?.date);
        o.warn.push(`Excel 第 ${r.r} 列的日期「${r.v.badDate}」看不懂，先不同步這一格。`);
      }
      if (w && r) {
        const n = {}, sw = {}, se = {};
        for (const k of F) {
          const x = S(w[k]), y = e[k], z = b ? S(b[k]) : "";
          if (same(k, x, y)) n[k] = y;
          else if (same(k, x, z) && b) {
            sw[k] = y;
            n[k] = y;
          } else if (same(k, y, z) && !r.formula?.[k]) {
            se[k] = x;
            n[k] = x;
          } else if (!b && (!x || !y)) {
            if (x) se[k] = x;
            else sw[k] = y;
            n[k] = x || y;
          } else {
            const c = ask(id, k, x, y);
            if (c === "web" && !r.formula?.[k]) {
              se[k] = x;
              n[k] = x;
            } else if (c === "excel") {
              sw[k] = y;
              n[k] = y;
            } else n[k] = z;
          }
        }
        const ix = S(r.v.idx) || "-";
        if (S(w.idx) !== ix) sw.idx = ix;
        if (Object.keys(sw).length) o.toWeb.push({ id, set: sw });
        if (Object.keys(se).length) o.toExcel.push({ r: r.r, set: se });
        o.base[id] = n;
      } else if (w && !r) {
        if (!b) {
          o.addExcel.push({ id, v: pick(w) });
          o.base[id] = pick(w);
        } else {
          const c = ask(id, "_row", "保留這一列", "在 Excel 已刪除", "gone-excel");
          if (c === "web") {
            o.addExcel.push({ id, v: pick(w) });
            o.base[id] = pick(w);
          } else if (c === "excel") o.delWeb.push(id);
          else o.base[id] = b;
        }
      } else if (b && r) {
        if (F.every((k) => same(k, b[k], e[k]))) o.delExcel.push(r.r);
        else {
          const c = ask(id, "_row", "在網頁已刪除", "Excel 又改過這一列", "gone-web");
          if (c === "web") o.delExcel.push(r.r);
          else if (c === "excel") o.addWeb.push({ v: { ...e, idx: S(r.v.idx) || "-" } });
          else o.base[id] = b;
        }
      }
    }
    for (const r of rows) {
      if (skip.has(r) || L.by.get(r)) continue;
      if (L.by.has(r)) {
        o.warn.push(`Excel 第 ${r.r} 列沒有單號，而且和其他列太像，請補上單號。`);
        continue;
      }
      o.addWeb.push({ v: { ...pick(r.v), idx: S(r.v.idx) || "-" } });
    }
    return o;
  }
  function mergeCopy({ web, rows }) {
    const o = { addWeb: [], conflicts: [] };
    for (const r of rows) {
      if (!r.v.no) continue;
      const w = Object.entries(web).find(([, v]) => S(v.no) === r.v.no);
      if (!w) {
        o.addWeb.push({ v: { ...pick(r.v), idx: "-" } });
        continue;
      }
      for (const k of F) {
        const x = S(w[1][k]), y = S(r.v[k]);
        if (y && !same(k, x, y)) o.conflicts.push({ id: w[0], field: k, kind: "copy", no: r.v.no, person: S(w[1].person), web: x, excel: y });
      }
    }
    return o;
  }
  var REF = /("(?:[^"]|"")*")|((?:'(?:[^']|'')+'|[\w.\u0080-\uffff]+)!)?(\$?)([A-Z]{1,3})(\$?)(\d+)(?::(\$?)([A-Z]{1,3})(\$?)(\d+))?(?![\w(.])/g;
  var unq = (s) => s.replace(/!$/, "").replace(/^'|'$/g, "").replace(/''/g, "'");
  function shiftF(f, at, n, sheet, here, x) {
    return f.replace(REF, (m, q, s, d1, c1, e1, r1, d2, c2, e2, r2, off) => {
      if (q || /[\w.]/.test(f[off - 1] || "")) return m;
      if (s ? unq(s) !== sheet : !here) return m;
      let a = +r1, b = r2 ? +r2 : null;
      if (n < 0) {
        if (b == null) {
          if (a === at - 1) throw Error("公式引用了要刪除的列");
          if (a >= at) a += n;
        } else {
          if (a === b && a === at - 1) throw Error("公式引用了要刪除的列");
          if (a >= at) a += n;
          if (b >= at - 1) b += n;
        }
      } else {
        if (b != null && a < at && b === at - 1 && x) b += n;
        else if (b != null && b >= at) b += n;
        if (a >= at) a += n;
      }
      return (s || "") + d1 + c1 + e1 + a + (b != null ? ":" + d2 + c2 + e2 + b : "");
    });
  }
  var esc = (s) => X(s);
  var uf = (s) => s.replace(/&#(?:x([0-9a-f]+)|(\d+));/gi, (m, h, n) => String.fromCodePoint(h ? parseInt(h, 16) : +n)).replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, "&");
  var fmap = (xml, fn) => xml.replace(/(<f\b[^>]*>)([^<]+)(<\/f>)/g, (m, a, b, c) => a + esc(fn(uf(b))) + c);
  function move(files, sheet, path, at, n) {
    const get = (p) => files.get(p) || "", names = [...files.keys()], rel = get(path.replace(/([^/]+)$/, "_rels/$1.rels"));
    if (/relationships\/table"/.test(rel) || /<tableParts/.test(get(path))) throw Error("工作表使用 Excel「表格」功能，目前不能自動加列");
    for (const m of rel.matchAll(/Target="([^"]+)"/g)) {
      const t = "xl/" + m[1].replace(/^\.\.\//, "").replace(/^\/xl\//, ""), x = get(t);
      if (/comments/i.test(t) && [...x.matchAll(/ref="[A-Z]+(\d+)"/g)].some((r) => +r[1] >= at)) throw Error("資料下方有註解，目前不能自動加列");
      if (/drawing/.test(t) && /\.xml$/.test(t) && [...x.matchAll(/<xdr:row>(\d+)</g)].some((r) => +r[1] >= at - 1)) throw Error("資料下方有圖片，目前不能自動加列");
    }
    let xml = get(path);
    const [pre, data, post] = split(xml);
    let last = 0;
    const body = data.replace(rowRe(), (m, a, b) => {
      const r = +(attr(a, "r") || last + 1);
      last = r;
      if (r < at) return m;
      if (/<f\b[^>]*t="(shared|array)"/.test(b || "")) throw Error("資料下方有共用公式，目前不能自動加列");
      const q = r + n;
      return `<row${a.replace(/(^|\s)r="\d+"/, `$1r="${q}"`)}${b == null ? "/>" : ">" + b.replace(/(<c\b[^>]*?\sr="[A-Z]+)\d+"/g, `$1${q}"`) + "</row>"}`;
    });
    const rng = (s) => s.split(" ").map((x) => shiftF(x, at, n, sheet, true, true)).join(" "), fix = (t) => t.replace(/(<(?:mergeCell|dataValidation|conditionalFormatting|hyperlink|autoFilter|dimension|protectedRange|ignoredError)\b[^>]*?\s(?:ref|sqref)=")([^"]+)"/g, (m, a, b) => a + rng(b) + '"').replace(/(<formula[12]?>)([^<]+)(<)/g, (m, a, b, c) => a + esc(shiftF(uf(b), at, n, sheet, true, true)) + c);
    files.set(path, fmap(fix(pre) + body + fix(post), (f) => shiftF(f, at, n, sheet, true, true)));
    for (const p of names) if (/^xl\/worksheets\/[^/]+\.xml$/.test(p) && p !== path) files.set(p, fmap(get(p), (f) => shiftF(f, at, n, sheet, false, true)));
    files.set("xl/workbook.xml", get("xl/workbook.xml").replace(/(<definedName\b[^>]*>)([^<]+)(<)/g, (m, a, b, c) => a + esc(shiftF(uf(b), at, n, sheet, false, true)) + c));
  }
  var split = (xml) => {
    const a = xml.indexOf("<sheetData"), s = xml.indexOf(">", a) + 1, e = xml.indexOf("</sheetData>");
    if (a < 0 || e < 0) throw Error("工作表格式不支援");
    return [xml.slice(0, s), xml.slice(s, e), xml.slice(e)];
  };
  var cellXml = (ref, s, k, v, old, d1904) => {
    const S0 = s != null && s !== "" ? ` s="${s}"` : "";
    v = S(v);
    if (!v) return `<c r="${ref}"${S0}/>`;
    const text = old && ["s", "str", "inlineStr"].includes(old.t) && old.v !== "";
    let n = null;
    if (k === "date") n = text ? null : serial(v, d1904);
    else if (NUM.includes(k) && /^-?[\d,]+(\.\d+)?$/.test(v)) n = +v.replace(/,/g, "");
    else if (k === "idx" && /^\d+$/.test(v)) n = +v;
    else if ((k === "no" || k === "gb") && !text && old && old.v !== "" && /^[1-9]\d{0,14}$/.test(v)) n = +v;
    if (k === "date" && text) {
      const [y, m, d] = v.split("-");
      v = /^\d{4}/.test(old.v) ? `${y}/${+m}/${+d}` : `${+m}月${+d}日`;
    }
    return n != null && !isNaN(n) ? `<c r="${ref}"${S0}><v>${n}</v></c>` : `<c r="${ref}"${S0} t="inlineStr"><is><t xml:space="preserve">${esc(v)}</t></is></c>`;
  };
  function setCells(xml, sheet, r, set, d1904, tpl) {
    return xml.replace(rowRe(), (m, a, b) => {
      if (+attr(a, "r") !== r) return m;
      const cells = /* @__PURE__ */ new Map();
      for (const c of (b || "").matchAll(cellRe())) cells.set(cn(attr(c[1], "r").replace(/\d+/, "")), c[0]);
      for (const [k, v] of Object.entries(set)) {
        const col = sheet.col[k];
        if (!col) continue;
        const o = cells.get(col);
        if (o && /<f\b/.test(o)) throw Error(`第 ${r} 列的${LABEL[k]}是公式，不能改寫`);
        const s = o ? attr(o.match(/<c\b([^>]*)/)[1], "s") : null;
        cells.set(col, cellXml(cl(col) + r, s, k, v, tpl?.[col], d1904));
      }
      return `<row${a.replace(/\/$/, "")}>${[...cells].sort((x, y) => x[0] - y[0]).map((x) => x[1]).join("")}</row>`;
    });
  }
  function patch(files, book, sheet, { toExcel = [], addExcel = [], delExcel = [] }) {
    const src = new Map(files), d = book.d1904, row = (r) => sheet.rows.find((x) => x.r === r);
    let xml = files.get(sheet.path);
    for (const x of toExcel) xml = setCells(xml, sheet, x.r, x.set, d, row(x.r).c);
    files.set(sheet.path, xml);
    if (addExcel.length) {
      const T = sheet.rows.at(-1);
      if (!T) throw Error("Excel 沒有可以參考格式的資料列");
      const at = T.r + 1, n = addExcel.length;
      move(files, sheet.name, sheet.path, at, n);
      let [pre, data, post] = split(files.get(sheet.path)), t = null;
      for (const m of data.matchAll(rowRe())) if (+attr(m[1], "r") === T.r) t = m;
      let ix = /^\d+$/.test(T.v.idx) ? +T.v.idx : sheet.rows.length, add = "";
      const type = {};
      for (const x of sheet.rows) for (const i in x.c) if (x.c[i].v !== "") type[i] = x.c[i];
      addExcel.forEach(({ v }, i) => {
        const r = at + i, cells = [...(t[2] || "").matchAll(cellRe())].map((c) => {
          const ref = attr(c[1], "r").replace(/\d+/, ""), s = attr(c[1], "s"), f = (c[2] || "").match(/<f>([^<]+)<\/f>/);
          if (f) return `<c r="${ref}${r}"${s ? ` s="${s}"` : ""}><f>${esc(uf(f[1]).replace(REF, (m, q2, sh, d1, c1, e1, r1) => q2 || sh || m.includes(":") || e1 || +r1 !== T.r ? m : d1 + c1 + r))}</f></c>`;
          return `<c r="${ref}${r}"${s ? ` s="${s}"` : ""}/>`;
        }).join("");
        add += setCells(`<row${t[1].replace(/(^|\s)r="\d+"/, `$1r="${r}"`)}>${cells}</row>`, sheet, r, Object.fromEntries(Object.entries({ ...v, idx: String(++ix) }).filter(([k, x]) => S(x) && !isF(cells, sheet.col[k], r))), d, type);
      });
      const p = [...data.matchAll(rowRe())].find((m) => +attr(m[1], "r") === T.r), q = p.index + p[0].length;
      files.set(sheet.path, pre + data.slice(0, q) + add + data.slice(q) + post);
    }
    for (const r of [...delExcel].sort((a, b) => b - a)) {
      const [pre, data, post] = split(files.get(sheet.path));
      if (post.match(new RegExp(`<mergeCell ref="[A-Z]+${r}:`))) throw Error(`第 ${r} 列有合併儲存格，不能自動刪除`);
      files.set(sheet.path, pre + data.replace(rowRe(), (m, a) => +attr(a, "r") === r ? "" : m) + post);
      move(files, sheet.name, sheet.path, r + 1, -1);
    }
    files.set(sheet.path, recalc(files.get(sheet.path), book.sst));
    const drop = [...files.keys()].find((k) => /calcChain\.xml$/.test(k));
    if (drop) {
      files.delete(drop);
      for (const k of ["[Content_Types].xml", "xl/_rels/workbook.xml.rels"]) files.set(k, files.get(k).replace(/<(?:Override|Relationship)\b[^>]*calcChain[^>]*\/>/g, ""));
    }
    let wb = files.get("xl/workbook.xml");
    wb = /<calcPr\b/.test(wb) ? wb.replace(/<calcPr\b([^>]*?)(\/?)>/, (m, a, z) => `<calcPr${a.replace(/\sfullCalcOnLoad="[^"]*"/, "")} fullCalcOnLoad="1"${z}>`) : wb.replace(/(<\/definedNames>|<\/sheets>)(?![\s\S]*<\/definedNames>)/, '$1<calcPr fullCalcOnLoad="1"/>');
    files.set("xl/workbook.xml", wb);
    return { changed: [...files.keys()].filter((k) => files.get(k) !== src.get(k)), dropped: drop ? [drop] : [] };
  }
  var isF = (cells, col, r) => col && new RegExp(`<c r="${cl(col)}${r}"[^>]*><f>`).test(cells);
  function recalc(xml, sst) {
    const val = /* @__PURE__ */ new Map(), fs2 = [];
    for (const m of xml.matchAll(cellRe())) {
      const ref = attr(m[1], "r"), b = m[2] || "", f = b.match(/<f\b[^>]*>([^<]*)<\/f>/), v = b.match(/<v>([^<]*)<\/v>/), t = attr(m[1], "t");
      if (f) fs2.push([ref, uf(f[1])]);
      else if (v && (!t || t === "n")) val.set(ref, +v[1]);
    }
    const done = /* @__PURE__ */ new Map(), fr = new Set(fs2.map((x) => x[0]));
    for (let i = 0; i < 4; i++) for (const [ref, f] of fs2) {
      if (done.has(ref)) continue;
      let m = f.match(/^SUM\(\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)\)$/i);
      if (m && m[1] === m[3]) {
        let s = 0, ok = 1;
        for (let r = +m[2]; r <= +m[4]; r++) {
          const k = m[1] + r;
          if (fr.has(k) && !done.has(k)) ok = 0;
          s += val.get(k) || 0;
        }
        if (ok) {
          s = Math.round(s * 1e6) / 1e6;
          done.set(ref, s);
          val.set(ref, s);
        }
        continue;
      }
      m = f.match(/^\$?([A-Z]+)\$?(\d+)\*(\d+(?:\.\d+)?)$/);
      if (m) {
        const k = m[1] + m[2];
        if (!fr.has(k) || done.has(k)) {
          const s = Math.round((val.get(k) || 0) * m[3] * 1e6) / 1e6;
          done.set(ref, s);
          val.set(ref, s);
        }
      }
    }
    return xml.replace(cellRe(), (m, a, b) => {
      if (!b || !/<f\b/.test(b)) return m;
      const ref = attr(a, "r");
      if (!done.has(ref)) return m;
      return `<c${a.replace(/\st="[^"]*"/, "")}>${b.replace(/<v>[^<]*<\/v>/, "")}<v>${done.get(ref)}</v></c>`;
    });
  }
  function sumWarn(sheet) {
    const c = cl(sheet.col.actual || 0), last = sheet.rows.at(-1)?.r, first = sheet.rows[0]?.r;
    if (!c || !last) return [];
    return [...sheet.xml.matchAll(/<f>SUM\(\$?([A-Z]+)\$?(\d+):\$?[A-Z]+\$?(\d+)\)<\/f>/g)].filter((m) => m[1] === c && +m[2] <= first + 1 && +m[2] >= first - 2 && +m[3] < last && +m[3] >= first).map((m) => `Excel 的合計只算到第 ${m[3]} 列，資料到第 ${last} 列。`);
  }

  // sync/engine.js
  var WEB = [...F, "carrier", "status", "memo", "idx"];
  var guess = (n) => /^7\d{9}$/.test(n) ? "全球快遞" : /^SF/.test(n) ? "順豐" : /^LM/.test(n) ? "Lalamove" : "其他";
  var docId = (c, n) => encodeURIComponent(c + "|" + n);
  var plain = (r) => Object.fromEntries(WEB.map((k) => [k, String(r[k] ?? "")]));
  var hash = (s) => {
    let a = 5381, b = 52711;
    for (const c of s) {
      const x = c.codePointAt(0);
      a = (a * 33 ^ x) >>> 0;
      b = (b * 31 ^ x) >>> 0;
    }
    return a.toString(36) + b.toString(36);
  };
  var open = (files, want) => {
    const book = parse((n) => files.get(n) || ""), s = book.sheets.filter((x) => !x.hidden);
    const sheet = want ? s.find((x) => x.name === want) : s.length === 1 ? s[0] : null;
    if (!sheet) throw Error(want ? `Excel 找不到工作表「${want}」` : s.length ? "Excel 有好幾張 EX 工作表，請先指定要同步哪一張" : "Excel 找不到 EX 的欄位標題");
    return { book, sheet };
  };
  function sync(io2, { sheet: want = "", wait = 12e4 } = {}) {
    const now = io2.now(), st = io2.state() || { rev: "", at: "", rows: {}, base: {}, count: -1, copies: [], created: {}, ask: {} };
    const m = io2.meta(), docs = io2.choices(), n = io2.count(), fresh = st.count < 0 || !st.at ? null : io2.changedSince(st.at);
    const chosen = Object.values(docs).some((c) => c.choice), newCopy = m.copies.filter((c) => !st.copies.includes(c.rev));
    if (m.rev === st.rev && fresh && !fresh.length && n === st.count && !chosen && !newCopy.length) return "沒有變更";
    if (m.rev !== st.rev && now - m.modified < wait) return "等待存檔完成";
    let list;
    const got = { ...st.rows };
    if (fresh) {
      for (const r of fresh) got[r.id] = { ...plain(r), _t: r.updateTime, _c: r.created };
      if (Object.keys(got).length !== n) list = io2.all();
    } else list = io2.all();
    const web = list ? Object.fromEntries(list.map((r) => [r.id, { ...plain(r), _t: r.updateTime, _c: r.created }])) : got;
    let at = st.at;
    for (const r of list || fresh) if (r.updatedAt > at) at = r.updatedAt;
    const base = { ...st.base };
    for (const id of Object.keys(base)) if (!web[id]) {
      const c = st.created[id], to = Object.keys(web).filter((x) => !base[x] && web[x]._c === c);
      if (c && to.length === 1) {
        base[to[0]] = base[id];
        delete base[id];
      }
    }
    const files = io2.file(), { book, sheet } = open(files, want), choice = {};
    for (const d of Object.values(docs)) if (d.choice && d.kind !== "copy") choice[d.row + "|" + d.field] = { pick: d.choice, web: d.web, excel: d.excel };
    const o = merge({ base, web, rows: sheet.rows, choice }), warn = [...o.warn, ...sumWarn(sheet)];
    if (o.stop) {
      io2.status({ ok: false, message: o.stop, at: now });
      return o.stop;
    }
    const sets = [], dels = /* @__PURE__ */ new Set(), after = { ...web };
    let k = 0;
    const put = (id, v, created, had) => {
      sets.push({ id, v: plain(v), created, exists: had });
      after[id] = { ...plain(v), _c: created };
    };
    const put2 = (id, set) => {
      const old = web[id], v = { ...old, ...set };
      if ("no" in set && set.no !== old.no && set.no) {
        const c = old.carrier === "其他" || guess(set.no) !== "其他" ? guess(set.no) : old.carrier, to = docId(c, set.no);
        if (after[to]) {
          warn.push(`單號 ${set.no} 已經在網頁的另一列，這一格先不同步。`);
          return;
        }
        dels.add(id);
        delete after[id];
        put(to, { ...v, carrier: c }, old._c, false);
        o.base[to] = o.base[id];
        delete o.base[id];
      } else {
        sets.push({ id, v: plain(v), created: old._c, exists: true, t: old._t });
        after[id] = { ...v };
      }
    };
    for (const x of o.toWeb) put2(x.id, x.set);
    const add = (v) => {
      const c = guess(v.no), id = v.no ? docId(c, v.no) : "x" + hash(JSON.stringify(v) + now + k);
      if (after[id]) return;
      put(id, { ...v, carrier: c, status: "已登記", memo: "" }, now + k++, false);
      o.base[id] = Object.fromEntries(F.map((f) => [f, v[f] || ""]));
    };
    for (const x of o.addWeb) add(x.v);
    for (const id of o.delWeb) {
      dels.add(id);
      delete after[id];
    }
    const conf = o.conflicts.map((c) => ({ ...c }));
    for (const c of newCopy) {
      try {
        const p = open(io2.file(c.name), want || sheet.name), r = mergeCopy({ web: after, rows: p.sheet.rows });
        for (const x of r.addWeb) add(x.v);
        conf.push(...r.conflicts);
        warn.push(`Dropbox 出現衝突副本「${c.name}」，不同的地方已列出來。`);
      } catch (e) {
        warn.push(`Dropbox 出現衝突副本「${c.name}」，但讀不到內容，請人工確認。`);
      }
    }
    for (const d of Object.values(docs)) if (d.kind === "copy") {
      if (d.choice === "excel" && web[d.row] && !dels.has(d.row) && web[d.row][d.field] === d.web) {
        const i = sets.findIndex((s) => s.id === d.row);
        if (i >= 0) {
          sets[i].v[d.field] = d.excel;
          after[d.row][d.field] = d.excel;
        } else put2(d.row, { [d.field]: d.excel });
      } else if (!d.choice && web[d.row]?.[d.field] === d.web) conf.push(d);
    }
    let rev = m.rev, wrote = false;
    if (o.toExcel.length || o.addExcel.length || o.delExcel.length) {
      const f = new Map(files);
      let p = null;
      try {
        p = patch(f, book, sheet, o);
      } catch (e) {
        io2.status({ ok: false, message: "Excel 沒有更新：" + e.message + "。", at: now, warn });
        return "Excel 沒有更新：" + e.message;
      }
      const v = parse((x) => f.get(x) || "").sheets.find((x) => x.name === sheet.name);
      if (!v || v.rows.length !== sheet.rows.length + o.addExcel.length - o.delExcel.length) {
        io2.status({ ok: false, message: "新的 Excel 沒有通過檢查，沒有寫入。", at: now, warn });
        return "沒有通過檢查";
      }
      io2.backup?.();
      try {
        rev = io2.upload(f, p.changed, p.dropped, m.rev);
        wrote = true;
      } catch (e) {
        if (e.code !== "conflict") throw e;
        return "Excel 剛被別人存檔，下次再同步";
      }
    }
    const cdocs = {};
    for (const c of conf) {
      const row = c.row || c.id, x = { row, field: c.field, label: c.field === "_row" ? "整列" : LABEL[c.field], kind: c.kind, no: c.no || "", person: c.person || "", web: c.web, excel: c.excel };
      cdocs[hash(row + "|" + c.field + (c.kind === "copy" ? "|" + c.excel : ""))] = x;
    }
    const rows = Object.fromEntries(Object.entries(after).map(([id, v]) => [id, { ...plain(v), _c: v._c, _t: v._t }]));
    const next = { rev, at, rows, base: o.base, count: Object.keys(after).length, copies: m.copies.map((c) => c.rev), created: Object.fromEntries(Object.entries(after).map(([id, v]) => [id, v._c])) };
    io2.saveState(next, { sets, dels: [...dels], conflicts: cdocs, oldConflicts: Object.keys(docs), status: { ok: true, message: "", at: now, warn: warn.slice(0, 20), conflicts: Object.keys(cdocs).length } });
    return `網頁更新 ${sets.length}、刪除 ${dels.size}；Excel ${wrote ? `更新 ${o.toExcel.length}、新增 ${o.addExcel.length}、刪除 ${o.delExcel.length}` : "不變"}；待選擇 ${Object.keys(cdocs).length}`;
  }

  // sync/gas.js
  var P = () => PropertiesService.getScriptProperties();
  var need = (k) => {
    const v = P().getProperty(k);
    if (!v) throw Error("缺少設定：" + k);
    return v;
  };
  var http = (url, o, okCodes = [200]) => {
    const r = UrlFetchApp.fetch(url, { muteHttpExceptions: true, ...o }), c = r.getResponseCode();
    if (!okCodes.includes(c)) {
      const e = Error(`連線失敗 ${c}：${r.getContentText().slice(0, 300)}`);
      e.status = c;
      e.body = r.getContentText();
      throw e;
    }
    return r;
  };
  var tok = "";
  var dtoken = () => tok || (tok = JSON.parse(http("https://api.dropboxapi.com/oauth2/token", { method: "post", payload: { grant_type: "refresh_token", refresh_token: need("DROPBOX_REFRESH_TOKEN"), client_id: need("DROPBOX_APP_KEY"), client_secret: need("DROPBOX_APP_SECRET") } }).getContentText()).access_token);
  var ascii = (o) => JSON.stringify(o).replace(/[\u007f-\uffff]/g, (c) => "\\u" + c.charCodeAt(0).toString(16).padStart(4, "0"));
  var api = (p, a) => JSON.parse(http("https://api.dropboxapi.com/2/" + p, { method: "post", contentType: "application/json", headers: { Authorization: "Bearer " + dtoken() }, payload: JSON.stringify(a) }).getContentText());
  var db = () => `projects/${need("PROJECT_ID")}/databases/(default)/documents`;
  var fs = (path, body, method) => JSON.parse(http("https://firestore.googleapis.com/v1/" + path, { method: method || (body ? "post" : "get"), contentType: "application/json", headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken(), "X-Goog-User-Project": need("PROJECT_ID") }, ...body ? { payload: JSON.stringify(body) } : {} }).getContentText() || "{}");
  var enc = (v) => v == null ? { nullValue: null } : typeof v === "boolean" ? { booleanValue: v } : typeof v === "number" ? Number.isInteger(v) ? { integerValue: String(v) } : { doubleValue: v } : Array.isArray(v) ? { arrayValue: { values: v.map(enc) } } : typeof v === "object" ? { mapValue: { fields: fields(v) } } : { stringValue: String(v) };
  var fields = (o) => Object.fromEntries(Object.entries(o).map(([k, v]) => [k, enc(v)]));
  var dec = (v) => "integerValue" in v ? +v.integerValue : "arrayValue" in v ? (v.arrayValue.values || []).map(dec) : "mapValue" in v ? undec(v.mapValue.fields || {}) : "nullValue" in v ? null : Object.values(v)[0];
  var undec = (f) => Object.fromEntries(Object.entries(f || {}).map(([k, v]) => [k, dec(v)]));
  var idOf = (n) => n.slice(n.lastIndexOf("/") + 1);
  var query = (q) => fs(db() + ":runQuery", { structuredQuery: q }).filter((x) => x.document).map((x) => ({ ...undec(x.document.fields), id: idOf(x.document.name), updateTime: x.document.updateTime }));
  var from = (c) => [{ collectionId: c }];
  var CH = 25e4;
  function io() {
    const path = need("DROPBOX_PATH"), folder = path.slice(0, path.lastIndexOf("/")), name = path.slice(path.lastIndexOf("/") + 1), stem = name.replace(/\.xlsx$/i, "");
    let blobs = {};
    return {
      now: () => Date.now(),
      state() {
        const a = query({ from: from("syncstate"), orderBy: [{ field: { fieldPath: "n" }, direction: "ASCENDING" }] });
        if (!a.length) return null;
        const g = a[0].gen;
        return a.length === a[0].of && a.every((x) => x.gen === g) ? JSON.parse(a.map((x) => x.data).join("")) : null;
      },
      meta() {
        let r = api("files/list_folder", { path: folder }), l = r.entries;
        while (r.has_more) {
          r = api("files/list_folder/continue", { cursor: r.cursor });
          l = l.concat(r.entries);
        }
        l = l.filter((e) => e[".tag"] === "file");
        const f = l.find((e) => e.name.toLowerCase() === name.toLowerCase());
        if (!f) throw Error("Dropbox 找不到檔案：" + path);
        return { rev: f.rev, modified: Date.parse(f.server_modified), copies: l.filter((e) => e !== f && e.name.startsWith(stem) && /conflicted copy|衝突|冲突/i.test(e.name) && /\.xlsx$/i.test(e.name)).map((e) => ({ name: e.name, rev: e.rev })) };
      },
      file(copy) {
        const r = http("https://content.dropboxapi.com/2/files/download", { method: "post", contentType: "application/octet-stream", headers: { Authorization: "Bearer " + dtoken(), "Dropbox-API-Arg": ascii({ path: copy ? folder + "/" + copy : path }) } }), b = Utilities.unzip(r.getBlob().setContentType("application/zip")), m = /* @__PURE__ */ new Map();
        for (const x of b) {
          if (!copy) blobs[x.getName()] = x;
          if (/\.(xml|rels|vml)$/.test(x.getName())) m.set(x.getName(), x.getDataAsString("UTF-8"));
        }
        return m;
      },
      upload(f, changed, dropped, rev) {
        for (const d of dropped) delete blobs[d];
        for (const c of changed) blobs[c] = Utilities.newBlob(f.get(c), "application/xml", c);
        const names = Object.keys(blobs).sort((a, b) => (b === "[Content_Types].xml") - (a === "[Content_Types].xml")), z = Utilities.zip(names.map((n) => blobs[n].setName(n)), name);
        try {
          return JSON.parse(http("https://content.dropboxapi.com/2/files/upload", { method: "post", contentType: "application/octet-stream", headers: { Authorization: "Bearer " + dtoken(), "Dropbox-API-Arg": ascii({ path, mode: { ".tag": "update", update: rev }, autorename: false, strict_conflict: true, mute: true }) }, payload: z.getBytes() }).getContentText()).rev;
        } catch (e) {
          if (e.status === 409 && /conflict/.test(e.body)) throw { code: "conflict" };
          throw e;
        }
      },
      // 每天第一次寫入前，先留一份當天的備份
      backup() {
        const d = Utilities.formatDate(/* @__PURE__ */ new Date(), "Asia/Taipei", "yyyy-MM-dd");
        if (P().getProperty("BACKUP") === d) return;
        try {
          api("files/copy_v2", { from_path: path, to_path: `${folder}/EX 備份/${stem}_${d}.xlsx` });
        } catch (e) {
          if (!(e.status === 409 && /conflict/.test(e.body))) throw e;
        }
        P().setProperty("BACKUP", d);
      },
      count: () => +fs(db() + ":runAggregationQuery", { structuredAggregationQuery: { structuredQuery: { from: from("rows") }, aggregations: [{ alias: "n", count: {} }] } })[0].result.aggregateFields.n.integerValue,
      changedSince: (at) => query({ from: from("rows"), where: { fieldFilter: { field: { fieldPath: "updatedAt" }, op: "GREATER_THAN", value: { timestampValue: at } } }, orderBy: [{ field: { fieldPath: "updatedAt" }, direction: "ASCENDING" }] }),
      all: () => query({ from: from("rows") }),
      choices: () => Object.fromEntries(query({ from: from("conflicts") }).map((c) => [c.id, c])),
      status: (s) => fs(db() + "/sync/status", { fields: fields(s) }, "patch"),
      saveState(s, w) {
        const doc = (c, id) => `${db()}/${c}/${id}`, W = [], J = JSON.stringify(s), of = Math.ceil(J.length / CH), gen = String(Date.now());
        for (const id of w.dels) W.push({ delete: doc("rows", id) });
        for (const x of w.sets) W.push({ update: { name: doc("rows", x.id), fields: fields({ ...x.v, created: x.created, updatedBy: "Excel 同步" }) }, updateTransforms: [{ fieldPath: "updatedAt", setToServerValue: "REQUEST_TIME" }], currentDocument: x.exists && x.t ? { updateTime: x.t } : { exists: !!x.exists } });
        for (const id of w.oldConflicts) if (!w.conflicts[id]) W.push({ delete: doc("conflicts", id) });
        for (const [id, c] of Object.entries(w.conflicts)) W.push({ update: { name: doc("conflicts", id), fields: fields(c) } });
        for (let i = 0; i < of; i++) W.push({ update: { name: doc("syncstate", String(i)), fields: fields({ n: i, of, gen, data: J.slice(i * CH, (i + 1) * CH) }) } });
        const old = query({ from: from("syncstate"), select: { fields: [{ fieldPath: "n" }] } });
        for (const o of old) if (o.n >= of) W.push({ delete: doc("syncstate", o.id) });
        W.push({ update: { name: doc("sync", "status"), fields: fields(w.status) } });
        if (W.length > 500) throw Error("一次變更太多，請聯絡管理員");
        fs(db() + ":commit", { writes: W });
      }
    };
  }
  globalThis.syncNow_ = () => {
    const l = LockService.getScriptLock();
    if (!l.tryLock(1e3)) return;
    try {
      const r = sync(io(), { sheet: P().getProperty("SHEET") || "" });
      console.log(r);
      P().deleteProperty("FAILS");
    } catch (e) {
      const n = +(P().getProperty("FAILS") || 0) + 1;
      P().setProperty("FAILS", String(n));
      console.error(e.message || e);
      if (n === 3) try {
        io().status({ ok: false, message: "同步連續失敗 3 次，資料仍保留在網頁。", at: Date.now() });
      } catch {
      }
    } finally {
      l.releaseLock();
    }
  };
  globalThis.install_ = () => {
    for (const t of ScriptApp.getProjectTriggers()) if (t.getHandlerFunction() === "syncNow") ScriptApp.deleteTrigger(t);
    ScriptApp.newTrigger("syncNow").timeBased().everyMinutes(5).create();
  };
})();
function syncNow(){return globalThis.syncNow_()} function install(){return globalThis.install_()}
