/* Freedom Line workbook reader and QR packing, shared by the app (index.html) and the sender page (send.html).
   Everything runs in the browser on the device; nothing is uploaded anywhere. */
(function(){
"use strict";
var KINDS = { card:1, loan:1, heloc:1, mortgage:1 };
function num(v){ if (v == null || v === "") return null; var n = parseFloat(String(v).replace(/[^0-9.\-]/g, "")); return isFinite(n) ? n : null; }
function pad(n){ return (n < 10 ? "0" : "") + n; }
function uid(){ return Math.random().toString(36).slice(2, 10); }
// Reads an Excel workbook (.xlsx or .xlsm) right here on the phone and pulls in
// its "Freedom Line" sheet. Nothing is uploaded anywhere.
function u16(b, o){ return b[o] | (b[o + 1] << 8); }
function u32(b, o){ return (b[o] | (b[o + 1] << 8) | (b[o + 2] << 16)) + b[o + 3] * 16777216; }
function unzipEntries(bytes){
  var e = -1;
  for (var i = bytes.length - 22; i >= Math.max(0, bytes.length - 66000); i--) { if (u32(bytes, i) === 0x06054b50) { e = i; break; } }
  if (e < 0) throw new Error("notzip");
  var n = u16(bytes, e + 10), off = u32(bytes, e + 16), out = {};
  for (var k = 0; k < n; k++) {
    if (u32(bytes, off) !== 0x02014b50) throw new Error("notzip");
    var method = u16(bytes, off + 10), csize = u32(bytes, off + 20), nl = u16(bytes, off + 28), xl = u16(bytes, off + 30), cl = u16(bytes, off + 32), lo = u32(bytes, off + 42);
    var name = new TextDecoder().decode(bytes.subarray(off + 46, off + 46 + nl));
    out[name] = { method:method, size:csize, lo:lo };
    off += 46 + nl + xl + cl;
  }
  return out;
}
function unzipRead(bytes, ent){
  var lo = ent.lo, start = lo + 30 + u16(bytes, lo + 26) + u16(bytes, lo + 28), data = bytes.subarray(start, start + ent.size);
  if (ent.method === 0) return Promise.resolve(new TextDecoder().decode(data));
  if (ent.method !== 8) return Promise.reject(new Error("method"));
  if (typeof DecompressionStream === "undefined") return Promise.reject(new Error("nodecomp"));
  var ds = new DecompressionStream("deflate-raw"), w = ds.writable.getWriter();
  w.write(data); w.close();
  return new Response(ds.readable).arrayBuffer().then(function(ab){ return new TextDecoder().decode(new Uint8Array(ab)); });
}
function xmlDoc(s){ return new DOMParser().parseFromString(s, "application/xml"); }
function tags(el, name){ return Array.prototype.slice.call(el.getElementsByTagNameNS("*", name)); }
function colIndex(ref){ var m = /^([A-Z]+)/.exec(ref || ""), n = 0; if (!m) return 0; for (var i = 0; i < m[1].length; i++) n = n * 26 + m[1].charCodeAt(i) - 64; return n - 1; }
// Resolves to { rows, date1904 } for the sheet called name, or null if it isn't there.
function readBook(buffer){
  var bytes = new Uint8Array(buffer), ents;
  try { ents = unzipEntries(bytes); } catch(e){ return Promise.reject(new Error("notzip")); }
  if (!ents["xl/workbook.xml"]) return Promise.reject(new Error("notzip"));
  var get = function(p){ return ents[p] ? unzipRead(bytes, ents[p]) : Promise.resolve(""); };
  return Promise.all([get("xl/workbook.xml"), get("xl/_rels/workbook.xml.rels"), get("xl/sharedStrings.xml")]).then(function(r){
    var wb = xmlDoc(r[0]), rels = xmlDoc(r[1] || "<x/>"), date1904 = tags(wb, "workbookPr").some(function(p){ return /^(1|true)$/.test(p.getAttribute("date1904") || ""); });
    var shared = r[2] ? tags(xmlDoc(r[2]), "si").map(function(si){ return tags(si, "t").map(function(t){ return t.textContent; }).join(""); }) : [];
    var list = tags(wb, "sheet").map(function(sh){
      var rid = sh.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id") || sh.getAttribute("r:id");
      var rel = tags(rels, "Relationship").filter(function(x){ return x.getAttribute("Id") === rid; })[0];
      var target = rel ? rel.getAttribute("Target").replace(/^\//, "") : "";
      if (target && !/^xl\//.test(target)) target = "xl/" + target;
      return { name:(sh.getAttribute("name") || "").trim(), target:target };
    });
    return Promise.all(list.map(function(sh){ return sh.target ? get(sh.target) : Promise.resolve(""); })).then(function(xs){
      return { date1904:date1904, sheets:list.map(function(sh, i){ return { name:sh.name, rows:xs[i] ? sheetRows(xs[i], shared) : [] }; }) };
    });
  });
}
function sheetRows(sx, shared){
  var rows = [];
  tags(xmlDoc(sx), "row").forEach(function(row){
    var ri = (+row.getAttribute("r") || rows.length + 1) - 1, vals = [];
    tags(row, "c").forEach(function(c){
      var t = c.getAttribute("t") || "n", v = tags(c, "v")[0], val = null, ci = colIndex(c.getAttribute("r"));
      if (t === "s") val = v ? (shared[+v.textContent] || "") : "";
      else if (t === "inlineStr") val = tags(c, "t").map(function(x){ return x.textContent; }).join("");
      else if (t === "str") val = v ? v.textContent : "";
      else if (t === "b") val = v ? v.textContent === "1" : null;
      else if (t === "e") val = null;
      else val = v && v.textContent !== "" ? +v.textContent : null;
      vals[ci] = val;
    });
    rows[ri] = vals;
  });
  return rows;
}
function readSheet(buffer, name){
  return readBook(buffer).then(function(b){
    var sh = b.sheets.filter(function(x){ return x.name.toLowerCase() === name.toLowerCase(); })[0];
    return sh ? { rows:sh.rows, date1904:b.date1904 } : null;
  });
}
var PROMO_RE = /(\d+(?:\.\d+)?)\s*%\s*(?:apr\s*)?(?:until|thru|through|to|till|→|->)\s*(\d{1,2})\s*\/\s*(?:\d{1,2}\s*\/\s*)?(\d{2,4})/i;
function cellNum(v){ return typeof v === "number" ? (isFinite(v) ? v : null) : num(v); }
function asRate(v){ var r = cellNum(v); if (r == null) return null; return Math.abs(r) < 1 ? Math.round(r * 10000) / 100 : r; }
function serialToYM(v, d1904){
  if (typeof v === "string") { var m = /^(\d{4})-(\d{2})/.exec(v) || /^(\d{1,2})\/(\d{1,2})\/(\d{2,4})/.exec(v); if (!m) return ""; if (m[0].indexOf("/") > 0) { var y = +m[3]; if (y < 100) y += 2000; return y + "-" + pad(+m[1]); } return m[1] + "-" + m[2]; }
  if (typeof v !== "number" || v < 1) return "";
  var d = new Date(Date.UTC(d1904 ? 1904 : 1899, d1904 ? 0 : 11, d1904 ? 1 : 30) + Math.round(v) * 86400000);
  return d.getUTCFullYear() + "-" + pad(d.getUTCMonth() + 1);
}
// Turns the sheet's rows into plan figures, debts and net worth history.
function parseWorkbook(sheet){
  var rows = sheet.rows, out = { plan:{}, budget:null, debts:[], hist:[], empty:0 }, sec = "", hdr = false, byMonth = {};
  var label = function(r){ return String(r && r[0] != null ? r[0] : "").trim(); };
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i] || [], a = label(r), al = a.toLowerCase();
    if (/^plan$/.test(al)) { sec = "plan"; continue; }
    if (/^debts$/.test(al)) { sec = "debts"; hdr = false; continue; }
    if (/^net worth history$/.test(al)) { sec = "hist"; hdr = false; continue; }
    if (sec === "plan" && a) {
      var v = cellNum(r[1]), key = /take.?home/.test(al) ? "income" : /spend/.test(al) ? "spend" : /invested now/.test(al) ? "invested" : /^cash/.test(al) ? "cash" : /home value/.test(al) ? "home" : /other income|pension/.test(al) ? "other" : /payment for cards|debt budget/.test(al) ? "budget" : "";
      if (!key) continue;
      if (v == null) { if (r[1] === "") out.empty++; continue; }
      if (key === "budget") out.budget = Math.round(v * 100) / 100; else out.plan[key] = Math.round(v * 100) / 100;
    } else if (sec === "debts") {
      if (!hdr) { if (al === "name") hdr = true; continue; }
      if (!a || /^totals?$/.test(al)) continue;
      var bal = cellNum(r[2]); if (bal == null) { out.empty++; continue; }
      if (bal <= 0.005) continue;
      var kind = String(r[1] || "").trim().toLowerCase(); if (!KINDS[kind]) kind = /mortgage/i.test(a) ? "mortgage" : "card";
      var d = { id:uid(), name:a.slice(0, 40), kind:kind, bal:Math.round(bal * 100) / 100, apr:asRate(r[3]) || 0, min:Math.round((cellNum(r[4]) || 0) * 100) / 100, limit:cellNum(r[5]), promoApr:null, promoEnd:"" };
      var pm = PROMO_RE.exec(String(r[6] || ""));
      if (pm) { var yr = +pm[3]; if (yr < 100) yr += 2000; d.promoApr = +pm[1]; d.promoEnd = yr + "-" + pad(+pm[2]); if (!d.apr || d.apr === d.promoApr) { d.apr = 0; d.needsRate = true; } }
      out.debts.push(d);
    } else if (sec === "hist") {
      if (!hdr) { if (al === "date") hdr = true; continue; }
      var ym = serialToYM(r[0], sheet.date1904), debt = cellNum(r[1]), cash = cellNum(r[2]);
      if (!ym || (debt == null && cash == null)) continue;
      byMonth[ym] = { date:ym, debt:debt == null ? null : Math.round(Math.abs(debt) * 100) / 100, cash:cash == null ? null : Math.round(cash * 100) / 100 };
    }
  }
  out.hist = Object.keys(byMonth).sort().map(function(k){ return byMonth[k]; });
  return out;
}
function parseBook(b){
  var fl = b.sheets.filter(function(x){ return x.name.toLowerCase() === "freedom line"; });
  var use = fl.length ? fl : b.sheets, out = { plan:{}, budget:null, debts:[], hist:[], empty:0 }, byMonth = {};
  use.forEach(function(sh){
    var w = parseWorkbook({ rows:sh.rows, date1904:b.date1904 });
    Object.keys(w.plan).forEach(function(k){ out.plan[k] = w.plan[k]; });
    if (w.budget != null) out.budget = w.budget;
    out.debts = out.debts.concat(w.debts); out.empty += w.empty;
    w.hist.forEach(function(h){ byMonth[h.date] = h; });
  });
  out.hist = Object.keys(byMonth).sort().map(function(k){ return byMonth[k]; });
  return out;
}
function sheetList(b){
  var n = b.sheets.map(function(x){ return x.name; });
  return n.length > 4 ? n.slice(0, 3).join(", ") + " and " + (n.length - 3) + " more" : n.join(", ");
}

/* ---------- QR packing ----------
   A workbook's numbers become a few hundred bytes: compact JSON, deflated, cut into parts of up to PART bytes.
   Each part starts with a 6-byte header: "FL", format byte, set id, part number, part count. */
var PART = 520;
function deflate(bytes, inflate){
  var Stream = inflate ? window.DecompressionStream : window.CompressionStream;
  if (!Stream) return Promise.resolve(null);
  var cs = new Stream("deflate-raw"), w = cs.writable.getWriter();
  w.write(bytes); w.close();
  return new Response(cs.readable).arrayBuffer().then(function(ab){ return new Uint8Array(ab); });
}
function r2(v){ return v == null ? null : Math.round(v * 100) / 100; }
function pack(w){
  var o = { v:1, p:w.plan || {}, b:w.budget == null ? null : w.budget,
    d:(w.debts || []).map(function(d){ return [d.name, d.kind, r2(d.bal), r2(d.apr || 0), r2(d.min || 0), d.limit == null ? null : r2(d.limit), d.promoApr == null ? null : d.promoApr, d.promoEnd || "", d.needsRate ? 1 : 0]; }),
    h:(w.hist || []).map(function(h){ return [h.date, h.debt == null ? null : h.debt, h.cash == null ? null : h.cash]; }) };
  var raw = new TextEncoder().encode(JSON.stringify(o));
  return deflate(raw).then(function(z){
    var flag = z && z.length < raw.length ? 1 : 0, data = flag ? z : raw;
    var n = Math.max(1, Math.ceil(data.length / PART)), id = Math.floor(Math.random() * 256), parts = [];
    if (n > 255) throw new Error("toobig");
    for (var i = 0; i < n; i++) {
      var chunk = data.subarray(i * PART, (i + 1) * PART), b = new Uint8Array(6 + chunk.length);
      b.set([70, 76, 16 | flag, id, i, n]); b.set(chunk, 6); parts.push(b);
    }
    return parts;
  });
}
// Reads one scanned code's bytes: { id, i, n, flag, data } or null if it isn't a Freedom Line code.
function partInfo(bytes){
  if (!bytes || bytes.length < 7 || bytes[0] !== 70 || bytes[1] !== 76 || (bytes[2] & 0xf0) !== 16) return null;
  var b = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
  if (!b[5] || b[4] >= b[5]) return null;
  return { flag:b[2] & 1, id:b[3], i:b[4], n:b[5], data:b.subarray(6) };
}
// parts: every part of one set, in any order. Resolves to the same shape parseBook returns.
function unpack(parts){
  parts = parts.slice().sort(function(a, b){ return a.i - b.i; });
  var len = parts.reduce(function(a, p){ return a + p.data.length; }, 0), all = new Uint8Array(len), off = 0;
  parts.forEach(function(p){ all.set(p.data, off); off += p.data.length; });
  var go = parts[0].flag ? deflate(all, true).then(function(x){ if (!x) throw new Error("nodecomp"); return x; }) : Promise.resolve(all);
  return go.then(function(bytes){
    var o = JSON.parse(new TextDecoder().decode(bytes));
    if (!o || o.v !== 1) throw new Error("format");
    var plan = {};
    ["income", "spend", "invested", "cash", "home", "other"].forEach(function(k){ var v = o.p && o.p[k]; if (typeof v === "number" && isFinite(v)) plan[k] = v; });
    var debts = (Array.isArray(o.d) ? o.d : []).filter(function(a){ return Array.isArray(a) && a[0] && typeof a[2] === "number"; }).map(function(a){
      var d = { id:uid(), name:String(a[0]).slice(0, 40), kind:KINDS[a[1]] ? a[1] : "card", bal:a[2], apr:+a[3] || 0, min:+a[4] || 0, limit:typeof a[5] === "number" ? a[5] : null, promoApr:typeof a[6] === "number" ? a[6] : null, promoEnd:/^\d{4}-\d{2}$/.test(a[7] || "") ? a[7] : "" };
      if (a[8]) d.needsRate = true;
      return d;
    });
    var hist = (Array.isArray(o.h) ? o.h : []).filter(function(a){ return Array.isArray(a) && /^\d{4}-\d{2}$/.test(a[0]); }).map(function(a){ return { date:a[0], debt:typeof a[1] === "number" ? a[1] : null, cash:typeof a[2] === "number" ? a[2] : null }; });
    return { plan:plan, budget:typeof o.b === "number" ? o.b : null, debts:debts, hist:hist, empty:0 };
  });
}
function counts(w){
  var parts = [], k = Object.keys(w.plan || {}).length;
  if (w.debts.length) parts.push(w.debts.length + (w.debts.length === 1 ? " debt" : " debts"));
  if (k) parts.push(k + " plan " + (k === 1 ? "figure" : "figures"));
  if (w.hist.length) parts.push(w.hist.length + " months of net worth");
  return parts.join(", ");
}
window.FLWorkbook = { readBook:readBook, readSheet:readSheet, parseWorkbook:parseWorkbook, parseBook:parseBook, sheetList:sheetList, pack:pack, unpack:unpack, partInfo:partInfo, counts:counts, PART:PART };
})();
