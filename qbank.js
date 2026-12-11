'use strict';
/* Students Heaven Lecture Studio: question bank mode.
   A student's PDF / Word file of questions -> questions, options and correct answers ->
   quick review on the phone -> Excel file in the exact format the admin dashboard imports
   (Subjects -> open subject -> Questions -> Import Excel; see app/Imports/QuestionsImport.php). */

const qb = { list: [], loose: [], seq: 0, fileName: '' };
const LET = 'ABCDE';
const AR_LET = { 'أ': 0, 'ا': 0, 'ب': 1, 'ج': 2, 'د': 3, 'ه': 4, 'هـ': 4 };
const toLat = s => String(s).replace(/[٠-٩]/g, d => d.charCodeAt(0) - 0x660).replace(/[۰-۹]/g, d => d.charCodeAt(0) - 0x6F0);
const clean = s => s.normalize('NFKC').replace(/[\u200e\u200f\u202a-\u202e]/g, '').replace(/\s+/g, ' ').trim();

/* ---------------- reading the file into lines ---------------- */
/* Many PDFs (Google Docs, Chrome, phone apps) store Arabic in visual order, one shape at a time.
   pdf.js then flips each run letter by letter, which turns joined pairs like "لا" / "لم" into "ال" / "مل".
   Here we read every shape with its position, put each line in visual order, and do the
   right-to-left flip ourselves with whole shapes, so joined pairs stay correct. */
const R_CH = /[֐-ࣿיִ-﷿ﹰ-﻿]/, L_CH = /[A-Za-zÀ-ɏͰ-Ͽ]/, D_CH = /[0-9٠-٩۰-۹]/;
const MIRROR = { '(': ')', ')': '(', '[': ']', ']': '[', '{': '}', '}': '{', '<': '>', '>': '<', '«': '»', '»': '«' };
function visualToLogical(units, docDir) {
  // "++−−", "+−+−": a run of 2+ math signs is kept exactly as printed (one unit, never reversed)
  const merged = [];
  for (const u of units) { const sym = /^[+\-−±=≠<>≤≥×÷*\/^~]$/.test(u), last = merged[merged.length - 1];
    if (sym && last && last.sym) last.u += u; else merged.push({ u, sym }); }
  units = merged.map(m => m.u);
  const cls = units.map(u => R_CH.test(u) ? 'R' : L_CH.test(u) ? 'L' : D_CH.test(u) ? 'E' : 'N');
  const r = cls.filter(c => c === 'R').length, l = cls.filter(c => c === 'L').length;
  const P = !r ? 'L' : !l ? (r ? 'R' : 'L') : (docDir || (r >= l ? 'R' : 'L'));
  // "0.5", "24-48": a dot / dash / comma between digits is part of the number
  for (let i = 1; i < cls.length - 1; i++) if (cls[i] === 'N' && /^[.,:\-–\/]$/.test(units[i]) && cls[i - 1] === 'E' && cls[i + 1] === 'E') cls[i] = 'E';
  // "H2S", "CO2": digits touching Latin letters belong to that word
  for (let i = 0; i < cls.length; i++) if (cls[i] === 'E' && (cls[i - 1] === 'L' || cls[i + 1] === 'L')) cls[i] = 'L';
  for (let i = cls.length - 1; i >= 0; i--) if (cls[i] === 'E' && (cls[i - 1] === 'L' || cls[i + 1] === 'L')) cls[i] = 'L';
  // in a right-to-left line, numbers count as right-to-left for the spaces and dots around them
  const strong = c => c === 'E' ? (P === 'R' ? 'R' : 'L') : c;
  // neutrals take the direction of their neighbours when both sides agree, else the paragraph's
  const res = cls.slice();
  for (let i = 0; i < res.length; i++) {
    if (res[i] !== 'N') continue;
    let a = i - 1; while (a >= 0 && cls[a] === 'N') a--;
    let b = i + 1; while (b < cls.length && cls[b] === 'N') b++;
    const A = a >= 0 ? strong(cls[a]) : P, B = b < cls.length ? strong(cls[b]) : P;
    res[i] = A === B ? A : P;
  }
  const runs = [];
  res.forEach((d, i) => { const last = runs[runs.length - 1]; if (last && last.d === d) last.u.push(units[i]); else runs.push({ d, u: [units[i]] }); });
  runs.forEach(run => { if (run.d === 'R') run.u = run.u.reverse().map(u => u.length === 1 && MIRROR[u] ? MIRROR[u] : u); });
  if (P === 'R') runs.reverse();
  return runs.map(run => run.u.join('')).join('');
}
async function glyphLines(pdf) {
  const O = pdfjsLib.OPS, lines = [];
  let ops = 0, single = 0;
  for (let p = 1; p <= pdf.numPages; p++) {
    const page = await pdf.getPage(p);
    const ol = await page.getOperatorList();
    const boldFont = {};
    const isBold = fn => { if (!(fn in boldFont)) { try { const f = page.commonObjs.get(fn); boldFont[fn] = /bold|black|heavy|semibold/i.test((f && (f.name || f.loadedName)) || ''); } catch { boldFont[fn] = false; } } return boldFont[fn]; };
    let tm = [1, 0, 0, 1, 0, 0], lm = tm.slice(), font = '', fs = 1, leading = 0;
    const pageLines = [];
    const move = (tx, ty) => { lm = [lm[0], lm[1], lm[2], lm[3], lm[4] + tx * lm[0] + ty * lm[2], lm[5] + tx * lm[1] + ty * lm[3]]; tm = lm.slice(); };
    for (let i = 0; i < ol.fnArray.length; i++) {
      const fn = ol.fnArray[i], a = ol.argsArray[i];
      if (fn === O.beginText) { tm = [1, 0, 0, 1, 0, 0]; lm = tm.slice(); }
      else if (fn === O.setFont) { font = a[0]; fs = a[1]; }
      else if (fn === O.setTextMatrix) { tm = a.slice(); lm = a.slice(); }
      else if (fn === O.moveText) move(a[0], a[1]);
      else if (fn === O.setLeadingMoveText) { leading = -a[1]; move(a[0], a[1]); }
      else if (fn === O.setLeading) leading = a[0];
      else if (fn === O.nextLine) move(0, -leading);
      else if (fn === O.showText || fn === O.showSpacedText) {
        const gl = a[0] || []; ops++; if (gl.filter(g => g && typeof g === 'object').length === 1) single++;
        const size = Math.abs(fs * (tm[3] || tm[0] || 1));
        for (const g of gl) {
          if (typeof g === 'number') { tm[4] -= g / 1000 * fs * tm[0]; continue; }
          const u = g ? (g.unicode || '') : ' ', w = (g && g.width ? g.width : 0) / 1000 * fs * tm[0];
          if (u) {
            let line = pageLines.slice(-6).reverse().find(L => Math.abs(L.y - tm[5]) < size * 0.5);
            if (!line) { line = { y: tm[5], size, g: [] }; pageLines.push(line); }
            line.g.push({ u, x: tm[4], w, bold: isBold(font) });
          }
          tm[4] += w;
        }
      }
    }
    pageLines.forEach(L => {
      L.g.sort((a, b) => a.x - b.x);
      const units = []; let chars = 0, boldChars = 0, prev = null;
      for (const g of L.g) {
        const gap = prev ? g.x - (prev.x + prev.w) : 0;
        const bothAr = prev && R_CH.test(prev.u) && R_CH.test(g.u);
        if (prev && prev.u !== ' ' && g.u !== ' ' && gap > L.size * (bothAr ? 0.5 : 0.25)) units.push(' ');
        units.push(g.u.replace(/\u0000/g, '')); const n = g.u.trim().length; chars += n; if (g.bold) boldChars += n; prev = g;
      }
      lines.push({ units, page: p, chars, boldChars });
    });
  }
  const all = lines.flatMap(l => l.units).join('');
  const docDir = (all.match(/[\u0600-\u06FF]/g) || []).length >= (all.match(/[A-Za-z]/g) || []).length ? 'R' : 'L';
  lines.forEach(l => { l.t = visualToLogical(l.units, docDir); delete l.units; });
  return { lines, oneShape: ops ? single / ops : 0 };
}
async function qbPdfLines(buf) {
  pdfjsLib.GlobalWorkerOptions.workerSrc = 'https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/build/pdf.worker.min.js';
  const pdf = await pdfjsLib.getDocument({ data: buf, cMapUrl: 'https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/cmaps/', cMapPacked: true,
    standardFontDataUrl: 'https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/standard_fonts/' }).promise;
  let lines = [];
  try { lines = (await glyphLines(pdf)).lines; } catch (e) { console.warn('shape reader failed, using text reader', e); lines = []; }
  if (!lines.some(l => l.t.trim())) lines = await textLines(pdf);
  return finishPdfLines(lines, pdf.numPages);
}
async function textLines(pdf) {
  const lines = [];
  for (let p = 1; p <= pdf.numPages; p++) {
    const page = await pdf.getPage(p);
    try { await page.getOperatorList(); } catch {}
    const tc = await page.getTextContent();
    const isBold = fn => { try { const f = page.commonObjs.get(fn); return /bold|black|heavy|semibold/i.test((f && (f.name || f.loadedName)) || ''); } catch { return false; } };
    let cur = null, prev = null;
    const push = () => { if (cur && cur.t.trim()) lines.push(cur); cur = null; prev = null; };
    for (const it of tc.items) {
      if (!('str' in it)) continue;
      const size = Math.hypot(it.transform[2], it.transform[3]) || it.height || 10;
      const x = it.transform[4], y = it.transform[5], w = it.width || 0;
      if (cur && Math.abs(y - cur.y) > Math.max(2, size * 0.6)) push();
      if (!cur) cur = { t: '', y, page: p, chars: 0, boldChars: 0 };
      if (prev && it.str && !/\s$/.test(cur.t) && !/^\s/.test(it.str)) {
        const gap = Math.min(Math.abs(x - (prev.x + prev.w)), Math.abs(prev.x - (x + w)));
        if (gap > size * 0.15) cur.t += ' ';
      }
      cur.t += it.str;
      const n = it.str.replace(/\s/g, '').length;
      cur.chars += n; if (n && isBold(it.fontName)) cur.boldChars += n;
      if (it.str.trim()) prev = { x, w };
      if (it.hasEOL) push();
    }
    push();
  }
  return lines;
}
function finishPdfLines(lines, numPages) {
  lines.forEach(l => { l.t = clean(l.t); });   // letter shapes (ﺳﺆال) -> normal Arabic letters before any check
  const all = lines.map(l => l.t).join(' ');
  if (!all.replace(/\s/g, '').length) throw new Error('No text in this PDF: it is a scan or a photo. Ask the student for the Word file, or a PDF made from Word / Google Docs.');
  const ctrl = (all.match(/[\u0000-\u0008\u000e-\u001f]/g) || []).length;
  const arTok = all.match(/[\u0600-\u06FF]+/g) || [];
  // single scattered letters mean broken fonts (option letters أ ب ج د and "و" are normal)
  if (ctrl > 5 || (arTok.length > 50 && arTok.filter(t => t.length === 1 && !/^[أابجدهو]$/.test(t)).length / arTok.length > 0.18))
    throw new Error('This PDF\'s text is scrambled inside the file (broken fonts). Ask the student for the Word file.');
  const hkey = t => t.replace(/[\d٠-٩]+/g, '#');
  const seen = {}; lines.forEach(l => { l.t = fixLamAlef(clean(l.t)); (seen[hkey(l.t)] = seen[hkey(l.t)] || new Set()).add(l.page); });
  return lines.filter(l => !/^[\d٠-٩\s\-–/|.]+$/.test(l.t) && !(numPages >= 3 && seen[hkey(l.t)].size >= 3 && l.t.length < 80))
    .map(l => ({ t: l.t, bold: l.chars > 0 && l.boldChars >= l.chars * 0.6 }));
}
async function qbDocxLines(buf) {
  const res = await mammoth.convertToHtml({ arrayBuffer: buf });
  const doc = new DOMParser().parseFromString(res.value, 'text/html');
  const out = [];
  // "1<tab>text" / "a<tab>text": numbering typed or exported with tabs
  const txt = el => clean((el.textContent || '').replace(/^\s*([0-9٠-٩]{1,3}|[A-Ea-e]|أ|ب|ج|د|هـ)\t+/, '$1) '));
  const bold = el => { const t = txt(el).replace(/\s/g, ''); if (!t) return false; const b = [...el.querySelectorAll('strong,b')].map(txt).join('').replace(/\s/g, ''); return b.length >= t.length * 0.8; };
  const list = (l, depth) => {
    let k = 0;
    [...l.children].forEach(li => {
      if (li.tagName !== 'LI') return;
      k++;
      const own = li.cloneNode(true); own.querySelectorAll('ul,ol').forEach(x => x.remove());
      const t = txt(own);
      if (t) out.push({ t, bold: bold(own), list: { depth, k, ordered: l.tagName === 'OL' } });
      li.querySelectorAll(':scope > ul, :scope > ol').forEach(s => list(s, depth + 1));
    });
  };
  const walk = el => [...el.children].forEach(c => {
    if (c.tagName === 'UL' || c.tagName === 'OL') return list(c, 0);
    if (c.tagName === 'TABLE') { c.querySelectorAll('tr').forEach(tr => { const cells = [...tr.children].map(txt).filter(Boolean); if (cells.length) out.push({ t: cells.join(' | '), bold: false }); }); return; }
    if (/^(P|H[1-6])$/.test(c.tagName)) { const t = txt(c); if (t) out.push({ t, bold: bold(c) }); return; }
    walk(c);
  });
  walk(doc.body);
  if (!out.length) throw new Error('This Word file has no text.');
  return out;
}

/* ---------------- finding questions, options and answers ---------------- */
const RE = {
  q: /^(?:(?:Q|س|سؤال|السؤال)\s*)?\(?([0-9٠-٩]{1,3})\s*[).\-–:]\s*(.+)$/i,
  qWord: /^(?:Q|س|سؤال|السؤال)\s*([0-9٠-٩]{0,3})\s*[).\-–:]\s*(.+)$/i,
  opt: /^\(?([A-Ea-e]|أ|ا|ب|ج|د|هـ|ه)\s*[).\-–:]\s*(.+)$/,
  ans: /^(?:correct answer|answer|ans|الإجابة الصحيحة|الاجابة الصحيحة|الإجابة|الاجابة|الجواب|الحل)\s*[:：\-–]?\s*(.+)$/i,
  keyHead: /^(?:الحل\s*$|answer key|answers key|answers|key|مفتاح الإجابات?|مفتاح الاجابات?|مفتاح الحل|الإجابات|الاجابات|الأجوبة|الاجوبة|الحلول|سلم التصحيح|سلم الإجابة)\s*[:：]?\s*/i,
  tfHead: /(صح\s*(أو|أم|او|ام|\/)\s*خطأ|صح\s*(أو|أم|او|ام|\/)\s*خطا|true\s*(or|\/)\s*false|\bT\s*\/\s*F\b)/i,
  mcqHead: /(اختر الإجابة|اختر الاجابة|اختيار من متعدد|multiple choice|\bMCQs?\b|choose the (correct|best))/i,
  mark: /\s*(?:[✓✔☑√]|\(\s*\*\s*\)|\(\s*(?:correct|صحيح|صح)\s*\))\s*/gi,
  tfTail: /\s*(?:[(\[]\s*(صح|صحيح|خطأ|خطا|غلط|true|false|T|F|✓|✔|✗|✘|×)\s*[)\]]|[-–:]\s*(صح|صحيح|خطأ|خطا|غلط|true|false))\s*\.?$/i
};
function tfValue(s) {
  s = clean(String(s || '')).replace(/[().\[\]]/g, '').trim();
  if (/^(صح|صحيح|ص|true|t|✓|✔|correct|right)$/i.test(s)) return 'true';
  if (/^(خطأ|خطا|غلط|خ|false|f|✗|✘|×|wrong)$/i.test(s)) return 'false';
  return '';
}
function letterIndex(k) {
  k = String(k).trim();
  if (/^[A-Ea-e]$/.test(k)) return k.toUpperCase().charCodeAt(0) - 65;
  if (k in AR_LET) return AR_LET[k];
  if (/^[0-9٠-٩]$/.test(k)) return +toLat(k) - 1;
  return -1;
}
/* "A) x  B) y  C) z" written on one line */
function splitInline(t) {
  for (const re of [/(^|\s)\(?([A-Ea-e])\s*\)\s*/g, /(^|\s)\(?(أ|ب|ج|د|هـ)\s*[)\-]\s*/g]) {
    const ms = [...t.matchAll(re)];
    if (ms.length < 2) continue;
    const idx = ms.map(m => letterIndex(m[2]));
    if (idx[0] !== 0 || !idx.every((v, i) => v === i)) continue;
    const head = t.slice(0, ms[0].index).trim();
    const opts = ms.map((m, i) => ({ k: m[2], t: t.slice(m.index + m[0].length, i + 1 < ms.length ? ms[i + 1].index : undefined).trim() }));
    return { head, opts };
  }
  return null;
}
function continueInline(q, t) {
  for (const re of [/(^|\s)\(?([A-Ea-e])\s*\)\s*/g, /(^|\s)\(?(أ|ب|ج|د|هـ)\s*[)\-]\s*/g]) {
    const ms = [...t.matchAll(re)];
    if (!ms.length || letterIndex(ms[0][2]) !== q.opts.length || !ms.every((m, i) => letterIndex(m[2]) === q.opts.length + i)) continue;
    const before = t.slice(0, ms[0].index).trim();
    if (before && !q.opts.length) return false;
    if (before) q.opts[q.opts.length - 1].t = clean(q.opts[q.opts.length - 1].t + ' ' + before);
    ms.forEach((m, i) => addOpt(q, m[2], t.slice(m.index + m[0].length, i + 1 < ms.length ? ms[i + 1].index : undefined).trim(), false));
    return true;
  }
  return false;
}
function newQ(num, text, tf) { return { id: ++qb.seq, num, text: clean(text), opts: [], ansRaw: '', ansFrom: '', tfSection: tf, numericOpts: false }; }
function addOpt(q, k, t, bold) {
  let marked = false;
  t = t.replace(RE.mark, () => { marked = true; return ' '; });
  if (/^\*\s*|\s*\*$/.test(t)) { marked = true; t = t.replace(/^\*\s*|\s*\*$/g, ''); }
  q.opts.push({ t: clean(t), bold: !!bold, marked });
}

function parseQuestions(lines) {
  const qs = [], loose = [], keyText = [];
  let cur = null, inKey = false, tf = false, m;
  const push = () => { if (cur) qs.push(cur); cur = null; };
  for (const L of lines) {
    let t = clean(L.t); if (!t) continue;
    if (inKey) { keyText.push(t); continue; }
    if (RE.keyHead.test(t) && !RE.q.test(t) && t.length < 400) { push(); inKey = true; keyText.push(t.replace(RE.keyHead, '')); continue; }
    if (RE.tfHead.test(t) && t.length < 90 && !RE.q.test(t)) { push(); tf = true; continue; }
    if (RE.mcqHead.test(t) && t.length < 90 && !RE.q.test(t)) { push(); tf = false; continue; }
    if ((m = t.match(RE.ans)) && cur) { cur.ansRaw = m[1].trim(); cur.ansFrom = 'Answer line'; continue; }

    // Word lists: first level = questions, deeper levels = options
    if (L.list && !RE.q.test(t) && !RE.opt.test(t)) {
      const { depth, k, ordered } = L.list;
      if (depth >= 1 && cur) { addOpt(cur, LET[k - 1] || String(k), t, L.bold); continue; }
      if (depth === 0 && cur && !cur.opts.length && /[?؟:]$/.test(cur.text) && !ordered) { addOpt(cur, LET[cur.opts.length], t, L.bold); continue; }
      if (depth === 0 && ordered) { push(); cur = newQ(k, t, tf); continue; }
    }

    if ((m = t.match(RE.q)) || (m = t.match(RE.qWord))) {
      const n = m[1] ? +toLat(m[1]) : null;
      const delim = (t.match(/^(?:(?:Q|س|سؤال|السؤال)\s*)?\(?[0-9٠-٩]{1,3}\s*([).\-–:])/i) || [])[1] || '';
      // "1) 2) 3)" used as options under a numbered question
      // "1) 2) 3)" used as options: only under a question still waiting for its options, never a line that reads like a question
      const waiting = cur && !cur.tfSection && !RE.tfTail.test(cur.text) && (cur.numericOpts || (!cur.opts.length && /[?؟:]$/.test(cur.text)));
      const looksLikeOption = n != null && n === cur?.opts.length + 1 && cur.opts.length < 6 && !/^(Q|س|سؤال|السؤال)/i.test(t) && !/[?؟:]$/.test(m[2]);
      const differs = cur && (cur.numericOpts || n !== cur.num + 1 || (cur.delim && delim && delim !== cur.delim));
      if (waiting && looksLikeOption && differs) {
        cur.numericOpts = true; addOpt(cur, String(n), m[2], L.bold); continue;
      }
      push();
      const text = m[2];
      const inl = splitInline(text);
      cur = newQ(n, inl ? inl.head : text, tf); cur.delim = delim;
      if (inl) inl.opts.forEach(o => addOpt(cur, o.k, o.t, false));
      continue;
    }
    if ((m = t.match(RE.opt)) && cur) {
      if (continueInline(cur, t)) continue;
      const inl = splitInline(t);
      if (inl && !inl.head) inl.opts.forEach(o => addOpt(cur, o.k, o.t, false));
      else addOpt(cur, m[1], m[2], L.bold);
      continue;
    }
    if (cur && /^[•●▪◦\-–]\s+/.test(t) && (cur.opts.length || /[?؟:]$/.test(cur.text))) { addOpt(cur, LET[cur.opts.length], t.replace(/^[•●▪◦\-–]\s+/, ''), L.bold); continue; }
    if (cur && !cur.opts.length && tfValue(t)) { cur.ansRaw = t; cur.ansFrom = 'Answer line'; continue; }
    if (cur && cur.opts.length && continueInline(cur, t)) continue;
    if (cur) { if (cur.opts.length) cur.opts[cur.opts.length - 1].t += ' ' + t; else cur.text += ' ' + t; continue; }
    loose.push(t);
  }
  push();
  const key = parseKey(keyText);
  qs.forEach(q => finalize(q, key));
  return { qs, loose, keyCount: key.size };
}
function parseKey(lines) {
  const key = new Map();
  const tok = '([A-Ea-e]|أ|ب|ج|د|هـ|ه|صح|صحيح|خطأ|خطا|true|false|T|F|✓|✔|✗|✘)';
  const row = new RegExp('^([0-9٠-٩]{1,3})\\s*[).\\-–:|=]?\\s*\\(?\\s*' + tok + '\\s*\\)?(?:\\s*[|:\\-–]?\\s+(.+))?$');
  const many = new RegExp('([0-9٠-٩]{1,3})\\s*[).\\-–:|=]?\\s*\\(?\\s*' + tok + '(?![A-Za-z\\u0600-\\u06FF])', 'g');
  for (const line of lines) {
    const t = clean(line), m = t.match(row);
    if (m) { const n = +toLat(m[1]); if (!key.has(n)) key.set(n, { k: m[2], text: (m[3] || '').replace(/^[|\s]+/, '').trim() }); continue; }
    for (const x of t.matchAll(many)) { const n = +toLat(x[1]); if (!key.has(n)) key.set(n, { k: x[2], text: '' }); }
  }
  return key;
}
function finalize(q, key) {
  q.text = clean(q.text);
  // true / false
  const tfOpts = q.opts.length === 2 && tfValue(q.opts[0].t) && tfValue(q.opts[1].t) && tfValue(q.opts[0].t) !== tfValue(q.opts[1].t);
  let tail = '';
  q.text = q.text.replace(RE.tfTail, (_, a, b) => { tail = a || b; return ''; }).trim();
  if (/[✓✔]\s*$/.test(q.text)) { tail = '✓'; q.text = q.text.replace(/[✓✔]\s*$/, '').trim(); }
  if (/[✗✘×]\s*$/.test(q.text)) { tail = '✗'; q.text = q.text.replace(/[✗✘×]\s*$/, '').trim(); }
  const keyRow = q.num != null ? key.get(q.num) : undefined, keyVal = keyRow && keyRow.k;
  if (tfOpts || (!q.opts.length && (q.tfSection || tail || tfValue(q.ansRaw) || (keyVal && tfValue(keyVal))))) {
    q.type = 'true_false';
    const markedOpt = tfOpts ? q.opts.find(o => o.marked) : null;
    q.answer = tfValue(tail) || tfValue(q.ansRaw) || (markedOpt ? tfValue(markedOpt.t) : '') || (keyVal ? tfValue(keyVal) : '');
    q.ansFrom = tail ? 'Mark after the statement' : tfValue(q.ansRaw) ? 'Answer line' : markedOpt ? '✓ mark' : keyVal ? 'Answer key' : '';
    q.opts = [];
  } else {
    q.type = 'multiple_choice';
    let i = -1, from = '';
    if (q.ansRaw) {
      const a = q.ansRaw.replace(/^[(\[]|[)\].]$/g, '').trim();
      i = letterIndex(a.split(/[\s).\-]/)[0]);
      if (i < 0 || i >= q.opts.length) { const na = norm(a); i = q.opts.findIndex(o => norm(o.t) === na || (na.length > 3 && norm(o.t).includes(na))); }
      if (i >= 0) from = 'Answer line';
    }
    if (i < 0) { const mk = q.opts.map((o, j) => o.marked ? j : -1).filter(j => j >= 0); if (mk.length === 1) { i = mk[0]; from = '✓ mark'; } }
    if (i < 0 && keyRow) {
      // the key's answer text decides; its letter is the fallback
      const nt = keyRow.text ? norm(keyRow.text) : '';
      const byText = nt ? q.opts.findIndex(o => norm(o.t) === nt) : -1;
      const j = letterIndex(keyVal);
      if (byText >= 0) { i = byText; from = 'Answer key'; }
      else if (j >= 0 && j < q.opts.length && (!nt || norm(q.opts[j].t).includes(nt) || nt.includes(norm(q.opts[j].t)))) { i = j; from = 'Answer key'; }
      else if (nt) q.keyMismatch = 'The answer key says "' + keyRow.text + '" (' + keyVal + '), which doesn\'t match the options';
    }
    if (i < 0) { const b = q.opts.map((o, j) => o.bold ? j : -1).filter(j => j >= 0); if (b.length === 1 && q.opts.length > 2) { i = b[0]; from = 'Bold option'; } }
    q.answer = i; q.ansFrom = from;
  }
  qbCheck(q);
  return q;
}
function qbCheck(q) {
  q.errors = [];
  if (!q.text) q.errors.push('Question text is empty');
  if (q.type === 'multiple_choice') {
    if (q.opts.length < 2) q.errors.push('Found ' + q.opts.length + ' option(s): needs at least 2');
    const seen = new Set(); q.opts.forEach(o => { const k = norm(o.t); if (seen.has(k)) q.errors.push('Two options are the same'); seen.add(k); if (!o.t) q.errors.push('An option is empty'); });
    if (q.keyMismatch && !(q.answer >= 0)) q.errors.push(q.keyMismatch);
    if (!(q.answer >= 0 && q.answer < q.opts.length)) q.errors.push('No correct answer found: pick it');
  } else if (!q.answer) q.errors.push('No answer found: tap True or False');
  q.ready = !q.errors.length;
}

/* ---------------- result screen ---------------- */
function answerText(q) {
  if (q.type === 'true_false') return q.answer === 'true' ? 'صح – True' : q.answer === 'false' ? 'خطأ – False' : '';
  return q.answer >= 0 ? q.opts[q.answer].t : '';
}
function qbRender() {
  const n = qb.list.length, ready = qb.list.filter(q => q.ready).length, todo = qb.list.filter(q => !q.ready);
  $('#qbSummary').innerHTML = !n ? ''
    : ready === n ? '<span class="g">✓ ' + n + ' questions, all with answers.</span> Ready to download.'
    : '<b>' + ready + ' of ' + n + '</b> questions ready. <span class="r">' + todo.length + ' need an answer</span>: pick it below, or download without them.';
  // only the questions the file didn't answer
  $('#qbFix').innerHTML = todo.map(q => {
    let h = '<div class="fix" data-id="' + q.id + '"><div class="qtext" dir="auto">' + (q.num != null ? q.num + '. ' : '') + esc(q.text || '(empty)') + '</div>';
    if (q.type === 'multiple_choice' && q.opts.length >= 2) h += '<select dir="auto" data-pick><option value="">Pick the correct answer…</option>' + q.opts.map((o, j) => '<option value="' + j + '">' + LET[j] + ') ' + esc(o.t) + '</option>').join('') + '</select>';
    else if (q.type === 'true_false') h += '<select dir="auto" data-pick><option value="">Pick the correct answer…</option><option value="true">صح – True</option><option value="false">خطأ – False</option></select>';
    else h += '<p class="hint r">' + esc(q.errors[0]) + '. Fix it in the file and upload again, or leave it out.</p>';
    return h + '<button class="link" data-del>Leave this question out</button></div>';
  }).join('');
  // Excel-style preview
  $('#qbTableTitle').textContent = 'See all ' + n + ' questions';
  $('#qbTable').innerHTML = '<thead><tr><th>#</th><th>Question</th><th>Choices</th><th>Answer</th></tr></thead><tbody>' + qb.list.map((q, i) =>
    '<tr class="' + (q.ready ? '' : 'miss') + '"><td>' + (i + 1) + '</td><td dir="auto">' + esc(q.text) + '</td><td dir="auto">' +
    (q.type === 'true_false' ? '<i>True / False</i>' : q.opts.map((o, j) => '<div' + (j === q.answer ? ' class="ans"' : '') + '>' + LET[j] + ') ' + esc(o.t) + '</div>').join('')) +
    '</td><td dir="auto" class="ans">' + (esc(answerText(q)) || '<span class="r">missing</span>') + '</td></tr>').join('') + '</tbody>';
  ['#q2', '#q3'].forEach(s => $(s).classList.toggle('hidden', !n));
  $('#qbExport').disabled = !ready;
  $('#qbExportHint').textContent = ready && ready < n ? 'The file will have ' + ready + ' questions; the ' + (n - ready) + ' without an answer are left out.' : '';
}
function qbFixEvent(e) {
  const box = e.target.closest('.fix'); if (!box) return;
  const q = qb.list.find(x => x.id === +box.dataset.id); if (!q) return;
  if (e.type === 'change' && e.target.matches('[data-pick]') && e.target.value !== '') {
    q.answer = q.type === 'true_false' ? e.target.value : +e.target.value; q.ansFrom = 'picked'; qbCheck(q); qbRender();
  }
  if (e.type === 'click' && e.target.matches('[data-del]')) { qb.list = qb.list.filter(x => x !== q); qbRender(); }
}

/* ---------------- Excel in the dashboard's import format ---------------- */
// QuestionsImport.php reads columns by position and splits choices on ",": a comma inside an option would break it in two
const safe = s => /[\u0600-\u06FF]/.test(s) ? s.replace(/,/g, '،') : s.replace(/,/g, ';');
function qbRows() {
  const level = $('#qbLevel').value, status = $('#qbStatus').value;
  const rows = [['type', 'level', 'status', 'question_text', 'choices', 'correct_answer', 'score', 'quiz_usage_count', 'is_active']];
  qb.list.filter(q => q.ready).forEach(q => {
    if (q.type === 'multiple_choice') {
      const ch = q.opts.map(o => safe(o.t));
      rows.push(['multiple_choice', level, status, q.text, ch.join(','), ch[q.answer], 1, 0, 1]);
    } else rows.push(['true_false', level, status, q.text, '', q.answer, 1, 0, 1]);
  });
  return rows;
}
function qbExport() {
  const ws = XLSX.utils.aoa_to_sheet(qbRows());
  ws['!cols'] = [{ wch: 16 }, { wch: 12 }, { wch: 12 }, { wch: 60 }, { wch: 60 }, { wch: 30 }, { wch: 6 }, { wch: 8 }, { wch: 8 }];
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'Questions');
  const name = (($('#qbSubject').value.trim() || qb.fileName.replace(/\.(pdf|docx)$/i, '') || 'Questions').replace(/[\\/:*?"<>|]/g, '')) + ' - questions.xlsx';
  XLSX.writeFile(wb, name, { bookSST: true }); // shared strings, like files saved by Excel
}

/* ---------------- wiring ---------------- */
function qbLoad(lines) {
  qb.seq = 0;
  const r = parseQuestions(lines);
  qb.list = r.qs; qb.loose = r.loose;
  if (!r.qs.length) { status('#qbLoadStatus', '✕ No numbered questions found. Questions should start with a number (1. / 1- / س1) and options with أ) ب) or A) B).', 'err'); qbRender(); return; }
  status('#qbLoadStatus', '', '');
  qbRender();
  $('#q3').scrollIntoView({ behavior: 'smooth', block: 'start' });
}
document.addEventListener('DOMContentLoaded', () => {
  ['qbLevel', 'qbStatus'].forEach(k => { const el = $('#' + k); try { const v = localStorage.getItem('sh_' + k); if (v) el.value = v; } catch {} el.addEventListener('change', () => { try { localStorage.setItem('sh_' + k, el.value); } catch {} }); });
  $('#qbFile').addEventListener('change', async e => {
    const f = e.target.files[0]; if (!f) return;
    qb.fileName = f.name; $('#qbFileName').textContent = f.name;
    $('#qbSubject').value = f.name.replace(/\.(pdf|docx)$/i, '');
    status('#qbLoadStatus', 'Reading the questions…');
    try {
      const buf = await f.arrayBuffer();
      const isPdf = /\.pdf$/i.test(f.name) || f.type === 'application/pdf';
      if (!isPdf && !/\.docx$/i.test(f.name)) throw new Error('Please upload a .pdf or .docx file.');
      qbLoad(isPdf ? await qbPdfLines(buf) : await qbDocxLines(buf));
    } catch (err) { console.error(err); qb.list = []; qbRender(); status('#qbLoadStatus', '✕ ' + err.message, 'err'); }
    e.target.value = '';
  });
  $('#qbFix').addEventListener('change', qbFixEvent);
  $('#qbFix').addEventListener('click', qbFixEvent);
  $('#qbExport').onclick = qbExport;
});
