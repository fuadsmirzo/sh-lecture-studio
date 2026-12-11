'use strict';
/* Students Heaven Lecture Studio
   Word/PDF -> "SH markup" -> Students Heaven design -> PDF (via the phone's print/Save as PDF).
   Every word in the result is checked against the original file; new words block the PDF. */

const $ = s => document.querySelector(s);
const state = { md: '', srcMd: '', srcToks: [], outToks: [], images: {}, imgN: 0, addedIdx: new Set(), addRuns: [], missRuns: [], missN: 0, missHard: false, ack: false };

/* ---------------- word normalisation (used by the checker) ---------------- */
function norm(w) {
  w = w.normalize('NFKC').toLowerCase();
  w = w.replace(/[\u064B-\u065F\u0670\u0640\u200c\u200d\u200e\u200f]/g, '');
  w = w.replace(/[أإآٱ]/g, 'ا').replace(/ى/g, 'ي').replace(/ة/g, 'ه').replace(/ؤ/g, 'و').replace(/ئ/g, 'ي');
  w = w.replace(/[٠-٩]/g, d => String(d.charCodeAt(0) - 0x660)).replace(/[۰-۹]/g, d => String(d.charCodeAt(0) - 0x6F0));
  return w.replace(/^اال/, 'الا').replace(/^لال/, 'للا');
}
/* PDFs often store the lam-alef ligature backwards: "االستتباب" -> "الاستتباب", "لألنسجة" -> "للأنسجة" */
function fixLamAlef(s) {
  return s.replace(/(^|[\s(«"'\-–/])ا([اأإآ])ل/g, '$1ال$2').replace(/(^|[\s(«"'\-–/])ل([اأإآ])ل/g, '$1لل$2');
}
/* words, plus symbols that carry meaning in science notes (a flipped > or ↑ changes the fact) */
const WORD_RE = /[\p{L}\p{N}\p{M}]+|[↑↓→←↔⇒⇐⇔⟶⟵><=≥≤≠≈±%+−×÷]/gu;
function wordList(text) {
  const out = [];
  for (const m of text.normalize('NFKC').matchAll(WORD_RE)) { const n = norm(m[0]); if (n) out.push({ raw: m[0], n }); }
  return out;
}
/* ---------------- renderer: SH markup -> HTML in the house style ---------------- */
const esc = s => s.replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
function escHl(s, hl) {
  return s.replace(/[\p{L}\p{N}\p{M}]+|[^\p{L}\p{N}\p{M}]+/gu, tok => {
    return esc(tok);
  });
}
function inline(s, hl) {
  let parts = s.split('**');
  if (parts.length % 2 === 0) { const last = parts.pop(); parts[parts.length - 1] += '**' + last; }
  return parts.map((p, i) => { const h = escHl(p, hl); return i % 2 ? '<r>' + h + '</r>' : h; }).join('').replace(/\s*\/\/\s*/g, '<br>')
    // "(Diagnostic Workflow)" keeps its brackets the right way round, even at the end of an Arabic line
    .replace(/\(([A-Za-z][^()<>\u0600-\u06FF]*)\)/g, '<bdi dir="ltr">($1)</bdi>')
    .replace(/\uE000/g, hl ? '<mark class="add">' : '').replace(/\uE001/g, hl ? '</mark>' : '');
}
function render(md, hl) {
  const L = md.replace(/\r/g, '').split('\n'); const n = L.length;
  // add 1, 2, 3… only when the lecture doesn't number its own chapters
  const numbering = $('#numbering').checked && !/^#\s+[\d٠-٩]+\s*[.)\-]/m.test(md);
  let h = head(), i = 0, sec = 0, m;
  while (i < n) {
    const t = L[i].trim();
    if (!t || /^-{3,}$/.test(t) || /^```/.test(t)) { i++; continue; }
    if ((m = t.match(/^!\[img(\d+)\]$/))) { const src = state.images[m[1]]; if (src) h += '<div class="fig"><img src="' + src + '" alt=""></div>'; i++; continue; }
    if ((m = t.match(/^(#{1,3})\s+(.*)$/))) {
      const lvl = m[1].length, txt = m[2];
      if (lvl === 1) { sec++; const num = numbering && !/^[\d٠-٩]+\s*[.)\-]/.test(txt) ? sec + '. ' : ''; h += '<h2>' + num + '<bdi>' + inline(txt, hl) + '</bdi></h2>'; }
      else h += '<h' + (lvl + 1) + '>' + inline(txt, hl) + '</h' + (lvl + 1) + '>';
      i++; continue;
    }
    if (t.startsWith('|')) {
      const rows = [];
      while (i < n && L[i].trim().startsWith('|')) {
        const r = L[i].trim(); i++;
        if (/^\|[\s:\-|]+\|?$/.test(r)) continue;
        rows.push(r.replace(/^\|/, '').replace(/\|$/, '').split('|').map(c => c.trim()));
      }
      const cols = Math.max(...rows.map(r => r.length));
      const pad = r => { while (r.length < cols) r.push(''); return r; };
      const [hd, ...body] = rows.map(pad);
      h += '<table><thead><tr>' + hd.map(c => '<th>' + inline(c, hl) + '</th>').join('') + '</tr></thead><tbody>' +
        body.map(r => '<tr>' + r.map(c => '<td>' + inline(c, hl) + '</td>').join('') + '</tr>').join('') + '</tbody></table>';
      continue;
    }
    if (t.startsWith('>')) {
      const warn = t.startsWith('>!'); const parts = [];
      while (i < n && L[i].trim().startsWith('>')) { parts.push(inline(L[i].trim().replace(/^>!?\s*/, ''), hl)); i++; }
      h += '<div class="' + (warn ? 'warn' : 'note') + '">' + parts.join('<br>') + '</div>';
      continue;
    }
    if (/^(--?|•)\s+/.test(t)) {
      let out = '<ul>', liOpen = false, subOpen = false;
      while (i < n && (m = L[i].trim().match(/^(--?|•)\s+(.*)$/))) {
        if (m[1] === '--') {
          if (!liOpen) { out += '<li>'; liOpen = true; }
          if (!subOpen) { out += '<ul>'; subOpen = true; }
          out += '<li>' + inline(m[2], hl) + '</li>';
        } else {
          if (subOpen) { out += '</ul>'; subOpen = false; }
          if (liOpen) out += '</li>';
          out += '<li>' + inline(m[2], hl); liOpen = true;
        }
        i++;
      }
      if (subOpen) out += '</ul>';
      if (liOpen) out += '</li>';
      h += out + '</ul>';
      continue;
    }
    if (/^[\d٠-٩]+[.)\-]\s+/.test(t)) {
      let out = '<ol>';
      while (i < n && (m = L[i].trim().match(/^([\d٠-٩]+)[.)\-]\s+(.*)$/))) { out += '<li data-n="' + esc(m[1]) + '">' + inline(m[2], hl) + '</li>'; i++; }
      h += out + '</ol>';
      continue;
    }
    h += '<p>' + inline(t, hl) + '</p>'; i++;
  }
  return h;
}
function head() {
  const t1 = $('#t1').value.trim(), t2 = $('#t2').value.trim(), t3 = $('#t3').value.trim();
  if (!t1 && !t2 && !t3) return '';
  return ((t1 || t2) ? '<div class="title">' + (t1 ? '<div class="t1">' + esc(t1) + '</div>' : '') + (t2 ? '<div class="t2">' + esc(t2) + '</div>' : '') + '</div>' : '')
    + (t3 ? '<div class="tag">' + esc(t3) + '</div>' : '');
}

/* ---------------- Word (.docx) -> SH markup ---------------- */
function inlineMd(node) {
  let s = '';
  node.childNodes.forEach(c => {
    if (c.nodeType === 3) s += c.nodeValue.replace(/\s+/g, ' ').replace(/\|/g, '/').replace(/\*\*/g, '*');
    else if (c.nodeType === 1) {
      const tag = c.tagName;
      if (tag === 'IMG' || tag === 'UL' || tag === 'OL' || tag === 'TABLE') return;
      if (tag === 'BR') { s += ' // '; return; }
      const inner = inlineMd(c);
      if ((tag === 'STRONG' || tag === 'B') && inner.trim()) s += ' **' + inner.trim() + '** ';
      else s += inner;
    }
  });
  return s.replace(/\s+/g, ' ');
}
function imgsIn(el) {
  return [...el.querySelectorAll('img')].map(img => { const id = ++state.imgN; state.images[id] = img.getAttribute('src'); return '![img' + id + ']'; });
}
function listMd(list, depth, out) {
  let k = 0;
  [...list.children].forEach(li => {
    if (li.tagName !== 'LI') return;
    k++;
    const txt = inlineMd(li).trim();
    const mark = list.tagName === 'OL' && depth === 0 ? k + '. ' : (depth === 0 ? '- ' : '-- ');
    if (txt) out.push(mark + txt);
    out.push(...imgsIn(li));
    li.querySelectorAll(':scope > ul, :scope > ol').forEach(sub => listMd(sub, depth + 1, out));
  });
}
async function docxToMd(buf) {
  const res = await mammoth.convertToHtml({ arrayBuffer: buf }, {
    convertImage: mammoth.images.imgElement(img => img.read('base64').then(b => ({ src: 'data:' + img.contentType + ';base64,' + b })))
  });
  const doc = new DOMParser().parseFromString(res.value, 'text/html');
  const out = [];
  // one-cell tables are chapter banners; when a file uses them, its own Word headings sit one level below
  const oneCell = t => t.querySelectorAll('td,th').length === 1;
  const hasBanners = [...doc.querySelectorAll('table')].some(oneCell);
  const walk = el => {
    [...el.children].forEach(c => {
      const tag = c.tagName;
      if (/^H[1-6]$/.test(tag)) { const lvl = +tag[1]; const t = inlineMd(c).replace(/\*\*/g, '').trim(); if (t) out.push('', (hasBanners ? (lvl <= 2 ? '## ' : '### ') : (lvl <= 2 ? '# ' : lvl === 3 ? '## ' : '### ')) + t); return; }
      if (tag === 'UL' || tag === 'OL') { out.push(''); listMd(c, 0, out); return; }
      if (tag === 'TABLE' && oneCell(c)) {
        const cell = c.querySelector('td,th');
        const parts = ([...cell.children].length ? [...cell.children].map(x => inlineMd(x).trim()) : [inlineMd(cell).trim()]).map(x => x.replace(/\*\*/g, '').trim()).filter(Boolean);
        const t = parts.join(' — ');
        // Students Heaven Word files: the first box is the title, a short box before the first chapter is the faculty tag
        if (!out.some(l => l.trim()) && !state.docTitle.done && parts.length) { state.docTitle.done = true;
          state.docTitle.t1 = parts.length > 1 ? parts[0] : ''; state.docTitle.t2 = parts.length > 1 ? parts.slice(1).join(' ') : parts[0]; return;
        }
        if (!out.some(l => /^# /.test(l)) && t.length <= 40 && !/^[\d٠-٩]+\s*[.)\-]/.test(t)) { state.docTitle.t3 = t; return; }
        if (t) out.push('', '# ' + t);
        out.push(...imgsIn(cell));
        return;
      }
      if (tag === 'TABLE') {
        out.push('');
        const rows = [...c.querySelectorAll('tr')].filter(tr => tr.closest('table') === c);
        rows.forEach((tr, ri) => {
          const cells = [...tr.children].map(td => [...td.children].length ? [...td.children].map(x => inlineMd(x).trim()).filter(Boolean).join(' // ') : inlineMd(td).trim());
          out.push('| ' + cells.join(' | ') + ' |');
          if (ri === 0) out.push('|' + cells.map(() => '---').join('|') + '|');
        });
        out.push(''); return;
      }
      if (tag === 'P') {
        const txt = inlineMd(c).trim();
        const plain = c.textContent.trim();
        const allBold = txt && /^\*\*[^*]+\*\*$/.test(txt);
        if (allBold && plain.length < 90 && !/[.،؛]$/.test(plain)) out.push('', '## ' + plain);
        else if (txt) out.push(txt);
        out.push(...imgsIn(c));
        return;
      }
      walk(c);
    });
  };
  walk(doc.body);
  return out.join('\n').replace(/\n{3,}/g, '\n\n').trim();
}

/* ---------------- PDF -> SH markup ---------------- */
const BULLET_RE = /^[•●▪■◦○·\-–*\uF0A7\uF0B7\uF076\uF0D8\uF0FC\uF06C\uF06E]\s*/;
async function pdfToMd(buf) {
  pdfjsLib.GlobalWorkerOptions.workerSrc = 'https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/build/pdf.worker.min.js';
  const pdf = await pdfjsLib.getDocument({
    data: buf, cMapUrl: 'https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/cmaps/', cMapPacked: true,
    standardFontDataUrl: 'https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/standard_fonts/'
  }).promise;
  const lines = [];
  for (let p = 1; p <= pdf.numPages; p++) {
    const tc = await (await pdf.getPage(p)).getTextContent();
    let cur = null, prev = null;
    const push = () => { if (cur && cur.text.trim()) lines.push(cur); cur = null; prev = null; };
    for (const it of tc.items) {
      if (!('str' in it)) continue;
      const size = Math.hypot(it.transform[2], it.transform[3]) || it.height || 10;
      const x = it.transform[4], y = it.transform[5], w = it.width || 0;
      if (cur && Math.abs(y - cur.y) > Math.max(2, size * 0.6)) push();
      if (!cur) cur = { text: '', size: 0, y, page: p };
      if (prev && it.str && !/\s$/.test(cur.text) && !/^\s/.test(it.str)) {
        const gap = Math.min(Math.abs(x - (prev.x + prev.w)), Math.abs(prev.x - (x + w)));
        if (gap > size * 0.15) cur.text += ' ';
      }
      cur.text += it.str;
      if (it.str.trim()) { cur.size = Math.max(cur.size, size); prev = { x, w }; }
      if (it.hasEOL) push();
    }
    push();
  }
  lines.forEach(l => { l.text = fixLamAlef(l.text.normalize('NFKC').replace(/\s+/g, ' ').trim()); });
  // garbled-text guard: broken embedded fonts give control characters and scattered single letters
  const all = lines.map(l => l.text).join(' ');
  const ctrl = (all.match(/[\u0000-\u0008\u000e-\u001f]/g) || []).length;
  const arTok = all.match(/[؀-ۿ]+/g) || [];
  const single = arTok.filter(t => t.length === 1).length;
  if (ctrl > 5 || (arTok.length > 50 && single / arTok.length > 0.18))
    throw new Error('This PDF\'s text is scrambled inside the file (broken fonts), so it cannot be copied word-for-word. Ask for the Word (.docx) version of this lecture.');
  // drop page numbers and headers/footers repeated on 3+ pages
  const hkey = t => t.replace(/[\d٠-٩]+/g, '#');
  const seen = {}; lines.forEach(l => { (seen[hkey(l.text)] = seen[hkey(l.text)] || new Set()).add(l.page); });
  const keep = lines.filter(l => !/^[\d٠-٩\s\-–/|.]+$/.test(l.text) && !(pdf.numPages >= 3 && seen[hkey(l.text)].size >= 3 && l.text.length < 80));
  // body font size = most common (weighted by length)
  const hist = {}; keep.forEach(l => { const k = Math.round(l.size * 2) / 2; hist[k] = (hist[k] || 0) + l.text.length; });
  const body = +Object.entries(hist).sort((a, b) => b[1] - a[1])[0]?.[0] || 10;
  const out = []; let last = null;
  for (const l of keep) {
    let t = l.text, kind = 'p';
    if (l.size >= body * 1.3 && t.length < 120) kind = 'h1';
    else if (l.size >= body * 1.12 && t.length < 120) kind = 'h2';
    else if (BULLET_RE.test(t)) { kind = 'li'; t = t.replace(BULLET_RE, ''); }
    else if (/^[\d٠-٩]+\s*[.)\-]\s*\S/.test(t)) { kind = 'ol'; t = t.replace(/^([\d٠-٩]+)\s*[.)\-]\s*/, '$1. '); }
    const close = last && last.page === l.page && Math.abs(last.y - l.y) <= l.size * 1.9;
    if (kind === 'p' && last && close && (last.kind === 'p' || last.kind === 'li' || last.kind === 'ol')) { out[out.length - 1] += ' ' + t; last = { ...l, kind: last.kind }; continue; }
    if (kind === 'h1' && last && last.kind === 'h1' && close) { out[out.length - 1] += ' ' + t; last = { ...l, kind }; continue; }
    if (kind === 'h1') out.push('', '# ' + t);
    else if (kind === 'h2') out.push('', '## ' + t);
    else if (kind === 'li') out.push('- ' + t);
    else if (kind === 'ol') out.push(t);
    else { if (last && last.kind !== 'p') out.push(''); out.push(t); }
    last = { ...l, kind };
  }
  return out.join('\n').replace(/\n{3,}/g, '\n\n').trim();
}

/* ---------------- checker: word-by-word, in order (Myers diff) ---------------- */
const MARK_A = '', MARK_B = '';
/* every lecture word in the markup, with its exact position (skips picture tags and list numbers) */
function tokens(md) {
  const out = []; let pos = 0;
  md.split('\n').forEach(line => {
    if (!/^\s*!\[img\d+\]\s*$/.test(line)) {
      const skip = (line.match(/^\s*(#{1,3}\s+|>!?\s*|--?\s+|•\s+|[\d٠-٩]+[.)\-]\s+)/) || [''])[0].length;
      for (const m of line.matchAll(WORD_RE)) {
        if (m.index < skip) continue;
        const n = norm(m[0]); if (n) out.push({ n, raw: m[0], start: pos + m.index, end: pos + m.index + m[0].length });
      }
    }
    pos += line.length + 1;
  });
  return out;
}
function diff(a, b, maxD) { // returns {addedIdx:Set(b idx), missingIdx:Set(a idx)} or null if too different
  const N = a.length, M = b.length, MAX = N + M, off = MAX + 1;
  const v = new Int32Array(2 * MAX + 3); const trace = []; let D = -1;
  for (let d = 0; d <= Math.min(MAX, maxD); d++) {
    trace.push(v.slice(off - d - 1, off + d + 2));
    for (let k = -d; k <= d; k += 2) {
      let x = (k === -d || (k !== d && v[off + k - 1] < v[off + k + 1])) ? v[off + k + 1] : v[off + k - 1] + 1;
      let y = x - k;
      while (x < N && y < M && a[x] === b[y]) { x++; y++; }
      v[off + k] = x;
      if (x >= N && y >= M) { D = d; break; }
    }
    if (D >= 0) break;
  }
  if (D < 0) return null;
  const addedIdx = new Set(), missingIdx = new Set();
  let x = N, y = M;
  for (let d = D; d >= 0; d--) {
    const s = trace[d], get = k => s[k + d + 1], k = x - y;
    const pk = (k === -d || (k !== d && get(k - 1) < get(k + 1))) ? k + 1 : k - 1;
    const px = get(pk), py = px - pk;
    while (x > px && y > py) { x--; y--; }
    if (d > 0) { if (x === px) addedIdx.add(py); else missingIdx.add(px); }
    x = px; y = py;
  }
  return { addedIdx, missingIdx };
}
function runs(idxSet, toks) { // consecutive indices -> phrases
  const ids = [...idxSet].sort((p, q) => p - q), out = [];
  ids.forEach(i => { const r = out[out.length - 1]; if (r && r.idx[r.idx.length - 1] === i - 1) r.idx.push(i); else out.push({ idx: [i] }); });
  out.forEach(r => { r.key = r.idx.map(i => toks[i].n).join(' '); r.text = r.idx.map(i => toks[i].raw).join(' '); });
  return out;
}
function setSource(md) { state.srcToks = tokens(md); }
function check() {
  const src = state.srcToks, out = tokens(state.md);
  state.outToks = out;
  let res = diff(src.map(t => t.n), out.map(t => t.n), 4000);
  let rough = false;
  if (!res) { // far too different to align: fall back to "is each word anywhere in the original"
    rough = true; const set = new Set(src.map(t => t.n));
    res = { addedIdx: new Set(out.map((t, i) => set.has(t.n) ? -1 : i).filter(i => i >= 0)), missingIdx: new Set() };
  }
  let addRuns = runs(res.addedIdx, out), missRuns = runs(res.missingIdx, src);
  // a block that was only moved (same 3+ words removed in one place, inserted in another) is not an addition
  const missByKey = new Map(); missRuns.forEach(r => { if (r.idx.length >= 3) (missByKey.get(r.key) || missByKey.set(r.key, []).get(r.key)).push(r); });
  addRuns = addRuns.filter(r => { const m = missByKey.get(r.key); if (r.idx.length >= 3 && m && m.length) { const mr = m.pop(); missRuns = missRuns.filter(x => x !== mr); return false; } return true; });
  state.addRuns = addRuns; state.missRuns = missRuns;
  state.addedIdx = new Set(addRuns.flatMap(r => r.idx));
  const addN = state.addedIdx.size, missN = missRuns.reduce((a, r) => a + r.idx.length, 0);
  state.missN = missN;

  const box = $('#checkOut'); let h = '';
  if (addN) {
    h += '<div class="verdict bad">✕ ' + addN + ' word(s) are NOT in the original lecture (marked in red in the preview). The PDF is blocked until they are removed.</div>';
    h += '<div class="words">' + addRuns.slice(0, 80).map(r => '<span>' + esc(r.text) + '</span>').join('') + (addRuns.length > 80 ? '<span>…</span>' : '') + '</div>';
    h += '<button class="btn" id="removeAdded">Remove these words</button>';
  } else h += '<div class="verdict ok">✓ No added words. Every word in the PDF comes from the original lecture.</div>';
  if (rough) h += '<div class="verdict warn" style="margin-top:12px">⚠ The text was changed so much it can only be checked roughly. Start again from the original file.</div>';
  const NEG = new Set(['لا', 'لم', 'لن', 'ليس', 'ليست', 'غير', 'عدم', 'بدون', 'دون', 'not', 'no', 'non', 'without', 'never', 'cannot'].map(norm));
  const negLost = missRuns.some(r => r.idx.some(i => NEG.has(src[i].n)));
  state.missHard = missN > Math.max(3, src.length * 0.02) || negLost;
  if (missN && state.missHard) {
    const big = missN > Math.max(3, src.length * 0.02);
    h += '<div class="verdict bad" style="margin-top:12px">✕ ' + missN + ' word(s) from the original are missing' + (negLost ? ', including a "not / لا / غير" word, which flips the meaning' : '') + '. ' +
      (big ? 'ChatGPT probably cut the lecture short. ' : '') + 'The PDF is blocked: put the missing words back by hand, or start again from step 2' + (big ? ' and send ChatGPT half the lecture at a time' : '') + '.</div>';
    h += '<div class="words miss">' + missRuns.slice(0, 80).map(r => '<span>' + esc(r.text) + '</span>').join('') + (missRuns.length > 80 ? '<span>…</span>' : '') + '</div>';
  } else if (missN) {
    h += '<div class="verdict warn" style="margin-top:12px">⚠ ' + missN + ' word(s) from the original are missing or moved. Make sure nothing important was dropped.</div>';
    h += '<div class="words miss">' + missRuns.slice(0, 80).map(r => '<span>' + esc(r.text) + '</span>').join('') + (missRuns.length > 80 ? '<span>…</span>' : '') + '</div>';
    h += '<label class="check"><input type="checkbox" id="ackMissing"' + (state.ack ? ' checked' : '') + '> I checked: nothing important is missing</label>';
  }
  // straight from the Word file nothing can be added, so only show the check after a ChatGPT or hand edit
  box.innerHTML = state.md === state.srcMd ? '' : h;
  const rm = $('#removeAdded'); if (rm) rm.onclick = removeAdded;
  const ack = $('#ackMissing'); if (ack) ack.onchange = () => { state.ack = ack.checked; gate(); };
  gate();
}
function gate() {
  const ok = state.addedIdx.size === 0 && !state.missHard && (!state.missN || state.ack);
  $('#savePdf').disabled = !ok;
  $('#pdfHint').innerHTML = ok ? 'In the print screen choose <b>Save as PDF</b> (iPhone: <b>Share → Save to Files</b>).'
    : state.addedIdx.size ? 'Blocked: remove the added words in step 4 first.' : state.missHard ? 'Blocked: too much of the lecture is missing (see step 4).' : 'Tick the box in step 4 after checking the missing words.';
}
/* the markup with flagged words wrapped in private markers, for the red highlight in the preview */
function markedMd() {
  let s = state.md;
  [...state.addedIdx].sort((p, q) => q - p).forEach(i => { const t = state.outToks[i]; s = s.slice(0, t.start) + MARK_A + s.slice(t.start, t.end) + MARK_B + s.slice(t.end); });
  return s;
}
function removeAdded() {
  let s = state.md;
  [...state.addedIdx].sort((p, q) => q - p).forEach(i => { const t = state.outToks[i]; s = s.slice(0, t.start) + s.slice(t.end); });
  state.md = s.split('\n').map(l => l.replace(/\*\*\s*\*\*/g, '').replace(/[ \t]{2,}/g, ' ').replace(/\s+$/, '')).join('\n');
  refresh();
}

/* ---------------- ChatGPT prompt ---------------- */
function prompt() {
  return `You are formatting a university lecture for Students Heaven.

STRICT RULES
1. Use ONLY the words in the lecture below, exactly as written. Do NOT add, explain, translate, summarise, correct, reword or remove anything. Do not add titles, numbering, examples or notes of your own.
2. Your only job is the LAYOUT: decide which lines are headings, join broken lines into full paragraphs, turn lists into lists, and turn text that is clearly a table in the original into a table.
3. Keep every line like ![img3] exactly as it is, in the same place.
4. Reply with the formatted lecture only, inside ONE code block. Nothing before or after it.

FORMAT (use only these)
# Main section heading
## Sub-heading
### Small heading
- bullet point
-- sub-bullet under the bullet above
1. numbered step
| column 1 | column 2 |
|---|---|
| cell | cell |
> note box (only if the original clearly marks it as a note)
**key term**  (make an existing word or phrase bold; never add words)
Any other line is a normal paragraph. Leave an empty line between blocks.

LECTURE
<<<
${state.md}
>>>`;
}

/* ---------------- UI wiring ---------------- */
function refresh() {
  $('#md').value = state.md;
  check();
  $('#preview').innerHTML = render(markedMd(), true);
  $('#printRoot').innerHTML = render(state.md, false);
  ['#s3', '#s4', '#s5', '#previewWrap'].forEach(s => $(s).classList.remove('hidden'));
}
function status(el, msg, cls) { const e = $(el); e.textContent = msg; e.className = 'status ' + (cls || ''); }

async function onFile(f) {
  if (!f) return;
  $('#fileName').textContent = f.name;
  status('#loadStatus', 'Reading the lecture…');
  state.images = {}; state.imgN = 0; state.ack = false; state.docTitle = {};
  try {
    const buf = await f.arrayBuffer();
    const isPdf = /\.pdf$/i.test(f.name) || f.type === 'application/pdf';
    if (!isPdf && !/\.docx$/i.test(f.name)) throw new Error('Please choose a .docx or .pdf file (old .doc files: open in Word and save as .docx).');
    let md = isPdf ? await pdfToMd(buf) : await docxToMd(buf);
    if (!wordList(md).length) throw new Error(isPdf ? 'No text found. This PDF is probably a scan or photo; ask for the Word file or a typed PDF.' : 'This Word file has no text.');
    let unclear = 0;
    md = md.replace(/[ \t]*(\*\*)?\s*\[(\?|؟|غير واضح|unclear)\]\s*(\*\*)?/g, () => { unclear++; return ''; }).replace(/\*\*\s*\*\*/g, '');
    state.unclear = unclear;
    state.md = md; state.srcMd = md; setSource(md);
    // a new file brings its own title (from its title box, else the file name)
    const dt = state.docTitle || {};
    $('#t1').value = dt.t1 || $('#t1').value;
    $('#t2').value = dt.t2 || f.name.replace(/\.(docx|pdf)$/i, '');
    if (dt.t3) $('#t3').value = dt.t3;
    const unclearNote = unclear ? ' Removed ' + unclear + ' "[?]" mark(s): the original flagged those words as hard to read, so double-check them.' : '';
    status('#loadStatus', '✓ Loaded ' + wordList(md).length + ' words' + (state.imgN ? ' and ' + state.imgN + ' picture(s)' : '') + '.' + (isPdf ? ' Pictures inside PDFs are not copied.' : '') + unclearNote, 'ok');
    refresh(); $('#s5').scrollIntoView({ behavior: 'smooth', block: 'start' });
  } catch (e) { console.error(e); status('#loadStatus', '✕ ' + e.message, 'err'); }
}

function stripFences(s) {
  s = s.replace(/\r/g, '').trim();
  const m = s.match(/```[a-z]*\n([\s\S]*?)```/i);
  if (m) s = m[1];
  return s.replace(/^<<<\s*/, '').replace(/\s*>>>$/, '').trim();
}

function setMode(m) {
  document.body.dataset.mode = m;
  document.querySelectorAll('.modes button').forEach(b => b.setAttribute('aria-selected', String(b.dataset.mode === m)));
  if (m === 'qb' || !state.srcMd) return;
  if (!state.md) state.md = state.srcMd;
  refresh();
}
document.addEventListener('DOMContentLoaded', () => {
  document.querySelectorAll('.modes button').forEach(b => b.onclick = () => setMode(b.dataset.mode));
  ['t3'].forEach(k => { const v = localStorage.getItem('sh_' + k); if (v) $('#' + k).value = v; });
  $('#t3').addEventListener('change', () => localStorage.setItem('sh_t3', $('#t3').value));
  ['#t1', '#t2', '#t3', '#numbering'].forEach(s => $(s).addEventListener('input', () => { if (state.md) { $('#preview').innerHTML = render(markedMd(), true); $('#printRoot').innerHTML = render(state.md, false); } }));
  $('#file').addEventListener('change', e => onFile(e.target.files[0]));
  $('#copyPrompt').onclick = async () => {
    if (!state.md) return;
    const p = prompt();
    try { await navigator.clipboard.writeText(p); status('#copyStatus', '✓ Copied. Open ChatGPT, paste, send, then copy its whole answer back here.' + (p.length > 40000 ? ' This lecture is long: if ChatGPT cuts it off, split the file in two.' : ''), 'ok'); }
    catch { status('#copyStatus', '✕ Could not copy automatically. Use "Edit the text by hand", select all, copy.', 'err'); }
  };
  $('#useGpt').onclick = () => {
    const v = stripFences($('#gptIn').value);
    if (!v) return;
    state.md = v; state.ack = false; refresh();
    $('#s4').scrollIntoView({ behavior: 'smooth', block: 'start' });
  };
  $('#applyMd').onclick = () => { state.md = $('#md').value; state.ack = false; refresh(); };
  $('#savePdf').onclick = () => {
    if ($('#savePdf').disabled) return;
    const num = $('#num').value.trim(), t = ($('#t2').value.trim() || $('#t1').value.trim() || 'Lecture').replace(/[\\/:*?"<>|]/g, '');
    const old = document.title;
    document.title = (num ? num + ' - ' : '') + t + ' - Students Heaven';
    window.print();
    setTimeout(() => { document.title = old; }, 1500);
  };
});

/* drag and drop a file onto either upload box (or anywhere on the page) */
document.addEventListener('DOMContentLoaded', () => {
  const target = () => document.body.dataset.mode === 'qb' ? $('#qbFile') : $('#file');
  const box = () => target().closest('.drop');
  const stop = e => { e.preventDefault(); e.stopPropagation(); };
  ['dragenter', 'dragover'].forEach(t => document.addEventListener(t, e => { stop(e); box().classList.add('over'); }));
  document.addEventListener('dragleave', e => { stop(e); if (!e.relatedTarget) box().classList.remove('over'); });
  document.addEventListener('drop', e => {
    stop(e); box().classList.remove('over');
    const f = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0]; if (!f) return;
    const dt = new DataTransfer(); dt.items.add(f);
    const input = target(); input.files = dt.files; input.dispatchEvent(new Event('change'));
  });
});
