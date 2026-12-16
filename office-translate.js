/* =====================================================================
   סימן — office-translate.js (6.10.4)
   Translating a Word, Excel or PowerPoint file from inside its editor.
   The translation is written into the file itself, so the design stays as it was:
   fonts, sizes, colors, tables, pictures, slides and cells. Each paragraph / cell / text
   box keeps its own formatting; a paragraph that mixes formats (a bold word in a line)
   keeps the formats on the matching translated words.
   Translating into Hebrew or Arabic turns the paragraphs right-to-left (and back for
   English, Russian, French and Spanish).
   The translated file opens in a new tab next to the original, which is not changed.
   Uses the app's translation (trLines in index.html): since 6.10 the person's own Claude, which gets
   the whole file at once; the built-in service or Gemini when chosen in the translation settings.
   API: window.OFFICE_TR = { open(kind), translateBytes(kind, bytes, target, progress) }
   ===================================================================== */
(() => {
'use strict';
const ED = {
  docx: { id: 'wed', api: 'WORD_EDITOR', p: 'we', build: 'buildDocx', open: 'openWordEditor', app: 'Word' },
  xlsx: { id: 'xed', api: 'XLSX_EDITOR', p: 'xe', build: 'buildXlsx', open: 'openExcelEditor', app: 'Excel' },
  pptx: { id: 'ped', api: 'PPTX_EDITOR', p: 'pe', build: 'buildPptx', open: 'openPptEditor', app: 'PowerPoint' },
};
const LANGS = [['he', 'עברית'], ['en', 'אנגלית'], ['ru', 'רוסית'], ['ar', 'ערבית'], ['fr', 'צרפתית'], ['es', 'ספרדית']];
const SUF = { he: 'עברית', en: 'English', ru: 'Русский', ar: 'العربية', fr: 'Français', es: 'Español' };
const RTL = { he: 1, ar: 1 };
const LETTER = /[A-Za-z\u00C0-\u024F\u0590-\u05FF\u0400-\u04FF\u0600-\u06FF]/;
const RTL_CH = /[\u0590-\u05FF\u0600-\u06FF]/g, LTR_CH = /[A-Za-z\u00C0-\u024F\u0400-\u04FF]/g;
const isRtlText = t => ((t.match(RTL_CH) || []).length) > ((t.match(LTR_CH) || []).length);
const XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const say = m => { if (typeof toast === 'function') toast(m); else console.log(m); };
const liveKind = () => Object.keys(ED).find(k => document.getElementById(ED[k].id));

/* ------------------------------------------------------------ reading the text out of the file */
// the element order Word expects inside a paragraph's / run's properties
const PPR = ['pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl', 'numPr', 'suppressLineNumbers', 'pBdr', 'shd', 'tabs', 'suppressAutoHyphens', 'kinsoku', 'wordWrap', 'overflowPunct', 'topLinePunct', 'autoSpaceDE', 'autoSpaceDN', 'bidi', 'adjustRightInd', 'snapToGrid', 'spacing', 'ind', 'contextualSpacing', 'mirrorIndents', 'suppressOverlap', 'jc', 'textDirection', 'textAlignment', 'textboxTightWrap', 'outlineLvl', 'divId', 'cnfStyle', 'rPr', 'sectPr', 'pPrChange'];
const RPR = ['rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike', 'outline', 'shadow', 'emboss', 'imprint', 'noProof', 'snapToGrid', 'vanish', 'webHidden', 'color', 'spacing', 'w', 'kern', 'position', 'sz', 'szCs', 'highlight', 'u', 'effect', 'bdr', 'shd', 'fitText', 'vertAlign', 'rtl', 'cs', 'em', 'lang', 'eastAsianLayout', 'specVanish', 'oMath', 'rPrChange'];
const SECTPR = ['headerReference', 'footerReference', 'footnotePr', 'endnotePr', 'type', 'pgSz', 'pgMar', 'paperSrc', 'pgBorders', 'lnNumType', 'pgNumType', 'cols', 'formProt', 'vAlign', 'noEndnote', 'titlePg', 'textDirection', 'bidi', 'rtlGutter', 'docGrid', 'printerSettings', 'sectPrChange'];
const TBLPR = ['tblStyle', 'tblpPr', 'tblOverlap', 'bidiVisual', 'tblStyleRowBandSize', 'tblStyleColBandSize', 'tblW', 'jc', 'tblCellSpacing', 'tblInd', 'tblBorders', 'shd', 'tblLayout', 'tblCellMar', 'tblLook', 'tblCaption', 'tblDescription', 'tblPrChange'];
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const kids = (el, name) => [...el.childNodes].filter(n => n.nodeType === 1 && n.nodeName === name);
const kid = (el, name) => kids(el, name)[0] || null;
const up = (el, name, stop) => { for (let n = el.parentNode; n && n !== stop; n = n.parentNode) if (n.nodeName === name) return n; return null; };
const fmtKey = r => { if (!r) return ''; const p = kid(r, r.nodeName === 'a:r' ? 'a:rPr' : r.nodeName === 'w:r' ? 'w:rPr' : 'rPr'); return p ? new XMLSerializer().serializeToString(p).replace(/\s(w:|)(lang|eastAsia|bidi|dirty|err|noProof)="[^"]*"/g, '') : ''; };
// one translatable unit = one paragraph / one cell string: its text pieces, grouped by format
function units(doc, kind) {
  const out = [];
  const make = (root, ts) => {
    ts = ts.filter(t => t.textContent);
    if (!ts.length) return;
    const segs = [];
    for (const t of ts) {
      const run = t.parentNode, key = fmtKey(run);
      const last = segs[segs.length - 1];
      if (last && last.key === key) { last.ts.push(t); last.text += t.textContent; }
      else segs.push({ key, ts: [t], text: t.textContent });
    }
    const text = segs.map(s => s.text).join('');
    if (!LETTER.test(text)) return;
    out.push({ root, segs, text, rtl: isRtlText(text) });
  };
  // 6.10.7: מעבר שורה או טאב בתוך פסקה מפצלים אותה לחלקים: כל חלק מתורגם לבד ונכתב לריצות שלו,
  // והמעבר נשאר ביניהם (קודם "Quarterly<a:br/>Report" נשלח כ-"QuarterlyReport")
  const BRK = { 'w:br': 1, 'w:cr': 1, 'w:tab': 1, 'a:br': 1 };
  const para = (root, els) => {
    const n0 = out.length; let ts = [];
    for (const el of els) { if (BRK[el.nodeName]) { make(root, ts); ts = []; } else ts.push(el); }
    make(root, ts);
    // הכיוון של הפסקה נקבע לפי כל הטקסט שלה
    const us = out.slice(n0); if (us.length > 1) { const r = isRtlText(us.map(u => u.text).join(' ')); us.forEach(u => { u.rtl = r; }); }
  };
  if (kind === 'docx') {
    for (const p of [...doc.getElementsByTagName('w:p')]) {
      const els = [...p.getElementsByTagName('*')].filter(t => (t.nodeName === 'w:t' || BRK[t.nodeName]) && t.parentNode.nodeName === 'w:r' && up(t, 'w:p') === p && !up(t, 'w:del', p));
      para(p, els);
    }
  } else if (kind === 'pptx') {
    for (const p of [...doc.getElementsByTagName('a:p')]) {
      const els = [...p.getElementsByTagName('*')].filter(t => ((t.nodeName === 'a:t' && t.parentNode.nodeName === 'a:r') || t.nodeName === 'a:br') && up(t, 'a:p') === p);
      para(p, els);
    }
  } else {
    for (const si of [...doc.getElementsByTagName('si'), ...doc.getElementsByTagName('is')]) {
      const ts = [...si.getElementsByTagName('t')].filter(t => !up(t, 'rPh', si));
      make(si, ts);
    }
  }
  return out;
}

/* ------------------------------------------------------------ the translation service */
// every line of a paragraph / cell goes as its own numbered piece through trLines (index.html), which
// checks each answer and sends again whatever came back missing or untranslated
const KIND_NAME = { docx: 'This is a Word document.', xlsx: 'This is an Excel spreadsheet: each line is one cell.', pptx: 'This is a PowerPoint presentation: each line is one paragraph on a slide.' };
const linesOf = u => u.text.split(/\r?\n/).map(l => l.replace(/\s+/g, ' ').trim());
// via: another way to translate the lines, with the same answer shape as trLines (6.10.5: the Claude-chat bridge)
async function translateTexts(list, target, progress, kind, stop, via) {
  if (!via && (typeof trLines !== 'function' || typeof callTranslate !== 'function')) throw new Error('שירות התרגום לא נטען');
  const uniq = [...new Set(list.filter(t => LETTER.test(t)))];
  const R = await (via || trLines)(uniq, target, { intro: KIND_NAME[kind], stop, progress: f => progress && progress(`מתרגם… ${Math.round(f * 100)}%`) });
  if (stop && stop()) throw new Error('STOPPED');
  if (R.error && !R.res) throw new Error(typeof errText === 'function' ? errText(R.error) : String(R.error.error || R.error));
  const map = new Map(); uniq.forEach((t, i) => { if (R.res[i]) map.set(t, R.res[i]); });
  return { map, missing: uniq.length - map.size, partial: R.error ? (typeof errText === 'function' ? errText(R.error) : 'שגיאה') : null };
}

/* ------------------------------------------------------------ writing it back */
function setOrdered(parent, el, order, prefix) {
  // 6.10.7: רכיב שלא ברשימה (w14:* וכד') נחשב כבא אחרי כל המוכרים, אז רכיב מוכר חדש נכנס לפניו
  const rank = n => { const i = order.indexOf(n.replace(prefix, '')); return i < 0 ? Infinity : i; };
  const at = rank(el.nodeName);
  const old = kid(parent, el.nodeName); if (old) old.remove();
  const before = [...parent.childNodes].find(n => n.nodeType === 1 && rank(n.nodeName) > at);
  parent.insertBefore(el, before || null);
}
// 6.10.7: פסקה שפוצלה לכמה חלקים מסתובבת פעם אחת בלבד (אחרת היישור של שקף מתהפך הלוך ושוב)
const TURNED = new WeakSet();
const once = root => { if (TURNED.has(root)) return false; TURNED.add(root); return true; };
// 6.10.7: תווי בקרה אסורים ב-XML, ו-Word / PowerPoint מסרבים לפתוח קובץ שיש בו כאלה
/* 6.10.13: גם U+FFFE/U+FFFF וחצאי זוג בודדים מתשובת התרגום, שהיו נכתבים כ-XML לא חוקי */
const xmlSafe = s => String(s).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, '').replace(/[\uD800-\uDBFF][\uDC00-\uDFFF]|[\uD800-\uDFFF]/g, m => m.length === 2 ? m : '');
function ensure(doc, parent, name, order, prefix) {
  let p = kid(parent, name);
  if (!p) { p = doc.createElementNS(W, name); setOrdered(parent, p, order, prefix); }
  return p;
}
function wordDir(doc, u, rtl) {
  const p = u.root;
  if (u.rtl === rtl) return;
  if (once(p)) {
    const pPr = kid(p, 'w:pPr') || (() => { const x = doc.createElementNS(W, 'w:pPr'); p.insertBefore(x, p.firstChild); return x; })();
    if (rtl) setOrdered(pPr, doc.createElementNS(W, 'w:bidi'), PPR, 'w:');
    // 6.10: left-to-right is said out loud (bidi = 0). Only removing the mark left a Hebrew file's paragraphs
    // right-to-left, because the file's own default and styles still say so.
    else { const b = doc.createElementNS(W, 'w:bidi'); b.setAttributeNS(W, 'w:val', '0'); setOrdered(pPr, b, PPR, 'w:'); }
  }
  for (const s of u.segs) for (const t of s.ts) {
    const r = t.parentNode; if (r.nodeName !== 'w:r') continue;
    let rPr = kid(r, 'w:rPr'); if (!rPr) { rPr = doc.createElementNS(W, 'w:rPr'); r.insertBefore(rPr, r.firstChild); }
    if (rtl) setOrdered(rPr, doc.createElementNS(W, 'w:rtl'), RPR, 'w:'); else { const x = kid(rPr, 'w:rtl'); if (x) x.remove(); }
  }
}
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
function slideDir(doc, u, rtl) {
  if (u.rtl === rtl || !once(u.root)) return;
  let pPr = kid(u.root, 'a:pPr'); if (!pPr) { pPr = doc.createElementNS(A, 'a:pPr'); u.root.insertBefore(pPr, u.root.firstChild); }
  if (rtl) pPr.setAttribute('rtl', '1'); else pPr.removeAttribute('rtl');
  const a = pPr.getAttribute('algn');
  if (a === 'l') pPr.setAttribute('algn', 'r'); else if (a === 'r') pPr.setAttribute('algn', 'l');
  // 6.10.20: right-to-left in full: text in a slide's box or table cell that took the default (left) alignment
  // starts at the right too. Centered titles (ctrTitle, subTitle), charts and SmartArt keep what they inherit
  else if (!a && rtl) {
    const body = u.root.parentNode, sp = body && body.nodeName === 'p:txBody' ? body.parentNode : null;
    const ph = sp && sp.getElementsByTagName('p:ph')[0], phT = ph && ph.getAttribute('type');
    if ((sp && !/^(ctrTitle|subTitle)$/.test(phT || '')) || (body && body.parentNode && body.parentNode.nodeName === 'a:tc')) pPr.setAttribute('algn', 'r');
  }
}
/* 6.10.20: Hebrew and Arabic are written in a font that has their letters: David where the original was a serif
   font (Times, Georgia…), otherwise Arial (Arabic always Arial: David has no Arabic letters) */
const SERIF = /times|georgia|cambria|garamond|palatino|antiqua|baskerville|schoolbook|bodoni|serif|david|frank|narkis/i;
const rtlFont = (target, orig) => target === 'he' && SERIF.test(orig || '') ? 'David' : 'Arial';
const LANG_TAG = { he: 'he-IL', ar: 'ar-SA' };
const ARPR = ['ln', 'noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill', 'effectLst', 'effectDag', 'highlight', 'uLnTx', 'uLn', 'uFillTx', 'uFill', 'latin', 'ea', 'cs', 'sym', 'hlinkClick', 'hlinkMouseOver', 'rtl', 'extLst'];
function runFont(doc, kind, u, target) {
  for (const s of u.segs) for (const t of s.ts) {
    const r = t.parentNode;
    if (kind === 'docx' && r.nodeName === 'w:r') {
      let rPr = kid(r, 'w:rPr'); if (!rPr) { rPr = doc.createElementNS(W, 'w:rPr'); r.insertBefore(rPr, r.firstChild); }
      const f = ensure(doc, rPr, 'w:rFonts', RPR, 'w:'), nf = rtlFont(target, f.getAttribute('w:ascii') || f.getAttribute('w:cs'));
      ['ascii', 'hAnsi', 'cs'].forEach(k => f.setAttributeNS(W, 'w:' + k, nf));
      ['asciiTheme', 'hAnsiTheme', 'cstheme'].forEach(k => f.removeAttribute('w:' + k));
      // Word sizes and styles Hebrew letters by the "complex script" twins (szCs, bCs, iCs): without them the
      // translation comes out in the default size, not bold, not italic
      for (const [a, b] of [['w:sz', 'w:szCs'], ['w:b', 'w:bCs'], ['w:i', 'w:iCs']]) { const x = kid(rPr, a); if (x && !kid(rPr, b)) { const y = doc.createElementNS(W, b), v = x.getAttribute('w:val'); if (v != null) y.setAttributeNS(W, 'w:val', v); setOrdered(rPr, y, RPR, 'w:'); } }
      const lg = ensure(doc, rPr, 'w:lang', RPR, 'w:'); lg.setAttributeNS(W, 'w:bidi', LANG_TAG[target]);
    } else if (r.nodeName === 'a:r') {
      let rPr = kid(r, 'a:rPr'); if (!rPr) { rPr = doc.createElementNS(A, 'a:rPr'); r.insertBefore(rPr, r.firstChild); }
      const old = kid(rPr, 'a:latin'), nf = rtlFont(target, old && old.getAttribute('typeface'));
      for (const n of ['a:latin', 'a:cs']) { const e = doc.createElementNS(A, n); e.setAttribute('typeface', nf); setOrdered(rPr, e, ARPR, 'a:'); }
      rPr.setAttribute('lang', LANG_TAG[target]);
    }
  }
}
function writeUnit(doc, kind, u, t, rtl, target) {
  // the paragraph's translation goes into the run that held most of its text, so it keeps the paragraph's
  // main look (font, size, color); the other runs are emptied
  let main = 0; u.segs.forEach((g, i) => { if (g.text.trim().length > u.segs[main].text.trim().length) main = i; });
  u.segs.forEach((g, i) => g.ts.forEach((el, j) => {
    el.textContent = i === main && j === 0 ? xmlSafe(t) : '';
    if (kind !== 'pptx' && i === main && j === 0) el.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
  }));
  if (kind === 'docx') wordDir(doc, u, rtl);
  else if (kind === 'pptx') slideDir(doc, u, rtl);
  if (rtl && target) runFont(doc, kind, u, target);
}

/* ------------------------------------------------------------ the whole file */
const PARTS = {
  docx: n => /^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/.test(n),
  // 6.10.7: גם הערות הדובר, SmartArt (הנתונים והציור השמור) וכותרות של תרשימים. מספר השקף בהערות
  // הוא שדה (a:fld) ולא ריצה (a:r), ולכן לא נאסף ולא מתורגם
  pptx: n => /^ppt\/(slides\/slide|notesSlides\/notesSlide|diagrams\/(data|drawing)|charts\/chart)\d+\.xml$/.test(n),
  xlsx: n => n === 'xl/sharedStrings.xml' || /^xl\/worksheets\/sheet\d+\.xml$/.test(n),
};
async function translateBytes(kind, bytes, target, progress, stop, via) {
  if (!window.JSZip && typeof loadScript === 'function') await loadScript('jszip.min.js');
  if (!window.JSZip) throw new Error('ספריית הקבצים לא נטענה');
  const zip = await JSZip.loadAsync(bytes);
  /* 6.10.14: החלק הראשי לפי _rels/.rels (קשר officeDocument); קובץ שבו הוא לא word/document.xml תורגם קודם רק בכותרות */
  let mainP = null;
  try {
    const rf = zip.file('_rels/.rels'); const rd = rf && new DOMParser().parseFromString(await rf.async('string'), 'application/xml');
    if (rd) for (const r of rd.getElementsByTagName('Relationship')) if (/\/officeDocument$/.test(r.getAttribute('Type') || '') && r.getAttribute('TargetMode') !== 'External') { mainP = (r.getAttribute('Target') || '').replace(/^(\.?\/)+/, ''); break; }
  } catch (e) { mainP = null; }
  const names = Object.keys(zip.files).filter(n => PARTS[kind](n) || (kind === 'docx' && n === mainP && /\.xml$/.test(n) && !zip.files[n].dir)).sort((a, b) => a.localeCompare(b, 'en', { numeric: true }));
  const docs = [], all = [];
  for (const n of names) {
    const x = await zip.file(n).async('string');
    if (kind === 'xlsx' && /worksheets/.test(n) && !/<is>/.test(x)) { docs.push({ n, doc: null, x }); continue; }
    const doc = new DOMParser().parseFromString(x, 'application/xml');
    if (doc.getElementsByTagName('parsererror').length) continue;
    const us = units(doc, kind); docs.push({ n, doc, us }); all.push(...us);
  }
  if (!all.length) throw new Error('לא נמצא בקובץ טקסט לתרגום');
  const rtl = !!RTL[target];
  const { map, missing, partial } = await translateTexts(all.flatMap(linesOf), target, progress, kind, stop, via);
  if (!map.size) throw new Error(partial || 'התרגום לא החזיר תוצאה. נסו שוב');
  let n = 0, left = 0;
  for (const d of docs) {
    if (!d.doc) continue;
    for (const u of d.us) {
      const ls = linesOf(u); let any = false;
      const t = ls.map(l => { if (!LETTER.test(l)) return l; const x = map.get(l); if (x) { any = true; return x; } left++; return l; }).join('\n');
      if (any) { writeUnit(d.doc, kind, u, t, rtl, target); n++; }
    }
    // 6.10.20: a Word section reads right-to-left (columns, page numbers). A slide's table keeps its column order:
    // pictures laid over its cells are separate shapes and would no longer match their columns
    if (kind === 'docx' && rtl) for (const sp of [...d.doc.getElementsByTagNameNS(W, 'sectPr')]) if (!kid(sp, 'w:bidi')) setOrdered(sp, d.doc.createElementNS(W, 'w:bidi'), SECTPR, 'w:');
    let x = new XMLSerializer().serializeToString(d.doc.documentElement);
    zip.file(d.n, XML_HEAD + x);
  }
  // 6.10: a Word file's own defaults and styles turn with it, so every viewer shows the new direction
  if (kind === 'docx' && isRtlText(all.map(u => u.text).join(' ')) !== rtl && zip.file('word/styles.xml')) {
    const sd = new DOMParser().parseFromString(await zip.file('word/styles.xml').async('string'), 'application/xml');
    if (!sd.getElementsByTagName('parsererror').length) {
      const els = n => [...sd.getElementsByTagNameNS(W, n)];
      if (!rtl) ['bidi', 'rtl', 'bidiVisual'].forEach(n => els(n).forEach(e => e.parentNode.removeChild(e)));
      else { const d = els('pPrDefault')[0]; if (d) { let pp = kid(d, 'w:pPr'); if (!pp) { pp = sd.createElementNS(W, 'w:pPr'); d.appendChild(pp); } if (!kid(pp, 'w:bidi')) setOrdered(pp, sd.createElementNS(W, 'w:bidi'), PPR, 'w:'); } }
      zip.file('word/styles.xml', XML_HEAD + new XMLSerializer().serializeToString(sd.documentElement));
    }
    // tables turn too
    for (const d of docs) {
      if (!d.doc) continue;
      for (const tp of [...d.doc.getElementsByTagNameNS(W, 'tblPr')]) { const b = kid(tp, 'w:bidiVisual'); if (!rtl && b) b.remove(); else if (rtl && !b) setOrdered(tp, d.doc.createElementNS(W, 'w:bidiVisual'), TBLPR, 'w:'); }
      zip.file(d.n, XML_HEAD + new XMLSerializer().serializeToString(d.doc.documentElement));
    }
  }
  // 6.10.20: a workbook translated into Hebrew or Arabic uses David or Arial in all its fonts (the theme font is
  // dropped, otherwise Excel keeps showing it)
  if (kind === 'xlsx' && rtl) for (const p of ['xl/styles.xml', 'xl/sharedStrings.xml']) {
    const f = zip.file(p); if (!f) continue;
    const x = (await f.async('string')).replace(/<(name|rFont) val="([^"]*)"\/>/g, (m, tag, v) => `<${tag} val="${rtlFont(target, v)}"/>`).replace(/<scheme val="[^"]*"\/>/g, '');
    zip.file(p, x);
  }
  // a sheet turns right-to-left for Hebrew and Arabic, and back for the other languages
  if (kind === 'xlsx') {
    const srcRtl = isRtlText(all.map(u => u.text).join(' '));
    if (srcRtl !== rtl) for (const d of docs) {
      if (!/worksheets/.test(d.n)) continue;
      let x = d.doc ? await zip.file(d.n).async('string') : d.x;
      x = x.replace(/<sheetView\b([^>]*?)(\/?)>/g, (m, a, sl) => `<sheetView${a.replace(/\srightToLeft="[^"]*"/, '')}${rtl ? ' rightToLeft="1"' : ''}${sl}>`);
      zip.file(d.n, x);
    }
  }
  const out = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  return { bytes: out, count: n, total: all.length, left, partial };
}

/* ------------------------------------------------------------ in the editor */
const CSS = `
.otr-dlg{position:fixed;inset:0;z-index:2147483000;display:grid;place-items:center;background:rgba(16,22,38,.45);direction:rtl;font-family:"SF-heebo",Heebo,Arial,sans-serif}
.otr-box{background:#fff;color:#1B1C1F;border-radius:14px;box-shadow:0 20px 50px -12px rgba(0,0,0,.45);width:min(420px,92vw);padding:20px 20px 16px}
.otr-box h3{margin:0 0 4px;font-size:18px}
.otr-box p{margin:0 0 14px;font-size:13.5px;color:#5A6273;line-height:1.5}
.otr-langs{display:grid;grid-template-columns:repeat(3,1fr);gap:8px;margin-bottom:14px}
.otr-langs button{font:inherit;font-size:14.5px;padding:10px 6px;border:1px solid #CBD3DF;border-radius:10px;background:#F6F8FB;color:#1B1C1F;cursor:pointer}
.otr-langs button:hover,.otr-langs button:focus-visible{border-color:#E0A100;background:#FFF6D6;outline:none}
.otr-whoT{font-size:13px;font-weight:600;color:#5A6273;margin:0 0 6px}
.otr-who{display:grid;grid-template-columns:repeat(2,1fr);gap:6px;margin-bottom:6px}
.otr-who button{font:inherit;font-size:13px;padding:7px 4px;border:1px solid #CBD3DF;border-radius:8px;background:#fff;color:#1B1C1F;cursor:pointer;line-height:1.25}
.otr-who button[aria-pressed="true"]{border-color:#E0A100;background:#FFF6D6;font-weight:600}
.otr-who button:focus-visible{outline:2px solid #E0A100;outline-offset:1px}
.otr-box p.otr-note{font-size:12.5px;margin:0 0 12px;min-height:2.6em}
.otr-link{border:0!important;background:none!important;color:#2F5BB7!important;text-decoration:underline;padding:7px 4px!important;font-size:12.5px!important}
.otr-link[hidden]{display:none!important}
.otr-acts{display:flex;justify-content:space-between;align-items:center;gap:8px}
.otr-acts button{font:inherit;font-size:14px;padding:7px 14px;border-radius:8px;border:1px solid #CBD3DF;background:#fff;cursor:pointer;color:#1B1C1F}
/* 6.10.4: the translation runs in the background: a small card in the corner instead of a screen that blocks everything */
.otr-run{position:fixed;bottom:52px;right:18px;z-index:2147482000;direction:rtl;font-family:"SF-heebo",Heebo,Arial,sans-serif;background:#fff;color:#1B1C1F;border:1px solid #CBD3DF;border-radius:12px;box-shadow:0 10px 30px -10px rgba(0,0,0,.4);padding:10px 12px;display:flex;align-items:center;gap:10px;max-width:min(400px,calc(100vw - 36px));font-size:14px}
.otr-run .otr-spin{width:16px;height:16px;border:2.5px solid #CBD3DF;border-top-color:#2F5BB7;border-radius:50%;animation:otrSpin .8s linear infinite;flex:none}
.otr-run.done .otr-spin,.otr-run.err .otr-spin{display:none}
.otr-run .otr-msg{flex:1;line-height:1.4;min-width:0;overflow-wrap:anywhere}
.otr-run button{font:inherit;font-size:13px;padding:5px 10px;border-radius:8px;border:1px solid #CBD3DF;background:#fff;color:#1B1C1F;cursor:pointer;flex:none}
.otr-run button.pri{background:#E0A100;border-color:#E0A100;font-weight:600}
.otr-run button[hidden]{display:none}
.otr-run button:focus-visible{outline:2px solid #2F5BB7;outline-offset:1px}
/* 6.10.5: the steps of the Claude-chat bridge */
.otr-run{flex-wrap:wrap}
.otr-run.ask{max-width:min(440px,calc(100vw - 36px))}
.otr-run.ask .otr-spin{display:none}
.otr-steps{display:flex;gap:6px;flex-wrap:wrap;width:100%}
.otr-paste{width:100%;box-sizing:border-box;font:inherit;font-size:13px;border:1px solid #CBD3DF;border-radius:8px;padding:6px 8px;resize:vertical;color:#1B1C1F;background:#F6F8FB}
.otr-steps[hidden],.otr-paste[hidden]{display:none}
@keyframes otrSpin{to{transform:rotate(360deg)}}
@media (prefers-reduced-motion:reduce){.otr-run .otr-spin{animation:none}}
@media (max-width:600px){.otr-run{right:10px;left:10px;bottom:64px;max-width:none}}
/* on a phone the button stays in the row of action buttons, next to "שמירה" */
#weTr,#xeTr,#peTr{display:inline-flex!important;align-items:center;justify-content:center;gap:5px}
#weTr svg,#xeTr svg,#peTr svg{width:16px;height:16px;flex:none}
`;
function injectCss() { if (document.getElementById('otrCss')) return; const s = document.createElement('style'); s.id = 'otrCss'; s.textContent = CSS; document.head.append(s); }
// 6.10.3: the window also says who translates and lets the person choose: the free built-in translation,
// their own Claude (API key), or a ready request in their own Claude chat (subscription, no key)
// 6.10.20: only two now: the built-in translation (Google Gemini) and the Claude chat. Your own key and the
// whole file in the chat are no longer offered here (the PDF panel still sends a file to the chat)
const WHO = [['builtin', 'מובנה · חינם · Gemini'], ['chat', "בצ'אט של Claude"]];
const WHO_NOTE = {
  builtin: 'מתרגם: התרגום המובנה של סימן, באמצעות Google Gemini. חינם, בלי הגדרה.',
  chat: "סימן מעתיק את הטקסט של הקובץ, אתם מדביקים אותו בצ'אט של Claude, ומעתיקים את התשובה בחזרה. התרגום נכנס לקובץ באותו עיצוב. משתמש במנוי Claude שלך, בלי מפתח."
};
function pickLang(app) {
  injectCss();
  return new Promise(res => {
    let who = 'builtin';
    const d = document.createElement('div'); d.className = 'otr-dlg'; d.setAttribute('role', 'dialog'); d.setAttribute('aria-modal', 'true'); d.setAttribute('aria-labelledby', 'otrT');
    d.innerHTML = `<div class="otr-box"><h3 id="otrT">תרגום הקובץ</h3><p>לאיזו שפה לתרגם? התרגום נכתב בתוך קובץ ה-${app} עצמו ושומר על העיצוב. הקובץ המתורגם נפתח בלשונית חדשה, והמקור לא משתנה.</p>
      <div class="otr-langs">${LANGS.map(([c, l]) => `<button type="button" data-l="${c}">${l}</button>`).join('')}</div>
      <div class="otr-whoT" id="otrWhoT">מי מתרגם</div>
      <div class="otr-who" role="group" aria-labelledby="otrWhoT">${WHO.map(([c, l]) => `<button type="button" data-w="${c}" aria-pressed="false">${l}</button>`).join('')}</div>
      <p class="otr-note" role="status"></p>
      <div class="otr-acts"><button type="button" data-x>ביטול</button><button type="button" class="otr-link" data-del hidden>הסרת המפתח של Claude מהמכשיר</button></div></div>`;
    const note = d.querySelector('.otr-note'), del = d.querySelector('[data-del]');
    const show = () => {
      d.querySelectorAll('[data-w]').forEach(b => b.setAttribute('aria-pressed', b.dataset.w === who));
      note.textContent = WHO_NOTE[who];
      del.hidden = !(typeof window.trHasClaudeKey === 'function' && window.trHasClaudeKey());
    };
    let busy = false;
    const fin = v => { d.remove(); removeEventListener('keydown', key, true); res(v); };
    const key = e => { if (e.key === 'Escape' && !busy) { e.preventDefault(); e.stopPropagation(); fin(null); } };
    addEventListener('keydown', key, true);
    d.onclick = async e => {
      if (busy) return;
      const b = e.target.closest('[data-l]');
      if (b) {
        // 6.10.20: "built-in" really is the built-in one, even where a personal Claude/Gemini key was chosen before
        if (who === 'builtin' && typeof window.trWho === 'function' && window.trWho() !== 'builtin' && typeof window.trUse === 'function') await window.trUse('builtin');
        // 6.10.5: through the person's own Claude chat, the translation still comes back into the file
        return fin({ l: b.dataset.l, chat: who === 'chat' });
      }
      const w = e.target.closest('[data-w]');
      if (w) { who = w.dataset.w; return show(); }
      if (e.target.closest('[data-del]')) { window.trDelClaudeKey(); who = 'builtin'; show(); note.textContent = 'המפתח של Claude הוסר מהמכשיר. ' + WHO_NOTE.builtin; return; }
      if (e.target === d || e.target.closest('[data-x]')) fin(null);
    };
    document.body.append(d); show(); d.querySelector('[data-l]').focus();
  });
}
// 6.10.4: the translation no longer blocks the screen. A small card in the corner shows the progress, and
// meanwhile everything else in סימן works: editing, other files, other tools. When it is ready the card
// offers to open the translated file, so it does not jump into a new tab in the middle of other work.
let running = false;
function runCard() {
  injectCss();
  const old = document.getElementById('otrRun'); if (old) old.remove();
  const c = document.createElement('div'); c.id = 'otrRun'; c.className = 'otr-run'; c.setAttribute('role', 'status'); c.setAttribute('aria-live', 'polite');
  c.innerHTML = '<span class="otr-spin" aria-hidden="true"></span><span class="otr-msg"></span><button type="button" class="pri" data-open hidden>פתיחה</button><button type="button" data-stop>עצירה</button><button type="button" data-close hidden aria-label="סגירה">✕</button>'
    + '<div class="otr-steps" hidden></div><textarea class="otr-paste" hidden rows="3" aria-label="התשובה של Claude"></textarea>';
  document.body.append(c);
  const msg = c.querySelector('.otr-msg'), bOpen = c.querySelector('[data-open]'), bStop = c.querySelector('[data-stop]'), bClose = c.querySelector('[data-close]');
  const steps = c.querySelector('.otr-steps'), area = c.querySelector('.otr-paste');
  const card = {
    stopped: false, onStop: null, area,
    set: t => { if (!card.stopped) msg.textContent = t; },
    // a step that waits for the person: a sentence and its buttons (the Claude-chat bridge)
    ask: (t, btns) => {
      if (card.stopped) return;
      c.classList.add('ask'); msg.textContent = t; steps.innerHTML = ''; steps.hidden = !btns.length;
      for (const x of btns) {
        const b = document.createElement('button'); b.type = 'button'; b.textContent = x.t; if (x.pri) b.className = 'pri';
        b.onclick = () => x.fn(b); steps.append(b);
      }
      const f = steps.querySelector('.pri'); if (f) f.focus({ preventScroll: true });
    },
    clear: () => { c.classList.remove('ask'); steps.innerHTML = ''; steps.hidden = true; area.hidden = true; area.value = ''; },
    end: (t, cls, onOpen) => {
      card.clear(); c.classList.add(cls); msg.textContent = t; bStop.hidden = true; bClose.hidden = false;
      if (onOpen) { bOpen.hidden = false; bOpen.onclick = async () => { c.remove(); await onOpen(); }; bOpen.focus({ preventScroll: true }); }
    }
  };
  bStop.onclick = () => { card.stopped = true; bStop.disabled = true; msg.textContent = 'עוצר את התרגום…'; if (card.onStop) card.onStop(); };
  bClose.onclick = () => c.remove();
  return card;
}
/* ------------------------------------------------------------ 6.10.5–6.10.6: the bridge to the person's own Claude chat
   A website cannot use someone's Claude subscription by itself, so the person carries the text across:
   סימן copies the file's text as numbered lines with a ready request, the person pastes it into a Claude chat,
   then copies Claude's answer back. סימן catches the answer (a paste anywhere in סימן, the "הדבקת התשובה"
   button, or by itself when the tab comes back and reading the clipboard is already allowed) and writes the
   translation into the file exactly as the other translations do, so the design stays. A long file goes in parts. */
// the editors catch every paste on the window first (and stop it), so the bridge listens from the moment this
// file loads, before any editor opens: then its listener runs before theirs
let chatPaste = null;
addEventListener('paste', e => { if (chatPaste) chatPaste(e); }, true);
const CHAT_URL = 'https://claude.ai/new';
const CHAT_PART = 10000; // characters per message
// 6.10.6: the chat opens with the text already in its message box (?q=), in the Claude app on the computer
// (claude://claude.ai/new?q=, which the app accepts) or in the browser. A link has a length limit, so a part
// that is too long for it opens with the request only, and its lines go by the clipboard.
const Q_MAX = 12000; // characters of the encoded link
const OPEN_KEY = 'siman-claude-open';
const isPhone = () => /Android|iPhone|iPad|iPod/i.test(navigator.userAgent) || (navigator.maxTouchPoints > 1 && /Mac/.test(navigator.platform));
const openWhere = () => { if (isPhone()) return 'web'; try { return localStorage.getItem(OPEN_KEY); } catch (_) { return null; } };
const setWhere = w => { try { localStorage.setItem(OPEN_KEY, w); } catch (_) {} };
function openClaude(where, q) {
  const tail = 'claude.ai/new' + (q ? '?q=' + encodeURIComponent(q) : '');
  // on a phone the claude.ai link opens the app by itself when it is installed
  if (where === 'app') { const a = document.createElement('a'); a.href = 'claude://' + tail; a.rel = 'noopener'; document.body.append(a); a.click(); a.remove(); }
  else window.open('https://' + tail, '_blank', 'noopener');
}
const LANG_EN = { he: 'Hebrew', en: 'English', ru: 'Russian', ar: 'Arabic', fr: 'French', es: 'Spanish' };
function chatHead(target, kind, no, all) {
  const rules = typeof trRules === 'function' ? trRules(target) : [];
  return [
    `Translate the numbered lines below into ${LANG_EN[target] || 'Hebrew'}.` + (all > 1 ? ` This is part ${no} of ${all} of the same document.` : ''),
    KIND_NAME[kind], ...rules,
    'Translate each line separately and start it with its own [number] marker, exactly like the input. Return every number once: do not merge, split or skip lines.',
    'Answer with only one code block that holds the translated lines, with nothing before or after it.', ''
  ].join('\n');
}
const chatLines = lines => lines.map((t, i) => `[${i + 1}] ${t}`).join('\n');
function readNumbered(raw) {
  let t = String(raw || '');
  const f = /```[^\n]*\n([\s\S]*?)(```|$)/.exec(t); if (f) t = f[1];
  if (typeof parseNumbered === 'function') return parseNumbered(t);
  const out = {};
  for (const line of t.split('\n')) { const m = /^\s*\[\s*(\d{1,4})\s*\]\s*(.*)$/.exec(line); if (m) out[+m[1]] = m[2].trim(); }
  return out;
}
const chatVia = (card, kind) => (items, target) => new Promise(resolve => {
  const res = items.map(() => null);
  const good = (s, t) => (typeof trGood === 'function' ? trGood(s, t, target) : !!t);
  const split = idx => {
    const out = []; let p = [], len = 0;
    for (const i of idx) { const L = items[i].length + 8; if (p.length && len + L > CHAT_PART) { out.push(p); p = []; len = 0; } p.push(i); len += L; }
    if (p.length) out.push(p); return out;
  };
  let parts = split(items.map((_, i) => i)), k = 0, round = 1, waiting = false, text = '';
  const cleanup = () => { waiting = false; chatPaste = null; removeEventListener('focus', onBack); document.removeEventListener('visibilitychange', onBack); };
  const finish = () => { cleanup(); card.clear(); resolve({ res }); };
  card.onStop = finish;
  const of = () => parts.length > 1 ? `חלק ${k + 1} מתוך ${parts.length}: ` : '';
  // is this Claude's answer to the part that was sent? (and not the request itself, pasted back by mistake)
  const take = raw => {
    if (!waiting) return false;
    const got = readNumbered(raw), part = parts[k];
    let n = 0, same = 0;
    part.forEach((i, j) => { const t = (got[j + 1] || '').replace(/[‎‏‪-‮⁦-⁩﻿]/g, '').trim(); if (!t) return; if (t === items[i]) same++; if (good(items[i], t)) { res[i] = t; n++; } });
    if (!n) {
      if (Object.keys(got).length) card.ask(of() + (same ? 'זה הטקסט ששלחנו, לא התשובה. ' : 'התשובה לא נראית כמו תרגום של החלק הזה. ') + "העתיקו את כל התשובה של Claude (כפתור ההעתקה מתחת לתשובה) וחזרו לכאן.", waitBtns());
      return false;
    }
    waiting = false; k++; next(); return true;
  };
  const onPaste = e => {
    const t = e.clipboardData && e.clipboardData.getData('text/plain');
    if (!t || !/\[\s*\d+\s*\]/.test(t)) return;
    // the request itself, pasted back by mistake, does not land in the document either
    if (take(t) || /Translate the numbered lines below/.test(t)) { e.preventDefault(); e.stopImmediatePropagation(); }
  };
  const onBack = async () => {
    if (!waiting || document.visibilityState === 'hidden') return;
    try { const p = await navigator.permissions.query({ name: 'clipboard-read' }); if (p.state !== 'granted') return; take(await navigator.clipboard.readText()); } catch (_) {}
  };
  const showArea = () => { card.area.hidden = false; card.area.dir = 'auto'; card.area.value = ''; card.area.placeholder = 'הדביקו כאן את התשובה של Claude (Ctrl+V)'; card.area.oninput = () => { if (take(card.area.value)) card.area.value = ''; }; card.area.focus(); };
  let where = openWhere();
  const other = () => where === 'app' ? { t: 'לא נפתח? בדפדפן', w: 'web' } : isPhone() ? null : { t: 'באפליקציית Claude', w: 'app' };
  const waitBtns = () => {
    const o = other();
    return [
      { t: 'הדבקת התשובה', pri: 1, fn: async () => { try { const t = await navigator.clipboard.readText(); if (t && take(t)) return; } catch (_) {} showArea(); } },
      { t: 'פתיחה שוב', fn: () => send(where) },
      ...(o ? [{ t: o.t, fn: () => { where = o.w; setWhere(o.w); send(o.w); } }] : [])
    ];
  };
  const back = "כשהתשובה מגיעה, מעתיקים אותה (כפתור ההעתקה מתחת לתשובה) וחוזרים לכאן.";
  // a new chat for each part, with the part already written in it when the link can hold it
  const send = async w => {
    const head = chatHead(target, kind, k + 1, parts.length), lines = chatLines(parts[k].map(i => items[i]));
    text = head + lines;
    const whole = encodeURIComponent(text).length <= Q_MAX;
    const clip = whole ? text : lines;
    let ok = true; try { await navigator.clipboard.writeText(clip); } catch (_) { ok = false; }
    openClaude(w, whole ? text : head);
    waiting = true;
    chatPaste = onPaste; addEventListener('focus', onBack); document.addEventListener('visibilitychange', onBack);
    const app = w === 'app' ? 'באפליקציית Claude' : 'ב-Claude';
    if (whole) card.ask(of() + `נפתח צ'אט חדש ${app}, והטקסט כבר כתוב בו. לוחצים שליחה. ` + back, waitBtns());
    else if (ok) card.ask(of() + `נפתח צ'אט חדש ${app} עם ההנחיה. הטקסט ארוך, אז הוא הועתק: מדביקים אותו (Ctrl+V) בסוף ההודעה ושולחים. ` + back, waitBtns());
    else {
      // no clipboard: the lines wait in the box, selected, for Ctrl+C
      card.ask(of() + `נפתח צ'אט חדש ${app} עם ההנחיה. מעתיקים את הטקסט שבתיבה (Ctrl+C), מדביקים בסוף ההודעה ושולחים. ` + back, waitBtns());
      card.area.hidden = false; card.area.dir = 'auto'; card.area.value = lines; card.area.oninput = null; card.area.select();
    }
  };
  const next = () => {
    card.area.hidden = true; card.area.value = '';
    if (k < parts.length) {
      if (!where) return card.ask(of() + "התרגום יעבור דרך Claude שלך (המנוי, בלי מפתח). איפה לפתוח את הצ'אט?", [
        { t: 'באפליקציית Claude', pri: 1, fn: () => { where = 'app'; setWhere('app'); send('app'); } },
        { t: 'בדפדפן', fn: () => { where = 'web'; setWhere('web'); send('web'); } }
      ]);
      const first = k === 0 && round === 1;
      return card.ask(of() + (first ? "התרגום יעבור דרך Claude שלך (המנוי, בלי מפתח). לוחצים, ונפתח צ'אט עם הטקסט." : 'החלק הקודם נכנס. ממשיכים לחלק הבא, בצ\'אט חדש.'),
        [{ t: first ? 'פתיחת Claude' : 'פתיחת החלק הבא', pri: 1, fn: () => send(where) },
         ...(first && other() ? [{ t: other().w === 'app' ? 'באפליקציה' : 'בדפדפן', fn: () => { where = other().w; setWhere(where); send(where); } }] : [])]);
    }
    const left = items.map((_, i) => i).filter(i => !res[i]);
    if (!left.length || round >= 3) return finish();
    round++; parts = split(left); k = 0;
    card.ask(`${left.length} שורות לא חזרו מתורגמות. לשלוח אותן שוב לצ'אט?`, [
      { t: 'כן, לשלוח אותן', pri: 1, fn: () => send(where || 'web') },
      { t: 'לסיים בלעדיהן', fn: finish }
    ]);
  };
  next();
});
async function open(kind) {
  kind = kind || liveKind(); const e = ED[kind]; if (!e) return;
  if (running) { say('תרגום אחר עדיין רץ. ההתקדמות מופיעה בפינת המסך.'); return; }
  const A = window[e.api]; if (!A || !A._test || typeof A._test[e.build] !== 'function') { say('התרגום לא זמין בעורך הזה'); return; }
  const pick = await pickLang(e.app); if (!pick) return;
  const target = pick.l, viaChat = !!pick.chat;
  if (typeof window.trResetNotes === 'function') window.trResetNotes();
  const inp = document.getElementById(e.p + 'Name');
  const base = ((inp && inp.value) || 'קובץ').trim().replace(/\.(docx|xlsx|pptx)$/i, '').replace(new RegExp('(\\s-\\s(' + Object.values(SUF).join('|') + '))+$'), '');
  running = true;
  const card = runCard();
  try {
    card.set('מכין את הקובץ לתרגום…');
    // 6.10.7: טקסט שנערך ולא נכנס לשקף עוצר את התרגום, במקום לתרגם קובץ בלעדיו
    if (kind === 'pptx' && typeof A._test.commitText === 'function' && A._test.commitText() === false) throw new Error('הטקסט שנערך לא נכנס לשקף. צאו מהעריכה ונסו שוב');
    // the file is copied as it is now; what is changed in the editor from here on stays in the original only
    const r = await A._test[e.build]();
    const src = r && r.bytes ? r.bytes : r;
    const res = await translateBytes(kind, src, target, m => card.set(m), () => card.stopped, viaChat ? chatVia(card, kind) : null);
    const name = `${base} - ${SUF[target]}.${kind}`;
    const fn = window[e.open];
    if (typeof fn !== 'function') throw new Error('לא הצלחתי לפתוח את הקובץ המתורגם');
    const note = !viaChat && typeof costNote === 'function' ? costNote() : '';
    const head = res.left ? `התרגום מוכן, אבל ${res.left} שורות לא תורגמו${res.partial ? ' (' + res.partial + ')' : ''}.` : 'התרגום מוכן.';
    card.end(`${head} ⁨${name}⁩`,'done', async () => {
      await fn(res.bytes, name, false);
      say((res.left ? 'הקובץ המתורגם נפתח. אפשר לתרגם אותו שוב כדי להשלים את השורות שחסרות.' : 'הקובץ המתורגם נפתח בלשונית חדשה. לחצו "שמירה" כדי לשמור אותו.') + note);
    });
  } catch (err) {
    if (card.stopped || (err && err.message === 'STOPPED')) card.end('התרגום נעצר. הקובץ המקורי לא השתנה.', 'err');
    else { console.error(err); card.end('התרגום נכשל: ' + (err.message || err), 'err'); }
  }
  finally { running = false; }
}
// a "תרגום" button right beside "שמירה" in each editor's title bar, on a computer and on a phone
function addButton(k, root) {
  const e = ED[k]; if (root.querySelector('#' + e.p + 'Tr')) return;
  const save = root.querySelector('#' + e.p + 'Save'), pdf = root.querySelector('#' + e.p + 'Pdf'); if (!save && !pdf) return;
  injectCss();
  const b = document.createElement('button'); b.type = 'button'; b.id = e.p + 'Tr'; b.className = (pdf || save).className.replace(/\bpri\b/, '').trim();
  b.innerHTML = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M4 5h8M8 3v2M5.5 5c.8 3 3 5.5 6 7M10.5 5c-.8 3-3 5.5-6.5 7"/><path d="M13 21l4-9 4 9M14.5 18h5"/></svg><span>תרגום</span>';
  b.title = 'תרגום הקובץ לעברית, אנגלית, רוסית, ערבית, צרפתית או ספרדית, בלי לשנות את העיצוב'; b.setAttribute('aria-label', 'תרגום הקובץ');
  b.onclick = () => open(k);
  if (save) save.after(b); else pdf.before(b);
}
new MutationObserver(ms => {
  for (const m of ms) for (const n of m.addedNodes) if (n.nodeType === 1) { const k = Object.keys(ED).find(x => ED[x].id === n.id); if (k) setTimeout(() => addButton(k, n), 0); }
}).observe(document.body, { childList: true });
for (const k of Object.keys(ED)) { const r = document.getElementById(ED[k].id); if (r) addButton(k, r); }
// openClaude: for the translation panel (index.html), a Claude chat with a ready request, where this device opens it
window.OFFICE_TR = { open, translateBytes, _units: units, openClaude: q => openClaude(openWhere() || 'web', q) };
})();
