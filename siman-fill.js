/* =====================================================================
   סימן 5.9.6 (6.9.7–6.9.8: תיבות עם שאלה, כותרות עמודות, רשימת כל המקומות, מילוי אוטומטי לפי בעל הפרטים) — siman-fill.js
   מילוי וחתימה: כשנפתח טופס, סימן מוצא בעצמו את המקומות למילוי
   · קווים ריקים (____ / .......), גם בטופס סרוק — לפי הציור של הדף
   · תאים ריקים בטבלה (מסגרת עם קווים מכל הצדדים ובלי טקסט בפנים)
   · תיבות סימון ☐ (מצוירות או כתו)
   · "חתימה:", "תאריך:", "שם:" — לפי הכיתוב שליד הקו
   לחיצה על מקום מסומן: תיבת סימון ← V (לחיצה נוספת מורידה). חתימה ← החתימה השמורה נכנסת בדיוק על הקו.
   טקסט / תאריך ← נפתחת חלונית מילוי שגדלה ככל שכותבים, והטקסט על הדף גדל איתה (קודם לרוחב, אחר כך שורות).
   "הבא" עובר למקום הבא. הסימונים הצהובים לא נשמרים בקובץ ולא מודפסים.
   משתמש ב: S, toPdf, toCss, snapshot, drawAnns, addImage, startPlace, openSig, loadSigs, setDirty, cssFont, toast, pdfjs
   ===================================================================== */
(() => {
'use strict';
if (window.SIMAN_FILL || typeof S === 'undefined') return;

const LANG = () => (document.documentElement.lang || 'he').slice(0, 2);
const T = {
  he: { found: n => `מצאתי ${n} מקומות למילוי. לוחצים על מקום מסומן כדי למלא`, next: 'הבא', done: 'סיום', left: n => `נשארו ${n}`, all: 'הכול מולא ✓', hide: 'הסתרת הסימונים', show: n => `מקומות למילוי (${n})`,
    k: { text: 'מילוי', name: 'שם', date: 'תאריך', sig: 'חתימה', id: 'מספר זהות', phone: 'טלפון', cell: 'תא בטבלה', check: 'סימון' },
    today: 'היום', asV: 'סימון V', asSig: 'חתימה', asText: 'טקסט', del: 'מחיקה', ph: 'כותבים כאן…', otherSig: 'חתימה אחרת', tip: 'Enter: הבא · Shift+Enter: שורה חדשה' },
  en: { found: n => `Found ${n} places to fill. Tap a marked place to fill it`, next: 'Next', done: 'Done', left: n => `${n} left`, all: 'All filled ✓', hide: 'Hide marks', show: n => `Places to fill (${n})`,
    k: { text: 'Fill in', name: 'Name', date: 'Date', sig: 'Signature', id: 'ID number', phone: 'Phone', cell: 'Table cell', check: 'Check' },
    today: 'Today', asV: 'Check ✓', asSig: 'Signature', asText: 'Text', del: 'Delete', ph: 'Type here…', otherSig: 'Another signature', tip: 'Enter: next · Shift+Enter: new line' },
  ar: { found: n => `وجدت ${n} أماكن للتعبئة. اضغطوا على مكان مُعلَّم لتعبئته`, next: 'التالي', done: 'إنهاء', left: n => `تبقّى ${n}`, all: 'تمت التعبئة ✓', hide: 'إخفاء العلامات', show: n => `أماكن للتعبئة (${n})`,
    k: { text: 'تعبئة', name: 'الاسم', date: 'التاريخ', sig: 'التوقيع', id: 'رقم الهوية', phone: 'الهاتف', cell: 'خلية', check: 'علامة' },
    today: 'اليوم', asV: 'علامة ✓', asSig: 'توقيع', asText: 'نص', del: 'حذف', ph: 'اكتبوا هنا…', otherSig: 'توقيع آخر', tip: 'Enter: التالي · Shift+Enter: سطر جديد' },
  ru: { found: n => `Найдено мест для заполнения: ${n}. Нажмите на отмеченное место`, next: 'Далее', done: 'Готово', left: n => `Осталось ${n}`, all: 'Всё заполнено ✓', hide: 'Скрыть метки', show: n => `Места для заполнения (${n})`,
    k: { text: 'Заполнить', name: 'Имя', date: 'Дата', sig: 'Подпись', id: 'Номер ID', phone: 'Телефон', cell: 'Ячейка', check: 'Отметка' },
    today: 'Сегодня', asV: 'Галочка ✓', asSig: 'Подпись', asText: 'Текст', del: 'Удалить', ph: 'Пишите здесь…', otherSig: 'Другая подпись', tip: 'Enter: далее · Shift+Enter: новая строка' }
};
const L = () => T[LANG()] || T.he;
// 5.9.6 (second round): what the window says about suggestions, checks and the end of the form
const TX = {
  he: { prev: 'הקודם', save: 'הכול מולא ✓ · שמירה', badId: 'מספר הזהות לא תקין (ספרת ביקורת). כדאי לבדוק', badPhone: 'מספר הטלפון נראה קצר או ארוך מדי', badMail: 'כתובת המייל לא נראית תקינה', addr: 'כתובת', email: 'מייל', tipK: 'Enter / Tab: הבא · Shift+Tab: הקודם · Shift+Enter: שורה חדשה' },
  en: { prev: 'Back', save: 'All filled ✓ · Save', badId: 'This ID number does not check out. Worth a look', badPhone: 'The phone number looks too short or too long', badMail: 'The e-mail address does not look right', addr: 'Address', email: 'E-mail', tipK: 'Enter / Tab: next · Shift+Tab: back · Shift+Enter: new line' },
  ar: { prev: 'السابق', save: 'تمت التعبئة ✓ · حفظ', badId: 'رقم الهوية غير صحيح. يستحسن التحقق', badPhone: 'رقم الهاتف يبدو قصيرًا أو طويلًا جدًا', badMail: 'عنوان البريد لا يبدو صحيحًا', addr: 'العنوان', email: 'البريد', tipK: 'Enter / Tab: التالي · Shift+Tab: السابق · Shift+Enter: سطر جديد' },
  ru: { prev: 'Назад', save: 'Всё заполнено ✓ · Сохранить', badId: 'Номер ID не проходит проверку. Стоит проверить', badPhone: 'Номер телефона слишком короткий или длинный', badMail: 'Адрес почты выглядит неверно', addr: 'Адрес', email: 'Почта', tipK: 'Enter / Tab: далее · Shift+Tab: назад · Shift+Enter: новая строка' }
};
const LX = () => TX[LANG()] || TX.he;
// 6.9.8: the list of all places, the page number, a box for a few lines
const TZ = {
  he: { pg: 'עמוד', all: 'כל המקומות למילוי', note: (d, a) => `${d} מתוך ${a} מולאו. לוחצים על מקום כדי לעבור אליו.`, on: 'מסומן', bare: '(בלי כיתוב)', see: 'עוברים אליו כדי לראות איפה הוא בדף', free: '✏️ לכתוב במקום אחר בדף', close: 'סגירה', freeTip: 'לוחצים על המקום בדף שבו רוצים לכתוב, וכותבים', tipA: 'Enter: שורה חדשה · Tab: הבא · Shift+Tab: הקודם', over: 'הטקסט ארוך מהמקום שיש בטופס. כדאי לקצר, אחרת הוא ייצא מהמסגרת' },
  en: { pg: 'Page', all: 'All places to fill', note: (d, a) => `${d} of ${a} filled. Tap a place to go to it.`, on: 'Checked', bare: '(no label)', see: 'Go to it to see where it is on the page', free: '✏️ Write somewhere else on the page', close: 'Close', freeTip: 'Tap the spot on the page where you want to write, then type', tipA: 'Enter: new line · Tab: next · Shift+Tab: back', over: 'The text is longer than the room in the form. Shorten it, or it will run out of the box' },
  ar: { pg: 'صفحة', all: 'كل أماكن التعبئة', note: (d, a) => `تمت تعبئة ${d} من ${a}. اضغطوا على مكان للانتقال إليه.`, on: 'مُعلَّم', bare: '(بدون عنوان)', see: 'انتقلوا إليه لرؤية مكانه في الصفحة', free: '✏️ الكتابة في مكان آخر في الصفحة', close: 'إغلاق', freeTip: 'اضغطوا على المكان في الصفحة الذي تريدون الكتابة فيه، ثم اكتبوا', tipA: 'Enter: سطر جديد · Tab: التالي · Shift+Tab: السابق', over: 'النص أطول من المكان المتاح في النموذج. يُفضَّل اختصاره وإلا سيخرج من الإطار' },
  ru: { pg: 'Стр.', all: 'Все места для заполнения', note: (d, a) => `Заполнено ${d} из ${a}. Нажмите на место, чтобы перейти к нему.`, on: 'Отмечено', bare: '(без подписи)', see: 'Перейдите к нему, чтобы увидеть, где оно на странице', free: '✏️ Написать в другом месте страницы', close: 'Закрыть', freeTip: 'Нажмите на место на странице, где хотите написать, и пишите', tipA: 'Enter: новая строка · Tab: далее · Shift+Tab: назад', over: 'Текст длиннее места в форме. Сократите его, иначе он выйдет за рамку' }
};
const LZ2 = () => TZ[LANG()] || TZ.he;
const cleanLabel = s => String(s || '').replace(BLANK, ' ').replace(/[\[\]]\s*\d{1,2}\s*[\[\]]/g, ' ').replace(/(^|\s)[:：](?=\S)/g, '$1').replace(/\s+/g, ' ').replace(/^[\s:：–-]+|[\s:：–-]+$/g, '');
const kindName = t => { const k = t.kind === 'cell' ? (t.sub && t.sub !== 'text' ? t.sub : t.inCell || t.area ? 'text' : 'cell') : t.kind; return L().k[k] || LX()[k] || L().k.text; };
// what was typed before, kept only on this device: the next form suggests it (name, ID, phone, address, e-mail)
const MEM_KEY = 'siman.fill.mem', MEM_KINDS = ['name', 'id', 'phone', 'addr', 'email'];
const memGet = () => { try { return JSON.parse(localStorage.getItem(MEM_KEY) || '{}') || {}; } catch (_) { return {}; } };
function memPut(kind, v) {
  v = String(v || '').trim(); if (!v || v.length > 80 || !MEM_KINDS.includes(kind)) return;
  const m = memGet(); m[kind] = [v, ...(m[kind] || []).filter(x => x !== v)].slice(0, 3);
  try { localStorage.setItem(MEM_KEY, JSON.stringify(m)); } catch (_) {}
}
// Israeli ID: 9 digits with a check digit
const idOk = v => { const d = String(v).replace(/\D/g, ''); if (!d || d.length > 9) return false; const s = d.padStart(9, '0'); let t = 0; for (let i = 0; i < 9; i++) { let x = +s[i] * (i % 2 + 1); if (x > 9) x -= 9; t += x; } return t % 10 === 0; };
function warnFor(kind, v) {
  v = String(v || '').trim(); if (!v) return '';
  if (kind === 'id' && /^\d[\d\s-]*$/.test(v) && v.replace(/\D/g, '').length >= 5 && !idOk(v)) return LX().badId;
  if (kind === 'phone' && /\d/.test(v)) { const n = v.replace(/\D/g, '').length; if (n < 9 || n > 13) return LX().badPhone; }
  if (kind === 'email' && v.length > 3 && !/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(v)) return LX().badMail;
  return '';
}
const RTL_CH = /[֐-ࣿיִ-﷿ﹰ-﻿]/, LTR_CH = /[A-Za-zÀ-ɏЀ-ӿ]/;
const sleep = ms => new Promise(r => setTimeout(r, ms));
const clamp = (v, a, b) => Math.max(a, Math.min(b, v));

/* ---------------------------------------------------------------- עיצוב */
const css = document.createElement('style');
css.id = 'simanFillCss';
css.textContent = `
.fzl{position:absolute;inset:0;pointer-events:none;z-index:3}
.fz{position:absolute;pointer-events:auto;cursor:pointer;border-radius:3px;background:rgba(255,216,77,.30);outline:1.5px dashed #C99A00;outline-offset:0;transition:background .15s}
.fz::after{content:"";position:absolute;inset:-8px -4px}
.fz:hover,.fz:focus-visible{background:rgba(255,216,77,.55);outline:2px solid #6B2BD9}
.fz.check{border-radius:2px}
.fz.sig{background:rgba(107,43,217,.12);outline-color:#6B2BD9}
.fz.cur{background:rgba(107,43,217,.18);outline:2px solid #6B2BD9}
.fz.done{background:transparent;outline-color:transparent}
.fz.done:not(.check){pointer-events:none}
.fz.done:hover{outline:1px dashed rgba(107,43,217,.5)}
.fz .fzk{position:absolute;bottom:100%;inset-inline-end:0;margin-bottom:1px;font:600 10px/1.2 "Varela Round",Rubik,Arial,sans-serif;color:#4A1FA0;background:#FFF5C7;border-radius:4px 4px 0 0;padding:1px 5px;white-space:nowrap;opacity:0;pointer-events:none;direction:rtl}
.fz:hover .fzk,.fz.cur .fzk{opacity:1}
body.fz-off .fzl{display:none}
body[data-tool="pen"] .fzl,body[data-tool="highlight"] .fzl,body[data-tool="eraser"] .fzl,body[data-tool="redact"] .fzl,body[data-tool="snip"] .fzl,body[data-tool="edit"] .fzl,body[data-tool="place"] .fzl{display:none}
@media print{.fzl,.fzp,.fzbar{display:none!important}}
.fzbar{position:fixed;z-index:60;inset-inline-start:50%;transform:translateX(50%);bottom:calc(18px + env(safe-area-inset-bottom,0px));display:flex;gap:6px;align-items:center;background:#fff;color:#2B1660;border:2px solid #2B1660;border-radius:999px;box-shadow:3px 3px 0 #2B1660;padding:4px 6px 4px 6px;font:600 14px "Varela Round",Rubik,Arial,sans-serif;direction:rtl}
[dir=ltr] .fzbar{transform:translateX(-50%)}
.fzbar[hidden]{display:none}
.fzbar button{font:inherit;border:0;background:none;color:inherit;cursor:pointer;min-height:38px;padding:0 12px;border-radius:999px;white-space:nowrap}
@media (max-width:720px){.fzbar{bottom:calc(84px + env(safe-area-inset-bottom,0px));font-size:13.5px}}
.fzbar .go{background:#FFD84D;border:1.5px solid #2B1660}
.fzbar .x{width:34px;padding:0;font-size:18px;opacity:.7}
.fzp{position:fixed;z-index:61;inset-inline:0;bottom:0;margin:0 auto;max-width:620px;background:#fff;color:#2B1660;border:2px solid #2B1660;border-bottom:0;border-radius:18px 18px 0 0;box-shadow:0 -6px 30px rgba(43,22,96,.25);padding:10px 12px calc(10px + env(safe-area-inset-bottom,0px));font-family:"Varela Round",Rubik,Arial,sans-serif;direction:rtl}
.fzp[hidden]{display:none}
.fzp{z-index:2147483000}
body.fz-filling .a11y-fab,body.fz-filling .sb-back{visibility:hidden}
.fzp .hd{display:flex;align-items:center;gap:8px;margin-bottom:6px;font-size:14px}
.fzp .hd b{font-size:15px}
.fzp .hd .cnt{margin-inline-start:auto;color:#6B5A92;font-size:12.5px}
.fzp .lens{display:flex;justify-content:center;overflow:hidden;margin:0 0 8px;border:1.5px solid #CFC4EA;border-radius:12px;background:#fff;padding:4px}
.fzp .lens[hidden]{display:none}
.fzp .warn{margin-top:6px;font-size:13px;color:#9A3412;background:#FFF4E5;border-radius:8px;padding:5px 9px}
.fzp .warn[hidden],.fzp .mem[hidden]{display:none}
.fzp .mem{display:flex;gap:6px;margin-top:8px;overflow-x:auto;scrollbar-width:none}
.fzp .mem button{flex:none;max-width:70%;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;font:inherit;font-size:13.5px;min-height:36px;padding:0 12px;border-radius:999px;border:1.5px dashed #6B2BD9;background:#F4EEFF;color:#2B1660;cursor:pointer;unicode-bidi:plaintext}
.fzp .mem button::before{content:"↺ ";opacity:.6}
.fzbar .go.fin{background:#2ED3A0}
[data-theme=dark] .fzp .mem button{background:#241D48;color:#EDE9F7;border-color:#C9B6FA}
[data-theme=dark] .fzp .warn{background:#3A2414;color:#FFD3A8}
.fzp .lens canvas{display:block;max-width:100%;height:auto!important}
.fzp textarea{display:block;width:100%;box-sizing:border-box;min-height:46px;max-height:40vh;resize:none;overflow-y:auto;border:2px solid #6B2BD9;border-radius:12px;padding:10px 12px;font:16px/1.45 "AlefEmbed",Rubik,Arial,sans-serif;color:#1C2333;background:#FBFAFF;unicode-bidi:plaintext;text-align:start;transition:height .08s}
.fzp textarea:focus{outline:3px solid rgba(107,43,217,.25);outline-offset:0}
.fzp .row{display:flex;flex-wrap:wrap;gap:6px;margin-top:8px;align-items:center}
.fzp .row button{font:inherit;font-size:13.5px;min-height:40px;padding:0 12px;border-radius:12px;border:1.5px solid #CFC4EA;background:#fff;color:#2B1660;cursor:pointer}
.fzp .row button.main{background:#6B2BD9;border-color:#6B2BD9;color:#fff;font-weight:700}
.fzp .row button.sun{background:#FFD84D;border-color:#2B1660}
.fzp .row .sp{flex:1}
.fzp .tip{font-size:11.5px;color:#7D6FA3;margin-top:6px}
@media (pointer:coarse){.fzp .tip{display:none}}
[data-theme=dark] .fzp,[data-theme=dark] .fzbar{background:#1B1638;color:#EDE9F7;border-color:#C9B6FA}
[data-theme=dark] .fzp textarea{background:#120E28;color:#F4F1FF;border-color:#C9B6FA}
[data-theme=dark] .fzp .row button{background:#241D48;color:#EDE9F7;border-color:#4B3F86}
[data-theme=dark] .fzp .row button.main{background:#8B5CF6;border-color:#8B5CF6}
[data-theme=dark] .fzp .row button.sun,[data-theme=dark] .fzbar .go{background:#F5CD3D;color:#2B1660}
[data-theme=dark] .fzp .hd .cnt,[data-theme=dark] .fzp .tip{color:#B9AEE0}
[data-theme=dark] .fzp .lens{border-color:#4B3F86}
.fzp .q{font-size:14.5px;line-height:1.35;font-weight:600;margin:0 0 7px;max-height:4.1em;overflow-y:auto;overscroll-behavior:contain;unicode-bidi:plaintext}
.fzp .q[hidden]{display:none}
.fzp .hd .lab{min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.fzp .hd .ttl{flex:none}
.fzp .hd .cnt{flex:none}
.fzp .where{flex:none;display:flex;align-items:center;gap:6px;font:inherit;font-size:12.5px;color:inherit;background:#F4EEFF;border:1.5px solid #CFC4EA;border-radius:10px;padding:3px 8px 3px 5px;min-height:36px;cursor:pointer}
.fzp .where .pg{position:relative;display:block;width:19px;height:26px;border:1.5px solid #2B1660;border-radius:2px;background:#fff;overflow:hidden;direction:ltr}
.fzp .where .pg i{position:absolute;height:5px;min-width:5px;max-width:100%;background:#6B2BD9;border-radius:1px}
.fzp .lens{max-height:min(128px,21vh);align-items:flex-start}
@media (pointer:coarse){.fz.done:not(.check){pointer-events:auto}}
.fzbar .lst{width:38px;padding:0;font-size:17px}
.fzlist .pgh{position:sticky;top:-16px;z-index:1;background:#2B1660;color:#fff;font-size:13px;font-weight:700;border-radius:8px;padding:4px 10px;margin:10px 0 6px}
.fzlist .it{display:flex;gap:10px;align-items:flex-start;width:100%;text-align:start;font:inherit;border:1.5px solid #E2D9F5;border-radius:12px;background:#fff;color:#2B1660;padding:9px 11px;margin:0 0 6px;cursor:pointer;min-height:48px}
.fzlist .it .st{flex:none;width:22px;height:22px;border-radius:50%;border:2px solid #C99A00;background:#FFF5C7;display:grid;place-items:center;font-size:13px;font-weight:700;margin-top:1px}
.fzlist .it.ok .st{border-color:#1B9E77;background:#2ED3A0;color:#0B3B2C}
.fzlist .it.cur{border-color:#6B2BD9;box-shadow:0 0 0 2px rgba(107,43,217,.2)}
.fzlist .it .bd{display:grid;gap:2px;min-width:0;flex:1}
.fzlist .it b{font-size:14.5px;font-weight:600;line-height:1.3;display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical;overflow:hidden}
.fzlist .it .v{font-size:13.5px;color:#1C2333;unicode-bidi:plaintext;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.fzlist .it .e{font-size:12.5px;color:#7D6FA3}
[data-theme=dark] .fzp .where{background:#241D48;border-color:#4B3F86}
[data-theme=dark] .fzlist .it{background:#241D48;color:#EDE9F7;border-color:#4B3F86}
[data-theme=dark] .fzlist .it .v{color:#F4F1FF}
[data-theme=dark] .fzlist .pgh{background:#C9B6FA;color:#1B1638}
`;
css.textContent += `
.fzl .fz.cur,.fzl .fz.cur.done{background:rgba(107,43,217,.10);outline:3px solid #6B2BD9;outline-offset:1px;box-shadow:0 0 0 6px rgba(107,43,217,.22);animation:fzHere 1.1s ease-out 2;z-index:2}
.fzl .fz.cur .fzk{opacity:1;font-size:12px;color:#fff;background:#6B2BD9;padding:2px 8px;margin-bottom:4px;border-radius:6px}
.fzl .fz.cur .fzk::before{content:"✎ "}
@keyframes fzHere{0%{box-shadow:0 0 0 0 rgba(107,43,217,.55)}100%{box-shadow:0 0 0 22px rgba(107,43,217,0)}}
@media (prefers-reduced-motion:reduce){.fzl .fz.cur{animation:none}}
@media (min-width:820px) and (pointer:fine){
.fzp{left:14px;right:auto;bottom:14px!important;width:372px;max-width:calc(100vw - 28px);margin:0;border-bottom:2px solid #2B1660;border-radius:18px;box-shadow:4px 4px 0 #2B1660,0 10px 30px rgba(43,22,96,.22);max-height:calc(100dvh - 28px);overflow-y:auto}
.fzp.flip{left:auto;right:14px}
.fzp .lens{display:none!important}
}
@media (min-width:820px) and (pointer:fine) and (max-height:720px){
body.fz-filling header.bar,body.fz-filling #opts{display:none!important}
.fzp .tip{display:none}
.fzp .q{max-height:2.75em;font-size:13.5px;margin-bottom:5px}
.fzp textarea{max-height:4.6em}
}
`;
document.head.append(css);
// 6.3: autofill, progress, "הפרטים שלי"
css.textContent += `
.fzbar .auto{background:#6B2BD9;color:#fff;font-weight:700}
.fzbar .auto[hidden]{display:none}
.fzbar .me{width:38px;padding:0;font-size:17px}
.fzbar .prog{width:54px;height:6px;border-radius:3px;background:#E7E0F7;overflow:hidden;flex:none}
.fzbar .prog i{display:block;height:100%;width:0;background:#2ED3A0;border-radius:3px;transition:width .3s}
@media (max-width:520px){.fzbar .auto span{display:none}.fzbar .prog{width:34px}}
.fzp .pbar{height:4px;border-radius:2px;background:#EDE7FA;margin:-2px 0 8px;overflow:hidden}
.fzp .pbar i{display:block;height:100%;width:0;background:#6B2BD9;transition:width .3s}
.fzundo{position:fixed;z-index:2147483001;left:50%;transform:translateX(-50%);bottom:calc(76px + env(safe-area-inset-bottom,0px));display:flex;gap:10px;align-items:center;background:#2B1660;color:#fff;border-radius:14px;padding:10px 12px 10px 14px;font:600 14px "Varela Round",Rubik,Arial,sans-serif;direction:rtl;box-shadow:0 8px 24px rgba(0,0,0,.25);max-width:calc(100vw - 24px)}
.fzundo[hidden]{display:none}
.fzundo button{font:inherit;border:0;border-radius:10px;padding:7px 12px;background:#FFD84D;color:#2B1660;cursor:pointer;flex:none}
@media (max-width:720px){.fzundo{bottom:calc(140px + env(safe-area-inset-bottom,0px))}}
.fzdlg{border:2px solid #2B1660;border-radius:18px;box-shadow:4px 4px 0 #2B1660;padding:16px;max-width:min(560px,calc(100vw - 20px));width:100%;font-family:"Varela Round",Rubik,Arial,sans-serif;direction:rtl;color:#2B1660;background:#fff}
.fzdlg::backdrop{background:rgba(20,10,50,.45)}
.fzdlg h3{margin:0 0 8px;font-size:18px}
.fzdlg .note{font-size:13px;color:#6B5A92;margin:6px 0}
.fzdlg .ppl{display:grid;gap:8px;margin:10px 0}
.fzdlg .ppl button,.fzdlg .acts button,.fzdlg .cancel{font:inherit;font-size:15px;border:1.5px solid #CFC4EA;border-radius:12px;background:#fff;color:#2B1660;padding:10px 14px;cursor:pointer}
.fzdlg .ppl button{background:#F4EEFF;font-weight:700}
.fzdlg .tabs{display:flex;flex-wrap:wrap;gap:6px;margin:4px 0 10px}
.fzdlg .tabs button{font:inherit;font-size:13.5px;border:1.5px solid #CFC4EA;border-radius:999px;background:#fff;color:#2B1660;padding:6px 12px;cursor:pointer}
.fzdlg .tabs button[aria-pressed=true]{background:#6B2BD9;border-color:#6B2BD9;color:#fff}
.fzdlg .tabs .add{border-style:dashed}
.fzdlg .grid{display:grid;grid-template-columns:1fr 1fr;gap:8px}
.fzdlg .fld{display:grid;gap:3px;font-size:12.5px;color:#6B5A92}
.fzdlg .fld input,.fzdlg .fld select{font:inherit;font-size:15px;color:#1C2333;border:1.5px solid #CFC4EA;border-radius:10px;padding:8px 10px;background:#FBFAFF;min-width:0}
.fzdlg{max-height:calc(100dvh - 24px);overflow:auto;overscroll-behavior:contain}
.fzdlg .acts{display:flex;gap:8px;align-items:center;margin-top:10px;position:sticky;bottom:-16px;background:inherit;padding:10px 0 12px;border-top:1px solid #EDE7FA}
.fzdlg .acts .ok{background:#6B2BD9;border-color:#6B2BD9;color:#fff;font-weight:700}
.fzdlg .acts .del{color:#B3232A;border-color:#F0C4C4}
@media (max-width:520px){.fzdlg .grid{grid-template-columns:1fr}}
[data-theme=dark] .fzdlg{background:#1B1638;color:#EDE9F7;border-color:#C9B6FA}
[data-theme=dark] .fzdlg .fld input,[data-theme=dark] .fzdlg .fld select{background:#120E28;color:#F4F1FF;border-color:#4B3F86}
[data-theme=dark] .fzdlg .ppl button,[data-theme=dark] .fzdlg .tabs button,[data-theme=dark] .fzdlg .acts button,[data-theme=dark] .fzdlg .cancel{background:#241D48;color:#EDE9F7;border-color:#4B3F86}
`;

/* ---------------------------------------------------------------- זיהוי */
// what a label next to a blank asks for
// Hebrew in many PDFs is stored backwards ("ךיראת"): the label is read both ways
function kindOf(t) {
  const a = kindOf1(t); if (a !== "text" || !RTL_CH.test(String(t || ""))) return a;
  const b = kindOf1([...String(t)].reverse().join("")); return b || a;
}
function kindOf1(t) {
  t = String(t || '').replace(/[|_=~<>"'״׳`.,;()\[\]{}:：*]/g, ' ').replace(/\s+/g, ' ').trim();
  if (!t) return null;
  t = t.replace(/מורש[הי]\s+ה?חתימה/g, ' ').trim();   // "שם מורשה החתימה" asks for a name
  if (/חתימ|ח\s?ת\s?י\s?מ|signature|sign here|توقيع|подпис/i.test(t)) return 'sig';
  if (/תאריך|date|تاريخ|дата/i.test(t)) return 'date';
  if (/(^|\s)ת\s?ז(\s|$)|תעודת ה?זהות|מס(פר)?\s*ה?זהות|\bid\b|identity|هوية|паспорт/i.test(t)) return 'id';
  if (/מייל|דוא\s?ל|דואר\s+אלקטרוני|e-?mail|بريد|почт/i.test(t)) return 'email';
  if (/טלפון|נייד|phone|mobile|هاتف|телефон/i.test(t)) return 'phone';
  if (/כתובת|רחוב|address|عنوان|адрес/i.test(t)) return 'addr';
  // (6.9.7: "שם המוסד" and "מספר הילדים במשפחה" are not a person's name)
  if (/(^|\s)ה?שם(?!\s+ה?(?:מוסד|בית|חברה|עסק|בנק|סניף|גן|קופ|מעסיק|ארגון|עמות|רשות|יישוב|עיר|רחוב|תרופ|מקצוע|קורס|כיתה))(\s|$)|שם\s+ה?משפחה|name|اسم|имя|фамил/i.test(t)) return 'name';
  return 'text';
}
const BLANK = /_{3,}|\.{6,}|…{3,}|-{6,}|‗{3,}/g;
const BOXCH = /[☐□▢◻❏❑⬜]/g;

const flipRuns = s => s.split(/([_.…‗-]{3,})/).reverse().join('');
async function textOf(page, vp) {
  const tc = await page.getTextContent();
  const out = [];
  for (const it of tc.items) {
    const s = String(it.str || ''); if (!s.trim()) continue;
    // 6.9.7: a Hebrew line that is mostly a blank ("____ :שם") is kept by the file left to right. It is put back in
    // reading order (the words, then the blank), and its letters are counted from its right
    const vis = it.dir === 'ltr' && RTL_CH.test(s) && /[_.…‗-]{3,}/.test(s);
    const tx = it.transform, fh = Math.hypot(tx[2], tx[3]) || 10;
    const p1 = vp.convertToViewportPoint(tx[4], tx[5]), p2 = vp.convertToViewportPoint(tx[4] + (it.width || fh * s.length * .5), tx[5] + fh);
    out.push({ s: vis ? flipRuns(s) : s, fh, x0: Math.min(p1[0], p2[0]), x1: Math.max(p1[0], p2[0]), y0: Math.min(p1[1], p2[1]), y1: Math.max(p1[1], p2[1]), rtl: it.dir === 'rtl' || RTL_CH.test(s), prtl: vis || (it.dir ? it.dir === 'rtl' : RTL_CH.test(s)) });
  }
  return joinLine(out);
}
/* 6.4.1: many PDFs keep one line in several pieces: "שם מאשר ההצעה ____________" + "___" + "______", or "ח" +
   "תימה +חותמת ______". Each piece alone gave a blank line cut into small places (the text then broke to a new
   line in a box of a few points) and labels cut in the middle ("תימה" is not "חתימה": no signature place).
   Pieces that touch on the same line become one, and each keeps where its letters are (segs). */
function joinLine(items) {
  const lines = [];
  for (const it of [...items].sort((a, b) => a.y1 - b.y1)) {
    const ln = lines.find(l => Math.abs(l.y1 - it.y1) < Math.max(1.5, Math.min(l.fh, it.fh) * .25) && Math.max(l.fh, it.fh) / Math.min(l.fh, it.fh) < 1.4);
    if (ln) ln.items.push(it); else lines.push({ y1: it.y1, fh: it.fh, items: [it] });
  }
  const out = [];
  for (const ln of lines) {
    const row = ln.items.sort((a, b) => a.x0 - b.x0);
    let grp = [row[0]];
    const flush = () => {
      if (grp.length === 1) { const t = grp[0]; t.segs = [{ i0: 0, i1: t.s.length, x0: t.x0, x1: t.x1, rtl: t.prtl, s: t.s, fh: t.fh }]; out.push(t); return; }
      const rtl = grp.some(t => RTL_CH.test(t.s)) ? grp.filter(t => t.rtl).length * 2 >= grp.length || RTL_CH.test(grp[grp.length - 1].s) : false;
      const order = rtl ? [...grp].reverse() : grp;   // reading order: a Hebrew line starts at its right
      let s = '', prev = null; const segs = [];
      for (const t of order) {
        if (prev) { const gap = rtl ? prev.x0 - t.x1 : t.x0 - prev.x1; if (gap > Math.min(prev.fh, t.fh) * .12 && !/\s$/.test(s)) s += ' '; }
        segs.push({ i0: s.length, i1: s.length + t.s.length, x0: t.x0, x1: t.x1, rtl: t.prtl, s: t.s, fh: t.fh }); s += t.s; prev = t;
      }
      out.push({ s, fh: Math.max(...grp.map(t => t.fh)), x0: Math.min(...grp.map(t => t.x0)), x1: Math.max(...grp.map(t => t.x1)), y0: Math.min(...grp.map(t => t.y0)), y1: Math.max(...grp.map(t => t.y1)), rtl, segs });
    };
    for (let i = 1; i < row.length; i++) {
      const a = grp[grp.length - 1], b = row[i], gap = b.x0 - a.x1;
      if (gap <= Math.min(a.fh, b.fh) * .35 && gap > -Math.min(a.fh, b.fh)) grp.push(b); else { flush(); grp = [b]; }
    }
    flush();
  }
  return out;
}
// where letters i0..i1 of an item stand on the page: measured by the width of the letters, not their number
// (an underscore is not as wide as a letter, so counting letters put the place a little off)
const mw = document.createElement('canvas').getContext('2d');
function spanOf(it, i0, i1) {
  let x0 = Infinity, x1 = -Infinity;
  for (const g of it.segs || [{ i0: 0, i1: it.s.length, x0: it.x0, x1: it.x1, rtl: it.rtl, s: it.s, fh: it.fh }]) {
    const a = Math.max(i0, g.i0) - g.i0, b = Math.min(i1, g.i1) - g.i0; if (b <= a) continue;
    mw.font = `${Math.max(4, g.fh || 10)}px Arial`;
    const all = mw.measureText(g.s).width || 1, f = k => mw.measureText(g.s.slice(0, k)).width / all, span = g.x1 - g.x0;
    const p = g.rtl ? [g.x1 - span * f(b), g.x1 - span * f(a)] : [g.x0 + span * f(a), g.x0 + span * f(b)];
    x0 = Math.min(x0, p[0]); x1 = Math.max(x1, p[1]);
  }
  return x0 <= x1 ? [x0, x1] : [it.x0, it.x1];
}
// the words next to a blank on the same line (Hebrew: to its right, otherwise to its left), and their size
function labelFor(items, b, pageRtl) {
  const midY = (b.y0 + b.y1) / 2, tall = b.y1 - b.y0 > 24;   // a table cell: the words anywhere beside it, not only at its middle
  const cand = items.filter(t => !t.blank && t.y0 < b.y1 + 2 && t.y1 > b.y0 - 6 && (tall ? (t.y0 + t.y1) / 2 > b.y0 - 2 && (t.y0 + t.y1) / 2 < b.y1 + 2 : Math.abs((t.y0 + t.y1) / 2 - midY) < Math.max(8, t.fh)));
  const right = cand.filter(t => t.x0 >= b.x1 - 3).sort((a, c) => a.x0 - c.x0)[0];
  const left = cand.filter(t => t.x1 <= b.x0 + 3).sort((a, c) => c.x1 - a.x1)[0];
  const near = t => t && Math.abs((t === right ? t.x0 - b.x1 : b.x0 - t.x1)) < 160;
  const first = pageRtl ? (near(right) ? right : near(left) ? left : null) : (near(left) ? left : near(right) ? right : null);
  if (first) return { text: first.s, fh: first.fh };
  // the label is written above the line ("שם מלא של התלמיד/ה:" and the line under it)
  const above = items.filter(t => !t.blank && t.y1 <= b.y0 + 7 && b.y0 - t.y1 < Math.max(14, t.fh * 1.6) && t.x0 < b.x1 && t.x1 > b.x0)
    .sort((a, c) => c.y1 - a.y1)[0];
  // (the whole title: "הערות כלליות/סיכום" and "והמלצות" are two pieces of one line)
  return above ? { text: items.filter(t => !t.blank && Math.abs(t.y1 - above.y1) < 4 && t.x0 < b.x1 + 20 && t.x1 > b.x0 - 20).sort((a, c) => pageRtl ? c.x1 - a.x1 : a.x0 - c.x0).map(t => t.s).join(' '), fh: above.fh, above: true } : null;
}

// the page drawn small: ink as 1/0
async function inkOf(page) {
  const v1 = page.getViewport({ scale: 1 }), k = Math.min(2, 1500 / Math.max(v1.width, v1.height));
  const vp = page.getViewport({ scale: k });
  const c = document.createElement('canvas'); c.width = Math.round(vp.width); c.height = Math.round(vp.height);
  const g = c.getContext('2d', { willReadFrequently: true }); g.fillStyle = '#fff'; g.fillRect(0, 0, c.width, c.height);
  await page.render({ canvasContext: g, viewport: vp, annotationMode: 0 }).promise;
  const W = c.width, H = c.height, d = g.getImageData(0, 0, W, H).data, dark = new Uint8Array(W * H);
  for (let i = 0, j = 0; i < dark.length; i++, j += 4) dark[i] = (d[j] * .3 + d[j + 1] * .59 + d[j + 2] * .11) < 190 ? 1 : 0;   // (6.9.8: 190, was 165: hair-thin rules of tables and check boxes come out grey)
  const out = { W, H, k, dark, g };
  c.width = c.height = 0; // the picture itself is not needed any more
  return out;
}
const inkIn = (I, x0, y0, x1, y1) => {
  x0 = Math.max(0, Math.round(x0)); y0 = Math.max(0, Math.round(y0)); x1 = Math.min(I.W - 1, Math.round(x1)); y1 = Math.min(I.H - 1, Math.round(y1));
  if (x1 < x0 || y1 < y0) return 0; let n = 0;
  for (let y = y0; y <= y1; y++) { const r = y * I.W; for (let x = x0; x <= x1; x++) n += I.dark[r + x]; }
  return n / ((x1 - x0 + 1) * (y1 - y0 + 1));
};
// horizontal strokes (blank lines and the rules of tables), each split where a vertical rule crosses it
function strokes(I) {
  const { W, H, dark } = I, minL = Math.round(W * .035), gap = Math.max(2, Math.round(W * .003)), runs = [];
  for (let y = 0; y < H; y++) { const row = y * W; let x = 0;
    while (x < W) { if (!dark[row + x]) { x++; continue; }
      let e = x, x1 = x, miss = 0; while (e < W && miss <= gap) { if (dark[row + e]) { x1 = e; miss = 0; } else miss++; e++; }
      if (x1 - x >= minL) { let f = 0; for (let k = x; k <= x1; k++) f += dark[row + k]; if (f / (x1 - x + 1) > .72) runs.push({ x0: x, x1, y }); }
      x = e; } }
  const lines = [];
  for (const r of runs) { const l = lines.find(l => r.y - l.y1 <= 1 && r.x0 < l.x1 && r.x1 > l.x0);
    if (l) { l.y1 = r.y; l.x0 = Math.min(l.x0, r.x0); l.x1 = Math.max(l.x1, r.x1); } else lines.push({ x0: r.x0, x1: r.x1, y0: r.y, y1: r.y }); }
  // thick = a filled bar or a picture, not a line
  return lines.filter(l => l.y1 - l.y0 <= Math.max(4, H * .004));
}
// how far a vertical rule goes up from (x, y)
function vUp(I, x, y) {
  let best = 0;
  for (let dx = -1; dx <= 1; dx++) { const xx = x + dx; if (xx < 0 || xx >= I.W) continue;
    let h = 0, miss = 0, yy = y - 1; while (yy >= 0 && miss <= 1) { if (I.dark[yy * I.W + xx]) { h = y - yy; miss = 0; } else miss++; yy--; }
    best = Math.max(best, h); }
  return best;
}
// how far a vertical rule goes down from (x, y): the top edge of a table or of a frame
function vDown(I, x, y) {
  let best = 0;
  for (let dx = -1; dx <= 1; dx++) { const xx = x + dx; if (xx < 0 || xx >= I.W) continue;
    let h = 0, miss = 0, yy = y + 1; while (yy < I.H && miss <= 1 && yy - y < I.H * .05) { if (I.dark[yy * I.W + xx]) { h = yy - y; miss = 0; } else miss++; yy++; }
    best = Math.max(best, h); }
  return best;
}
// the rule above a table cell: the first row, going up, that is mostly ink across the cell
function cellTop(I, x0, x1, y, hMax) {
  for (let d = 3; d <= hMax; d++) if (inkIn(I, x0 + 3, y - d, x1 - 3, y - d) > .6) return y - d;
  return y - hMax;
}
function pieces(I, ln) {
  const y = ln.y0, minV = Math.round(I.H * .012), cuts = [];
  for (let x = ln.x0; x <= ln.x1; x++) { const h = vUp(I, x, y); if (h >= minV) { if (cuts.length && x - cuts[cuts.length - 1].x <= 3) { const c = cuts[cuts.length - 1]; if (h > c.h) { c.h = h; } continue; } cuts.push({ x, h }); } }
  if (!cuts.length) return [{ x0: ln.x0, x1: ln.x1, cell: false }];
  const pts = [{ x: ln.x0, h: 0 }, ...cuts, { x: ln.x1, h: 0 }], out = [];
  for (let i = 0; i < pts.length - 1; i++) { const a = pts[i], b = pts[i + 1]; if (b.x - a.x < 6) continue;
    out.push({ x0: a.x, x1: b.x, cell: a.h > 0 && b.h > 0, h: Math.min(a.h || 0, b.h || 0) || Math.max(a.h, b.h) }); }
  return out;
}

async function detectPage(P, widgets) {
  const page = P.page, vp1 = page.getViewport({ scale: 1 }), W1 = vp1.width, H1 = vp1.height;
  let items = []; try { items = await textOf(page, vp1); } catch (_) {}
  const rtlN = items.filter(t => t.rtl).reduce((n, t) => n + t.s.length, 0), allN = items.reduce((n, t) => n + t.s.length, 0) || 1;
  const pageRtl = items.length ? rtlN / allN > .25 : /^(he|ar)/.test(LANG());
  const out = [];
  const push = t => {
    t.w = t.x1 - t.x0; t.h = t.y1 - t.y0; if (t.w < 6 || t.h < 4) return;
    if (widgets.some(r => t.x0 < r[2] && t.x1 > r[0] && t.y0 < r[3] && t.y1 > r[1])) return;  // a real form field is already there
    const dup = out.find(o => o.x0 < t.x1 - 3 && o.x1 > t.x0 + 3 && Math.abs(o.y1 - t.y1) < Math.max(6, Math.min(t.h, o.h || t.h) * .6));
    if (dup) return; out.push(t);
  };
  // 1. blanks written as characters: "שם: ________", "........", "☐ אני מסכים/ה"
  for (const it of items) {
    const s = it.s, n = s.length, span = it.x1 - it.x0;
    const ms = [...s.matchAll(new RegExp(BLANK.source, "g"))];
    ms.forEach((m, mi) => {
      const [x0, x1] = spanOf(it, m.index, m.index + m[0].length);
      // its own label: the words just before it ("שם: ____ כיתה: ____" — "כיתה" for the second one, not the whole
      // line); a blank at the start of the line takes the words after it
      const from = mi ? ms[mi - 1].index + ms[mi - 1][0].length : 0, to = mi < ms.length - 1 ? ms[mi + 1].index : n;
      const before = s.slice(from, m.index).replace(/[(（]\s*$/, '').trim(), after = s.slice(m.index + m[0].length, to).trim();
      // (in a Hebrew line the words of a blank come before it, never after it)
      const rest = before.length > 1 ? before : !mi && !it.rtl && after.length > 1 && !/^[(（]/.test(after) ? after : '';
      const lb = rest.length > 1 ? { text: rest, fh: it.fh } : null;
      const bl = { x0, x1, y0: it.y1 - Math.max(14, it.fh * 1.5), y1: it.y1 + it.fh * .15 };
      const lab = lb || labelFor(items, bl, pageRtl);
      push({ ...bl, kind: kindOf(lab && lab.text) || 'text', fh: lab ? lab.fh : it.fh, label: lab ? lab.text : '', rtl: pageRtl, weak: !lb, lead: !mi && before.length < 2 });
      if (m[0].length === n) it.blank = true;
    });
    // check boxes written as a character
    for (const m of [...s.matchAll(new RegExp(BOXCH.source, "g"))]) {
      const [x0, x1] = spanOf(it, m.index, m.index + 1), sz = Math.max(x1 - x0, it.fh * .8);
      push({ x0: (x0 + x1) / 2 - sz / 2, x1: (x0 + x1) / 2 + sz / 2, y0: it.y1 - it.fh * .85, y1: it.y1 - it.fh * .85 + sz, kind: 'check', label: '', rtl: pageRtl }); }
  }
  // 2. lines, table cells and check boxes drawn on the page (and every scanned form)
  let I = null; try { I = await inkOf(page); } catch (e) { console.warn('fill: page picture', e); }
  if (I) {
    const k = I.k, toV = v => v / k;
    // (6.9.8: a check box drawn by a symbol font is a "letter" of the file; only real words mean the box is taken)
    const wordBox = (x0, y0, x1, y1) => items.some(t => !t.blank && /[A-Za-z0-9֐-׿؀-ۿЀ-ӿ]/.test(t.s) && t.x0 < x1 - 2 && t.x1 > x0 + 2 && t.y0 < y1 - 1 && t.y1 > y0 + 1);
    const textBox = (x0, y0, x1, y1) => items.some(t => !t.blank && t.x0 < x1 - 2 && t.x1 > x0 + 2 && t.y0 < y1 - 1 && t.y1 > y0 + 1);
    /* 6.10.22: a row of small boxes, one letter or digit in each ("מס' תיק", "ח.פ / ע.מ / ת"ז"): one place to fill,
       and every character goes into its own box (combWrite). Before, each box was too small to be a place at all */
    const combsOf = (pcs, ln) => {
      const used = new Set(), small = pc => pc.cell && pc.x1 - pc.x0 >= I.W * .008 && pc.x1 - pc.x0 < I.W * .05;
      for (let i = 0; i < pcs.length;) {
        if (!small(pcs[i])) { i++; continue; }
        const w0 = pcs[i].x1 - pcs[i].x0; let j = i + 1;
        while (j < pcs.length && small(pcs[j]) && pcs[j].x0 - pcs[j - 1].x1 <= 3 && Math.abs(pcs[j].x1 - pcs[j].x0 - w0) <= w0 * .3) j++;
        const run = pcs.slice(i, j); i = j;
        if (run.length < 4) continue;
        const top = cellTop(I, run[0].x0, run[0].x1, ln.y0, Math.min(...run.map(p => p.h))), hh = ln.y0 - top;
        if (hh < I.H * .008 || hh > w0 * 2.5) continue;                                                   // a box, not a tall column
        if (run.some(p => inkIn(I, p.x0 + 3, top + 3, p.x1 - 3, ln.y0 - 3) > .006)) continue;             // something is written in them
        run.forEach(p => used.add(p));
        push({ x0: toV(run[0].x0) + 1, x1: toV(run[run.length - 1].x1) - 1, y0: toV(top) + 1, y1: toV(ln.y0) - 1, kind: 'cell', sub: null, label: '', rtl: pageRtl, fh: 0, empty: true,
          comb: run.map(p => [toV(p.x0), toV(p.x1)]) });
      }
      return used;
    };
    for (const ln of strokes(I)) {
      const pcs = pieces(I, ln), inComb = combsOf(pcs, ln);
      for (const pc of pcs) {
        if (inComb.has(pc)) continue;
        const len = pc.x1 - pc.x0; if (len < I.W * .035) continue;
        if (pc.cell) {
          // a table cell: the rule above it is where the vertical rules start
          const top = cellTop(I, pc.x0, pc.x1, ln.y0, pc.h), hh = ln.y0 - top; if (hh < I.H * .011 || hh > I.H * .5) continue;
          const ix0 = pc.x0 + 3, ix1 = pc.x1 - 3, iy0 = ln.y0 - hh + 3, iy1 = ln.y0 - 3;
          const X0 = toV(pc.x0), X1 = toV(pc.x1), Y0 = toV(ln.y0 - hh), Y1 = toV(ln.y0);
          const inside = items.filter(t => !t.blank && (t.x0 + t.x1) / 2 > X0 && (t.x0 + t.x1) / 2 < X1 && (t.y0 + t.y1) / 2 > Y0 && (t.y0 + t.y1) / 2 < Y1);
          if (inkIn(I, ix0, iy0, ix1, iy1) > .006 || inside.length) {   // (words that only touch the cell's edge from the row above do not fill it)
            /* 6.9.7: a box with a question at its top and room under it ("תיאור כללי של התלמיד…:" and an empty
               box), or words at its start and room beside them ("בתאריך:"): the room is the place to fill.
               Found by the picture of the page, so it works in a scanned form too. */
            if (len < I.W * .13 || hh > I.H * .45) continue;
            const rowInk = y => { let n = 0; for (let x = ix0; x <= ix1; x++) n += I.dark[y * I.W + x]; return n; };
            let yInk = iy1; while (yInk > iy0 && rowInk(yInk) < 2) yInk--;
            const free = toV(iy1 - yInk), used = toV(yInk - iy0);
            const words = inside.sort((a, b) => Math.abs(a.y1 - b.y1) < 4 ? (pageRtl ? b.x1 - a.x1 : a.x0 - b.x0) : a.y1 - b.y1).map(t => t.s).join(' ').replace(/\s+/g, ' ').trim();
            const fh = inside.reduce((m, t) => Math.max(m, t.fh), 0), asks = /[:：?？]\s*$/.test(words) || /[:：?？]\s*[)）]?\s*$/.test(words) && free >= 30;
            if (free >= 13 && used <= Math.max(64, toV(hh) * .6) && words.length <= 320 && (asks || free >= 45 || (!items.length && free >= 16))) {   // (a scanned page has no words to read: any real room under the ink of a box counts)
              push({ x0: X0 + 1, x1: X1 - 1, y0: toV(yInk) + 2, y1: Y1 - 1, kind: 'cell', sub: words.length > 40 ? 'text' : kindOf(words), label: words, rtl: pageRtl, fh, area: free >= 26, inCell: true, free, asks, box: [X0, Y0, X1, Y1] });
            } else if (inside.length && asks) {
              const sub = words.length > 40 ? 'text' : kindOf(words);
              // one line of words at the start of the box: the room beside them
              let a = ix1, b = ix0; for (let x = ix0; x <= ix1; x++) { let n = 0; for (let y = iy0; y <= iy1; y++) n += I.dark[y * I.W + x]; if (n) { if (x < a) a = x; if (x > b) b = x; } }
              const fl = toV(a - ix0), fr = toV(ix1 - b), side = Math.max(fl, fr);
              if (toV(hh) < 60 && side >= Math.max(50, toV(len) * .4)) push({ x0: fl >= fr ? X0 + 1 : toV(b) + 4, x1: fl >= fr ? toV(a) - 4 : X1 - 1, y0: Y0 + 1, y1: Y1 - 1, kind: 'cell', sub, label: words, rtl: pageRtl, fh, inCell: true, free: 0, asks, box: [X0, Y0, X1, Y1] });
              // 6.9.8: the words fill their cell and a narrow strip is left under them ("שם ההורה/האפוטרופוס:" in a
              // low row): one line in small letters fits there
              else if (free >= 5.5 && words.length <= 40 && toV(hh) < 40) push({ x0: X0 + 1, x1: X1 - 1, y0: toV(yInk) + .5, y1: Y1 - .5, kind: 'cell', sub, label: words, rtl: pageRtl, fh, inCell: true, tight: true, free: 0, asks, box: [X0, Y0, X1, Y1] });
              // 6.9.8: a wide box that its question fills to the end (the form left no room in it): the empty strip
              // of the page just under the box is where the answer goes
              else if (len >= I.W * .5) { const yb = ln.y1 + 3, maxG = Math.round(I.H * .12); let gp = 0;
                while (gp < maxG && yb + gp < I.H - 1 && rowInk(yb + gp) < 2) gp++;
                if (toV(gp) >= 12) push({ x0: X0 + 1, x1: X1 - 1, y0: toV(yb) + 1, y1: toV(yb + gp) - 2, kind: 'cell', sub: 'text', label: words, rtl: pageRtl, fh, area: true, inCell: true, under: true, free: 0, asks, box: [X0, Y0, X1, toV(yb + gp)] }); }
            }
            continue;
          }
          if (len < I.W * .06 && Math.abs(len - hh) < hh * .3) { push({ x0: X0 + 1, x1: X1 - 1, y0: Y0 + 1, y1: Y1 - 1, kind: 'check', label: '', rtl: pageRtl, empty: true }); continue; }
          const lab = labelFor(items, { x0: X0, x1: X1, y0: Y0, y1: Y1 }, pageRtl);
          push({ x0: X0 + 1, x1: X1 - 1, y0: Y0 + 1, y1: Y1 - 1, kind: 'cell', sub: lab ? kindOf(lab.text) : null, label: lab ? lab.text : '', rtl: pageRtl, fh: lab ? lab.fh : 0, empty: true, side: lab && !lab.above ? lab.text : '', area: toV(hh) >= 44 && toV(len) >= 120 });
        } else {
          if (len > I.W * .8) continue;                         // a rule across the page
          const dn = Math.round(I.H * .012);
          if (vDown(I, pc.x0, ln.y1) >= dn || vDown(I, pc.x1, ln.y1) >= dn) continue; // the top edge of a table or a frame
          // room above the line, up to the ink above it
          let up = 0; const maxUp = Math.round(I.H * .03);
          for (let d = 3; d <= maxUp; d++) { if (inkIn(I, pc.x0 + 2, ln.y0 - d, pc.x1 - 2, ln.y0 - d) > .02) break; up = d; }
          if (up < I.H * .009) continue;                        // letters sit on it: underlined text
          if (inkIn(I, pc.x0, ln.y1 + 2, pc.x1, ln.y1 + Math.round(I.H * .006)) > .25) continue; // part of a block of text
          const X0 = toV(pc.x0), X1 = toV(pc.x1), Y1 = toV(ln.y0), Y0 = toV(ln.y0 - up);
          if (textBox(X0, Y0 + 2, X1, Y1 - 1)) continue;
          const lab = labelFor(items, { x0: X0, x1: X1, y0: Y0, y1: Y1 }, pageRtl);
          push({ x0: X0, x1: X1, y0: Y0, y1: Y1 + 1, kind: kindOf(lab && lab.text) || 'text', label: lab ? lab.text : '', rtl: pageRtl, fh: lab ? lab.fh : 0, weak: !lab || !!lab.above });
        }
      }
    }
    const cells = out.filter(o => o.empty), ovl = (a0, a1, b0, b1) => (Math.min(a1, b1) - Math.max(a0, b0)) / Math.max(1, Math.min(a1 - a0, b1 - b0));
    // an empty cell of a table is named by the heading of its column (and the words that start its row, when they ask)
    const headOf = c => {
      const up = cells.find(o => o !== c && o.kind === 'cell' && Math.abs(o.y1 - c.y0) < 8 && ovl(o.x0, o.x1, c.x0, c.x1) > .8);
      if (up) return up.head !== undefined ? up.head : (up.head = headOf(up));
      const col = items.filter(t => !t.blank && (t.x0 + t.x1) / 2 > c.x0 && (t.x0 + t.x1) / 2 < c.x1 && t.y1 <= c.y0 + 2 && c.y0 - t.y1 < 70).sort((a, b) => b.y1 - a.y1);
      if (!col.length || c.y0 - col[0].y1 > 45) return null;
      const take = [col[0]]; for (let j = 1; j < col.length && take.length < 8; j++) { const lo = take[take.length - 1]; if (lo.y1 - col[j].y1 > col[j].fh * 1.7) break;
        // (a rule between two lines: the upper one is another row of the table, like a title row over the headings)
        let cut = false; for (let y = Math.round(col[j].y1 * k) + 1; y < Math.round(lo.y0 * k) + 2 && !cut; y++) cut = inkIn(I, c.x0 * k + 3, y, c.x1 * k - 3, y) > .6;
        if (cut) break; take.push(col[j]); }
      // the heading stands in its own cell of the same column: the column's side rules go on up beside it
      // (a title over the whole table does not name each of its cells)
      const need = (c.y0 - Math.min(...take.map(t => t.y0))) * k * .8, yy = Math.round(c.y0 * k);
      if (Math.max(vUp(I, Math.round((c.x0 - 1) * k), yy), vUp(I, Math.round((c.x1 + 1) * k), yy)) < need) return null;
      take.sort((a, b) => Math.abs(a.y1 - b.y1) < 4 ? (pageRtl ? b.x1 - a.x1 : a.x0 - b.x0) : a.y1 - b.y1);
      return { text: take.map(t => t.s).join(' ').replace(/\s+/g, ' ').trim(), fh: take[0].fh };
    };
    for (const c of cells) { if (c.kind !== 'cell') continue;
      const h = c.head !== undefined ? c.head : (c.head = headOf(c));
      if (!h && !c.label) { // a box alone on the page: the title just above it ("הערות כלליות" and an empty box)
        const ab = items.filter(t => !t.blank && t.y1 <= c.y0 + 2 && c.y0 - t.y1 < 30 && t.x0 < c.x1 && t.x1 > c.x0).sort((a, b) => b.y1 - a.y1)[0];
        if (ab) { c.label = items.filter(t => !t.blank && Math.abs(t.y1 - ab.y1) < 4 && t.x0 < c.x1 && t.x1 > c.x0).sort((a, b) => pageRtl ? b.x1 - a.x1 : a.x0 - b.x0).map(t => t.s).join(' '); c.fh = ab.fh; c.sub = c.label.length > 40 ? 'text' : kindOf(c.label); } }
      if (!h || !h.text) continue;
      const row = c.side && /[:：]\s*$/.test(c.side) ? c.side.replace(/[:：]\s*$/, '') : '';
      const kd = kindOf(h.text); c.label = h.text + (row ? ' · ' + row : ''); c.sub = kd; c.fh = c.fh || h.fh; }
    // 6.9.8: a check box that the file writes as a letter of a symbol font (it reads as "∕" or the like): the letter
    // is taken as a box when what is drawn in its place is an empty square
    for (const it of items) { if (it.blank) continue;
      [...it.s].forEach((ch, ci) => { if (/[\sA-Za-z0-9֐-׿؀-ۿЀ-ӿ.,:;!?()\[\]{}'"*•·\-–—_\/\\|+=<>%&#@]/.test(ch) || ci !== it.s.indexOf(ch, ci)) return;
        const [sx0, sx1] = spanOf(it, ci, ci + 1);
        const px0 = Math.max(0, Math.floor((sx0 - 1) * k)), px1 = Math.min(I.W - 1, Math.ceil((sx1 + 1) * k)), py0 = Math.max(0, Math.floor((it.y0 - 3) * k)), py1 = Math.min(I.H - 1, Math.ceil((it.y1 + 4) * k));
        let a = 1e9, b = -1, c = 1e9, d = -1;
        for (let y = py0; y <= py1; y++) for (let x = px0; x <= px1; x++) if (I.dark[y * I.W + x]) { if (x < a) a = x; if (x > b) b = x; if (y < c) c = y; if (y > d) d = y; }
        const w = (b - a) / k, h = (d - c) / k; if (b < 0 || w < 5 || w > 16 || h < 5 || h > 16 || Math.abs(w - h) > Math.max(w, h) * .3) return;
        if (inkIn(I, a + (b - a) * .3, c + (d - c) * .3, b - (b - a) * .3, d - (d - c) * .3) > .08) return;        // not hollow
        if (inkIn(I, a, c, b, c + 1) < .35 || inkIn(I, a, d - 1, b, d) < .35) return;                                  // no top or bottom edge
        push({ x0: toV(a), x1: toV(b), y0: toV(c), y1: toV(d), kind: 'check', label: '', rtl: pageRtl }); }); }
    // a box of words beside or above an empty cell is that cell's heading ("השם הפרטי" over its cell), not a place.
    // (6.9.8: an empty cell beside it that has a column heading of its own is another detail of the same row, so the
    // box stays; and a box whose bottom rule splits into columns is the heading of the rows under it)
    const dnC = Math.round(I.H * .008), colsUnder = (bx0, bx1, by1) => { const y = Math.round(by1 * k) - 1; for (let x = Math.round((bx0 + 8) * k); x < (bx1 - 8) * k; x++) if (vDown(I, x, y) >= dnC + 5) return true; return false; };
    for (let i = out.length - 1; i >= 0; i--) { const t = out[i]; if (!t.inCell || (t.free >= 45 && t.asks)) continue;
      const [bx0, by0, bx1, by1] = t.box;
      if ((!t.under && colsUnder(bx0, bx1, by1)) || cells.some(o => (Math.abs(o.y0 - by1) < 8 && ovl(o.x0, o.x1, bx0, bx1) > .6) || (!o.head && (Math.abs(o.x1 - bx0) < 8 || Math.abs(o.x0 - bx1) < 8) && ovl(o.y0, o.y1, by0, by1) > .6))) out.splice(i, 1); }
    // drawn check boxes (the detector of send.js, when it is loaded)
    if (window.SIMAN_SEND && SIMAN_SEND.findBoxes) {
      try { const bw = { getImageData: () => { const d = new Uint8ClampedArray(I.W * I.H * 4); for (let i = 0, j = 0; i < I.dark.length; i++, j += 4) { const v = I.dark[i] ? 0 : 255; d[j] = d[j + 1] = d[j + 2] = v; d[j + 3] = 255; } return { data: d }; } };
        for (const b of SIMAN_SEND.findBoxes(bw, I.W, I.H)) if (!wordBox(toV(b.x), toV(b.y), toV(b.x + b.w), toV(b.y + b.h))) push({ x0: toV(b.x), x1: toV(b.x + b.w), y0: toV(b.y), y1: toV(b.y + b.h), kind: 'check', label: '', rtl: pageRtl }); } catch (e) { console.warn('fill: boxes', e); }
    }
    I.dark = null; I.g = null;
  }
  // 3. a label with nothing after it ("חתימה:" at the end of a line): the space beside it
  for (const it0 of items) {
    // 6.9.7: the words may be the end of a longer line ("שם: ____ חתימה: ____ תאריך:"): what comes after its last blank
    let it = it0, s = it0.s.trim();
    { const ms = [...it0.s.matchAll(new RegExp(BLANK.source, 'g'))];
      if (ms.length) { const lm = ms[ms.length - 1], i0 = lm.index + lm[0].length, tail = it0.s.slice(i0); if (tail.trim().length < 2) continue;
        const [a, b] = spanOf(it0, i0 + (tail.length - tail.trimStart().length), it0.s.length); it = { ...it0, x0: a, x1: b, s: tail.trim(), part: true }; s = it.s; } }
    if (s.length > 30 || !/[:：]\s*$/.test(s)) continue;
    const kd = kindOf(s); if (!['sig', 'date', 'name', 'id', 'phone', 'email'].includes(kd)) continue;
    const wd = W1 * (kd === 'sig' ? .24 : .2);
    const x0 = it.rtl ? Math.max(8, it.x0 - 6 - wd) : it.x1 + 6, x1 = it.rtl ? it.x0 - 6 : Math.min(W1 - 8, it.x1 + 6 + wd);
    if (items.some(t => t !== it0 && t.x0 < x1 && t.x1 > x0 && t.y0 < it.y1 && t.y1 > it.y0)) continue;  // something is written there
    // the line went on to the next row: the blank that starts the row under it is this label's ("תאריך:" at the end
    // of a line and "______" at the start of the next), and so is a line just under and beside it
    const lineH = Math.max(16, it.fh * 2.5);
    const nextRow = out.filter(o => o.kind !== 'check' && !o.inCell && !o.empty && o.weak && o.y1 > it.y1 + 3 && o.y0 - it.y1 < lineH)
      .filter(o => (o.x0 < it.x1 + 30 && o.x1 > it.x0 - 30) ||
        (o.lead !== false && !items.some(t => !t.blank && t.y0 < o.y1 - 2 && t.y1 > o.y1 - 12 && (o.rtl ? t.x0 >= o.x1 - 2 : t.x1 <= o.x0 + 2))))
      .sort((a, b) => a.y1 - b.y1)[0];
    if (nextRow) { nextRow.label = s; nextRow.kind = kd; nextRow.fh = it.fh; nextRow.weak = false; continue; }
    // the label of a line under it (label above, line below): that line is the place, not the space beside the label
    if (out.some(o => o.kind !== 'check' && o.y1 > it.y1 && o.y0 - it.y1 < Math.max(16, it.fh * 2.5) && o.x0 < it.x1 + 4 && o.x1 > it.x0 - 4)) continue;
    push({ x0, x1, y0: it.y0 - 2, y1: it.y1 + 2, kind: kd, label: s, rtl: it.rtl, fh: it.fh });
  }
  // 6.9.8: one blank that the file keeps in two touching pieces is one place (the piece with no words of its own
  // joins the one that has them)
  for (let again = true; again;) { again = false;
    scan: for (const b of out) { if (!b.weak || b.kind === 'cell' || b.kind === 'check') continue;
      for (const a of out) { if (a === b || a.kind === 'cell' || a.kind === 'check' || Math.abs(a.y1 - b.y1) > 3 || !(Math.abs(a.x1 - b.x0) < 4 || Math.abs(b.x1 - a.x0) < 4)) continue;
        a.x0 = Math.min(a.x0, b.x0); a.x1 = Math.max(a.x1, b.x1); a.y0 = Math.min(a.y0, b.y0); out.splice(out.indexOf(b), 1); again = true; break scan; } } }
  // 6.9.8: whose details a table asks for, by the title over it ("פרטי התלמיד/ה", "פרטי ההורים"): the nearest one above
  { const secs = items.filter(t => !t.blank && t.s.length < 70 && (SEC_CHILD.test(t.s) || SEC_ADULT.test(t.s)));
    if (secs.length) out.forEach(t => { const s = secs.filter(c => c.y1 <= t.y0 + 2 && t.y0 - c.y1 < 130).sort((a, b) => b.y1 - a.y1)[0]; if (s) t.about = SEC_CHILD.test(s.s) ? 'child' : 'adult'; }); }
  out.forEach(t => { t.page = P.i - 1; });
  // how far a box may grow on its line: up to the next words or the next place on the same line (then it wraps)
  out.forEach(t => {
    const y0 = t.kind === 'cell' ? t.y0 : t.y1 - 16, y1 = t.y1;
    const obst = [...items.filter(it => !it.blank).map(it => [it.x0, it.x1, it.y0, it.y1]), ...out.filter(o => o !== t).map(o => [o.x0, o.x1, o.y0, o.y1])]
      .filter(b => b[2] < y1 - 1 && b[3] > y0 + 1);
    t.limL = obst.filter(b => b[1] <= t.x0 + 2).reduce((m, b) => Math.max(m, b[1] + 4), 14);
    t.limR = obst.filter(b => b[0] >= t.x1 - 2).reduce((m, b) => Math.min(m, b[0] - 4), W1 - 14);
    if (t.kind === 'cell') { t.limL = t.x0; t.limR = t.x1; }   // a table cell grows down, not into the next cell
  });
  // reading order: top to bottom, and on each line from the start of the line
  return out.filter(t => t.x0 >= 0 && t.x1 <= W1 + 2 && t.y0 >= -2 && t.y1 <= H1 + 2)
    .sort((a, b) => Math.abs(a.y1 - b.y1) < 6 ? (pageRtl ? b.x1 - a.x1 : a.x0 - b.x0) : a.y1 - b.y1);
}

/* 6.3: a Word file — its blank lines were found while its pages were drawn (office-edit.js), together with the
   words before each one. They become places to fill exactly like in a PDF, and on saving as Word the value goes
   into the text on that line. */
function fromDocxMap() {
  const map = S.office && S.office.map; if (!map || !map.paras) return [];
  const out = [];
  map.paras.forEach((p, pIdx) => (p.blanks || []).forEach(b => {
    if (!b) return;
    const pi = map.pages.findIndex(pm => pm.sec === p.sec && b.y1 > pm.top - 2 && b.y1 <= pm.top + (pm.h - pm.pad) + 2);
    const P = S.pages[pi]; if (!P) return;
    const pm = map.pages[pi], vp1 = P.page.getViewport({ scale: 1 }), k = vp1.width / pm.w;
    const X = v => v * k, Y = v => (v - pm.top + pm.pad) * k;
    const lineH = (b.y1 - b.y0) * k, fh = lineH * .78, rtl = RTL_CH.test(b.lab || '') || !LTR_CH.test(b.lab || '');
    const t = { x0: X(b.x0), x1: X(b.x1), y0: Y(b.y1) - Math.max(14, fh * 1.5), y1: Y(b.y1) - lineH * .12, kind: kindOf(b.lab) || 'text', label: b.lab || '', fh, rtl, page: pi, docx: true, para: pIdx, lr: b.lr ? [X(b.lr.x0), X(b.lr.x1), Y(b.lr.y0), Y(b.lr.y1)] : null };
    out.push(t);
  }));
  // how far a box may grow on its line: up to the words of the next place on the same line
  out.forEach(t => {
    const W1 = S.pages[t.page].page.getViewport({ scale: 1 }).width, same = out.filter(o => o !== t && o.page === t.page && Math.abs(o.y1 - t.y1) < 6);
    const obst = same.flatMap(o => [[o.x0, o.x1], o.lr ? [o.lr[0], o.lr[1]] : null]).filter(Boolean);
    t.limL = obst.filter(b => b[1] <= t.x0 + 2).reduce((m, b) => Math.max(m, b[1] + 4), 14);
    t.limR = obst.filter(b => b[0] >= t.x1 - 2).reduce((m, b) => Math.min(m, b[0] - 4), W1 - 14);
  });
  return out.sort((a, b) => a.page - b.page || (Math.abs(a.y1 - b.y1) < 6 ? (b.rtl ? b.x1 - a.x1 : a.x0 - b.x0) : a.y1 - b.y1));
}

/* ---------------------------------------------------------------- המצב */
// quiet (5.10.2, brought back in 6.4.1): the places were found but are not offered — the file does not look like a form
const F = { list: [], cur: null, run: 0, busy: false, doc: null, quiet: true, force: false };
// each open file has its own places (switching between files in tabs brings back that file's places and what was filled)
const FOUND = new WeakMap();
let ensureT = 0;
const officeNoFill = () => !!(S.office && !(S.office.kind === 'docx' && S.office.map));
function ensure() {
  if (!S.doc || F.doc === S.doc || officeNoFill()) return true;
  clearTimeout(ensureT);
  ensureT = setTimeout(() => {
    if (!S.doc || F.doc === S.doc) return;
    if (F.cur) { pnl.hidden = true; F.cur = null; document.body.classList.remove('fz-filling'); }
    if (FOUND.has(S.doc)) { F.doc = S.doc; F.list = FOUND.get(S.doc); F.quiet = F.list.quiet !== false; paintAll(); bar(); }
    else run().catch(e => console.warn('fill', e));
  }, 0);
  return false;
}
const annOf = t => t.ann && S.anns.find(a => a.id === t.ann);
const open = () => F.list.filter(t => !annOf(t));

function layerOf(P) {
  if (!P.fzl || !P.fzl.isConnected) { P.fzl = document.createElement('div'); P.fzl.className = 'fzl'; P.ann.append(P.fzl); }
  return P.fzl;
}
function paint(P) {
  if (!P || !P.ann) return;
  if (!ensure()) { if (P.fzl) P.fzl.innerHTML = ''; return; }
  if (F.quiet) { if (P.fzl) P.fzl.innerHTML = ''; return; }   // found, but not offered (5.10.2)
  const ly = layerOf(P); ly.innerHTML = '';
  const vp1 = P.page.getViewport({ scale: 1 });
  for (const t of F.list) { if (t.page !== P.i - 1) continue;
    const d = document.createElement('div'); d.className = 'fz ' + t.kind + (annOf(t) ? ' done' : '') + (F.cur === t ? ' cur' : '');
    d.tabIndex = annOf(t) ? -1 : 0; d.setAttribute('role', 'button');
    const nm = kindName(t);
    d.setAttribute('aria-label', nm + (t.label ? ': ' + t.label : ''));
    Object.assign(d.style, { left: t.x0 / vp1.width * 100 + '%', top: t.y0 / vp1.height * 100 + '%', width: (t.x1 - t.x0) / vp1.width * 100 + '%', height: (t.y1 - t.y0) / vp1.height * 100 + '%' });
    const k = document.createElement('span'); k.className = 'fzk'; k.textContent = nm; d.append(k);
    d.addEventListener('pointerdown', e => e.stopPropagation());
    d.addEventListener('click', e => { e.preventDefault(); e.stopPropagation(); act(t); });
    d.addEventListener('keydown', e => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); act(t); } });
    ly.append(d);
  }
}
const paintAll = () => S.pages.forEach(paint);

/* ---------------------------------------------------------------- מילוי */
// the text box sits on the line: the size of the words beside it, its start at the start of the line
function sizeFor(t) {
  if (t.tight) return Math.round(clamp((t.y1 - t.y0) / 1.45, 6, 8) * 2) / 2;       // one small line under the words of its cell
  if (t.area) return Math.round(clamp(t.fh ? t.fh * .95 : 11, 8, 12) * 2) / 2;   // a box for a few lines: the size of its question
  const room = t.kind === 'cell' ? (t.y1 - t.y0) * .62 : (t.y1 - t.y0) * .75;
  const base = t.fh ? t.fh * .95 : 11;
  return Math.round(clamp(Math.min(base, room), 7, 14) * 2) / 2;
}
const meas = document.createElement('canvas').getContext('2d');
function natural(a) {
  meas.font = `${a.bold ? 700 : 400} ${a.size}px ${typeof cssFont === 'function' ? cssFont(a.font) : 'Arial'}`;
  return String(a.text || '').split('\n').reduce((m, l) => Math.max(m, meas.measureText(l).width), 0) + a.size * .4 + 2;
}
// grow: wider as you type (up to the page margin), then more lines
function fit(a) {
  const f = a.fz; if (!f) return; const P = S.pages[a.page]; if (!P) return;
  if (f.cell) return fitCell(a, f, P);
  const vp1 = P.page.getViewport({ scale: 1 });
  const fs = [...String(a.text || '')].find(c => RTL_CH.test(c) || LTR_CH.test(c));
  const rtl = fs ? RTL_CH.test(fs) : f.rtl;
  const max = rtl ? f.r - (f.limL != null ? f.limL : 14) : (f.limR != null ? f.limR : vp1.width - 14) - f.l;
  const w = clamp(natural(a), Math.max(24, f.r - f.l), Math.max(40, max));
  const left = rtl ? f.r - w : f.l;
  const pt = vp1.convertToPdfPoint(left, f.top);
  a.w = w; a.x = pt[0]; a.y = pt[1];
  const el = P.tl.querySelector(`.tw[data-id="${a.id}"]`);
  if (el) { const [l, tp] = toCss(P, a.x, a.y); el.style.left = l + 'px'; el.style.top = tp + 'px'; const tx = el.querySelector('.tx'); if (tx) { tx.style.width = a.w * S.zoom + 'px'; tx.style.resize = 'none'; tx.dir = rtl ? 'rtl' : 'ltr'; tx.style.textAlign = rtl ? 'right' : 'left'; } }
}
/* 6.9.7: a table cell or a box keeps its text inside it: the width is the box's, the words break into lines, and
   when the lines no longer fit the letters get a little smaller (down to 7). One short line stands in the middle
   of a cell; a box for a few lines is written from its top. */
function wrapA(a, w) {
  meas.font = `${a.bold ? 700 : 400} ${a.size}px ${typeof cssFont === 'function' ? cssFont(a.font) : 'Arial'}`;
  const out = [];
  for (const para of String(a.text || '').split('\n')) { let line = '';
    for (const wd of para.split(/(\s+)/)) { const test = line + wd; if (line && meas.measureText(test.trimEnd()).width > w + .5) { out.push(line.trimEnd()); line = wd.trimStart(); } else line = test; }
    out.push(line.trimEnd()); }
  return out;
}
function fitCell(a, f, P) {
  const vp1 = P.page.getViewport({ scale: 1 }), w = Math.max(20, f.r - f.l);
  const need = sz => { a.size = sz; return wrapA(a, (w - sz * .25) * .97).length * sz * 1.35 + 2; };   // a little spare: the saved file measures its own letters
  // (a word longer than the cell, like an e-mail address in a narrow column, gets smaller too, down to 6)
  const wide = sz => { a.size = sz; meas.font = `${a.bold ? 700 : 400} ${sz}px ${typeof cssFont === 'function' ? cssFont(a.font) : 'Arial'}`; return String(a.text || '').split(/\s+/).some(wd => meas.measureText(wd).width > w - 1); };
  let size = f.size0 || a.size; while (need(size) > f.h && size > 7) size -= .5;
  while (wide(size) && size > 6) size -= .5;
  let hh = need(size); f.over = hh > f.h + 1;
  if (f.tight) { size = f.size0; hh = Math.min(f.h, size * 1.2); a.size = size; f.over = wrapA(a, w).length > 1; }
  f.top = f.tight ? f.y0 + (f.h - size * 1.35) / 2 : f.area || hh >= f.h - 2 ? f.y0 + 1 : f.y0 + (f.h - hh) / 2;
  const fs = [...String(a.text || '')].find(c => RTL_CH.test(c) || LTR_CH.test(c)), rtl = fs ? RTL_CH.test(fs) : f.rtl;
  const pt = vp1.convertToPdfPoint(f.l, f.top); a.w = w; a.x = pt[0]; a.y = pt[1];
  const el = P.tl.querySelector(`.tw[data-id="${a.id}"]`); if (!el) return;
  const [l, tp] = toCss(P, a.x, a.y); el.style.left = l + 'px'; el.style.top = tp + 'px';
  const tx = el.querySelector('.tx'); if (tx) { tx.style.width = a.w * S.zoom + 'px'; tx.style.fontSize = a.size * S.zoom + 'px'; tx.style.resize = 'none'; tx.dir = rtl ? 'rtl' : 'ltr'; tx.style.textAlign = rtl ? 'right' : 'left'; }
}
/* 6.10.22: a row of boxes: one text item per character, in the middle of its box. Hebrew letters start at the
   right box; digits and Latin letters keep their order and stand at the start of the row (right on a Hebrew form).
   What does not fit the boxes is left out. Every character is an ordinary text item, so saving, printing and
   moving work as for any text. */
function combWrite(t, v) {
  const P = S.pages[t.page], vp1 = P.page.getViewport({ scale: 1 });
  if (!(t.combIds || []).length) { t.hist = S.hist.length; snapshot(); }
  const old = new Set(t.combIds || []); S.anns = S.anns.filter(a => !old.has(a.id));
  t.combText = String(v || ''); t.combIds = [];
  const ch = [...t.combText.replace(/\s+/g, '')], n = t.comb.length, m = Math.min(ch.length, n);
  const heb = ch.some(c => RTL_CH.test(c));
  const size = Math.round(clamp(Math.min(t.y1 - t.y0, (t.comb[0][1] - t.comb[0][0]) * 1.25) * .7, 6, 14) * 2) / 2;
  const font = S.textFont, color = (S.color && S.color.text) || '#1C2333';
  meas.font = `400 ${size}px ${typeof cssFont === 'function' ? cssFont(font) : 'Arial'}`;
  for (let i = 0; i < m; i++) {
    const [b0, b1] = t.comb[heb ? n - 1 - i : t.rtl ? n - m + i : i], w = Math.max(2, meas.measureText(ch[i]).width);
    const pt = vp1.convertToPdfPoint((b0 + b1) / 2 - w / 2, (t.y0 + t.y1) / 2 - size * 1.35 / 2);
    const a = { id: S.nextId++, type: 'text', page: t.page, x: pt[0], y: pt[1], w, size, color, text: ch[i], font, bold: false, comb: true };
    S.anns.push(a); t.combIds.push(a.id);
  }
  t.ann = t.combIds[0] || null; t.over = ch.length > n;
  setDirty(true); drawAnns(P);
}
function textAt(t, text) {
  if (t.comb) { combWrite(t, text); return annOf(t) || { id: null }; }
  const P = S.pages[t.page], vp1 = P.page.getViewport({ scale: 1 }), size = sizeFor(t);
  // the first line's letters stand on the line (or in the middle of a table cell)
  const top = t.kind === 'cell' ? t.y0 + Math.max(1, ((t.y1 - t.y0) - size * 1.35) / 2) : t.y1 - 1.5 - size * 1.08;
  const pt = vp1.convertToPdfPoint(t.rtl ? t.x1 - 30 : t.x0, top);
  t.hist = S.hist.length; snapshot();
  const a = { id: S.nextId++, type: 'text', page: t.page, x: pt[0], y: pt[1], w: Math.max(24, t.x1 - t.x0), size, color: (S.color && S.color.text) || '#1C2333', text: text || '', font: S.textFont, bold: false,
    fz: t.kind === 'cell' ? { l: t.x0 + 3, r: t.x1 - 3, top, rtl: t.rtl, cell: true, area: !!t.area, tight: !!t.tight, y0: t.y0, h: t.y1 - t.y0, size0: size } : { l: t.x0, r: t.x1, top, rtl: t.rtl, limL: t.limL, limR: t.limR } };
  S.anns.push(a); t.ann = a.id; fit(a); drawAnns(P);
  return a;
}
function checkSrc() {
  const c = document.createElement('canvas'), n = c.width = c.height = 96, g = c.getContext('2d');
  g.strokeStyle = '#14213D'; g.lineWidth = n * .12; g.lineCap = 'round'; g.lineJoin = 'round';
  g.beginPath(); g.moveTo(n * .18, n * .54); g.lineTo(n * .42, n * .78); g.lineTo(n * .84, n * .22); g.stroke();
  return c.toDataURL('image/png');
}
let CHECK = null;
function imgAt(t, src, ratio, sig) {
  const P = S.pages[t.page]; let w, cx, cy;
  if (t.kind === 'check') { w = Math.max(8, Math.min(t.x1 - t.x0, t.y1 - t.y0) * 1.15); cx = (t.x0 + t.x1) / 2; cy = (t.y0 + t.y1) / 2; }
  else { // a signature stands on its line, a little over it, like a pen would
    const hMax = Math.max(26, (t.y1 - t.y0) * 2.2); w = Math.min(t.x1 - t.x0, 170); if (w * ratio > hMax) w = hMax / ratio;
    const h = w * ratio; cx = t.rtl ? t.x1 - w / 2 - 2 : t.x0 + w / 2 + 2; cy = t.y1 - h / 2 + h * .12;
    if (t.kind === 'cell') cy = (t.y0 + t.y1) / 2;
  }
  // addImage works in screen pixels at the current zoom
  const sc = S.zoom; addImage(P, src, ratio, w, cx * sc, cy * sc, sig);
  t.ann = S.nextId - 1; if (typeof pickAnn === 'function') pickAnn(null);
}
function sigInto(t) {
  const sigs = typeof loadSigs === 'function' ? loadSigs() : [];
  if (sigs.length) { if (t.ann) dropAnn(t); imgAt(t, sigs[0].src, sigs[0].ratio, true); return true; }
  F.sigFor = t; openSig(); return false;
}
function dropAnn(t) { if (t.comb) { if ((t.combIds || []).length) combWrite(t, ''); t.ann = null; return; } const a = annOf(t); if (a) t.was = a.id; t.ann = null; /* 6.10.14: ל-Ctrl+Z */ if (a && typeof removeAnn === 'function') removeAnn(a.id); }

function act(t) {
  if (F.doc !== S.doc || !F.list.includes(t)) return;   // a place of a file that is no longer the one on screen
  if (F.cur && F.cur !== t) closePanel(true);
  if (t.kind === 'check') {
    if (annOf(t)) dropAnn(t); else imgAt(t, CHECK || (CHECK = checkSrc()), 1, false);
    paint(S.pages[t.page]); bar(); return;
  }
  if (t.kind === 'sig' && !annOf(t)) { if (sigInto(t)) { paint(S.pages[t.page]); bar(); openPanel(t); } return; }
  openPanel(t);
}

/* ---------------------------------------------------------------- חלונית המילוי */
const pnl = document.createElement('div'); pnl.className = 'fzp'; pnl.hidden = true; pnl.setAttribute('role', 'dialog');
pnl.innerHTML = `<div class="pbar" aria-hidden="true"><i></i></div><div class="hd"><b class="ttl"></b><span class="lab"></span><span class="cnt"></span><button type="button" class="where" data-a="list"><span class="pg" aria-hidden="true"><i></i></span><span class="pn"></span></button></div>
<div class="q" hidden></div>
<div class="lens" aria-hidden="true"><canvas></canvas></div>
<textarea rows="1" dir="auto" enterkeyhint="next" autocomplete="on"></textarea>
<div class="warn" role="status" hidden></div>
<div class="mem" hidden></div>
<div class="row"><span class="chips"></span><span class="sp"></span><button type="button" data-a="del"></button><button type="button" data-a="prev"></button><button type="button" class="main" data-a="next"></button><button type="button" data-a="done"></button></div>
<div class="tip"></div>`;
document.body.append(pnl);
const ta = pnl.querySelector('textarea');
const grow = () => { ta.style.height = 'auto'; ta.style.height = Math.min(ta.scrollHeight + 4, innerHeight * .4) + 'px'; };

/* 5.9.6: the magnifier — on a phone the keyboard and this window cover the page, so the window itself shows
   the piece of the form being filled (the line and the words beside it), enlarged, with the text written into it live */
const lensBox = pnl.querySelector('.lens'), lensC = lensBox.querySelector('canvas');
const LZ = { t: null, img: null, crop: null, s: 1, job: 0 };
async function lensOpen(t) {
  const my = ++LZ.job; LZ.t = t; LZ.img = null;
  const P = S.pages[t.page]; if (!P || matchMedia(DESK_MQ).matches) { lensBox.hidden = true; return; }   // (on a computer the page itself is in view)
  const vp1 = P.page.getViewport({ scale: 1 }), W = vp1.width;
  // the field and the words beside it (Hebrew: on its right), at most ~300pt wide
  const side = 210, maxW = 380;
  let x0 = t.rtl ? t.x0 - 8 : t.x0 - side, x1 = t.rtl ? t.x1 + side : t.x1 + 8;
  x0 = Math.max(0, x0); x1 = Math.min(W, x1);
  if (x1 - x0 > maxW) { if (t.rtl) x0 = x1 - maxW; else x1 = x0 + maxW; }
  let y0 = Math.max(0, t.y0 - (t.kind === 'cell' ? 4 : 10)), y1 = Math.min(vp1.height, t.y1 + 8);
  // a box with its question: the whole box (the question at its top, the writing under it)
  if (t.box) { x0 = Math.max(0, t.box[0] - 3); x1 = Math.min(W, t.box[2] + 3); y0 = Math.max(0, (cleanLabel(t.label).length >= 40 ? t.y0 : t.box[1]) - 3); y1 = Math.min(vp1.height, t.box[3] + 3); }   // (a long question is written in full above the magnifier)
  else if (t.kind === 'cell' && t.x1 - t.x0 > maxW - 20) { x0 = Math.max(0, t.x0 - 4); x1 = Math.min(W, t.x1 + 4); }
  const cssW = Math.max(200, Math.min(620, innerWidth) - 28);
  const s = Math.min(3.2, cssW / (x1 - x0)), dpr = Math.min(2, window.devicePixelRatio || 1), k = s * dpr;
  const c = document.createElement('canvas'); c.width = Math.round((x1 - x0) * k); c.height = Math.round((y1 - y0) * k);
  const g = c.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, c.width, c.height);
  lensBox.hidden = false;
  lensC.width = c.width; lensC.height = c.height; lensC.style.width = (x1 - x0) * s + 'px'; lensC.style.height = (y1 - y0) * s + 'px';
  try { await P.page.render({ canvasContext: g, viewport: P.page.getViewport({ scale: k }), transform: [1, 0, 0, 1, -x0 * k, -y0 * k], annotationMode: 0 }).promise; }
  catch (e) { if (my === LZ.job) lensBox.hidden = true; return; }
  if (my !== LZ.job) return;
  LZ.img = c; LZ.crop = { x0, y0, x1, y1 }; LZ.s = k;
  lensDraw();
}
function lensDraw() {
  const t = LZ.t, c = LZ.img; if (!t || !c || lensBox.hidden) return;
  const g = lensC.getContext('2d'), k = LZ.s, { x0, y0 } = LZ.crop, X = v => (v - x0) * k, Y = v => (v - y0) * k;
  g.clearRect(0, 0, lensC.width, lensC.height); g.drawImage(c, 0, 0);
  const a = annOf(t);
  // the field itself, lightly marked
  g.fillStyle = 'rgba(255,216,77,.28)'; g.fillRect(X(t.x0), Y(t.y0), (t.x1 - t.x0) * k, (t.y1 - t.y0) * k);
  if (t.comb) { // every character in its own box
    const vp1 = S.pages[t.page].page.getViewport({ scale: 1 });
    for (const id of t.combIds || []) { const b = S.anns.find(x => x.id === id); if (!b) continue; const [bx, by] = vp1.convertToViewportPoint(b.x, b.y);
      g.font = `400 ${b.size * k}px ${typeof cssFont === 'function' ? cssFont(b.font) : 'Arial'}`; g.fillStyle = b.color; g.textAlign = 'left'; g.direction = 'ltr'; g.textBaseline = 'alphabetic';
      g.fillText(b.text, X(bx), Y(by + b.size * 1.08)); }
    return;
  }
  if (!a || a.type !== 'text' || !String(a.text || '').trim()) return;
  const size = a.size, f = a.fz || {};
  const fs = [...a.text].find(ch => RTL_CH.test(ch) || LTR_CH.test(ch)), rtl = fs ? RTL_CH.test(fs) : f.rtl;
  g.font = `${a.bold ? 700 : 400} ${size * k}px ${typeof cssFont === 'function' ? cssFont(a.font) : 'Arial'}`;
  g.fillStyle = a.color || '#1C2333'; g.textBaseline = 'alphabetic'; g.direction = rtl ? 'rtl' : 'ltr'; g.textAlign = rtl ? 'right' : 'left';
  const base = (f.top != null ? f.top : t.y1 - size * 1.08) + size * 1.08 - .5;
  (f.cell ? wrapA(a, a.w - size * .25) : String(a.text).split('\n')).forEach((ln, i) => g.fillText(ln, rtl ? X(f.r != null ? f.r : t.x1) : X(f.l != null ? f.l : t.x0), Y(base + i * size * 1.35)));
}
function openPanel(t) {
  F.cur = t; const l = L(), P = S.pages[t.page];
  let a = annOf(t);
  const isText = !(a && a.type === 'img');
  if (isText && !a && !t.comb) a = textAt(t, '');
  const nm = kindName(t);
  pnl.querySelector('.ttl').textContent = nm;
  // 6.9.7: the words of the place are always shown: a short label beside the title, a long question in full under it
  { const lb = cleanLabel(t.label), q = pnl.querySelector('.q');
    pnl.querySelector('.lab').textContent = lb && lb.length < 40 ? '· ' + lb : '';
    q.textContent = lb.length >= 40 ? lb : ''; q.hidden = lb.length < 40; q.scrollTop = 0; }
  // where this place is: the page number, and a small page with a mark at the place (a tap opens the list of all places)
  { const vp = P.page.getViewport({ scale: 1 }), w = pnl.querySelector('.where'), m = w.querySelector('i');
    w.querySelector('.pn').textContent = `${LZ2().pg} ${t.page + 1}/${S.pages.length}`; w.title = LZ2().all; w.setAttribute('aria-label', `${LZ2().pg} ${t.page + 1}/${S.pages.length}. ${LZ2().all}`);
    Object.assign(m.style, { left: t.x0 / vp.width * 100 + '%', top: clamp((t.y0 + t.y1) / 2 / vp.height * 100 - 6, 0, 88) + '%', width: Math.max(18, (t.x1 - t.x0) / vp.width * 100) + '%' }); }
  ta.rows = t.area ? 3 : 1; ta.enterKeyHint = t.area ? 'enter' : 'next';
  pnl.querySelector('[data-a=next]').textContent = l.next + ' ›';
  pnl.querySelector('[data-a=done]').textContent = l.done;
  pnl.querySelector('[data-a=del]').textContent = l.del;
  { const an = annOf(t); pnl.querySelector('[data-a=del]').hidden = !an || (an.type === 'text' && !String(an.text || '').trim()); }
  pnl.querySelector('.tip').textContent = t.area ? LZ2().tipA : LX().tipK;
  { const pv = pnl.querySelector('[data-a=prev]'); pv.textContent = '‹ ' + LX().prev; pv.hidden = F.list.indexOf(t) <= 0; }
  const chips = pnl.querySelector('.chips'); chips.innerHTML = '';
  const chip = (txt, fn, cls) => { const b = document.createElement('button'); b.type = 'button'; b.textContent = txt; if (cls) b.className = cls; b.onclick = fn; chips.append(b); };
  const kd = t.kind === 'cell' ? t.sub : t.kind;
  if (kd === 'date') chip(l.today + ': ' + new Date().toLocaleDateString('he-IL'), () => { ta.value = new Date().toLocaleDateString('he-IL'); sync(); ta.focus(); }, 'sun');
  // 6.2: the Hebrew date too (school and community forms often ask for it)
  { const hd = kd === 'date' && window.SIMAN_HEBDATE ? SIMAN_HEBDATE() : ''; if (hd) chip('תאריך עברי: ' + hd, () => { ta.value = hd; sync(); ta.focus(); }); }
  if (isText && !t.comb && (t.kind === 'sig' || (t.kind === 'cell' && !t.area) || kd === 'sig')) chip('✍ ' + l.asSig, () => { dropAnn(t); if (sigInto(t)) openPanel(t); paint(P); bar(); });
  if (!isText) chip('✍ ' + l.otherSig, () => { dropAnn(t); F.sigFor = t; closePanel(true); openSig(); });
  if (isText && !t.comb && ((t.kind === 'cell' && !t.area) || (t.x1 - t.x0) < 60)) chip(l.asV, () => { dropAnn(t); imgAt(t, CHECK || (CHECK = checkSrc()), 1, false); paint(P); bar(); closePanel(true); next(); });
  if (!isText) chip(l.asText, () => { dropAnn(t); openPanel(t); paint(P); });
  ta.hidden = !isText;
  if (isText) { ta.value = t.comb ? t.combText || '' : a.text || ''; ta.placeholder = l.ph; ta.dir = 'auto'; ta.inputMode = kd === 'id' ? 'numeric' : kd === 'phone' ? 'tel' : kd === 'email' ? 'email' : 'text'; }
  memShow(isText ? kd : null);
  checkNow();
  // (6.9.9, on a computer: the card goes to the corner away from the place)
  { const vpw = P.page.getViewport({ scale: 1 }).width; pnl.classList.toggle('flip', (t.x0 + t.x1) / 2 < vpw * .42); }
  count(); pnl.hidden = false; document.body.classList.add('fz-filling'); paint(P); place(); bar();
  if (isText) { ta.focus({ preventScroll: true }); grow(); try { ta.setSelectionRange(ta.value.length, ta.value.length); } catch (_) {} }
  lensOpen(t);
  setTimeout(() => show(t), 30);
}
function sync() {
  /* 6.10.14: בחלון שבין מעבר לשונית ל-ensure, F.cur שייך לקובץ הקודם: לא מחפשים את המזהה שלו בהערות של הקובץ החדש */
  if (F.doc !== S.doc) return;
  const t = F.cur; if (t && t.comb) { combWrite(t, ta.value); grow(); pnl.querySelector('[data-a=del]').hidden = !ta.value; checkNow(); memShow(kindOfCur()); paint(S.pages[t.page]); bar(); return; }
  const a = t && annOf(t); if (!a || a.type !== 'text') return;
  a.text = ta.value; setDirty(true); fit(a);
  const tx = (S.pages[a.page] ? S.pages[a.page].tl : document).querySelector(`.tw[data-id="${a.id}"] .tx`); if (tx && tx.textContent !== a.text) tx.textContent = a.text;
  grow(); pnl.querySelector('[data-a=del]').hidden = !a.text; lensDraw(); checkNow(); memShow(kindOfCur());
}
const kindOfCur = () => { const t = F.cur; return t ? (t.kind === 'cell' ? t.sub : t.kind) : null; };
// a gentle note under the box (an ID whose check digit is wrong, a short phone number); it never blocks
function checkNow() { const an = F.cur && annOf(F.cur), w = pnl.querySelector('.warn'), m = (an && an.fz && an.fz.over) || (F.cur && F.cur.comb && F.cur.over) ? LZ2().over : warnFor(kindOfCur(), ta.value); w.textContent = m; w.hidden = !m || ta.hidden; }
// what was typed in this kind of place before (only on this device): one tap fills it
function memShow(kd) {
  const box = pnl.querySelector('.mem'); box.innerHTML = '';
  // 6.3: the details of the people in "הפרטים שלי" first (the child first on a "שם התלמיד" line), then earlier forms
  const t = F.cur, ppl = peopleGet(), lb = t ? t.label || '' : '';
  const order = CHILD_RE.test(lb) ? [...ppl.filter(p => p.role === 'child'), ...ppl.filter(p => p.role !== 'child')] : [...ppl.filter(p => p.role === 'me'), ...ppl.filter(p => p.role !== 'me')];
  const fromPeople = t && kd ? order.map(p => valueFor(p, { ...t, kind: kd })).filter(Boolean) : [];
  const list = kd ? [...new Set([...fromPeople, ...(MEM_KINDS.includes(kd) ? memGet()[kd] || [] : [])])].filter(v => v !== ta.value.trim()).slice(0, 4) : [];
  box.hidden = !list.length;
  for (const v of list) { const b = document.createElement('button'); b.type = 'button'; b.textContent = v; b.title = v;
    b.onclick = () => { ta.value = v; sync(); ta.focus(); }; box.append(b); }
}
// the value is remembered when the place is left
function remember(t) { const a = t && annOf(t); if (!a || a.type !== 'text') return; const kd = t.kind === 'cell' ? t.sub : t.kind; memPut(kd, t.comb ? t.combText : a.text); }
ta.addEventListener('input', sync);
ta.addEventListener('keydown', e => {
  if (e.key === 'Enter' && !e.shiftKey && !e.isComposing) { if (F.cur && F.cur.area) return; e.preventDefault(); next(); }   // in a box for a few lines Enter is a new line
  else if (e.key === 'Tab' && !e.isComposing) { e.preventDefault(); if (e.shiftKey) prev(); else next(); }
  else if (e.key === 'Escape') { e.preventDefault(); closePanel(); }
});
function prev() {
  const cur = F.cur, i = cur ? F.list.indexOf(cur) : -1; if (i <= 0) return;
  closePanel(true); act(F.list[i - 1]);
}
function closePanel(keepCur) {
  /* 6.10.14: אותו חלון: סוגרים בלי לגעת בהערות של הקובץ החדש */
  if (F.doc !== S.doc) { pnl.hidden = true; F.cur = null; document.body.classList.remove('fz-filling'); if (!keepCur && document.activeElement === ta) ta.blur(); bar(); return; }
  const t = F.cur; remember(t); pnl.hidden = true; F.cur = null; document.body.classList.remove('fz-filling');
  if (t) { const a = annOf(t); if (a && a.type === 'text' && !String(a.text || '').trim()) { const k = S.anns.indexOf(a); if (k >= 0) { S.anns.splice(k, 1); if (S.hist.length === t.hist + 1) S.hist.pop(); } t.ann = null; drawAnns(S.pages[t.page]); } paint(S.pages[t.page]); }
  if (!keepCur && document.activeElement === ta) ta.blur();
  bar();
}
function next() {
  const cur = F.cur, list = F.list, i = cur ? list.indexOf(cur) : -1;
  closePanel(true);
  const rest = [...list.slice(i + 1), ...list.slice(0, Math.max(0, i))].filter(t => !annOf(t));
  if (!rest.length) { pnl.hidden = true; toast(L().all); ta.blur(); bar(); const g = bar.el.querySelector('.go'); if (g && !bar.el.hidden) g.focus({ preventScroll: true }); return; }
  act(rest[0]);
}
pnl.querySelector('[data-a=next]').onclick = () => next();
pnl.querySelector('[data-a=prev]').onclick = () => prev();
pnl.querySelector('[data-a=done]').onclick = () => closePanel();
pnl.querySelector('[data-a=list]').onclick = () => listDialog();
pnl.querySelector('[data-a=del]').onclick = () => { const t = F.cur; if (!t) return; ta.value = ''; dropAnn(t); closePanel(); };
function count() {
  const n = open().length, all = F.list.length, i = F.cur ? F.list.indexOf(F.cur) + 1 : 0;
  pnl.querySelector('.cnt').textContent = (i ? `${i} מתוך ${all}` : '') + (n ? ' · ' + L().left(n) : ' · ' + L().all);
  const pr = pnl.querySelector('.pbar i'); if (pr) pr.style.width = (all ? (all - n) / all * 100 : 0) + '%';
}
/* 6.9.9: the place being filled is always in view, never under the fill window. On a computer the window is a
   card in a bottom corner (the corner away from the place); the page is scrolled so the place stands in the part
   of the screen that the card leaves free: beside the card when the place is narrow enough, above it when it is
   as wide as the page. */
const DESK_MQ = '(min-width:820px) and (pointer:fine)';
function show(t, above) {
  const P = S.pages[t.page]; if (!P) return; const d = $('desk'); if (!d) return;
  const k = S.zoom, pr = P.el.getBoundingClientRect(), dr = d.getBoundingClientRect();
  const fx0 = pr.left + t.x0 * k, fx1 = pr.left + t.x1 * k, fy0 = pr.top + t.y0 * k, fy1 = pr.top + t.y1 * k;
  let L = dr.left, R = dr.right, B = dr.bottom;
  // the card stands in the corner that does not cover the place (when only one of the two corners is free of it)
  if (!pnl.hidden && matchMedia(DESK_MQ).matches) { const w = pnl.getBoundingClientRect().width, vw = document.documentElement.clientWidth;
    const hitL = fx0 < 14 + w + 10, hitR = fx1 > vw - 14 - w - 10; if (hitL !== hitR) pnl.classList.toggle('flip', hitL); }
  if (!pnl.hidden) { const q = pnl.getBoundingClientRect();
    if (q.width < dr.width * .7) { // a card in a corner
      const l2 = q.left - dr.left < dr.right - q.right ? q.right + 10 : L, r2 = l2 === L ? q.left - 10 : R;
      if (!above && fx1 - fx0 <= r2 - l2 - 24) { L = l2; R = r2; } else B = Math.min(B, q.top - 10);
    } else B = Math.min(B, q.top); }
  let dy = 0, dx = 0;
  if (fy0 < dr.top + 34 || fy1 > B - 14) dy = fy1 - fy0 > B - dr.top - 60 ? fy0 - (dr.top + 26) : (fy0 + fy1) / 2 - (dr.top + (B - dr.top) * .45);
  if (fx0 < L + 8 || fx1 > R - 8) dx = fx1 - fx0 <= R - L - 24 ? (fx0 + fx1) / 2 - (L + R) / 2 : t.rtl ? fx1 - (R - 16) : fx0 - (L + 16);
  // (at once, not a smooth scroll: a smooth one that is cut short leaves the place out of view)
  if (dy || dx) d.scrollBy({ top: dy, left: dx, behavior: 'auto' });
  // the page could not move aside (it is narrower than the screen) and the card still covers the place: the place
  // goes above the card instead
  if (!above && !pnl.hidden) { const q = pnl.getBoundingClientRect(), p2 = P.el.getBoundingClientRect();
    const ax0 = p2.left + t.x0 * k, ax1 = p2.left + t.x1 * k, ay0 = p2.top + t.y0 * k, ay1 = p2.top + t.y1 * k;
    if (q.width < dr.width * .7 && ax0 < q.right + 4 && ax1 > q.left - 4 && ay0 < q.bottom && ay1 > q.top - 4) show(t, true); }
}
// above the phone's keyboard
function place() {
  const vv = window.visualViewport; if (!vv) return;
  const off = Math.max(0, innerHeight - vv.height - vv.offsetTop);
  pnl.style.bottom = off + 'px'; bar.el.style.bottom = '';
}
if (window.visualViewport) { visualViewport.addEventListener('resize', place); visualViewport.addEventListener('scroll', place); }

/* ---------------------------------------------------------------- 6.3: הפרטים שלי ומילוי אוטומטי
   "הפרטים שלי": אני, ובני משפחה (ילד, בן/בת זוג) — שם, ת"ז, תאריך לידה, טלפון, מייל וכתובת. נשמר רק במכשיר.
   "מילוי אוטומטי": בלחיצה אחת כל מקום שמזוהה מתמלא. לפי הכיתוב ליד הקו נבחר של מי הפרט: "שם התלמיד/ה"
   מקבל את הילד, "שם ההורה" אותי (וההורה השני את בן/בת הזוג). תאריך: היום. חתימה וסימון לא מתמלאים לבד.
   הכול מסומן לבדיקה, ואפשר לבטל את כל המילוי בלחיצה. */
const PEOPLE_KEY = 'siman.fill.people';
const ROLES = { me: 'אני', partner: 'בן/בת זוג', child: 'ילד/ה', other: 'אחר' };
const PF = [['first', 'שם פרטי'], ['last', 'שם משפחה'], ['idn', 'מספר זהות', 'numeric'], ['birth', 'תאריך לידה'], ['phone', 'טלפון', 'tel'], ['email', 'מייל', 'email'], ['addr', 'כתובת (רחוב ומספר)'], ['city', 'יישוב']];
const peopleGet = () => { try { const p = JSON.parse(localStorage.getItem(PEOPLE_KEY) || '[]'); return Array.isArray(p) ? p : []; } catch (_) { return []; } };
const peoplePut = p => { try { localStorage.setItem(PEOPLE_KEY, JSON.stringify(p)); } catch (_) {} };
const fullName = p => [p.first, p.last].filter(Boolean).join(' ').trim();
// the details of "me" when nothing was saved yet: what was typed in earlier forms
function meOrMemory() {
  const ppl = peopleGet(), me = ppl.find(p => p.role === 'me');
  if (me) return me;
  const m = memGet(), nm = (m.name || [])[0] || '';
  if (!nm && !(m.id || []).length && !(m.phone || []).length) return null;
  const [first, ...rest] = nm.split(' ');
  return { role: 'me', first: first || '', last: rest.join(' '), idn: (m.id || [])[0] || '', phone: (m.phone || [])[0] || '', email: (m.email || [])[0] || '', addr: (m.addr || [])[0] || '', memory: true };
}
// whose detail a place asks for, by the words beside it
const CHILD_RE = /תלמיד|תלמידה|ילד|הילד|הילדה|בנ?\/?בת|בנך|בתך|קטין|חניך|נער|student|pupil|child|minor|ученик|ребен|طالب|الطفل/i;
const OTHER_RE = /מנהל|מפקח|מחנ[ךכ]|מורה|רופא|יוע[ץצ]|פקיד|מאשר|ממליץ|מעסיק|נציג|גננת|מטפל|(^|\s)עד(\s|$)|עו"ד|עורך|מוסד|principal|teacher|doctor|witness|employer/i, SELF_RE = /ממלא|מגיש|מבקש|החתום|הח"מ|applicant|undersigned/i;
const TODAY_RE = /(^|\s)ה?תאריך$|תאריך\s+ה?(מילוי|יום|חתימה|הפניה|בקשה|הגשה)|^date$|date of sign|today/i;
const SEC_CHILD = /פרטי\s+ה?(תלמיד|ילד|קטין|חניך|מועמד|נער)|(student|child|pupil)('s)? details/i, SEC_ADULT = /פרטי\s+ה?(הורים|הורה|אפוטרופוס|מבקש|מגיש|עובד)|parents?('s)? details/i;
const ADULT_RE = /הורה|אב|אם|האב|האם|מבקש|החתום|המבקש|העובד|parent|father|mother|applicant|родител|ولي/i;
function valueFor(p, t) {
  const lb = String(t.label || ''), kd = t.kind === 'cell' ? t.sub : t.kind;
  if (!p) return '';
  if (kd === 'name') return /פרטי|first/i.test(lb) ? p.first || '' : /משפחה|last|surname/i.test(lb) ? p.last || '' : fullName(p);
  if (kd === 'id') return p.idn || '';
  if (kd === 'phone') return p.phone || '';
  if (kd === 'email') return p.email || '';
  if (kd === 'addr') return /יישוב|עיר|city/i.test(lb) ? p.city || '' : [p.addr, p.city].filter(Boolean).join(', ');
  if (kd === 'date' && /לידה|birth/i.test(lb)) return p.birth || '';
  return '';
}
let AUTO = null; // what the last autofill wrote, so it can be taken back as one
async function autoFill() {
  if (!F.list.length) return;
  const ppl = peopleGet(), me = meOrMemory();
  const kids = ppl.filter(p => p.role === 'child'), partner = ppl.find(p => p.role === 'partner');
  const empty = F.list.filter(t => !annOf(t) && ['name', 'id', 'phone', 'email', 'addr', 'date'].includes(t.kind === 'cell' ? t.sub : t.kind));
  if (!me && !kids.length) { profileDialog(() => autoFill(), 'כדי למלא אוטומטית, ממלאים פעם אחת את הפרטים. הם נשמרים רק במכשיר הזה.'); return; }
  // a form about a child: whose? (asked only when there is more than one child)
  let kid = kids[0] || null;
  if (kids.length > 1 && empty.some(t => CHILD_RE.test(t.label || ''))) { kid = await pickKid(kids); if (kid === undefined) return; }
  if (F.cur) closePanel(true);
  const ids = [], adultSeen = {}; let n = 0, noKid = 0;
  // a place whose words do not say whose it is ("מספר ת"ז:") belongs to the person its line is about
  // ("שם התלמיד/ה: ____ מספר ת"ז: ____" — both the child's)
  const lineAbout = t => { const same = F.list.filter(o => t.para != null ? o.para === t.para : o.page === t.page && Math.abs(o.y1 - t.y1) < 6);
    return same.some(o => CHILD_RE.test(o.label || '')) && !same.some(o => ADULT_RE.test(o.label || '')) ? 'child' : null; };
  for (const t of empty) {
    const kd = t.kind === 'cell' ? t.sub : t.kind, lb = t.label || '';
    // 6.9.8: a detail of somebody else (the principal, the doctor, a witness) is never filled from "הפרטים שלי"
    if (OTHER_RE.test(lb) && !SELF_RE.test(lb)) continue;
    // (6.9.8: a table under "פרטי התלמיד/ה" is about the child even when its cells say only "השם הפרטי")
    let p = CHILD_RE.test(lb) || (!ADULT_RE.test(lb) && (lineAbout(t) === 'child' || t.about === 'child')) ? kid : me;
    if (p === kid && !kid) noKid++;
    // the second "שם ההורה" line on the form: the other parent
    if (p === me && (ADULT_RE.test(lb) || t.about === 'adult')) { const key = kd + '|' + lb.replace(/\s+/g, ''); if (adultSeen[key]) p = partner || null; adultSeen[key] = 1; }
    // (6.9.8: today's date only where the form asks for the date of filling or signing, not "תאריך העלייה" or "בתאריך:")
    let v = kd === 'date' && !/לידה|birth/i.test(lb) ? (TODAY_RE.test(cleanLabel(lb)) ? new Date().toLocaleDateString('he-IL') : '') : valueFor(p, t);
    if (!v) continue;
    const a = textAt(t, v); ids.push(...(t.comb ? t.combIds : [a.id])); n++;
  }
  S.pages.forEach(P => { drawAnns(P); paint(P); }); bar();
  if (!n) { toast(noKid ? 'הטופס מבקש פרטים של ילד/ה או תלמיד/ה. מוסיפים אותם ב"👤 הפרטים שלי" (בן משפחה ← ילד/ה), ואז המילוי האוטומטי ימלא אותם' : 'לא נמצאו מקומות שאפשר למלא מהפרטים שלך. אפשר להוסיף פרטים ב"👤 הפרטים שלי"'); return; }
  AUTO = { ids, doc: S.doc };
  showUndo(n);
}
function undoAuto() {
  if (!AUTO || AUTO.doc !== S.doc) return;
  const set = new Set(AUTO.ids);
  // 6.10.13: הביטול נרשם כשינוי בקובץ (לפני: אחרי שמירה הקובץ נשאר "שמור" עם המילוי שבוטל, ו-Ctrl+Z החזיר רק חלק מהמילוי)
  if (typeof snapshot === 'function') snapshot();
  S.anns = S.anns.filter(a => !set.has(a.id));
  /* 6.10.14: זוכרים איזו הערה הייתה במקום, כדי ש-Ctrl+Z שמחזיר אותה יחבר אותה שוב למקום */
  F.list.forEach(t => { if (set.has(t.ann)) { t.was = t.ann; t.ann = null; } });
  AUTO = null; S.pages.forEach(P => { drawAnns(P); paint(P); }); bar(); hideUndo();
  toast('המילוי האוטומטי בוטל');
}
const undoEl = document.createElement('div'); undoEl.className = 'fzundo'; undoEl.hidden = true; document.body.append(undoEl);
let undoT = 0;
function showUndo(n) {
  undoEl.innerHTML = `<span>✨ מולאו ${n} מקומות. בדקו, ולתיקון לוחצים על מקום</span><button type="button">ביטול</button>`;
  undoEl.querySelector('button').onclick = undoAuto; undoEl.hidden = false;
  clearTimeout(undoT); undoT = setTimeout(hideUndo, 9000);
}
function hideUndo() { undoEl.hidden = true; }
function pickKid(kids) {
  return new Promise(res => {
    const d = document.createElement('dialog'); d.className = 'fzdlg';
    d.innerHTML = `<h3>על מי הטופס?</h3><div class="ppl">${kids.map((k, i) => `<button type="button" data-i="${i}">${esc2(fullName(k) || 'ילד/ה')}</button>`).join('')}</div><button type="button" class="cancel">ביטול</button>`;
    document.body.append(d);
    d.querySelectorAll('[data-i]').forEach(b => b.onclick = () => { d.close(); res(kids[+b.dataset.i]); });
    d.querySelector('.cancel').onclick = () => { d.close(); res(undefined); };
    d.addEventListener('close', () => { d.remove(); res(undefined); });
    d.showModal();
  });
}
const esc2 = s => String(s ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
// "הפרטים שלי": people and their details, only on this device
function profileDialog(after, note) {
  let ppl = peopleGet();
  if (!ppl.length) { const m = meOrMemory(); ppl = [m && m.memory ? { ...m, memory: undefined } : { role: 'me' }]; }
  let cur = 0;
  const d = document.createElement('dialog'); d.className = 'fzdlg fzppl'; document.body.append(d);
  const draw = () => {
    const p = ppl[cur];
    d.innerHTML = `<h3>👤 הפרטים שלי</h3>${note ? `<p class="note">${esc2(note)}</p>` : ''}
      <div class="tabs">${ppl.map((x, i) => `<button type="button" data-p="${i}" aria-pressed="${i === cur}">${esc2(fullName(x) || ROLES[x.role] || 'אדם')}</button>`).join('')}<button type="button" class="add">+ בן משפחה</button></div>
      <label class="fld">מי זה<select data-k="role">${Object.entries(ROLES).map(([k, v]) => `<option value="${k}"${p.role === k ? ' selected' : ''}>${v}</option>`).join('')}</select></label>
      <div class="grid">${PF.map(([k, l, im]) => `<label class="fld">${l}<input data-k="${k}" value="${esc2(p[k] || '')}"${im ? ` inputmode="${im}"` : ''}${k === 'email' ? ' dir="ltr"' : ''} autocomplete="off"></label>`).join('')}</div>
      <p class="note">נשמר רק במכשיר הזה. משמש למילוי אוטומטי של טפסים.</p>
      <div class="acts">${ppl.length > 1 ? '<button type="button" class="del">מחיקת האדם הזה</button>' : ''}<span style="flex:1"></span><button type="button" class="cancel">ביטול</button><button type="button" class="ok">שמירה${after ? ' ומילוי' : ''}</button></div>`;
    d.querySelectorAll('[data-k]').forEach(i => i.oninput = i.onchange = () => { ppl[cur][i.dataset.k] = i.value.trim(); });
    d.querySelectorAll('[data-p]').forEach(b => b.onclick = () => { cur = +b.dataset.p; draw(); });
    d.querySelector('.add').onclick = () => { ppl.push({ role: ppl.some(x => x.role === 'me') ? 'child' : 'me', last: (ppl.find(x => x.role === 'me') || {}).last || '', addr: (ppl.find(x => x.role === 'me') || {}).addr || '', city: (ppl.find(x => x.role === 'me') || {}).city || '' }); cur = ppl.length - 1; draw(); d.querySelector('[data-k=first]').focus(); };
    const del = d.querySelector('.del'); if (del) del.onclick = () => { ppl.splice(cur, 1); cur = 0; draw(); };
    d.querySelector('.cancel').onclick = () => d.close();
    d.querySelector('.ok').onclick = () => {
      const keep = ppl.filter(x => fullName(x) || x.idn || x.phone || x.email);
      peoplePut(keep); d.close(); toast('הפרטים נשמרו במכשיר');
      if (after) setTimeout(after, 50);
    };
  };
  d.addEventListener('close', () => d.remove());
  draw(); d.showModal();
  setTimeout(() => { const f = d.querySelector('[data-k=first]'); if (f && !f.value) f.focus(); }, 60);
}

/* ---------------------------------------------------------------- 6.9.7: כל המקומות, ברשימה
   On a phone the page is small and the keyboard covers half of it, so it is hard to know where you are in the
   form. The list shows every place by page, with its words and what was written in it; a tap goes to it. */
function listDialog() {
  if (!F.list.length) return;
  const cur = F.cur; if (cur) closePanel(true);
  const d = document.createElement('dialog'); d.className = 'fzdlg fzlist'; document.body.append(d);
  const n = open().length, all = F.list.length;
  const z = LZ2();
  let html = `<h3>${z.all}</h3><p class="note">${esc2(z.note(all - n, all))}</p>`, pg = -1;
  F.list.forEach((t, i) => {
    if (t.page !== pg) { pg = t.page; html += `<div class="pgh">${z.pg} ${pg + 1}</div>`; }
    const a = annOf(t), lb = cleanLabel(t.label), val = a ? (a.type === 'text' ? String(a.text || '').trim() : t.kind === 'check' ? z.on : L().k.sig) : '';
    html += `<button type="button" class="it${a ? ' ok' : ''}${t === cur ? ' cur' : ''}" data-i="${i}"><span class="st" aria-hidden="true">${a ? '✓' : ''}</span><span class="bd"><b>${esc2(lb || kindName(t) + ' ' + z.bare)}</b>${val ? `<span class="v">${esc2(val.slice(0, 90))}</span>` : `<span class="e">${esc2(lb ? kindName(t) : z.see)}</span>`}</span></button>`;
  });
  html += `<div class="acts"><button type="button" class="free">${z.free}</button><span style="flex:1"></span><button type="button" class="cancel">${z.close}</button></div>`;
  d.innerHTML = html;
  d.querySelectorAll('.it').forEach(b => b.onclick = () => { const t = F.list[+b.dataset.i]; d.close(); document.body.classList.remove('fz-off');
    if (t.kind === 'check') { show(t); const P = S.pages[t.page]; F.cur = t; paint(P); F.cur = null; setTimeout(() => paint(P), 1800); } else act(t); });
  d.querySelector('.cancel').onclick = () => d.close();
  // a place the form has and סימן did not mark: the text tool writes anywhere on the page
  d.querySelector('.free').onclick = () => { d.close(); if (typeof setTool === 'function') setTool('text'); toast(LZ2().freeTip); };
  d.addEventListener('close', () => d.remove());
  d.showModal();
  const at = d.querySelector('.it.cur') || d.querySelector('.it:not(.ok)'); if (at) at.scrollIntoView({ block: 'center' });
}

/* ---------------------------------------------------------------- הפס "מקומות למילוי" */
function bar() {
  const n = open().length, b = bar.el, all = F.list.length;
  b.hidden = F.quiet || !F.list.length || !pnl.hidden || !S.doc || officeNoFill() || F.doc !== S.doc;
  b.querySelector('.go').textContent = n ? L().show(n) + ' ›' : LX().save;
  b.querySelector('.go').classList.toggle('fin', !n);
  b.querySelector('.lst').title = LZ2().all; b.querySelector('.lst').setAttribute('aria-label', LZ2().all);
  b.querySelector('.x').title = L().hide; b.querySelector('.x').setAttribute('aria-label', L().hide);
  b.querySelector('.x').textContent = document.body.classList.contains('fz-off') ? '👁' : '×';
  // 6.3: progress, and autofill while there is something it can fill
  const done = all - n; b.querySelector('.prog i').style.width = (all ? done / all * 100 : 0) + '%';
  b.querySelector('.prog').title = `${done} מתוך ${all} מולאו`;
  const can = F.list.some(t => !annOf(t) && ['name', 'id', 'phone', 'email', 'addr', 'date'].includes(t.kind === 'cell' ? t.sub : t.kind));
  b.querySelector('.auto').hidden = !can;
}
bar.el = document.createElement('div'); bar.el.className = 'fzbar'; bar.el.hidden = true;
bar.el.innerHTML = '<button type="button" class="auto" title="ממלא בלחיצה את השם, מספר הזהות, הטלפון, הכתובת והתאריך מהפרטים שלך">✨ <span>מילוי אוטומטי</span></button><span class="prog" aria-hidden="true"><i></i></span><button type="button" class="go"></button><button type="button" class="lst" title="☰" aria-label="☰">☰</button><button type="button" class="me" title="הפרטים שלי (נשמרים רק במכשיר)" aria-label="הפרטים שלי">👤</button><button type="button" class="x"></button>';
document.body.append(bar.el);
bar.el.querySelector('.auto').onclick = () => autoFill();
bar.el.querySelector('.me').onclick = () => profileDialog();
bar.el.querySelector('.lst').onclick = () => listDialog();
bar.el.querySelector('.go').onclick = () => {
  // everything is filled: the same button saves the form
  if (!open().length) { const sb = document.getElementById('saveBtn'); if (sb && !sb.disabled) sb.click(); return; }
  document.body.classList.remove('fz-off'); if (typeof setTool === 'function' && S.tool !== 'select' && S.tool !== 'text') setTool('select'); const r = open(); if (r.length) act(r[0]); };
bar.el.querySelector('.x').onclick = () => { hidePlaces(true); };
/* 5.10.2 (brought back in 6.4.1): the places are offered on their own only on a real form, × hides them, and they
   can always be asked for in the command search (Ctrl+K → "מקומות למילוי"); the automatic offer can be turned off */
const AUTO_KEY = 'siman.fill.auto';
const autoOn = () => { try { return localStorage.getItem(AUTO_KEY) !== 'off'; } catch (_) { return true; } };
function hidePlaces(say) { F.quiet = F.list.quiet = true; document.body.classList.remove('fz-off'); pnl.hidden = true; F.cur = null; document.body.classList.remove('fz-filling'); S.pages.forEach(paint); bar();
  if (say) toast('המקומות למילוי הוסתרו. כדי להחזיר: חיפוש פקודות (Ctrl+K) ← "מקומות למילוי"'); }
function showPlaces() {
  if (!S.doc || officeNoFill()) return;
  if (!F.list.length) { toast(F.doc === S.doc ? 'לא נמצאו בקובץ הזה מקומות למילוי' : 'מחפש מקומות למילוי…'); if (F.doc !== S.doc) { F.force = true; run(); } return; }
  F.quiet = F.list.quiet = false; S.pages.forEach(paint); bar(); const g = bar.el.querySelector('.go'); if (g) g.focus({ preventScroll: true });
}
try {
  if (typeof CMDS !== 'undefined') {
    CMDS.push({ l: 'מקומות למילוי', k: 'מילוי טופס מקומות למילוי שדות למלא קווים חתימה fill form fields', doc: 1, run: () => showPlaces() });
    CMDS.push({ l: 'הצעה אוטומטית של מקומות למילוי: הפעלה / כיבוי', k: 'מילוי טופס הצעה אוטומטית להפסיק לא להציע הודעה מקומות למילוי כיבוי fill auto off', run: () => {
      const on = !autoOn(); try { localStorage.setItem(AUTO_KEY, on ? 'on' : 'off'); } catch (_) {}
      if (!on) hidePlaces(false);
      toast(on ? 'סימן יציע שוב מקומות למילוי בטפסים' : 'סימן לא יציע יותר מקומות למילוי מעצמו. אפשר תמיד לבקש: Ctrl+K ← "מקומות למילוי"'); } });
  }
} catch (_) {}
// a file is offered its places on its own only when it really is a form: fields built into the PDF, places with
// a label beside them ("שם:", "תאריך:", "חתימה"), or a short file with several places on a page
function offer(force) {
  const typed = F.list.filter(t => t.kind && t.kind !== 'text' && t.label && !/^[(\[]/.test(String(t.label).trim())).length;
  const perPage = new Map(); F.list.forEach(t => perPage.set(t.page, (perPage.get(t.page) || 0) + 1));
  const dense = S.pages.length <= 4 && Math.max(0, ...perPage.values()) >= 3;
  const formLike = S.hasForm || typed >= 2 || dense;
  if (force || (autoOn() && formLike)) { F.quiet = F.list.quiet = false; paintAll(); bar(); if (F.list.length && !S.hasForm && !force) toast(L().found(F.list.length)); }
}

/* ---------------------------------------------------------------- חיבור לאפליקציה */
async function run() {
  const force = !!F.force; F.force = false;
  const my = ++F.run; F.list = []; F.cur = null; F.quiet = F.list.quiet = !force; pnl.hidden = true; document.body.classList.remove("fz-filling");
  F.doc = S.doc; if (S.doc) FOUND.set(S.doc, F.list); bar();
  S.pages.forEach(P => { if (P.fzl) P.fzl.innerHTML = ''; });
  if (!S.doc || officeNoFill() || !S.pages.length) return;
  // 6.3: a Word file: its blank lines are already known
  if (S.office) {
    await sleep(300); if (my !== F.run) return;
    F.list.push(...fromDocxMap().slice(0, 120));
    offer(force);
    return;
  }
  await sleep(400);                                      // the first page is drawn first
  if (my !== F.run) return;
  try { if (typeof loadSend === 'function') await loadSend(); } catch (_) {}
  const pages = S.pages.slice(0, 30);
  for (const P of pages) {
    if (my !== F.run) return;
    let widgets = [];
    try { const vp1 = P.page.getViewport({ scale: 1 }); widgets = (await P.page.getAnnotations()).filter(a => a.subtype === 'Widget' && !a.hidden).map(a => { const r = vp1.convertToViewportRectangle(a.rect); return [Math.min(r[0], r[2]), Math.min(r[1], r[3]), Math.max(r[0], r[2]), Math.max(r[1], r[3])]; }); } catch (_) {}
    let found = [];
    try { found = await detectPage(P, widgets); } catch (e) { console.warn('fill: page', P.i, e); }
    if (my !== F.run) return;
    // a page full of "lines" is a lined page or a table of data, not a form
    if (found.length > 70) found = found.filter(t => t.kind !== 'text' || t.label);
    F.list.push(...found.slice(0, 90)); paint(P); bar();
    await sleep(0);
  }
  // 6.4.1: a line with no words beside it in the very same place on every page is the page's frame (a line above
  // the footer, the edge of the letterhead), not a place to fill
  if (pages.length >= 2) {
    // (a wide one is the frame even when words happen to sit above it on one page; a short labelled one, like a
    // "חתימה" line at the foot of every page, stays)
    const W1 = S.pages[0].page.getViewport({ scale: 1 }).width;
    const rec = t => pages.filter((_, pi) => F.list.some(o => o.page === pi && Math.abs(o.x0 - t.x0) < 4 && Math.abs(o.x1 - t.x1) < 4 && Math.abs(o.y1 - t.y1) < 4)).length;
    const frame = F.list.filter(t => t.kind === 'text' && (!t.label || t.x1 - t.x0 > W1 * .5) && rec(t) >= Math.min(3, pages.length));
    if (frame.length) { const drop = new Set(frame); for (let i = F.list.length - 1; i >= 0; i--) if (drop.has(F.list[i])) F.list.splice(i, 1); paintAll(); bar(); }
  }
  offer(force);
}

// the marks follow the page: drawn again whenever the page's notes are drawn (zoom, undo)
const _draw = window.drawAnns;
if (typeof _draw === 'function') window.drawAnns = function (P) { _draw.apply(this, arguments); try { for (const a of S.anns) if (a.fz && a.type === 'text' && a.page === P.i - 1) fit(a); paint(P); } catch (_) {} };
// a signature made now for a marked place goes straight onto its line
const _place = window.startPlace;
if (typeof _place === 'function') window.startPlace = function (src, ratio, wPt, sig) {
  const t = F.sigFor; F.sigFor = null;
  if (t && sig && S.pages[t.page]) { imgAt(t, src, ratio, true); paint(S.pages[t.page]); bar(); return; }
  return _place.apply(this, arguments);
};
const _undo = window.undo;
/* 6.10.14: אחרי ביטול, מקום שההערה שלו חזרה (מילוי אוטומטי שבוטל ואז הוחזר) מתחבר אליה שוב */
if (typeof _undo === 'function') window.undo = function () { const r = _undo.apply(this, arguments); if (F.doc === S.doc) for (const t of F.list) if (!annOf(t) && t.was && S.anns.some(a => a.id === t.was)) t.ann = t.was; if (F.cur && !annOf(F.cur)) { pnl.hidden = true; F.cur = null; document.body.classList.remove("fz-filling"); } paintAll(); bar(); return r; };
// typing straight on the page grows the box too
document.addEventListener('input', e => {
  const tw = e.target.closest && e.target.closest('.tw'); if (!tw) return;
  const a = S.anns.find(x => x.id === +tw.dataset.id); if (a && a.fz) { a.text = e.target.innerText.replace(/\n$/, ''); fit(a); if (F.cur && F.cur.ann === a.id && ta.value !== a.text) { ta.value = a.text; grow(); } }
}, true);
document.addEventListener('keydown', e => { if (e.key === 'Escape' && !pnl.hidden && document.activeElement !== ta) closePanel(); });
// the signature window closed without signing: the marked place is not kept for a later signature
{ const sd = document.getElementById('sigDlg'); if (sd) sd.addEventListener('close', () => setTimeout(() => { F.sigFor = null; }, 0)); }

window.SIMAN_FILL = { run, list: () => F.list, next, close: closePanel, detectPage, autoFill, profile: profileDialog, people: peopleGet, _t: { inkOf, strokes, pieces, cellTop, inkIn } };
})();
