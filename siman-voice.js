/* =====================================================================
   סימן — תמלול במכשיר (siman-voice.js)
   שיחות מוקלטות, שיעורים, הרצאות, הודעות קוליות והכתבה → טקסט שאפשר לערוך,
   עם נגן מסונכרן, חיפוש, דוברים, וייצוא ל-Word / PDF / כתוביות.

   פרטיות: התמלול רץ בתוך הדפדפן, במכשיר של המשתמש. השמע לא נשלח לשום שרת.
   המנוע: Ozen-v1 — מודל עברי פתוח (Apache-2.0) שזוקק מהמודל של ivrit.ai,
   רץ עם Transformers.js (WebGPU כשיש, אחרת WASM). יורד פעם אחת מ-Hugging Face
   ונשמר במכשיר; אחר כך התמלול עובד גם בלי אינטרנט.
   שפות אחרות: Whisper small, גם הוא במכשיר.
   סיכום / שאלות / תרגום / פרוטוקול: רק בלחיצה ובאישור, ורק הטקסט נשלח (SMART_CLOUD).
   נטען אחרי הסקריפט הראשי ו-siman-plus.js. מנוע התמלול: siman-asr-worker.js.
   ===================================================================== */
(() => {
'use strict';
const SMART_CLOUD = true;   // false = שום דבר לא נשלח לשרת: רק תמלול ועריכה במכשיר
const VOICE_URL = 'https://siman-voice.siman-app.workers.dev/';
const SR = 16000;                       // the engine hears 16 kHz mono
const MIN_CUT = 12, MAX_CHUNK = 27;     // a line is cut at a pause between 12 and 27 seconds
const ENGINES = {
  he: { mb: 165, probe: 'https://huggingface.co/itayinbar/Ozen-v1/resolve/main/onnx/encoder_model_fp16.onnx' },
  multi: { mb: 250, probe: 'https://huggingface.co/Xenova/whisper-small/resolve/main/onnx/encoder_model_quantized.onnx' },
};
const MEDIA_EXT = /\.(mp3|mpeg|wav|ogg|oga|opus|m4a|aac|flac|weba|webm|amr|3gp|3gpp|caf|wma|mp4|m4v|mov|mkv|aiff?)$/i;
const RTL_LANGS = ['he', 'ar', 'fa', 'ur', 'yi'];
const COLORS = ['#2E58CC', '#C2410C', '#0F766E', '#7C3AED', '#B4234A', '#0369A1', '#8A6A00', '#9D3AA8'];
const LANG_NAMES = { he: 'עברית', en: 'English', ar: 'العربية', ru: 'Русский', fr: 'Français', es: 'Español', de: 'Deutsch' };
const TR_TARGETS = { he: 'עברית', en: 'English', ar: 'العربية', ru: 'Русский', fr: 'Français', es: 'Español' };
const KINDS = {
  lesson: { label: 'שיעור או הרצאה' },
  call: { label: 'שיחה' },
  meeting: { label: 'ישיבה' },
  voice: { label: 'הודעה קולית' },
  dictation: { label: 'הכתבה למסמך' },
};
const SPK = [['auto', 'זיהוי אוטומטי'], ['1', 'דובר אחד'], ['2', '2'], ['3', '3'], ['4', '4'], ['5', '5 ומעלה']];
const QUALITY = [['fast', 'מהיר · טלפון ומחשב'], ['accurate', 'מדויק · מחשב']];
const PREF_KEY = 'siman.voice.prefs', OK_KEY = 'siman.voice.ok', CLOUD_KEY = 'siman.voice.cloud';

/* ---------------- small helpers ---------------- */
const el = (tag, cls, html) => { const e = document.createElement(tag); if (cls) e.className = cls; if (html != null) e.innerHTML = html; return e; };
const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const say = m => { try { toast(m); } catch (_) { console.log(m); } };
const count = f => { try { window.simanCount && window.simanCount(f); } catch (_) {} };
const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
const ext = n => { const m = String(n || '').match(/\.([a-z0-9]+)$/i); return m ? m[1].toLowerCase() : ''; };
const isMedia = f => !!f && (/^(audio|video)\//.test(f.type || '') || MEDIA_EXT.test(f.name || ''));
const isVideo = f => /^video\//.test(f.type || '') || /\.(mp4|m4v|mov|mkv)$/i.test(f.name || '');
const clock = s => { if (s == null || isNaN(s)) return ''; s = Math.max(0, Math.floor(s)); const h = Math.floor(s / 3600), m = Math.floor(s % 3600 / 60), x = s % 60; return (h ? h + ':' + String(m).padStart(2, '0') : m) + ':' + String(x).padStart(2, '0'); };
const clock2 = s => { s = Math.max(0, Math.floor(s || 0)); const h = Math.floor(s / 3600), m = Math.floor(s % 3600 / 60), x = s % 60; return (h ? String(h).padStart(2, '0') + ':' : '') + String(m).padStart(2, '0') + ':' + String(x).padStart(2, '0'); };
const longDur = s => { if (!s) return ''; s = Math.round(s); if (s < 60) return s + ' שנ׳'; const m = Math.round(s / 60); return m < 60 ? m + ' דק׳' : Math.floor(m / 60) + ' שע׳ ' + (m % 60 ? (m % 60) + ' דק׳' : ''); };
const dayStr = t => { try { return new Date(t).toLocaleDateString('he-IL', { day: 'numeric', month: 'short', year: 'numeric' }); } catch (_) { return ''; } };
const CE = (() => { try { const d = document.createElement('div'); d.contentEditable = 'plaintext-only'; return d.contentEditable === 'plaintext-only' ? 'plaintext-only' : 'true'; } catch (_) { return 'true'; } })();
const isRtl = l => RTL_LANGS.includes(String(l || '').slice(0, 2));
const guessRtl = text => { const s = String(text || '').slice(0, 2000); const he = (s.match(/[\u0590-\u06FF]/g) || []).length, la = (s.match(/[A-Za-z\u0400-\u04FF]/g) || []).length; return he >= la; };
const rd = (k, d) => { try { return JSON.parse(localStorage.getItem(k) || 'null') || d; } catch (_) { return d; } };
const wr = (k, v) => { try { localStorage.setItem(k, JSON.stringify(v)); } catch (_) {} };
const sleep = ms => new Promise(r => setTimeout(r, ms));
const ico = {
  back: '<svg viewBox="0 0 24 24"><path d="M9 5l7 7-7 7"/></svg>',
  file: '<svg viewBox="0 0 24 24"><path d="M7 3h7l4 4v14H7z"/><path d="M14 3v4h4"/><path d="M10.5 17.5v-5l4-1v5"/><circle cx="9.6" cy="17.6" r="1.1"/><circle cx="13.6" cy="16.6" r="1.1"/></svg>',
  mic: '<svg viewBox="0 0 24 24"><rect x="9" y="3" width="6" height="11" rx="3"/><path d="M5.5 11a6.5 6.5 0 0013 0M12 17.5V21M8.5 21h7"/></svg>',
  wa: '<svg viewBox="0 0 24 24"><path d="M4 20l1.3-3.9A8 8 0 1112 20a8 8 0 01-4.2-1.2z"/><path d="M9 9.2c.2 2.2 2.4 4.6 5 5.4l1.2-1.2-1.7-.9-.7.7c-1-.5-1.9-1.4-2.3-2.4l.7-.7-.8-1.7z"/></svg>',
  play: '<svg viewBox="0 0 24 24"><path d="M8 5l11 7-11 7z" fill="currentColor"/></svg>',
  pause: '<svg viewBox="0 0 24 24"><path d="M7 5h3.5v14H7zM13.5 5H17v14h-3.5z" fill="currentColor" stroke="none"/></svg>',
  fwd: '<svg viewBox="0 0 24 24"><path d="M8 7a7 7 0 106 0"/><path d="M14 3v4h-4"/></svg>',
  bwd: '<svg viewBox="0 0 24 24"><path d="M16 7a7 7 0 11-6 0"/><path d="M10 3v4h4"/></svg>',
  search: '<svg viewBox="0 0 24 24"><circle cx="11" cy="11" r="6.5"/><path d="M16 16l4.5 4.5"/></svg>',
  out: '<svg viewBox="0 0 24 24"><path d="M12 15V3M7.5 7.5L12 3l4.5 4.5"/><path d="M5 13v7h14v-7"/></svg>',
  cal: '<svg viewBox="0 0 24 24"><rect x="4" y="5" width="16" height="15" rx="2"/><path d="M4 10h16M9 3v4M15 3v4"/></svg>',
  copy: '<svg viewBox="0 0 24 24"><rect x="8" y="8" width="12" height="12" rx="2"/><path d="M16 8V5a1 1 0 00-1-1H5a1 1 0 00-1 1v10a1 1 0 001 1h3"/></svg>',
  trash: '<svg viewBox="0 0 24 24"><path d="M5 7h14M10 7V4h4v3M7 7l1 13h8l1-13"/></svg>',
  stop: '<svg viewBox="0 0 24 24"><rect x="6.5" y="6.5" width="11" height="11" rx="2" fill="currentColor"/></svg>',
  lock: '<svg viewBox="0 0 24 24" class="lk"><rect x="5" y="11" width="14" height="10" rx="2"/><path d="M8 11V8a4 4 0 018 0v3"/></svg>',
  spark: '<svg viewBox="0 0 24 24"><path d="M12 3l1.8 5.2L19 10l-5.2 1.8L12 17l-1.8-5.2L5 10l5.2-1.8z"/><path d="M19 16l.8 2.2L22 19l-2.2.8L19 22l-.8-2.2L16 19l2.2-.8z"/></svg>',
};

/* ---------------- storage: IndexedDB (the transcripts and their audio stay on the device) ---------------- */
const DB = (() => {
  let p;
  const open = () => p || (p = new Promise((res, rej) => {
    const r = indexedDB.open('siman-voice', 1);
    r.onupgradeneeded = () => { const d = r.result; d.createObjectStore('items', { keyPath: 'id' }); d.createObjectStore('audio'); };
    r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error);
  }));
  const tx = async (store, mode, fn) => { const d = await open(); return new Promise((res, rej) => { const t = d.transaction(store, mode); const s = t.objectStore(store); const q = fn(s); t.oncomplete = () => res(q && q.result); t.onerror = () => rej(t.error); t.onabort = () => rej(t.error || new Error('אין מספיק מקום פנוי במכשיר')); }); };
  return {
    put: it => tx('items', 'readwrite', s => s.put(it)),
    get: id => tx('items', 'readonly', s => s.get(id)),
    all: () => tx('items', 'readonly', s => s.getAll()),
    del: async id => { await tx('items', 'readwrite', s => s.delete(id)); await tx('audio', 'readwrite', s => s.delete(id)); },
    putAudio: (id, blob) => tx('audio', 'readwrite', s => s.put(blob, id)),
    getAudio: id => tx('audio', 'readonly', s => s.get(id)),
    // 6.10.9: הקלטה שרצה נשמרת בחלקים בזמן ההקלטה (מפתחות ~rec:<rid>:…), כדי שלא תאבד אם האפליקציה נסגרת
    recPut: (rid, k, v) => tx('audio', 'readwrite', s => s.put(v, '~rec:' + rid + ':' + k)),
    recAll: () => tx('audio', 'readonly', s => s.getAll(IDBKeyRange.bound('~rec:', '~rec:￿'))),
    recClear: rid => tx('audio', 'readwrite', s => s.delete(IDBKeyRange.bound('~rec:' + rid + ':', '~rec:' + rid + ':￿'))),
  };
})();

/* ---------------- smart features (text only, only when asked) ---------------- */
async function call(op, body, tries = 2) {
  // 6.2: summaries, questions and translation of a transcript run on our server: an email first
  if (window.cloudGate && !cloudGate('voice')) throw new Error(window.CLOUD_REG_MSG || 'צריך להירשם עם מייל');
  let last;
  for (let k = 0; k < tries; k++) {
    try {
      const r = await fetch(VOICE_URL + '?op=' + op, { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify(body) });
      const t = (await r.text()).trim();
      let d; try { d = JSON.parse(t); } catch (_) { throw Object.assign(new Error('תשובה לא תקינה מהשרת'), { status: r.status }); }
      if (!r.ok || d.error) throw Object.assign(new Error((d.error && d.error.message) || 'שגיאת שרת'), { status: (d.error && d.error.status) || r.status, cloud: true, code: (d.error && d.error.code) || '' });
      return d;
    } catch (e) {
      last = e;
      if (e && !e.status && !e.cloud && e.name === 'TypeError') { e.cloud = true; e.net = true; }
      // 6.8: the daily share is over, or the pass was refused: trying again does not help, and the server's own words are shown
      if (e && /^(DAY|ALL|PASS|PASSDAY)$/.test(e.code || '')) break;
      if (k + 1 < tries && (!e.status || [429, 500, 502, 503, 504].includes(e.status))) { await sleep(e.status === 429 ? 6000 : 2500); continue; }
    }
  }
  throw last;
}
// the first time a smart feature is used, the person is told exactly what leaves the device
function cloudOk(what) {
  if (!SMART_CLOUD) return false;
  if (rd(CLOUD_KEY, false)) return true;
  const ok = confirm(`${what}\n\nכדי לעשות את זה, הטקסט של התמליל (בלי השמע) נשלח לעיבוד ב-Google Gemini.\nהשמע עצמו לא יוצא מהמכשיר, והתמלול נעשה במכשיר בלבד.\n\nלהמשיך?`);
  if (ok) wr(CLOUD_KEY, true);
  return ok;
}
const friendly = e => {
  const m = String(e && e.message || e);
  if (e && e.name === 'AbortError') return 'התמלול בוטל';
  // 6.8: an answer of the smart server (summary, questions, translation) is not "the transcription failed"
  if (e && e.cloud) {
    if (e.net) return navigator.onLine === false ? 'אין חיבור לאינטרנט' : 'לא הצלחתי להגיע לשירות החכם. בדקו את החיבור ונסו שוב';
    if (/^(DAY|ALL|PASS|PASSDAY)$/.test(e.code || '') && /[֐-׿]/.test(m)) return m;
    if (e.status === 429 || /quota|exhausted|rate.?limit/i.test(m)) return 'השירות החכם עמוס כרגע. נסו שוב בעוד כמה דקות';
    return /[֐-׿]/.test(m) ? m : 'השירות החכם לא הצליח: ' + m;
  }
  if (e && e.status === 429 || /quota|exhausted|rate.?limit/i.test(m)) return 'השרת עמוס כרגע. נסו שוב בעוד כמה דקות';
  if (/could not decode|decode/i.test(m)) return 'לא הצלחתי לקרוא את השמע בקובץ. נסו קובץ MP3, M4A או WAV';
  if (/memory|allocation|Array buffer/i.test(m)) return 'אין למכשיר מספיק זיכרון להקלטה הזו. נסו במחשב, או קובץ קצר יותר';
  if (e && e.space) return e.message;
  if (e && e.offline) return 'ההורדה הראשונה של מנוע התמלול צריכה אינטרנט. התחברו ונסו שוב (אחר כך זה עובד גם בלי)';
  if (e && e.engine) return 'מנוע התמלול לא נטען במכשיר הזה. הפרטים למטה עוזרים לתקן';
  if (/Worker|module/i.test(m)) return 'הדפדפן הזה לא מריץ את מנוע התמלול. נסו Chrome, Edge או Safari מעודכן';
  return 'התמלול נכשל: ' + m;
};
// when the engine fails: is the model site reachable from here at all? (tells "no internet" apart from a real fault)
async function diagnose(e) {
  if (!e || e.name === 'AbortError' || e.checked) return e;
  e.checked = true;
  if (navigator.onLine === false) { e.offline = true; return e; }
  const ok = async u => { try { return (await fetch(u, { cache: 'no-store' })).ok; } catch (_) { return false; } };
  const hf = await ok('https://huggingface.co/itayinbar/Ozen-v1/resolve/main/config.json');
  const mirror = await ok(VOICE_URL + 'hf/itayinbar/Ozen-v1/resolve/main/config.json');
  e.raw = `hf: ${hf ? 'ok' : 'blocked'} · mirror: ${mirror ? 'ok' : 'blocked'} · ` + (e.message || e);
  if (!hf && !mirror) e.offline = true; else e.engine = true;
  return e;
}
const errInfo = e => [String((e && e.raw) || (e && e.message) || e), 'device: ' + (ASR.device || '?'), 'webgpu: ' + ('gpu' in navigator), navigator.userAgent].join('\n');
const abortErr = () => Object.assign(new Error('בוטל'), { name: 'AbortError' });

/* ---------------- audio: decoding to 16 kHz, and cutting at pauses ---------------- */
function resample(x, from, to) {
  if (from === to) return x;
  const ratio = from / to, n = Math.floor(x.length / ratio), y = new Float32Array(n);
  for (let i = 0; i < n; i++) {
    const a = Math.floor(i * ratio), b = Math.max(a + 1, Math.floor((i + 1) * ratio));
    let s = 0; for (let j = a; j < b; j++) s += x[j]; y[i] = s / (b - a);
  }
  return y;
}
async function decode16k(blob) {
  if (blob.size > 700 * 1024 * 1024) throw new Error('הקובץ גדול מדי לעיבוד במכשיר');
  const buf = await blob.arrayBuffer();
  const AC = window.OfflineAudioContext || window.webkitOfflineAudioContext;
  if (!AC) throw new Error('could not decode');
  let ctx = null;
  for (const r of [SR, 22050, 44100, 48000]) { try { ctx = new AC(1, r, r); break; } catch (_) {} }
  if (!ctx) throw new Error('could not decode');
  const audio = await new Promise((res, rej) => { try { const p = ctx.decodeAudioData(buf, res, rej); if (p && p.then) p.then(res, rej); } catch (e) { rej(e); } })
    .catch(() => { throw new Error('could not decode'); });
  const n = audio.length, nc = audio.numberOfChannels;
  // 5.9.6: a call recorded with each side on its own channel: who spoke when is read straight from the channels
  let stereo = null;
  if (nc === 2) {
    const L = audio.getChannelData(0), R = audio.getChannelData(1); let lr = 0, ll = 0, rr = 0;
    for (let i = 0; i < n; i += 50) { lr += L[i] * R[i]; ll += L[i] * L[i]; rr += R[i] * R[i]; }
    const corr = Math.abs(lr) / Math.sqrt(ll * rr + 1e-12), bal = ll / (rr + 1e-12);
    if (corr < 0.5 && bal > 0.02 && bal < 50) stereo = { L: energies(resample(L, audio.sampleRate, SR)), R: energies(resample(R, audio.sampleRate, SR)) };
  }
  // (mono: the decoded channel itself, without a copy — long recordings no longer run out of memory on phones)
  let mono = nc === 1 ? audio.getChannelData(0) : new Float32Array(n);
  if (nc > 1) { for (let c = 0; c < nc; c++) { const ch = audio.getChannelData(c); for (let i = 0; i < n; i++) mono[i] += ch[i]; } for (let i = 0; i < n; i++) mono[i] /= nc; }
  mono = resample(mono, audio.sampleRate, SR);
  if (mono === audio.getChannelData(0)) mono = mono.slice();   // already 16 kHz: the filter below must not change the decoded sound
  await new Promise(r => setTimeout(r, 0));                   // the screen gets a moment to update
  // rumble, hum and wind under 80 Hz are removed: they only confuse the engine
  { const a = 0.9695; let px = 0, py = 0; for (let i = 0; i < mono.length; i++) { const x = mono[i]; py = a * (py + x - px); px = x; mono[i] = py; } }
  // a quiet phone recording is brought up to a good level (peak ~90%)
  let peak = 0; for (let i = 0; i < mono.length; i += 7) { const v = Math.abs(mono[i]); if (v > peak) peak = v; }
  if (peak > 0.01 && peak < 0.9) { const g = Math.min(8, 0.9 / peak); for (let i = 0; i < mono.length; i++) mono[i] *= g; }
  if (stereo) mono.stereo = stereo;
  return mono;
}
const F = 320, FPS = SR / F;            // 20 ms frames
function energies(pcm) { const nf = Math.floor(pcm.length / F), E = new Float32Array(nf); for (let f = 0; f < nf; f++) { let s = 0; const o = f * F; for (let i = 0; i < F; i++) { const v = pcm[o + i]; s += v * v; } E[f] = Math.sqrt(s / F); } return E; }
function threshold(sample) { const s = Array.from(sample).sort((a, b) => a - b); const floor = s[Math.floor(s.length * 0.1)] || 0; return Math.max(floor * 2.5, 0.006); }
// where to end the line that starts at frame s: the last pause (≥0.3 s, or ≥0.16 s) between 12 and 27 seconds
function findCut(E, s, end, thr, final) {
  const len = end - s;
  if (final && len <= MAX_CHUNK * FPS) return end;
  if (len < MIN_CUT * FPS + (final ? 0 : 10)) return 0;
  const lo = s + MIN_CUT * FPS, hi = Math.min(end - (final ? 0 : 10), s + MAX_CHUNK * FPS);
  for (const need of [15, 8]) {
    let run = 0, best = 0;
    for (let i = lo; i < hi; i++) { if (E[i] < thr) run++; else { if (run >= need) best = i - (run >> 1); run = 0; } }
    if (run >= need) best = hi - (run >> 1);
    if (best) return best;
  }
  if (len < MAX_CHUNK * FPS) return 0;
  let m = Infinity, at = s + MAX_CHUNK * FPS;
  for (let i = s + 18 * FPS; i < s + MAX_CHUNK * FPS; i++) if (E[i] < m) { m = E[i]; at = i; }
  return at;
}
// the speech inside [s,e): its start and end frame, or null when it is only silence (Whisper invents words in silence)
function speech(E, s, e, thr) {
  let a = s; while (a < e && E[a] < thr) a++;
  let b = e; while (b > a && E[b - 1] < thr) b--;
  let v = 0; for (let i = a; i < b; i++) if (E[i] > thr * 1.3) v++;
  return b - a >= 0.4 * FPS && v >= 0.25 * FPS ? [Math.max(s, a - 5), Math.min(e, b + 8)] : null;
}
function plan(pcm) {
  const E = energies(pcm), nf = E.length; if (!nf) return [];
  const thr = threshold(E.filter((_, i) => i % 5 === 0));
  const out = []; let s = 0;
  while (s < nf) {
    let e = findCut(E, s, nf, thr, true); if (e <= s) e = nf;
    const sp = speech(E, s, e, thr);
    if (sp) out.push({ s: sp[0] * F, e: sp[1] * F });
    s = e;
  }
  return out;
}
// each piece at a good level before the engine hears it (the far side of a phone call is often much quieter)
function level(a) {
  let pk = 0; for (let i = 0; i < a.length; i += 3) { const v = Math.abs(a[i]); if (v > pk) pk = v; }
  if (pk > 0.004 && pk < 0.7) { const g = Math.min(10, 0.8 / pk); for (let i = 0; i < a.length; i++) a[i] *= g; }
  return a;
}
// who spoke when (in the engine worker): 10-second windows, 5 seconds apart
/* 5.10.1: more than one engine at a time on a strong computer (each worker uses its own processor core).
   Off since 6.4.1 (see lanes()); localStorage 'siman.voice.parallel' = '1' turns it on for a test. */
const PARALLEL = (() => { try { return localStorage.getItem('siman.voice.parallel') === '1'; } catch (_) { return false; } })();
function lanes() {
  // 6.4.1: measured with a real 110-second recording on an 8-core computer (Edge, no graphics card for the engine):
  // one engine wrote it in 5:36, two engines together in 6:10 (they share the same cores and each runs slower), and
  // speaker detection took about a minute either way. So one engine, until a computer where more really helps.
  if (!PARALLEL) return 1;
  const c = navigator.hardwareConcurrency || 2, mem = navigator.deviceMemory || 8;
  const mob = (navigator.userAgentData && navigator.userAgentData.mobile) || /Android|iPhone|iPad|Mobile/i.test(navigator.userAgent || '');
  if (mob || mem < 4) return 1; return c >= 8 ? 3 : c >= 4 ? 2 : 1;
}
function sideWorker() {
  const w = new Worker(new URL('siman-asr-worker.js', location.href), { type: 'module' }); let seq = 0; const wait = new Map();
  w.onmessage = e => { const d = e.data; if (d.type === 'progress') return; const p = wait.get(d.id); if (!p) return; wait.delete(d.id); if (d.error) p.rej(new Error(d.error)); else p.res(d); };
  w.onerror = e => { const err = new Error((e && e.message) || 'Worker failed'); for (const p of wait.values()) p.rej(err); wait.clear(); };
  return { ask: (m, tr) => new Promise((res, rej) => { const id = ++seq; wait.set(id, { res, rej }); w.postMessage(Object.assign({ id }, m), tr || []); }), end: () => { try { w.terminate(); } catch (_) {} for (const p of wait.values()) p.rej(abortErr()); wait.clear(); } };
}
async function diarize(pcm, K, onProg, opt) {
  // 6.10.12: ביטול באמצע הפרדת הדוברים עוצר אותה גם כשהקלטה חיה מחזיקה את המנוע (אז ASR.stop לא סוגר אותו)
  const sig = opt && opt.sig, halt = () => { if (sig && sig.aborted) throw abortErr(); };
  const n = lanes(), W0 = 10 * SR, H0 = 5 * SR;
  const offs = []; for (let o = 0; ; o += H0) { const last = o + W0 >= pcm.length; offs.push({ o, first: o === 0, last }); if (last) break; }
  if (n > 1 && offs.length > 4) {
    // the 10-second windows are shared between a few workers; the voices are then joined in one place
    const side = [];
    for (let i = 0; i < n - 1; i++) { const sw = sideWorker(); try { await sw.ask({ type: 'dz-load' }); side.push(sw); } catch (e) { console.warn('dz lane', e); sw.end(); break; } }
    try {
      const L = [{ main: true, ask: (m, tr) => ASR.call(m, tr) }, ...side.map(sw => ({ ask: sw.ask }))];
      const wins = new Array(offs.length), queue = offs.map((_, i) => i); let done = 0;
      await Promise.all(L.map(async lane => {
        while (queue.length) {
          halt();
          const k = queue.shift(), f = offs[k]; const win = pcm.slice(f.o, Math.min(pcm.length, f.o + W0));
          try { const r = await lane.ask({ type: 'dz-win1', audio: win, offset: f.o / SR, first: f.first, last: f.last }, [win.buffer]); wins[k] = r.win; }
          catch (e) { if (lane.main) throw e; queue.push(k); return; }
          done++; if (onProg) onProg(done / offs.length);
        }
      }));
      halt();
      return await ASR.call({ type: 'dz-end2', windows: wins, speakers: K || 0, minSpeakers: (opt && opt.minK) || 0, kind: (opt && opt.kind) || '' });
    } finally { side.forEach(sw => sw.end()); }
  }
  await ASR.call({ type: 'dz-begin' });
  const W = 10 * SR, H = 5 * SR;
  try {
    for (let o = 0, first = true; o < pcm.length; o += H, first = false) {
      halt();
      const last = o + W >= pcm.length;
      const win = pcm.slice(o, Math.min(pcm.length, o + W));
      await ASR.call({ type: 'dz-win', audio: win, offset: o / SR, first, last }, [win.buffer]);
      if (onProg) onProg(Math.min(1, (o + W) / pcm.length));
      if (last) break;
    }
    halt();
    return await ASR.call({ type: 'dz-end', speakers: K || 0, minSpeakers: (opt && opt.minK) || 0, kind: (opt && opt.kind) || '' });
  } catch (e) {
    // 6.10.13: ביטול או שגיאה באמצע: מצב ההפרדה בעובד (כ-6MB לשעה) משתחרר מיד ולא מחכה להפרדה הבאה
    ASR.dzFree();
    throw e;
  }
}
// 5.9.6: a two-channel call: in each 20 ms the louder side (by 6 dB) is speaking; short flickers are smoothed away
function turnsFromStereo(st) {
  const { L, R } = st, n = Math.min(L.length, R.length);
  const thr = Math.max(threshold(L.filter((_, i) => i % 5 === 0)), threshold(R.filter((_, i) => i % 5 === 0)) ) * 0.9;
  const raw = []; let cur = null, prev = -1;
  for (let f = 0; f < n; f++) {
    const l = L[f], r = R[f]; let k = -1;
    if (Math.max(l, r) >= thr) { const d = 20 * Math.log10((l + 1e-6) / (r + 1e-6)); k = d > 6 ? 0 : d < -6 ? 1 : prev; }
    if (k >= 0) prev = k;
    if (cur && cur.spk === k) cur.e = (f + 1) / FPS;
    else { cur = { spk: k, s: f / FPS, e: (f + 1) / FPS }; raw.push(cur); }
  }
  let out = [];
  for (const t of raw.filter(t => t.spk >= 0)) { const p = out[out.length - 1]; if (p && p.spk === t.spk && t.s - p.e < 0.5) p.e = t.e; else out.push({ ...t }); }
  out = out.filter((t, i) => t.e - t.s >= 0.4 || out.length < 2 || (i > 0 && out[i - 1].spk === t.spk));
  const merged = [];
  for (const t of out) { const p = merged[merged.length - 1]; if (p && p.spk === t.spk && t.s - p.e < 0.8) p.e = t.e; else merged.push(t); }
  const used = new Set(merged.map(t => t.spk));
  return { turns: merged, speakers: used.size };
}
// speech the speaker separation missed (a quiet far side, a voice it was unsure of) is still written,
// under the speaker closest in time — no words are lost
function fillGaps(pcm, parts, turns) {
  const extra = [];
  for (const g of plan(pcm)) {
    let cov = 0; for (const p of parts) cov += Math.max(0, Math.min(p.e, g.e) - Math.max(p.s, g.s));
    if (cov >= 0.5 * (g.e - g.s)) continue;
    let best = null, d = Infinity;
    for (const t of turns) { const dd = Math.max(0, t.s * SR - g.e, g.s - t.e * SR); if (dd < d) { d = dd; best = t; } }
    // only the part of the gap that no line covers
    let s = g.s, e = g.e;
    for (const p of parts) { if (p.s <= s && p.e > s) s = p.e; if (p.s < e && p.e >= e) e = p.s; }
    if (e - s >= 0.6 * SR) extra.push({ s, e, spk: 'd' + (best ? best.spk : 0) });
  }
  return extra.length ? [...parts, ...extra].sort((a, b) => a.s - b.s) : parts;
}
// the speaker turns become the lines: a long turn is cut at a pause, a turn is never mixed with another
function partsFromTurns(pcm, turns) {
  const E = energies(pcm), thr = threshold(E.filter((_, i) => i % 5 === 0));
  const T = [];
  for (const t of turns) { const p = T[T.length - 1]; if (p && p.spk === t.spk && t.s - p.e < 1 && t.e - p.s <= MAX_CHUNK) p.e = t.e; else T.push({ ...t }); }
  const out = [];
  for (const t of T) {
    const a = Math.max(0, Math.floor(t.s * FPS) - 3), b = Math.min(E.length, Math.ceil(t.e * FPS) + 3);
    let s0 = a;
    while (s0 < b) {
      let e0 = findCut(E, s0, b, thr, true); if (e0 <= s0) e0 = b;
      const sp = speech(E, s0, e0, thr * 0.8);
      if (sp) out.push({ s: sp[0] * F, e: sp[1] * F, spk: 'd' + t.spk });
      s0 = e0;
    }
  }
  return out;
}
const HALLU = '(?:תודה (?:רבה )?(?:שצפיתם|על הצפייה|שהאזנתם|על ההאזנה)|(?:אל תשכחו )?(?:להירשם|הירשמו) (?:ל|א)ערוץ[^.!?]*|כתוביות(?: ותרגום)?(?: על ידי| ע"י| :|:)[^.!?]*|תורגם (?:על ידי|ע"י)[^.!?]*|תרגום:[^.!?]*|thanks? (?:you )?for watching|subtitles? by[^.!?]*|subscribe to (?:the|my|our) channel|amara\\.org[^.!?]*|transcribed by[^.!?]*)[.!?…]*';
const HALLU_ALL = new RegExp('^[\\s.,!?…-]*' + HALLU + '[\\s.,!?…-]*$', 'i');
const HALLU_END = new RegExp('[\\s.,]+' + HALLU + '[\\s.!?…]*$', 'i');
// what the engine wrote: loops of the same words (a known Whisper habit) are cut down
function clean(t, kind) {
  t = String(t || '').replace(/\s+/g, ' ').trim();
  for (let k = 0; k < 3; k++) t = t.replace(/(\S+(?:\s+\S+){0,6}?)(?:[\s,.]+\1){3,}/g, '$1');
  if (kind === 'dictation') t = t.replace(/(^|\s)(אה+|אממ+|אמ+|אהה+)(?=[\s,.]|$)/g, '$1').replace(/\s{2,}/g, ' ').trim();
  // 6.1: sentences Whisper is known to invent on noise, music or silence (it learned them from subtitle files).
  // They are removed when they are the whole piece or are tacked on its end; real speech around them stays.
  t = t.replace(HALLU_END, '').trim();
  if (HALLU_ALL.test(t)) return '';
  return /^[\s.,!?…-]*$/.test(t) ? '' : t;
}

/* ---------------- the engine (siman-asr-worker.js): runs in the browser, on this device ---------------- */
/* 6.10.10: עד שני מנועים במקביל במחשב חזק. כשקובץ מתומלל ברקע והקלטה צריכה מנוע אחר (או להפך),
   כל אחד מקבל עובד משלו במקום להחליף מודל הלוך ושוב. בטלפון או במחשב חלש נשאר מנוע אחד, כדי לא למלא את הזיכרון.
   עובד נוסף שלא היה בשימוש דקה נסגר. הראשון נשאר תמיד (הוא גם מחזיק את זיהוי הדוברים). */
const ASR = (() => {
  const lanes = []; let seq = 0, onProg = null, device = '', primary = null, sweepT = 0;
  const keyOf = spec => spec.key + '|' + (spec.model || '');
  const roomy = () => !/Android|iPhone|iPad|iPod|Mobile/i.test(navigator.userAgent) && (navigator.deviceMemory || 8) >= 8;
  function mk() {
    const L = { w: new Worker(new URL('siman-asr-worker.js', location.href), { type: 'module' }), key: '', ready: null, wait: new Map(), last: Date.now() };
    L.w.onmessage = e => {
      const d = e.data;
      if (d.type === 'progress') { if (onProg) onProg(d); return; }
      const p = L.wait.get(d.id); if (!p) return; L.wait.delete(d.id); L.last = Date.now();
      if (d.error) p.rej(new Error(d.error)); else p.res(d);
    };
    L.w.onerror = e => { const err = new Error((e && e.message) || 'Worker failed'); drop(L, err); };
    lanes.push(L); return L;
  }
  function drop(L, err) {
    try { L.w.terminate(); } catch (_) {}
    const i = lanes.indexOf(L); if (i >= 0) lanes.splice(i, 1); if (primary === L) primary = lanes[0] || null;
    for (const p of L.wait.values()) p.rej(err || abortErr()); L.wait.clear();
  }
  // עובד נוסף שלא עבד דקה נסגר ומשחרר את הזיכרון
  function sweep() {
    clearTimeout(sweepT); if (lanes.length < 2) return;
    sweepT = setTimeout(() => { for (const L of lanes.slice(1)) if (!L.wait.size && Date.now() - L.last > 60000) drop(L); sweep(); }, 61000);
  }
  // איזה עובד מריץ את המנוע הזה: מי שכבר טען אותו; אחרת עובד פנוי (לא עבד ב-15 השניות האחרונות);
  // אחרת עובד שני, כשיש מקום ואף אחד מהם לא המנוע המדויק (הגדול); ואם אין - הראשון, שמחליף מודל (נכון, רק איטי)
  function lane(spec) {
    const k = keyOf(spec);
    let L = lanes.find(x => x.key === k);
    if (L) return L;
    if (!lanes.length) return mk();
    L = lanes.find(x => !x.wait.size && Date.now() - x.last > 15000);
    if (L) return L;
    if (lanes.length < 2 && roomy() && spec.key !== 'acc' && !lanes.some(x => /^acc\|/.test(x.key))) { const n = mk(); sweep(); return n; }
    return lanes[0];
  }
  const ask = (L, msg, tr) => new Promise((res, rej) => { const id = ++seq; L.last = Date.now(); L.wait.set(id, { res, rej }); L.w.postMessage(Object.assign({ id }, msg), tr || []); });
  const first = () => lanes[0] || mk();
  return {
    get device() { return device; },
    get engine() { return primary ? primary.key : ''; },
    // spec: { key: 'he' | 'multi' | 'acc', model } (see engineFor)
    load(spec, progress) {
      const k = keyOf(spec), L = lane(spec); onProg = progress || null; primary = L;
      if (L.ready && L.key === k) return L.ready;
      L.key = k;
      L.ready = ask(L, { type: 'load', engine: spec.key, model: spec.model || '' }).then(d => { device = d.device; return d; }, e => { L.ready = null; L.key = ''; throw e; });
      return L.ready;
    },
    // 6.10.9: המנוע נמסר בכל קריאה (spec), כדי שקובץ ברקע לא יעבור למנוע של הקלטה שהתחילה באמצע
    text(pcm, lang, spec) {
      const L = spec ? lane(spec) : (primary || first());
      if (spec && L.key !== keyOf(spec)) { L.key = keyOf(spec); L.ready = null; }
      const [key, model] = (spec ? keyOf(spec) : L.key).split('|');
      return ask(L, { type: 'run', audio: pcm, lang: lang || 'he', engine: key || undefined, model: model || undefined }, [pcm.buffer]);
    },
    // זיהוי הדוברים שומר מצב בעובד, ולכן תמיד בעובד הראשון
    call: (msg, tr) => ask(first(), msg, tr),
    dzLoad(progress) { onProg = progress || null; return ask(first(), { type: 'dz-load' }); },
    // 6.10.13: רק כשהעובד עוד חי (אם נסגר, המצב נעלם איתו; לא פותחים עובד חדש בשביל זה)
    dzFree() { if (lanes[0]) ask(lanes[0], { type: 'dz-free' }).catch(() => {}); },
    // 6.10.11: keep = המנוע של הקלטה שרצה עכשיו: העובד שלו לא נסגר
    stop(keep) { clearTimeout(sweepT); const kk = keep ? keyOf(keep) : null; for (const L of lanes.slice()) if (L.key !== kk) drop(L); primary = lanes[0] || null; },
  };
})();
async function cached(u) { try { const c = await caches.open('transformers-cache'); return !!(await c.match(u) || await c.match(u.replace('https://huggingface.co/', VOICE_URL + 'hf/'))); } catch (_) { return false; } }
const engineCached = spec => cached(spec.probe);
// the accurate engine: siman-models.json, written to the repo by the GitHub workflow that converted it
let ACC;
async function accInfo() {
  if (ACC !== undefined) return ACC;
  try { const r = await fetch('./siman-models.json', { cache: 'no-store' }); ACC = r.ok ? ((await r.json()).accurate || null) : null; } catch (_) { ACC = null; }
  return ACC;
}
let GPU;
async function gpuInfo() {
  if (GPU !== undefined) return GPU;
  try { const a = navigator.gpu && await navigator.gpu.requestAdapter(); GPU = a ? { f16: a.features.has('shader-f16') } : null; } catch (_) { GPU = null; }
  return GPU;
}
// which engine runs: the accurate one when asked for, installed and possible here; otherwise the fast one
async function engineFor(lang, quality) {
  let why = '';
  if (quality === 'accurate') {
    const acc = await accInfo(), gpu = await gpuInfo();
    if (acc && acc.id && gpu) {
      const v = gpu.f16 ? 'fp16' : 'q4';
      return { key: 'acc', model: acc.id, mb: (acc.mb && acc.mb[v]) || 1600, probe: `https://huggingface.co/${acc.id}/resolve/main/onnx/encoder_model_${v}.onnx`, label: 'מדויק' };
    }
    why = !acc ? 'המנוע המדויק עוד לא הותקן בסימן, תומלל במנוע המהיר' : 'המנוע המדויק צריך מחשב עם כרטיס מסך (WebGPU), תומלל במנוע המהיר';
  }
  const k = (lang || 'he') === 'he' ? 'he' : 'multi';
  return { key: k, mb: ENGINES[k].mb, probe: ENGINES[k].probe, label: 'מהיר', why };
}
// enough free space on the device for a download? (and the browser is asked to keep the engines)
async function roomFor(mbNeed) {
  try {
    const e = navigator.storage && navigator.storage.estimate && await navigator.storage.estimate();
    if (e && e.quota) {
      const free = (e.quota - (e.usage || 0)) / 1048576;
      if (free < mbNeed * 1.15) throw Object.assign(new Error(`אין מספיק מקום פנוי במכשיר להורדת מנוע התמלול: צריך עוד כ-${Math.ceil(mbNeed * 1.15 - free)}MB. אפשר לפנות מקום (תמונות, סרטונים, אפליקציות) ולנסות שוב.`), { space: true });
    }
  } catch (err) { if (err.space) throw err; }
}
async function keepEngines() { try { if (navigator.storage && navigator.storage.persist && !(await navigator.storage.persisted())) await navigator.storage.persist(); } catch (_) {} }
const mb = b => (b / 1048576).toFixed(b > 104857600 ? 0 : 1) + 'MB';
function progressSum(files) { let l = 0, t = 0; for (const k in files) { const f = files[k]; if (f.total) { t += f.total; l += f.done ? f.total : (f.loaded || 0); } } return { l, t }; }

/* ---------------- state ---------------- */
const JOB = { busy: false, queue: [], ctl: null, id: '', gone: '' };
// 6.10.11: תמליל שנמחק בזמן שהוא בתמלול או בתור: יוצא מהתור, והעבודה עליו נעצרת ולא שומרת אותו שוב
function jobDrop(id) {
  for (let i = JOB.queue.length; i--;) if (JOB.queue[i].opts && JOB.queue[i].opts.id === id) JOB.queue.splice(i, 1);
  if (id && JOB.id === id) { JOB.gone = id; if (JOB.ctl) JOB.ctl.abort(); }
}
let V = null;              // the open transcript
let audioEl = null, audioUrl = '';
let saveT = 0;
const prefs = Object.assign({ kind: 'lesson', lang: 'he', spk: 'auto', quality: 'fast' }, rd(PREF_KEY, {}));
const save = (now) => { if (!V) return; clearTimeout(saveT); const v = V; const go = () => { if (V && V !== v && V.id === v.id) return; v.updated = Date.now(); DB.put(stripForDb(v)).catch(e => console.error(e)); }; if (now) go(); else saveT = setTimeout(go, 700); };
const stripForDb = v => { const o = Object.assign({}, v); delete o.blob; return o; };

/* ---------------- styles ---------------- */
const CSS = `
#vx{position:fixed;inset:0;z-index:940;display:flex;flex-direction:column;background:var(--desk,#E2E7EE);color:var(--ink,#16213A);direction:rtl;font:15px/1.55 "SF-rubik","Rubik","Segoe UI",Arial,sans-serif;padding-top:env(safe-area-inset-top,0px);padding-bottom:env(safe-area-inset-bottom,0px)}
#vx *{box-sizing:border-box}
#vx button{font:inherit;color:inherit;cursor:pointer}
#vx svg{width:20px;height:20px;fill:none;stroke:currentColor;stroke-width:1.8;stroke-linecap:round;stroke-linejoin:round;flex:none}
#vx[hidden],#vx [hidden]{display:none!important}
#vx .vx-hero .swipe{display:block;width:min(300px,70%);height:20px;margin:-6px 0 10px}
#vx :focus-visible{outline:3px solid var(--marker,#FFD43B);outline-offset:2px}
.vx-top{display:flex;align-items:center;gap:10px;padding:8px 14px;background:var(--navy,#16213A);color:#fff;min-height:54px}
.vx-back{display:flex;align-items:center;gap:4px;background:none;border:0;padding:8px 6px;border-radius:8px;color:#DCE3EF!important}
.vx-back:hover{background:rgba(255,255,255,.08)}
.vx-brand{font-size:19px;font-weight:700;background:linear-gradient(transparent 60%,var(--marker,#FFD43B) 60%,var(--marker,#FFD43B) 90%,transparent 90%);color:#fff;padding:0 3px}
.vx-brand i{font-style:normal;color:#16213A}
.vx-nav{display:flex;gap:4px;margin-inline-start:auto}
.vx-nav button{background:none;border:1px solid transparent;color:#DCE3EF!important;border-radius:999px;padding:6px 14px}
.vx-nav button[aria-current=true]{border-color:rgba(255,255,255,.35);color:#fff!important;background:rgba(255,255,255,.08)}
.vx-nav small{opacity:.7;margin-inline-start:4px}
.vx-main{flex:1;overflow:auto;position:relative}
.vx-screen{display:none}.vx-screen.on{display:block}
.vx-wrap{max-width:980px;margin:0 auto;padding:28px 20px 60px}
/* start */
.vx-hero h1{font-size:clamp(28px,5vw,44px);line-height:1.1;margin:6px 0 4px;letter-spacing:-.01em}
.vx-hero .swipe{display:block;width:min(300px,70%);height:20px;margin:-6px 0 10px}
.vx-hero p{color:var(--muted,#5D6982);max-width:60ch;margin:0 0 22px;font-size:16px}
.vx-tiles{display:grid;grid-template-columns:repeat(3,1fr);gap:12px;margin-bottom:22px}
.vx-tile{display:flex;flex-direction:column;align-items:flex-start;gap:6px;text-align:start;background:var(--bar,#fff);border:1px solid var(--line,#D4DBE5);border-radius:14px;padding:16px;min-height:118px;transition:border-color .15s,transform .15s}
.vx-tile:hover{border-color:var(--ink,#16213A);transform:translateY(-1px)}
.vx-tile svg{width:28px;height:28px}
.vx-tile div{display:flex;flex-direction:column;gap:3px}
.vx-tile b{font-size:16.5px}
.vx-tile span{color:var(--muted,#5D6982);font-size:13.5px}
.vx-tile.main{background:var(--navy,#16213A);color:#fff!important;border-color:var(--navy,#16213A)}
.vx-tile.main span{color:#C7D0E0}
.vx-tile.main svg{color:var(--marker,#FFD43B)}
.vx-set{background:var(--bar,#fff);border:1px solid var(--line,#D4DBE5);border-radius:14px;padding:16px;display:grid;gap:14px}
.vx-row{display:flex;flex-wrap:wrap;align-items:center;gap:8px 14px}
.vx-row>label,.vx-lbl{font-weight:600;min-width:8.5em}
.vx-seg{display:flex;flex-wrap:wrap;gap:6px}
.vx-seg button{border:1px solid var(--line,#D4DBE5);background:none;border-radius:999px;padding:6px 13px;font-size:14px}
.vx-seg button[aria-pressed=true]{background:var(--ink,#16213A);color:var(--bar,#fff)!important;border-color:var(--ink,#16213A)}
.vx-set select,.vx-set input[type=text]{font:inherit;color:inherit;background:var(--desk,#E2E7EE);border:1px solid var(--line,#D4DBE5);border-radius:9px;padding:7px 10px;min-width:12em;flex:1;max-width:520px}
.vx-hint{color:var(--muted,#5D6982);font-size:13px}
.vx-ok{display:flex;gap:9px;align-items:flex-start;font-size:13.5px;color:var(--muted,#5D6982)}
.vx-ok input{margin-top:4px;width:17px;height:17px;flex:none}
.vx-recent h2,.vx-lib h2{font-size:17px;margin:28px 0 10px}
.vx-items{display:grid;gap:8px}
.vx-item{display:flex;align-items:center;gap:12px;background:var(--bar,#fff);border:1px solid var(--line,#D4DBE5);border-radius:12px;padding:11px 14px;text-align:start;width:100%}
.vx-item:hover{border-color:var(--ink,#16213A)}
.vx-item .k{width:34px;height:34px;border-radius:50%;display:grid;place-items:center;background:var(--desk,#E2E7EE);flex:none}
.vx-item .t{flex:1;min-width:0}
.vx-item .t b{display:block;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.vx-item .t span{color:var(--muted,#5D6982);font-size:13px}
.vx-item .x{background:none;border:0;padding:6px;border-radius:8px;color:var(--muted,#5D6982)!important}
.vx-item .x:hover{color:#C2362B!important;background:var(--desk,#E2E7EE)}
.vx-empty{color:var(--muted,#5D6982);padding:18px 0}
/* work */
.vx-work{max-width:560px;margin:8vh auto 0;padding:0 20px;text-align:center}
.vx-work h2{font-size:22px;margin:0 0 4px}
.vx-work .f{color:var(--muted,#5D6982);direction:ltr;unicode-bidi:plaintext;word-break:break-all}
.vx-steps{list-style:none;padding:0;margin:26px 0;text-align:start;display:grid;gap:10px}
.vx-steps li{display:flex;align-items:center;gap:12px;padding:12px 14px;background:var(--bar,#fff);border:1px solid var(--line,#D4DBE5);border-radius:12px;color:var(--muted,#5D6982)}
.vx-steps li i{width:22px;height:22px;border-radius:50%;border:2px solid var(--line,#D4DBE5);flex:none;display:grid;place-items:center;font-style:normal;font-size:12px}
.vx-steps li.now{color:var(--ink,#16213A);border-color:var(--ink,#16213A)}
.vx-steps li.now i{border-color:var(--ink,#16213A);border-top-color:transparent;animation:vxspin .9s linear infinite}
.vx-steps li.done{color:var(--ink,#16213A)}
.vx-steps li.done i{background:var(--marker,#FFD43B);border-color:var(--marker,#FFD43B);color:#16213A}
.vx-steps li.done i::after{content:"✓"}
.vx-steps li small{margin-inline-start:auto;font-variant-numeric:tabular-nums}
@keyframes vxspin{to{transform:rotate(360deg)}}
.vx-bar{height:6px;background:var(--line,#D4DBE5);border-radius:6px;overflow:hidden;margin-top:6px;flex-basis:100%}
.vx-bar b{display:block;height:100%;width:0;background:var(--marker,#FFD43B);transition:width .2s}
.vx-btn{display:inline-flex;align-items:center;gap:7px;border:1px solid var(--line,#D4DBE5);background:var(--bar,#fff);border-radius:999px;padding:8px 16px;font-size:14.5px}
.vx-btn:hover{border-color:var(--ink,#16213A)}
.vx-btn.pri{background:var(--ink,#16213A);color:var(--bar,#fff)!important;border-color:var(--ink,#16213A)}
.vx-btn.sm{padding:5px 11px;font-size:13.5px}
.vx-btn:disabled{opacity:.5;cursor:default}
/* record */
.vx-rec{max-width:620px;margin:6vh auto 0;padding:0 20px;text-align:center}
.vx-rec .tm{font-size:clamp(48px,12vw,84px);font-weight:700;font-variant-numeric:tabular-nums;letter-spacing:-.02em;direction:ltr}
.vx-rec .st{color:var(--muted,#5D6982);min-height:1.6em}
.vx-rec canvas{width:100%;height:90px;display:block;margin:16px 0}
.vx-rec .ctl{display:flex;justify-content:center;gap:14px;align-items:center}
.vx-rec .big{width:76px;height:76px;border-radius:50%;border:0;background:#C2362B;color:#fff!important;display:grid;place-items:center;box-shadow:0 0 0 6px rgba(194,54,43,.18)}
#vx .vx-rec .big svg{width:34px;height:34px}
.vx-rec .big.go{background:var(--navy,#16213A);box-shadow:0 0 0 6px rgba(22,33,58,.15)}
.vx-live{margin-top:22px;text-align:start;background:var(--bar,#fff);border:1px solid var(--line,#D4DBE5);border-radius:12px;padding:12px 14px;min-height:80px;max-height:30vh;overflow:auto;font-size:16px}
.vx-live:empty::before{content:attr(data-empty);color:var(--muted,#5D6982);font-size:14px}
.vx-live .int{color:var(--muted,#5D6982)}
/* document */
.vx-doc{display:grid;grid-template-columns:minmax(0,1fr) 360px;gap:0;min-height:100%}
.vx-tr{padding:20px 26px 140px;min-width:0}
.vx-side{border-inline-start:1px solid var(--line,#D4DBE5);background:var(--bar,#fff);padding:18px 18px 140px;overflow:auto;max-height:calc(100vh - 54px);min-height:calc(100vh - 54px);position:sticky;top:0}
.vx-head{display:flex;flex-wrap:wrap;align-items:flex-start;gap:10px;margin-bottom:12px}
.vx-title{font-size:clamp(21px,3vw,28px);font-weight:700;line-height:1.2;margin:0;flex:1;min-width:12em;outline:none;border-radius:6px;padding:2px 4px;margin-inline-start:-4px}
.vx-title:focus{background:var(--bar,#fff)}
.vx-meta{color:var(--muted,#5D6982);font-size:13.5px;flex-basis:100%;display:flex;flex-wrap:wrap;gap:4px 14px}
.vx-tools{display:flex;flex-wrap:wrap;gap:6px;align-items:center;margin:8px 0 14px;position:sticky;top:0;z-index:3;background:var(--desk,#E2E7EE);padding:8px 0}
.vx-find{display:flex;align-items:center;gap:6px;background:var(--bar,#fff);border:1px solid var(--line,#D4DBE5);border-radius:999px;padding:3px 12px;flex:1;min-width:150px;max-width:300px}
.vx-find input{border:0;background:none;font:inherit;color:inherit;outline:none;width:100%;padding:4px 0}
.vx-find small{color:var(--muted,#5D6982);white-space:nowrap}
.vx-spk{display:flex;flex-wrap:wrap;gap:6px;margin-bottom:14px}
.vx-chip{display:inline-flex;align-items:center;gap:7px;border:1px solid var(--line,#D4DBE5);background:var(--bar,#fff);border-radius:999px;padding:4px 12px 4px 10px;font-size:14px}
.vx-chip i{width:11px;height:11px;border-radius:50%;flex:none}
.vx-chip small{color:var(--muted,#5D6982)}
.vx-lines{display:grid;gap:2px}
.vx-ln{display:grid;grid-template-columns:auto 1fr;gap:4px 12px;padding:9px 10px;border-radius:10px;position:relative}
.vx-ln:hover{background:rgba(127,127,127,.06)}
.vx-ln .who{display:flex;align-items:center;gap:6px;grid-column:1/-1;font-size:13.5px}
.vx-ln .who button{background:none;border:0;padding:0;font-weight:700}
.vx-ln .who .tm{color:var(--muted,#5D6982);font-variant-numeric:tabular-nums;direction:ltr;font-weight:400}
.vx-ln .who .tm:hover{text-decoration:underline}
.vx-ln .vx-sb{grid-row:2;width:3px;border-radius:3px;align-self:stretch}
.vx-ln .vx-tx{grid-row:2;font-size:16.5px;line-height:1.75;outline:none;border-radius:6px;white-space:pre-wrap;overflow-wrap:anywhere;unicode-bidi:plaintext;text-align:start}
.vx-ln .vx-tx:focus{background:var(--bar,#fff);box-shadow:0 0 0 1px var(--line,#D4DBE5)}
.vx-ln .trl{grid-row:3;grid-column:2;color:var(--muted,#5D6982);font-size:15px;unicode-bidi:plaintext;text-align:start}
.vx-ln.on .vx-tx{background:linear-gradient(transparent 58%,rgba(255,212,59,.55) 58%,rgba(255,212,59,.55) 92%,transparent 92%)}
.vx-ln .vx-tx .w.on{background:var(--marker,#FFD43B);color:#16213A;border-radius:3px}
.vx-ln .vx-tx mark{background:var(--marker,#FFD43B);color:#16213A;border-radius:3px}
.vx-ln .vx-tx mark.cur{outline:2px solid var(--ink,#16213A)}
.vx-ln.uncertain .vx-tx{}
.vx-u{border-bottom:2px dotted #C2410C}
/* 6.0 */
.vx-ln .vx-tx .w{border-radius:3px;transition:background-color .12s}
.vx-ln .who .st{margin-inline-start:auto;color:var(--line,#C9D1DE)!important;font-size:15px;line-height:1;padding:2px 4px!important;opacity:0;transition:opacity .15s}
.vx-ln:hover .who .st,.vx-ln .who .st:focus-visible,.vx-ln.starred .who .st{opacity:1}
.vx-ln.starred .who .st{color:#E0A100!important}
.vx-ln.starred{background:rgba(255,212,59,.13)}
.vx-ln.flash{animation:vxflash 1.2s ease}
@keyframes vxflash{0%,40%{background:rgba(255,212,59,.55)}100%{background:transparent}}
@media (hover:none){.vx-ln .who .st{opacity:.55}}
.vx-starnav{color:#8A6A00!important;font-weight:700}
.vx-recstar{margin:4px auto 10px;display:inline-flex;gap:4px;font-weight:700;border-color:#E0A100!important}
.vx-chk{display:flex;gap:6px;align-items:center;font-size:13.5px;padding:4px 2px}
.vx-dict{display:flex;flex-wrap:wrap;gap:4px;max-width:300px;padding:2px 0 6px}
.vx-dict span{display:inline-flex;align-items:center;gap:2px;background:var(--desk,#E2E7EE);border-radius:999px;padding:1px 4px 1px 9px;font-size:13px}
.vx-dict span button{padding:0 6px!important;width:auto!important;min-height:0!important}
.vx-chap{margin:0;padding:0;list-style:none;display:grid;gap:2px}
.vx-chap li{display:grid}
.vx-chap button{display:flex;gap:9px;align-items:baseline;background:none;border:0;padding:5px 4px;border-radius:8px;text-align:start;font:inherit;color:inherit;cursor:pointer}
.vx-chap button:hover{background:var(--desk,#E2E7EE)}
.vx-chap b{font-variant-numeric:tabular-nums;color:var(--blue,#2E58CC);font-size:13px;flex:none}
.vx-chap small{color:var(--muted,#5D6982);padding-inline-start:52px;margin-top:-3px;font-size:13px}
.vx-cards{display:grid;gap:8px}
.vx-fc{display:grid;gap:6px;text-align:start;font:inherit;color:inherit;background:var(--bar,#fff);border:1px solid var(--line,#D4DBE5);border-radius:12px;padding:10px 12px;cursor:pointer;box-shadow:0 1px 0 var(--line,#D4DBE5)}
.vx-fc .q{font-weight:700;unicode-bidi:plaintext}
.vx-fc .a{display:none;color:var(--ink,#16213A);border-top:1px dashed var(--line,#D4DBE5);padding-top:6px;unicode-bidi:plaintext}
.vx-fc[aria-expanded=true] .a{display:block}
.vx-fc .a i{font-style:normal;color:var(--blue,#2E58CC);font-size:12.5px;text-decoration:underline}
/* 6.7: a quiz from the recording, and course folders in the library */
.vx-qz-h{font-size:13px;color:var(--muted,#5D6982);font-weight:600}.vx-qz-h b{color:var(--ink,#16213A)}
.vx-qz{border:1px solid var(--line,#D4DBE5);border-radius:12px;padding:10px 12px;display:grid;gap:6px;background:var(--bar,#fff)}
.vx-qz .q{margin:0;font-weight:700;unicode-bidi:plaintext}
.vx-qz button.o{text-align:start;font:inherit;font-size:14px;color:inherit;background:none;border:1px solid var(--line,#D4DBE5);border-radius:9px;padding:7px 10px;cursor:pointer;unicode-bidi:plaintext}
.vx-qz button.o:not(:disabled):hover{border-color:var(--ink,#16213A)}
.vx-qz button.o.right{background:rgba(31,157,85,.16);border-color:#1F9D55;font-weight:700}
.vx-qz button.o.wrong{background:rgba(194,54,43,.13);border-color:#C2362B;text-decoration:line-through}
.vx-qz button.o:disabled{cursor:default;opacity:1;color:inherit}
.vx-qz .why{margin:0;font-size:13.5px;color:var(--muted,#5D6982);unicode-bidi:plaintext}
.vx-qz .why button{background:none;border:0;padding:0;font:inherit;color:var(--blue,#2E58CC);text-decoration:underline;cursor:pointer}
.vx-fold{display:flex;flex-wrap:wrap;gap:6px;margin:0 0 12px}
.vx-fold button{font:inherit;font-size:13.5px;border:1px solid var(--line,#D4DBE5);background:var(--bar,#fff);color:inherit;border-radius:999px;padding:5px 12px;cursor:pointer}
.vx-fold button[aria-pressed=true]{background:var(--ink,#16213A);color:#fff!important;border-color:var(--ink,#16213A);font-weight:700}
.vx-fold button.add{border-style:dashed}
.vx-fcard{border:1px solid var(--line,#D4DBE5);border-radius:14px;padding:12px 14px;margin:0 0 14px;background:var(--bar,#fff);display:grid;gap:10px}
.vx-fcard .hd{display:flex;align-items:center;gap:8px;flex-wrap:wrap}
.vx-fcard .hd b{font-size:16px}.vx-fcard .hd span{color:var(--muted,#5D6982);font-size:13px}
.vx-fcard .hd .sp{flex:1}
.vx-fcard .ask{display:flex;gap:8px}
.vx-fcard .ask input{flex:1;font:inherit;border:1px solid var(--line,#D4DBE5);border-radius:10px;padding:7px 10px;background:var(--paper,#fff);color:inherit}
.vx-fcard .out{display:grid;gap:8px}
.vx-fcard .out p{margin:0;unicode-bidi:plaintext}
.vx-fcard .src{background:none;border:0;padding:0;font:inherit;font-size:12.5px;color:var(--blue,#2E58CC);text-decoration:underline;cursor:pointer}
.vx-item .fo{background:none;border:0;padding:6px;cursor:pointer;color:var(--muted,#5D6982);border-radius:8px}
.vx-item .fo:hover{background:var(--desk,#E2E7EE)}
.vx-item .fo svg{width:18px;height:18px}
.vx-item .tg{font-size:11.5px;background:var(--desk,#E2E7EE);border-radius:999px;padding:1px 8px;margin-inline-start:6px;font-weight:600}
.vx-player .skp[aria-pressed=true],.vx-player .fol[aria-pressed=true]{background:rgba(255,255,255,.16)}
@media (max-width:560px){.vx-player .skp{font-size:12px;padding:4px 6px}}
/* side */
.vx-tabs{display:flex;gap:4px;margin-bottom:14px;border-bottom:1px solid var(--line,#D4DBE5)}
.vx-tabs button{background:none;border:0;border-bottom:3px solid transparent;padding:8px 10px;font-weight:600;color:var(--muted,#5D6982)!important}
.vx-tabs button[aria-selected=true]{color:var(--ink,#16213A)!important;border-bottom-color:var(--marker,#FFD43B)}
.vx-pane{display:none}.vx-pane.on{display:block}
.vx-card{margin-bottom:18px}
.vx-card h3{font-size:14.5px;margin:0 0 6px;display:flex;align-items:center;gap:6px}
.vx-card p{margin:0}
.vx-card ul{margin:0;padding:0 18px 0 0}
.vx-card li{margin:3px 0}
.vx-task{display:flex;gap:9px;align-items:flex-start;padding:7px 0;border-bottom:1px solid var(--line,#D4DBE5)}
.vx-task:last-child{border-bottom:0}
.vx-task input{margin-top:5px;width:16px;height:16px;flex:none}
.vx-task .d{flex:1}
.vx-task .d small{display:block;color:var(--muted,#5D6982)}
.vx-task.done .d>span{text-decoration:line-through;color:var(--muted,#5D6982)}
.vx-ic{background:none;border:0;padding:4px;border-radius:7px;color:var(--muted,#5D6982)!important}
.vx-ic:hover{background:var(--desk,#E2E7EE);color:var(--ink,#16213A)!important}
.vx-msg{background:var(--desk,#E2E7EE);border-radius:12px;padding:10px 12px;white-space:pre-wrap;unicode-bidi:plaintext;font-size:14.5px}
.vx-acts{display:flex;flex-wrap:wrap;gap:6px;margin-top:8px}
.vx-wait{display:flex;gap:10px;align-items:center;color:var(--muted,#5D6982);padding:14px 0}
.vx-wait i{width:18px;height:18px;border-radius:50%;border:2px solid var(--line,#D4DBE5);border-top-color:var(--ink,#16213A);animation:vxspin .9s linear infinite}
.vx-chat{display:grid;gap:10px;margin-bottom:12px}
.vx-q{justify-self:start;background:var(--ink,#16213A);color:var(--bar,#fff);border-radius:14px 14px 4px 14px;padding:8px 12px;max-width:90%;unicode-bidi:plaintext}
.vx-a{background:var(--desk,#E2E7EE);border-radius:14px 14px 14px 4px;padding:9px 12px;white-space:pre-wrap;unicode-bidi:plaintext}
.vx-a a{color:var(--blue,#2E58CC);cursor:pointer;direction:ltr;unicode-bidi:isolate}
.vx-ask{display:flex;gap:6px}
.vx-ask textarea{flex:1;font:inherit;color:inherit;background:var(--desk,#E2E7EE);border:1px solid var(--line,#D4DBE5);border-radius:12px;padding:8px 10px;resize:none;min-height:44px;max-height:140px}
.vx-sugg{display:flex;flex-wrap:wrap;gap:6px;margin-bottom:10px}
/* player */
.vx-player{position:fixed;inset-inline:0;bottom:0;z-index:5;background:var(--navy,#16213A);color:#fff;padding:8px 16px calc(8px + env(safe-area-inset-bottom,0px));padding-inline-end:84px;display:grid;grid-template-columns:auto 1fr auto;gap:6px 14px;align-items:center}
.vx-player button{background:none;border:0;color:#fff!important;border-radius:999px;padding:6px;display:grid;place-items:center}
.vx-player button:hover{background:rgba(255,255,255,.1)}
.vx-player .pp{width:46px;height:46px;background:var(--marker,#FFD43B)!important;color:#16213A!important}
.vx-player .pp svg{width:22px;height:22px}
.vx-pl-ctl{display:flex;align-items:center;gap:2px}
.vx-pl-line{min-width:0}
.vx-pl-line canvas{width:100%;height:30px;display:block;cursor:pointer;touch-action:none}
.vx-pl-time{display:flex;justify-content:space-between;font-size:12px;color:#C7D0E0;font-variant-numeric:tabular-nums;direction:ltr}
.vx-pl-end{display:flex;align-items:center;gap:4px}
.vx-pl-end .spd{font-size:13px;font-weight:700;min-width:44px;border:1px solid rgba(255,255,255,.3)!important}
.vx-pl-end .fol[aria-pressed=false]{opacity:.5}
.vx-noaudio{position:fixed;inset-inline:0;bottom:0;padding:10px 16px;background:var(--bar,#fff);border-top:1px solid var(--line,#D4DBE5);color:var(--muted,#5D6982);font-size:13.5px;text-align:center}
/* menus, sheets */
.vx-menu{position:fixed;z-index:960;background:var(--bar,#fff);color:var(--ink,#16213A);border:1px solid var(--line,#D4DBE5);border-radius:12px;box-shadow:0 18px 40px -12px rgba(22,33,58,.45);padding:6px;min-width:220px;max-height:70vh;overflow:auto}
.vx-menu button{display:flex;align-items:center;gap:9px;width:100%;text-align:start;background:none;border:0;border-radius:8px;padding:9px 10px;font-size:14.5px}
.vx-menu button:hover{background:var(--desk,#E2E7EE)}
.vx-menu hr{border:0;border-top:1px solid var(--line,#D4DBE5);margin:4px 0}
.vx-menu input{font:inherit;color:inherit;width:100%;background:var(--desk,#E2E7EE);border:1px solid var(--line,#D4DBE5);border-radius:8px;padding:7px 9px;margin:4px 0 6px}
.vx-menu .cap{font-size:12.5px;color:var(--muted,#5D6982);padding:4px 10px 0}
dialog.vx-dlg{border:0;border-radius:16px;padding:0;max-width:520px;width:calc(100% - 32px);background:var(--bar,#fff);color:var(--ink,#16213A);direction:rtl}
dialog.vx-dlg::backdrop{background:rgba(13,20,36,.55)}
.vx-dlg .in{padding:22px}
.vx-dlg h2{margin:0 0 12px;font-size:20px}
.vx-dlg ol{padding:0 20px 0 0;margin:6px 0 14px}
.vx-dlg li{margin:6px 0}
.vx-dlg h3{font-size:15px;margin:14px 0 4px}
.vx-drop{position:fixed;inset:0;z-index:970;background:rgba(22,33,58,.7);color:#fff;display:none;place-items:center;font-size:24px;font-weight:700;pointer-events:none}
#vx.drag .vx-drop{display:grid}
.vx-mtabs{display:none}
.vx-priv{display:flex;gap:9px;align-items:flex-start;background:var(--bar,#fff);border:1px solid var(--line,#D4DBE5);border-inline-start:4px solid var(--marker,#FFD43B);border-radius:10px;padding:10px 14px;max-width:62ch;color:var(--ink,#16213A)!important;font-size:15px}
.vx-priv svg,.vx-hint svg.lk{width:18px;height:18px;margin-top:2px}
.vx-hint svg.lk{vertical-align:-3px;margin:0 0 0 3px}
.vx-good{color:#0F766E;font-weight:700}
.vx-wlive{text-align:start;margin:0 0 14px;max-height:34vh}
.vx-wlive p,.vx-live p{margin:0 0 6px;unicode-bidi:plaintext}
.vx-tech{margin-top:14px;text-align:start;font-size:13px;color:var(--muted,#5D6982)}
.vx-tech pre{white-space:pre-wrap;word-break:break-all;background:var(--bar,#fff);border:1px solid var(--line,#D4DBE5);border-radius:8px;padding:8px;font-size:12px;max-height:30vh;overflow:auto}
.vx-cloud{background:var(--desk,#E2E7EE);border-radius:12px;padding:12px 14px}
@media (max-width:860px){
  .vx-tiles{grid-template-columns:1fr}
  .vx-tile{min-height:0;flex-direction:row;align-items:center;gap:14px}
  .vx-tile div{display:flex;flex-direction:column}
  .vx-doc{display:block}
  .vx-tr{padding:12px 14px 150px}
  .vx-side{position:static;max-height:none;border:0;background:none;padding:12px 14px 150px;display:none}
  .vx-doc.side .vx-tr{display:none}.vx-doc.side .vx-side{display:block}
  .vx-mtabs{display:flex;gap:4px;position:sticky;top:0;z-index:4;background:var(--desk,#E2E7EE);padding:8px 14px 0;border-bottom:1px solid var(--line,#D4DBE5)}
  .vx-mtabs button{flex:1;background:none;border:0;border-bottom:3px solid transparent;padding:9px 4px;font-weight:600;color:var(--muted,#5D6982)!important}
  .vx-mtabs button[aria-selected=true]{color:var(--ink,#16213A)!important;border-bottom-color:var(--marker,#FFD43B)}
  .vx-tabs{display:none}
  .vx-tools{top:42px}
  .vx-row>label,.vx-lbl{min-width:0;flex-basis:100%}
  .vx-player{grid-template-columns:auto 1fr;padding-inline:10px}
  .vx-pl-end{grid-column:1/-1;justify-content:space-between}
  .vx-nav button{padding:6px 10px}
}
@media (prefers-reduced-motion:reduce){.vx-tile{transition:none}.vx-steps li.now i,.vx-wait i{animation:none}}
`;

/* ---------------- the shell ---------------- */
let root = null;
function ensure() {
  if (root) return root;
  const st = el('style'); st.id = 'vxCss'; st.textContent = CSS; document.head.append(st);
  root = el('div'); root.id = 'vx'; root.setAttribute('role', 'dialog'); root.setAttribute('aria-label', 'תמלול'); root.hidden = true;
  root.innerHTML = `
  <header class="vx-top">
    <button class="vx-back" data-a="close" title="חזרה לסימן">${ico.back}<span>סימן</span></button>
    <b class="vx-brand">תמלול</b>
    <nav class="vx-nav"><button data-v="new">חדש</button><button data-v="lib">הספרייה<small id="vxCnt"></small></button></nav>
  </header>
  <div class="vx-main" id="vxMain">
    <section class="vx-screen" id="vxNew"></section>
    <section class="vx-screen" id="vxWork"></section>
    <section class="vx-screen" id="vxRec"></section>
    <section class="vx-screen" id="vxDoc"></section>
    <section class="vx-screen" id="vxLib"></section>
  </div>
  <div class="vx-drop">משחררים כאן קובץ שמע או וידאו לתמלול</div>
  <input type="file" id="vxFile" accept="audio/*,video/*,.opus,.ogg,.oga,.m4a,.mp3,.wav,.aac,.flac,.amr,.3gp,.webm,.mp4,.mov,.caf,.wma" multiple hidden>`;
  document.body.append(root);
  root.addEventListener('click', e => {
    const b = e.target.closest('[data-a],[data-v]'); if (!b || !root.contains(b)) return;
    if (b.dataset.v) { show(b.dataset.v === 'lib' ? 'lib' : 'new'); return; }
    const a = b.dataset.a;
    if (a === 'close') close();
    else if (a === 'pick') pick();
    else if (a === 'rec') recReady();
    else if (a === 'wa') waHelp();
  });
  const fi = root.querySelector('#vxFile');
  fi.onchange = () => { const fs = [...fi.files]; fi.value = ''; fs.forEach(f => enqueue(f)); };
  // dropping a file on the transcription screen
  let dn = 0;
  root.addEventListener('dragenter', e => { if ([...(e.dataTransfer.types || [])].includes('Files')) { dn++; root.classList.add('drag'); } });
  root.addEventListener('dragleave', () => { if (--dn <= 0) { dn = 0; root.classList.remove('drag'); } });
  root.addEventListener('dragover', e => e.preventDefault());
  root.addEventListener('drop', e => {
    e.preventDefault(); e.stopPropagation(); e.stopImmediatePropagation(); dn = 0; root.classList.remove('drag');
    const fs = [...(e.dataTransfer.files || [])]; const media = fs.filter(isMedia);
    if (!media.length) { say('כאן מתמללים קובצי שמע ווידאו'); return; }
    media.forEach(f => enqueue(f));
  }, true);
  addEventListener('keydown', onKey);
  return root;
}
function show(name) {
  ensure();
  const map = { new: 'vxNew', work: 'vxWork', rec: 'vxRec', doc: 'vxDoc', lib: 'vxLib' };
  root.querySelectorAll('.vx-screen').forEach(s => s.classList.toggle('on', s.id === map[name]));
  root.querySelectorAll('.vx-nav button').forEach(b => b.setAttribute('aria-current', String((name === 'lib' && b.dataset.v === 'lib') || (name === 'new' && b.dataset.v === 'new'))));
  if (name !== 'doc') stopAudio();
  if (name === 'new') renderNew();
  if (name === 'lib') renderLib();
  root.querySelector('#vxMain').scrollTop = 0;
}
function open(screen) {
  if (typeof needReg === 'function' && needReg()) { try { showReg(); } catch (_) {} return false; }
  // put aside a moment ago (a recording running): it comes back as it was, not to a new screen
  if (parked && root && root.hidden && !screen) { unpark(); return true; }
  if (parked && root && root.hidden && (REC.mr && REC.mr.state !== 'inactive')) { unpark(); show('rec'); return true; }
  ensure(); root.hidden = false; document.body.style.overflow = 'hidden';
  show(screen || 'new'); refreshCount();
  return true;
}
/* 6.3: going to the home screen while recording or transcribing: the screen is put aside, the work goes on.
   A bar at the top of סימן shows it ("● מקליט 3:12 · חזרה") and brings this screen back as it was. */
let parked = false;
function park() {
  if (!root || root.hidden) return false;
  closeMenu(); if (audioEl && !audioEl.paused) audioEl.pause();
  root.hidden = true; document.body.style.overflow = ''; parked = true;
  try { dispatchEvent(new CustomEvent('siman:voice', { detail: 'park' })); } catch (_) {}
  return true;
}
function unpark() {
  if (!root) return false;
  root.hidden = false; document.body.style.overflow = 'hidden'; parked = false;
  try { dispatchEvent(new CustomEvent('siman:voice', { detail: 'unpark' })); } catch (_) {}
  return true;
}
function vstate() {
  const rec = !!(REC.mr && REC.mr.state !== 'inactive');
  return { open: !!root && !root.hidden, parked: parked && !!root && root.hidden, rec, paused: rec && REC.mr.state === 'paused',
    recT: rec ? (REC.acc + (REC.mr.state === 'recording' ? Date.now() - REC.t0 : 0)) / 1000 : 0, job: !!JOB.busy, title: V ? V.title : '' };
}
function close() {
  // a recording that runs is not stopped by leaving: it goes on in the background (6.3)
  if (REC.mr && REC.mr.state !== 'inactive') { park(); say('ההקלטה ממשיכה. חוזרים אליה מהפס למעלה'); return; }
  if (JOB.busy && !confirm('התמלול עוד בעבודה. הוא ימשיך ברקע וישמר בספרייה. לחזור לסימן?')) return;
  stopAudio(); closeMenu();
  if (root) root.hidden = true; document.body.style.overflow = '';
  if (V) save(true);
}
function onKey(e) {
  if (!root || root.hidden) return;
  const typing = e.target.isContentEditable || /INPUT|TEXTAREA|SELECT/.test(e.target.tagName);
  if (e.key === 'Escape') { if (MENU) { closeMenu(); return; } if (!typing) { close(); e.preventDefault(); } return; }
  if (!audioEl || typing) return;
  if (e.code === 'Space') { e.preventDefault(); togglePlay(); }
  else if (e.key === 'ArrowLeft') { e.preventDefault(); seek(audioEl.currentTime + 5); }
  else if (e.key === 'ArrowRight') { e.preventDefault(); seek(audioEl.currentTime - 5); }
  else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'f') { const f = root.querySelector('#vxFindIn'); if (f) { e.preventDefault(); f.focus(); } }
}
async function refreshCount() { try { const n = (await DB.all()).length; const c = root.querySelector('#vxCnt'); if (c) c.textContent = n ? ' ' + n : ''; } catch (_) {} }

/* ---------------- start screen ---------------- */
function renderNew() {
  const s = root.querySelector('#vxNew');
  if (!LANG_NAMES[prefs.lang]) prefs.lang = 'he';
  if (!KINDS[prefs.kind]) prefs.kind = 'lesson';
  s.innerHTML = `<div class="vx-wrap">
    <div class="vx-hero">
      <h1>מה מתמללים?</h1>
      <svg class="swipe" viewBox="0 0 300 26" preserveAspectRatio="none" aria-hidden="true"><path d="M6 15c46-9 98-11 150-9s92 7 138 2" style="stroke:var(--marker,#FFD43B)" stroke-width="16" stroke-linecap="round" fill="none"/></svg>
      <p>שיעור, הרצאה, שיחה חשובה או הודעה קולית, לטקסט שאפשר לערוך, לחפש בו ולשמור כקובץ Word. נגן שמסמן את השורה בזמן ההשמעה עוזר לבדוק ולתקן.</p>
      <p class="vx-priv">${ico.lock}<span><b>הכול נשאר אצלכם.</b> התמלול נעשה בתוך המכשיר הזה, והשמע לא נשלח לשום שרת.</span></p>
    </div>
    <div class="vx-tiles">
      <button class="vx-tile main" data-a="pick">${ico.file}<div><b>בחירת קובץ שמע או וידאו</b><span>MP3, M4A, WAV, הודעות OPUS של וואטסאפ, MP4 ועוד. אפשר גם לגרור לכאן</span></div></button>
      <button class="vx-tile" data-a="rec">${ico.mic}<div><b>הקלטה עכשיו</b><span>שיעור, הרצאה או ישיבה. הטקסט נכתב תוך כדי ההקלטה</span></div></button>
      <button class="vx-tile" data-a="wa">${ico.wa}<div><b>הודעה או שיחה מהטלפון</b><span>איך מעבירים הודעה קולית או שיחה מוקלטת לסימן</span></div></button>
    </div>
    <div class="vx-set">
      <div class="vx-row"><span class="vx-lbl">מה יש בהקלטה?</span><div class="vx-seg" id="vxKind">${Object.entries(KINDS).map(([k, v]) => `<button data-k="${k}" aria-pressed="${prefs.kind === k}">${v.label}</button>`).join('')}</div></div>
      <div class="vx-row"><span class="vx-lbl">כמה מדברים?</span><div class="vx-seg" id="vxSpkN">${SPK.map(([k, v]) => `<button data-n="${k}" aria-pressed="${String(prefs.spk) === k}">${v}</button>`).join('')}</div><span class="vx-hint" style="flex-basis:100%">מי שיודע כמה אנשים מדברים בהקלטה, עדיף לבחור: ההפרדה בין הדוברים מדויקת יותר.</span></div>
      <div class="vx-row"><label for="vxLang">שפת הדיבור</label><select id="vxLang">${Object.entries(LANG_NAMES).map(([k, v]) => `<option value="${k}"${prefs.lang === k ? ' selected' : ''}>${v}</option>`).join('')}</select></div>
      <div class="vx-row"><span class="vx-lbl">דיוק התמלול</span><div class="vx-seg" id="vxQ">${QUALITY.map(([k, v]) => `<button data-q="${k}" aria-pressed="${(prefs.quality || 'fast') === k}">${v}</button>`).join('')}</div><span class="vx-hint" id="vxQHint" style="flex-basis:100%"></span></div>
      <div class="vx-row"><span class="vx-lbl">מנוע התמלול</span><span id="vxEng" class="vx-hint">בודק…</span></div>
    </div>
    <div class="vx-recent" id="vxRecent"></div>
    <p class="vx-hint" style="margin-top:26px">מנועי התמלול: Ozen-v1 (itayinbar) והמנוע העברי של <a href="https://huggingface.co/ivrit-ai" target="_blank" rel="noopener">ivrit.ai</a>, ברישיון Apache-2.0. הפרדת הדוברים: pyannote ו-WeSpeaker.</p>
  </div>`;
  const setSpk = n => { prefs.spk = String(n); wr(PREF_KEY, prefs); s.querySelectorAll('#vxSpkN button').forEach(x => x.setAttribute('aria-pressed', String(x.dataset.n === prefs.spk))); };
  s.querySelectorAll('#vxSpkN button').forEach(b => b.onclick = () => setSpk(b.dataset.n));
  s.querySelectorAll('#vxKind button').forEach(b => b.onclick = () => {
    prefs.kind = b.dataset.k; wr(PREF_KEY, prefs); s.querySelectorAll('#vxKind button').forEach(x => x.setAttribute('aria-pressed', String(x === b)));
    // a voice message or dictation is one person; a call is usually two
    if (prefs.kind === 'voice' || prefs.kind === 'dictation') setSpk('1');
    else if (prefs.kind === 'call' && prefs.spk === '1') setSpk('2');
    else if (prefs.spk === '1') setSpk('auto');
  });
  s.querySelector('#vxLang').onchange = e => { prefs.lang = e.target.value; wr(PREF_KEY, prefs); engineRow(); };
  s.querySelectorAll('#vxQ button').forEach(b => b.onclick = () => { prefs.quality = b.dataset.q; wr(PREF_KEY, prefs); s.querySelectorAll('#vxQ button').forEach(x => x.setAttribute('aria-pressed', String(x === b))); qualityHint(); engineRow(); });
  qualityHint();
  engineRow();
  DB.all().then(items => {
    const box = s.querySelector('#vxRecent'); if (!box) return;
    items.sort((a, b) => (b.updated || b.created) - (a.updated || a.created));
    if (!items.length) { box.innerHTML = ''; return; }
    box.innerHTML = `<h2>אחרונים</h2><div class="vx-items"></div>`;
    items.slice(0, 4).forEach(it => box.querySelector('.vx-items').append(itemRow(it)));
    if (items.length > 4) { const m = el('button', 'vx-btn sm', 'לכל הספרייה (' + items.length + ')'); m.style.marginTop = '10px'; m.onclick = () => show('lib'); box.append(m); }
  }).catch(() => {});
}
async function qualityHint() {
  const h = root && root.querySelector('#vxQHint'); if (!h) return;
  const acc = await accInfo(), gpu = await gpuInfo();
  if (prefs.quality !== 'accurate') { h.textContent = 'המהיר מתאים לכל מכשיר. במדויק יש בערך חצי מהטעויות, אבל הוא דורש מחשב עם כרטיס מסך והורדה גדולה.'; return; }
  if (!acc) h.textContent = 'המנוע המדויק עוד לא הותקן בסימן. עד אז התמלול נעשה במנוע המהיר.';
  else if (!gpu) h.textContent = 'במכשיר הזה אין תמיכה בכרטיס מסך לדפדפן (WebGPU), לכן התמלול ייעשה במנוע המהיר. במחשב עם Chrome או Edge המדויק יעבוד.';
  else h.textContent = 'המנוע המדויק של ivrit.ai, במחשב שלך. הורדה גדולה פעם אחת, ותמלול מדויק בהרבה, במיוחד בשיחות טלפון.';
}
// is the engine already on this device? if not: what it costs, and a button to get it now (on Wi-Fi)
async function engineRow() {
  const box = root && root.querySelector('#vxEng'); if (!box) return;
  const lang = prefs.lang, q = prefs.quality, spec = await engineFor(lang, q);
  const have = await engineCached(spec);
  if (lang !== prefs.lang || q !== prefs.quality || !box.isConnected) return;   // 6.10.11: בחירה חדשה בינתיים: שורה ישנה לא נכתבת מעל החדשה
  const name = spec.key === 'acc' ? 'המנוע המדויק' : 'המנוע המהיר';
  if (have) { box.innerHTML = `<span class="vx-good">✓</span> ${name} מותקן במכשיר. עובד גם בלי אינטרנט`; return; }
  box.innerHTML = `${spec.why ? esc(spec.why.replace(', תומלל במנוע המהיר', '')) + '. ' : ''}${name} יורד פעם אחת בשימוש הראשון (כ-${spec.mb}MB, עדיף ב-Wi-Fi) <button class="vx-btn sm" id="vxGetEng">להוריד עכשיו</button>`;
  box.querySelector('#vxGetEng').onclick = async ev => {
    const b = ev.currentTarget; b.disabled = true; const files = {};
    try {
      await roomFor(spec.mb);
      await ASR.load(spec, p => { files[p.file] = p; const { l, t } = progressSum(files); if (t > 1e6) b.textContent = 'מוריד… ' + Math.round(l / t * 100) + '%'; });
      keepEngines();
      engineRow();
    } catch (e) { say(friendly(e)); b.disabled = false; b.textContent = 'לנסות שוב'; }
  };
}
// no gate before every file: a one-time reminder about recording law, shown while the work starts
function consentOk() { return true; }
function lawNote(box) {
  if (rd(OK_KEY, false) || !box) return;
  wr(OK_KEY, true);
  const p = el('p', 'vx-hint vx-law', 'תזכורת חד-פעמית: מותר להקליט ולתמלל שיחה או שיעור שאתם משתתפים בהם. הקלטה של אחרים בלי שאתם צד לשיחה אסורה.');
  box.append(p);
}
function pick() { root.querySelector('#vxFile').click(); }
function waHelp() {
  const d = el('dialog', 'vx-dlg');
  d.innerHTML = `<div class="in"><h2>הודעה קולית או שיחה מוקלטת לסימן</h2>
    <h3>אנדרואיד</h3>
    <ol><li>מתקינים את סימן כאפליקציה (״התקנה״ בראש המסך או ״הוספה למסך הבית״).</li><li>בוואטסאפ: לחיצה ארוכה על ההודעה הקולית ← שיתוף <bdi>(⋮)</bdi>.</li><li>בוחרים <b>סימן</b>. התמלול מתחיל לבד.</li></ol>
    <p class="vx-hint">שיחה שהקלטתם בטלפון (בחייגן או באפליקציית הקלטה): משתפים את קובץ ההקלטה לסימן באותה דרך.</p>
    <h3>אייפון</h3>
    <ol><li>בוואטסאפ: לחיצה ארוכה על ההודעה ← העברה ← שיתוף ← <b>שמירה בקבצים</b>.</li><li>בסימן: ״בחירת קובץ שמע או וידאו״ ובוחרים אותה מ״קבצים״.</li></ol>
    <p class="vx-hint">שיחה שהוקלטה באייפון נשמרת באפליקציית הפתקים: פותחים את ההקלטה ← שיתוף ← שמירה בקבצים.</p>
    <h3>מחשב</h3>
    <ol><li>בוואטסאפ למחשב: לחיצה ימנית על ההודעה ← הורדה.</li><li>גוררים את הקובץ לחלון של סימן.</li></ol>
    <div class="vx-acts" style="justify-content:flex-end"><button class="vx-btn pri" value="ok">הבנתי</button></div></div>`;
  d.querySelector('button').onclick = () => d.close();
  d.addEventListener('close', () => d.remove());
  root.append(d); d.showModal();
}

/* ---------------- the job: engine → audio → transcription, all on this device ---------------- */
function enqueue(file, opts) {
  if (!isMedia(file)) { say('זה לא קובץ שמע או וידאו'); return; }
  if (typeof needReg === 'function' && needReg()) { try { showReg(); } catch (_) {} return; }
  if (!root || root.hidden) { if (!open(JOB.busy ? 'work' : 'new')) return; }
  JOB.queue.push({ file, opts: opts || {} });
  if (JOB.busy) { say('נוסף לתור: ' + file.name + ' (' + JOB.queue.length + ' בהמתנה)'); return; }
  run();
}
async function run() {
  while (JOB.queue.length) {
    const { file, opts } = JOB.queue.shift();
    JOB.busy = true; JOB.ctl = new AbortController();
    try { await transcribeFile(file, opts); }
    catch (e) { if (e.name !== 'AbortError') console.error(e); }
    finally { JOB.busy = false; JOB.ctl = null; JOB.id = ''; }
  }
}
const STEPS = [['model', 'מכין את מנוע התמלול'], ['prep', 'קורא את השמע'], ['spk', 'מזהה מי מדבר'], ['tx', 'מתמלל במכשיר']];
function workScreen(name, withSpk) {
  // 6.10.12: קובץ מהתור שמתחיל בזמן הקלטה לא מסתיר את מסך ההקלטה (כפתור הסיום נעלם, וההקלטה המשיכה בלי שרואים)
  if (!(REC.mr && REC.mr.state !== 'inactive' && root.querySelector('#vxRec.on'))) show('work'); else say('מתמלל ברקע: ' + name);
  const s = root.querySelector('#vxWork');
  s.innerHTML = `<div class="vx-work"><h2>מתמלל</h2><div class="f">${esc(name)}</div>
    <ul class="vx-steps">${STEPS.filter(([k]) => k !== 'spk' || withSpk).map(([k, t]) => `<li data-s="${k}"><i></i><span>${t}</span><small></small></li>`).join('')}</ul>
    <div class="vx-live vx-wlive" id="vxWorkLive" dir="auto" data-empty="הטקסט יופיע כאן כשהתמלול יתחיל"></div>
    <p class="vx-hint" id="vxWorkHint">${ico.lock} השמע לא יוצא מהמכשיר. אפשר להמשיך לעבוד בסימן בינתיים, והתמליל יחכה בספרייה.</p>
    <button class="vx-btn" id="vxCancel">ביטול</button></div>`;
  // 6.10.11: הקלטה שרצה בינתיים שומרת את המנוע שלה (לפני: הביטול סגר את כל המנועים, וקטע מהטקסט החי נעלם)
  s.querySelector('#vxCancel').onclick = () => { if (JOB.ctl) JOB.ctl.abort(); ASR.stop(REC.mr && REC.spec && !REC.abandon ? REC.spec : null); };
  lawNote(s.querySelector('.vx-work'));
}
function step(k, state, note) {
  const li = root && root.querySelector(`#vxWork li[data-s="${k}"]`); if (!li) return;
  li.className = state || '';
  if (note != null) li.querySelector('small').textContent = note;
}
function bar(k, frac) {
  const li = root.querySelector(`#vxWork li[data-s="${k}"]`); if (!li) return;
  let b = li.querySelector('.vx-bar'); if (!b) { li.style.flexWrap = 'wrap'; b = el('div', 'vx-bar', '<b></b>'); li.append(b); }
  b.firstChild.style.width = Math.round(Math.max(0, Math.min(1, frac)) * 100) + '%';
}
function liveLine(t) {
  const box = root && root.querySelector('#vxWorkLive'); if (!box) return;
  const p = el('p', '', esc(t)); box.append(p);
  while (box.children.length > 40) box.firstChild.remove();
  box.scrollTop = box.scrollHeight;
}
const eta = s => s < 60 ? 'פחות מדקה' : s < 3600 ? 'עוד כ-' + Math.round(s / 60) + ' דק׳' : 'עוד כ-' + (s / 3600).toFixed(1) + ' שע׳';
async function loadEngine(spec, k) {
  const files = {};
  const have = await engineCached(spec);
  step(k, 'now', have ? '' : 'הורדה חד-פעמית');
  if (!have) await roomFor(spec.mb);
  await ASR.load(spec, p => {
    files[p.file] = p; const { l, t } = progressSum(files);
    if (t > 2e6 && !have) { bar(k, l / t); step(k, 'now', mb(l) + ' מתוך ' + mb(t)); }
  });
  if (!have) keepEngines();
  step(k, 'done', spec.label + (ASR.device === 'webgpu' ? ' · כרטיס מסך' : ''));
  const b = root.querySelector(`#vxWork li[data-s="${k}"] .vx-bar`); if (b) b.remove();
}
async function transcribeFile(file, opts) {
  const kind = opts.kind || prefs.kind;
  const lang = opts.lang || prefs.lang || 'he';
  const spkMode = String(opts.spk || prefs.spk || 'auto');
  const quality = opts.quality || prefs.quality || 'fast';
  const id = opts.id || uid(); JOB.id = id;   // 6.10.11: מוקדם, כדי שגם מחיקה בזמן הקריאה של prev תיתפס
  workScreen(file.name || 'הקלטה', spkMode !== '1');
  const item = {
    id, title: (file.name || 'הקלטה').replace(/\.[a-z0-9]+$/i, ''), fileName: file.name || '', created: opts.created || Date.now(), updated: Date.now(),
    kind, lang, spk: spkMode, quality, duration: opts.duration || null, segments: [], speakers: {}, analysis: null, tr: {}, chat: [], tasksDone: {}, status: 'working', engine: 'local',
    marks: opts.marks || [],
  };
  // 6.10.9: תמלול חוזר שומר את השם, התיקייה, הסיכום והשיחה, והשורות הישנות נשארות עד שיש חדשות
  const prev = opts.id ? await DB.get(opts.id).catch(() => null) : null;
  if (prev) {
    const fresh = ['id', 'fileName', 'created', 'updated', 'kind', 'lang', 'spk', 'quality', 'duration', 'segments', 'speakers', 'status', 'engine', 'marks', 'error', 'errorInfo', 'dzError'];
    for (const k in prev) if (!fresh.includes(k)) item[k] = prev[k];
    if (!item.marks.length && prev.marks) item.marks = prev.marks;
  }
  const oldSegs = prev && prev.segments && prev.segments.length ? prev.segments : null;
  const rec = () => stripForDb(oldSegs ? Object.assign({}, item, { segments: oldSegs, speakers: prev.speakers || {} }) : item);
  // 6.10.9: עותק ישן של התמליל שפתוח בזיכרון (V) לא יישמר מעל התוצאה החדשה בסגירה
  const syncV = async () => { if (!V || V.id !== id) return; clearTimeout(saveT); if (root && !root.hidden && root.querySelector('#vxDoc.on')) await openItem(id); else V = null; };
  const sig = JOB.ctl.signal;
  // 6.10.11: אם התמליל נמחק באמצע, שום שמירה לא מחזירה אותו (בלי שמע) לספרייה
  const gone = () => JOB.gone === id;
  const put = x => gone() ? Promise.reject(abortErr()) : DB.put(x);
  const awake = keepAwake();
  let noAudio = '';   // 6.10.13: השמע לא נשמר והתמליל חדש: לא נוצר פריט "נכשל" שאי אפשר לנסות שוב
  try {
    // the audio is kept on the device first: nothing is lost if something fails
    if (gone()) throw abortErr();
    // 6.10.12: אין מקום לשמור הקלטה במכשיר: היא יורדת כקובץ (כמו בהקלטה של דובר אחד) ולא הולכת לאיבוד
    try { await DB.putAudio(id, file); } catch (e) {
      const dl = opts.recId && dlFile(file, file.name || 'הקלטה.webm');
      if (!prev) noAudio = (opts.recId ? 'לא הצלחתי לשמור את ההקלטה באפליקציה (אולי אין מקום פנוי במכשיר), ולכן לא נוצר תמליל.' : 'לא הצלחתי לשמור את הקובץ באפליקציה (אולי אין מקום פנוי במכשיר), ולכן לא נוצר תמליל.') + (dl ? ' ההקלטה ירדה כקובץ: אפשר לתמלל אותו מ"קובץ"' : ' אפשר לפנות מקום ולנסות שוב');
      else if (dl) say('לא הצלחתי לשמור את ההקלטה באפליקציה (אולי אין מקום במכשיר). היא ירדה כקובץ: אפשר לתמלל אותו מ"קובץ"');
      throw e;
    }
    await put(rec());
    if (opts.recId) recDone(opts.recId);   // 6.10.9: ההקלטה שמורה בספרייה, החלקים הזמניים נמחקים
    // 1. the engine (downloaded once, then from the device)
    let spec = await engineFor(lang, quality);
    if (spec.why) say(spec.why);
    try { await loadEngine(spec, 'model'); }
    catch (err) {
      if (err.space && spec.key !== 'acc') throw err;
      if (spec.key === 'acc') {
        // the accurate engine did not start here (or there is no room for it): the fast one, so the transcript is still made
        console.warn('accurate engine', err);
        say(err.space ? 'אין מספיק מקום במכשיר למנוע המדויק, ממשיך במנוע המהיר' : 'המנוע המדויק לא נטען במחשב הזה, ממשיך במנוע המהיר');
        spec = await engineFor(lang, 'fast');
        try { await loadEngine(spec, 'model'); } catch (e2) { const now = root.querySelector('#vxWork li[data-s="model"]'); if (now) now.className = ''; throw e2.space ? e2 : await diagnose(e2); }
      } else { const now = root.querySelector('#vxWork li[data-s="model"]'); if (now) now.className = ''; throw await diagnose(err); }
    }
    item.engine = spec.key === 'acc' ? 'accurate' : 'fast';
    if (sig.aborted) throw abortErr();
    // 2. the audio
    step('prep', 'now');
    const pcm = await decode16k(file);
    item.duration = pcm.length / SR;
    step('prep', 'done', longDur(item.duration));
    // who spoke when (on the device); if it fails, the transcript is still made, as one speaker
    let parts = null;
    // a call recorded with each side on its own channel: the two sides are the two speakers, with no download
    if (pcm.stereo && ((spkMode === 'auto' && kind === 'call') || spkMode === '2') && item.duration > 4) {
      step('spk', 'now');
      try {
        const r = turnsFromStereo(pcm.stereo);
        if (r.turns.length && r.speakers === 2) { parts = fillGaps(pcm, partsFromTurns(pcm, r.turns), r.turns); step('spk', 'done', '2 דוברים · לפי ערוצי השיחה'); }
      } catch (err) { console.warn('stereo speakers', err); }
    }
    if (!parts && spkMode !== '1' && item.duration > 4) {
      step('spk', 'now');
      try {
        const files = {};
        if (!(await cached('https://huggingface.co/onnx-community/wespeaker-voxceleb-resnet34-LM/resolve/main/config.json'))) await roomFor(40);
        await ASR.dzLoad(p => { files[p.file] = p; const { l, t } = progressSum(files); if (t > 2e6 && l < t) { bar('spk', l / t); step('spk', 'now', 'הורדה חד-פעמית ' + mb(l) + ' מתוך ' + mb(t)); } });
        // "5 ומעלה" is at least 5 (a meeting of 7 stays 7)
        const K = spkMode === 'auto' || spkMode === '5' ? 0 : +spkMode, minK = spkMode === '5' ? 5 : 0;
        const r = await diarize(pcm, K, f => { bar('spk', f); step('spk', 'now', Math.round(f * 100) + '%'); }, { minK, kind, sig });
        if (sig.aborted) throw abortErr();
        if (r.turns && r.turns.length) parts = fillGaps(pcm, partsFromTurns(pcm, r.turns), r.turns);
        step('spk', 'done', r.speakers === 1 ? 'דובר אחד' : r.speakers + ' דוברים');
      } catch (err) {
        if (err.name === 'AbortError') throw err;
        console.warn('speakers', err); step('spk', '', 'לא הצליח, ממשיך בלי');
        if (!item.errorInfo) item.dzError = String(err && err.message || err);
      }
      const b = root.querySelector('#vxWork li[data-s="spk"] .vx-bar'); if (b) b.remove();
    }
    if (!parts || !parts.length) parts = plan(pcm);
    if (!parts.length) throw new Error('לא נשמע דיבור בהקלטה');
    // 3. part by part; the text shows up as it is written
    // 5.10.1: on a computer without a graphics card the parts are written two at a time (a second engine in parallel)
    step('tx', 'now', '0%');
    const total = parts.reduce((a, p) => a + p.e - p.s, 0) / SR;
    let done = 0; const t0 = Date.now();
    const main = { text: (a, l) => ASR.text(a, l, spec) };
    // 6.4.1: the second engine joins when it is ready, and the writing does not wait for it. (Checked with a real
    // recording: loading it took about 2 minutes, and until then nothing was written — slower than one engine.)
    let side = null, joined = false, sideJoin = null;
    if (parts.length > 6 && ASR.device === 'wasm' && spec.key !== 'acc' && lanes() >= 2) {
      sideJoin = (async () => {
        try { side = sideWorker(); await side.ask({ type: 'load', engine: spec.key }); return { side: true, text: (a, l) => side.ask({ type: 'run', audio: a, lang: l || 'he', engine: spec.key }, [a.buffer]) }; }
        catch (e) { if (side) { console.warn('second engine', e); side.end(); } side = null; return null; }
      })();
    }
    const res = new Array(parts.length); let nextK = 0, emit = 0, flushing = false;
    const flush = async () => {
      if (flushing) return; flushing = true;
      try { while (emit < parts.length && res[emit] !== undefined) { const k = emit++, p = parts[k], text = res[k];
        if (text) { item.segments.push({ spk: p.spk || 'spk_1', start: p.s / SR, end: p.e / SR, text }); liveLine(text); }
        if (k % 8 === 7) await put(rec()); } } finally { flushing = false; }
    };
    const work = async R => {
        while (nextK < parts.length) {
          if (sig.aborted) throw abortErr();
          const k = nextK++, p = parts[k];
          let r;
          try { r = await R.text(level(pcm.slice(p.s, p.e)), lang); }
          catch (e) { if (!R.side) throw e; console.warn('second engine stopped', e); r = await ASR.text(level(pcm.slice(p.s, p.e)), lang, spec); res[k] = clean(r.text, kind) || ''; done += (p.e - p.s) / SR; await flush(); return; }
          res[k] = clean(r.text, kind) || '';
          done += (p.e - p.s) / SR;
          const spent = (Date.now() - t0) / 1000;
          bar('tx', done / total);
          step('tx', 'now', Math.round(done / total * 100) + '%' + (done > 2 && done < total ? ' · ' + eta(spent / done * (total - done)) : ''));
          await flush();
        }
    };
    try {
      await Promise.all([
        // the main engine: starts at once. When it has nothing left and the second one never joined, that one is stopped
        work(main).then(() => { if (!joined && side) { const s = side; side = null; s.end(); } }),
        sideJoin ? sideJoin.then(R => { if (R && side && nextK < parts.length) { joined = true; return work(R); } }) : null
      ]);
      await flush();
    } finally { if (side) side.end(); }
    item.segments = normalize(item.segments);
    if (!item.segments.length) throw new Error('לא נשמע דיבור בהקלטה');
    starMarks(item);
    step('tx', 'done', clock((Date.now() - t0) / 1000));
    item.speakers = speakersOf(item.segments, item.speakers);
    if (oldSegs) item.tr = {};   // 6.10.9: השורות התחלפו, והתרגום הישן כבר לא מתאים להן
    item.status = 'ready';
    await put(stripForDb(item));
    await syncV();
    count('voice_transcribe'); refreshCount();
    const onWork = !root.hidden && root.querySelector('#vxWork.on');
    if (onWork && !JOB.queue.length) await openItem(id);
    else say('התמליל מוכן: ' + item.title + (root.hidden ? ' (בתמלול ← הספרייה)' : ''));
  } catch (e) {
    // 6.10.13: בלי שמע שמור אין מה לנסות שוב: לא נשמר פריט בספרייה, ומוצגת הודעה ברורה בלי כפתור "לנסות שוב"
    if (noAudio) {
      const s = root.querySelector('#vxWork');
      if (s && s.classList.contains('on')) {
        const now = s.querySelector('.vx-steps li.now'); if (now) now.className = '';
        const h = s.querySelector('#vxWorkHint'); h.textContent = noAudio; h.style.color = '#C2362B';
        const c = s.querySelector('#vxCancel'); c.textContent = 'חזרה'; c.onclick = () => show('new');
      } else say(noAudio);
      throw e;
    }
    item.status = 'failed'; item.error = friendly(e); item.errorInfo = e && e.name !== 'AbortError' ? errInfo(e) : '';
    if (item.segments.length) item.segments = normalize(item.segments);
    // 6.10.9: נכשל באמצע: נשאר התמליל הארוך יותר (הישן, אם החדש קצר ממנו)
    const upTo = a => a.length ? a[a.length - 1].end || 0 : 0;
    if (oldSegs && upTo(item.segments) < upTo(oldSegs)) { item.segments = oldSegs; item.speakers = prev.speakers || {}; }
    else if (item.segments.length) { item.speakers = speakersOf(item.segments, item.speakers); if (oldSegs) item.tr = {}; }
    if (gone()) { DB.del(id).catch(() => {}); say('התמליל נמחק, והתמלול שלו הופסק'); throw e; }   // 6.10.11: גם שמע ששמור באמצע נמחק
    try { await put(stripForDb(item)); await syncV(); } catch (_) {}
    const s = root.querySelector('#vxWork');
    if (s && s.classList.contains('on')) {
      const now = s.querySelector('.vx-steps li.now'); if (now) now.className = '';
      const h = s.querySelector('#vxWorkHint'); h.textContent = item.error; h.style.color = '#C2362B';
      const c = s.querySelector('#vxCancel'); c.textContent = 'חזרה'; c.onclick = () => show('new');
      const again = el('button', 'vx-btn pri', 'לנסות שוב'); again.style.marginInlineEnd = '8px';
      again.onclick = () => retry(id); c.before(again);
      if (item.errorInfo) techBox(s.querySelector('.vx-work'), item.errorInfo);
    } else say(item.error);
    throw e;
  } finally { awake(); }
}
// 5.9.6: the screen stays on while a transcript is made (a phone that locks stops the engine), and leaving asks first
function keepAwake() {
  let lock = null, on = true;
  const get = async () => { try { if (on && document.visibilityState === 'visible' && navigator.wakeLock) lock = await navigator.wakeLock.request('screen'); } catch (_) {} };
  const vis = () => { if (document.visibilityState === 'visible') get(); };
  const guard = e => { e.preventDefault(); e.returnValue = ''; };
  get(); document.addEventListener('visibilitychange', vis); addEventListener('beforeunload', guard);
  return () => { on = false; document.removeEventListener('visibilitychange', vis); removeEventListener('beforeunload', guard); try { lock && lock.release(); } catch (_) {} };
}
function techBox(box, info) {
  if (!box || box.querySelector('.vx-tech')) return;
  const d = el('details', 'vx-tech', `<summary>פרטים טכניים</summary><pre dir="ltr"></pre><button class="vx-btn sm">העתקה</button>`);
  d.querySelector('pre').textContent = info;
  d.querySelector('button').onclick = () => copy(info);
  box.append(d);
}
async function retry(id) {
  const it = await DB.get(id), blob = await DB.getAudio(id);
  if (!blob) { say('השמע של התמליל הזה לא נשמר'); return; }
  const f = blob instanceof File ? blob : new File([blob], (it && it.fileName) || 'הקלטה.webm', { type: blob.type });
  JOB.queue.push({ file: f, opts: { id, kind: it && it.kind, lang: it && it.lang, created: it && it.created, spk: it && it.spk, quality: it && it.quality } });
  if (!JOB.busy) run();
}
/* 6.0: a personal dictionary — words the engine keeps getting wrong (names, terms, the company's name).
   Every rule is applied on the device to each new transcript, and can be applied now to the open one. */
const DICT_KEY = 'siman.voice.dict';
const dictAll = () => { try { const d = JSON.parse(localStorage.getItem(DICT_KEY) || '[]'); return Array.isArray(d) ? d.filter(r => r && r.from) : []; } catch (_) { return []; } };
const reEsc = x => String(x).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
// whole words only; a Hebrew prefix (ו, ה, ב, ל, מ, ש, כ) before the word is kept
// ("אורית" → "אורית כהן" does not turn an existing "אורית כהן" into "אורית כהן כהן")
const wordRe = (from, to) => new RegExp('(^|[\\s"\'(\\[׳״\\-]|(?:^|\\s)[והבלמשכ]{1,2})' + reEsc(from) + (to && to.length > from.length && to.startsWith(from) ? '(?!' + reEsc(to.slice(from.length)) + ')' : '') + '(?=$|[\\s.,!?;:)"\'\\]׳״\\-])', 'g');
function applyDict(text, rules) {
  for (const r of rules || dictAll()) { try { text = text.replace(wordRe(r.from, r.to), (m, pre) => pre + r.to); } catch (_) {} }
  return text;
}
// 6.0: the moments marked with ★ while recording become starred lines in the transcript
function starMarks(it) {
  for (const t of it.marks || []) {
    let best = -1, d = 1e9;
    it.segments.forEach((s, i) => { if (s.start == null) return; const e = s.end != null ? s.end : s.start + 5; const dd = t < s.start ? s.start - t : t > e ? t - e : 0; if (dd < d) { d = dd; best = i; } });
    // the moment is pressed a little after the words were said: the line said just before it counts too
    if (best >= 0) { it.segments[best].star = true; if (d === 0 && it.segments[best].start > t - 4 && best > 0) it.segments[best - 1].star = true; }
  }
}
function toggleStar(i) {
  const s = V.segments[i]; if (!s) return;
  if (s.star) delete s.star; else s.star = true;
  const row = root.querySelector(`.vx-ln[data-i="${i}"]`);
  if (row) { row.classList.toggle('starred', !!s.star); const b = row.querySelector('.st'); if (b) b.setAttribute('aria-pressed', String(!!s.star)); }
  save(); drawLine(); updStarBtn();
}
const updStarBtn = () => { const b = root && root.querySelector('#vxStarNav'); if (!b) return; const n = V.segments.filter(s => s.star).length; b.hidden = !n; b.textContent = '★ ' + n; };
let starAt = -1;
function nextStar() {
  const idx = V.segments.map((s, i) => s.star ? i : -1).filter(i => i >= 0); if (!idx.length) return;
  starAt = idx.find(i => i > starAt); if (starAt == null) starAt = idx[0];
  const row = root.querySelector(`.vx-ln[data-i="${starAt}"]`); if (row) { row.scrollIntoView({ block: 'center', behavior: 'smooth' }); row.classList.add('flash'); setTimeout(() => row.classList.remove('flash'), 1200); }
  const s = V.segments[starAt]; if (audioEl && s.start != null) seek(Math.max(0, s.start - 0.3));
}
// 6.0: filler words ("אממ", "אהה", "um"): removed in one click, and the removal can be taken back
const FILLER = /(^|\s)(?:א+מ+|א+ה+|אה|א+ממ+|ממ+|המ+|אמ+|אההה*|uh+|um+|uhm+|erm+|hmm+|ah+)(?=[\s,.!?]|$)[,]?/gi;
function fillerCount() { let n = 0; for (const s of V.segments) n += (s.text.match(FILLER) || []).length; return n; }
function dropFillers() {
  const n = fillerCount();
  if (!n) { say('לא נמצאו מילות מילוי (אממ, אהה…)'); return; }
  if (!confirm(`נמצאו ${n} מילות מילוי (אממ, אהה וכדומה). להסיר אותן מהתמליל?`)) return;
  V.undoSegs = JSON.stringify(V.segments);
  V.segments = V.segments.map(s => { const t = s.text.replace(FILLER, '$1').replace(/\s{2,}/g, ' ').replace(/^\s*[,.]\s*/, '').trim(); if (t === s.text) return s; const c = { ...s, text: t }; delete c.words; return c; }).filter(s => s.text); if (V.undoSegs && JSON.parse(V.undoSegs).length !== V.segments.length) V.tr = {};   // 6.8: lines were removed: the translations no longer fit them
  save(); renderLines(); drawLine(); say(`הוסרו ${n} מילות מילוי. אפשר לבטל בתפריט "כלים"`);
}
function undoTools() {
  if (!V.undoSegs) return;
  { const back = JSON.parse(V.undoSegs); if (back.length !== V.segments.length) V.tr = {}; V.segments = back; } delete V.undoSegs; save(); renderLines(); drawLine(); renderSpeakers(); say('השינוי האחרון בוטל');
}
// 6.0: find & replace in the whole transcript, and remembering the fix for the next transcripts
function replaceMenu(anchor) {
  const m = menu(anchor);
  const rules = dictAll();
  m.innerHTML = `<div class="cap">החלפה בכל התמליל</div>
    <input type="text" id="vxRepA" placeholder="מה כתוב (למשל: אורית)" aria-label="מה כתוב"><input type="text" id="vxRepB" placeholder="מה צריך להיות (למשל: אורית כהן)" aria-label="מה צריך להיות">
    <label class="vx-chk"><input type="checkbox" id="vxRepKeep" checked> לזכור ולתקן לבד בתמלילים הבאים</label>
    <button data-x="go">החלפה</button>
    ${rules.length ? `<hr><div class="cap">המילון שלי (${rules.length})</div><div class="vx-dict">${rules.map((r, k) => `<span>${esc(r.from)} ← ${esc(r.to)}<button data-d="${k}" title="הסרה" aria-label="הסרה">×</button></span>`).join('')}</div><button data-x="all">להחיל את כל המילון על התמליל הזה</button>` : ''}
    <hr><button data-x="fill">ניקוי מילות מילוי (אממ, אהה)</button>${V.undoSegs ? '<button data-x="undo">ביטול השינוי האחרון</button>' : ''}`;
  const a = m.querySelector('#vxRepA'), b = m.querySelector('#vxRepB');
  const sel = getSelection && String(getSelection()).trim(); if (sel && sel.length < 40) a.value = sel;
  setTimeout(() => (a.value ? b : a).focus(), 30);
  const go = () => {
    const from = a.value.trim(), to = b.value.trim(); if (!from) { a.focus(); return; }
    V.undoSegs = JSON.stringify(V.segments);
    let n = 0; const re = wordRe(from, to);
    V.segments = V.segments.map(s => { const t = s.text.replace(re, (x, pre) => { n++; return pre + to; }); if (t === s.text) return s; const c = { ...s, text: t }; delete c.words; return c; });
    if (m.querySelector('#vxRepKeep').checked && to) { const d = dictAll().filter(r => r.from !== from); d.push({ from, to }); try { localStorage.setItem(DICT_KEY, JSON.stringify(d.slice(-200))); } catch (_) {} }
    closeMenu(); save(); renderLines(); say(n ? `הוחלפו ${n} מקומות` + (m.querySelector('#vxRepKeep').checked && to ? '. נשמר במילון לתמלילים הבאים' : '') : 'לא נמצא בתמליל' + (m.querySelector('#vxRepKeep').checked && to ? ', אבל נשמר במילון' : ''));
  };
  b.onkeydown = e => { if (e.key === 'Enter') go(); };
  m.querySelector('[data-x=go]').onclick = go;
  m.querySelectorAll('[data-d]').forEach(x => x.onclick = () => { const d = dictAll(); d.splice(+x.dataset.d, 1); try { localStorage.setItem(DICT_KEY, JSON.stringify(d)); } catch (_) {} replaceMenu(anchor); });
  const all = m.querySelector('[data-x=all]'); if (all) all.onclick = () => { V.undoSegs = JSON.stringify(V.segments); const r = dictAll(); V.segments = V.segments.map(s => { const t = applyDict(s.text, r); if (t === s.text) return s; const c = { ...s, text: t }; delete c.words; return c; }); closeMenu(); save(); renderLines(); say('המילון הוחל על התמליל'); };
  m.querySelector('[data-x=fill]').onclick = () => { closeMenu(); dropFillers(); };
  const u = m.querySelector('[data-x=undo]'); if (u) u.onclick = () => { closeMenu(); undoTools(); };
}
// labels in order of appearance: spk_1, spk_2…
function normalize(segs) {
  const map = {}; let n = 0;
  const out = [];
  for (const s of segs) {
    const text = applyDict(String(s.text || '').replace(/\s+/g, ' ').trim()); if (!text) continue;
    const raw = String(s.spk || 'spk_1');
    if (!map[raw]) map[raw] = 'spk_' + (++n);
    out.push({ spk: map[raw], start: s.start == null ? null : +s.start, end: s.end == null ? null : +s.end, text });
  }
  for (let i = 0; i < out.length; i++) if (out[i].end == null && out[i].start != null && out[i + 1] && out[i + 1].start != null) out[i].end = out[i + 1].start;
  return out;
}
function speakersOf(segs, old) {
  const sp = {}; let i = 0;
  for (const s of segs) if (!sp[s.spk]) { const o = old && old[s.spk]; sp[s.spk] = { name: o && o.name || '', color: o && o.color || COLORS[i % COLORS.length] }; i++; }
  return sp;
}
const spkName = (it, id) => { const s = it.speakers[id]; if (s && s.name) return s.name; const n = String(id).replace(/\D/g, '') || '1'; return 'דובר ' + n; };
const plain = segs => segs.map(s => s.text).join('\n');
const forAi = it => it.segments.map(s => `${s.start != null ? '[' + clock2(s.start) + '] ' : ''}${it.speakers[s.spk] && it.speakers[s.spk].name ? it.speakers[s.spk].name + ' (' + s.spk + ')' : s.spk}: ${s.text}`).join('\n');
// 6.10.13: משימה או תאריך שה-AI החזיר כמחרוזת נהיים { what }, ו-null נשמט (אחרת התצוגה וה-Word נשברים או כותבים undefined)
function fixAnalysis(a) {
  if (!a || typeof a !== 'object') return a;
  const fix = arr => Array.isArray(arr) ? arr.filter(t => t != null && t !== '').map(t => typeof t === 'object' ? t : { what: String(t) }) : [];
  a.tasks = fix(a.tasks); a.dates = fix(a.dates);
  for (const k of ['points', 'decisions', 'facts', 'questions']) { const v = a[k]; a[k] = (Array.isArray(v) ? v : v ? [v] : []).filter(x => x != null && x !== '').map(String); }
  return a;
}
function applyAnalysis(it, a) {
  if (!a) return;
  it.analysis = fixAnalysis(a);
  if (a.title && !it.titleEdited) it.title = String(a.title).slice(0, 120);
  const named = [];
  for (const s of a.speakers || []) {
    if (!s || typeof s !== 'object') continue;   // 6.10.13
    const id = String(s.id || '').trim(); const nm = String(s.name || '').trim();
    if (it.speakers[id] && nm && !it.speakers[id].name && nm.length < 40 && !/^(spk|דובר|speaker)/i.test(nm)) { it.speakers[id].name = nm; it.speakers[id].auto = true; named.push(nm); }
    if (it.speakers[id] && s.role) it.speakers[id].role = String(s.role).slice(0, 40);
  }
  if (named.length) it.namedNote = 'זיהיתי שמות: ' + named.join(', ') + '. אפשר לשנות בלחיצה על השם';
}

/* ---------------- the transcript screen ---------------- */
async function openItem(id) {
  const it = await DB.get(id);
  if (!it) { say('התמליל לא נמצא'); return; }
  // 6.10.9: תמלול שנכשל באמצע אבל יש בו שורות נפתח כמסמך, עם פס הודעה וכפתור "לתמלל שוב"
  const partial = it.status === 'failed' && it.segments && it.segments.length;
  if (!partial && (it.status === 'failed' || !it.segments || !it.segments.length)) {
    if (!open('work')) return;
    workScreen(it.fileName || it.title);
    const s = root.querySelector('#vxWork'); s.querySelector('.vx-steps').remove();
    const h = s.querySelector('#vxWorkHint'); h.textContent = it.error || (it.status === 'working' ? 'התמליל עוד לא הסתיים' : 'התמלול לא הושלם'); h.style.color = '#C2362B';
    const c = s.querySelector('#vxCancel'); c.textContent = 'חזרה'; c.onclick = () => show('lib');
    const again = el('button', 'vx-btn pri', 'לתמלל שוב'); again.style.marginInlineEnd = '8px'; again.onclick = () => retry(id); c.before(again);
    if (it.errorInfo) techBox(s.querySelector('.vx-work'), it.errorInfo);
    // 6.10.13: פריט ישן שהשמע שלו לא נשמר: "לתמלל שוב" לא יכול לעבוד, ולכן מוצעת מחיקה עם הסבר
    DB.getAudio(id).then(b => {
      if (b || !again.isConnected) return;
      h.textContent = 'השמע של התמליל הזה לא נשמר במכשיר, ולכן אי אפשר לתמלל אותו שוב. אם יש לכם את הקובץ, אפשר לתמלל אותו מ"קובץ"';
      again.textContent = 'למחוק את הפריט';
      again.onclick = async () => { if (!confirm('למחוק את הפריט מהספרייה?')) return; jobDrop(id); await DB.del(id).catch(() => {}); refreshCount(); show('lib'); };
    }).catch(() => {});
    return;
  }
  if (root && root.hidden) { if (!open('doc')) return; }
  else if (!root) { if (!open('doc')) return; }
  V = it; if (!V.tr) V.tr = {}; if (!V.chat) V.chat = []; if (!V.tasksDone) V.tasksDone = {};
  fixAnalysis(V.analysis);   // 6.10.13: גם סיכום ישן שנשמר לפני התיקון
  V.blob = await DB.getAudio(id).catch(() => null);
  renderDoc();
  show('doc');
  if (partial) {
    const bar = el('div', 'vx-hint', '');
    bar.style.cssText = 'display:flex;gap:10px;align-items:center;flex-wrap:wrap;padding:8px 12px;margin:0 0 10px;border-radius:8px;background:#FBEAE8;color:#C2362B';
    bar.append(el('span', '', esc(String(it.error || 'התמלול לא הושלם').replace(/[.\s]+$/, '') + '. מה שתומלל עד כאן מוצג כאן.')));
    const again = el('button', 'vx-btn sm', 'לתמלל שוב');
    again.onclick = () => { if (V && V.id === id) save(true); again.disabled = true; retry(id); };
    bar.append(again);
    const head = root.querySelector('#vxDoc .vx-tr'); if (head) head.prepend(bar);
  }
  if (V.namedNote) { say(V.namedNote); delete V.namedNote; save(); }
}
let SHOW_TR = '', FIND = { q: '', hits: [], cur: -1 }, FOLLOW = true, activeIdx = -1, SKIP = !!prefs.skip;
function renderDoc() {
  const s = root.querySelector('#vxDoc');
  const rtl = isRtl(V.lang) || (!V.lang && guessRtl(plain(V.segments)));
  SHOW_TR = ''; FIND = { q: '', hits: [], cur: -1 }; activeIdx = -1;
  s.innerHTML = `
  <div class="vx-mtabs" role="tablist"><button data-m="tr" aria-selected="true">תמליל</button><button data-m="side" aria-selected="false">סיכום${SMART_CLOUD ? ' ושאלות' : ''}</button></div>
  <div class="vx-doc" id="vxDocGrid">
    <div class="vx-tr">
      <div class="vx-head">
        <h1 class="vx-title" id="vxTitle" contenteditable="${CE}" spellcheck="false">${esc(V.title)}</h1>
        <button class="vx-btn pri" id="vxExport">${ico.out}ייצוא ושיתוף</button>
        <div class="vx-meta"><span>${esc(dayStr(V.created))}</span>${V.duration ? `<span>${longDur(V.duration)}</span>` : ''}<span>${Object.keys(V.speakers).length} ${Object.keys(V.speakers).length === 1 ? 'דובר' : 'דוברים'}</span><span>${esc(KINDS[V.kind] ? KINDS[V.kind].label : '')}</span></div>
      </div>
      <div class="vx-tools">
        <label class="vx-find">${ico.search}<input id="vxFindIn" type="search" placeholder="חיפוש בתמליל" aria-label="חיפוש בתמליל"><small id="vxFindN"></small></label>
        <button class="vx-btn sm" id="vxFindPrev" hidden title="הקודם">▲</button><button class="vx-btn sm" id="vxFindNext" hidden title="הבא">▼</button>
        ${SMART_CLOUD ? '<button class="vx-btn sm" id="vxTrBtn">תרגום</button>' : ''}
        <button class="vx-btn sm" id="vxToolsBtn" title="החלפה בכל התמליל, המילון שלי, ניקוי מילות מילוי">כלים</button>
        <button class="vx-btn sm vx-starnav" id="vxStarNav" hidden title="מעבר לרגע החשוב הבא"></button>
      </div>
      <div class="vx-spk" id="vxSpk"></div>
      <div class="vx-lines" id="vxLines" dir="${rtl ? 'rtl' : 'ltr'}"></div>
    </div>
    <aside class="vx-side" id="vxSide">
      <div class="vx-tabs" role="tablist"><button data-t="ins" aria-selected="true">סיכום</button>${SMART_CLOUD ? '<button data-t="ask" aria-selected="false">שאלות על התמליל</button>' : ''}</div>
      <div class="vx-pane on" data-p="ins" id="vxIns"></div>
      <div class="vx-pane" data-p="ask" id="vxAsk"></div>
    </aside>
  </div>`;
  const grid = s.querySelector('#vxDocGrid');
  s.querySelectorAll('.vx-mtabs button').forEach(b => b.onclick = () => {
    s.querySelectorAll('.vx-mtabs button').forEach(x => x.setAttribute('aria-selected', String(x === b)));
    grid.classList.toggle('side', b.dataset.m === 'side'); root.querySelector('#vxMain').scrollTop = 0;
  });
  s.querySelectorAll('.vx-tabs button').forEach(b => b.onclick = () => sideTab(b.dataset.t));
  const ti = s.querySelector('#vxTitle');
  ti.oninput = () => { V.title = ti.textContent.trim() || 'תמליל'; V.titleEdited = true; save(); };
  ti.onkeydown = e => { if (e.key === 'Enter') { e.preventDefault(); ti.blur(); } };
  s.querySelector('#vxExport').onclick = e => exportMenu(e.currentTarget);
  const trb = s.querySelector('#vxTrBtn'); if (trb) trb.onclick = e => trMenu(e.currentTarget);
  s.querySelector('#vxToolsBtn').onclick = e => replaceMenu(e.currentTarget);
  s.querySelector('#vxStarNav').onclick = nextStar; starAt = -1;
  const fi = s.querySelector('#vxFindIn');
  fi.oninput = () => find(fi.value);
  fi.onkeydown = e => { if (e.key === 'Enter') { e.preventDefault(); findStep(e.shiftKey ? -1 : 1); } };
  s.querySelector('#vxFindNext').onclick = () => findStep(1);
  s.querySelector('#vxFindPrev').onclick = () => findStep(-1);
  renderSpeakers(); renderLines(); renderIns(); renderAsk(); updStarBtn();
  setupPlayer(s);
}
function sideTab(t) {
  root.querySelectorAll('.vx-tabs button').forEach(x => x.setAttribute('aria-selected', String(x.dataset.t === t)));
  root.querySelectorAll('.vx-pane').forEach(p => p.classList.toggle('on', p.dataset.p === t));
  if (innerWidth <= 860) { const b = root.querySelector('.vx-mtabs [data-m="side"]'); if (b) b.click(); }
  if (t === 'ask') { const ta = root.querySelector('#vxAskIn'); if (ta) setTimeout(() => ta.focus(), 50); }
}
function renderSpeakers() {
  const box = root.querySelector('#vxSpk'); if (!box) return;
  const counts = {}; for (const s of V.segments) counts[s.spk] = (counts[s.spk] || 0) + (s.end != null && s.start != null ? s.end - s.start : s.text.length / 14);
  const total = Object.values(counts).reduce((a, b) => a + b, 0) || 1;
  box.innerHTML = '';
  Object.keys(V.speakers).forEach(id => {
    const sp = V.speakers[id];
    const b = el('button', 'vx-chip', `<i style="background:${sp.color}"></i><span>${esc(spkName(V, id))}</span>${sp.role ? `<small>${esc(sp.role)}</small>` : ''}<small>${Math.round(counts[id] / total * 100)}%</small>`);
    b.title = 'שינוי השם, איחוד עם דובר אחר';
    b.onclick = () => speakerMenu(b, id);
    box.append(b);
  });
}
function speakerMenu(anchor, id) {
  const m = menu(anchor);
  const others = Object.keys(V.speakers).filter(x => x !== id);
  m.innerHTML = `<div class="cap">השם של ${esc(spkName(V, id))}</div><input type="text" value="${esc(V.speakers[id].name || '')}" placeholder="לדוגמה: אפרת">
    <button data-x="ok">שמירת השם</button>${others.length ? '<hr><div class="cap">זה בעצם אותו אדם כמו…</div>' + others.map(o => `<button data-m="${o}"><i style="width:10px;height:10px;border-radius:50%;background:${V.speakers[o].color}"></i>${esc(spkName(V, o))}</button>`).join('') : ''}`;
  const inp = m.querySelector('input'); setTimeout(() => { inp.focus(); inp.select(); }, 30);
  const ok = () => { V.speakers[id].name = inp.value.trim(); delete V.speakers[id].auto; closeMenu(); save(); renderSpeakers(); renderLines(); };
  inp.onkeydown = e => { if (e.key === 'Enter') ok(); };
  m.querySelector('[data-x=ok]').onclick = ok;
  m.querySelectorAll('[data-m]').forEach(b => b.onclick = () => {
    const into = b.dataset.m;
    V.segments.forEach(s => { if (s.spk === id) s.spk = into; });
    delete V.speakers[id]; closeMenu(); save(); renderSpeakers(); renderLines(); drawLine();
    say('אוחדו לדובר אחד');
  });
}
function lineSpeakerMenu(anchor, i) {
  const m = menu(anchor);
  m.innerHTML = `<div class="cap">מי אמר את זה?</div>` + Object.keys(V.speakers).map(o => `<button data-s="${o}"><i style="width:10px;height:10px;border-radius:50%;background:${V.speakers[o].color}"></i>${esc(spkName(V, o))}</button>`).join('') + `<button data-s="__new">דובר חדש</button>`;
  m.querySelectorAll('[data-s]').forEach(b => b.onclick = () => {
    let to = b.dataset.s;
    if (to === '__new') { let n = Object.keys(V.speakers).length + 1; while (V.speakers['spk_' + n]) n++; to = 'spk_' + n; V.speakers[to] = { name: '', color: COLORS[(n - 1) % COLORS.length] }; }
    V.segments[i].spk = to;
    for (const k of Object.keys(V.speakers)) if (!V.segments.some(s => s.spk === k)) delete V.speakers[k];
    closeMenu(); save(); renderSpeakers(); renderLines(); drawLine();
  });
}
function lineHtml(s, i) {
  let html;
  if (FIND.q) {
    const q = FIND.q.toLowerCase(), t = s.text, lo = t.toLowerCase(); let k = 0, out = '', p;
    while ((p = lo.indexOf(q, k)) >= 0) { out += esc(t.slice(k, p)) + `<mark data-h>${esc(t.slice(p, p + q.length))}</mark>`; k = p + q.length; }
    html = out + esc(t.slice(k));
  } else {
    // 6.0: every word is its own piece, so the word being said lights up (karaoke) and Ctrl/Alt+click plays from it
    const ws = wordsOf(s);
    if (ws) return ws.map((w, k) => { const u = /^\[\[(.*)\]\]$/.exec(w[0]); return u ? `<span class="w vx-u" data-k="${k}" title="לא בטוח שזו המילה">${esc(u[1])}</span>` : `<span class="w" data-k="${k}">${esc(w[0])}</span>`; }).join(' ');
    html = esc(s.text);
  }
  return html.replace(/\[\[([^\]]*)\]\]/g, (m, x) => `<span class="vx-u" title="לא בטוח שזו המילה">${x}</span>`);
}
// 6.0: the engine gives a time for every line; the time of each word inside it is estimated by its length
// (a long word takes longer to say). Real word times, when there are, are used as they are.
const WCACHE = new WeakMap();
function wordsOf(s) {
  if (s.words && s.words.length) return s.words;
  if (s.start == null || s.end == null || !(s.end > s.start)) return null;
  const hit = WCACHE.get(s); if (hit && hit.t === s.text) return hit.w;
  const toks = s.text.split(/\s+/).filter(Boolean);
  if (!toks.length || toks.some(t => /\[\[/.test(t) !== /\]\]/.test(t))) return null; // a doubtful part of several words: kept whole
  const weight = toks.map(t => t.replace(/[^\p{L}\p{N}]/gu, '').length + 1.2 + (/[.,!?;:]$/.test(t) ? 1.5 : 0));
  const total = weight.reduce((a, b) => a + b, 0), span = s.end - s.start; let t = s.start;
  const w = toks.map((x, k) => { const a = t; t += span * weight[k] / total; return [x, a, t]; });
  WCACHE.set(s, { t: s.text, w }); return w;
}
function renderLines() {
  const box = root.querySelector('#vxLines'); if (!box) return;
  const frag = document.createDocumentFragment();
  V.segments.forEach((s, i) => {
    const sp = V.speakers[s.spk] || { color: '#888' };
    const row = el('div', 'vx-ln' + (s.star ? ' starred' : ''));
    row.dataset.i = i;
    const tr = SHOW_TR && V.tr[SHOW_TR] && V.tr[SHOW_TR][i];
    row.innerHTML = `<div class="who"><button class="nm" style="color:${sp.color}" title="שינוי הדובר של השורה">${esc(spkName(V, s.spk))}</button>${s.start != null ? `<button class="tm" title="השמעה מכאן">${clock(s.start)}</button>` : ''}<button class="st" aria-pressed="${!!s.star}" title="סימון כרגע חשוב" aria-label="סימון כרגע חשוב">★</button></div>
      <span class="vx-sb" style="background:${sp.color}"></span><div class="vx-tx" ${FIND.q ? '' : 'contenteditable="' + CE + '"'} spellcheck="false">${lineHtml(s, i)}</div>${tr ? `<div class="trl" dir="auto">${esc(tr)}</div>` : ''}`;
    frag.append(row);
  });
  box.innerHTML = ''; box.append(frag);
  if (activeIdx >= 0) markActive(activeIdx, true);
}
// one listener for all the lines (thousands of lines stay fast)
function wireLines() {
  const box = root.querySelector('#vxLines'); if (!box || box.wired) return; box.wired = true;
  box.addEventListener('click', e => {
    const row = e.target.closest('.vx-ln'); if (!row) return; const i = +row.dataset.i;
    if (e.target.closest('.tm')) { playFrom(V.segments[i].start); return; }
    if (e.target.closest('.nm')) { lineSpeakerMenu(e.target.closest('.nm'), i); return; }
    const w = e.target.closest('.w');
    if (e.target.closest('.st')) { toggleStar(i); return; }
    if (w && audioEl && (e.altKey || e.ctrlKey || e.metaKey)) { const all = wordsOf(V.segments[i]); const ws = all && all[+w.dataset.k]; if (ws && ws[1] != null) { e.preventDefault(); playFrom(ws[1] + 0.3); } }
  });
  box.addEventListener('dblclick', e => { const row = e.target.closest('.vx-ln'); if (!row || !audioEl) return; const s = V.segments[+row.dataset.i]; if (s.start != null) playFrom(s.start); });
  box.addEventListener('focusout', e => {
    const tx = e.target.closest('.vx-tx'); if (!tx || FIND.q) return; const i = +tx.closest('.vx-ln').dataset.i;
    const t = tx.innerText.replace(/\s+/g, ' ').trim();
    if (t !== V.segments[i].text) {
      if (!t) { V.segments.splice(i, 1); for (const k in V.tr) if (Array.isArray(V.tr[k])) V.tr[k].splice(i, 1); /* 6.8: the translations move with their lines */ renderLines(); }
      else { V.segments[i].text = t; delete V.segments[i].words; for (const k in V.tr) if (V.tr[k]) V.tr[k][i] = null; }
      save();
    }
  });
  box.addEventListener('keydown', e => {
    const tx = e.target.closest('.vx-tx'); if (!tx) return;
    if (e.key === 'Enter' && !e.shiftKey) { e.preventDefault(); splitLine(+tx.closest('.vx-ln').dataset.i, tx); }
  });
}
// Enter in the middle of a line: the rest becomes a new line (useful when two people were joined)
function splitLine(i, tx) {
  const sel = getSelection(); let pos = tx.innerText.length;
  try { const r = sel.getRangeAt(0).cloneRange(); r.selectNodeContents(tx); r.setEnd(sel.getRangeAt(0).endContainer, sel.getRangeAt(0).endOffset); pos = r.toString().length; } catch (_) {}
  const full = tx.innerText.replace(/\s+/g, ' ');
  const a = full.slice(0, pos).trim(), b = full.slice(pos).trim();
  if (!a || !b) { tx.blur(); return; }
  const s = V.segments[i];
  let mid = null;
  if (s.start != null && s.end != null) mid = s.start + (s.end - s.start) * (a.length / (a.length + b.length));
  V.segments.splice(i, 1, { spk: s.spk, start: s.start, end: mid, text: a }, { spk: s.spk, start: mid, end: s.end, text: b }); for (const k in V.tr) if (Array.isArray(V.tr[k])) V.tr[k].splice(i, 1, null, null);   // 6.8: before, every translation below a split line sat under the wrong line
  save(); renderLines();
  const nx = root.querySelector(`.vx-ln[data-i="${i + 1}"] .vx-tx`); if (nx) nx.focus();
}
function find(q) {
  FIND.q = q.trim(); FIND.cur = -1;
  renderLines();
  FIND.hits = [...root.querySelectorAll('#vxLines mark[data-h]')];
  root.querySelector('#vxFindN').textContent = FIND.q ? (FIND.hits.length ? FIND.hits.length + ' תוצאות' : 'אין') : '';
  root.querySelector('#vxFindNext').hidden = root.querySelector('#vxFindPrev').hidden = FIND.hits.length < 2;
  if (FIND.hits.length) findStep(1);
}
function findStep(d) {
  if (!FIND.hits.length) return;
  if (FIND.hits[FIND.cur]) FIND.hits[FIND.cur].classList.remove('cur');
  FIND.cur = (FIND.cur + d + FIND.hits.length) % FIND.hits.length;
  const h = FIND.hits[FIND.cur]; h.classList.add('cur'); h.scrollIntoView({ block: 'center', behavior: 'smooth' });
  root.querySelector('#vxFindN').textContent = (FIND.cur + 1) + ' מתוך ' + FIND.hits.length;
}

/* ---------------- insights ---------------- */
// 6.0: chapters (jump to each topic) and study cards — built with the same "ask" service, so nothing new on the server
function renderIns() {
  renderIns0();
  const box = root.querySelector('#vxIns'); if (!box || !SMART_CLOUD) return;
  const ex = el('div', 'vx-extra');
  const ch = V.chapters && V.chapters.length ? V.chapters : null;
  ex.innerHTML = `<div class="vx-card"><h3>${ico.spark}פרקים</h3>${ch ? `<ol class="vx-chap">${ch.map((c, k) => `<li><button data-c="${k}"><b dir="ltr">${clock(c.t)}</b><span>${esc(c.title)}</span></button>${c.desc ? `<small>${esc(c.desc)}</small>` : ''}</li>`).join('')}</ol>` : '<p class="vx-hint">חלוקה לפי נושאים, עם קפיצה לכל פרק בלחיצה.</p>'}
      <div class="vx-acts"><button class="vx-btn sm" id="vxChapGo">${ch ? 'לחלק מחדש' : 'חלוקה לפרקים'}</button></div></div>
    <div class="vx-card"><h3>${ico.spark}כרטיסיות לחזרה</h3>${V.cards && V.cards.length ? `<div class="vx-cards" id="vxCards"></div>` : '<p class="vx-hint">שאלות ותשובות מתוך ההקלטה, לחזרה לפני מבחן או פגישה. לוחצים על כרטיס כדי לראות את התשובה.</p>'}
      <div class="vx-acts"><button class="vx-btn sm" id="vxCardsGo">${V.cards && V.cards.length ? 'כרטיסיות חדשות' : 'הכנת כרטיסיות'}</button></div></div>
    <div class="vx-card"><h3>${ico.spark}בוחן</h3>${V.quiz && V.quiz.length ? `<div class="vx-cards" id="vxQuiz"></div>` : '<p class="vx-hint">שאלות אמריקאיות מתוך ההקלטה, עם ציון. אחרי כל תשובה רואים למה, ואפשר לשמוע את הרגע בהקלטה שבו זה נאמר.</p>'}
      <div class="vx-acts"><button class="vx-btn sm" id="vxQuizGo">${V.quiz && V.quiz.length ? 'בוחן חדש' : 'הכנת בוחן'}</button>${V.quiz && V.quiz.length && V.quizPicks && Object.keys(V.quizPicks).length ? '<button class="vx-btn sm" id="vxQuizAgain">לענות שוב</button>' : ''}</div></div>`;
  box.append(ex);
  ex.querySelector('#vxQuizGo').onclick = makeQuiz;
  const again = ex.querySelector('#vxQuizAgain'); if (again) again.onclick = () => { V.quizPicks = {}; save(); renderIns(); };
  if (V.quiz && V.quiz.length) drawQuiz(ex.querySelector('#vxQuiz'), V.quiz, V.quizPicks || (V.quizPicks = {}), () => save(), t => playFrom(t));
  ex.querySelectorAll('[data-c]').forEach(b => b.onclick = () => { const c = V.chapters[+b.dataset.c]; if (audioEl) playFrom(c.t + 0.3); jumpToTime(c.t); });
  ex.querySelector('#vxChapGo').onclick = makeChapters;
  ex.querySelector('#vxCardsGo').onclick = makeCards;
  if (V.cards && V.cards.length) drawCards(ex.querySelector('#vxCards'));
}
const tsec = x => x.split(':').map(Number).reduce((s, v) => s * 60 + v, 0);
function jumpToTime(t) {
  let k = 0; V.segments.forEach((s, i) => { if (s.start != null && s.start <= t + 0.5) k = i; });
  const row = root.querySelector(`.vx-ln[data-i="${k}"]`); if (!row) return;
  if (innerWidth <= 860) { const b = root.querySelector('.vx-mtabs [data-m="tr"]'); if (b) b.click(); }
  row.scrollIntoView({ block: 'start', behavior: 'smooth' }); row.classList.add('flash'); setTimeout(() => row.classList.remove('flash'), 1200);
}
async function askRaw(what, question) {
  if (!cloudOk(what)) return null;
  const r = await call('ask', { transcript: forAi(V), question, history: [] });
  return String((r && r.answer) || '');
}
// 6.10.9: תשובה שהגיעה אחרי שעברו לתמליל אחר נשמרת בתמליל שביקש אותה (לא נכתבת על הפתוח, ולא מחזירה תמליל שנמחק)
const keepFor = v => { if (V === v) { save(); return; } DB.get(v.id).then(x => { if (x) { v.updated = Date.now(); return DB.put(stripForDb(v)); } }).catch(e => console.error(e)); };
async function makeChapters() {
  const b = root.querySelector('#vxChapGo'); if (b) { b.disabled = true; b.textContent = 'מחלק לפרקים…'; }
  const v = V;
  try {
    const a = await askRaw('חלוקה לפרקים', 'Split the conversation into 3 to 12 chapters by topic, in order. Output ONLY lines, one per chapter, exactly in this format:\n[mm:ss] short title | one sentence about what is said\nThe time is the start of the chapter, taken from the transcript. Write the titles in the language of the transcript. No other text.');
    if (a == null) return;
    const out = [];
    for (const line of a.split(/\n+/)) {
      const m = /\[?(\d{1,2}:\d{2}(?::\d{2})?)\]?\s*[-–—:.]?\s*(.+)/.exec(line.replace(/^[\s•*\d.)-]+(?=\[)/, '').trim()); if (!m) continue;
      const [title, desc] = m[2].split(/\s*\|\s*/);
      const t = tsec(m[1]); if (!isFinite(t)) continue;
      out.push({ t, title: title.replace(/^[*\s]+|[*\s]+$/g, '').slice(0, 90), desc: (desc || '').slice(0, 200) });
    }
    if (!out.length) { say('לא הצלחתי לחלק לפרקים. נסו שוב'); return; }
    out.sort((x, y) => x.t - y.t); v.chapters = out; keepFor(v); count('voice_chapters');
  } catch (e) { say(friendly(e)); }   // 6.10.11: גם כשאין תשובה טובה או שלא אישרו שליחה, הכפתור חוזר (לפני: נשאר נעול על "מחלק לפרקים…")
  finally { if (V === v) { renderIns(); drawLine(); } }
}
async function makeCards() {
  const b = root.querySelector('#vxCardsGo'); if (b) { b.disabled = true; b.textContent = 'מכין כרטיסיות…'; }
  const v = V;
  try {
    const a = await askRaw('כרטיסיות לחזרה', 'Make 8 to 15 study flashcards from the most important content of the transcript. Output ONLY lines, one per card, exactly in this format:\nQ: question || A: short answer [mm:ss]\nThe time is where the answer is said. Write in the language of the transcript. No other text.');
    if (a == null) return;
    const cards = [];
    for (const line of a.split(/\n+/)) {
      const m = /(?:Q|ש)\s*[:：]\s*(.+?)\s*\|\|\s*(?:A|ת)\s*[:：]\s*(.+)/i.exec(line); if (!m) continue;
      const tm = /\[(\d{1,2}:\d{2}(?::\d{2})?)\]\s*$/.exec(m[2]);
      cards.push({ q: m[1].trim().slice(0, 300), a: m[2].replace(/\s*\[[\d:]+\]\s*$/, '').trim().slice(0, 500), t: tm ? tsec(tm[1]) : null });
    }
    if (!cards.length) { say('לא הצלחתי להכין כרטיסיות. נסו שוב'); return; }
    v.cards = cards; keepFor(v); count('voice_cards');
  } catch (e) { say(friendly(e)); }
  finally { if (V === v) renderIns(); }
}
/* 6.7: a quiz from the recording (and from a whole folder of recordings) */
const QUIZ_ASK = (n, many) => `Make a quiz of ${n} multiple-choice questions that check understanding of the most important content${many ? ' of all the recordings' : ''}. Output ONLY blocks separated by an empty line, each exactly in this format:
Q: question
A) option
B) option
C) option
D) option
ANSWER: the correct letter | one short sentence why ${many ? '[recording number, mm:ss] — for example [2, 14:05] — where it is said' : '[mm:ss] where it is said'}
Make the wrong options believable. Write in the language of the transcript. No other text.`;
function parseQuiz(a) {
  const qs = [];
  for (const block of String(a || '').split(/\n\s*\n/)) {
    const q = /(?:Q|ש)\s*[:：]\s*(.+)/i.exec(block); if (!q) continue;
    const opts = [...block.matchAll(/^\s*([A-Dא-ד])[).]\s*(.+)$/gm)].map(m => ({ k: m[1].toUpperCase(), t: m[2].trim().slice(0, 300) }));
    const an = /(?:ANSWER|תשובה)\s*[:：]\s*([A-Dא-ד])\s*\|?\s*(.*)/i.exec(block);
    if (opts.length < 2 || !an) continue;
    let why = an[2] || '', t = null, rec = null;
    const tm = /\[\s*(?:(?:הקלטה|recording)?\s*(\d+)\s*[,،]\s*)?(\d{1,2}:\d{2}(?::\d{2})?)\s*\]/i.exec(why);
    if (tm) { t = tsec(tm[2]); rec = tm[1] ? +tm[1] : null; why = why.replace(tm[0], '').trim(); }
    qs.push({ q: q[1].trim().slice(0, 400), opts, right: an[1].toUpperCase(), why: why.slice(0, 400), t, rec });
  }
  return qs;
}
// picks: {question index: letter}, kept on the transcript so the quiz stays answered; onTime(t, rec) plays the moment
function drawQuiz(box, qs, picks, onSave, onTime, recName) {
  let got = 0, done = 0;
  box.innerHTML = `<div class="vx-qz-h">${qs.length} שאלות · <b class="sc">לוחצים על התשובה הנכונה</b></div>` + qs.map((x, i) => `<div class="vx-qz" data-i="${i}"><p class="q">${i + 1}. ${esc(x.q)}</p>${x.opts.map(o => `<button type="button" class="o" data-k="${esc(o.k)}">${esc(o.t)}</button>`).join('')}<p class="why" hidden></p></div>`).join('');
  const score = () => { box.querySelector('.sc').textContent = `${got} מתוך ${done} נכונות` + (done === qs.length ? (got === qs.length ? ' · מושלם!' : got >= qs.length * 0.7 ? ' · יפה מאוד' : ' · כדאי לעבור שוב על ההקלטה') : ''); };
  const pick = (b, keep) => {
    const card = b.closest('.vx-qz'); if (card.dataset.done) return; card.dataset.done = 1;
    const x = qs[+card.dataset.i], ok = b.dataset.k === x.right; done++; if (ok) got++;
    if (keep) { picks[card.dataset.i] = b.dataset.k; onSave && onSave(); }
    card.querySelectorAll('button.o').forEach(o => { o.disabled = true; if (o.dataset.k === x.right) o.classList.add('right'); });
    if (!ok) b.classList.add('wrong');
    const w = card.querySelector('.why'); w.hidden = false;
    w.innerHTML = (ok ? '✓ נכון. ' : '✗ לא נכון. ') + esc(x.why) + (x.t != null ? ` <button type="button" class="tm" dir="ltr">${x.rec && recName ? esc(recName(x.rec)) + ' · ' : ''}${clock(x.t)} ▶</button>` : '');
    const tb = w.querySelector('.tm'); if (tb) tb.onclick = () => onTime && onTime(x.t, x.rec);
    score();
  };
  box.addEventListener('click', e => { const b = e.target.closest('button.o'); if (b) pick(b, true); });
  for (const [i, k] of Object.entries(picks || {})) { const b = box.querySelector(`.vx-qz[data-i="${i}"] button.o[data-k="${k}"]`); if (b) pick(b, false); }
}
async function makeQuiz() {
  const b = root.querySelector('#vxQuizGo'); if (b) { b.disabled = true; b.textContent = 'מכין בוחן…'; }
  const v = V;
  try {
    const a = await askRaw('בוחן', QUIZ_ASK(V.duration > 1800 ? 10 : 7, false));
    if (a == null) return;
    const qs = parseQuiz(a);
    if (!qs.length) { say('לא הצלחתי להכין בוחן. נסו שוב'); return; }
    v.quiz = qs; v.quizPicks = {}; keepFor(v); count('voice_quiz');
  } catch (e) { say(friendly(e)); }
  finally { if (V === v) renderIns(); }
}
function drawCards(box) {
  box.innerHTML = '';
  V.cards.forEach(c => {
    const d = el('button', 'vx-fc', `<span class="q">${esc(c.q)}</span><span class="a">${esc(c.a)}${c.t != null ? ` <i dir="ltr">${clock(c.t)}</i>` : ''}</span>`);
    d.setAttribute('aria-expanded', 'false');
    d.onclick = e => { if (e.target.closest('i') && c.t != null) { playFrom(c.t); return; } const o = d.getAttribute('aria-expanded') === 'true'; d.setAttribute('aria-expanded', String(!o)); };
    box.append(d);
  });
}
function renderIns0() {
  const box = root.querySelector('#vxIns'); if (!box) return;
  const a = V.analysis;
  if (!a) {
    box.innerHTML = SMART_CLOUD ? `<div class="vx-card vx-cloud"><h3>${ico.spark}סיכום חכם</h3><p class="vx-hint">סיכום, נקודות עיקריות, משימות, תאריכים ליומן והודעת המשך. רק אם תבקשו: הטקסט (בלי השמע) נשלח לעיבוד ב-Google Gemini.</p><div class="vx-acts"><button class="vx-btn pri" id="vxAnalyze">${ico.spark}לסכם את התמליל</button></div></div>
      <div class="vx-card"><h3>${ico.lock}מה נשאר במכשיר</h3><p class="vx-hint">השמע, התמלול והעריכה נעשים כאן בלבד. אפשר לייצא ל-Word, ל-PDF או לכתוביות בלי שום שליחה.</p></div>`
      : `<div class="vx-card"><h3>${ico.lock}הכול במכשיר</h3><p class="vx-hint">השמע, התמלול והעריכה נעשים כאן בלבד. הייצוא ל-Word, ל-PDF ולכתוביות בתפריט ״ייצוא ושיתוף״.</p></div>`;
    const b = box.querySelector('#vxAnalyze'); if (b) b.onclick = reanalyze;
    return; // (chapters and study cards are added below by renderIns)
  }
  const list = (arr, cls) => arr && arr.length ? `<ul${cls ? ` class="${cls}"` : ''}>${arr.map(x => `<li>${esc(x)}</li>`).join('')}</ul>` : '';
  const tasks = (a.tasks || []).map((t, k) => `<div class="vx-task${V.tasksDone[k] ? ' done' : ''}"><input type="checkbox" data-k="${k}"${V.tasksDone[k] ? ' checked' : ''} aria-label="בוצע"><div class="d"><span>${esc(t.what)}</span>${t.who || t.when ? `<small>${esc([nameFor(t.who), t.when].filter(Boolean).join(' · '))}</small>` : ''}</div>${t.date ? `<button class="vx-ic" data-cal="t${k}" title="הוספה ליומן">${ico.cal}</button>` : ''}</div>`).join('');
  const dates = (a.dates || []).map((d, k) => `<div class="vx-task"><div class="d"><span>${esc(d.what)}</span><small>${esc([d.date ? fmtDate(d.date) : '', d.time].filter(Boolean).join(' · '))}</small></div>${d.date ? `<button class="vx-ic" data-cal="d${k}" title="הוספה ליומן">${ico.cal}</button>` : ''}</div>`).join('');
  box.innerHTML = `
    <div class="vx-card"><h3>בקצרה</h3><p>${esc(a.summary || '')}</p>${a.tone ? `<p class="vx-hint" style="margin-top:6px">אווירה: ${esc(a.tone)}</p>` : ''}</div>
    ${a.points && a.points.length ? `<div class="vx-card"><h3>הנקודות העיקריות</h3>${list(a.points)}</div>` : ''}
    ${a.decisions && a.decisions.length ? `<div class="vx-card"><h3>מה סוכם</h3>${list(a.decisions)}</div>` : ''}
    ${tasks ? `<div class="vx-card"><h3>משימות</h3>${tasks}</div>` : ''}
    ${dates ? `<div class="vx-card"><h3>תאריכים ופגישות</h3>${dates}${(a.dates || []).filter(d => d.date).length + (a.tasks || []).filter(t => t.date).length > 1 ? `<div class="vx-acts"><button class="vx-btn sm" data-cal="all">${ico.cal}הכול ליומן</button></div>` : ''}</div>` : ''}
    ${a.facts && a.facts.length ? `<div class="vx-card"><h3>פרטים לשמור</h3>${list(a.facts)}</div>` : ''}
    ${a.questions && a.questions.length ? `<div class="vx-card"><h3>נשאר פתוח</h3>${list(a.questions)}</div>` : ''}
    ${a.followup ? `<div class="vx-card"><h3>הודעת המשך מוכנה</h3><div class="vx-msg" id="vxFollow" contenteditable="${CE}" dir="auto">${esc(a.followup)}</div>
      <div class="vx-acts"><button class="vx-btn sm" data-f="wa">${ico.wa}וואטסאפ</button><button class="vx-btn sm" data-f="mail">מייל</button><button class="vx-btn sm" data-f="copy">${ico.copy}העתקה</button></div></div>` : ''}
    <div class="vx-acts" style="margin-top:6px"><button class="vx-btn sm" id="vxMinutes">פרוטוקול ל-Word</button><button class="vx-btn sm" id="vxRe">${ico.spark}לסכם מחדש</button></div>`;
  box.querySelectorAll('.vx-task input').forEach(c => c.onchange = () => { V.tasksDone[c.dataset.k] = c.checked; c.closest('.vx-task').classList.toggle('done', c.checked); save(); });
  box.querySelectorAll('[data-cal]').forEach(b => b.onclick = () => calendar(b.dataset.cal));
  const fol = box.querySelector('#vxFollow');
  if (fol) fol.oninput = () => { V.analysis.followup = fol.innerText; save(); };
  box.querySelectorAll('[data-f]').forEach(b => b.onclick = () => {
    const t = (fol && fol.innerText) || a.followup;
    if (b.dataset.f === 'wa') window.open('https://wa.me/?text=' + encodeURIComponent(t), '_blank', 'noopener');
    else if (b.dataset.f === 'mail') location.href = 'mailto:?subject=' + encodeURIComponent(V.title) + '&body=' + encodeURIComponent(t);
    else copy(t);
  });
  box.querySelector('#vxMinutes').onclick = minutesDocx;
  box.querySelector('#vxRe').onclick = reanalyze;
}
const nameFor = who => { if (!who) return ''; const m = String(who).match(/spk_\d+/); return m && V.speakers[m[0]] ? spkName(V, m[0]) : who; };
const fmtDate = d => { try { const x = new Date(d + 'T12:00:00'); return isNaN(x) ? d : x.toLocaleDateString('he-IL', { weekday: 'short', day: 'numeric', month: 'short' }); } catch (_) { return d; } };
async function reanalyze() {
  if (!cloudOk('סיכום התמליל')) return;
  const box = root.querySelector('#vxIns');
  box.innerHTML = '<div class="vx-wait"><i></i>קורא את השיחה ומסכם…</div>';
  const v = V;
  try {
    const r = await call('analyze', { transcript: forAi(V), kind: V.kind });
    if (V !== v) { applyAnalysis(v, r.analysis); keepFor(v); return; }   // 6.10.9
    applyAnalysis(V, r.analysis); save(true); renderSpeakers(); renderLines(); renderIns();
    if (V.namedNote) { say(V.namedNote); delete V.namedNote; }
  } catch (e) { say(friendly(e)); if (V === v) renderIns(); }
}

/* ---------------- ask ---------------- */
function renderAsk() {
  const box = root.querySelector('#vxAsk'); if (!box) return;
  if (!SMART_CLOUD) { box.innerHTML = ''; return; }
  box.innerHTML = `<p class="vx-hint">שאלות על התמליל. התשובות מגיעות מ-Google Gemini על סמך הטקסט בלבד (בלי השמע).</p><div class="vx-sugg">${['מה הנושאים העיקריים?', 'הכן לי סיכום ללמידה למבחן', 'מה המשימות שנאמרו?', 'הסבר במילים פשוטות את החלק המרכזי'].map(q => `<button class="vx-btn sm" data-q="${esc(q)}">${esc(q)}</button>`).join('')}</div>
    <div class="vx-chat" id="vxChat"></div>
    <div class="vx-ask"><textarea id="vxAskIn" rows="1" placeholder="שאלה על השיחה…" aria-label="שאלה על השיחה"></textarea><button class="vx-btn pri" id="vxAskGo">שאלה</button></div>`;
  const chat = box.querySelector('#vxChat');
  V.chat.forEach(h => chat.append(qa(h.q, h.a)));
  const ta = box.querySelector('#vxAskIn');
  ta.oninput = () => { ta.style.height = 'auto'; ta.style.height = Math.min(140, ta.scrollHeight) + 'px'; };
  ta.onkeydown = e => { if (e.key === 'Enter' && !e.shiftKey) { e.preventDefault(); askGo(); } };
  box.querySelector('#vxAskGo').onclick = () => askGo();
  box.querySelectorAll('[data-q]').forEach(b => b.onclick = () => askGo(b.dataset.q));
}
function qa(q, a) {
  const w = el('div'); w.style.display = 'grid'; w.style.gap = '6px';
  w.append(el('div', 'vx-q', esc(q)));
  const an = el('div', 'vx-a'); an.setAttribute('dir', 'auto');
  if (a == null) an.innerHTML = '<div class="vx-wait" style="padding:0"><i></i>מחפש בשיחה…</div>';
  else setAnswer(an, a);
  w.append(an); return w;
}
function setAnswer(an, a) {
  an.innerHTML = esc(a).replace(/\[(\d{1,2}:\d{2}(?::\d{2})?)\]/g, (m, t) => `<a data-t="${t}" title="השמעה מהרגע הזה">${t}</a>`);
  an.querySelectorAll('a[data-t]').forEach(x => x.onclick = () => { const p = x.dataset.t.split(':').map(Number); playFrom(p.reduce((s, v) => s * 60 + v, 0)); });
  const c = el('button', 'vx-ic', ico.copy); c.title = 'העתקה'; c.style.float = 'left'; c.onclick = () => copy(a); an.prepend(c);
}
async function askGo(q) {
  const ta = root.querySelector('#vxAskIn');
  q = String(q || ta.value).trim(); if (!q) return;
  if (!cloudOk('שאלה על התמליל')) return;
  ta.value = ''; ta.style.height = 'auto';
  const chat = root.querySelector('#vxChat'); const node = qa(q, null); chat.append(node); node.scrollIntoView({ block: 'end' });
  const v = V;
  try {
    const r = await call('ask', { transcript: forAi(V), question: q, history: V.chat.slice(-6) });
    setAnswer(node.querySelector('.vx-a'), r.answer || '');
    v.chat.push({ q, a: r.answer || '' }); keepFor(v); count('voice_ask');   // 6.10.9: נשמר בתמליל ששאל
  } catch (e) { node.querySelector('.vx-a').textContent = friendly(e); }
}

/* ---------------- translation ---------------- */
function trMenu(anchor) {
  const m = menu(anchor);
  m.innerHTML = `<div class="cap">תרגום מתחת לכל שורה</div>` + Object.entries(TR_TARGETS).map(([k, v]) => `<button data-l="${k}">${SHOW_TR === k ? '✓ ' : ''}${v}</button>`).join('') + (SHOW_TR ? '<hr><button data-l="">בלי תרגום</button>' : '');
  m.querySelectorAll('[data-l]').forEach(b => b.onclick = async () => {
    closeMenu(); const l = b.dataset.l;
    // 6.10.13: שורה שתורגמה למחרוזת ריקה היא "תורגמה" (מחרוזת), ורק null/undefined חסרה. לפני: נשלחה שוב בכל פעם
    const done = x => typeof x === 'string';
    if (l && !(V.tr[l] && V.segments.every((s, i) => done(V.tr[l][i]))) && !cloudOk('תרגום התמליל')) return;
    if (!l) { SHOW_TR = ''; renderLines(); updTrBtn(); return; }
    const have = V.tr[l];
    const missing = V.segments.map((s, i) => have && done(have[i]) ? null : i).filter(i => i != null);
    if (missing.length) {
      const btn = root.querySelector('#vxTrBtn'); btn.disabled = true; btn.textContent = 'מתרגם…';
      const v = V;
      try {
        const arr = have || new Array(v.segments.length).fill(null);
        // 6.10.12: השרת מתרגם עד 3000 שורות בבקשה: נשלח במנות, אחרת השורות שאחרי 3000 נשארו בלי תרגום בשקט. מנה שתורגמה נשמרת מיד
        for (let o = 0; o < missing.length; o += 3000) {
          const part = missing.slice(o, o + 3000);
          if (missing.length > 3000) btn.textContent = 'מתרגם… ' + Math.round(o / missing.length * 100) + '%';
          const r = await call('translate', { target: l, segments: part.map(i => v.segments[i].text) });
          part.forEach((i, k) => { const t = (r.segments || [])[k]; arr[i] = t == null ? null : String(t); });   // 6.10.13: '' נשמר כ-'' (תורגם), חסר נשאר null
          v.tr[l] = arr; keepFor(v);   // 6.10.9: התרגום נשמר בתמליל שתורגם
        }
        count('voice_translate');
      } catch (e) { say(friendly(e)); btn.disabled = false; updTrBtn(); return; }
      btn.disabled = false;
      if (V !== v) return;
    }
    SHOW_TR = l; renderLines(); updTrBtn();
  });
}
const updTrBtn = () => { const b = root.querySelector('#vxTrBtn'); if (b) b.textContent = SHOW_TR ? 'תרגום: ' + TR_TARGETS[SHOW_TR] : 'תרגום'; };

/* ---------------- the player: synced highlight + speaker timeline ---------------- */
let raf = 0, cv = null;
function setupPlayer(s) {
  stopAudio();
  const old = root.querySelector('.vx-player,.vx-noaudio'); if (old) old.remove();
  wireLines();
  if (!V.blob) { const n = el('div', 'vx-noaudio', 'השמע של התמליל הזה לא שמור במכשיר, לכן אין השמעה'); s.append(n); return; }
  audioUrl = URL.createObjectURL(V.blob);
  audioEl = new Audio(); audioEl.preload = 'metadata'; audioEl.src = audioUrl;
  const p = el('div', 'vx-player');
  p.innerHTML = `<div class="vx-pl-ctl"><button class="bw" title="10 שניות אחורה" aria-label="10 שניות אחורה">${ico.bwd}</button><button class="pp" title="השמעה (רווח)" aria-label="השמעה">${ico.play}</button><button class="fw" title="10 שניות קדימה" aria-label="10 שניות קדימה">${ico.fwd}</button></div>
    <div class="vx-pl-line"><canvas aria-label="ציר הזמן לפי דוברים"></canvas><div class="vx-pl-time"><span class="cur">0:00</span><span class="dur">${clock(V.duration)}</span></div></div>
    <div class="vx-pl-end"><button class="spd" title="מהירות">1×</button><button class="skp" aria-pressed="false" title="דילוג על שתיקות ארוכות בזמן ההשמעה">דילוג על שקט</button><button class="fol" aria-pressed="true" title="גלילה אחרי ההשמעה">עוקב</button></div>`;
  s.append(p);
  cv = p.querySelector('canvas');
  p.querySelector('.pp').onclick = togglePlay;
  p.querySelector('.bw').onclick = () => seek(audioEl.currentTime - 10);
  p.querySelector('.fw').onclick = () => seek(audioEl.currentTime + 10);
  const sp = p.querySelector('.spd'), speeds = [1, 1.25, 1.5, 1.75, 2, 0.75];
  sp.onclick = () => { const k = (speeds.indexOf(audioEl.playbackRate) + 1) % speeds.length; audioEl.playbackRate = speeds[k]; sp.textContent = speeds[k] + '×'; };
  const skp = p.querySelector('.skp'); skp.setAttribute('aria-pressed', String(SKIP));
  skp.onclick = () => { SKIP = !SKIP; skp.setAttribute('aria-pressed', String(SKIP)); try { prefs.skip = SKIP; wr(PREF_KEY, prefs); } catch (_) {} say(SKIP ? 'שתיקות של יותר משנייה וחצי ידולגו' : 'ההשמעה רצה כרגיל'); };
  const fol = p.querySelector('.fol'); fol.setAttribute('aria-pressed', String(FOLLOW));
  fol.onclick = () => { FOLLOW = !FOLLOW; fol.setAttribute('aria-pressed', String(FOLLOW)); };
  audioEl.onplay = () => { p.querySelector('.pp').innerHTML = ico.pause; loop(); };
  audioEl.onpause = audioEl.onended = () => { p.querySelector('.pp').innerHTML = ico.play; cancelAnimationFrame(raf); tick(); };
  audioEl.onloadedmetadata = () => { if (isFinite(audioEl.duration) && audioEl.duration > 0) { if (!V.duration) { V.duration = audioEl.duration; save(); } p.querySelector('.dur').textContent = clock(audioEl.duration); } drawLine(); };
  // the timeline runs right → left, like the text
  let dragging = false;
  const at = e => { const r = cv.getBoundingClientRect(); const x = (e.touches ? e.touches[0].clientX : e.clientX); return Math.max(0, Math.min(1, (r.right - x) / r.width)) * dur(); };
  cv.onpointerdown = e => { dragging = true; cv.setPointerCapture(e.pointerId); seek(at(e)); };
  cv.onpointermove = e => { if (dragging) seek(at(e)); };
  cv.onpointerup = () => { dragging = false; };
  new ResizeObserver(drawLine).observe(cv);
  drawLine();
}
const dur = () => (audioEl && isFinite(audioEl.duration) && audioEl.duration > 0) ? audioEl.duration : (V && V.duration) || 1;
function drawLine() {
  if (!cv || !V) return;
  const r = cv.getBoundingClientRect(), dpr = devicePixelRatio || 1;
  cv.width = Math.max(1, r.width * dpr); cv.height = Math.max(1, r.height * dpr);
  const g = cv.getContext('2d'), W = cv.width, H = cv.height, D = dur();
  g.clearRect(0, 0, W, H);
  g.fillStyle = 'rgba(255,255,255,.12)'; g.fillRect(0, H * .3, W, H * .4);
  for (const s of V.segments) {
    if (s.start == null) continue;
    const a = s.start / D, b = (s.end != null ? s.end : s.start + 3) / D;
    g.fillStyle = (V.speakers[s.spk] || {}).color || '#888';
    g.fillRect(W - b * W, H * .3, Math.max(1.5 * dpr, (b - a) * W), H * .4);
  }
  // 6.0: starred moments (a small star mark above the line) and the chapters (thin white ticks)
  g.fillStyle = '#FFD43B';
  for (const s of V.segments) if (s.star && s.start != null) { const x = W - (s.start / D) * W; g.beginPath(); g.moveTo(x, H * .28); g.lineTo(x - 4 * dpr, 0); g.lineTo(x + 4 * dpr, 0); g.closePath(); g.fill(); }
  g.fillStyle = 'rgba(255,255,255,.75)';
  for (const c of V.chapters || []) if (c.t > 0) g.fillRect(W - (c.t / D) * W - 0.5 * dpr, H * .72, 1.5 * dpr, H * .28);
  if (audioEl) {
    const x = W - (audioEl.currentTime / D) * W;
    g.fillStyle = '#FFD43B'; g.fillRect(x - 1.5 * dpr, 0, 3 * dpr, H);
  }
}
function loop() { tick(); raf = requestAnimationFrame(loop); }
let lastWord = null;
function tick() {
  if (!audioEl || !V) return;
  const t = audioEl.currentTime;
  const c = root.querySelector('.vx-pl-time .cur'); if (c) c.textContent = clock(t);
  drawLine();
  // the line being said now
  const segs = V.segments; let lo = 0, hi = segs.length - 1, k = -1;
  while (lo <= hi) { const m = (lo + hi) >> 1; if (segs[m].start != null && segs[m].start <= t + 0.15) { k = m; lo = m + 1; } else hi = m - 1; }
  if (k !== activeIdx) markActive(k);
  // 6.0: skipping silence — between the end of one line and the start of the next, more than 1.5 s of nothing is jumped over
  if (SKIP && !audioEl.paused && k >= -1) {
    const cur = segs[k], nx = segs[k + 1];
    const endCur = cur ? (cur.end != null ? cur.end : cur.start + 2) : 0;
    if (nx && nx.start != null && t > endCur + 0.25 && nx.start - t > 1.5) { audioEl.currentTime = nx.start - 0.25; return; }
  }
  // the word being said now
  if (lastWord) { lastWord.classList.remove('on'); lastWord = null; }
  const s = segs[k];
  const sw = s && !FIND.q ? wordsOf(s) : null;
  if (sw) {
    let wi = -1; for (let j = 0; j < sw.length; j++) { if (sw[j][1] != null && sw[j][1] <= t) wi = j; else if (sw[j][1] != null) break; }
    if (wi >= 0) { const w = root.querySelector(`.vx-ln[data-i="${k}"] .w[data-k="${wi}"]`); if (w) { w.classList.add('on'); lastWord = w; } }
  }
}
function markActive(k, noScroll) {
  const prev = root.querySelector('.vx-ln.on'); if (prev) prev.classList.remove('on');
  activeIdx = k; if (k < 0) return;
  const row = root.querySelector(`.vx-ln[data-i="${k}"]`); if (!row) return;
  row.classList.add('on');
  if (FOLLOW && !noScroll && audioEl && !audioEl.paused && !(document.activeElement && document.activeElement.closest && document.activeElement.closest('.vx-ln .vx-tx'))) row.scrollIntoView({ block: 'center', behavior: 'smooth' });
}
function togglePlay() { if (!audioEl) return; if (audioEl.paused) audioEl.play().catch(() => say('לא הצלחתי להשמיע את הקובץ')); else audioEl.pause(); }
function seek(t) { if (!audioEl) return; audioEl.currentTime = Math.max(0, Math.min(dur() - 0.05, t)); tick(); }
function playFrom(t) { if (!audioEl) { say('אין השמעה לתמליל הזה'); return; } if (t == null) return; seek(Math.max(0, t - 0.3)); audioEl.play().catch(() => {}); }
function stopAudio() { cancelAnimationFrame(raf); if (audioEl) { audioEl.pause(); audioEl.src = ''; audioEl = null; } if (audioUrl) { URL.revokeObjectURL(audioUrl); audioUrl = ''; } cv = null; }

/* ---------------- recording: the text is written on the device while recording ---------------- */
// the screen before recording: nothing is recorded until the button is pressed
function recReady() {
  if (REC.mr && REC.mr.state !== 'inactive') { show('rec'); return; }
  show('rec');
  const s = root.querySelector('#vxRec');
  s.innerHTML = `<div class="vx-rec"><div class="tm" aria-hidden="true">0:00</div><div class="st">מוכן להקליט</div>
    <div class="ctl" style="margin:26px 0 8px"><button class="big" id="vxRecGo" title="התחלת הקלטה" aria-label="התחלת הקלטה">${ico.mic}</button></div>
    <p style="font-weight:700;margin:6px 0 18px">התחלת הקלטה</p>
    <div class="vx-row" style="justify-content:center;gap:8px;margin-bottom:8px"><label for="vxRecSpk" class="vx-hint">כמה מדברים?</label><select id="vxRecSpk" class="vx-btn sm">${SPK.map(([k, v]) => `<option value="${k}"${String(prefs.spk) === k ? ' selected' : ''}>${v}</option>`).join('')}</select></div>
    <div class="vx-row" style="justify-content:center;gap:8px"><label for="vxRecLang" class="vx-hint">שפת הדיבור</label><select id="vxRecLang" class="vx-btn sm">${Object.entries(LANG_NAMES).map(([k, v]) => `<option value="${k}"${(prefs.lang || 'he') === k ? ' selected' : ''}>${v}</option>`).join('')}</select></div>
    <p class="vx-hint" style="margin-top:18px">${ico.lock} ההקלטה והתמלול נשארים במכשיר. כדאי להניח את הטלפון קרוב למי שמדבר.</p>
    <button class="vx-btn" id="vxRecBack" style="margin-top:6px">חזרה</button></div>`;
  s.querySelector('#vxRecLang').onchange = e => { prefs.lang = e.target.value; wr(PREF_KEY, prefs); };
  s.querySelector('#vxRecSpk').onchange = e => { prefs.spk = e.target.value; wr(PREF_KEY, prefs); };
  s.querySelector('#vxRecGo').onclick = startRec;
  s.querySelector('#vxRecBack').onclick = () => show('new');
}
const REC = { mr: null, chunks: [], stream: null, t0: 0, acc: 0, timer: 0, cutT: 0, an: null, ac: null, node: null, lock: null, mime: '', pend: [], pendLen: 0, off: 0, floor: [], segs: [], chain: null, engine: null, engineOk: false, lang: 'he', kind: 'lesson', cancel: false, dur: 0 };
// 6.10.11: לחיצה כפולה לא פותחת שני מיקרופונים ושני מקליטים (כמו המצלמה בסורק)
async function startRec() {
  if (REC.starting || (REC.mr && REC.mr.state !== 'inactive')) return;
  REC.starting = true;
  try { return await startRec2(); } finally { REC.starting = false; }
}
async function startRec2() {
  if (!consentOk()) return;
  if (!navigator.mediaDevices || !window.MediaRecorder) { say('הדפדפן הזה לא יכול להקליט. נסו Chrome, Edge או Safari מעודכן'); return; }
  // 5.9.6: with several speakers the voices are kept natural (noise suppression and automatic volume
  // make all voices sound alike, and the speakers are then harder to tell apart)
  const many = String(prefs.spk || 'auto') !== '1';
  try { REC.stream = await navigator.mediaDevices.getUserMedia({ audio: many ? { echoCancellation: true, noiseSuppression: false, autoGainControl: false, channelCount: 1 } : { echoCancellation: true, noiseSuppression: true, autoGainControl: true, channelCount: 1 } }); }
  catch (e) { say(e && e.name === 'NotAllowedError' ? 'צריך לאשר גישה למיקרופון כדי להקליט' : 'לא נמצא מיקרופון'); return; }
  const types = ['audio/webm;codecs=opus', 'audio/ogg;codecs=opus', 'audio/mp4', 'audio/webm'];
  REC.mime = types.find(t => MediaRecorder.isTypeSupported && MediaRecorder.isTypeSupported(t)) || '';
  REC.mr = new MediaRecorder(REC.stream, REC.mime ? { mimeType: REC.mime, audioBitsPerSecond: 48000 } : undefined);
  // 6.10.12: gen = מספר ההקלטה. הקלטה קודמת שעוד נשמרת (finishRec מחכה ל-chain) לא כותבת לשדות של החדשה
  Object.assign(REC, { gen: (REC.gen || 0) + 1, chunks: [], acc: 0, pend: [], pendLen: 0, off: 0, floor: [], segs: [], chain: Promise.resolve(), engineOk: false, spec: null, cancel: false, abandon: false, stopping: false, dur: 0, marks: [], lang: prefs.lang || 'he', kind: prefs.kind, spk: String(prefs.spk || 'auto') });
  REC.mr.ondataavailable = e => { if (e.data && e.data.size) REC.chunks.push(e.data); };
  REC.mr.onstop = finishRec;
  // 5.9.6: the microphone cut off (a phone call came in, the earphones were taken out): what was recorded is kept
  const tr = REC.stream.getAudioTracks()[0];
  if (tr) tr.onended = () => { if (REC.mr && REC.mr.state !== 'inactive') { say('המיקרופון התנתק. מה שהוקלט עד עכשיו נשמר'); stopRec(); } };
  REC.mr.onerror = e => { console.warn('recorder', e); if (REC.mr && REC.mr.state !== 'inactive') { say('ההקלטה נעצרה. מה שהוקלט עד עכשיו נשמר'); stopRec(); } };
  show('rec');
  const s = root.querySelector('#vxRec');
  s.innerHTML = `<div class="vx-rec"><div class="tm" id="vxRecT">0:00</div><div class="st" id="vxRecS">מקליט</div><canvas id="vxRecC"></canvas>
    <div class="ctl"><button class="vx-btn" id="vxRecP">השהיה</button><button class="big" id="vxRecStop" title="סיום" aria-label="סיום ההקלטה">${ico.stop}</button><button class="vx-btn" id="vxRecX">ביטול</button></div>
    <button class="vx-btn vx-recstar" id="vxRecStar" title="מסמן את הרגע הזה. בתמליל השורה תסומן בכוכב">★ רגע חשוב<span id="vxRecStarN"></span></button>
    <div class="vx-live" id="vxLive" dir="auto" data-empty="הטקסט נכתב כאן תוך כדי ההקלטה, בתוך המכשיר."></div>
    ${String(prefs.spk) !== '1' ? '<p class="vx-hint">הטקסט כאן הוא טיוטה מהירה. בסוף ההקלטה נכתב התמליל המלא, עם הפרדה בין הדוברים.</p>' : ''}
    <p class="vx-hint" id="vxRecE"></p>
    <p class="vx-hint">${ico.lock} ההקלטה והתמלול נשארים במכשיר. המסך יישאר דלוק בזמן ההקלטה. כדאי להניח את הטלפון קרוב למי שמדבר.</p></div>`;
  s.querySelector('#vxRecStop').onclick = stopRec;
  // 6.0: one tap marks the moment (like a bookmark); the transcript shows that line with a star
  s.querySelector('#vxRecStar').onclick = () => {
    const t = (REC.acc + (REC.mr && REC.mr.state === 'recording' ? Date.now() - REC.t0 : 0)) / 1000;
    REC.marks.push(Math.round(t * 10) / 10);
    const n = s.querySelector('#vxRecStarN'); n.textContent = ' · ' + REC.marks.length;
    say('סומן ב-' + clock(t)); try { navigator.vibrate && navigator.vibrate(30); } catch (_) {}
  };
  lawNote(s.querySelector('.vx-rec'));
  s.querySelector('#vxRecX').onclick = () => { if (confirm('למחוק את ההקלטה?')) { REC.cancel = true; stopRec(); } };
  s.querySelector('#vxRecP').onclick = e => {
    if (REC.mr.state === 'recording') { REC.mr.pause(); REC.acc += Date.now() - REC.t0; e.target.textContent = 'המשך'; s.querySelector('#vxRecS').textContent = 'מושהה'; }
    else { REC.mr.resume(); REC.t0 = Date.now(); e.target.textContent = 'השהיה'; s.querySelector('#vxRecS').textContent = 'מקליט'; }
  };
  REC.mr.start(1000); REC.t0 = Date.now();
  // 6.10.9: כל 10 שניות מה שהוקלט נשמר במכשיר (אם האפליקציה נסגרת, ההקלטה לא אובדת)
  Object.assign(REC, { rid: uid(), kp: { saved: 0, seq: 0 }, started: Date.now() }); recLock(REC.rid);   // 6.10.12: kp = מצב הגיבוי של ההקלטה הזו בלבד
  clearInterval(REC.keepT); REC.keepT = setInterval(recKeep, 10000);
  REC.timer = setInterval(() => { const t = (REC.acc + (REC.mr && REC.mr.state === 'recording' ? Date.now() - REC.t0 : 0)) / 1000; const x = root.querySelector('#vxRecT'); if (x) x.textContent = clock(t); }, 250);
  try { REC.lock = await navigator.wakeLock.request('screen'); } catch (_) {}
  capture();
  // the engine starts while the recording runs (the first time it is downloaded)
  const files = {}; const note = root.querySelector('#vxRecE'), g = REC.gen;
  // 6.10.12: המנוע מחזיר את ה-spec של ההקלטה הזו (null אם לא נטען), ומנוע של הקלטה קודמת לא מסמן את החדשה כמוכנה
  REC.engine = engineFor(REC.lang, prefs.quality).then(spec => { if (REC.gen === g) REC.spec = spec; return ASR.load(spec, p => { files[p.file] = p; const { l, t } = progressSum(files); if (t > 2e6 && note) note.textContent = 'מוריד את מנוע התמלול (פעם אחת): ' + Math.round(l / t * 100) + '%'; }).then(() => spec); })
    .then(spec => { if (REC.gen === g) { REC.engineOk = true; if (note) note.textContent = ''; } return spec; }, e => { if (REC.gen === g) { REC.engineOk = false; if (note) note.textContent = 'מנוע התמלול לא נטען (' + friendly(e) + '). ההקלטה נשמרת ותתומלל אחר כך.'; } return null; });
  REC.cutT = setInterval(() => liveCut(false), 1000);
  addEventListener('beforeunload', recGuard);
}
// 6.10.12: גם בזמן שההקלטה נשמרת אחרי "סיום" (REC.fin) האזהרה בסגירה נשארת. לפני: REC.mr התאפס מיד והאזהרה לא פעלה
const recGuard = e => { if ((REC.mr && REC.mr.state !== 'inactive') || REC.fin > 0) { e.preventDefault(); e.returnValue = ''; } };
// 6.10.9: שומר במכשיר את החלקים החדשים של ההקלטה ואת פרטיה
function recKeep() {
  const rid = REC.rid; if (!rid) return;
  const mime = (REC.mr && REC.mr.mimeType) || REC.mime || 'audio/webm';
  const dur = REC.dur || (REC.acc + (REC.mr && REC.mr.state === 'recording' ? Date.now() - REC.t0 : 0)) / 1000;   /* 6.10.11: בגיבוי האחרון: האורך שנמדד בסיום */
  /* 6.10.12: הפרטים נלקחים עכשיו, והחלק הבא נחשב רק אחרי שהגיבוי הקודם נגמר (kp וה-chunks של ההקלטה הזו). לפני: גיבוי שחיכה
     לקודם כתב שוב את אותם חלקים (השמע שוחזר כפול), והקלטה חדשה שהתחילה בינתיים דרסה את p000000 של הקודמת */
  const K = REC.kp, chunks = REC.chunks, meta = { rid, meta: true, mime, lang: REC.lang, kind: REC.kind, spk: REC.spk, marks: (REC.marks || []).slice(), dur, started: REC.started, alive: Date.now() };
  let p = Promise.resolve(REC.keepP).catch(() => {}).then(() => DB.recPut(rid, 'm', meta)).then(() => {
    const n = chunks.length; if (n <= K.saved) return;
    return DB.recPut(rid, 'p' + String(K.seq).padStart(6, '0'), { rid, blob: new Blob(chunks.slice(K.saved, n), { type: mime.split(';')[0] }) }).then(() => { K.seq++; K.saved = n; });
  });
  REC.keepP = p = p.catch(e => console.warn('rec keep', e));
  return p;
}
// 6.10.9: ההקלטה נשמרה (או נמחקה) כרגיל: החלקים הזמניים נמחקים
const recDone = rid => { if (rid) Promise.resolve(REC.keepP).then(() => DB.recClear(rid)).catch(() => {}).then(() => recUnlock(rid)); };
/* 6.10.11: כל עוד ההקלטה שייכת ללשונית הזו (מקליטה, או מחכה בתור לתמלול) היא מחזיקה מנעול בשמה,
   ולשונית אחרת לא תשחזר אותה כאילו נקטעה. הלשונית נסגרה או קרסה: המנעול משתחרר מעצמו */
const recLocks = new Map();
function recLock(rid) {
  let free; const p = new Promise(r => { free = r; }); recLocks.set(rid, free);
  try { if (navigator.locks) navigator.locks.request('siman-rec-' + rid, () => p).catch(() => {}); } catch (_) {}
}
const recUnlock = rid => { const free = recLocks.get(rid); recLocks.delete(rid); if (free) free(); };
// 6.10.12: מוריד הקלטה כקובץ כשאין מקום לשמור אותה באפליקציה (true = ההורדה התחילה)
function dlFile(f, name) {
  try { const a = document.createElement('a'); a.href = URL.createObjectURL(f); a.download = name; document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 60000); return true; } catch (_) { return false; }
}
// the microphone is also read as raw sound (16 kHz) for the engine; the recording file is for listening
function capture() {
  try {
    REC.ac = new (window.AudioContext || window.webkitAudioContext)();
    if (REC.ac.resume) REC.ac.resume();
    const src = REC.ac.createMediaStreamSource(REC.stream);
    REC.an = REC.ac.createAnalyser(); REC.an.fftSize = 1024; src.connect(REC.an);
    const node = REC.ac.createScriptProcessor(4096, 1, 1), mute = REC.ac.createGain(); mute.gain.value = 0;
    node.onaudioprocess = e => {
      if (!REC.mr || REC.mr.state !== 'recording') return;
      const y = resample(e.inputBuffer.getChannelData(0), REC.ac.sampleRate, SR);
      const copy = new Float32Array(y); REC.pend.push(copy); REC.pendLen += copy.length;
    };
    src.connect(node); node.connect(mute); mute.connect(REC.ac.destination); REC.node = node;
    const c = root.querySelector('#vxRecC'), data = new Uint8Array(REC.an.fftSize), hist = [];
    const draw = () => {
      if (!REC.an || !c.isConnected) return;
      REC.an.getByteTimeDomainData(data);
      let peak = 0; for (const v of data) peak = Math.max(peak, Math.abs(v - 128) / 128);
      hist.push(REC.mr && REC.mr.state === 'recording' ? peak : 0); if (hist.length > 160) hist.shift();
      const r = c.getBoundingClientRect(), dpr = devicePixelRatio || 1; c.width = r.width * dpr; c.height = r.height * dpr;
      const g = c.getContext('2d'), W = c.width, H = c.height, bw = W / 160;
      g.fillStyle = (getComputedStyle(root).getPropertyValue('--ink') || '').trim() || '#16213A';
      hist.forEach((v, i) => { const h = Math.max(2 * dpr, Math.min(1, v * 2.2) * H); g.fillRect(W - (i + 1) * bw, (H - h) / 2, Math.max(1, bw - 2 * dpr), h); });
      requestAnimationFrame(draw);
    };
    draw();
  } catch (e) { console.warn(e); }
}
// every second: if a pause came after 12+ seconds of sound, that piece goes to the engine
function liveCut(final) {
  if (!REC.pendLen) return;
  const pcm = new Float32Array(REC.pendLen); let o = 0; for (const p of REC.pend) { pcm.set(p, o); o += p.length; }
  const E = energies(pcm);
  for (let i = 0; i < E.length; i += 5) REC.floor.push(E[i]);
  if (REC.floor.length > 4000) REC.floor.splice(0, REC.floor.length - 4000);
  const thr = threshold(REC.floor);
  let e = findCut(E, 0, E.length, thr, final);
  if (!e) { REC.pend = [pcm]; return; }
  if (final && e >= E.length) e = Math.ceil(pcm.length / F);
  const cut = Math.min(pcm.length, e * F);
  const piece = pcm.slice(0, cut), base = REC.off;
  REC.off += cut; REC.pend = cut < pcm.length ? [pcm.slice(cut)] : []; REC.pendLen = pcm.length - cut;
  const sp = speech(E, 0, Math.min(E.length, e), thr);
  if (sp) {
    const audio = piece.slice(sp[0] * F, sp[1] * F), start = (base + sp[0] * F) / SR, end = (base + sp[1] * F) / SR;
    // 6.10.12: הקטע שייך להקלטה הזו (gen, segs, שפה, מנוע). התחילה הקלטה חדשה לפני שהקודמת נשמרה: הקטע לא נכתב לחדשה,
    //   והרשימה מסומנת cut כדי ש-finishRec של הקודמת יתמלל את כל הקובץ מחדש במקום לשמור תמליל חסר
    const g = REC.gen, eng = REC.engine, segs = REC.segs, lang = REC.lang, kind = REC.kind;
    REC.chain = REC.chain.then(async () => {
      const spec = await eng; if (REC.gen !== g) { segs.cut = true; return; } if (!spec || REC.abandon) return;
      // 6.10.11: נשלח עותק, כדי שאם המנוע נסגר באמצע (ביטול של קובץ שמשתמש באותו עובד) אפשר לשלוח את הקטע עוד פעם
      let r; try { r = await ASR.text(audio.slice(), lang, spec); } catch (e) { if (REC.gen !== g) { segs.cut = true; return; } if (!e || e.name !== 'AbortError' || REC.abandon) throw e; r = await ASR.text(audio, lang, spec); }
      const text = clean(r.text, kind);
      if (!text) return;
      segs.push({ spk: 'spk_1', start, end, text });
      if (REC.gen !== g) return;
      const box = root.querySelector('#vxLive') || root.querySelector('#vxWorkLive');
      if (box) { box.append(el('p', '', esc(text))); while (box.children.length > 30) box.firstChild.remove(); box.scrollTop = box.scrollHeight; }
    }).catch(err => { if (REC.gen !== g) segs.cut = true; console.warn(err); });
  }
  if (final && REC.pendLen) liveCut(true);
}
function stopRec() {
  // 6.10.11: לחיצה כפולה על "סיום": stop() מעביר מיד ל-inactive, והלחיצה השנייה הריצה את finishRec עוד לפני החלק האחרון (ואחר כך שוב, עם החלק האחרון בלבד)
  if (!REC.mr || REC.stopping) return;
  REC.stopping = true;
  REC.dur = (REC.acc + (REC.mr.state === 'recording' ? Date.now() - REC.t0 : 0)) / 1000;
  if (REC.mr.state !== 'inactive') REC.mr.stop(); else finishRec();
}
async function finishRec() {
  // 6.8: the "do not close" guard stays until the recording is really saved (before: it was dropped at once, and closing the app while the last sentences were written lost the whole recording without a word)
  // 6.10.12: REC.fin סופר הקלטות שעוד נשמרות. unguard פעם אחת בלבד, ולא מוריד את האזהרה של הקלטה חדשה שכבר רצה
  clearInterval(REC.timer); clearInterval(REC.cutT); REC.fin = (REC.fin || 0) + 1; let guarded = true;
  const unguard = () => { if (!guarded) return; guarded = false; REC.fin--; if (!REC.fin && !REC.mr) removeEventListener('beforeunload', recGuard); };
  // 6.10.11: גיבוי אחרון של כל ההקלטה לפני שמפסיקים לגבות (אם היא מחכה בתור והאפליקציה נסגרת, לא הולכות 10 שניות)
  clearInterval(REC.keepT); REC.stopping = false; if (!REC.cancel) recKeep(); const rid = REC.rid; REC.rid = '';   // 6.10.9
  try { REC.stream.getTracks().forEach(t => t.stop()); } catch (_) {}
  try { REC.node && (REC.node.onaudioprocess = null); REC.ac && REC.ac.close(); } catch (_) {} REC.an = null; REC.node = null;
  try { REC.lock && REC.lock.release(); } catch (_) {} REC.lock = null;
  const mime = (REC.mr && REC.mr.mimeType) || REC.mime || 'audio/webm';
  const chunks = REC.chunks; REC.chunks = []; REC.mr = null;
  if (REC.cancel) { unguard(); recDone(rid); REC.cancel = false; REC.pend = []; REC.pendLen = 0; show('new'); return; }
  if (!chunks.length) { unguard(); recDone(rid); say('לא הוקלט כלום'); show('new'); return; }
  const x = /mp4/.test(mime) ? 'm4a' : /ogg/.test(mime) ? 'ogg' : 'webm';
  const d = new Date(), name = `הקלטה ${d.toLocaleDateString('he-IL')} ${d.toLocaleTimeString('he-IL', { hour: '2-digit', minute: '2-digit' })}.${x}`.replace(/[\\/:]/g, '-');
  const f = new File(chunks, name, { type: mime.split(';')[0] });
  count('voice_record');
  // 6.10.12: כל מה שנקרא אחרי ההמתנה נלקח עכשיו: הקלטה חדשה שמתחילה בינתיים מאפסת את השדות של REC
  const g = REC.gen, dur = REC.dur || null, kind = REC.kind, lang = REC.lang, spk = REC.spk, marks = (REC.marks || []).slice(), live = REC.segs;
  const later = () => { JOB.queue.push({ file: f, opts: { duration: dur, kind, lang, spk, marks: marks.slice(), recId: rid } }); if (!JOB.busy) run(); };
  const mine = () => REC.gen === g && !REC.mr;   // אין הקלטה חדשה על המסך
  // the engine never loaded (e.g. no internet the first time): the file is transcribed later, like any file
  if (!REC.engineOk || spk !== '1') { unguard(); REC.abandon = true; REC.pend = []; REC.pendLen = 0; later(); return; }
  // 6.8: if saving fails (no room on the device), the recording is handed to the person as a file instead of being lost behind a spinner
  const rescue = e => { console.error(e); unguard(); dlFile(f, name); say('לא הצלחתי לשמור את ההקלטה באפליקציה (אולי אין מקום במכשיר). היא ירדה כקובץ: אפשר לתמלל אותו מ"קובץ"'); if (mine()) show('new'); };
  let id;
  try {
  liveCut(true);
  show('work');
  const w = root.querySelector('#vxWork');
  w.innerHTML = `<div class="vx-work"><h2>מסיים לתמלל</h2><div class="f">${esc(name)}</div><div class="vx-wait" style="justify-content:center"><i></i>כותב את המשפטים האחרונים…</div></div>`;
  await REC.chain;
  // 6.10.12: live.cut = הקלטה חדשה התחילה וחלק מהקטעים לא נכתבו: כל הקובץ מתומלל מחדש
  if ((!live.length && (dur || 0) > 3) || live.cut) { unguard(); later(); return; }
  id = uid();
  const segs = normalize(live.sort((a, b) => a.start - b.start));
  const item = { id, title: name.replace(/\.[a-z0-9]+$/i, ''), fileName: name, created: Date.now(), updated: Date.now(), kind, lang, duration: dur,
    segments: segs, speakers: speakersOf(segs, {}), analysis: null, tr: {}, chat: [], tasksDone: {}, status: segs.length ? 'ready' : 'failed', error: segs.length ? '' : 'לא נשמע דיבור בהקלטה', engine: 'local', marks: marks.slice() };
  starMarks(item);
  await DB.putAudio(id, f); await DB.put(item); unguard(); recDone(rid); refreshCount();
  } catch (e) { rescue(e); return; }
  // 6.10.12: הקלטה חדשה רצה: לא מחליפים את המסך שלה
  if (!mine()) { say('ההקלטה הקודמת נשמרה בספרייה'); return; }
  await openItem(id);
}

/* ---------------- library ---------------- */
/* 6.7: course folders — recordings of one course together, and questions or a quiz on the whole folder before an exam.
   A folder is a name on each transcript (it.folder); empty folders are kept in a short list on the device. */
const FOLD_KEY = 'siman.voice.folders';
const FOLD_ICO = '<svg viewBox="0 0 24 24"><path d="M3 7a2 2 0 012-2h4l2 2h8a2 2 0 012 2v8a2 2 0 01-2 2H5a2 2 0 01-2-2z"/></svg>';
let LIBF = '';                       // the folder shown in the library ('' = all)
const FOLD_RES = new Map();          // folder name -> the last answer or quiz made for it (this session)
const foldersOf = items => { const s = new Set(rd(FOLD_KEY, []) || []); for (const it of items) if (it.folder) s.add(it.folder); return [...s].sort((a, b) => a.localeCompare(b, 'he')); };
const keepFolders = names => wr(FOLD_KEY, [...new Set(names)].slice(0, 200));
function askName(title, val) { const n = prompt(title, val || ''); return n == null ? null : n.replace(/\s+/g, ' ').trim().slice(0, 60); }
async function renderLib() {
  const s = root.querySelector('#vxLib');
  s.innerHTML = `<div class="vx-wrap vx-lib"><h2 style="margin-top:0">הספרייה</h2>
    <div class="vx-fold" id="vxFold" role="group" aria-label="תיקיות"></div>
    <div id="vxFCard"></div>
    <label class="vx-find" style="max-width:420px;margin-bottom:14px">${ico.search}<input type="search" id="vxLibQ" placeholder="חיפוש בכל התמלילים"></label>
    <div class="vx-items" id="vxLibList"><div class="vx-wait"><i></i>טוען…</div></div></div>`;
  let items = [];
  try { items = await DB.all(); } catch (_) {}
  items.sort((a, b) => (b.updated || b.created) - (a.updated || a.created));
  const list = s.querySelector('#vxLibList');
  let folders = foldersOf(items);
  if (LIBF && !folders.includes(LIBF)) LIBF = '';
  const drawFolders = () => {
    const box = s.querySelector('#vxFold'); folders = foldersOf(items);
    const cnt = f => items.filter(it => it.folder === f).length;
    box.innerHTML = `<button type="button" data-f="" aria-pressed="${!LIBF}">הכול · ${items.length}</button>` + folders.map(f => `<button type="button" data-f="${esc(f)}" aria-pressed="${LIBF === f}">${esc(f)} · ${cnt(f)}</button>`).join('') + '<button type="button" class="add" data-new="1">+ תיקייה חדשה</button>';
    box.onclick = e => { const b = e.target.closest('button'); if (!b) return;
      if (b.dataset.new) { const n = askName('שם התיקייה (למשל שם הקורס):'); if (!n) return; keepFolders([...folders, n]); LIBF = n; }
      else LIBF = b.dataset.f;
      drawFolders(); draw(s.querySelector('#vxLibQ').value); };
    folderCard(s.querySelector('#vxFCard'), LIBF ? items.filter(it => it.folder === LIBF) : null, { rename, remove });
  };
  const rename = async () => { const n = askName('שם חדש לתיקייה:', LIBF); if (!n || n === LIBF) return;
    // 6.10.11: גם התמליל שפתוח ברקע (V) מקבל את השם החדש, אחרת השמירה שלו בסגירה מחזירה אותו לתיקייה הישנה
    for (const it of items.filter(x => x.folder === LIBF)) { it.folder = n; if (V && V.id === it.id) V.folder = n; const full = await DB.get(it.id); if (full) { full.folder = n; await DB.put(full); } }
    keepFolders(foldersOf(items).filter(f => f !== LIBF).concat(n)); FOLD_RES.delete(LIBF); LIBF = n; drawFolders(); draw(''); };
  const remove = async () => { if (!confirm(`להסיר את התיקייה "${LIBF}"?\nההקלטות עצמן לא נמחקות: הן נשארות בספרייה, בלי תיקייה.`)) return;
    for (const it of items.filter(x => x.folder === LIBF)) { delete it.folder; if (V && V.id === it.id) delete V.folder; const full = await DB.get(it.id); if (full) { delete full.folder; await DB.put(full); } }   // 6.10.11: כמו בשינוי שם
    keepFolders((rd(FOLD_KEY, []) || []).filter(f => f !== LIBF)); FOLD_RES.delete(LIBF); LIBF = ''; drawFolders(); draw(''); };
  const draw = q => {
    list.innerHTML = '';
    const ql = q.trim().toLowerCase();
    const inF = LIBF ? items.filter(it => it.folder === LIBF) : items;
    const got = !ql ? inF : inF.filter(it => (it.title || '').toLowerCase().includes(ql) || (it.segments || []).some(x => x.text.toLowerCase().includes(ql)) || ((it.analysis && it.analysis.summary) || '').toLowerCase().includes(ql));
    if (!got.length) { list.innerHTML = `<p class="vx-empty">${LIBF && !inF.length ? 'התיקייה ריקה. מוסיפים אליה הקלטות בכפתור התיקייה שליד כל הקלטה בספרייה.' : items.length ? 'לא נמצא' : 'עוד אין תמלילים. בוחרים קובץ או מקליטים, והתמלילים נשמרים כאן, במכשיר.'}</p>`; return; }
    got.forEach(it => list.append(itemRow(it, ql, () => { drawFolders(); draw(s.querySelector('#vxLibQ').value); }, () => foldersOf(items))));
  };
  s.querySelector('#vxLibQ').oninput = e => draw(e.target.value);
  drawFolders(); draw('');
}
// the card at the top of a folder: what is in it, and questions / a quiz / a summary of all its recordings together
function folderCard(box, its, act) {
  if (!its) { box.innerHTML = ''; return; }
  const ready = its.filter(it => it.segments && it.segments.length).sort((a, b) => (a.created || 0) - (b.created || 0)); // a course in order: lesson 1 first
  const total = ready.reduce((s, it) => s + (it.duration || 0), 0);
  box.innerHTML = `<div class="vx-fcard"><div class="hd">${FOLD_ICO.replace('<svg', '<svg width="20" height="20" fill="none" stroke="currentColor" stroke-width="1.8"')}<b>${esc(LIBF)}</b><span>${its.length} הקלטות${total ? ' · ' + longDur(total) : ''}</span><span class="sp"></span>
      <button class="vx-btn sm" data-a="ren">שינוי שם</button><button class="vx-btn sm" data-a="del">הסרת התיקייה</button></div>
    ${SMART_CLOUD && ready.length ? `<div class="vx-acts" style="margin:0"><button class="vx-btn sm pri" data-a="quiz">${ico.spark}בוחן על כל התיקייה</button><button class="vx-btn sm" data-a="sum">${ico.spark}סיכום לקראת מבחן</button></div>
    <div class="ask"><input type="text" placeholder="שאלה על כל ההקלטות בתיקייה…" aria-label="שאלה על כל ההקלטות בתיקייה"><button class="vx-btn sm" data-a="ask">שאלה</button></div>
    <div class="out" aria-live="polite"></div>` : `<p class="vx-hint" style="margin:0">${ready.length ? '' : 'מוסיפים לתיקייה הקלטות מתומללות, ואז אפשר לשאול על כולן יחד ולהכין בוחן לקראת מבחן.'}</p>`}</div>`;
  box.querySelector('[data-a=ren]').onclick = act.rename;
  box.querySelector('[data-a=del]').onclick = act.remove;
  const out = box.querySelector('.out'); if (!out) return;
  const name = LIBF;
  const recName = n => ready[n - 1] ? `${n}. ${ready[n - 1].title || 'הקלטה'}` : 'הקלטה ' + n;
  const goRec = async (t, n) => { const it = ready[(n || 1) - 1]; if (!it) return; await openItem(it.id); setTimeout(() => { if (t != null) { jumpToTime(t); if (audioEl) playFrom(t); } }, 350); };
  const show = r => {
    out.innerHTML = '';
    if (!r) return;
    if (r.busy) { out.innerHTML = `<div class="vx-wait"><i></i>${esc(r.busy)}</div>`; return; }
    if (r.err) { out.innerHTML = `<p style="color:#C2362B">${esc(r.err)}</p>`; return; }
    if (r.quiz) { const w = el('div', 'vx-cards'); out.append(w); drawQuiz(w, r.quiz, r.picks || (r.picks = {}), null, (t, n) => goRec(t, n), recName); return; }
    if (r.q) out.append(el('p', '', `<b>${esc(r.q)}</b>`));
    // [2, 14:05] in an answer opens that recording at that moment
    for (const line of r.a.split(/\n+/).filter(l => l.trim())) {
      const p = el('p', ''); p.dir = 'auto';
      p.innerHTML = esc(line).replace(/\[\s*(?:הקלטה\s*)?(\d+)\s*[,،]\s*(\d{1,2}:\d{2}(?::\d{2})?)\s*\]/g, (m, n, tm) => `<button type="button" class="src" data-n="${n}" data-t="${tsec(tm)}" dir="ltr">${esc(recName(+n))} · ${tm}</button>`);
      out.append(p);
    }
    out.querySelectorAll('.src').forEach(b => b.onclick = () => goRec(+b.dataset.t, +b.dataset.n));
  };
  show(FOLD_RES.get(name));
  const text = () => { let total = 0; const parts = [];
    ready.forEach((it, i) => { if (total > 560000) return; const p = `##### הקלטה ${i + 1}: ${it.title || 'הקלטה'} (${dayStr(it.created)}) #####\n${forAi(it)}`; parts.push(p.slice(0, 560000 - total)); total += p.length; });
    return parts.join('\n\n'); };
  const TAIL = '\n\n(Several recordings are given, each starting with a line like "##### הקלטה 2: title #####". Use all of them. Cite every fact as [recording number, mm:ss] — for example [2, 14:05].)';
  const run = async (busy, question, done) => {
    if (FOLD_RES.get(name) && FOLD_RES.get(name).busy) return;
    if (!cloudOk(busy)) return;
    const r = { busy }; FOLD_RES.set(name, r); show(r);
    try { const a = await call('ask', { transcript: text(), question: question + TAIL, history: [] }); delete r.busy; done(r, String((a && a.answer) || '')); }
    catch (e) { delete r.busy; r.err = friendly(e); }
    if (LIBF === name && box.isConnected) show(r);
  };
  box.querySelector('[data-a=quiz]').onclick = () => run('מכין בוחן מכל ההקלטות בתיקייה…', QUIZ_ASK(ready.length > 2 ? 12 : 8, true), (r, a) => { const qs = parseQuiz(a); if (qs.length) { r.quiz = qs; count('voice_folder_quiz'); } else r.err = 'לא הצלחתי להכין בוחן. נסו שוב'; });
  box.querySelector('[data-a=sum]').onclick = () => run('מסכם את כל ההקלטות בתיקייה…', 'Write a study summary of all the recordings for an exam: the main topics in order, the key ideas, definitions and examples under each topic, as short lines that start with "• ", each with its citation. End with a line that starts with "לחזור על:" listing the 3 to 6 things most worth reviewing.', (r, a) => { r.a = a; r.q = 'סיכום לקראת מבחן'; count('voice_folder_sum'); });
  const inp = box.querySelector('.ask input'), go = () => { const q = inp.value.trim(); if (!q) return; run('קורא את כל ההקלטות ועונה…', q, (r, a) => { r.a = a; r.q = q; count('voice_folder_ask'); }); };
  box.querySelector('[data-a=ask]').onclick = go; inp.onkeydown = e => { if (e.key === 'Enter') go(); };
}
// the folder of a transcript: pick one, make a new one, or take it out
function folderMenu(anchor, it, names, after) {
  const m = menu(anchor);
  m.innerHTML = `<div style="padding:6px 12px;font-size:12.5px;color:#5D6982">העברה לתיקייה</div>` + names.map(f => `<button data-f="${esc(f)}">${it.folder === f ? '✓ ' : ''}${esc(f)}</button>`).join('') + `<button data-new="1">+ תיקייה חדשה…</button>${it.folder ? '<button data-out="1">בלי תיקייה</button>' : ''}`;
  m.onclick = async e => { const b = e.target.closest('button'); if (!b) return; closeMenu();
    let f = b.dataset.f;
    if (b.dataset.new) { f = askName('שם התיקייה (למשל שם הקורס):'); if (!f) return; keepFolders([...names, f]); }
    const full = await DB.get(it.id); if (!full) return;
    if (b.dataset.out) { delete it.folder; delete full.folder; } else { it.folder = f; full.folder = f; }
    if (V && V.id === it.id) { if (full.folder) V.folder = full.folder; else delete V.folder; }
    await DB.put(full); after && after(); };
}
function itemRow(it, q, after, names) {
  const b = el('div', 'vx-item'); b.setAttribute('role', 'button'); b.tabIndex = 0;
  const k = it.kind === 'voice' ? ico.wa : it.kind === 'dictation' ? ico.file : ico.mic;
  let sub = [dayStr(it.created), it.duration ? longDur(it.duration) : '', it.status === 'failed' ? 'נכשל' : it.status === 'working' ? 'בעבודה…' : ''].filter(Boolean).join(' · ');
  if (q) { const hit = (it.segments || []).find(x => x.text.toLowerCase().includes(q)); if (hit) sub = '“' + hit.text.slice(0, 90) + '”'; }
  b.innerHTML = `<span class="k">${k}</span><span class="t"><b>${esc(it.title || 'תמליל')}${it.folder && !LIBF ? `<span class="tg">${esc(it.folder)}</span>` : ''}</b><span>${esc(sub)}</span></span><button class="fo" title="תיקייה" aria-label="העברה לתיקייה">${FOLD_ICO.replace('<svg', '<svg fill="none" stroke="currentColor" stroke-width="1.8"')}</button><button class="x" title="מחיקה" aria-label="מחיקה">${ico.trash}</button>`;
  b.querySelector('.fo').onclick = e => { e.stopPropagation(); folderMenu(e.currentTarget, it, names ? names() : foldersOf([]), after); };
  b.onclick = e => { if (e.target.closest('.x,.fo')) return; openItem(it.id); };
  b.onkeydown = e => { if (e.key === 'Enter') openItem(it.id); };
  b.querySelector('.x').onclick = async () => { if (!confirm('למחוק את "' + (it.title || 'התמליל') + '" ואת השמע שלו מהמכשיר?')) return;
    // 6.8: the deleted transcript may be the one still open behind the library: closing the window saved it again, and it came back
    if (V && V.id === it.id) { clearTimeout(saveT); V = null; }
    jobDrop(it.id); await DB.del(it.id); b.remove(); refreshCount(); };
  return b;
}

/* ---------------- menus ---------------- */
let MENU = null;
function menu(anchor) {
  closeMenu();
  const m = el('div', 'vx-menu'); m.setAttribute('role', 'menu'); m.dir = 'rtl';
  root.append(m); MENU = m;
  requestAnimationFrame(() => {
    const r = anchor.getBoundingClientRect(), mw = m.offsetWidth, mh = m.offsetHeight;
    let left = Math.min(innerWidth - mw - 8, Math.max(8, r.right - mw));
    let top = r.bottom + 6; if (top + mh > innerHeight - 8) top = Math.max(8, r.top - mh - 6);
    m.style.left = left + 'px'; m.style.top = top + 'px';
  });
  setTimeout(() => addEventListener('pointerdown', outside, true), 0);
  return m;
}
const outside = e => { if (MENU && !MENU.contains(e.target)) closeMenu(); };
function closeMenu() { if (MENU) { MENU.remove(); MENU = null; } removeEventListener('pointerdown', outside, true); }

/* ---------------- export ---------------- */
function exportMenu(anchor) {
  const m = menu(anchor);
  const canShare = !!navigator.share;
  m.innerHTML = `
    <button data-x="wordEdit">${ico.file}פתיחה בעורך Word של סימן</button>
    <button data-x="pdf">${ico.file}PDF בסימן (לסימון, חתימה ושליחה)</button>
    <button data-x="docx">${ico.out}הורדת Word</button>
    ${SMART_CLOUD ? `<button data-x="minutes">${ico.spark}פרוטוקול / סיכום ל-Word</button>` : ''}
    <hr>
    <button data-x="srt">כתוביות לסרטון (SRT)</button>
    <button data-x="vtt">כתוביות לאתר (VTT)</button>
    <button data-x="txt">טקסט פשוט</button>
    <button data-x="md">Markdown (לנושן, אובסידיאן וכו')</button>
    ${V.segments.some(s => s.star) ? '<button data-x="stars">★ רק הרגעים החשובים</button>' : ''}
    <button data-x="copy">${ico.copy}העתקת התמליל</button>
    ${canShare ? `<button data-x="share">שיתוף…</button>` : ''}
    <hr>
    <button data-x="audio">הורדת השמע</button>
    <button data-x="del" style="color:#C2362B">${ico.trash}מחיקת התמליל</button>`;
  m.querySelectorAll('[data-x]').forEach(b => b.onclick = () => { closeMenu(); doExport(b.dataset.x); });
}
const safeName = t => String(t || V.title || 'תמליל').replace(/[\\/:*?"<>|\u0000-\u001f]/g, '').trim().slice(0, 90) || 'תמליל';
function download(name, data, type) {
  const blob = data instanceof Blob ? data : new Blob([data], { type });
  const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name; document.body.append(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 30000);
}
async function copy(t) { try { await navigator.clipboard.writeText(t); say('הועתק'); } catch (_) { say('לא הצלחתי להעתיק'); } }
function textExport() {
  const lines = [V.title, dayStr(V.created) + (V.duration ? ' · ' + longDur(V.duration) : ''), ''];
  if (V.analysis && V.analysis.summary) lines.push('סיכום:', V.analysis.summary, '');
  V.segments.forEach((s, i) => {
    lines.push(`${s.start != null ? '[' + clock2(s.start) + '] ' : ''}${spkName(V, s.spk)}: ${s.text}`);
    if (SHOW_TR && V.tr[SHOW_TR] && V.tr[SHOW_TR][i]) lines.push('    ' + V.tr[SHOW_TR][i]);
  });
  return lines.join('\n').replace(/\[\[([^\]]*)\]\]/g, '$1');
}
// 6.0: Markdown — summary, chapters, tasks and the transcript, ready for Notion / Obsidian / any notes app
function mdExport() {
  const a = V.analysis || {}, L = [`# ${V.title}`, '', `*${dayStr(V.created)}${V.duration ? ' · ' + longDur(V.duration) : ''}*`, ''];
  const plainT = t => String(t || '').replace(/\[\[([^\]]*)\]\]/g, '$1');
  if (a.summary) L.push('## סיכום', '', a.summary, '');
  if (a.points && a.points.length) L.push('## נקודות עיקריות', '', ...a.points.map(p => '- ' + p), '');
  if (a.decisions && a.decisions.length) L.push('## מה סוכם', '', ...a.decisions.map(p => '- ' + p), '');
  if (a.tasks && a.tasks.length) L.push('## משימות', '', ...a.tasks.map((t, k) => `- [${V.tasksDone[k] ? 'x' : ' '}] ${t.what || ''}${t.who || t.when ? ' (' + [nameFor(t.who), t.when].filter(Boolean).join(', ') + ')' : ''}`), '');
  if (V.chapters && V.chapters.length) L.push('## פרקים', '', ...V.chapters.map(c => `- **${clock2(c.t)}** ${c.title}${c.desc ? ' — ' + c.desc : ''}`), '');
  L.push('## תמליל', '');
  let prev = null;
  for (const s of V.segments) {
    const head = spkName(V, s.spk);
    L.push(`${head !== prev ? `**${head}**${s.start != null ? ' `' + clock2(s.start) + '`' : ''}: ` : ''}${s.star ? '⭐ ' : ''}${plainT(s.text)}`, '');
    prev = head;
  }
  return L.join('\n');
}
function subs(kind) {
  const ts = (s, sep) => { const tot = Math.round(Math.max(0, s) * 1000); s = Math.floor(tot / 1000); const h = Math.floor(s / 3600), m = Math.floor(s % 3600 / 60), x = s % 60, ms = tot % 1000; /* 6.8: 7.9996 s was written "07,1000" */ return `${String(h).padStart(2, '0')}:${String(m).padStart(2, '0')}:${String(x).padStart(2, '0')}${sep}${String(ms).padStart(3, '0')}`; };
  const cues = [];
  V.segments.forEach((s, i) => {
    if (s.start == null) return;
    const end = s.end != null ? s.end : (V.segments[i + 1] && V.segments[i + 1].start) || s.start + 4;
    // 6.0: the subtitles are cut by word times (estimated when the engine gave none), so each one appears on time
    const w0 = wordsOf(s), words = w0 ? w0.map(w => [w[0].replace(/\[\[|\]\]/g, ''), w[1], w[2]]) : null;
    // long lines are cut into short subtitles of up to ~7 seconds / 84 letters
    const txt = (SHOW_TR && V.tr[SHOW_TR] && V.tr[SHOW_TR][i]) || s.text.replace(/\[\[([^\]]*)\]\]/g, '$1');
    if (words && !SHOW_TR) {
      let cur = [], cs = null;
      for (const w of words) {
        if (cs == null) cs = w[1] != null ? w[1] : s.start;
        cur.push(w);
        const ce = w[2] != null ? w[2] : cs + 2;
        if (cur.map(x => x[0]).join(' ').length > 80 || ce - cs > 7) { cues.push([cs, ce, cur.map(x => x[0]).join(' ')]); cur = []; cs = null; }
      }
      if (cur.length) cues.push([cs, Math.max(cs + 0.8, cur[cur.length - 1][2] || end), cur.map(x => x[0]).join(' ')]);
    } else {
      const parts = txt.length > 84 ? txt.match(/[^.!?،,]+[.!?،,]*\s*/g) || [txt] : [txt];
      const chunks = []; let c = '';
      for (const p of parts) { if ((c + p).length > 84 && c) { chunks.push(c.trim()); c = ''; } c += p; }
      if (c.trim()) chunks.push(c.trim());
      const total = chunks.reduce((a, x) => a + x.length, 0) || 1; let t = s.start;
      for (const ch of chunks) { const d = (end - s.start) * ch.length / total; cues.push([t, t + d, ch]); t += d; }
    }
  });
  // 6.10.11: ב-VTT התווים & ו-< והרצף --> שוברים את הכתובית, ולכן הם מוחלפים (רק ב-VTT, ה-SRT נשאר כמו שהוא)
  const vt = t => String(t).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/-->/g, '->');
  if (kind === 'vtt') return 'WEBVTT\n\n' + cues.map((c, k) => `${k + 1}\n${ts(c[0], '.')} --> ${ts(c[1], '.')}\n${vt(c[2])}\n`).join('\n');
  return cues.map((c, k) => `${k + 1}\n${ts(c[0], ',')} --> ${ts(c[1], ',')}\n${c[2]}\n`).join('\n');
}
async function doExport(x) {
  const name = safeName();
  try {
    if (x === 'txt') { const b = new TextEncoder().encode(textExport()); if (typeof saveBytes === 'function') await saveBytes(name + '.txt', b, 'txt'); else download(name + '.txt', b, 'text/plain'); }
    else if (x === 'copy') copy(textExport());
    else if (x === 'md') download(name + '.md', '﻿' + mdExport(), 'text/markdown');
    else if (x === 'stars') {
      const t = [V.title + ' · רגעים חשובים', ''].concat(V.segments.filter(s => s.star).map(s => `${s.start != null ? '[' + clock2(s.start) + '] ' : ''}${spkName(V, s.spk)}: ${s.text.replace(/\[\[([^\]]*)\]\]/g, '$1')}`)).join('\n');
      const b = new TextEncoder().encode(t); if (typeof saveBytes === 'function') await saveBytes(name + ' - רגעים חשובים.txt', b, 'txt'); else download(name + ' - רגעים חשובים.txt', b, 'text/plain');
    }
    else if (x === 'srt') download(name + '.srt', '\ufeff' + subs('srt'), 'application/x-subrip');
    else if (x === 'vtt') download(name + '.vtt', subs('vtt'), 'text/vtt');
    else if (x === 'audio') { if (!V.blob) { say('השמע לא שמור במכשיר'); return; } download(V.fileName || name + '.' + (ext(V.blob.name) || 'webm'), V.blob); }
    else if (x === 'share') {
      const docx = await transcriptDocx();
      const f = new File([docx], name + '.docx', { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
      try {
        if (navigator.canShare && navigator.canShare({ files: [f] })) await navigator.share({ files: [f], title: V.title });
        else await navigator.share({ title: V.title, text: textExport().slice(0, 60000) });
      } catch (e) { if (e.name !== 'AbortError') say('השיתוף לא הצליח'); }
    }
    else if (x === 'docx') { const b = await transcriptDocx(); if (typeof saveBytes === 'function') await saveBytes(name + '.docx', b, 'docx'); else download(name + '.docx', b); count('voice_word'); }
    else if (x === 'wordEdit') {
      const b = await transcriptDocx(); count('voice_word');
      if (typeof openWordEditor !== 'function') { download(name + '.docx', b); return; }
      close(); await openWordEditor(b, name + '.docx');
    }
    else if (x === 'pdf') {
      const b = await transcriptDocx();
      if (typeof loadEditLibs !== 'function') { say('ההמרה ל-PDF לא זמינה כאן'); return; }
      busyOn('מכין PDF…');
      await loadEditLibs('docx');
      const r = await OFFICE_EDIT.toPdf('docx', b, m => busyOn(m));
      busyOff(); close();
      const pdf = r.pdf instanceof Uint8Array ? r.pdf : new Uint8Array(r.pdf);
      await openFile(new File([pdf], name + '.pdf', { type: 'application/pdf' }));
      count('voice_pdf');
    }
    else if (x === 'minutes') minutesDocx();
    else if (x === 'del') { if (!confirm('למחוק את התמליל ואת השמע שלו מהמכשיר?')) return; clearTimeout(saveT); /* 6.10.9: שמירה ממתינה לא תחזיר את המחוק */ const delId = V.id; V = null; jobDrop(delId); await DB.del(delId); stopAudio(); refreshCount(); show('lib'); }
  } catch (e) { busyOff(); console.error(e); say('הייצוא נכשל: ' + (e.message || e)); }
}
const busyOn = m => { try { busy(true, m); } catch (_) {} };
const busyOff = () => { try { busy(false); } catch (_) {} };
function calendar(which) {
  const a = V.analysis || {}; const evs = [];
  const add = (title, date, time, desc) => { if (!/^\d{4}-\d{2}-\d{2}$/.test(date || '')) return; evs.push({ title, date, time, desc }); };
  if (which === 'all') { (a.dates || []).forEach(d => add(d.what, d.date, d.time, V.title)); (a.tasks || []).forEach(t => add(t.what, t.date, '', [nameFor(t.who), t.when, V.title].filter(Boolean).join(' · '))); }
  else if (which[0] === 'd') { const d = (a.dates || [])[+which.slice(1)]; if (d) add(d.what, d.date, d.time, V.title); }
  else { const t = (a.tasks || [])[+which.slice(1)]; if (t) add(t.what, t.date, '', [nameFor(t.who), t.when, V.title].filter(Boolean).join(' · ')); }
  if (!evs.length) { say('אין תאריך מדויק להוסיף ליומן'); return; }
  const icsEsc = s => String(s || '').replace(/\\/g, '\\\\').replace(/;/g, '\\;').replace(/,/g, '\\,').replace(/\n/g, '\\n');
  const stamp = new Date().toISOString().replace(/[-:]/g, '').replace(/\.\d+/, '');
  const body = evs.map((e, k) => {
    const d = e.date.replace(/-/g, '');
    let when;
    if (/^\d{1,2}:\d{2}$/.test(e.time || '')) { const [h, mi] = e.time.split(':').map(Number); const t = String(h).padStart(2, '0') + String(mi).padStart(2, '0') + '00'; const h2 = String(Math.min(23, h + 1)).padStart(2, '0') + String(mi).padStart(2, '0') + '00'; when = `DTSTART:${d}T${t}\r\nDTEND:${d}T${h2}`; }
    else { const nx = new Date(e.date + 'T12:00:00'); nx.setDate(nx.getDate() + 1); when = `DTSTART;VALUE=DATE:${d}\r\nDTEND;VALUE=DATE:${nx.toISOString().slice(0, 10).replace(/-/g, '')}`; }
    return `BEGIN:VEVENT\r\nUID:${V.id}-${k}-${d}@siman\r\nDTSTAMP:${stamp}\r\n${when}\r\nSUMMARY:${icsEsc(e.title)}\r\nDESCRIPTION:${icsEsc(e.desc)}\r\nEND:VEVENT`;
  }).join('\r\n');
  download((evs.length === 1 ? safeName(evs[0].title) : safeName()) + '.ics', `BEGIN:VCALENDAR\r\nVERSION:2.0\r\nPRODID:-//Siman//Voice//HE\r\nCALSCALE:GREGORIAN\r\n${body}\r\nEND:VCALENDAR\r\n`, 'text/calendar');
  count('voice_calendar');
}

/* ---------------- Word (built here, RTL-correct: bidi paragraphs, rtl runs, complex-script font) ---------------- */
const X = s => String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '');
function wrun(text, o, rtl) {
  o = o || {};
  const sz = o.size || 24;
  return `<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial" w:eastAsia="Arial"/>${o.b ? '<w:b/><w:bCs/>' : ''}${o.color ? `<w:color w:val="${o.color.replace('#', '')}"/>` : ''}<w:sz w:val="${sz}"/><w:szCs w:val="${sz}"/>${rtl ? '<w:rtl/>' : ''}<w:lang w:val="${rtl ? 'he-IL' : 'en-US'}" w:bidi="he-IL"/></w:rPr><w:t xml:space="preserve">${X(text)}</w:t></w:r>`;
}
function para(runs, o, rtl) {
  o = o || {};
  return `<w:p><w:pPr>${o.style ? `<w:pStyle w:val="${o.style}"/>` : ''}${o.keep ? '<w:keepNext/>' : ''}<w:spacing w:before="${o.before || 0}" w:after="${o.after == null ? 120 : o.after}" w:line="${o.line || 300}" w:lineRule="auto"/>${o.ind ? (rtl ? `<w:ind w:right="${o.ind}"/>` : `<w:ind w:left="${o.ind}"/>`) : ''}${rtl ? '<w:bidi/>' : ''}${o.center ? '<w:jc w:val="center"/>' : ''}${o.border ? '<w:pBdr><w:bottom w:val="single" w:sz="8" w:space="4" w:color="FFD43B"/></w:pBdr>' : ''}</w:pPr>${runs.join('')}</w:p>`;
}
async function buildDocx(bodyXml, rtl, title) {
  if (!window.JSZip) await loadScript('jszip.min.js');
  const z = new JSZip();
  z.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>`);
  z.file('_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>`);
  z.file('docProps/core.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>${X(title)}</dc:title><dc:creator>סימן</dc:creator><dcterms:created xsi:type="dcterms:W3CDTF">${new Date().toISOString().replace(/\.\d+/, '')}</dcterms:created></cp:coreProperties>`);
  z.file('word/_rels/document.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/></Relationships>`);
  z.file('word/settings.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:defaultTabStop w:val="720"/>${rtl ? '<w:bidi/>' : ''}<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`);
  const rp = `<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial" w:eastAsia="Arial"/><w:sz w:val="24"/><w:szCs w:val="24"/>${rtl ? '<w:rtl/>' : ''}<w:lang w:val="${rtl ? 'he-IL' : 'en-US'}" w:bidi="he-IL"/></w:rPr>`;
  const hs = (id, nm, sz, color) => `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${nm}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="240" w:after="120"/>${rtl ? '<w:bidi/>' : ''}<w:outlineLvl w:val="${id === 'Title' ? 0 : id === 'Heading1' ? 0 : 1}"/></w:pPr><w:rPr><w:b/><w:bCs/><w:color w:val="${color}"/><w:sz w:val="${sz}"/><w:szCs w:val="${sz}"/></w:rPr></w:style>`;
  z.file('word/styles.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault>${rp}</w:rPrDefault><w:pPrDefault><w:pPr>${rtl ? '<w:bidi/>' : ''}<w:spacing w:after="120" w:line="300" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/><w:pPr>${rtl ? '<w:bidi/>' : ''}</w:pPr>${rp}</w:style>${hs('Title', 'Title', 40, '16213A')}${hs('Heading1', 'heading 1', 30, '16213A')}${hs('Heading2', 'heading 2', 26, '2E58CC')}</w:styles>`);
  z.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>${bodyXml}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1300" w:right="1300" w:bottom="1300" w:left="1300" w:header="708" w:footer="708" w:gutter="0"/>${rtl ? '<w:bidi/>' : ''}</w:sectPr></w:body></w:document>`);
  return z.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}
const cleanU = t => String(t || '').replace(/\[\[([^\]]*)\]\]/g, '$1');
function transcriptDocx() {
  const rtl = isRtl(V.lang) || (!V.lang && guessRtl(plain(V.segments)));
  const P = (runs, o) => para(runs, o, rtl), R = (t, o) => wrun(t, o, rtl);
  const a = V.analysis;
  const out = [];
  out.push(P([R(V.title, { b: true, size: 40, color: '#16213A' })], { style: 'Title', after: 60, border: true }));
  out.push(P([R([dayStr(V.created), V.duration ? longDur(V.duration) : '', Object.keys(V.speakers).map(k => spkName(V, k)).join(', ')].filter(Boolean).join('  |  '), { size: 20, color: '#5D6982' })], { after: 240 }));
  if (a) {
    out.push(P([R('סיכום', { b: true, size: 28 })], { style: 'Heading1', keep: true }));
    out.push(P([R(a.summary || '')]));
    // 6.10.13: null ברשימה לא נכתב "null"
    const sec = (h, arr) => { arr = Array.isArray(arr) ? arr.filter(x => x != null && x !== '') : []; if (!arr.length) return; out.push(P([R(h, { b: true, size: 26, color: '#2E58CC' })], { style: 'Heading2', keep: true })); arr.forEach(x => out.push(P([R('•  ' + x)], { ind: 360, hang: 0, after: 60 }))); };
    sec('הנקודות העיקריות', a.points);
    sec('מה סוכם', a.decisions);
    // 6.10.13: משימה בלי what לא נכתבת "undefined"
    sec('משימות', (a.tasks || []).map(t => (t.what || '') + (t.who || t.when ? ' (' + [nameFor(t.who), t.when].filter(Boolean).join(', ') + ')' : '')));
    sec('תאריכים', (a.dates || []).map(d => (d.what || '') + (d.date || d.time ? ' — ' + [d.date ? fmtDate(d.date) : '', d.time].filter(Boolean).join(' ') : '')));
    sec('נשאר פתוח', a.questions);
  }
  out.push(P([R('התמליל המלא', { b: true, size: 28 })], { style: 'Heading1', keep: true, before: 240 }));
  let prev = null;
  V.segments.forEach((s, i) => {
    const sp = V.speakers[s.spk] || { color: '#16213A' };
    const head = s.spk !== prev;
    if (head) out.push(P([R(spkName(V, s.spk), { b: true, color: sp.color, size: 22 }), ...(s.start != null ? [R('   ' + clock2(s.start), { color: '#8A93A6', size: 18 })] : [])], { keep: true, before: 160, after: 20 }));
    out.push(P([R(cleanU(s.text))], { after: SHOW_TR && V.tr[SHOW_TR] && V.tr[SHOW_TR][i] ? 20 : 100 }));
    if (SHOW_TR && V.tr[SHOW_TR] && V.tr[SHOW_TR][i]) out.push(para([wrun(V.tr[SHOW_TR][i], { color: '#5D6982', size: 22 }, isRtl(SHOW_TR))], { after: 100 }, isRtl(SHOW_TR)));
    prev = s.spk;
  });
  out.push(P([R('תומלל בסימן', { size: 16, color: '#8A93A6' })], { before: 360, center: true }));
  return buildDocx(out.join(''), rtl, V.title);
}
async function minutesDocx() {
  if (!cloudOk('כתיבת פרוטוקול מסודר')) return;
  const box = root.querySelector('#vxMinutes'); if (box) { box.disabled = true; box.textContent = 'כותב פרוטוקול…'; }
  const V0 = V;   // 6.10.12: הפרוטוקול נבנה מהתמליל שביקש אותו, גם אם בינתיים נפתח תמליל אחר (לפני: הכותרת, התאריך והשם נלקחו מהתמליל החדש)
  try {
    const sp = {}; Object.keys(V0.speakers).forEach(k => { sp[k] = spkName(V0, k); });
    const r = await call('minutes', { transcript: forAi(V0), meta: { speakers: sp, date: dayStr(V0.created) } });
    let m = r.minutes || {};
    const rtl = isRtl(V0.lang) || (!V0.lang && guessRtl(plain(V0.segments)));
    const P = (runs, o) => para(runs, o, rtl), R = (t, o) => wrun(t, o, rtl);
    const out = [];
    /* 6.10.11: השרת מחזיר JSON חופשי, אז שדה שהגיע כמחרוזת הופך לרשימה ולא מפיל את הייצוא */
    const arr = v => Array.isArray(v) ? v : v ? [v] : [];
    m = { ...m, participants: arr(m.participants).map(String), topics: arr(m.topics).map(t => typeof t === 'string' ? { title: t } : t || {}), tasks: arr(m.tasks).map(t => typeof t === 'string' ? { what: t } : t || {}) };   // 6.10.12: גם null ברשימה
    out.push(P([R('פרוטוקול', { size: 22, color: '#5D6982' })], { after: 0 }));
    out.push(P([R(m.title || V0.title, { b: true, size: 40 })], { style: 'Title', border: true, after: 120 }));
    out.push(P([R('תאריך: ', { b: true }), R(dayStr(V0.created))], { after: 40 }));
    if (m.participants && m.participants.length) out.push(P([R('משתתפים: ', { b: true }), R(m.participants.join(', '))], { after: 240 }));
    (m.topics || []).forEach((t, k) => {
      out.push(P([R(`${k + 1}. ${t.title || ''}`, { b: true, size: 28 })], { style: 'Heading1', keep: true }));
      if (t.discussion) out.push(P([R(t.discussion)]));
      [].concat(t.decisions || []).forEach(d => out.push(P([R('הוחלט: ', { b: true, color: '#0F766E' }), R(d)], { ind: 360, after: 60 })));
    });
    if (m.tasks && m.tasks.length) {
      out.push(P([R('משימות להמשך', { b: true, size: 28 })], { style: 'Heading1', keep: true, before: 200 }));
      m.tasks.forEach(t => out.push(P([R('•  ' + (t.what || '')), ...(t.who ? [R('  — ' + t.who, { b: true })] : []), ...(t.when ? [R(' (' + t.when + ')', { color: '#5D6982' })] : [])], { ind: 360, after: 60 })));
    }
    if (m.next) out.push(P([R('המשך: ', { b: true }), R(m.next)], { before: 200 }));
    out.push(P([R('נכתב בסימן מתוך הקלטת הישיבה', { size: 16, color: '#8A93A6' })], { before: 360, center: true }));
    const bytes = await buildDocx(out.join(''), rtl, m.title || V0.title);
    count('voice_minutes');
    const name = 'פרוטוקול - ' + safeName(V0.title) + '.docx';
    if (typeof openWordEditor === 'function' && confirm('הפרוטוקול מוכן. לפתוח אותו בעורך Word של סימן? (ביטול = הורדה)')) { close(); await openWordEditor(bytes, name); }
    else if (typeof saveBytes === 'function') await saveBytes(name, bytes, 'docx'); else download(name, bytes);
  } catch (e) { say(friendly(e)); }
  finally { if (box && box.isConnected) { box.disabled = false; box.textContent = 'פרוטוקול ל-Word'; } }
}

/* ---------------- hooking into סימן ---------------- */
// 1. any audio/video file opened in סימן (picker, drag, "open with", tabs) comes here
try {
  const prevOpen = openFile;
  openFile = async function (file, handle) {
    if (file && isMedia(file) && !/\.(pdf|docx?|xlsx|pptx)$/i.test(file.name || '')) {
      if (typeof needReg === 'function' && needReg()) return prevOpen(file, handle);   // sign-up first; it comes back here after
      enqueue(file); return;
    }
    return prevOpen(file, handle);
  };
} catch (e) { console.warn('siman-voice: openFile hook', e); }
let pendingFile = null;
function showContinue() {
  const s = root.querySelector('#vxNew .vx-set'); if (!s || s.querySelector('#vxGo')) return;
  const b = el('button', 'vx-btn pri', 'המשך לתמלול: ' + esc(pendingFile.name)); b.id = 'vxGo'; b.style.justifySelf = 'start';
  b.onclick = () => { if (!consentOk()) return; const f = pendingFile; pendingFile = null; b.remove(); enqueue(f); };
  s.append(b);
}
// 2. the desktop file picker also offers audio and video
try {
  if (typeof OPEN_TYPES !== 'undefined' && OPEN_TYPES[0] && OPEN_TYPES[0].accept) {
    OPEN_TYPES[0].description = 'מסמכים, שמע ווידאו';
    OPEN_TYPES[0].accept['audio/*'] = ['.mp3', '.m4a', '.wav', '.ogg', '.opus', '.aac', '.flac', '.webm', '.amr'];
    OPEN_TYPES[0].accept['video/mp4'] = ['.mp4', '.mov'];
  }
} catch (_) {}
// 3. a button on the opening screen, next to the other quick actions
const MIC = '<svg viewBox="0 0 24 24" aria-hidden="true"><rect x="9" y="3" width="6" height="11" rx="3"/><path d="M5.5 11a6.5 6.5 0 0013 0M12 17.5V21M8.5 21h7"/></svg>';
const WAVE = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 10v4M8 7v10M12 4v16M16 8v8M20 11v2"/></svg>';
// a file straight from the picker → transcription starts; no screen in between
function quickPick() {
  if (typeof needReg === 'function' && needReg()) { try { showReg(); } catch (_) {} return; }
  ensure(); count('voice_open');
  root.querySelector('#vxFile').click();
}
function quickRec() {
  if (!open('new')) return;
  count('voice_open'); recReady();
}
function addEntry() {
  const q = document.querySelector('.wl-quick');
  if (q && !q.querySelector('[data-qa="voice"]')) {
    const a = el('button', 'qa', WAVE + 'לתמלל הקלטה<span style="font-size:11px;font-weight:700;background:var(--marker,#FFD43B);color:#16213A;border-radius:6px;padding:1px 6px;margin-inline-start:4px">חדש</span>');
    a.dataset.qa = 'voice'; a.title = 'בוחרים קובץ שמע או וידאו והתמלול מתחיל';
    a.onclick = quickPick;
    const b = el('button', 'qa', MIC + 'להקליט ולתמלל');
    b.dataset.qa = 'voice-rec'; b.title = 'ההקלטה מתחילה מיד, והטקסט נכתב תוך כדי';
    b.onclick = quickRec;
    const c = el('button', 'qa', 'התמלילים שלי');
    c.dataset.qa = 'voice-lib'; c.hidden = true;
    c.onclick = () => { count('voice_open'); open('lib'); };
    const tr = q.querySelector('[data-qa="tr"]');
    if (tr) tr.after(a, b, c); else q.prepend(a, b, c);
    DB.all().then(items => { if (items.length) c.hidden = false; }).catch(() => {});
  }
  const l = document.querySelector('.wl-list');
  if (l && !l.querySelector('.vx-li')) {
    const li = el('li', 'vx-li', MIC + 'תמלול שיעורים, שיחות והודעות קוליות, במכשיר');
    l.append(li);
  }
  // the main "open" button accepts recordings too (audio only: on iPhone a video type would change the picker)
  const fi = document.getElementById('file');
  if (fi && !/audio\//.test(fi.accept)) fi.accept += ',audio/*,.mp3,.m4a,.wav,.ogg,.opus,.aac,.flac,.amr,.webm';
}
addEntry();
setTimeout(addEntry, 1500);   // the phone layout builds its screen a moment later
// 4. ?voice opens the transcription screen; ?voice=shared = a file shared from another app (Android share sheet)
async function fromUrl() {
  const u = new URL(location.href); const v = u.searchParams.get('voice');
  if (v == null) return;
  u.searchParams.delete('voice'); history.replaceState(null, '', u.pathname + (u.search || '') + u.hash);
  if (v === 'rec') { quickRec(); return; }
  if (v === 'lib') { open('lib'); return; }
  if (v !== 'shared') { open('new'); return; }
  try {
    const c = await caches.open('siman-share');
    const keys = await c.keys();
    const files = [];
    for (const k of keys) {
      const r = await c.match(k); if (!r) continue;
      const blob = await r.blob();
      const name = decodeURIComponent(r.headers.get('x-name') || 'קובץ משותף');
      files.push(new File([blob], name, { type: r.headers.get('content-type') || blob.type }));
      await c.delete(k);
    }
    // 6.10.7: אם הקובץ ששותף לא הגיע (למשל קובץ גדול מדי), אומרים את זה במקום לפתוח מסך ריק בשקט
    if (!files.length) { open('new'); say('הקובץ ששותף לא התקבל. אפשר לפתוח אותו מתוך סימן.'); return; }
    for (const f of files) await openFile(f);
  } catch (e) { console.error(e); say('לא הצלחתי לקבל את הקובץ ששותף'); }
}
setTimeout(fromUrl, 600);
// 6.10.9: הקלטה שלא הסתיימה (האפליקציה נסגרה באמצע): מציעים לשמור אותה בספרייה ולתמלל
async function recRecover() {
  let all; try { all = await DB.recAll(); } catch (_) { return; }
  // 6.10.11: הקלטה שעוד רצה (או מחכה לתמלול) בלשונית אחרת אינה "הקלטה שנקטעה": מי שמחזיק את המנעול שלה, או שגיבה אותה ב-30 השניות האחרונות
  //   (הזמן נבדק רק בדפדפן בלי מנעולים, כדי שהקלטה שנקטעה ממש עכשיו תוצע מיד כשפותחים שוב)
  let held = null; try { if (navigator.locks && navigator.locks.query) held = new Set(((await navigator.locks.query()).held || []).map(l => l.name)); } catch (_) {}
  const busy = new Set(); for (const v of all || []) if (v && v.meta && v.rid && (held ? held.has('siman-rec-' + v.rid) : Date.now() - (v.alive || 0) < 30000)) busy.add(v.rid);
  const by = new Map();
  for (const v of all || []) {
    if (!v || !v.rid || v.rid === REC.rid || recLocks.has(v.rid) || (held && held.has('siman-rec-' + v.rid)) || busy.has(v.rid)) continue;
    const g = by.get(v.rid) || { meta: null, parts: [] }; by.set(v.rid, g);
    if (v.meta) g.meta = v; else if (v.blob) g.parts.push(v.blob);
  }
  let dlOnce = false;
  for (const [rid, g] of by) {
    if (!g.parts.length) { recDone(rid); continue; }
    const m = g.meta || {};
    if (!confirm('נמצאה הקלטה שלא הסתיימה' + (m.dur ? ' (' + longDur(m.dur) + ')' : '') + '. לשמור אותה בספרייה ולתמלל אותה?')) { if (confirm('למחוק את ההקלטה הזו מהמכשיר?')) recDone(rid); continue; }
    const mime = m.mime || 'audio/webm', x = /mp4/.test(mime) ? 'm4a' : /ogg/.test(mime) ? 'ogg' : 'webm', d = new Date(m.started || Date.now());
    const name = `הקלטה ${d.toLocaleDateString('he-IL')} ${d.toLocaleTimeString('he-IL', { hour: '2-digit', minute: '2-digit' })}.${x}`.replace(/[\\/:]/g, '-');
    const id = uid(), file = new File(g.parts, name, { type: mime.split(';')[0] }); let kept = false;
    try {
      await DB.putAudio(id, file);
      await DB.put({ id, title: name.replace(/\.[a-z0-9]+$/i, ''), fileName: name, created: m.started || Date.now(), updated: Date.now(), kind: m.kind || prefs.kind, lang: m.lang || 'he', spk: m.spk || 'auto', duration: m.dur || null,
        segments: [], speakers: {}, analysis: null, tr: {}, chat: [], tasksDone: {}, status: 'failed', error: 'ההקלטה נקטעה לפני הסיום. אפשר לתמלל אותה', engine: 'local', marks: m.marks || [] });
      kept = true;
      await DB.recClear(rid);
    } catch (e) {
      console.error(e);
      // 6.10.12: אין מקום בספרייה: ההקלטה יורדת כקובץ (לפני: לא הוצעה הורדה בכלל)
      //   רק הורדה אחת בכל פתיחה: דפדפן עלול לחסום הורדה שנייה בלי לחיצה.
      //   החלקים הזמניים לא נמחקים כאן: הורדה בלי לחיצה עלולה להיחסם בשקט (למשל באייפון). בפתיחה הבאה אפשר לבחור "למחוק"
      if (!kept) { DB.del(id).catch(() => {}); if (!dlOnce && dlFile(file, name)) { dlOnce = true; say('לא היה מקום לשמור את ההקלטה שלא הסתיימה באפליקציה. היא ירדה כקובץ: אפשר לתמלל אותו מ"קובץ". בפתיחה הבאה היא תוצע שוב: אם הקובץ ירד, אפשר לבחור למחוק אותה'); continue; } }
      /* 6.10.14: אומרים שההקלטה לא אבדה ושאפשר למחוק אותה בפתיחה הבאה */
      say('לא הצלחתי לשמור את ההקלטה שלא הסתיימה (אין מקום במכשיר). היא נשארת שמורה זמנית ותוצע שוב בפתיחה הבאה, ושם אפשר גם למחוק אותה'); continue;
    }
    refreshCount();
    if (open('work')) retry(id);
  }
}
setTimeout(recRecover, 2500);

window.SIMAN_VOICE = { open: () => open('new'), openFile: f => enqueue(f), library: () => open('lib'), park, unpark, state: vstate, stopRec: () => stopRec() };
})();

