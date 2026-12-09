// Cloudflare Worker "siman-register" — the sign-up list of סימן (version 6.10.7)
//
// 6.10.7: מה חדש:
//   • POST /admin מחזיר עמוד אחד (300 משתמשים) ו-cursor; לוח הניהול ממשיך עד הסוף ומחשב את הסיכום בעצמו
//   • 10 ניסיונות מפתח שגויים לכתובת בשעה, ואחר כך 429
//   • GET /list ו-GET /stats הוסרו (המפתח עבר בכתובת); ייצוא CSV נמצא בלוח הניהול
//   • מכשיר אחר עם אותו מייל (בלי הקוד של המכשיר) מקבל תמיד plan "launch"
//   • רשימת המנהלים כבר לא כתובה בקוד: Variable בשם ADMIN_MAILS (ראו למטה)
//
// What's new in 5.2.6:
//   • POST /admin — the data for the in-app admin panel (לוח ניהול), with the ADMIN_KEY in the body
//   • the manager's account (ADMIN_MAILS) always gets plan "admin": never asked to pay
//   • answers are allowed from both addresses of the app (GitHub Pages and siman.siman-app.workers.dev)
//
// Earlier:
//   • every user gets a 4-month launch period, counted from sign-up
//     (people who signed up before this version: counted from the first time they open 4.7)
//   • /status — the app checks the launch period once a day and sends how many times each feature was used
//
// Deploy: Cloudflare → Workers & Pages → siman-register → Edit code → select all, paste this file → Deploy.
// The existing settings stay as they are: KV binding USERS, secret ADMIN_KEY.
// 6.10.7: לפני ה-Deploy: Settings → Variables and Secrets → Add → Type: Text → Name: ADMIN_MAILS →
//   כתובות המייל של המנהלים, מופרדות בפסיק. בלי המשתנה אף חשבון לא מקבל plan "admin".

const ALLOWED = ['https://lial-apps.github.io', 'https://siman.siman-app.workers.dev'];
const TRIAL_MONTHS = 4;
// 6.10.7: המנהלים (plan "admin", לא מתבקשים לשלם) — מהמשתנה ADMIN_MAILS, לא מהקוד
const adminMails = env => String(env.ADMIN_MAILS || '').toLowerCase().split(',').map(s => s.trim()).filter(Boolean);

function addMonths(iso, n) {
  const d = new Date(iso);
  const day = d.getUTCDate();
  d.setUTCDate(1);
  d.setUTCMonth(d.getUTCMonth() + n);
  const last = new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + 1, 0)).getUTCDate();
  d.setUTCDate(Math.min(day, last));
  return d.toISOString();
}
const validMail = m => /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(m);
const cleanMail = m => String(m || '').trim().toLowerCase().slice(0, 200);

// 6.9.10: the email alone no longer opens a record. The first time an email signs up (or an older record is seen
// by a 6.9.10 app), the device gets a code of its own (tok); only its hash is kept (tokh). After that, changing,
// counting and deleting need that code. Another device with the same email still gets its dates, but changes nothing.
const randTok = () => { const a = new Uint8Array(24); crypto.getRandomValues(a); return btoa(String.fromCharCode(...a)).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, ''); };
async function hashTok(t) { const h = await crypto.subtle.digest('SHA-256', new TextEncoder().encode('siman-register:' + t)); return [...new Uint8Array(h)].map(b => b.toString(16).padStart(2, '0')).join(''); }
const sameText = (a, b) => { a = String(a || ''); b = String(b || ''); if (!a || a.length !== b.length) return false; let d = 0; for (let i = 0; i < a.length; i++) d |= a.charCodeAt(i) ^ b.charCodeAt(i); return d === 0; };
// → 'ok' (the code matches), 'new' (the record has no code yet) or 'no'
async function tokState(rec, tok) {
  if (!rec || !rec.tokh) return 'new';
  const t = String(tok || '');
  return t && t.length <= 80 && sameText(rec.tokh, await hashTok(t)) ? 'ok' : 'no';
}
// 6.10.13: רשומה ישנה בלי קוד (legacy) נמסרת למכשיר רק כשהשם שנשלח זהה לשם השמור בה (אם נשמר שם).
// אין שליחת מייל, אז זה המעט שמבדיל בין הבעלים למי שרק יודע את המייל. claimedAt = מתי נמסרה, ל-/delete.
const normName = s => String(s || '').trim().replace(/\s+/g, ' ').toLowerCase();
const legacyNameOk = (rec, name) => !normName(rec.name) || normName(rec.name) === normName(name);
const CLAIM_WAIT = 864e5;   // 6.10.13: יום שלם בין מסירת רשומה ישנה למחיקה שלה
// 6.10.11: מונים אטומיים ב-D1 (env.DB = אותו מסד של siman-ai, הטבלה ai_usage) — לכל כתובת IP לשעה.
// day = השעה ב-UTC ("2026-12-08T13"), כך שהניקוי של siman-ai (day < לפני 3 ימים) מוחק גם אותם.
// מחזיר את המספר אחרי ההוספה, או null כשאין DB או שה-DB לא עונה (ואז ההתנהגות כמו קודם).
const LIM = { reg: 120, status: 300, adminFails: 10, del: 60 };   // 6.10.12: del — מחיקות   // לשעה, לכל כתובת IP (120: כיתה שלמה מאחורי אותה רשת)
// 6.10.15: מנהל שעובר למכשיר או לדפדפן חדש: מפתח הניהול הנכון (ששמור במכשיר אחרי כניסה ללוח) מוכיח בעלות,
// והמכשיר מקבל קוד חדש. קודם המכשיר החדש נחשב "זר" לתמיד, קיבל תוכנית launch, ולוח הניהול נעלם.
// ניחוש שגוי נספר עם שאר ניחושי המפתח (af:), כך שאי אפשר לנחש דרך כאן.
async function adminProof(env, req, d, mail) {
  if (!d || !d.adminKey || !env.ADMIN_KEY || !adminMails(env).includes(mail)) return false;
  const k = 'af:' + clientIp(req), h = hourNow(), n = await bump(env, k, 1, h);
  if (n != null && n - 1 >= LIM.adminFails) return false;
  if (!sameText(String(d.adminKey), env.ADMIN_KEY)) return false;
  if (n != null) await bump(env, k, -1, h);
  return true;
}
let usageReady = null;
const hourNow =() => new Date().toISOString().slice(0, 13);
async function bump(env, k, w = 1, hour = hourNow()) {
  if (!env.DB) return null;
  try {
    if (!usageReady) usageReady = env.DB.prepare('CREATE TABLE IF NOT EXISTS ai_usage (day TEXT NOT NULL, k TEXT NOT NULL, n INTEGER NOT NULL DEFAULT 0, PRIMARY KEY (day, k))').run()
      .catch(e => { usageReady = null; throw e; });
    await usageReady;
    const st = env.DB.prepare('INSERT INTO ai_usage (day, k, n) VALUES (?, ?, ?) ON CONFLICT (day, k) DO UPDATE SET n = n + excluded.n RETURNING n');
    const out = await env.DB.batch([st.bind(hour, k, w)]);
    const n = out[0] && out[0].results && out[0].results[0] && out[0].results[0].n;
    return Number.isFinite(n) ? n : null;
  } catch (_) { return null; }
}
// כתובת IPv6 נספרת לפי ה-/64 שלה (כמו ב-siman-ai)
function clientIp(req) {
  const ip = req.headers.get('CF-Connecting-IP') || 'unknown';
  if (!ip.includes(':')) return ip;
  const [a, b] = ip.toLowerCase().split('::'), head = a ? a.split(':') : [], tail = b ? b.split(':') : [];
  const full = b === undefined ? head : [...head, ...Array(Math.max(0, 8 - head.length - tail.length)).fill('0'), ...tail];
  return full.slice(0, 4).map(x => x.replace(/^0+(?=.)/, '') || '0').join(':') + '::/64';
}
async function readBody(req) {
  // the app sends text/plain (also used by sendBeacon), older versions send application/json
  try { return JSON.parse(await req.text()); } catch { return null; }
}

export default {
  async fetch(req, env) {
    const url = new URL(req.url);
    const origin = req.headers.get('Origin') || '';
    const cors = {
      'Access-Control-Allow-Origin': ALLOWED.includes(origin) ? origin : ALLOWED[0],
      'Access-Control-Allow-Methods': 'POST, OPTIONS',
      'Access-Control-Allow-Headers': 'Content-Type',
      'Vary': 'Origin'
    };
    const json = (o, status = 200) => new Response(JSON.stringify(o), { status, headers: { ...cors, 'Content-Type': 'application/json' } });
    if (req.method === 'OPTIONS') return new Response(null, { headers: cors });

    // a sign-up (or a settings change) from the app
    if (url.pathname === '/register' && req.method === 'POST') {
      if (!ALLOWED.includes(origin)) return new Response('forbidden', { status: 403, headers: cors });
      // 6.10.11: מגבלה לכל כתובת IP לשעה, לפני כל גישה ל-KV (כל מייל חדש הוא כתיבה ל-KV)
      const rn = await bump(env, 'rg:' + clientIp(req));
      if (rn != null && rn > LIM.reg) return new Response('too many', { status: 429, headers: cors });
      const d = await readBody(req);
      if (!d) return new Response('bad request', { status: 400, headers: cors });
      const mail = cleanMail(d.mail);
      if (!validMail(mail)) return new Response('bad mail', { status: 400, headers: cors });
      const key = 'u:' + mail;
      const old = await env.USERS.get(key, 'json');
      const now = new Date().toISOString();
      let ts = await tokState(old, d.tok);
      if (ts === 'no' && await adminProof(env, req, d, mail)) ts = 'new';   // 6.10.15: מנהל במכשיר חדש
      // 6.10.11: רשומה ישנה בלי קוד (לפני 6.9.10): המייל לבדו לא מוכיח בעלות, אז השם וההסכמה לעדכונים
      // נשארים כפי שהם. המכשיר מקבל קוד, והשינוי הבא שלו (עם הקוד) כבר נשמר.
      const legacy = !!old && !old.tokh;
      // 6.10.13: רשומה ישנה עם שם אחר מהשם ששמור בה — כמו מכשיר זר (בלי קוד ובלי כתיבה)
      if (ts === 'no' || (legacy && !legacyNameOk(old, d.name))) { const t0 = old.trialStart || now; return json({ ok: true, trialStart: t0, trialEnd: addMonths(t0, TRIAL_MONTHS), other: true, ...(adminMails(env).includes(mail) ? { adminMail: true } : {}) }); /* 6.10.16: adminMail — האפליקציה מציגה כניסה ללוח הניהול (הנתונים עצמם עדיין רק עם המפתח) */ }
      const tok = ts === 'new' ? randTok() : '';
      const rec = {
        ...(old || {}),
        mail,
        name: legacy ? String(old.name || '') : String(d.name || '').slice(0, 60),
        news: legacy ? !!old.news : !!d.news,
        platform: String(d.platform || '').slice(0, 20),
        lang: String(d.lang || '').slice(0, 20),
        first: old ? old.first : now,
        last: now,
        trialStart: (old && old.trialStart) || now
      };
      if (adminMails(env).includes(mail)) rec.plan = 'admin';
      if (tok) rec.tokh = await hashTok(tok);
      if (tok && legacy) rec.claimedAt = now;   // 6.10.13
      await env.USERS.put(key, JSON.stringify(rec));
      return json({ ...(tok ? { tok } : {}), ok: true, plan: rec.plan || 'launch', trialStart: rec.trialStart, trialEnd: addMonths(rec.trialStart, TRIAL_MONTHS) });
    }

    // once a day from the app: launch-period status + feature counts
    if (url.pathname === '/status' && req.method === 'POST') {
      if (!ALLOWED.includes(origin)) return new Response('forbidden', { status: 403, headers: cors });
      // 6.10.11: מגבלה נדיבה לכל כתובת IP לשעה, לפני כל גישה ל-KV (גם /status יוצר רשומה למייל חדש)
      const sn = await bump(env, 'rs:' + clientIp(req));
      if (sn != null && sn > LIM.status) return new Response('too many', { status: 429, headers: cors });
      const d = await readBody(req);
      if (!d) return new Response('bad request', { status: 400, headers: cors });
      const mail = cleanMail(d.mail);
      if (!validMail(mail)) return new Response('bad mail', { status: 400, headers: cors });
      const key = 'u:' + mail;
      const now = new Date().toISOString();
      const day = now.slice(0, 10);
      const stored = await env.USERS.get(key, 'json'), rec = stored || { mail, first: now };
      let ts = await tokState(rec, d.tok);
      if (ts === 'no' && await adminProof(env, req, d, mail)) ts = 'new';   // 6.10.15: מנהל במכשיר חדש
      // 6.10.7: מכשיר זר (בלי הקוד) לא מקבל את התוכנית של הרשומה — תמיד launch
      if (ts === 'no') { const t0 = rec.trialStart || now; return json({ ok: true, plan: 'launch', trialStart: t0, trialEnd: addMonths(t0, TRIAL_MONTHS), other: true, ...(adminMails(env).includes(mail) ? { adminMail: true } : {}) }); /* 6.10.16: כמו ב-/register */ }
      // 6.10.13: רשומה ישנה עם שם שמור נמסרת כאן רק עם אותו שם (d.name, שהאפליקציה שולחת מ-6.10.13).
      // בלי זה: הספירות נשמרות כמו קודם, אבל בלי קוד ובלי התוכנית של הרשומה.
      const legacy = !!stored && !stored.tokh, unproven = legacy && !legacyNameOk(stored, d.name);
      const tok = ts === 'new' && !unproven ? randTok() : '';
      if (tok) rec.tokh = await hashTok(tok);
      if (tok && legacy) rec.claimedAt = now;
      if (!rec.trialStart) rec.trialStart = now;
      rec.last = now;
      rec.ver = String(d.ver || '').slice(0, 12);
      if (rec.lastDay !== day) { rec.days = (rec.days || 0) + 1; rec.lastDay = day; }
      const usage = rec.usage && typeof rec.usage === 'object' ? rec.usage : {};
      const counts = d.counts && typeof d.counts === 'object' ? d.counts : {};
      let n = 0, size = Object.keys(usage).length;
      for (const [k, v] of Object.entries(counts)) {
        if (n++ > 80) break;
        const name = String(k).replace(/[^a-z0-9_]/gi, '').slice(0, 30);
        const val = Math.max(0, Math.min(10000, parseInt(v, 10) || 0));
        if (!name || !val || name === '__proto__') continue;
        // 6.10.12: Object.hasOwn — שם כמו constructor / toString קרא ערך בירושה והפך למחרוזת;
        // ושם חדש נוסף רק כשיש פחות מ-150 שמות (קודם הרשומה גדלה בלי סוף, 80 שמות חדשים בכל קריאה)
        if (Object.hasOwn(usage, name)) usage[name] = (+usage[name] || 0) + val;
        else if (size < 150) { usage[name] = val; size++; }
      }
      rec.usage = usage;
      if (adminMails(env).includes(mail)) rec.plan = 'admin';
      await env.USERS.put(key, JSON.stringify(rec)); // one write per user per day
      return json({ ok: true, plan: (!unproven && rec.plan) || 'launch', trialStart: rec.trialStart, trialEnd: addMonths(rec.trialStart, TRIAL_MONTHS), ...(tok ? { tok } : {}) });
    }

    // account deletion from the app's settings
    if (url.pathname === '/delete' && req.method === 'POST') {
      if (!ALLOWED.includes(origin)) return new Response('forbidden', { status: 403, headers: cors });
      // 6.10.12: מגבלה לכל כתובת IP לשעה (כמו /register), לפני כל גישה ל-KV
      const dn = await bump(env, 'rd:' + clientIp(req));
      if (dn != null && dn > LIM.del) return new Response('too many', { status: 429, headers: cors });
      const d = await readBody(req);
      const mail = cleanMail(d && d.mail);
      if (!validMail(mail)) return new Response('bad mail', { status: 400, headers: cors });
      const rec = await env.USERS.get('u:' + mail, 'json');
      if (!rec) return json({ ok: true });   // 6.10.12: אין רשומה — אין מה למחוק (בלי כתיבה מיותרת ל-KV)
      // 6.10.11: מחיקה רק עם הקוד של המכשיר ('ok'). קודם רשומה ישנה בלי קוד ('new') נמחקה לפי המייל לבדו.
      if (rec && (await tokState(rec, d.tok)) !== 'ok') return json({ error: 'other device' }, 403);
      // 6.10.13: רשומה ישנה שנמסרה למכשיר לפני פחות מיום — עוד לא נמחקת (מי שרק ידע את המייל לא ימחק מיד)
      if (rec.claimedAt && Date.now() - Date.parse(rec.claimedAt) < CLAIM_WAIT) return json({ error: 'claimed recently' }, 403);
      await env.USERS.delete('u:' + mail);
      return json({ ok: true });
    }

    // the in-app admin panel: the key comes in the body (never in the address)
    // 6.10.7: עמוד אחד בכל בקשה (300 משתמשים) — מעל ~1000 משתמשים בקשה אחת עברה את מגבלת פעולות ה-KV.
    // הלקוח ממשיך עם cursor עד שהוא null ומחשב לבד את הסיכום (features / registered / active7).
    if (url.pathname === '/admin' && req.method === 'POST') {
      // 6.10.7: הגנה מניחוש המפתח — 10 ניסיונות שגויים לכתובת בשעה, אחר כך 429 בלי לבדוק
      const af = 'af:' + (req.headers.get('CF-Connecting-IP') || 'unknown');
      // 6.10.11: עם D1 — סופרים לפני הבדיקה (אטומי), ומחזירים את הספירה כשהמפתח נכון. קודם 500 ניחושים
      // מקבילים קראו כולם 0 מה-KV. בלי D1 (או כשהוא לא עונה) — ה-KV כמו קודם.
      const afHour = hourNow(), afN = await bump(env, 'af:' + clientIp(req), 1, afHour);
      const fails = afN != null ? afN - 1 : (parseInt(await env.USERS.get(af), 10) || 0);
      if (fails >= LIM.adminFails) return new Response('too many', { status: 429, headers: cors });
      const d = await readBody(req);
      if (!env.ADMIN_KEY || !d || !sameText(d.key, env.ADMIN_KEY)) {
        if (afN == null) await env.USERS.put(af, String(fails + 1), { expirationTtl: 3600 });
        return new Response('forbidden', { status: 403, headers: cors });
      }
      if (afN != null) await bump(env, 'af:' + clientIp(req), -1, afHour);   // 6.10.11: מפתח נכון לא נספר ככישלון
      const cursor = typeof d.cursor === 'string' && d.cursor ? d.cursor : undefined;
      const r = await env.USERS.list({ prefix: 'u:', limit: 300, cursor });
      const vals = await Promise.all(r.keys.map(k => env.USERS.get(k.name, 'json')));
      const users = vals.filter(Boolean).map(v => {
        const u = v.usage || {};
        return { mail: v.mail, name: v.name || '', news: !!v.news, platform: v.platform || '', lang: v.lang || '',
          first: v.first || '', last: v.last || '', trialStart: v.trialStart || '',
          trialEnd: v.trialStart ? addMonths(v.trialStart, TRIAL_MONTHS) : '', days: v.days || 0, ver: v.ver || '',
          plan: v.plan || '', usage: u, total: Object.values(u).reduce((a, b) => a + (+b || 0), 0) };   // 6.10.12: ערך שאינו מספר (רשומה ישנה) לא הופך את הסכום למחרוזת
      });
      return new Response(JSON.stringify({ users, cursor: r.list_complete ? null : r.cursor, at: new Date().toISOString() }),
        { headers: { ...cors, 'Content-Type': 'application/json', 'Cache-Control': 'no-store' } });
    }
    // 6.10.7: GET /list ו-GET /stats הוסרו (המפתח עבר בכתובת). הייצוא ל-CSV נמצא בלוח הניהול.

    return new Response('siman-register', { status: 404, headers: cors });
  }
};
