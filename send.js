/* סימן — שליחה לחתימה ושיתוף בקישור (5.9.4: פס הסבר מעל המסמך, סימונים צהובים שאפשר להפעיל או להסיר,
   קו תחתון של טקסט (כתובת מייל) כבר לא נחשב מקום למילוי, הוספה אוטומטית במקום "הצבה מהירה").
   השולח מסמן איפה כל אחד חותם, מקבל קישור לכל חותם ושולח אותו בוואטסאפ או במייל.
   החותם פותח את הקישור בטלפון או במחשב, בלי הרשמה ובלי התקנה, וחותם.
   המסמך החתום נבנה בדפדפן: המקור + החתימות + עמוד תיעוד (מי חתם, מתי, מאיזה מכשיר).
   Needs: pdf.js (pdfjsLib), pdf-lib (PDFLib). */
(function(){
'use strict';
const API='https://siman-share.siman-app.workers.dev/docs';
const HOST=API.replace(/\/docs$/,'');
const LIST_KEY='siman.sent';
const COLORS=['#2E58CC','#D9480F','#1F8A4C','#7A3EB1','#C2255C','#0B7285','#8F5B00','#495057','#5F3DC4','#2B8A3E'];
const TYPES={sig:{l:'חתימה',w:.26,h:.06},initials:{l:'ראשי תיבות',w:.12,h:.05},name:{l:'שם החותם',w:.24,h:.035},date:{l:'תאריך',w:.16,h:.035},text:{l:'טקסט',w:.26,h:.035},check:{l:'תיבת סימון',w:.024,h:.024}};
const esc=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'})[c]);
const pdfjs=()=>{const p=window.pdfjsLib||window['pdfjs-dist/build/pdf'];if(p&&!p.GlobalWorkerOptions.workerSrc)p.GlobalWorkerOptions.workerSrc='pdf.worker.min.js';return p;};
const fmtDate=d=>{const x=new Date(d);return isNaN(x)?'':x.toLocaleString('he-IL',{day:'numeric',month:'numeric',year:'numeric',hour:'2-digit',minute:'2-digit'});};
const today=()=>new Date().toLocaleDateString('he-IL',{day:'2-digit',month:'2-digit',year:'numeric'});

/* ------------------------------------------------------------ server */
async function api(path,opt={},ms=90000){
  // 6.2: sending a document (it is kept on our server for the signers) asks for an email first; opening a link does not
  if(opt.method==='POST'&&path===''&&window.cloudGate&&!cloudGate('send'))throw new Error(window.CLOUD_REG_MSG||'צריך להירשם עם מייל');
  // 5.9.6: a request that hangs ends after a minute and a half with a clear message (before: "מעלה…" forever)
  const c=new AbortController(),tm=setTimeout(()=>c.abort(),ms);
  let r;try{r=await fetch(API+path,{...opt,signal:c.signal});}catch(e){throw new Error(e&&e.name==='AbortError'?'השרת לא ענה בזמן. בדקו את האינטרנט ונסו שוב':'אין חיבור לאינטרנט, או שהשירות לא זמין כרגע');}finally{clearTimeout(tm);}
  if(!r.ok){let m='';try{m=(await r.json()).error;}catch(_){}throw new Error(m||('שגיאה '+r.status));}
  return /json/.test(r.headers.get('Content-Type')||'')?r.json():new Uint8Array(await r.arrayBuffer());
}
const qs=a=>a.k?`?k=${encodeURIComponent(a.k)}`:a.t?`?t=${encodeURIComponent(a.t)}`:a.g?`?g=${encodeURIComponent(a.g)}${a.r?`&r=${encodeURIComponent(a.r)}`:''}`:`?v=${encodeURIComponent(a.v)}`;
const getMeta=(id,a)=>api(`/${id}${qs(a)}`);
const getPdf=(id,a)=>api(`/${id}/pdf${qs(a)}`);
const getOrig=(id,a)=>api(`/${id}/orig${qs(a)}`); // 5.9.6: the original Word / Excel / PowerPoint of a view link
const signLink=(id,t)=>`${HOST}/s/${id}/${t}`;
const viewLink=(id,v)=>`${HOST}/v/${id}/${v}`;
const groupLink=(id,t)=>`${HOST}/g/${id}/${t}`; // one link for a whole group: everyone writes their own name
const ownerLink=(id,k)=>`${HOST}/o/${id}#k=${k}`;

/* ------------------------------------------------------------ the signed document */
// draws a field's content into a picture with exactly the field's proportions
// written text (a name, a date, an answer) at a size that can be read: at least 12pt, even on a thin line.
// A long text gets a wider picture instead of tiny letters: it grows toward where the text continues.
async function textPng(t,wPt,hPt){
  const S=4,FONT=px=>`${px}px "Heebo","Arial",sans-serif`;const rtl=/[\u0590-\u05FF]/.test(t);
  const m=document.createElement('canvas').getContext('2d');
  let fs=Math.min(16,Math.max(12,hPt*.72));m.font=FONT(fs*S);
  while(fs>11&&m.measureText(t).width/S>wPt*.98){fs-=.5;m.font=FONT(fs*S);}
  const tw=m.measureText(t).width/S,w=Math.max(wPt,tw+4),h=Math.max(hPt,fs*1.35);
  const c=document.createElement('canvas');c.width=Math.round(w*S);c.height=Math.round(h*S);const g=c.getContext('2d');
  g.font=FONT(fs*S);g.fillStyle='#111';g.textBaseline='alphabetic';g.direction=rtl?'rtl':'ltr';g.textAlign=rtl?'right':'left';
  g.fillText(t,rtl?c.width-2*S:2*S,c.height-fs*.32*S);           // sits on the line, like handwriting
  return{bytes:new Uint8Array(await (await new Promise(r=>c.toBlob(r,'image/png'))).arrayBuffer()),w,h,rtl};
}
// a check mark drawn by hand: no font needed, so it always comes out the same
async function checkPng(sz){const S=8,c=document.createElement('canvas');c.width=c.height=Math.max(16,Math.round(sz*S));const g=c.getContext('2d'),n=c.width;
  g.strokeStyle='#111';g.lineWidth=n*.11;g.lineCap='round';g.lineJoin='round';g.beginPath();g.moveTo(n*.2,n*.52);g.lineTo(n*.42,n*.74);g.lineTo(n*.82,n*.26);g.stroke();
  return new Uint8Array(await (await new Promise(r=>c.toBlob(r,'image/png'))).arrayBuffer());}
async function fieldPng(f,val,wPt,hPt){
  const S=4,c=document.createElement('canvas');c.width=Math.max(8,Math.round(wPt*S));c.height=Math.max(8,Math.round(hPt*S));const g=c.getContext('2d');
  /* 6.10.11: תמונת חתימה שמגיעה מחותם אחר נטענת רק אם היא תמונה מוטמעת (data:image), כמו בתצוגה ב-sign.html. כתובת חיצונית הייתה נטענת מהרשת ו"מזהמת" את הקנבס, ואז הורדת העותק החתום נכשלה לכולם */
  if(val.png&&!/^data:image\/(png|jpeg);base64,[A-Za-z0-9+/=]+$/.test(val.png))return new Uint8Array(await (await new Promise(r=>c.toBlob(r,'image/png'))).arrayBuffer());
  if(val.png){const img=new Image();img.src=val.png;await img.decode();const k=Math.min(c.width/img.width,c.height/img.height);const w=img.width*k,h=img.height*k;
    g.drawImage(img,(c.width-w)/2,(c.height-h)/2,w,h);}
  else{const t=String(val.text||'');let fs=c.height*.72;g.font=`${fs}px "Heebo","Arial",sans-serif`;while(fs>6&&g.measureText(t).width>c.width*.98){fs-=1;g.font=`${fs}px "Heebo","Arial",sans-serif`;}
    g.fillStyle='#111';g.textBaseline='middle';g.direction=/[\u0590-\u05FF]/.test(t)?'rtl':'ltr';g.textAlign=g.direction==='rtl'?'right':'left';g.fillText(t,g.direction==='rtl'?c.width-2:2,c.height/2);}
  return new Uint8Array(await (await new Promise(r=>c.toBlob(r,'image/png'))).arrayBuffer());
}
// 6.10.9: מחזיר רשימת דפים: כשהחותמים לא נכנסים בדף אחד ממשיכים בדף נוסף (קודם מהשביעי בערך נעלמו),
// וטקסט ארוך (כותרת, סיבת סירוב) נשבר לכמה שורות במקום להיחתך
function auditCanvas(meta){
  const W=1190,H=1684,R=W-90,MAXW=W-180,out=[];let c,g,y;
  const foot=()=>{y=H-200;g.fillStyle='#D4DBE5';g.fillRect(90,y,W-180,2);y+=50;
    line('המסמך נחתם באמצעות סימן, עורך PDF בעברית',20,'#5D6982',false,32);
    line('כל חותם אישר שהוא מסכים לחתום על המסמך באופן אלקטרוני. הפרטים בעמוד זה נרשמו בזמן החתימה.',18,'#7A879E',false,30);};
  const page=()=>{if(g)foot();c=document.createElement('canvas');c.width=W;c.height=H;g=c.getContext('2d');g.fillStyle='#fff';g.fillRect(0,0,W,H);
    g.direction='rtl';g.textAlign='right';y=110;out.push(c);};
  const line=(t,sz,col,bold,dy)=>{g.font=`${bold?'700 ':''}${sz}px "Heebo","Arial",sans-serif`;g.fillStyle=col||'#16213A';g.direction='rtl';g.textAlign='right';
    const rows=[];let cur='';for(const w of String(t).split(/\s+/)){const n=cur?cur+' '+w:w;if(cur&&g.measureText(n).width>MAXW){rows.push(cur);cur=w;}else cur=n;}rows.push(cur);
    rows.forEach(r=>{g.fillText(r,R,y);y+=dy||sz*1.6;});};
  page();
  // a Hebrew label and a value in left-to-right order (dates, addresses, codes), so numbers are not reversed
  const pair=(lbl,val,sz,col,dy)=>{g.font=`${sz}px "Heebo","Arial",sans-serif`;g.fillStyle=col||'#5D6982';g.direction='rtl';g.textAlign='right';g.fillText(lbl,R,y);
    const w=g.measureText(lbl).width;g.direction='ltr';g.textAlign='right';g.fillText(String(val),R-w-10,y);g.direction='rtl';y+=dy||sz*1.6;};
  g.fillStyle='#16213A';g.fillRect(0,0,W,24);g.fillStyle='#FFD43B';g.fillRect(R-120,52,120,8);
  line('תעודת חתימה',46,'#16213A',true,80);
  line(meta.title,30,'#16213A',true,52);
  pair('מזהה המסמך:',meta.id,22);
  line(`נשלח על ידי: ${meta.from&&meta.from.name||'—'}`,22,'#5D6982');
  if(meta.from&&meta.from.mail)pair('מייל:',meta.from.mail,22);
  pair('נוצר:',fmtDate(meta.created),22);
  g.font='18px monospace';g.fillStyle='#5D6982';g.direction='ltr';g.textAlign='right';g.fillText('SHA-256: '+meta.hash,R,y);y+=36;g.direction='rtl';g.textAlign='right';
  g.fillStyle='#D4DBE5';g.fillRect(90,y,W-180,2);y+=50;
  for(const s of meta.signers){
    if(y>H-260-(s.reason?260:200)){page();line('תעודת חתימה (המשך)',30,'#16213A',true,48);line(meta.title,22,'#5D6982',false,40);y+=10;} // 6.10.9: דף המשך
    const st=s.status==='signed'?'✓ חתם/ה':s.status==='declined'?'✗ סירב/ה לחתום':'ממתין/ה לחתימה';
    line(`${s.name} — ${st}`,28,s.status==='signed'?'#1F8A4C':s.status==='declined'?'#C2362B':'#8F5B00',true,44);
    if(s.at)pair('מועד:',`${fmtDate(s.at)}${s.tz?` (${s.tz})`:''}`,20,null,32);
    if(s.ip)pair('כתובת רשת:',`${s.ip}${s.country?` (${s.country})`:''}`,20,null,32);
    if(s.ua)pair('מכשיר:',devName(s.ua).replace(' ב-',' / '),20,null,32);
    if(s.reason)line(`סיבה: ${s.reason}`,20,'#5D6982',false,32);
    y+=18;
  }
  foot();
  return out;
}
function devName(ua){ua=String(ua||'');const os=/iPhone/.test(ua)?'iPhone':/iPad/.test(ua)?'iPad':/Android/.test(ua)?'Android':/Windows/.test(ua)?'Windows':/Mac OS/.test(ua)?'Mac':/Linux/.test(ua)?'Linux':'';
  const br=/Edg\//.test(ua)?'Edge':/SamsungBrowser/.test(ua)?'Samsung Internet':/Chrome\//.test(ua)?'Chrome':/Firefox\//.test(ua)?'Firefox':/Safari\//.test(ua)?'Safari':'';return [br,os].filter(Boolean).join(' ב-')||'לא ידוע';}
async function buildSigned(meta,pdfBytes){
  const{PDFDocument,degrees}=PDFLib;const doc=await PDFDocument.load(pdfBytes,{ignoreEncryption:true});const pages=doc.getPages();
  for(const s of meta.signers){if(s.status!=='signed'||!s.values)continue;
    for(const f of meta.fields.filter(x=>x.signer===s.n)){const val=s.values[f.id];const pg=pages[f.page];if(!val||!pg||!f.r)continue;
      const rot=((pg.getRotation().angle%360)+360)%360;const[x1,y1,x2,y2]=f.r;const minX=Math.min(x1,x2),maxX=Math.max(x1,x2),minY=Math.min(y1,y2),maxY=Math.max(y1,y2);const Wr=maxX-minX,Hr=maxY-minY;
      if(f.type==='check'){if(!val.text&&!val.png)continue;const pngB=await checkPng(Math.max(Wr,Hr));const im=await doc.embedPng(pngB);const sz=Math.min(Wr,Hr),cx=minX+(Wr-sz)/2,cy=minY+(Hr-sz)/2;
        /* 6.10.11: ה-✓ מסתובב עם העמוד, כמו שאר השדות (קודם בעמוד מסובב הוא יצא שוכב) */
        pg.drawImage(im,rot===90?{x:cx+sz,y:cy,width:sz,height:sz,rotate:degrees(90)}:rot===180?{x:cx+sz,y:cy+sz,width:sz,height:sz,rotate:degrees(180)}:rot===270?{x:cx,y:cy+sz,width:sz,height:sz,rotate:degrees(270)}:{x:cx,y:cy,width:sz,height:sz});continue;}
      if(!val.png&&rot===0&&String(val.text||'').trim()){const tp=await textPng(String(val.text).trim(),Wr,Hr);const im=await doc.embedPng(tp.bytes);
        pg.drawImage(im,{x:tp.rtl?maxX-tp.w:minX,y:minY,width:tp.w,height:tp.h});continue;}
      const side=rot===90||rot===270;const img=await doc.embedPng(await fieldPng(f,val,side?Hr:Wr,side?Wr:Hr));
      const o=rot===90?{x:maxX,y:minY,width:Hr,height:Wr,rotate:degrees(90)}:rot===180?{x:maxX,y:maxY,width:Wr,height:Hr,rotate:degrees(180)}:rot===270?{x:minX,y:maxY,width:Hr,height:Wr,rotate:degrees(270)}:{x:minX,y:minY,width:Wr,height:Hr};
      pg.drawImage(img,o);}}
  for(const c of auditCanvas(meta)){const png=await doc.embedPng(new Uint8Array(await (await new Promise(r=>c.toBlob(r,'image/png'))).arrayBuffer())); // 6.10.9: כמה דפי תעודה
    const p=doc.addPage([595.28,841.89]);p.drawImage(png,{x:0,y:0,width:595.28,height:841.89});c.width=c.height=0;}
  doc.setProducer('Siman');doc.setKeywords(['siman',meta.id]);doc.setModificationDate(new Date());
  return doc.save();
}

/* ------------------------------------------------------------ where a form asks for a signature */
// the title of a text field: what the signer is asked to write ("שם התלמיד", "כיתה")
const cleanLabel=t=>String(t||'').replace(/[|_=~<>"'`.,;()\[\]{}:：\-–—]+/g,' ').replace(/\s+/g,' ').trim().slice(0,40);
// form fields of the PDF (signature fields, and text fields named name/date/signature), and printed labels
// such as "חתימה: ______", "תאריך:", "שם מלא:" — the blank next to them is where the field goes
async function findTargets(pages){
  const out=[];const LBL=/^(חתימת\s*\S+|חתימה|ת\.?\s?ז\.?|תאריך|שם\s*מלא|שם\s*ה\S+|שם|signature|sign here|date|full name|name)\s*[:：]?\s*(_{2,}|\.{3,}|-{3,})?\s*$/i;
  // the same with the blank first ("____ :תאריך"), as some PDFs store right-to-left lines
  const LBL2=/^(_{2,}|\.{3,}|-{3,})\s*[:：]?\s*(חתימת\s*\S+|חתימה|תאריך|שם\s*מלא|שם\s*ה\S+|שם|signature|date|name)\s*[:：]?$/i;
  for(let i=0;i<pages.length;i++){const{page,vp}=pages[i];const W=vp.width,H=vp.height;
    try{for(const a of await page.getAnnotations()){if(a.subtype!=='Widget'||a.hidden)continue;const ft=a.fieldType;if(ft!=='Sig'&&ft!=='Tx')continue;
      const nm=`${a.fieldName||''} ${a.alternativeText||''}`;const kind=ft==='Sig'||/sign|חתימ/i.test(nm)?'sig':/date|תאריך/i.test(nm)?'date':/name|שם/i.test(nm)?'name':null;if(!kind)continue;
      const r=vp.convertToViewportRectangle(a.rect);const x=Math.min(r[0],r[2])/W,y=Math.min(r[1],r[3])/H,w=Math.abs(r[2]-r[0])/W,h=Math.abs(r[3]-r[1])/H;
      if(w>.01&&h>.005)out.push({page:i,x,y,w,h,kind,src:'form',label:/[\u0590-\u05FF]/.test(a.alternativeText||'')?cleanLabel(a.alternativeText):''});}}catch(_){}
    try{const tc=await page.getTextContent();
      for(const it of tc.items){const s=String(it.str||'').trim();if(!s||s.length>40)continue;let m=LBL.exec(s);if(!m){const r=LBL2.exec(s);if(r)m=[r[0],r[2],r[1]];}if(!m)continue;
        // "שם התלמיד" / "שם החברה" is a detail to write, not the signer's own name
        const kind=/חתימ|sign/i.test(m[1])?'sig':/תאריך|date/i.test(m[1])?'date':/ת\.?\s?ז/.test(m[1])?null:/^שם\s*ה/.test(m[1])&&!/^שם\s*ה(הורה|חותם|חותמת|מבקש|מבקשת|מצהיר|מצהירה|עובד|עובדת|לקוח|לקוחה|משתתף|משתתפת)$/.test(m[1].replace(/[:：]/g,'').trim())?'text':'name';if(!kind)continue;
        const tx=it.transform,fh=Math.hypot(tx[2],tx[3])||10;const p1=vp.convertToViewportPoint(tx[4],tx[5]),p2=vp.convertToViewportPoint(tx[4]+(it.width||fh*s.length*.5),tx[5]+fh);
        const lx=Math.min(p1[0],p2[0]),rx=Math.max(p1[0],p2[0]),top=Math.min(p1[1],p2[1]),bot=Math.max(p1[1],p2[1]);
        const rtl=/[\u0590-\u05FF]/.test(s);let x0,x1;
        if(m[2]){const k=m[2].length/s.length;if(rtl){x0=lx;x1=lx+(rx-lx)*k;}else{x1=rx;x0=rx-(rx-lx)*k;}}  // the blank is part of the same text
        else{const tw=(kind==='sig'?.26:.2)*W;if(rtl){x1=lx-6;x0=Math.max(0,x1-tw);}else{x0=rx+6;x1=Math.min(W,x0+tw);}}
        if(x1-x0<W*.05)continue;
        out.push({page:i,x:x0/W,y:top/H,w:(x1-x0)/W,h:Math.max(.012,(bot-top)/H),kind,src:'text',label:cleanLabel(m[1])});}}catch(_){}
  }
  // the same place found twice (a form field over its printed line): keep the form field
  return out.filter((t,i)=>!out.some((o,j)=>j<i&&o.page===t.page&&Math.abs(o.x-t.x)<.03&&Math.abs(o.y-t.y)<.02)).sort((a,b)=>a.page-b.page||a.y-b.y||b.x-a.x);
}

// a scanned form has no text: the blank lines are found in the picture, and the label next to each is read with OCR
function findBlanks(g,W,H){
  const d=g.getImageData(0,0,W,H).data,dark=new Uint8Array(W*H);
  for(let i=0,j=0;i<dark.length;i++,j+=4)dark[i]=(d[j]*.3+d[j+1]*.59+d[j+2]*.11)<160?1:0;
  const minL=W*.05,maxL=W*.75,gap=Math.max(3,Math.round(W*.004)),runs=[];
  for(let y=0;y<H;y++){let x=0;const row=y*W;
    while(x<W){if(!dark[row+x]){x++;continue;}let x1=x,miss=0,e=x;while(e<W&&miss<=gap){if(dark[row+e]){x1=e;miss=0;}else miss++;e++;}
      if(x1-x>=minL&&x1-x<=maxL){let fill=0;for(let k=x;k<=x1;k++)fill+=dark[row+k];if(fill/(x1-x+1)>.7)runs.push({x0:x,x1,y});}x=e;}}
  // runs on neighbouring rows are one line; a thick one is a picture or a filled box, not a blank
  const lines=[];
  for(const r of runs){const l=lines.find(l=>r.y-l.y1<=2&&r.x0<l.x1&&r.x1>l.x0);if(l){l.y1=r.y;l.x0=Math.min(l.x0,r.x0);l.x1=Math.max(l.x1,r.x1);}else lines.push({x0:r.x0,x1:r.x1,y0:r.y,y1:r.y});}
  // a faint or dotted blank comes out in pieces: pieces on the same row with a small gap are one blank
  const thin=lines.filter(l=>l.y1-l.y0<=Math.max(5,H*.004)).sort((a,b)=>a.y0-b.y0||a.x0-b.x0),out=[];
  for(const l of thin){const o=out.find(o=>Math.abs(o.y1-l.y1)<=Math.max(3,H*.002)&&l.x0-o.x1<W*.012&&o.x0-l.x1<W*.012);
    if(o){o.x0=Math.min(o.x0,l.x0);o.x1=Math.max(o.x1,l.x1);o.y0=Math.min(o.y0,l.y0);o.y1=Math.max(o.y1,l.y1);}else out.push({...l});}
  // 5.9.4: a line with letters sitting on it is underlined text (an e-mail address, a link), not a blank to fill
  const band=Math.max(6,Math.round(H*.011));
  // (and a stroke inside a line of letters has letters below it too)
  const cover=(l,ya,yb)=>{ya=Math.max(0,ya);yb=Math.min(H-1,yb);if(yb<=ya)return 0;let cols=0;
    for(let x=l.x0;x<=l.x1;x++){for(let y=ya;y<=yb;y++)if(dark[y*W+x]){cols++;break;}}return cols/(l.x1-l.x0+1);};
  const writtenOn=l=>cover(l,l.y0-band,l.y0-3)>.4||cover(l,l.y1+3,l.y1+Math.round(band*.6))>.4;
  return out.filter(l=>l.x1-l.x0<=maxL&&!writtenOn(l));
}
// the label next to a blank, read on its own (a single line of Hebrew reads far better than the whole page)
let LW=null;
const HOOK={
  ready:()=>!!window.Tesseract||typeof TESS_URL!=='undefined',
  async ocrLine(c){
    if(!LW){if(!window.Tesseract)await loadScript(TESS_URL);LW=await Tesseract.createWorker('heb',1,typeof TESS_OPT!=='undefined'?TESS_OPT:{});await LW.setParameters({tessedit_pageseg_mode:'7'});}
    const{data}=await LW.recognize(c);return data.text||'';},
  async done(){if(LW){try{await LW.terminate();}catch(_){}LW=null;}}
};
function labelKind(t){
  t=String(t||'').replace(/[|_=~<>"'״׳`.,;()\[\]{}]/g,' ').replace(/\s+/g,' ').trim();
  if(/ח?ת?ימ[תה]|חתימ|signature|sign/i.test(t))return'sig';
  if(/תארי|אריך|date/i.test(t))return'date';
  if(/ש[םס]\s*:?\s*$|ש[םס]\s*(ה?הור|ההור|מלא|החות)|full name|^name/i.test(t))return'name';
  if(/ש[םס]\s|משפח|זהות|ת\s?ז\b|כתוב|טלפו|כית[הת]|תלמיד|מספר|address|phone/i.test(t))return'text';
  return null;
}
// a scrambled text layer (control characters, letters of a script nobody writes in) reads as nothing: the page is scanned for its blanks
const garbledText=t=>{const m=String(t||'').match(/[\u0000-\u0008\u000B-\u001F\u0530-\u058F\u10A0-\u10FF\uE000-\uF8FF\uFFFD]/g);return !!m&&m.length>=Math.max(2,Math.round(String(t).length*.03));};
async function scanTargets(pages,skip){
  if(!HOOK.ready())return[];
  const out=[];
  try{
    for(let i=0;i<pages.length&&i<12;i++){if(skip&&skip(i))continue;const{page}=pages[i];
      let txt='';try{txt=(await page.getTextContent()).items.map(x=>x.str).join('').trim();}catch(_){}
      if(txt.length>40&&!garbledText(txt))continue;     // a page with real text: found from its text already
      const v1=page.getViewport({scale:1}),sc=Math.min(4,2200/Math.max(v1.width,v1.height)),vp=page.getViewport({scale:sc});
      const c=document.createElement('canvas');c.width=Math.round(vp.width);c.height=Math.round(vp.height);const g=c.getContext('2d',{willReadFrequently:true});
      g.fillStyle='#fff';g.fillRect(0,0,c.width,c.height);await page.render({canvasContext:g,viewport:vp}).promise;
      const W=c.width,H=c.height,lines=findBlanks(g,W,H);
      for(const ln of lines.slice(0,40)){
        // the label: to the right of the blank (Hebrew), up to the next blank on the same row
        const nextR=lines.filter(o=>o!==ln&&Math.abs(o.y1-ln.y1)<H*.01&&o.x0>ln.x1).reduce((m,o)=>Math.min(m,o.x0),W);
        const x0=ln.x1+2,x1=Math.min(W,ln.x1+W*.3,nextR-2),y0=Math.max(0,ln.y1-H*.035),y1=Math.min(H,ln.y1+H*.004);
        if(x1-x0<W*.03)continue;
        const k=2,cc=document.createElement('canvas');cc.width=Math.round((x1-x0)*k);cc.height=Math.round((y1-y0)*k);const gg=cc.getContext('2d');
        gg.fillStyle='#fff';gg.fillRect(0,0,cc.width,cc.height);gg.drawImage(c,x0,y0,x1-x0,y1-y0,0,0,cc.width,cc.height);
        let text='';try{text=await HOOK.ocrLine(cc);}catch(e){console.warn('label ocr',e);break;}
        const kind=labelKind(text);if(!kind)continue;
        const lh=Math.min(H*.03,Math.max(H*.012,(ln.y1-y0)*.55));
        out.push({page:i,x:ln.x0/W,y:Math.max(0,ln.y0-lh)/H,w:(ln.x1-ln.x0)/W,h:lh/H,kind,src:'text',scan:true,label:cleanLabel(text)});
      }
    }
  }finally{await HOOK.done();}
  return out;
}

// printed check boxes ("☐ אני מסכים/ה"): small hollow squares in the page picture, found by their four dark sides
function findBoxes(g,W,H){
  const d=g.getImageData(0,0,W,H).data,dark=new Uint8Array(W*H);
  for(let i=0,j=0;i<dark.length;i++,j+=4)dark[i]=(d[j]*.3+d[j+1]*.59+d[j+2]*.11)<150?1:0;
  const minS=Math.max(8,Math.round(W*.015)),maxS=Math.round(W*.05),out=[];  // smaller than ~9pt is a letter (a final mem is a hollow square too)
  const rowDark=(y,x0,x1)=>{let n=0;for(let x=x0;x<=x1;x++)n+=dark[y*W+x];return n/(x1-x0+1);};
  const colDark=(x,y0,y1)=>{let n=0;for(let y=y0;y<=y1;y++)n+=dark[y*W+x];return n/(y1-y0+1);};
  for(let y=0;y<H-minS;y++){let x=0;const row=y*W;
    while(x<W){if(!dark[row+x]){x++;continue;}let e=x;while(e<W&&dark[row+e])e++;const len=e-x;
      if(len>=minS&&len<=maxS&&y+len<H){const x0=x,x1=e-1,s=len;
        // the top side is this run; look for a bottom side and two vertical sides of the same length (a square, +-15%)
        let found=null;
        for(let yb=y+Math.round(s*.85);yb<=Math.min(H-1,y+Math.round(s*1.15));yb++){if(rowDark(yb,x0,x1)>=.8){found=yb;break;}}
        if(found!==null&&colDark(x0,y,found)>=.8&&colDark(x1,y,found)>=.8){
          const ih=found-y;let inner=0,cnt=0;for(let yy=y+Math.round(ih*.3);yy<=found-Math.round(ih*.3);yy++)for(let xx=x0+Math.round(s*.3);xx<=x1-Math.round(s*.3);xx++){inner+=dark[yy*W+xx];cnt++;}
          // a check box stands alone: a light ring around it (a letter has its neighbours right next to it)
          // (its label sits on one side, so one side may be busy; above and below must be clear, and the sides thin)
          const m=Math.max(3,Math.round(s*.25));
          const band=(ya,yb,xa,xb)=>{let n=0,c=0;for(let yy=Math.max(0,ya);yy<=Math.min(H-1,yb);yy++)for(let xx=Math.max(0,xa);xx<=Math.min(W-1,xb);xx++){n+=dark[yy*W+xx];c++;}return c?n/c:1;};
          const gp=Math.max(2,Math.round(s*.12)); // past the line's own thickness and its soft edge
          const top=band(y-m-gp,y-1-gp,x0,x1),bot=band(found+1+gp,found+m+gp,x0,x1),lft=band(y,found,x0-m-gp,x0-1-gp),rgt=band(y,found,x1+1+gp,x1+m+gp);
          let th=0;const cx=x0+(s>>1);while(y+th<=found&&dark[(y+th)*W+cx])th++;
          if(cnt&&inner/cnt<.25&&top<.06&&bot<.06&&(lft<.06||rgt<.06)&&th/s<=.2&&!out.some(o=>Math.abs(o.x-x0)<s*.6&&Math.abs(o.y-y)<s*.6))out.push({x:x0,y,w:s,h:ih+1});}}
      x=e;}}
  return out.filter(b=>b.w>=minS).slice(0,80);
}
// the boxes of a page, as targets (kind "check"); the page is drawn once, small
async function boxTargets(pages){
  const out=[];
  for(let i=0;i<pages.length&&i<40;i++){const{page}=pages[i];
    try{const v1=page.getViewport({scale:1}),sc=Math.min(2.5,1400/Math.max(v1.width,v1.height)),vp=page.getViewport({scale:sc});
      const c=document.createElement('canvas');c.width=Math.round(vp.width);c.height=Math.round(vp.height);const g=c.getContext('2d',{willReadFrequently:true});
      g.fillStyle='#fff';g.fillRect(0,0,c.width,c.height);await page.render({canvasContext:g,viewport:vp}).promise;
      const W=c.width,H=c.height;
      for(const b of findBoxes(g,W,H))out.push({page:i,x:b.x/W,y:b.y/H,w:b.w/W,h:b.h/H,kind:'check',src:'box',label:''});
    }catch(e){console.warn('boxes',e);}
  }
  return out;
}

/* ------------------------------------------------------------ the list of documents I sent */
const listGet=()=>{try{return JSON.parse(localStorage.getItem(LIST_KEY)||'[]');}catch(_){return[];}};
const listSet=l=>{try{localStorage.setItem(LIST_KEY,JSON.stringify(l.slice(0,200)));}catch(_){}};

/* ------------------------------------------------------------ the screen */
const CSS=`
#snd [hidden]{display:none!important} /* 6.6.1: buttons with their own display rule stayed visible when hidden */
#snd{--n:#16213A;--m:#FFD43B;--b:#2E58CC;--l:#D4DBE5;--t:#16213A;--mu:#5D6982;position:fixed;inset:0;z-index:950;display:flex;flex-direction:column;background:#E4E8EF;color:var(--t);direction:rtl;font:14px/1.4 "SF-heebo","Heebo",system-ui,sans-serif}
#snd *{box-sizing:border-box}
#snd .s-top{display:flex;align-items:center;gap:10px;padding:8px 14px;background:var(--n);color:#E4EAF4;min-height:52px}
#snd .s-top b{font-size:16px}#snd .s-top .grow{flex:1}
#snd .s-x{background:none;border:0;color:#C9D3E6;font-size:26px;line-height:1;cursor:pointer;padding:2px 8px;border-radius:8px}#snd .s-x:hover{background:rgba(255,255,255,.1)}
#snd .s-btn{border:1px solid var(--l);background:#fff;color:var(--t);border-radius:9px;padding:8px 14px;font:inherit;cursor:pointer;display:inline-flex;align-items:center;gap:6px;white-space:nowrap}
#snd .s-btn:hover{background:#F3F5F9}#snd .s-btn.pri{background:var(--m);border-color:var(--m);color:var(--n);font-weight:700}#snd .s-btn.pri:hover{filter:brightness(.96)}
#snd .s-btn.dark{background:var(--n);border-color:var(--n);color:#fff}#snd .s-btn:disabled{opacity:.45;cursor:default}
#snd .s-btn.sm{padding:5px 10px;font-size:13px;border-radius:7px}#snd .s-btn.wa{background:#25D366;border-color:#25D366;color:#073b1c;font-weight:600}
#snd .s-main{flex:1;display:flex;min-height:0}
#snd .s-side{width:300px;flex:none;background:#fff;border-inline-start:1px solid var(--l);overflow:auto;padding:16px;display:flex;flex-direction:column;gap:14px}
#snd .s-side h3{margin:0;font-size:13px;color:var(--mu);font-weight:600}
#snd .s-pages{flex:1;overflow:auto;padding:24px 16px 80px;display:flex;flex-direction:column;align-items:center;gap:18px}
#snd .s-page{position:relative;background:#fff;box-shadow:0 12px 30px -14px rgba(22,33,58,.45);flex:none}
#snd .s-page canvas{display:block;width:100%;height:100%}
#snd .s-lay{position:absolute;inset:0}#snd.arm .s-lay{cursor:crosshair}
#snd .s-pn{position:absolute;bottom:-20px;inset-inline-start:0;font-size:11px;color:var(--mu)}
#snd .s-f{position:absolute;border:2px solid;border-radius:5px;display:flex;align-items:center;justify-content:center;font-size:12px;font-weight:600;cursor:move;user-select:none;touch-action:none;overflow:hidden}
#snd .s-f.on{box-shadow:0 0 0 3px rgba(46,88,204,.25)}#snd .s-f span{pointer-events:none;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;padding:0 4px}
#snd .s-f .del{position:absolute;top:-1px;inset-inline-end:-1px;width:18px;height:18px;border:0;border-radius:0 3px 0 6px;color:#fff;font-size:13px;line-height:18px;cursor:pointer;padding:0;display:none}
#snd .s-f.on .del{display:block}#snd .s-f .lbl{position:absolute;top:-1px;inset-inline-start:-1px;width:18px;height:18px;border:0;border-radius:3px 0 6px 0;color:#fff;font-size:11px;line-height:18px;cursor:pointer;padding:0;display:none}#snd .s-f.on .lbl{display:block}#snd .s-f .rs{position:absolute;bottom:-2px;inset-inline-start:-2px;width:12px;height:12px;cursor:nesw-resize;display:none}#snd .s-f.on .rs{display:block}
#snd .sg{display:flex;align-items:center;gap:8px;padding:6px 8px;border:1px solid var(--l);border-radius:9px;cursor:pointer}
#snd .sg.on{border-color:var(--b);box-shadow:0 0 0 2px rgba(46,88,204,.15)}#snd .sg i{width:12px;height:12px;border-radius:50%;flex:none}
#snd .sg input{flex:1;min-width:0;border:0;font:inherit;background:none;outline:none;padding:4px 0}
#snd .sg button{border:0;background:none;color:#8E9AB3;cursor:pointer;font-size:16px;padding:0 4px}#snd .sg small{color:var(--mu);font-size:11px;white-space:nowrap}
#snd .tools{display:grid;grid-template-columns:1fr 1fr;gap:6px}
#snd .tool{border:1px dashed #9AA6B8;background:#F7F8FB;border-radius:8px;padding:9px 6px;cursor:pointer;font:inherit;font-size:13px;color:var(--t)}
#snd .tool.on{border-style:solid;border-color:var(--b);background:#EAF0FD;color:var(--b);font-weight:600}
#snd textarea,#snd .s-in{width:100%;border:1px solid var(--l);border-radius:8px;padding:8px 10px;font:inherit;resize:vertical}
#snd .ck{display:flex;gap:8px;align-items:center;font-size:13px}
#snd .hint{font-size:12px;color:var(--mu);line-height:1.5;margin:0}
#snd .s-wide{flex:1;overflow:auto;padding:28px 16px 60px}#snd .s-card{max-width:680px;margin:0 auto 14px;background:#fff;border-radius:14px;padding:18px 20px;box-shadow:0 8px 24px -14px rgba(22,33,58,.35)}
#snd .s-card h2{margin:0 0 6px;font-size:20px}#snd .s-card h4{margin:0 0 8px;font-size:15px;display:flex;align-items:center;gap:8px}
#snd .lnk{display:flex;gap:6px;flex-wrap:wrap;align-items:center;margin-top:8px}#snd .lnk input{flex:1;min-width:180px;direction:ltr;font:12.5px monospace;border:1px solid var(--l);border-radius:8px;padding:8px;background:#F7F8FB}
#snd .chip{display:inline-flex;align-items:center;gap:5px;border-radius:20px;padding:3px 10px;font-size:12.5px;background:#F1F3F7;margin:3px 0 0 4px}
#snd .chip.ok{background:#E3F4EA;color:#1F6B3B}#snd .chip.no{background:#FBE7E5;color:#A02B22}#snd .chip.wait{background:#FFF4D6;color:#7A5300}
#snd .bar{height:6px;border-radius:4px;background:#EEF1F5;overflow:hidden;margin:8px 0}#snd .bar i{display:block;height:100%;background:#1F8A4C}
#snd .empty{text-align:center;color:var(--mu);padding:40px 10px}
#snd .s-toast{position:fixed;left:50%;transform:translateX(-50%);bottom:calc(22px + env(safe-area-inset-bottom));z-index:960;background:#16213A;color:#fff;border-inline-start:4px solid #FFD43B;padding:11px 18px;border-radius:10px;box-shadow:0 12px 30px -10px rgba(0,0,0,.5);max-width:92vw;font-size:14px;transition:opacity .2s;opacity:0;pointer-events:none}
#snd .s-toast.on{opacity:1}#snd .s-toast.err{border-color:#E5484D}
#snd .tool.combo{grid-column:1/-1;border-style:solid;background:#FFF8DB;border-color:#E9C46A}
#snd .s-load{position:absolute;inset:0;display:grid;place-items:center;background:rgba(228,232,239,.85);font-size:15px;z-index:5}
#snd .how{display:flex;flex-direction:column;gap:6px}
#snd .hw{display:flex;flex-direction:column;align-items:flex-start;gap:2px;text-align:start;border:1px solid var(--l);background:#fff;border-radius:10px;padding:9px 11px;font:inherit;cursor:pointer;color:var(--t)}
#snd .hw span{font-size:12px;color:var(--mu);line-height:1.35}#snd .hw.on{border-color:var(--b);background:#EAF0FD;box-shadow:0 0 0 2px rgba(46,88,204,.15)}#snd .hw.on b{color:var(--b)}
#snd .tool{touch-action:none;cursor:grab}
#snd .s-ghost{position:fixed;z-index:970;pointer-events:none;padding:6px 10px;border-radius:7px;background:#EAF0FD;border:2px solid var(--b);color:var(--b);font-weight:600;font-size:12.5px;transform:translate(-50%,-50%);box-shadow:0 8px 20px -8px rgba(0,0,0,.4);white-space:nowrap}
#snd .s-tg{position:absolute;inset:0;pointer-events:none}
#snd .s-t{position:absolute;border:1.5px dashed #D49A00;background:rgba(255,212,59,.14);border-radius:4px}#snd .s-t.chk{border-radius:3px}#snd .s-t.chk i{display:none}
#snd .s-f.chk{border-radius:3px;min-width:14px;min-height:14px}#snd .s-f.chk span{font-size:11px;padding:0}#snd .s-f.chk .lbl{display:none}#snd .s-f.chk .rs{display:none}#snd .s-f.chk.on .del{top:-20px;inset-inline-end:-2px;border-radius:50%}
#snd .s-hint{position:fixed;left:50%;transform:translateX(-50%);bottom:24px;max-width:min(420px,calc(100% - 24px));padding:10px 14px;border-radius:14px;background:#16213A;color:#fff;font-size:13.5px;line-height:1.45;box-shadow:0 10px 24px -10px rgba(0,0,0,.5);z-index:3;pointer-events:none;transition:opacity .3s}#snd .s-hint.off{opacity:0}#snd .s-pages{position:relative}
#snd .s-t i{position:absolute;bottom:100%;inset-inline-start:0;font-style:normal;font-size:10px;font-weight:600;line-height:1;color:#7A5300;background:#FFF4D6;padding:2px 4px;border-radius:3px;white-space:nowrap;margin-bottom:1px}
#snd .s-tg{z-index:2}#snd .s-lay{z-index:3;pointer-events:none}#snd .s-lay .s-f{pointer-events:auto}#snd.arm .s-page canvas{cursor:crosshair}#snd .s-t{pointer-events:auto;cursor:pointer;transition:background .15s}#snd .s-t:hover{background:rgba(255,212,59,.32)}
#snd .s-t .tx{position:absolute;top:50%;margin-top:-9px;inset-inline-end:-22px;width:18px;height:18px;border-radius:50%;border:0;background:#7A5300;color:#fff;font-size:12px;line-height:18px;text-align:center;padding:0;cursor:pointer;opacity:.85}
#snd .s-t.chk .tx{display:none}#snd .s-t .tx:hover{opacity:1}
#snd .s-guide{position:sticky;top:-14px;z-index:4;align-self:stretch;max-width:900px;margin:-10px auto 0;width:100%;background:#16213A;color:#fff;border-radius:12px;padding:10px 14px;font-size:13.5px;line-height:1.55;box-shadow:0 10px 24px -14px rgba(0,0,0,.6)}
#snd .s-guide b.n{display:inline-grid;place-items:center;width:20px;height:20px;border-radius:50%;background:#FFD43B;color:#16213A;font-size:12px;margin-inline-end:5px}
#snd .s-guide .now{color:#FFD43B;font-weight:700}#snd .s-guide small{display:block;color:#AEB9CF;font-size:12px;margin-top:3px}
#snd .s-guide.pulse{animation:sgp .45s 3}@keyframes sgp{50%{box-shadow:0 0 0 5px #FFD43B}}
#snd .qp-why{font-size:12px;color:var(--mu);margin:10px 0 0;line-height:1.45}
#snd .s-f.snap{box-shadow:0 0 0 4px rgba(255,212,59,.75)}
#snd .qp>summary{list-style:none;cursor:pointer;width:100%;justify-content:center}#snd .qp>summary::-webkit-details-marker{display:none}
#snd .qp-in{border:1px solid var(--l);border-radius:10px;padding:10px;margin-top:6px;display:flex;flex-direction:column;gap:9px;background:#FAFBFD}
#snd .qp-row{display:flex;flex-wrap:wrap;gap:5px 12px;align-items:center}#snd .qp-row>b{width:100%;font-size:12px;color:var(--mu)}
#snd .ck small{color:var(--mu)}#snd .ck input:disabled+span{opacity:.5}
#snd .resp{display:flex;flex-wrap:wrap;gap:2px;margin:6px 0}#snd button.chip{border:0;cursor:pointer;font:inherit;font-size:12.5px}#snd button.chip:hover{filter:brightness(.94)}
@media (max-width:760px){#snd .s-main{flex-direction:column-reverse}#snd .s-side{width:auto;max-height:46vh;border:0;border-top:1px solid var(--l)}#snd .s-pages{padding:14px 8px 40px}#snd .s-hint{bottom:96px}}
`;
let U=null; // the open screen
function shell(title,actions){
  if(!document.getElementById('sndCss')){const s=document.createElement('style');s.id='sndCss';s.textContent=CSS;document.head.append(s);}
  close();const root=document.createElement('div');root.id='snd';root.setAttribute('role','dialog');root.setAttribute('aria-label',title);
  root.innerHTML=`<div class="s-top"><b>${esc(title)}</b><span class="grow"></span>${actions||''}<button class="s-x" data-x aria-label="סגירה">×</button></div><div class="s-body" style="flex:1;display:flex;flex-direction:column;min-height:0;position:relative"></div>`;
  document.body.append(root);U={root,body:root.querySelector('.s-body')};
  root.querySelector('[data-x]').onclick=()=>{if(U&&U.dirty&&!confirm('לצאת בלי לשלוח? מה שסימנת לא יישמר.'))return;close();};
  U.onKey=e=>{if(!U)return;e.stopImmediatePropagation();
    if(e.key==='Escape'&&!U.dirty){close();return;}
    if(U.onDel)U.onDel(e);};
  window.addEventListener('keydown',U.onKey,true);
  return U;
}
function close(){if(!U)return;window.removeEventListener('keydown',U.onKey,true);if(U.cleanup)U.cleanup();U.root.remove();U=null;}
function say(msg,err){
  if(!U){alert(msg);return;}let t=U.root.querySelector('.s-toast');if(!t){t=document.createElement('div');t.className='s-toast';t.setAttribute('role','status');U.root.append(t);}
  t.textContent=msg;t.classList.toggle('err',!!err);t.classList.add('on');clearTimeout(t._h);t._h=setTimeout(()=>t.classList.remove('on'),err?6000:3500);
}
const busy=(on,msg)=>{if(!U)return;let l=U.body.querySelector('.s-load');if(on){if(!l){l=document.createElement('div');l.className='s-load';U.body.append(l);}l.textContent=msg||'רגע…';}else if(l)l.remove();};

/* ---------- step 1: who signs and where */
async function open(opts){
  const{bytes,name}=opts;const title=String(name||'מסמך').replace(/\.pdf$/i,'');
  const u=shell('שליחה לחתימה',`<button class="s-btn pri" data-go>יצירת קישורים לחתימה</button>`);
  u.opts=opts;u.dirty=true;u.signers=[{name:''}];u.cur=0;u.fields=[];u.tools=new Set(['sig']);u.sel=null;u.how='named';u.targets=[];
  if(opts.selfName)u.signers=[{name:''}];
  u.body.innerHTML=`<div class="s-main"><div class="s-pages" tabindex="0" aria-label="עמודי המסמך"><div class="s-guide" data-guide role="status"></div></div><aside class="s-side">
    <label><h3>שם המסמך</h3><input class="s-in" data-title value="${esc(title)}" maxlength="120" dir="auto"></label>
    <div><h3 style="margin-bottom:8px">איך שולחים?</h3><div class="how" role="radiogroup" aria-label="איך שולחים">
      <button class="hw on" data-how="named" role="radio" aria-checked="true"><b>לאנשים לפי שם</b><span>קישור אישי לכל חותם, עם מעקב מי חתם</span></button>
      <button class="hw" data-how="open" role="radio" aria-checked="false"><b>קישור אחד לקבוצה</b><span>למשל לקבוצת הורים: כל אחד כותב את השם שלו וחותם</span></button></div></div>
    <div data-openbox hidden><h3 style="margin-bottom:6px">חוץ מהשם, לבקש מכל חותם לכתוב גם… (לא חובה)</h3><input class="s-in" data-ask maxlength="60" dir="auto" placeholder="למשל: שם התלמיד/ה">
      <p class="hint" style="margin-top:6px">כל מי שפותח את הקישור כותב קודם את השם שלו. אם כתבת כאן משהו (למשל "שם התלמיד/ה"), הוא יתבקש לכתוב גם את זה, ותראה את התשובה ברשימת החותמים ליד השם שלו. אם יש בטופס שדה טקסט עם אותה כותרת, הוא מתמלא לבד. אפשר להשאיר ריק.</p></div>
    <div data-named><h3 style="margin-bottom:8px">מי חותם?</h3><div data-signers style="display:flex;flex-direction:column;gap:6px"></div>
      <button class="s-btn sm" data-add style="margin-top:8px">+ הוספת חותם</button>
      <label class="ck" style="margin-top:10px"><input type="checkbox" data-seq> לחתום לפי הסדר (כל אחד אחרי הקודם)</label></div>
    <div><h3 style="margin-bottom:2px">מה להוסיף בשביל <span data-who></span>?</h3><p class="hint" style="margin-bottom:8px">בוחרים כאן, ואז לוחצים על המסמך במקום שבו זה יופיע</p><div class="tools"><button class="tool combo" data-combo>חתימה + שם החותם + תאריך</button>${Object.entries(TYPES).map(([k,v])=>`<button class="tool${k==='sig'?' on':''}" data-tool="${k}" aria-pressed="${k==='sig'}">${v.l}</button>`).join('')}</div>
      <button class="s-btn sm" data-clrt hidden style="margin-top:8px;width:100%;justify-content:center">הסרת כל הסימונים הצהובים</button>
      <p class="qp-why">לא רוצה לסמן ידנית? סימן יכול להוסיף את השדות בעצמו, במקומות שמצא בטופס או בסוף המסמך.</p>
      <details class="qp" data-qp style="margin-top:6px"><summary class="s-btn sm">הוספה אוטומטית של שדות…</summary><div class="qp-in">
        <div class="qp-row"><b>מה להוסיף</b><label class="ck"><input type="checkbox" data-qt="sig" checked><span>חתימה</span></label><label class="ck"><input type="checkbox" data-qt="name" checked><span>שם החותם</span></label><label class="ck"><input type="checkbox" data-qt="date" checked><span>תאריך</span></label><label class="ck"><input type="checkbox" data-qt="initials"><span>ראשי תיבות</span></label><label class="ck" data-qtext><input type="checkbox" data-qt="text" checked><span>שדות טקסט של הטופס (שם התלמיד, ת״ז…)</span></label><label class="ck" data-qtcheck hidden><input type="checkbox" data-qt="check" checked><span>תיבות הסימון של הטופס</span></label></div>
        <div class="qp-row"><b>איפה</b><label class="ck"><input type="radio" name="qpw" value="form" data-qw><span>במקומות החתימה שבטופס <small data-qpn></small></span></label><label class="ck"><input type="radio" name="qpw" value="end" data-qw checked><span>בסוף המסמך</span></label><label class="ck"><input type="radio" name="qpw" value="each" data-qw><span>בתחתית כל עמוד</span></label></div>
        <div class="qp-row" data-qpwho><b>בשביל מי</b><label class="ck"><input type="radio" name="qpp" value="all" checked><span>כל החותמים</span></label><label class="ck"><input type="radio" name="qpp" value="cur"><span>רק <span data-qpcur></span></span></label></div>
        <button class="s-btn sm pri" data-qpgo>להוסיף עכשיו</button></div></details></div>
    <label><h3>הודעה לחותמים (לא חובה)</h3><textarea data-note rows="2" maxlength="500" dir="auto" placeholder="למשל: נא לחתום עד יום חמישי. תודה!"></textarea></label>
    <p class="hint">המסמך נשמר בשרת של סימן 30 יום ונמחק לבד. אפשר למחוק אותו קודם, מ"המסמכים ששלחתי".</p>
  </aside></div>`;
  const P=u.body.querySelector('.s-pages');
  busy(true,'טוען את המסמך…');
  try{
    const pdf=await pdfjs().getDocument({data:bytes.slice(0),isEvalSupported:false}).promise;u.pdf=pdf;u.pages=[];
    /* 6.10.12: הניקוי נקבע מיד: סגירה בזמן הטעינה סוגרת את המסמך (קודם הוא נשאר בזיכרון והמשיך לצייר ולחפש תיבות ברקע) */
    if(U!==u){pdf.destroy();return;}u.cleanup=()=>{if(u.io)u.io.disconnect();if(u.pdf)u.pdf.destroy();};
    const avail=Math.min(900,P.clientWidth-32);
    // 6.10.9: העמודים מצוירים אחד-אחד וכשמתקרבים אליהם בגלילה (קודם כולם בבת אחת: באייפד עם 25+ עמודים
    // נגמר זיכרון הקנבסים ועמודים יצאו ריקים), ובמסמך של יותר מ-15 עמודים ברזולוציה 1
    const dpr=pdf.numPages>15?1:Math.min(2,devicePixelRatio||1),q=[];let busyR=false;
    const pump=async()=>{if(busyR)return;busyR=true;
      while(q.length){const x=q.shift();if(!x.near||x.drawn)continue;try{x.cv.width=x.vp.width*dpr;x.cv.height=x.vp.height*dpr;x.drawn=true;x.rendering=true;await x.pg.render({canvasContext:x.cv.getContext('2d'),viewport:x.pg.getViewport({scale:x.sc*dpr})}).promise;}catch(e){console.warn('page render',e);}x.rendering=false;
        if(!x.near){x.cv.width=x.cv.height=0;x.drawn=false;}}
      busyR=false;};
    /* 6.10.11: עמוד שהתרחק מהתצוגה משוחרר (הציור מתאפס) ומצויר שוב כשחוזרים אליו. קודם כל עמוד שצויר נשאר בזיכרון עד הסגירה (100 עמודים: מאות MB) */
    const io='IntersectionObserver' in window?new IntersectionObserver(es=>{for(const e of es){const x=e.target._r;if(!x)continue;
        if(e.isIntersecting){x.near=true;if(!x.drawn&&!q.includes(x))q.push(x);}
        else{x.near=false;if(x.drawn&&!x.rendering){x.cv.width=x.cv.height=0;x.drawn=false;}}}
      pump();},{root:P,rootMargin:'1200px 0px'}):null;u.io=io;
    for(let i=1;i<=pdf.numPages;i++){const pg=await pdf.getPage(i);const v1=pg.getViewport({scale:1});const sc=avail/v1.width;const vp=pg.getViewport({scale:sc});
      const box=document.createElement('div');box.className='s-page';box.style.width=vp.width+'px';box.style.height=vp.height+'px';box.dataset.p=i-1;
      const cv=document.createElement('canvas');cv.dir='ltr';cv.style.direction='ltr';box.append(cv);
      const lay=document.createElement('div');lay.className='s-lay';box.append(lay);const pn=document.createElement('span');pn.className='s-pn';pn.textContent=`עמוד ${i} מתוך ${pdf.numPages}`;box.append(pn);P.append(box);
      u.pages.push({vp,box,lay,page:pg});
      box._r={pg,cv,vp,sc,near:!io};if(io)io.observe(box);else{q.push(box._r);pump();}
    }
  }catch(e){if(U!==u)return;/* 6.10.12: המשתמש סגר בזמן הטעינה: לא סוגרים חלון אחר ולא מציגים שגיאה */busy(false);u.dirty=false;close();throw new Error('לא הצלחתי לקרוא את המסמך: '+(e.message||e));}
  busy(false);
  const side=u.body.querySelector('.s-side');
  try{u.targets=await findTargets(u.pages);}catch(_){u.targets=[];}
  if(U!==u)return; // 6.10.12
  const TL={sig:'מקום לחתימה',name:'מקום לשם',date:'מקום לתאריך',text:'מקום לטקסט',check:'תיבת סימון'};
  const drawTargets=list=>{for(const t of list){const pgx=u.pages[t.page];let tg=pgx.box.querySelector('.s-tg');if(!tg){tg=document.createElement('div');tg.className='s-tg';pgx.box.insertBefore(tg,pgx.lay);}
    const el=document.createElement('div');el.className='s-t'+(t.kind==='check'?' chk':'');el.style.cssText=`left:${t.x*100}%;top:${t.y*100}%;width:${t.w*100}%;height:${t.h*100}%`;
    const nm=t.kind==='text'&&t.label?`מקום לטקסט: ${t.label}`:(TL[t.kind]||'מקום לחתימה');
    el.innerHTML=`<i>${esc(nm)}</i><button class="tx" aria-label="הסרת הסימון" title="זה לא מקום למילוי: להסיר">×</button>`;el.title=`${nm} — לחיצה מוסיפה כאן שדה`;t.el=el;tg.append(el);}
    refreshHints();};
  // 5.9.4: a yellow place is a suggestion: a tap turns it into a field, × removes it; a place already used is hidden
  const refreshHints=()=>{let n=0;for(const t of u.targets){if(!t.el)continue;const off=t.gone||taken(t);t.el.hidden=off;if(!off)n++;}
    const b=side.querySelector('[data-clrt]');if(b)b.hidden=!n;guide();};
  const guide=()=>{const g=u.body.querySelector('[data-guide]');if(!g)return;
    const now=[...u.tools].sort((a,b)=>ORDER.indexOf(a)-ORDER.indexOf(b)).map(t=>TYPES[t].l).join(' + ');
    const yellow=u.targets.some(t=>t.el&&!t.el.hidden);
    g.innerHTML=u.fields.length
      ?`לחיצה על המסמך תוסיף: <span class="now">${esc(now)}</span><small>שדה שכבר הוספת: גוררים כדי להזיז, מושכים מהפינה כדי להגדיל, × כדי למחוק${yellow?'. סימון צהוב: לחיצה עליו מוסיפה שם שדה, × מסיר אותו':''}</small>`
      :`<b class="n">1</b>בוחרים מימין מה להוסיף &nbsp; <b class="n">2</b>לוחצים על המסמך במקום שבו זה יופיע<small>עכשיו לחיצה תוסיף: <span class="now">${esc(now)}</span>${yellow?'. המקומות הצהובים הם מה שסימן זיהה בטופס: לחיצה עליהם מוסיפה שם שדה, × מסיר סימון שאינו במקום':''}</small>`;};
  const qpCount=(busyMsg)=>{const fr=side.querySelector('[data-qw][value="form"]'),n=u.targets.length;fr.disabled=!n;side.querySelector('[data-qpn]').textContent=busyMsg||(n?`(נמצאו ${n})`:'(לא נמצאו במסמך)');if(n&&!fr.checked&&!u.qpTouched)fr.checked=true;};
  // 5.8.2: printed check boxes, in the background
  (async()=>{let boxes=[];try{boxes=await boxTargets(u.pages);}catch(e){console.warn('box targets',e);}
    if(U!==u||!boxes.length)return;u.targets.push(...boxes);u.targets.sort((a,b)=>a.page-b.page||a.y-b.y||b.x-a.x);drawTargets(boxes);qpCount();
    side.querySelector('[data-qtcheck]').hidden=false;say(`נמצאו בטופס ${boxes.length} תיבות סימון. לוחצים על תיבה כדי שהחותם יוכל לסמן בה`);})();
  side.addEventListener('change',e=>{if(e.target.matches('[data-qw]'))u.qpTouched=true;});
  // scanned pages: read in the background, the screen is already usable
  (async()=>{const withText=new Set(u.targets.map(t=>t.page));
    let scanned=false;for(const p of u.pages){try{const t=(await p.page.getTextContent()).items.map(x=>x.str).join('').trim();if(t.length<=40||garbledText(t)){scanned=true;break;}}catch(_){}}
    if(!scanned||!HOOK.ready())return;
    qpCount('(מחפש בטופס הסרוק…)');say('המסמך סרוק: מחפש בו את מקומות החתימה…');
    let more=[];try{more=await scanTargets(u.pages,i=>withText.has(i));}catch(e){console.warn('scan targets',e);}
    if(U!==u)return;
    u.targets.push(...more);u.targets.sort((a,b)=>a.page-b.page||a.y-b.y||b.x-a.x);drawTargets(more);qpCount();
    say(more.length?`נמצאו בטופס ${more.length} מקומות למילוי (מסומנים בצהוב). לחיצה על סימון מוסיפה שם שדה, × מסיר אותו`:'לא מצאתי בטופס הסרוק מקומות חתימה. בוחרים שדה ולוחצים על המסמך במקום שבו הוא יופיע');})();
  const drawSigners=()=>{
    const qw=side.querySelector('[data-qpwho]');if(qw){qw.hidden=u.how==='open'||u.signers.length<2;const c=side.querySelector('[data-qpcur]');if(c)c.textContent=u.signers[u.cur].name||`חותם ${u.cur+1}`;}
    if(u.how==='open'){const w=side.querySelector('[data-who]');w.textContent='כל חותם';w.style.color=COLORS[0];refreshHints();return;}
    const box=side.querySelector('[data-signers]');
    box.innerHTML=u.signers.map((s,i)=>`<div class="sg${i===u.cur?' on':''}" data-i="${i}"><i style="background:${COLORS[i%COLORS.length]}"></i><input value="${esc(s.name)}" placeholder="השם של חותם ${i+1}" maxlength="60" dir="auto" data-name="${i}"><small>${u.fields.filter(f=>f.signer===i).length} שדות</small>${u.signers.length>1?`<button data-del="${i}" title="הסרה" aria-label="הסרת החותם">×</button>`:''}</div>`).join('');
    side.querySelector('[data-who]').textContent=u.signers[u.cur].name||`חותם ${u.cur+1}`;side.querySelector('[data-who]').style.color=COLORS[u.cur%COLORS.length];
    refreshHints();
  };
  const fieldTitle=f=>`${f.type==='text'&&f.label?f.label:TYPES[f.type].l}${u.how==='open'?'':` · ${u.signers[f.signer].name||'חותם '+(f.signer+1)}`}`;
  const retitle=f=>{if(!f.el)return;f.el.title=fieldTitle(f);const sp=f.el.querySelector('span');if(sp&&f.type!=='check')sp.textContent=fieldTitle(f);};
  const askLabel=f=>{const v=prompt('מה החותם צריך לכתוב כאן? (למשל: שם התלמיד, כיתה, תעודת זהות)',f.label||'');if(v!==null){f.label=cleanLabel(v);retitle(f);}};
  const fieldEl=f=>{const pgx=u.pages[f.page];const el=document.createElement('div');el.className='s-f'+(f.type==='check'?' chk':'');const col=COLORS[f.signer%COLORS.length];
    el.style.cssText=`left:${f.x*100}%;top:${f.y*100}%;width:${f.w*100}%;height:${f.h*100}%;border-color:${col};background:${col}1F;color:${col}`;
    el.title=fieldTitle(f);el.innerHTML=`<span>${f.type==='check'?'✓':esc(fieldTitle(f))}</span><button class="del" style="background:${col}" aria-label="מחיקה">×</button>${f.type==='text'?`<button class="lbl" style="background:${col}" aria-label="שינוי הכותרת" title="מה החותם צריך לכתוב כאן">✎</button>`:''}<i class="rs" style="background:${col}"></i>`;
    f.el=el;pgx.lay.append(el);return el;};
  const redraw=()=>{for(const p of u.pages)p.lay.innerHTML='';for(const f of u.fields){fieldEl(f);if(f===u.sel)f.el.classList.add('on');}drawSigners();};
  const select=f=>{u.sel=f;for(const x of u.fields)x.el&&x.el.classList.toggle('on',x===f);};
  const add=(page,x,y,type,signer)=>{const T=TYPES[type];const pgx=u.pages[page];const ar=pgx.vp.width/pgx.vp.height;
    const w=T.w,h=T.h*ar;const f={page,type,signer,x:Math.max(0,Math.min(1-w,x-w/2)),y:Math.max(0,Math.min(1-h,y-h/2)),w,h};u.fields.push(f);fieldEl(f);select(f);drawSigners();return f;};
  // several fields at once: the first where the click was, the rest one under the other
  const ORDER=['sig','initials','name','date','text','check'];
  const placeGroup=(page,x,y,types,signer)=>{types=ORDER.filter(t=>types.includes(t));let top=null;const made=[];
    for(const t of types){const f=add(page,x,top===null?y:0,t,signer);if(top!==null){f.y=Math.min(1-f.h,top);f.el.style.top=f.y*100+'%';}top=f.y+f.h+.006;made.push(f);}return made;};
  // a field fits itself into a place to sign: a form field exactly, a printed line by sitting on it
  const setPos=f=>Object.assign(f.el.style,{left:f.x*100+'%',top:f.y*100+'%',width:f.w*100+'%',height:f.h*100+'%'});
  const fitTo=(f,t)=>{if(f.type==='text'&&t.label&&!f.label){f.label=t.label;retitle(f);}if(t.src==='form'||t.src==='box'){f.x=t.x;f.y=t.y;f.w=t.w;f.h=Math.max(t.h,.01);}
    else{f.x=t.x;f.w=t.w;f.y=Math.max(0,Math.min(1-f.h,t.y+t.h*1.15-f.h));}
    setPos(f);f.el.classList.add('snap');setTimeout(()=>f.el&&f.el.classList.remove('snap'),800);refreshHints();};
  const taken=(t,f)=>u.fields.some(o=>o!==f&&o.page===t.page&&o.x<t.x+t.w&&o.x+o.w>t.x&&o.y<t.y+t.h*1.2&&o.y+o.h>t.y-t.h*.2&&Math.abs((o.x+o.w/2)-(t.x+t.w/2))<t.w/2);
  const snapField=f=>{let best=null,bd=.04;const want=f.type==='initials'?'sig':f.type;const cx=f.x+f.w/2,cy=f.y+f.h/2;
    for(const t of u.targets){if(t.page!==f.page||taken(t,f))continue;const dx=Math.max(t.x-cx,0,cx-(t.x+t.w)),dy=Math.max(t.y-cy,0,cy-(t.y+t.h));
      if((t.kind==='check')!==(f.type==='check'))continue;const d=Math.hypot(dx,dy)+(t.kind&&f.type!=='text'&&t.kind!==want?.025:0);if(d<bd){bd=d;best=t;}}
    if(best){fitTo(f,best);return true;}return false;};
  const setHow=m=>{if(m===u.how)return;
    if(m==='open'){if(u.fields.some(f=>f.signer>0)&&!confirm('בקישור לקבוצה יש סוג חותם אחד. השדות של שאר החותמים יימחקו. להמשיך?'))return;
      u.saved=u.signers;u.fields.filter(f=>f.signer>0).forEach(f=>f.el&&f.el.remove());u.fields=u.fields.filter(f=>f.signer===0);u.signers=[{name:'חותם'}];u.cur=0;}
    else{u.signers=u.saved&&u.saved.length?u.saved:[{name:''}];if(u.signers[0].name==='חותם')u.signers[0].name='';u.cur=0;}
    u.how=m;side.querySelectorAll('[data-how]').forEach(b=>{const on=b.dataset.how===m;b.classList.toggle('on',on);b.setAttribute('aria-checked',on);});
    side.querySelector('[data-named]').hidden=m==='open';side.querySelector('[data-openbox]').hidden=m!=='open';
    u.root.querySelector('[data-go]').textContent=m==='open'?'יצירת קישור לקבוצה':'יצירת קישורים לחתימה';
    redraw();if(m==='open')setTimeout(()=>side.querySelector('[data-ask]').focus(),30);};
  // quick placement, by choice
  const quick=()=>{
    const where=(side.querySelector('[data-qw]:checked')||{}).value||'end';
    const types=[...side.querySelectorAll('[data-qt]:checked')].map(x=>x.dataset.qt).filter(t=>(t!=='text'&&t!=='check')||where==='form');if(!types.length){say('בוחרים לפחות שדה אחד',1);return;}
    const who=u.how==='open'||u.signers.length<2||(side.querySelector('[name=qpp]:checked')||{}).value==='cur'?[u.cur]:u.signers.map((_,i)=>i);
    let added=0;
    if(where==='form'){
      const byKind={};for(const t of u.targets)(byKind[t.kind||'sig']=byKind[t.kind||'sig']||[]).push(t);
      const miss=[];
      for(const type of ORDER.filter(t=>types.includes(t))){if(type==='initials'&&types.includes('sig'))continue;const list=byKind[type==='initials'?'sig':type]||[];if(!list.length){miss.push(TYPES[type].l);continue;}
        list.forEach((t,j)=>{if(taken(t))return;const f=add(t.page,t.x+t.w/2,t.y+t.h/2,type,who[j%who.length]);fitTo(f,t);added++;});}
      if(miss.filter(m=>m!==TYPES.text.l&&m!==TYPES.check.l).length)setTimeout(()=>say(`בטופס לא נמצא מקום ל${miss.filter(m=>m!==TYPES.text.l&&m!==TYPES.check.l).join(', ל')}. אפשר לגרור אותם ידנית`),1200);
    }else{
      const pgs=where==='each'?u.pages.map((_,i)=>i):[u.pages.length-1];const n=who.length;
      for(const pi of pgs)who.forEach((s,i)=>{const col=n<=2?(i===0?.75:.25):(1-(i%3+.5)/3);const row=Math.floor(i/(n<=2?2:3));added+=placeGroup(pi,col,(where==='each'?.84:.78)-row*.13,types,s).length;});
    }
    side.querySelector('[data-qp]').open=false;drawSigners();
    say(added?`נוספו ${added} שדות. אפשר לגרור אותם למקום המדויק`:'לא נוספו שדות: המקומות כבר תפוסים',!added);};
  let dragged=false;
  side.addEventListener('click',e=>{
    if(dragged){dragged=false;e.preventDefault();return;}
    const hit=q=>{const x=e.target.closest(q);return x&&side.contains(x)?x:null;};
    const hw=hit('[data-how]');if(hw){setHow(hw.dataset.how);return;}
    if(hit('[data-qpgo]')){quick();return;}
    if(hit('[data-clrt]')){u.targets.forEach(t=>{t.gone=true;});refreshHints();say('הסימונים הצהובים הוסרו. אפשר להוסיף שדות בכל מקום במסמך');return;}
    const paint=()=>{side.querySelectorAll('[data-tool]').forEach(b=>{const on=u.tools.has(b.dataset.tool);b.classList.toggle('on',on);b.setAttribute('aria-pressed',on);});guide();};
    if(hit('[data-combo]')){u.tools=new Set(['sig','name','date']);paint();say('נבחרו חתימה, שם החותם ותאריך. לוחצים על המסמך במקום החתימה');return;}
    const t=hit('[data-tool]');if(t){const k=t.dataset.tool;if(u.tools.has(k)){if(u.tools.size>1)u.tools.delete(k);}else u.tools.add(k);paint();return;}
    const d=hit('[data-del]');if(d){const i=+d.dataset.del;u.fields=u.fields.filter(f=>f.signer!==i);u.fields.forEach(f=>{if(f.signer>i)f.signer--;});u.signers.splice(i,1);u.cur=Math.min(u.cur,u.signers.length-1);redraw();return;}
    const r=hit('.sg');if(r){const i=+r.dataset.i;if(i!==u.cur){u.cur=i;side.querySelectorAll('.sg').forEach(x=>x.classList.toggle('on',+x.dataset.i===i));
      const w=side.querySelector('[data-who]');w.textContent=u.signers[i].name||`חותם ${i+1}`;w.style.color=COLORS[i%COLORS.length];}
      if(e.target.tagName!=='INPUT')side.querySelector(`[data-name="${i}"]`).focus();return;}
    if(hit('[data-add]')){if(u.signers.length>=10)return;u.signers.push({name:''});u.cur=u.signers.length-1;drawSigners();side.querySelector(`[data-name="${u.cur}"]`).focus();return;}
  });
  // drag a field from the list onto the document (mouse and touch)
  let drag=null;
  side.addEventListener('pointerdown',e=>{const tb=e.target.closest('.tool');if(!tb||!side.contains(tb)||e.button>0)return;
    drag={tb,types:tb.dataset.combo!==undefined?['sig','name','date']:[tb.dataset.tool],x0:e.clientX,y0:e.clientY,ghost:null};try{tb.setPointerCapture(e.pointerId);}catch(_){}});
  side.addEventListener('pointermove',e=>{if(!drag)return;
    if(!drag.ghost){if(Math.hypot(e.clientX-drag.x0,e.clientY-drag.y0)<7)return;drag.ghost=document.createElement('div');drag.ghost.className='s-ghost';drag.ghost.textContent=drag.types.map(t=>TYPES[t].l).join(' + ');u.root.append(drag.ghost);}
    drag.ghost.style.left=e.clientX+'px';drag.ghost.style.top=e.clientY+'px';});
  const dragEnd=e=>{if(!drag)return;const d=drag;drag=null;if(!d.ghost)return;d.ghost.remove();dragged=true;setTimeout(()=>{dragged=false;},60);
    if(e.type==='pointercancel')return;const el=document.elementFromPoint(e.clientX,e.clientY);const box=el&&el.closest('.s-page');if(!box||!P.contains(box))return;
    const R=box.getBoundingClientRect();const made=placeGroup(+box.dataset.p,(e.clientX-R.left)/R.width,(e.clientY-R.top)/R.height,d.types,u.cur);
    let snapped=0;for(const f of made)if(snapField(f))snapped++;if(snapped)say('השדה נצמד למקום בטופס');
    const t=made.find(f=>f.type==='text'&&!f.label);if(t)setTimeout(()=>askLabel(t),50);};
  side.addEventListener('pointerup',dragEnd);side.addEventListener('pointercancel',dragEnd);
  side.addEventListener('focusin',e=>{const n=e.target.dataset&&e.target.dataset.name;if(n===undefined||+n===u.cur)return;u.cur=+n;
    side.querySelectorAll('.sg').forEach(x=>x.classList.toggle('on',+x.dataset.i===u.cur));const w=side.querySelector('[data-who]');w.textContent=u.signers[u.cur].name||`חותם ${u.cur+1}`;w.style.color=COLORS[u.cur%COLORS.length];});
  side.addEventListener('input',e=>{const n=e.target.dataset.name;if(n!==undefined){u.signers[+n].name=e.target.value;side.querySelector('[data-who]').textContent=e.target.value||`חותם ${+n+1}`;
    for(const f of u.fields)if(f.signer===+n&&f.el)retitle(f);}});
  u.root.classList.add('arm');
  // place, move and resize fields
  P.addEventListener('pointerdown',e=>{
    const lb=e.target.closest('.lbl');if(lb){const f=u.fields.find(x=>x.el&&x.el.contains(lb));if(f){e.preventDefault();askLabel(f);}return;}
    const del=e.target.closest('.del');if(del){const f=u.fields.find(x=>x.el&&x.el.contains(del));u.fields=u.fields.filter(x=>x!==f);f.el.remove();u.sel=null;drawSigners();return;}
    const fe=e.target.closest('.s-f');const box=e.target.closest('.s-page');if(box&&!P.contains(box))return;if(!box)return;const pgx=u.pages[+box.dataset.p];const R=pgx.box.getBoundingClientRect();
    if(fe){const f=u.fields.find(x=>x.el===fe);select(f);e.preventDefault();const rs=e.target.classList.contains('rs');const x0=e.clientX,y0=e.clientY,o={...f};fe.setPointerCapture(e.pointerId);
      const mv=ev=>{const dx=(ev.clientX-x0)/R.width,dy=(ev.clientY-y0)/R.height;
        if(rs){const nw=Math.max(.04,Math.min(1-o.x+ (o.w), o.w-dx));f.x=Math.max(0,o.x+o.w-nw);f.w=o.x+o.w-f.x;f.h=Math.max(.015,Math.min(1-o.y,o.h+dy));}
        else{f.x=Math.max(0,Math.min(1-f.w,o.x+dx));f.y=Math.max(0,Math.min(1-f.h,o.y+dy));}
        Object.assign(fe.style,{left:f.x*100+'%',top:f.y*100+'%',width:f.w*100+'%',height:f.h*100+'%'});};
      const up=()=>{fe.removeEventListener('pointermove',mv);fe.removeEventListener('pointerup',up);if(!rs&&(Math.abs(f.x-o.x)>.004||Math.abs(f.y-o.y)>.004))snapField(f);};fe.addEventListener('pointermove',mv);fe.addEventListener('pointerup',up);return;}
    // 5.8.2: a field is placed only by a short tap that does not move. A scroll, a pinch, a long press
    // or a drag used to drop a signature on every touch of the screen.
    if(tap&&tap.id!==e.pointerId){tap=null;return;}
    const he=e.target.closest('.s-t');const hint=he?u.targets.find(t=>t.el===he):null;
    tap={id:e.pointerId,x:e.clientX,y:e.clientY,t:Date.now(),box,R,hint,drop:!!(hint&&e.target.closest('.tx'))};
  });
  let tap=null;
  const tapEnd=e=>{const t=tap;if(!t||t.id!==e.pointerId)return;tap=null;
    if(e.type!=='pointerup'||Date.now()-t.t>450||Math.hypot(e.clientX-t.x,e.clientY-t.y)>8)return;
    if(e.target.closest('.s-f'))return;
    if(t.hint&&t.drop){t.hint.gone=true;refreshHints();say('הסימון הוסר');return;}
    if(t.hint){fromHint(t.hint);return;}
    const made=placeGroup(+t.box.dataset.p,(t.x-t.R.left)/t.R.width,(t.y-t.R.top)/t.R.height,[...u.tools],u.cur);
    for(const f of made)snapField(f);
    const tx=made.find(f=>f.type==='text'&&!f.label);if(tx)setTimeout(()=>askLabel(tx),50);};
  // a field exactly on a yellow place: the place's own kind (a text place keeps its title), or the chosen set on a place to sign
  const fromHint=h=>{const kinds=h.kind==='sig'&&u.tools.has('sig')?[...u.tools].filter(k=>k!=='text'&&k!=='check'):[h.kind==='initials'?'sig':h.kind||'sig'];
    const made=placeGroup(h.page,h.x+h.w/2,h.y+h.h/2,kinds,u.cur);fitTo(made[0],h);
    for(const f of made.slice(1))snapField(f);
    const tx=made.find(f=>f.type==='text'&&!f.label);if(tx)setTimeout(()=>askLabel(tx),50);
    else if(made[0].type==='text')say(`נוסף שדה "${made[0].label}". אפשר לשנות את הכותרת ב-✎, להזיז או למחוק`);};
  P.addEventListener('pointerup',tapEnd);P.addEventListener('pointercancel',tapEnd);
  P.addEventListener('pointermove',e=>{if(tap&&tap.id===e.pointerId&&Math.hypot(e.clientX-tap.x,e.clientY-tap.y)>8)tap=null;});
  // on a touch screen: say once how fields are placed
  if(matchMedia('(pointer:coarse)').matches){const h=document.createElement('div');h.className='s-hint';h.innerHTML='<b>הקשה קצרה</b> על המסמך מוסיפה שדה במקום הזה. גלילה לא מוסיפה כלום.';u.root.append(h);setTimeout(()=>h.classList.add('off'),7000);setTimeout(()=>h.remove(),7500);}
  u.onDel=e=>{if((e.key==='Delete'||e.key==='Backspace')&&u.sel&&!/INPUT|TEXTAREA/.test(document.activeElement.tagName)){e.preventDefault();u.sel.el.remove();u.fields=u.fields.filter(x=>x!==u.sel);u.sel=null;drawSigners();}};
  u.cleanup=()=>{if(u.io)u.io.disconnect();if(u.pdf)u.pdf.destroy();}; // 6.10.9
  drawTargets(u.targets);qpCount();
  if(u.targets.length)setTimeout(()=>say(`נמצאו במסמך ${u.targets.length} מקומות למילוי (מסומנים בצהוב). לחיצה על סימון מוסיפה שם שדה, × מסיר אותו`),400);
  drawSigners();
  const mapFields=()=>u.fields.map(f=>{const vp=u.pages[f.page].vp;const W=vp.width,H=vp.height;const a=vp.convertToPdfPoint(f.x*W,f.y*H),b=vp.convertToPdfPoint((f.x+f.w)*W,(f.y+f.h)*H);
      return{signer:f.signer,page:f.page,type:f.type,x:f.x,y:f.y,w:f.w,h:f.h,r:[a[0],a[1],b[0],b[1]].map(v=>+v.toFixed(2)),req:f.type!=='check',label:f.type==='text'?f.label||'':''};});
  u.root.querySelector('[data-go]').onclick=async()=>{
    const offerAuto=()=>{const g=u.body.querySelector('[data-guide]');if(g){g.classList.remove('pulse');void g.offsetWidth;g.classList.add('pulse');}
      if(!confirm('עוד לא סימנת על המסמך איפה חותמים.\n\nלהוסיף אוטומטית חתימה, שם ותאריך'+(u.targets.length?' במקומות שנמצאו בטופס':' בסוף המסמך')+'? אחר כך אפשר להזיז אותם ולשלוח.'))
        {say('לוחצים על המסמך במקום שבו צריך לחתום, ואז שוב על "'+u.root.querySelector('[data-go]').textContent+'"',1);return;}
      const fr=side.querySelector('[data-qw][value="form"]');if(u.targets.length&&fr&&!fr.disabled)fr.checked=true;quick();};
    if(!u.fields.length){offerAuto();return;}
    if(u.how==='open'){
      await upload(u,{mode:'open',title:side.querySelector('[data-title]').value.trim()||title,note:side.querySelector('[data-note]').value.trim(),ask:side.querySelector('[data-ask]').value.trim(),
        signers:[{name:'חותם'}],fields:mapFields(),pages:u.pages.length});return;}
    const names=u.signers.map((s,i)=>s.name.trim()||null);
    const miss=names.findIndex(n=>!n);if(miss>=0){u.cur=miss;drawSigners();const inp=side.querySelector(`[data-name="${miss}"]`);inp.focus();say('צריך לכתוב את השם של כל חותם',1);return;}
    const noF=u.signers.findIndex((s,i)=>!u.fields.some(f=>f.signer===i));if(noF>=0){u.cur=noF;drawSigners();say(`עוד לא סימנת איפה ${names[noF]} חותם/ת: בוחרים אותו/ה ברשימה ולוחצים על המסמך`,1);return;}
    const fields=mapFields();
    await upload(u,{mode:'sign',title:side.querySelector('[data-title]').value.trim()||title,note:side.querySelector('[data-note]').value.trim(),order:side.querySelector('[data-seq]').checked?'seq':'any',
      signers:names.map(n=>({name:n})),fields,pages:u.pages.length});
  };
}
async function upload(u,meta){
  // 5.9.6: a second tap while uploading does not send the document twice
  if(u.uploading)return;u.uploading=true;const go=u.root.querySelector('[data-go]');if(go)go.disabled=true;
  const o=u.opts;busy(true,'מעלה את המסמך…');
  try{
    const fd=new FormData();fd.append('meta',JSON.stringify({...meta,from:{name:o.sender&&o.sender.name||'',mail:o.sender&&o.sender.mail||''}}));
    fd.append('pdf',new Blob([o.bytes],{type:'application/pdf'}),'doc.pdf');
    if(meta.mode==='view'&&o.orig)fd.append('orig',o.orig,o.orig.name); // 5.9.6: the Word / Excel / PowerPoint too: the one who opens the link chooses
    const r=await api('',{method:'POST',body:fd});
    const rec={id:r.id,k:r.owner,v:r.view,title:meta.title,mode:meta.mode,created:new Date().toISOString(),expires:r.expires,signers:(r.signers||[]).map(s=>({n:s.n,name:s.name,t:s.token})),note:meta.note||'',ask:meta.ask||''};
    listSet([rec,...listGet()]);u.dirty=false;busy(false);links(rec,o);
  }catch(e){busy(false);say('השליחה נכשלה: '+(e.message||e),1);}
  finally{u.uploading=false;if(go)go.disabled=false;}
}

/* ---------- step 2: the links */
function msgFor(rec,s,o){const from=o&&o.sender&&o.sender.name?o.sender.name:'';
  if(rec.mode==='open')return `שלום לכולם, ${from?from+' שלח/ה':'נשלח'} את "${rec.title}" לחתימה.\nכל אחד פותח את הקישור, כותב את השם שלו${rec.ask?` ואת ${rec.ask}`:''} וחותם. גם מהטלפון, בלי להירשם:\n${groupLink(rec.id,rec.signers[0].t)}${rec.note?`\n\n${rec.note}`:''}`;
  return rec.mode==='view'?`${from?from+' שיתף/ה איתך':'שותף איתך'} את "${rec.title}" בסימן:\n${viewLink(rec.id,rec.v)}`
    :`שלום ${s.name}, ${from?from+' שלח/ה לך':'נשלח אליך'} את "${rec.title}" לחתימה.\nפותחים את הקישור וחותמים, גם מהטלפון. לא צריך להירשם:\n${signLink(rec.id,s.t)}${rec.note?`\n\n${rec.note}`:''}`;}
function links(rec,o){
  o=o||{};const u=shell(rec.mode==='view'?'קישור לשיתוף':rec.mode==='open'?'הקישור לחתימה של הקבוצה':'הקישורים לחתימה',`<button class="s-btn" data-list>המסמכים ששלחתי</button>`);
  u.root.querySelector('[data-list]').onclick=()=>list(o);
  const row=(s,link,msg)=>`<div class="s-card" style="padding:14px 18px"><h4>${s?`<i style="width:12px;height:12px;border-radius:50%;background:${COLORS[s.n%COLORS.length]}"></i>${esc(s.name)}`:rec.mode==='open'?'הקישור לקבוצה':'הקישור למסמך'}</h4>
    <div class="lnk"><input readonly value="${esc(link)}" aria-label="הקישור"><button class="s-btn sm wa" data-wa="${esc(msg)}">וואטסאפ</button><button class="s-btn sm" data-copy="${esc(link)}">העתקה</button>${navigator.share?`<button class="s-btn sm" data-share="${esc(msg)}">שיתוף</button>`:''}</div></div>`;
  u.body.innerHTML=`<div class="s-wide"><div class="s-card"><h2>✓ ${rec.mode==='view'?'הקישור מוכן':'המסמך מוכן לחתימה'}</h2>
    <p class="hint">${rec.mode==='view'?'כל מי שמקבל את הקישור יכול לראות ולהוריד את המסמך, בלי להירשם.':rec.mode==='open'?'קישור אחד לכולם: שולחים אותו לקבוצה, וכל מי שפותח אותו כותב את השם שלו וחותם. כל חתימה נשמרת בנפרד, ואף אחד לא רואה את החתימות של האחרים.':rec.signers.length>1?'לכל חותם יש קישור משלו. שלחו לכל אחד את הקישור שלו.':'שלחו את הקישור לחותם. הוא יחתום מהטלפון או מהמחשב, בלי להירשם.'}
    ${rec.mode==='sign'?'<br>מה שנחתם מופיע ב"המסמכים ששלחתי", ומשם מורידים את המסמך החתום עם עמוד התיעוד.':rec.mode==='open'?'<br>ב"המסמכים ששלחתי" רואים מי חתם, מורידים את החתימות (כל אחד בנפרד או הכל ב-PDF אחד) וסוגרים את הקישור כשמסיימים.':''}<br>המסמך יימחק מהשרת ב-${fmtDate(rec.expires).split(',')[0]}.</p></div>
    ${rec.mode==='view'?row(null,viewLink(rec.id,rec.v),msgFor(rec,null,o)):rec.mode==='open'?row(null,groupLink(rec.id,rec.signers[0].t),msgFor(rec,null,o)):rec.signers.map(s=>row(s,signLink(rec.id,s.t),msgFor(rec,s,o))).join('')}</div>`;
  u.body.addEventListener('click',async e=>{
    if(!u.body.contains(e.target))return;
    const w=e.target.closest('[data-wa]');if(w){window.open('https://wa.me/?text='+encodeURIComponent(w.dataset.wa),'_blank','noopener');return;}
    const c=e.target.closest('[data-copy]');if(c){try{await navigator.clipboard.writeText(c.dataset.copy);c.textContent='הועתק ✓';setTimeout(()=>c.textContent='העתקה',1600);}catch(_){c.previousElementSibling&&c.closest('.lnk').querySelector('input').select();}return;}
    const sh=e.target.closest('[data-share]');if(sh){try{await navigator.share({text:sh.dataset.share});}catch(_){}}
  });
}

/* ---------- the documents I sent */
async function list(o){
  o=o||{};const u=shell('המסמכים ששלחתי');
  // 6.10.9: מסמך שעברו 30 הימים שלו כבר נמחק מהשרת: יוצא מהרשימה ולא נשאל עליו (קודם הופיעה שגיאה 404 כל פעם)
  const exp=r=>{const t=new Date(r.expires||0).getTime();return t>0?t:new Date(r.created).getTime()+30*864e5;};
  const l0=listGet(),l=l0.filter(r=>!(exp(r)<Date.now()));if(l.length!==l0.length)listSet(l);
  if(!l.length){u.body.innerHTML=`<div class="s-wide"><div class="s-card empty"><h2>עוד לא שלחת מסמכים</h2><p>פותחים מסמך, לוחצים "שיתוף" ובוחרים "שליחה לחתימה בקישור".</p></div></div>`;return;}
  u.body.innerHTML=`<div class="s-wide">${l.map(r=>`<div class="s-card" data-id="${r.id}"><h4 style="justify-content:space-between"><span dir="auto">${esc(r.title)}</span><small style="color:#5D6982;font-weight:400">${fmtDate(r.created)}</small></h4><div data-st><span class="chip">בודק…</span></div></div>`).join('')}</div>`;
  const draw=async r=>{const card=u.body.querySelector(`[data-id="${r.id}"]`);if(!card)return;const st=card.querySelector('[data-st]');
    let m;try{m=await getMeta(r.id,{k:r.k});}catch(e){st.innerHTML=`<p class="hint">${esc(e.message)}</p><div class="lnk"><button class="s-btn sm" data-forget="${r.id}">הסרה מהרשימה</button></div>`;return;}
    r.meta=m;
    if(m.mode==='open'){const R=m.responses||[];const shown=R.slice(-80).reverse();
      st.innerHTML=`<div class="resp"><span class="chip ok">✓ ${R.length} ${R.length===1?'חתם/ה':'חתמו'}</span>${m.open.closed?'<span class="chip no">הקישור סגור</span>':'<span class="chip wait">הקישור פתוח לחתימות</span>'}</div>
        ${R.length?`<div class="resp">${shown.map(x=>`<button class="chip ok" data-one="${r.id}" data-rid="${x.rid}" title="הורדת העותק החתום · ${esc(fmtDate(x.at))}">${esc(x.name)}${x.extra?` · ${esc(x.extra)}`:''}</button>`).join('')}${R.length>80?`<span class="chip">ועוד ${R.length-80}</span>`:''}</div><p class="hint">לחיצה על שם מורידה את העותק החתום שלו.</p>`:'<p class="hint">עוד אף אחד לא חתם.</p>'}
        <div class="lnk"><button class="s-btn sm pri" data-all="${r.id}" ${R.length?'':'disabled'}>כל החתימות ב-PDF אחד</button>${typeof window.zip==='function'?`<button class="s-btn sm" data-zip="${r.id}" ${R.length?'':'disabled'}>כל אחד בקובץ נפרד (ZIP)</button>`:''}
        <button class="s-btn sm" data-links="${r.id}">הקישור</button><button class="s-btn sm" data-close="${r.id}">${m.open.closed?'פתיחת הקישור מחדש':'סגירת הקישור'}</button><button class="s-btn sm" data-rm="${r.id}">מחיקה מהשרת</button></div>`;
      return;}
    const done=m.signers.filter(s=>s.status==='signed').length,all=m.signers.length;
    st.innerHTML=(m.mode==='sign'?`<div class="bar"><i style="width:${all?done/all*100:0}%"></i></div>${m.signers.map(s=>`<span class="chip ${s.status==='signed'?'ok':s.status==='declined'?'no':'wait'}">${s.status==='signed'?'✓':s.status==='declined'?'✗':'⏳'} ${esc(s.name)}${s.at?` · ${fmtDate(s.at)}`:''}</span>`).join('')}
        ${m.signers.filter(s=>s.reason).map(s=>`<p class="hint">${esc(s.name)} כתב/ה: ${esc(s.reason)}</p>`).join('')}`:'<span class="chip">קישור לצפייה</span>')+
      `<div class="lnk">${m.mode==='sign'?`<button class="s-btn sm ${done===all?'pri':''}" data-dl="${r.id}" ${done?'':'disabled'}>${done===all?'הורדת המסמך החתום':'הורדה עם החתימות עד עכשיו'}</button>`:''}
       <a class="s-btn sm" href="${ownerLink(r.id,r.k)}" target="_blank" rel="noopener">צפייה במסמך</a><button class="s-btn sm" data-links="${r.id}">הקישורים</button><button class="s-btn sm" data-rm="${r.id}">מחיקה מהשרת</button></div>`;};
  {const q=l.slice();const run=async()=>{while(q.length)try{await draw(q.shift());}catch(e){console.warn('list',e);}};for(let i=0;i<4;i++)run();} // 6.10.9: עד 4 בקשות בבת אחת
  u.body.addEventListener('click',async e=>{
    const el=e.target.closest('[data-dl],[data-links],[data-rm],[data-forget],[data-one],[data-all],[data-zip],[data-close]');if(!el||!u.body.contains(el))return;const id=el.dataset;const r=l.find(x=>x.id===(id.dl||id.links||id.rm||id.forget||id.one||id.all||id.zip||id.close));if(!r)return;
    if(id.close){try{await api(`/${r.id}/close?k=${encodeURIComponent(r.k)}`,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({closed:!(r.meta&&r.meta.open&&r.meta.open.closed)})});say(r.meta.open.closed?'הקישור פתוח שוב לחתימות':'הקישור נסגר. אי אפשר לחתום עליו יותר');draw(r);}catch(err){say(err.message,1);}return;}
    if(id.one||id.all||id.zip){
      try{const parts=await groupPdfs(r,id.one?id.rid:null);busy(false);if(!parts.length){say('לא נמצאו חתימות',1);return;}
        const clean=t=>String(t).replace(/[\\/:*?"<>|]+/g,' ').trim().slice(0,80);
        const save=async(name,bytes,kind)=>{if(o.save)await o.save(name,bytes,kind);else{const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([bytes]));a.download=name;a.click();/* 6.10.11: הכתובת הזמנית משוחררת אחרי ההורדה */setTimeout(()=>URL.revokeObjectURL(a.href),30000);}};
        if(id.one){const p=parts[0];await save(`${clean(r.title)} - ${clean(p.x.name)}.pdf`,p.bytes,'pdf');return;}
        if(id.zip){const used=new Set();const files=parts.map(p=>{let n=`${clean(p.x.name)}${p.x.extra?' - '+clean(p.x.extra):''}.pdf`,k=2;while(used.has(n))n=n.replace(/( \(\d+\))?\.pdf$/,` (${k++}).pdf`);used.add(n);return{name:n,data:p.bytes};});
          await save(`${clean(r.title)} - חתימות.zip`,window.zip(files),'zip');return;}
        busy(true,'מאחד לקובץ אחד…');const{PDFDocument}=PDFLib;const out=await PDFDocument.create();
        for(const p of parts){const d=await PDFDocument.load(p.bytes);for(const pg of await out.copyPages(d,d.getPageIndices()))out.addPage(pg);}
        const bytes=await out.save();busy(false);await save(`${clean(r.title)} - כל החתימות.pdf`,bytes,'pdf');}
      catch(err){busy(false);say('לא הצלחתי לבנות את הקבצים: '+(err.message||err),1);}return;}
    if(id.links)return links(r,o);
    if(id.forget){listSet(listGet().filter(x=>x.id!==r.id));return list(o);}
    if(id.rm){if(!confirm(`למחוק את "${r.title}" מהשרת? הקישורים יפסיקו לעבוד.`))return;try{/* 6.10.7: מחיקה בחלקים, עד שהשרת אומר שלא נשאר עוד */for(let i=0;i<20;i++){const j=await api(`/${r.id}?k=${encodeURIComponent(r.k)}`,{method:'DELETE'});if(!j||!j.more)break;}}catch(err){if(!/לא נמצא/.test(err.message)){say(err.message,1);return;}}
      listSet(listGet().filter(x=>x.id!==r.id));return list(o);}
    if(id.dl){busy(true,'בונה את המסמך החתום…');try{const pdf=await getPdf(r.id,{k:r.k});const out=await buildSigned(r.meta,pdf);busy(false);
      const name=`${r.title} - חתום.pdf`;if(o.save)await o.save(name,out,'pdf');else{const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([out],{type:'application/pdf'}));a.download=name;a.click();/* 6.10.11 */setTimeout(()=>URL.revokeObjectURL(a.href),30000);}}
      catch(err){busy(false);say('לא הצלחתי לבנות את המסמך: '+(err.message||err),1);}}
  });
}

// the signed copies of a group link: the document + one person's signature + their certificate page
const groupMeta=(m,x)=>({...m,signers:[{n:0,name:x.label||x.name,status:'signed',at:x.at,values:x.values,ip:x.ip,ua:x.ua,country:x.country,tz:x.tz}]});
async function groupPdfs(r,only){
  busy(true,'מוריד את החתימות…');
  /* 6.10.7: החתימות מגיעות בעמודים של 300 */const res=[];let cur='';do{const j=await api(`/${r.id}/responses?k=${encodeURIComponent(r.k)}${cur?'&cursor='+encodeURIComponent(cur):''}`);res.push(...(j.responses||[]));cur=j.cursor||'';}while(cur);res.sort((a,b)=>String(a.at).localeCompare(String(b.at)));
  const pdf=await getPdf(r.id,{k:r.k});const list=only?res.filter(x=>x.rid===only):res;const out=[];
  for(let i=0;i<list.length;i++){busy(true,list.length>1?`בונה ${i+1} מתוך ${list.length}…`:'בונה את העותק החתום…');out.push({x:list[i],bytes:await buildSigned(groupMeta(r.meta,list[i]),pdf.slice(0))});}
  return out;
}

/* ---------- a link for viewing only */
async function openView(opts){
  const u=shell('קישור לשיתוף');u.opts=opts;
  u.body.innerHTML='<div class="s-wide"></div>';
  await upload(u,{mode:'view',title:String(opts.name||'מסמך').replace(/\.pdf$/i,''),signers:[],fields:[],pages:1});
}

/* ---------- 5.8.1: a view link made without any window, for "WhatsApp" on a computer.
   Same upload as "קישור לצפייה" (kept 30 days on the server, listed in "המסמכים ששלחתי").
   Returns the link and the ready message. */
async function makeViewLink(o){
  o=o||{};const title=String(o.name||'מסמך').replace(/\.[a-z0-9]{2,5}$/i,'');
  const meta={mode:'view',title,signers:[],fields:[],pages:1,from:{name:o.sender&&o.sender.name||'',mail:o.sender&&o.sender.mail||''}};
  const fd=new FormData();fd.append('meta',JSON.stringify(meta));
  fd.append('pdf',new Blob([o.bytes],{type:'application/pdf'}),'doc.pdf');
  if(o.orig)fd.append('orig',o.orig,o.orig.name);
  const r=await api('',{method:'POST',body:fd});
  const rec={id:r.id,k:r.owner,v:r.view,title,mode:'view',created:new Date().toISOString(),expires:r.expires,signers:[],note:'',ask:''};
  listSet([rec,...listGet()]);
  return {url:viewLink(rec.id,rec.v),text:msgFor(rec,null,o)};
}

window.SIMAN_SEND={open,openView,makeViewLink,list,links,close,buildSigned,getMeta,getPdf,getOrig,api,signLink,viewLink,groupLink,ownerLink,findTargets,scanTargets,findBlanks,findBoxes,boxTargets,labelKind,hook:HOOK,HOST,devName,COLORS,TYPES,isOpen:()=>!!U};
})();