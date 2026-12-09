/* סימן — עורך Excel.
   קובץ Excel נפתח לעריכה כמו ב-Excel: ערכים ונוסחאות, גופנים, צבעים, גבולות, יישור, מיזוג תאים,
   עיצוב מספרים, הוספה ומחיקה של שורות ועמודות, וגיליונות.
   השמירה כותבת את אותו קובץ XLSX: מה שלא שונה נשאר כמו במקור (עיצובים, תמונות, תרשימים, הגדרות),
   ורק התאים שנערכו נכתבים מחדש. Needs: JSZip, SheetJS (XLSX.SSF) for number formats. */
(function(){
'use strict';
const NS={s:'http://schemas.openxmlformats.org/spreadsheetml/2006/main',r:'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  rel:'http://schemas.openxmlformats.org/package/2006/relationships',a:'http://schemas.openxmlformats.org/drawingml/2006/main'};
const S=NS.s;
const OX='application/vnd.openxmlformats-officedocument.';
const XLSX_MIME=OX+'spreadsheetml.sheet';
const RT_DOC='http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument';
const RT_SHEET='http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet';
const RT_SST='http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings';
const RT_STY='http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles';
const XML_HEAD='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const enc=new TextEncoder(),dec=new TextDecoder('utf-8');
// 6.10.7: תווי בקרה אסורים ב-XML (קובץ פגום) — מוסרים בכל טקסט שנכתב דרך esc
const esc=s=>String(s).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g,'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'})[c]);
const parseXml=s=>{const d=new DOMParser().parseFromString(s,'application/xml');if(d.getElementsByTagName('parsererror').length)throw new Error('XML פגום בקובץ');return d;};
const ser=n=>{const s=new XMLSerializer().serializeToString(n);return n.nodeType===9&&!/^<\?xml/.test(s)?XML_HEAD+s:s;};
const kids=(el,...n)=>el?[...el.childNodes].filter(x=>x.nodeType===1&&x.namespaceURI===S&&(!n.length||n.includes(x.localName))):[];
const kid=(el,n)=>kids(el,n)[0]||null;
const sNew=(doc,name,attrs)=>{const e=doc.createElementNS(S,name);if(attrs)for(const k in attrs)if(attrs[k]!==undefined&&attrs[k]!==null)e.setAttribute(k,String(attrs[k]));return e;};
const HEB=/[\u0590-\u05FF\u0600-\u06FF]/;
const txt=(f,p)=>f.has(p)?dec.decode(f.get(p)):null;
const put=(f,p,s)=>f.set(p,typeof s==='string'?enc.encode(s):s);
const nextFrame=()=>new Promise(r=>requestAnimationFrame(()=>setTimeout(r,0)));
/* A1 references */
const colName=c=>{let s='';c++;while(c>0){const m=(c-1)%26;s=String.fromCharCode(65+m)+s;c=Math.floor((c-1)/26);}return s;};
const colIdx=s=>{let n=0;for(const ch of s.toUpperCase())n=n*26+(ch.charCodeAt(0)-64);return n-1;};
const refOf=(r,c)=>colName(c)+(r+1);
const parseRef=s=>{const m=/^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(String(s).trim());return m?{r:+m[2]-1,c:colIdx(m[1])}:null;};
const parseRange=s=>{const [a,b]=String(s).split(':');const A=parseRef(a);if(!A)return null;const B=b?parseRef(b):A;if(!B)return null;
  return{r1:Math.min(A.r,B.r),c1:Math.min(A.c,B.c),r2:Math.max(A.r,B.r),c2:Math.max(A.c,B.c)};};
const rangeStr=g=>g.r1===g.r2&&g.c1===g.c2?refOf(g.r1,g.c1):refOf(g.r1,g.c1)+':'+refOf(g.r2,g.c2);
const key=(r,c)=>r*16384+c;

/* ------------------------------------------------------------ package */
async function readZip(bytes){const z=await JSZip.loadAsync(bytes);const f=new Map();for(const [p,x] of Object.entries(z.files))if(!x.dir)f.set(p,await x.async('uint8array'));return f;}
function relsPathOf(part){const i=part.lastIndexOf('/');return part.slice(0,i+1)+'_rels/'+part.slice(i+1)+'.rels';}
function resolveTarget(part,t){if(/^\//.test(t))return t.slice(1);const b=part.slice(0,part.lastIndexOf('/')+1).split('/').filter(Boolean);for(const s of t.split('/')){if(s==='..')b.pop();else if(s&&s!=='.')b.push(s);}return b.join('/');}
function rels(files,part){const s=txt(files,relsPathOf(part));if(!s)return[];return[...parseXml(s).getElementsByTagNameNS(NS.rel,'Relationship')].map(e=>({id:e.getAttribute('Id'),type:e.getAttribute('Type'),target:e.getAttribute('Target'),mode:e.getAttribute('TargetMode')}));}
function addRel(files,part,type,target){
  const rp=relsPathOf(part);let s=txt(files,rp)||(XML_HEAD+`<Relationships xmlns="${NS.rel}"></Relationships>`);
  const used=new Set([...s.matchAll(/Id="([^"]+)"/g)].map(m=>m[1]));let n=1,id;do id='rIdSm'+(n++);while(used.has(id));
  s=s.replace('</Relationships>',()=>`<Relationship Id="${id}" Type="${type}" Target="${esc(target)}"/></Relationships>`);put(files,rp,s);return id;
}
function ctOverride(files,part,mime){let s=txt(files,'[Content_Types].xml');if(!s||s.includes(`PartName="/${part}"`))return;s=s.replace('</Types>',`<Override PartName="/${part}" ContentType="${mime}"/></Types>`);put(files,'[Content_Types].xml',s);}
function ctRemove(files,part){let s=txt(files,'[Content_Types].xml');if(!s)return;s=s.replace(new RegExp(`<Override PartName="/${part.replace(/[.*+?^${}()|[\]\\]/g,'\\$&')}"[^>]*/>`),'');put(files,'[Content_Types].xml',s);}
function blankXlsx(){
  const f=new Map();
  put(f,'[Content_Types].xml',XML_HEAD+`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${OX}spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${OX}spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="${OX}spreadsheetml.styles+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="${OX}spreadsheetml.sharedStrings+xml"/><Override PartName="/docProps/app.xml" ContentType="${OX}extended-properties+xml"/></Types>`);
  put(f,'_rels/.rels',XML_HEAD+`<Relationships xmlns="${NS.rel}"><Relationship Id="rId1" Type="${RT_DOC}" Target="xl/workbook.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>`);
  put(f,'docProps/app.xml',XML_HEAD+'<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Siman</Application></Properties>');
  put(f,'xl/workbook.xml',XML_HEAD+`<workbook xmlns="${S}" xmlns:r="${NS.r}"><bookViews><workbookView xWindow="0" yWindow="0" windowWidth="16000" windowHeight="9000" rightToLeft="1"/></bookViews><sheets><sheet name="גיליון1" sheetId="1" r:id="rId1"/></sheets><calcPr calcId="191029"/></workbook>`);
  put(f,'xl/_rels/workbook.xml.rels',XML_HEAD+`<Relationships xmlns="${NS.rel}"><Relationship Id="rId1" Type="${RT_SHEET}" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${RT_STY}" Target="styles.xml"/><Relationship Id="rId3" Type="${RT_SST}" Target="sharedStrings.xml"/></Relationships>`);
  put(f,'xl/worksheets/sheet1.xml',XML_HEAD+`<worksheet xmlns="${S}" xmlns:r="${NS.r}"><sheetViews><sheetView rightToLeft="1" tabSelected="1" workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/><sheetData/><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>`);
  put(f,'xl/sharedStrings.xml',XML_HEAD+`<sst xmlns="${S}" count="0" uniqueCount="0"/>`);
  put(f,'xl/styles.xml',XML_HEAD+`<styleSheet xmlns="${S}"><fonts count="1"><font><sz val="11"/><color theme="1"/><name val="Arial"/><family val="2"/><scheme val="minor"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`);
  return f;
}

/* ------------------------------------------------------------ colors */
const IDX=['000000','FFFFFF','FF0000','00FF00','0000FF','FFFF00','FF00FF','00FFFF','000000','FFFFFF','FF0000','00FF00','0000FF','FFFF00','FF00FF','00FFFF','800000','008000','000080','808000','800080','008080','C0C0C0','808080','9999FF','993366','FFFFCC','CCFFFF','660066','FF8080','0066CC','CCCCFF','000080','FF00FF','FFFF00','00FFFF','800080','800000','008080','0000FF','00CCFF','CCFFFF','CCFFCC','FFFF99','99CCFF','FF99CC','CC99FF','FFCC99','3366FF','33CCCC','99CC00','FFCC00','FF9900','FF6600','666699','969696','003366','339966','003300','333300','993300','993366','333399','333333'];
function themeColors(files){
  const p=[...files.keys()].find(k=>/^xl\/theme\/theme\d*\.xml$/.test(k));const out=['FFFFFF','000000','E7E6E6','44546A','4472C4','ED7D31','A5A5A5','FFC000','5B9BD5','70AD47','0563C1','954F72'];
  if(!p)return out;const d=parseXml(txt(files,p));const cs=d.getElementsByTagNameNS(NS.a,'clrScheme')[0];if(!cs)return out;
  const get=n=>{const e=cs.getElementsByTagNameNS(NS.a,n)[0];if(!e)return null;const c=e.firstElementChild;if(!c)return null;return(c.getAttribute('lastClr')||c.getAttribute('val')||'').toUpperCase()||null;};
  ['lt1','dk1','lt2','dk2','accent1','accent2','accent3','accent4','accent5','accent6','hlink','folHlink'].forEach((n,i)=>{const v=get(n);if(v&&/^[0-9A-F]{6}$/.test(v))out[i]=v;});
  return out;
}
function tintHex(h,t){if(!t)return h;const v=[0,2,4].map(i=>parseInt(h.slice(i,i+2),16)).map(c=>Math.round(t<0?c*(1+t):c+(255-c)*t));return v.map(x=>Math.max(0,Math.min(255,x)).toString(16).padStart(2,'0')).join('').toUpperCase();}
function colorOf(el,theme,def){
  if(!el)return def;if(el.getAttribute('auto')==='1')return def;
  const rgb=el.getAttribute('rgb');let h=null;
  if(rgb){h=rgb.slice(-6).toUpperCase();if(!/^[0-9A-F]{6}$/.test(h))return def;}/* 6.10.11: צבע שאינו הקס תקין לא נכנס ל-style (הוא נכתב בתוך innerHTML) */
  else if(el.hasAttribute('theme'))h=theme[+el.getAttribute('theme')]||def;
  else if(el.hasAttribute('indexed')){const i=+el.getAttribute('indexed');h=i===64?def:i===65?'FFFFFF':IDX[i]||def;}
  /* 6.10.12: הבדיקה אחרי כל השרשרת, כדי ש-indexed לא ייבדק גם כש-rgb או theme כבר נמצאו */
  if(!h||!/^[0-9A-F]{6}$/i.test(h))return def;return tintHex(h,+el.getAttribute('tint')||0);
}

/* ------------------------------------------------------------ styles */
const BUILTIN_FMT={0:'General',1:'0',2:'0.00',3:'#,##0',4:'#,##0.00',9:'0%',10:'0.00%',11:'0.00E+00',12:'# ?/?',13:'# ??/??',14:'dd/mm/yyyy',15:'d-mmm-yy',16:'d-mmm',17:'mmm-yy',18:'h:mm AM/PM',19:'h:mm:ss AM/PM',20:'h:mm',21:'h:mm:ss',22:'dd/mm/yyyy h:mm',37:'#,##0 ;(#,##0)',38:'#,##0 ;[Red](#,##0)',39:'#,##0.00;(#,##0.00)',40:'#,##0.00;[Red](#,##0.00)',45:'mm:ss',46:'[h]:mm:ss',47:'mmss.0',48:'##0.0E+0',49:'@'};
function readStyles(files,path,theme){
  let s=path&&txt(files,path);
  if(!s){path='xl/styles.xml';s=txt(blankXlsx(),'xl/styles.xml');put(files,path,s);}
  const doc=parseXml(s),root=doc.documentElement;
  const ensure=(n,before)=>{let e=kid(root,n);if(!e){e=sNew(doc,n,{count:0});const b=before.map(x=>kid(root,x)).find(Boolean);root.insertBefore(e,b||null);}return e;};
  const fontsEl=ensure('fonts',['fills','borders','cellStyleXfs','cellXfs']);const fillsEl=ensure('fills',['borders','cellStyleXfs','cellXfs']);
  const bordersEl=ensure('borders',['cellStyleXfs','cellXfs']);const xfsEl=ensure('cellXfs',['cellStyles','dxfs','tableStyles','colors','extLst']);
  if(!kids(fontsEl,'font').length)fontsEl.append(parseXml(`<font xmlns="${S}"><sz val="11"/><name val="Arial"/></font>`).documentElement);
  if(!kids(fillsEl,'fill').length){fillsEl.append(parseXml(`<fill xmlns="${S}"><patternFill patternType="none"/></fill>`).documentElement);fillsEl.append(parseXml(`<fill xmlns="${S}"><patternFill patternType="gray125"/></fill>`).documentElement);}
  if(!kids(bordersEl,'border').length)bordersEl.append(parseXml(`<border xmlns="${S}"><left/><right/><top/><bottom/><diagonal/></border>`).documentElement);
  if(!kids(xfsEl,'xf').length)xfsEl.append(sNew(doc,'xf',{numFmtId:0,fontId:0,fillId:0,borderId:0,xfId:0}));
  const numFmts={};for(const n of kids(kid(root,'numFmts'),'numFmt'))numFmts[n.getAttribute('numFmtId')]=n.getAttribute('formatCode');
  return{path,doc,root,numFmts,fontsEl,fillsEl,bordersEl,xfsEl,theme,cache:new Map(),desc:new Map()};
}
const onv=e=>!!e&&!/^(0|false)$/.test(e.getAttribute('val')||'');
function fontDesc(st,f){
  const v=(n,a='val')=>{const e=kid(f,n);return e?e.getAttribute(a):null;};
  const u=kid(f,'u');
  return{b:onv(kid(f,'b')),i:onv(kid(f,'i')),strike:onv(kid(f,'strike')),u:u?(u.getAttribute('val')||'single'):null,
    sz:+v('sz')||11,color:colorOf(kid(f,'color'),st.theme,'000000'),name:v('name')||'Arial',va:v('vertAlign')};
}
function descOf(st,i){
  i=+i||0;if(st.desc.has(i))return st.desc.get(i);
  const xfs=kids(st.xfsEl,'xf');const xf=xfs[i]||xfs[0];
  const font=kids(st.fontsEl,'font')[+xf.getAttribute('fontId')||0];const fill=kids(st.fillsEl,'fill')[+xf.getAttribute('fillId')||0];
  const border=kids(st.bordersEl,'border')[+xf.getAttribute('borderId')||0];
  let bg=null;const pf=fill&&kid(fill,'patternFill');
  if(pf){const pt=pf.getAttribute('patternType');if(pt&&pt!=='none'&&pt!=='gray125')bg=colorOf(kid(pf,'fgColor'),st.theme,pt==='solid'?null:'D9D9D9')||colorOf(kid(pf,'bgColor'),st.theme,null);}
  else if(fill&&kid(fill,'gradientFill')){const s=fill.getElementsByTagNameNS(S,'color')[0];bg=colorOf(s,st.theme,null);}
  const bd={};for(const side of ['left','right','top','bottom']){const e=kid(border,side)||kid(border,side==='left'?'start':side==='right'?'end':side);
    const sty=e&&e.getAttribute('style');if(sty&&sty!=='none')bd[side]={style:sty,color:colorOf(kid(e,'color'),st.theme,'000000')};}
  const al=kid(xf,'alignment');const nid=+xf.getAttribute('numFmtId')||0;
  const d={font:font?fontDesc(st,font):{sz:11,name:'Arial',color:'000000'},bg,bd,
    h:al&&al.getAttribute('horizontal')||null,v:al&&al.getAttribute('vertical')||null,wrap:!!al&&/^(1|true)$/.test(al.getAttribute('wrapText')||''),
    indent:al?+al.getAttribute('indent')||0:0,rot:al?+al.getAttribute('textRotation')||0:0,
    nid,fmt:st.numFmts[nid]??BUILTIN_FMT[nid]??'General'};
  st.desc.set(i,d);return d;
}
const FONT_ORDER=['b','i','strike','condense','extend','outline','shadow','u','vertAlign','sz','color','name','family','charset','scheme'];
function newXf(st,base,ch){
  base=+base||0;const k=base+'|'+JSON.stringify(ch);if(st.cache.has(k))return st.cache.get(k);
  const d=st.doc;const xfs=kids(st.xfsEl,'xf');const xf=(xfs[base]||xfs[0]).cloneNode(true);const cur=descOf(st,base);
  if(ch.font){
    const old=kids(st.fontsEl,'font')[+xf.getAttribute('fontId')||0];const f=sNew(d,'font');const m={...cur.font,...ch.font};
    const add=(n,a)=>f.append(sNew(d,n,a));
    if(m.b)add('b');if(m.i)add('i');if(m.strike)add('strike');if(m.u)add('u',m.u==='single'?null:{val:m.u});if(m.va)add('vertAlign',{val:m.va});
    add('sz',{val:m.sz});add('color',{rgb:'FF'+m.color});add('name',{val:m.name});
    if(old){for(const n of ['family','charset'])if(kid(old,n))f.append(kid(old,n).cloneNode(true));if(kid(old,'scheme')&&m.name===cur.font.name)f.append(kid(old,'scheme').cloneNode(true));}
    st.fontsEl.append(f);xf.setAttribute('fontId',kids(st.fontsEl,'font').length-1);xf.setAttribute('applyFont','1');
  }
  if(ch.bg!==undefined){
    if(ch.bg===null)xf.setAttribute('fillId','0');
    else{const f=parseXml(`<fill xmlns="${S}"><patternFill patternType="solid"><fgColor rgb="FF${ch.bg}"/><bgColor indexed="64"/></patternFill></fill>`).documentElement;
      st.fillsEl.append(d.importNode(f,true));xf.setAttribute('fillId',kids(st.fillsEl,'fill').length-1);}
    xf.setAttribute('applyFill','1');
  }
  if(ch.bd){
    const m={...cur.bd};for(const s in ch.bd){if(ch.bd[s])m[s]=ch.bd[s];else delete m[s];}
    const b=sNew(d,'border');for(const s of ['left','right','top','bottom','diagonal']){const e=sNew(d,s);if(m[s]){e.setAttribute('style',m[s].style);e.append(sNew(d,'color',{rgb:'FF'+(m[s].color||'000000')}));}b.append(e);}
    st.bordersEl.append(b);xf.setAttribute('borderId',kids(st.bordersEl,'border').length-1);xf.setAttribute('applyBorder','1');
  }
  if(ch.al){
    let al=kid(xf,'alignment');if(!al){al=sNew(d,'alignment');xf.insertBefore(al,xf.firstChild);}
    for(const [a,v] of Object.entries(ch.al)){const n={h:'horizontal',v:'vertical',wrap:'wrapText'}[a]||a;if(v===null||v===false||v===undefined)al.removeAttribute(n);else al.setAttribute(n,v===true?'1':String(v));}
    if(!al.attributes.length)xf.removeChild(al);xf.setAttribute('applyAlignment','1');
  }
  if(ch.fmt!==undefined){xf.setAttribute('numFmtId',fmtId(st,ch.fmt));xf.setAttribute('applyNumberFormat','1');}
  st.xfsEl.append(xf);const id=kids(st.xfsEl,'xf').length-1;st.cache.set(k,id);return id;
}
function fmtId(st,code){
  for(const [id,c] of Object.entries(BUILTIN_FMT))if(c===code&&+id!==14&&+id!==22)return +id;
  if(code==='dd/mm/yyyy')return 14;
  for(const [id,c] of Object.entries(st.numFmts))if(c===code)return +id;
  let el=kid(st.root,'numFmts');if(!el){el=sNew(st.doc,'numFmts',{count:0});st.root.insertBefore(el,st.root.firstElementChild);}
  const id=Math.max(163,...Object.keys(st.numFmts).map(Number))+1;el.append(sNew(st.doc,'numFmt',{numFmtId:id,formatCode:code}));st.numFmts[id]=code;return id;
}

/* ------------------------------------------------------------ workbook and sheets */
function readSst(files,path){
  const out=[];if(!path||!files.has(path))return{path:path||'xl/sharedStrings.xml',list:out,doc:null};
  const d=parseXml(txt(files,path));
  for(const si of kids(d.documentElement,'si')){let t='';for(const x of si.getElementsByTagNameNS(S,'t'))if(!(x.parentNode&&x.parentNode.localName==='rPh'))t+=x.textContent;out.push(t);}
  return{path,list:out,doc:d};
}
function readSheet(files,path,sst){
  const doc=parseXml(txt(files,path)),root=doc.documentElement;
  const sv=kid(kid(root,'sheetViews'),'sheetView');
  const fp=kid(root,'sheetFormatPr');
  const defH=fp&&fp.getAttribute('defaultRowHeight')?+fp.getAttribute('defaultRowHeight'):15;
  const defW=fp&&fp.getAttribute('defaultColWidth')?+fp.getAttribute('defaultColWidth'):(fp&&fp.getAttribute('baseColWidth')?+fp.getAttribute('baseColWidth')+.71:8.43);
  const cols=new Map();
  // 6.10.7: כל העמודות בטווח (בלי עצירה אחרי 300), וכל התכונות המקוריות נשמרות ב-attrs (outlineLevel, collapsed…) כדי לכתוב אותן בחזרה
  for(const c of kids(kid(root,'cols'),'col')){const a=+c.getAttribute('min')-1,b=+c.getAttribute('max')-1;
    const attrs={};for(const x of c.attributes)if(x.name!=='min'&&x.name!=='max')attrs[x.name]=x.value;
    for(let i=Math.max(0,a);i<=Math.min(b,16383);i++)cols.set(i,{w:c.getAttribute('width')?+c.getAttribute('width'):null,hidden:/^(1|true)$/.test(c.getAttribute('hidden')||''),style:c.getAttribute('style'),custom:c.getAttribute('customWidth'),attrs});}
  const rows=new Map(),cells=new Map();const shared={};
  let rr=-1;
  for(const row of kids(kid(root,'sheetData'),'row')){
    rr=row.getAttribute('r')?+row.getAttribute('r')-1:rr+1;
    const info={attrs:{}};for(const a of row.attributes)if(!['r','spans'].includes(a.name))info.attrs[a.name]=a.value;
    info.ht=row.getAttribute('ht')?+row.getAttribute('ht'):null;info.hidden=row.getAttribute('hidden')==='1';rows.set(rr,info);
    let cc=-1;
    for(const c of kids(row,'c')){
      const ref=c.getAttribute('r');const p=ref?parseRef(ref):null;cc=p?p.c:cc+1;const r=p?p.r:rr;
      const t=c.getAttribute('t')||'n';const vEl=kid(c,'v');const vt=vEl?vEl.textContent:null;const fEl=kid(c,'f');
      const cell={s:+c.getAttribute('s')||0,el:c,f:null,v:null,t:'n'};
      {const vm=c.getAttribute('vm'),cm=c.getAttribute('cm');if(vm)cell.vm=vm;if(cm)cell.cm=cm;}/* 6.10.11: תמונה בתוך תא (vm) ומערך דינמי (cm) נשמרים כשהתא נכתב מחדש */
      if(t==='s'){cell.sidx=+vt;cell.v=sst.list[+vt]??'';cell.t='s';}
      else if(t==='inlineStr'){let x='';for(const e of c.getElementsByTagNameNS(S,'t'))x+=e.textContent;cell.v=x;cell.t='s';}
      else if(t==='str'){cell.v=vt??'';cell.t='s';}
      else if(t==='b'){cell.v=vt==='1';cell.t='b';}
      else if(t==='e'){cell.v=vt||'#N/A';cell.t='e';}
      else if(t==='d'){cell.v=vt;cell.t='s';}
      else{cell.v=vt===null||vt===''?null:+vt;cell.t='n';}
      if(fEl){const ft=fEl.getAttribute('t');
        if(ft==='shared'){const si=fEl.getAttribute('si');if(fEl.textContent){shared[si]={f:fEl.textContent,r,c:cc};cell.f=fEl.textContent;}else cell.shared=si;}
        else if(ft!=='dataTable'){cell.f=fEl.textContent;if(ft==='array')cell.array=fEl.getAttribute('ref')||refOf(r,cc);}}
      cells.set(key(r,cc),Object.assign(cell,{r,c:cc}));
    }
  }
  for(const cell of cells.values())if(cell.shared!==undefined){const m=shared[cell.shared];if(m)cell.f=moveFormula(m.f,cell.r-m.r,cell.c-m.c);delete cell.shared;cell.wasShared=true;}
  /* 6.10.11: התאים כבר נקראו; sheetXml בונה את sheetData מחדש מ-cells, ותא שלא השתנה נכתב מ-cell.el שלו.
     בלי השורות במסמך, עותק ה"ביטול" של כל החוברת (ser(s.doc)) קטן מאוד */
  {const sd=kid(root,'sheetData');if(sd)while(sd.firstChild)sd.removeChild(sd.firstChild);}
  const merges=kids(kid(root,'mergeCells'),'mergeCell').map(m=>parseRange(m.getAttribute('ref'))).filter(Boolean);
  let maxR=0,maxC=0;for(const c of cells.values()){if(c.r>maxR)maxR=c.r;if(c.c>maxC)maxC=c.c;}
  for(const m of merges){maxR=Math.max(maxR,m.r2);maxC=Math.max(maxC,m.c2);}
  const pane=kid(sv,'pane');
  const pm=kid(root,'pageMargins'),ps=kid(root,'pageSetup'),po=kid(root,'printOptions'),spr=kid(kid(root,'sheetPr'),'pageSetUpPr');
  const at=(e,a,d)=>e&&e.getAttribute(a)!==null&&e.getAttribute(a)!==''?e.getAttribute(a):d;
  const page={l:+at(pm,'left',.7),r:+at(pm,'right',.7),t:+at(pm,'top',.75),b:+at(pm,'bottom',.75),h:+at(pm,'header',.3),f:+at(pm,'footer',.3),
    orient:at(ps,'orientation','portrait'),paper:+at(ps,'paperSize',9),scale:+at(ps,'scale',100),fit:at(spr,'fitToPage','0')==='1'||at(spr,'fitToPage','0')==='true',
    fw:+at(ps,'fitToWidth',1),fh:+at(ps,'fitToHeight',1),grid:/^(1|true)$/.test(at(po,'gridLines','')),hc:/^(1|true)$/.test(at(po,'horizontalCentered',''))};
  return{path,doc,root,page,headings:!sv||sv.getAttribute('showRowColHeaders')!=='0',formulas:!!sv&&sv.getAttribute('showFormulas')==='1',
    rtl:!!sv&&sv.getAttribute('rightToLeft')==='1',grid:!sv||sv.getAttribute('showGridLines')!=='0',
    defH,defW,cols,rows,cells,merges,maxR,maxC,
    freeze:pane&&pane.getAttribute('state')==='frozen'?{r:+pane.getAttribute('ySplit')||0,c:+pane.getAttribute('xSplit')||0}:null};
}
async function prepare(bytes){
  const files=bytes?await readZip(bytes):blankXlsx();
  let wbPart='xl/workbook.xml';for(const r of rels(files,''))if(r.type===RT_DOC)wbPart=resolveTarget('',r.target);
  if(!files.has(wbPart))throw new Error('לא נמצא תוכן Excel בקובץ');
  const wbDoc=parseXml(txt(files,wbPart));const wr=rels(files,wbPart);
  const theme=themeColors(files);
  const stR=wr.find(r=>r.type===RT_STY),ssR=wr.find(r=>r.type===RT_SST);
  const st=readStyles(files,stR&&resolveTarget(wbPart,stR.target),theme);
  if(!stR){addRel(files,wbPart,RT_STY,'styles.xml');ctOverride(files,'xl/styles.xml',OX+'spreadsheetml.styles+xml');}
  const sst=readSst(files,ssR&&resolveTarget(wbPart,ssR.target));sst.hadPart=!!ssR;
  const wp=kid(wbDoc.documentElement,'workbookPr');const d1904=!!wp&&/^(1|true)$/.test(wp.getAttribute('date1904')||'');
  const sheets=[];let wi=-1;
  const dns=[...wbDoc.getElementsByTagNameNS(S,'definedName')];
  for(const s of kids(kid(wbDoc.documentElement,'sheets'),'sheet')){wi++;
    const rid=s.getAttributeNS(NS.r,'id');const rel=wr.find(r=>r.id===rid);if(!rel||rel.type!==RT_SHEET)continue;
    const path=resolveTarget(wbPart,rel.target);if(!files.has(path))continue;
    const sh=readSheet(files,path,sst);readPics(files,path,sh);sh.name=s.getAttribute('name');sh.wbIndex=wi;
    const pa=dns.find(d=>d.getAttribute('name')==='_xlnm.Print_Area'&&+d.getAttribute('localSheetId')===wi);
    if(pa){const m=/!?\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?/.exec(pa.textContent.split(',')[0].split('!').pop());if(m)sh.printArea=parseRange(m[0].replace(/[$!]/g,''));}sh.hidden=s.getAttribute('state')==='hidden'||s.getAttribute('state')==='veryHidden';sh.el=s;sheets.push(sh);
  }
  if(!sheets.length)throw new Error('לא נמצאו גיליונות בקובץ');
  let heb=false;for(const sh of sheets){if(sh.rtl){heb=true;break;}for(const c of sh.cells.values())if(typeof c.v==='string'&&HEB.test(c.v)){heb=true;break;}if(heb)break;}
  const def=descOf(st,0).font;
  return{files,wbPart,wbDoc,st,sst,sheets,d1904,heb,def};
}

/* ------------------------------------------------------------ formulas: references */
// edits each A1 reference outside "string literals"; fn(sheet, r1,c1,abs, r2,c2,abs2) returns the new text
/* 6.10.12: שם עמודה בטבלה (Sales[Q1], Sales[@Q1], Table1[[#This Row],[Q1]]) אינו הפניה לתא: לא אחרי '[' או '[@', ולא לפני ']' */
const REF_RE=/(?<![A-Za-z0-9_.\u0590-\u05FF$\[])(?<!\[@)(?:('(?:[^']|'')+'|[A-Za-z_\u0590-\u05FF][A-Za-z0-9_.\u0590-\u05FF]*)!)?(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?::(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7}))?(?![A-Za-z0-9_(!\]])/g;
/* 6.10.11: עמודות שלמות (C:C, $C:$D, Sheet1!C:D) ושורות שלמות (5:5, $1:$3) — אותה הגבלה מלפנים ואותה קידומת גיליון כמו REF_RE.
   מחרוזות לא נבדקות (mapRefs מדלג עליהן), ו-"12:30" מחוץ למחרוזת הוא בנוסחה של Excel טווח שורות */
const LINE_RE=/(?<![A-Za-z0-9_.֐-׿$\[:])(?:('(?:[^']|'')+'|[A-Za-z_֐-׿][A-Za-z0-9_.֐-׿]*)!)?(?:(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})|(\$?)(\d{1,7}):(\$?)(\d{1,7}))(?![A-Za-z0-9_.(!\]:])/g;
function mapRefs(f,fn){
  return String(f).split(/("(?:[^"]|"")*")/).map((part,i)=>i%2?part:part.replace(REF_RE,(m,sh,ac,col,ar,row,ac2,col2,ar2,row2)=>{
    const a={sheet:sh?sh.replace(/^'|'$/g,'').replace(/''/g,"'"):null,c:colIdx(col),r:+row-1,ac:!!ac,ar:!!ar};
    const b=col2?{c:colIdx(col2),r:+row2-1,ac:!!ac2,ar:!!ar2}:null;
    const out=fn(a,b);if(out===undefined)return m;if(out===null)return(sh?sh+'!':'')+'#REF!';
    const w=x=>(x.ac?'$':'')+colName(x.c)+(x.ar?'$':'')+(x.r+1);
    return(sh?sh+'!':'')+w(out[0])+(out[1]?':'+w(out[1]):'');
  }).replace(LINE_RE,(m,sh,ac,col,ac2,col2,ar,row,ar2,row2)=>{
    const L=col?'c':'r',sn=sh?sh.replace(/^'|'$/g,'').replace(/''/g,"'"):null;
    /* שורה שלמה: עמודות 0..16383 קבועות; עמודה שלמה: שורות 0..1048575 קבועות. line אומר לפונקציה איזה סוג זה */
    const a=L==='c'?{sheet:sn,c:colIdx(col),r:0,ac:!!ac,ar:true,line:'c'}:{sheet:sn,c:0,r:+row-1,ac:true,ar:!!ar,line:'r'};
    const b=L==='c'?{c:colIdx(col2),r:1048575,ac:!!ac2,ar:true,line:'c'}:{c:16383,r:+row2-1,ac:true,ar:!!ar2,line:'r'};
    if(L==='c'?a.c>16383||b.c>16383:a.r<0||b.r<0||a.r>1048575||b.r>1048575)return m;
    const out=fn(a,b);if(out===undefined)return m;
    const ok=x=>x&&(L==='c'?x.c>=0&&x.c<=16383:x.r>=0&&x.r<=1048575);
    if(out===null||!ok(out[0])||!ok(out[1]||out[0]))return(sh?sh+'!':'')+'#REF!';
    const w=x=>L==='c'?(x.ac?'$':'')+colName(x.c):(x.ar?'$':'')+(x.r+1);
    return(sh?sh+'!':'')+w(out[0])+':'+w(out[1]||out[0]);
  })).join('');
}
// 6.10.9: גיליון ששמו שונה: כל הפניה אליו בנוסחה (גם A:A ו-1:1), מחוץ למחרוזות, בלי תלות באותיות גדולות כמו ב-Excel
const sheetRef=n=>/^[A-Za-z_][A-Za-z0-9_.]*$/.test(n)&&!/^([A-Za-z]{1,3}\d+|[RC]\d*|R\d+C\d+|TRUE|FALSE)$/i.test(n)?n:`'${n.replace(/'/g,"''")}'`;
function renameRefs(f,from,to){
  const lo=from.toLowerCase(),nw=sheetRef(to)+'!';
  return String(f).split(/("(?:[^"]|"")*")/).map((part,i)=>i%2?part:part.replace(/(?<![A-Za-z0-9_.֐-׿$'\]])('(?:[^']|'')+'|[A-Za-z_֐-׿][A-Za-z0-9_.֐-׿]*)!/g,
    (m,sh)=>sh.replace(/^'|'$/g,'').replace(/''/g,"'").toLowerCase()===lo?nw:m)).join('');
}
function moveFormula(f,dr,dc){
  return mapRefs(f,(a,b)=>{const mv=x=>({...x,r:x.ar?x.r:x.r+dr,c:x.ac?x.c:x.c+dc});const A=mv(a),B=b&&mv(b);
    if(A.r<0||A.c<0||(B&&(B.r<0||B.c<0)))return null;
    if(A.r>1048575||A.c>16383||(B&&(B.r>1048575||B.c>16383)))return null;/* 6.10.12: גם מעבר לסוף הגיליון הוא ‎#REF!‎ */
    return[A,B];});
}
/* 6.10.13: גזירה לגיליון אחר: הפניה בלי שם גיליון מקבלת את שם גיליון המקור; הפניה לתוך הטווח שנגזר זזה איתו (כמו Excel) */
/* 6.10.14: אותו כלל לכל נוסחה בחוברת (גם גזירה באותו גיליון): הפניה שכולה בתוך הטווח שנגזר (בגיליון src) עוברת למקום החדש בגיליון dst;
   טווח שרק חלקו בפנים לא משתנה, כמו ב-Excel. own: הגיליון של הפניה בלי שם (null בשמות ובתרשימים), loc: הגיליון שהנוסחה תהיה בו,
   mv: נוסחה של תא שזז (הפניה בלי שם לגיליון שאינו loc מקבלת את שם own) */
function cutRefs(f,own,loc,src,sel,dst,dr,dc,mv){
  const lo=s=>String(s||'').toLowerCase(),p=own?sheetRef(own)+'!':'',pd=sheetRef(dst)+'!',inB=(r,c)=>r>=sel.r1&&r<=sel.r2&&c>=sel.c1&&c<=sel.c2;
  const inD=(r,c)=>inB(r-dr,c-dc);
  const pre=mv&&lo(own)!==lo(loc);
  return String(f).split(/("(?:[^"]|"")*")/).map((part,i)=>i%2?part:part.replace(REF_RE,(m,sh,ac,col,ar,row,ac2,col2,ar2,row2)=>{
    const sn=sh?sh.replace(/^'|'$/g,'').replace(/''/g,"'"):own;const r=+row-1,c=colIdx(col),r2=col2?+row2-1:r,c2=col2?colIdx(col2):c;
    if(sn&&lo(sn)===lo(dst)&&!(lo(sn)===lo(src)&&inB(r,c)&&inB(r2,c2))&&inD(r,c)&&inD(r2,c2))return(sh?sh+'!':'')+'#REF!';/* 6.10.14: הפניה שכולה בתאים שההדבקה דרסה היא ‎#REF!‎, כמו ב-Excel */
    if(col2&&!mv&&sn&&lo(sn)===lo(src)&&lo(src)!==lo(dst)){/* 6.10.14: גזירה לגיליון אחר: טווח שהגזירה לקחה ממנו קצה שלם מתכווץ למה שנשאר (A1:A3 בלי A1:A2 הוא A3:A3), כמו ב-Excel */
      const R=r>r2?[r2,ar2,r,ar]:[r,ar,r2,ar2],C=c>c2?[c2,ac2,c,ac]:[c,ac,c2,ac2],k=R.join()+C.join();
      const cut1=(A,a1,a2)=>{if(a1<=A[0]&&a2<A[2])A[0]=a2+1;else if(a2>=A[2]&&a1>A[0])A[2]=a1-1;};
      if(sel.r1<=R[2]&&sel.r2>=R[0]&&sel.c1<=C[2]&&sel.c2>=C[0]){if(sel.c1<=C[0]&&sel.c2>=C[2])cut1(R,sel.r1,sel.r2);else if(sel.r1<=R[0]&&sel.r2>=R[2])cut1(C,sel.c1,sel.c2);}
      if(R.join()+C.join()!==k)return(sh?sh+'!':'')+C[1]+colName(C[0])+R[1]+(R[0]+1)+':'+C[3]+colName(C[2])+R[3]+(R[2]+1);}
    if(!sn||lo(sn)!==lo(src)||!inB(r,c)||!inB(r2,c2))return !sh&&pre?p+m:m;
    const px=sh||lo(dst)!==lo(loc)?pd:'';if(Math.max(r,r2)+dr>1048575||Math.max(c,c2)+dc>16383)return px+'#REF!';
    const w=(a,cc,b,rr)=>a+colName(cc+dc)+b+(rr+dr+1);
    return px+w(ac,c,ar,r)+(col2?':'+w(ac2,c2,ar2,r2):'');}).replace(LINE_RE,(m,sh)=>sh||!pre?m:p+m)).join('');
}
/* 6.10.14: גזירה: כל מה שמצביע על התאים שנגזרו עובר איתם — נוסחאות בכל הגיליונות, שמות מוגדרים, אימות ועיצוב מותנה (גם x14) ותרשימים.
   תאי המקור שבטווח לא נבדקים כאן: הם זזים בעצמם (doPaste) */
function cutRepoint(src,sel,dst,dr,dc){
  const go=(f,own)=>cutRefs(f,own,own,src.name,sel,dst.name,dr,dc,false);
  for(const s2 of X.st.sheets){
    for(const c of s2.cells.values())if(c.f&&!(s2===src&&c.r>=sel.r1&&c.r<=sel.r2&&c.c>=sel.c1&&c.c<=sel.c2)){const nf=go(c.f,s2.name);if(nf!==c.f){c.f=nf;delete c.ast;c.mod=true;s2.dirty=true;}}
    const R=s2.root;if(!R)continue;
    for(const e of [...['formula','formula1','formula2'].flatMap(t=>[...R.getElementsByTagNameNS(S,t)]),...R.getElementsByTagNameNS(XM,'f')]){const nf=go(e.textContent,s2.name);if(nf!==e.textContent){e.textContent=nf;s2.dirty=true;}}
    for(const c of s2.charts||[])for(const sr of (c.model&&c.model.series)||[]){
      if(sr.nameRef)sr.nameRef=go(sr.nameRef,null);for(const d2 of [sr.cat,sr.val])if(d2&&d2.f)d2.f=go(d2.f,null);}}
  for(const dn of X.st.wbDoc.getElementsByTagNameNS(S,'definedName')){const nf=go(dn.textContent,null);if(nf!==dn.textContent){dn.textContent=nf;X.wbDirty=true;}}
  const files=X.st.files;
  for(const p of [...files.keys()])if(/^xl\/charts\/[^/]+\.xml$/.test(p)&&!/\/(style|colors)\d*\.xml$/.test(p)){const s0=txt(files,p);if(!s0||!/:f>|<f>/.test(s0))continue;
    let cd;try{cd=parseXml(s0);}catch(e){continue;}let chg=false;
    for(const e of cd.getElementsByTagNameNS('*','f')){const nf=go(e.textContent,null);if(nf!==e.textContent){e.textContent=nf;chg=true;}}
    if(chg)put(files,p,ser(cd));}
}
// rows/columns inserted (n>0) or deleted (n<0) at index `at` of sheet `name`
function shiftFormula(f,name,own,axis,at,n){
  return mapRefs(f,(a,b)=>{
    if(a.sheet?a.sheet!==name:!own)return undefined;
    if(a.line&&a.line!==axis)return undefined;/* 6.10.11: עמודה שלמה לא משתנה בהוספת שורות, ושורה שלמה לא בהוספת עמודות */
    const k=axis==='r'?'r':'c';const A={...a},B=b?{...b}:null;
    /* 6.10.12: בהוספה, סוף טווח נעצר בשורה/עמודה האחרונה, ותא או תחילת טווח שיוצאים מהגיליון הם ‎#REF!‎ (לפני כן: D1:D1048577 ו-XFE, ו-Excel דיווח על קובץ פגום) */
    if(n>0){const mx=k==='r'?1048575:16383;if(A[k]>=at)A[k]+=n;if(B&&B[k]>=at)B[k]+=n;if(A[k]>mx)return null;if(B&&B[k]>mx)B[k]=mx;return[A,B];}
    const d=-n,end=at+d;
    if(!B){if(A[k]>=end)A[k]-=d;else if(A[k]>=at)return null;return[A,null];}
    let s=A[k],e=B[k];s=s>=end?s-d:(s>=at?at:s);e=e>=end?e-d:(e>=at?at-1:e);if(e<s)return null;A[k]=s;B[k]=e;return[A,B];
  });
}
/* 6.10.14: אימות ועיצוב מותנה של x14 (בתוך extLst): אחרי שכלל יצא — מונה מעודכן, ומיכל ריק יוצא יחד עם ה-ext וה-extLst שנשארו ריקים */
const XM='http://schemas.microsoft.com/office/excel/2006/main';
function x14Tidy(R){
  for(const tg of ['dataValidations','conditionalFormattings'])for(const b of [...R.getElementsByTagNameNS('*',tg)]){if(b.namespaceURI===S)continue;
    const k=[...b.childNodes].filter(x=>x.nodeType===1).length;if(k){if(b.hasAttribute('count'))b.setAttribute('count',k);continue;}
    let p=b.parentNode;p.removeChild(b);while(p&&p!==R&&![...p.childNodes].some(x=>x.nodeType===1)){const q=p.parentNode;q.removeChild(p);p=q;}}
}
function shiftRangeStr(sq,axis,at,n){
  return String(sq).split(/\s+/).map(x=>{const g=parseRange(x);if(!g)return x;const k1=axis==='r'?'r1':'c1',k2=axis==='r'?'r2':'c2';
    if(n>0){const mx=axis==='r'?1048575:16383;if(g[k1]>=at)g[k1]+=n;if(g[k2]>=at)g[k2]+=n;if(g[k1]>mx)return'';if(g[k2]>mx)g[k2]=mx;}/* 6.10.12: לא מעבר לסוף הגיליון */
    else{const d=-n,end=at+d;g[k1]=g[k1]>=end?g[k1]-d:(g[k1]>=at?at:g[k1]);g[k2]=g[k2]>=end?g[k2]-d:(g[k2]>=at?at-1:g[k2]);if(g[k2]<g[k1])return'';}
    return rangeStr(g);}).filter(Boolean).join(' ');
}

/* ------------------------------------------------------------ formulas: calculation */
class XErr{constructor(e){this.e=e;}toString(){return this.e;}}
const ERR=e=>new XErr(e);const isErr=v=>v instanceof XErr;
class NoFn extends Error{}
function tokenize(s){
  const out=[];let i=0;
  const re={ws:/^\s+/,str:/^"((?:[^"]|"")*)"/,num:/^(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?/,err:/^#(NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A)/i,
    fn:/^([A-Za-z_][A-Za-z0-9_.]*)\s*\(/,
    ref:/^(?:('(?:[^']|'')+'|[A-Za-z_\u0590-\u05FF][A-Za-z0-9_.\u0590-\u05FF]*)!)?\$?([A-Za-z]{1,3})\$?(\d{1,7})(?::\$?([A-Za-z]{1,3})\$?(\d{1,7}))?(?![A-Za-z0-9_(])/,
    col:/^(?:('(?:[^']|'')+'|[A-Za-z_\u0590-\u05FF][A-Za-z0-9_.\u0590-\u05FF]*)!)?\$?([A-Za-z]{1,3}):\$?([A-Za-z]{1,3})(?![A-Za-z0-9_(])/,
    row:/^(?:('(?:[^']|'')+'|[A-Za-z_֐-׿][A-Za-z0-9_.֐-׿]*)!)?\$?(\d{1,7}):\$?(\d{1,7})(?![A-Za-z0-9_.(:])/,/* 6.10.11: שורות שלמות (5:5) */
    bool:/^(TRUE|FALSE)(?![A-Za-z0-9_(])/i,name:/^[A-Za-z_\u0590-\u05FF][A-Za-z0-9_.\u0590-\u05FF]*/,op:/^(<=|>=|<>|[-+*/^&=<>%])/};
  while(i<s.length){
    const rest=s.slice(i);let m;
    if((m=re.ws.exec(rest))){i+=m[0].length;continue;}
    if((m=re.str.exec(rest))){out.push({t:'str',v:m[1].replace(/""/g,'"')});i+=m[0].length;continue;}
    if((m=re.row.exec(rest))&&+m[2]>=1&&+m[3]>=1){const sh=m[1]?m[1].replace(/^'|'$/g,'').replace(/''/g,"'"):null;
      out.push({t:'ref',sheet:sh,c1:0,c2:16383,r1:Math.min(+m[2],+m[3])-1,r2:Math.max(+m[2],+m[3])-1,range:true});i+=m[0].length;continue;}
    if((m=re.num.exec(rest))){out.push({t:'num',v:+m[0]});i+=m[0].length;continue;}
    if((m=re.err.exec(rest))){out.push({t:'err',v:m[0].toUpperCase()});i+=m[0].length;continue;}
    if((m=re.fn.exec(rest))){out.push({t:'fn',v:m[1].toUpperCase().replace(/^_XLFN\.(_XLWS\.)?/,'')});/* 6.10.7: גם _xlws. (FILTER, SORT) */i+=m[0].length;continue;}
    if((m=re.ref.exec(rest))){const sh=m[1]?m[1].replace(/^'|'$/g,'').replace(/''/g,"'"):null;
      out.push({t:'ref',sheet:sh,c1:colIdx(m[2]),r1:+m[3]-1,c2:m[4]?colIdx(m[4]):colIdx(m[2]),r2:m[5]?+m[5]-1:+m[3]-1,range:!!m[4]});i+=m[0].length;continue;}
    if((m=re.col.exec(rest))){const sh=m[1]?m[1].replace(/^'|'$/g,'').replace(/''/g,"'"):null;
      out.push({t:'ref',sheet:sh,c1:colIdx(m[2]),c2:colIdx(m[3]),r1:0,r2:-1,range:true});i+=m[0].length;continue;}
    if((m=re.bool.exec(rest))){out.push({t:'bool',v:m[1].toUpperCase()==='TRUE'});i+=m[0].length;continue;}
    if((m=re.op.exec(rest))){out.push({t:'op',v:m[1]});i+=m[1].length;continue;}
    const ch=s[i];if(ch==='('||ch===')'||ch===','||ch===';'){out.push({t:ch===';'?',':ch});i++;continue;}
    if((m=re.name.exec(rest))){out.push({t:'name',v:m[0]});i+=m[0].length;continue;}
    throw new Error('bad');
  }
  return out;
}
function parseFormula(src){
  const tk=tokenize(src);let p=0;const peek=()=>tk[p],next=()=>tk[p++];
  const isOp=(...o)=>peek()&&peek().t==='op'&&o.includes(peek().v);
  const bin=(sub,ops)=>()=>{let l=sub();while(isOp(...ops)){const o=next().v;const r=sub();l={op:o,l,r};}return l;};
  const primary=()=>{const t=next();if(!t)throw new Error('end');
    if(t.t==='num'||t.t==='str'||t.t==='bool')return{lit:t.v};
    if(t.t==='err')return{lit:ERR(t.v)};
    if(t.t==='ref')return{ref:t};
    // 6.8: a named range is not worked out here: the value Excel saved stays (before: #NAME? was shown and written into the file on save)
    if(t.t==='name')throw new NoFn(t.v);
    if(t.t==='fn'){const args=[];if(peek()&&peek().t===')'){next();return{fn:t.v,args};}
      for(;;){if(peek()&&(peek().t===','||peek().t===')'))args.push({lit:null});else args.push(cmp());const n=next();if(!n)throw new Error('paren');if(n.t===')')break;if(n.t!==',')throw new Error('sep');}
      return{fn:t.v,args};}
    if(t.t==='('){const e=cmp();if(!next()||tk[p-1].t!==')')throw new Error('paren');return e;}
    throw new Error('tok');};
  const postfix=()=>{let e=primary();while(isOp('%')){next();e={op:'%',l:e};}return e;};
  const unary=()=>{if(isOp('-','+')){const o=next().v;return{op:'u'+o,l:unary()};}return postfix();};
  const pow=bin(unary,['^']),mul=bin(pow,['*','/']),add=bin(mul,['+','-']),cat=bin(add,['&']),cmp=bin(cat,['=','<>','<','>','<=','>=']);
  const e=cmp();if(p<tk.length)throw new Error('extra');return e;
}
const toNum=v=>{if(isErr(v))throw v;if(v===null||v===undefined||v==='')return 0;if(typeof v==='boolean')return v?1:0;if(typeof v==='number')return v;
  /* 6.10.11: רק מספר כתוב (גם 1,000 ו-10%), כמו ב-Excel: "0x1A", "Infinity" ו-" " הם ‎#VALUE!‎ ולא 26, ∞ ו-0 */
  const s=String(v).trim().replace(/,/g,''),pc=/%$/.test(s),b=pc?s.slice(0,-1).trim():s;
  if(!/^[+-]?(\d+\.?\d*|\.\d+)(e[+-]?\d+)?$/i.test(b))throw ERR('#VALUE!');return pc?+b/100:+b;};
const toStr=v=>{if(isErr(v))throw v;if(v===null||v===undefined)return'';if(typeof v==='boolean')return v?'TRUE':'FALSE';if(typeof v==='number')return numText(v);return String(v);};
/* 6.10.11: מספר כטקסט (="סה״כ "&A1, LEN, LEFT…) כמו ב-Excel: עד 15 ספרות משמעותיות, ובכתיב מדעי רק כשהמספר ארוך מ-20 תווים
   (לפני כן: 11 ספרות כמו בתצוגת תא, כך ש-1/3 נעשה "0.33333333333" ו-1234567.891234 נעשה "1234567.8912") */
function numText(n){
  if(!isFinite(n))return'#NUM!';if(n===0)return'0';
  const m=/^(-?)(\d)(?:\.(\d+))?e([+-]\d+)$/.exec(n.toExponential(14));if(!m)return fmtGeneral(n);
  const dg=(m[2]+(m[3]||'')).replace(/0+$/,'')||'0',e=+m[4];
  const fx=e>=0?(dg.length<=e+1?dg+'0'.repeat(e+1-dg.length):dg.slice(0,e+1)+'.'+dg.slice(e+1)):'0.'+'0'.repeat(-e-1)+dg;
  if(fx.length<=20)return m[1]+fx;
  return m[1]+dg[0]+(dg.length>1?'.'+dg.slice(1):'')+'E'+(e<0?'-':'+')+String(Math.abs(e)).padStart(2,'0');
}
const toBool=v=>{if(isErr(v))throw v;if(typeof v==='string'){if(/^true$/i.test(v))return true;if(/^false$/i.test(v))return false;throw ERR('#VALUE!');}return !!toNum(v);};
/* 6.10.14: "כללי" כמו בתא רחב של Excel: עד 11 תווים בלי הסימן; כתיב מדעי כשהמספר לא נכנס, או כשהוא שומר יותר ספרות
   (123456789012 → 1.23457E+11, 0.000012345678 → 1.23457E-05, 0.00012345678 → 0.000123457) */
function fmtGeneral(n){if(!isFinite(n))return'#NUM!';if(n===0)return'0';const a=Math.abs(n),sg=n<0?'-':'';
  const sci=a.toExponential(5).replace(/\.?0+e/,'e').replace(/e([+-])(\d)$/,(m,s,d)=>'e'+s+'0'+d).replace('e','E');
  const k=a<1?1:Math.floor(Math.log10(a))+1;let fx=null;
  if(k<=11){fx=a.toFixed(Math.max(0,10-k));if(fx.includes('.'))fx=fx.replace(/\.?0+$/,'');if(fx.length>11)fx=null;}
  const dig=t=>t.replace(/E.*$/,'').replace('.','').replace(/^0+/,'').length;
  return sg+(fx&&fx!=='0'&&dig(fx)>=dig(sci)?fx:sci);}
function critFn(c){
  if(c===null||c===undefined)c=0;/* 6.10.11: תא תנאי ריק נחשב 0, כמו ב-Excel (לפני כן: הטקסט "null") */
  if(typeof c==='number')return v=>typeof v==='number'&&v===c;
  const s=String(c);const m=/^(<=|>=|<>|=|<|>)?(.*)$/.exec(s);const op=m[1]||'=';const rhs=m[2];const n=rhs!==''&&!isNaN(+rhs)?+rhs:null;
  if(n!==null)return v=>{if(typeof v!=='number'){if(op==='<>')return true;return false;}return op==='='?v===n:op==='<>'?v!==n:op==='<'?v<n:op==='>'?v>n:op==='<='?v<=n:v>=n;};
  const rx=new RegExp('^'+rhs.replace(/[.+^${}()|[\]\\]/g,'\\$&').replace(/\*/g,'.*').replace(/\?/g,'.')+'$','i');
  return v=>{const t=v===null||v===undefined?'':String(v);return op==='<>'?!rx.test(t):op==='='?rx.test(t):(op==='<'?t<rhs:op==='>'?t>rhs:op==='<='?t<=rhs:t>=rhs);};
}
/* 6.10.11: חוברת בשיטת 1904 (קובצי Mac ישנים): המספר של 1.1.1970 הוא 24107 ולא 25569. לפני כן התאריכים הוצגו וחושבו 4 שנים מוקדם מדי */
const D0=()=>X&&X.st&&X.st.d1904?24107:25569;
const serialNow=()=>{const d=new Date();return d.getTime()/864e5+D0()-d.getTimezoneOffset()/1440;};
/* 6.10.14: באג 1900 של Excel: המספר 60 הוא 29/02/1900 (יום שלא היה), ולכן 1..59 מוקדמים ביום מלוח שנה אמיתי. לא בשיטת 1904 */
const B1900=()=>!(X&&X.st&&X.st.d1904);
const dateFromSerial=s=>new Date(Math.round((s-D0()+(B1900()&&s<60?1:0))*864e5));
const serialOf=ms=>{const v=ms/864e5+D0();return B1900()&&v<61?v-1:v;};// תאריך UTC (במילישניות) → המספר של Excel
const xlYMD=s=>{const f=Math.floor(s);if(B1900()&&f===60)return[1900,2,29];if(B1900()&&f===0)return[1900,1,0];const d=dateFromSerial(s);return[d.getUTCFullYear(),d.getUTCMonth()+1,d.getUTCDate()];};
const xlDow=s=>new Date(Math.round((Math.floor(s)-D0())*864e5)).getUTCDay();// יום בשבוע לפי המספר עצמו, כמו ב-Excel (WEEKDAY(1)=1)
/* 6.10.11: השניות של שעה (בלי התאריך), מעוגלות לשנייה כמו ב-Excel. לפני כן MINUTE חושב מכל המספר (תאריך*1440), ובתאריך+שעה כ-13% מהדקות יצאו פחות אחת */
const daySec=x=>{if(x<0)throw ERR('#NUM!');const s=Math.round((x-Math.floor(x))*86400);return s>=86400?0:s;};
function makeCalc(X){
  /* 6.10.12: rcache שומר ערכי טווח (SUMIF(A:A…), VLOOKUP על עמודות שלמות) עד ה-reset הבא, כדי שהשמירה בגיליון גדול לא תבנה את אותו טווח לכל נוסחה מחדש.
     טווח שבחישובו נתקלנו בהפניה מעגלית (cyc גדל: תא "עסוק" החזיר 0 זמני) לא נשמר, כדי שנוסחות אחרות לא יקבלו ערך ביניים */
  const memo=new Map(),busy=new Set(),rcache=new Map();let cyc=0;
  const sheetIdx=name=>{if(!name)return null;const i=X.st.sheets.findIndex(s=>s.name.toLowerCase()===name.toLowerCase());return i;};
  function cellVal(si,r,c){
    const sh=X.st.sheets[si];if(!sh)return ERR('#REF!');const cell=sh.cells.get(key(r,c));if(!cell)return null;
    if(!cell.f||cell.array)return cell.t==='e'?ERR(cell.v):cell.v;
    const k=si+':'+key(r,c);if(memo.has(k))return memo.get(k);
    if(busy.has(k)){cyc++;return 0;}busy.add(k);
    let v;try{v=evalCell(si,cell);}finally{busy.delete(k);}
    memo.set(k,v);return v;
  }
  function evalCell(si,cell){
    try{if(!cell.ast)cell.ast=parseFormula(cell.f);}catch(e){return cell.v!==undefined&&cell.v!==null?cell.v:ERR('#NAME?');}
    try{let v=ev(cell.ast,si);if(v&&v.rng){v=v.rng[0]&&v.rng[0][0]!==undefined?v.rng[0][0]:null;}cell.calcOk=true;return v===null?0:v;}
    catch(e){if(isErr(e)){cell.calcOk=true;return e;}if(e instanceof NoFn){cell.calcOk=false;return cell.t==='e'?ERR(cell.v):cell.v;}cell.calcOk=false;return cell.v;}
  }
  function rangeVals(si,t){
    const s=t.sheet?sheetIdx(t.sheet):si;if(s===null||s<0)throw ERR('#REF!');const sh=X.st.sheets[s];
    const ck=s+':'+t.r1+':'+t.c1+':'+t.r2+':'+t.c2;if(rcache.has(ck))return rcache.get(ck);const cy0=cyc;
    let r2=Math.min(t.r2<0?sh.maxR:t.r2,t.r1+100000),c2=t.c2;const rows=[];
    /* 6.10.11: טווח ענק (שורה שלמה 1:1, A1:XFD100000, OFFSET גדול) נחתך לתאים שבשימוש, כדי שהלשונית לא תיתקע במיליארדי תאים ריקים */
    if((r2-t.r1+1)*(c2-t.c1+1)>1e6){c2=Math.min(c2,Math.max(t.c1,sh.maxC));if((r2-t.r1+1)*(c2-t.c1+1)>1e6)r2=Math.min(r2,Math.max(t.r1,sh.maxR));}
    for(let r=t.r1;r<=r2;r++){const row=[];for(let c=t.c1;c<=c2;c++)row.push(cellVal(s,r,c));rows.push(row);}
    if(cyc===cy0){const n=rows.length*(c2-t.c1+1);if(rcache.size>2000||(rcache.n=(rcache.n||0)+n)>4e6){rcache.clear();rcache.n=n;}rcache.set(ck,rows);}/* תקרה של תאים בזיכרון */
    return rows;
  }
  function ev(n,si){
    if('lit' in n)return n.lit;
    if(n.ref){const t=n.ref;if(t.range)return{rng:rangeVals(si,t)};const s=t.sheet?sheetIdx(t.sheet):si;if(s===null||s<0)throw ERR('#REF!');const v=cellVal(s,t.r1,t.c1);if(isErr(v))throw v;return v;}
    if(n.op){
      if(n.op==='u-')return -toNum(val(n.l,si));if(n.op==='u+')return toNum(val(n.l,si));if(n.op==='%')return toNum(val(n.l,si))/100;
      const a=val(n.l,si),b=val(n.r,si);
      switch(n.op){
        case'+':return toNum(a)+toNum(b);case'-':return toNum(a)-toNum(b);case'*':return toNum(a)*toNum(b);
        case'/':{const d=toNum(b);if(d===0)throw ERR('#DIV/0!');return toNum(a)/d;}
        case'^':return Math.pow(toNum(a),toNum(b));case'&':return toStr(a)+toStr(b);
        default:{const c=cmpv(a,b);return n.op==='='?c===0:n.op==='<>'?c!==0:n.op==='<'?c<0:n.op==='>'?c>0:n.op==='<='?c<=0:c>=0;}
      }
    }
    if(n.fn)return callFn(n.fn,n.args,si);
    throw ERR('#VALUE!');
  }
  function val(n,si){const v=ev(n,si);if(v&&v.rng){const x=v.rng[0]?v.rng[0][0]:null;if(isErr(x))throw x;return x;}if(isErr(v))throw v;return v;}
  function cmpv(a,b){if(isErr(a))throw a;if(isErr(b))throw b;
    /* 6.10.11: תא ריק שווה ל-FALSE (‎=A1=FALSE‎), ומספרים שווים עד 15 ספרות (‎=0.1+0.2=0.3‎ הוא TRUE), כמו ב-Excel */
    if(a===null)a=typeof b==='string'?'':typeof b==='boolean'?false:0;if(b===null)b=typeof a==='string'?'':typeof a==='boolean'?false:0;
    if(typeof a==='number'&&typeof b==='number'){const d=a-b;return d!==0&&Math.abs(d)<=Math.max(Math.abs(a),Math.abs(b))*1e-15?0:d;}if(typeof a==='string'&&typeof b==='string'){const x=a.toLowerCase(),y=b.toLowerCase();return x<y?-1:x>y?1:0;}
    if(typeof a==='boolean'&&typeof b==='boolean')return(a?1:0)-(b?1:0);const ra=typeof a==='number'?0:typeof a==='string'?1:2,rb=typeof b==='number'?0:typeof b==='string'?1:2;return ra-rb;}
  const flat=v=>v&&v.rng?v.rng.flat():[v];
  function nums(args,si,countAll){const out=[];for(const a of args){const v=ev(a,si);
      /* 6.10.11: גם הפניה לתא בודד (‎=SUM(A1,B1)‎) מדלגת על טקסט וערכי אמת כמו טווח, כמו ב-Excel (לפני כן: כותרת טקסט נתנה ‎#VALUE!‎) */
      if(a.ref&&!(v&&v.rng)){if(isErr(v))throw v;if(typeof v==='number')out.push(v);continue;}
      if(v&&v.rng){for(const x of v.rng.flat()){if(isErr(x))throw x;if(typeof x==='number')out.push(x);}}
      else{if(isErr(v))throw v;if(v===null)continue;out.push(toNum(v));}}return out;}
  function callFn(name,args,si){
    const A=i=>args[i]?val(args[i],si):null,R=i=>{const v=ev(args[i],si);return v&&v.rng?v.rng:[[v]];};
    switch(name){
      case'SUM':return nums(args,si).reduce((a,b)=>a+b,0);
      case'PRODUCT':return nums(args,si).reduce((a,b)=>a*b,1);
      case'AVERAGE':{const n=nums(args,si);if(!n.length)throw ERR('#DIV/0!');return n.reduce((a,b)=>a+b,0)/n.length;}
      case'MIN':{const n=nums(args,si);return n.length?Math.min(...n):0;}
      case'MAX':{const n=nums(args,si);return n.length?Math.max(...n):0;}
      case'MEDIAN':{const n=nums(args,si).sort((a,b)=>a-b);if(!n.length)throw ERR('#NUM!');const m=n.length>>1;return n.length%2?n[m]:(n[m-1]+n[m])/2;}
      case'COUNT':{let k=0;for(const a of args){const v=ev(a,si);for(const x of flat(v))if(typeof x==='number')k++;}return k;}
      case'COUNTA':{let k=0;for(const a of args){const v=ev(a,si);for(const x of flat(v))if(x!==null&&x!=='')k++;}return k;}
      case'COUNTBLANK':{let k=0;for(const x of R(0).flat())if(x===null||x==='')k++;return k;}
      case'IF':{const c=toBool(A(0));return c?(args[1]?val(args[1],si):true):(args[2]?val(args[2],si):false);}
      case'IFERROR':try{return val(args[0],si);}catch(e){if(isErr(e))return A(1);throw e;}
      case'IFNA':try{return val(args[0],si);}catch(e){if(isErr(e)&&e.e==='#N/A')return A(1);throw e;}
      /* 6.10.11: טקסט בטווח או בהפניה מדולג (כמו ב-Excel: ‎=AND(A1:A3)‎ עם כותרת), ובלי אף ערך - ‎#VALUE!‎ */
      case'AND':case'OR':{let r=name==='AND',any=false;for(const a of args){const v=ev(a,si),fromRef=!!(a.ref||(v&&v.rng));
          for(const x of flat(v)){if(x===null||(fromRef&&typeof x==='string'))continue;if(isErr(x))throw x;any=true;const b=toBool(x);r=name==='AND'?(r&&b):(r||b);}}
        if(!any)throw ERR('#VALUE!');return r;}
      case'NOT':return !toBool(A(0));
      case'ROUND':{const p=Math.pow(10,toNum(A(1)));return Math.round(toNum(A(0))*p+(toNum(A(0))>=0?1e-9:-1e-9))/p;}
      case'ROUNDUP':{const p=Math.pow(10,toNum(A(1))),x=toNum(A(0));return(x<0?-Math.ceil(-x*p-1e-9):Math.ceil(x*p-1e-9))/p;}
      case'ROUNDDOWN':{const p=Math.pow(10,toNum(A(1))),x=toNum(A(0));return Math.trunc(x*p+1e-9*Math.sign(x))/p;}
      case'INT':return Math.floor(toNum(A(0)));case'ABS':return Math.abs(toNum(A(0)));
      case'MOD':{const d=toNum(A(1));if(d===0)throw ERR('#DIV/0!');const x=toNum(A(0));return x-d*Math.floor(x/d);}
      case'POWER':return Math.pow(toNum(A(0)),toNum(A(1)));
      case'SQRT':{const x=toNum(A(0));if(x<0)throw ERR('#NUM!');return Math.sqrt(x);}
      case'CONCATENATE':case'CONCAT':{let s='';for(const a of args)for(const x of flat(ev(a,si)))s+=toStr(x);return s;}
      case'TEXTJOIN':{const d=toStr(A(0)),ig=toBool(A(1));const parts=[];for(const a of args.slice(2))for(const x of flat(ev(a,si))){const t=toStr(x);if(!(ig&&t===''))parts.push(t);}return parts.join(d);}
      case'LEN':return toStr(A(0)).length;
      case'LEFT':return toStr(A(0)).slice(0,args[1]?toNum(A(1)):1);
      case'RIGHT':{const s=toStr(A(0)),n=args[1]?toNum(A(1)):1;return n?s.slice(-n):'';}
      case'MID':return toStr(A(0)).substr(toNum(A(1))-1,toNum(A(2)));
      case'UPPER':return toStr(A(0)).toUpperCase();case'LOWER':return toStr(A(0)).toLowerCase();
      case'TRIM':return toStr(A(0)).trim().replace(/ +/g,' ');
      case'VALUE':return toNum(A(0));
      case'TEXT':return fmtValue(toNum(A(0)),toStr(A(1)));
      case'TODAY':return Math.floor(serialNow());case'NOW':return serialNow();
      case'YEAR':return xlYMD(toNum(A(0)))[0];case'MONTH':return xlYMD(toNum(A(0)))[1];case'DAY':return xlYMD(toNum(A(0)))[2];/* 6.10.14: גם 0 ו-60 כמו ב-Excel */
      case'DATE':{let y=Math.trunc(toNum(A(0)));if(y>=0&&y<1900)y+=1900;if(y<1900||y>9999)throw ERR('#NUM!');/* 6.10.11: ‎DATE(24,1,1)‎ היא 1924 כמו ב-Excel */
        const v=serialOf(Date.UTC(y,Math.trunc(toNum(A(1)))-1,1))+Math.trunc(toNum(A(2)))-1;/* 6.10.14: מתחילת החודש ועוד ימים, כמו Excel (DATE(1900,2,29)=60) */if(v<0)throw ERR('#NUM!');return v;}
      case'ISBLANK':{const v=args[0]?ev(args[0],si):null;const x=v&&v.rng?v.rng[0][0]:v;return x===null||x==='';}
      case'ISNUMBER':try{return typeof val(args[0],si)==='number';}catch(_){return false;}
      case'ISTEXT':try{return typeof val(args[0],si)==='string';}catch(_){return false;}
      case'ISERROR':try{val(args[0],si);return false;}catch(e){if(isErr(e))return true;throw e;}
      case'SUMIF':case'COUNTIF':case'AVERAGEIF':{
        const rng=R(0).flat(),f=critFn(A(1));const sr=name==='SUMIF'||name==='AVERAGEIF'?(args[2]?R(2).flat():rng):null;let s=0,k=0;
        rng.forEach((v,i)=>{if(f(v)){k++;if(sr){const x=sr[i];if(typeof x==='number')s+=x;}}});
        if(name==='COUNTIF')return k;if(name==='SUMIF')return s;if(!k)throw ERR('#DIV/0!');return s/k;}
      case'SUMIFS':case'COUNTIFS':{
        const off=name==='SUMIFS'?1:0;const sr=off?R(0).flat():null;let s=0,k=0;const pairs=[];
        for(let i=off;i<args.length;i+=2)pairs.push([R(i).flat(),critFn(A(i+1))]);
        const n=pairs[0]?pairs[0][0].length:0;for(let i=0;i<n;i++)if(pairs.every(([r,f])=>f(r[i]))){k++;if(sr&&typeof sr[i]==='number')s+=sr[i];}
        return off?s:k;}
      case'VLOOKUP':case'HLOOKUP':{
        const q=A(0),tbl=R(1),idx=toNum(A(2))-1,approx=args[3]?toBool(A(3)):true;
        const lines=name==='VLOOKUP'?tbl:tbl[0].map((_,c)=>tbl.map(r=>r[c]));
        let hit=-1;
        /* 6.10.12: בחיפוש מדויק תא ריק בטבלה לא נמצא, וערך חיפוש ריק נותן ‎#N/A‎, כמו ב-Excel */
        if(!approx){if(q===null)throw ERR('#N/A');hit=lines.findIndex(l=>l[0]!==null&&l[0]!==undefined&&cmpv(l[0],q)===0);}
        else for(let i=0;i<lines.length;i++){const v=lines[i][0];if(v===null)continue;if(cmpv(v,q)<=0)hit=i;else break;}
        if(hit<0)throw ERR('#N/A');const v=lines[hit][idx];if(v===undefined)throw ERR('#REF!');return v;}
      case'INDEX':{const t=R(0);const r=toNum(A(1)),c=args[2]?toNum(A(2)):1;const row=t.length===1&&!args[2]?t[0]:null;
        if(row)return row[r-1]??ERR('#REF!');const v=(t[r-1]||[])[c-1];if(v===undefined)throw ERR('#REF!');return v;}
      case'MATCH':{const q=A(0),arr=R(1).flat(),type=args[2]?toNum(A(2)):1;
        if(type===0){if(q===null)throw ERR('#N/A');const i=arr.findIndex(v=>v!==null&&cmpv(v,q)===0);/* 6.10.12: כמו VLOOKUP מדויק */if(i<0)throw ERR('#N/A');return i+1;}
        let hit=-1;for(let i=0;i<arr.length;i++){if(arr[i]===null)continue;const c=cmpv(arr[i],q);if(type>0?c<=0:c>=0)hit=i;else break;}if(hit<0)throw ERR('#N/A');return hit+1;}
      case'SUMPRODUCT':{const as=args.map(a=>arr(a,si));const R0=as[0].length,C0=(as[0][0]||[]).length;
        if(as.some(m=>m.length!==R0||(m[0]||[]).length!==C0))throw ERR('#VALUE!');let t=0;
        for(let i=0;i<R0;i++)for(let j=0;j<C0;j++){let p=1;for(const m of as){const x=m[i][j];if(isErr(x))throw x;p*=typeof x==='number'?x:0;}t+=p;}return t;}
      case'XLOOKUP':{const q=A(0),la=R(1),ra=R(2);const vert=la.length>1||la[0].length===1;const L=vert?la.map(r=>r[0]):la[0];
        const mm=args[4]&&!isNil(args[4])?toNum(A(4)):0,sm=args[5]&&!isNil(args[5])?toNum(A(5)):1;
        const order=[...L.keys()];if(sm<0)order.reverse();let idx=-1;
        if(mm===2){const rx=wild(toStr(q));idx=order.find(i=>rx.test(toStr(L[i])))??-1;}
        else{idx=order.find(i=>L[i]!==null&&cmpv(L[i],q)===0)??-1;
          if(idx<0&&(mm===-1||mm===1)){let best=-1;for(const i of order){const v=L[i];if(v===null||typeof v!==typeof q)continue;const c=cmpv(v,q);
            if(mm===-1&&c<0&&(best<0||cmpv(v,L[best])>0))best=i;if(mm===1&&c>0&&(best<0||cmpv(v,L[best])<0))best=i;}idx=best;}}
        if(idx<0){if(args[3]&&!isNil(args[3]))return val(args[3],si);throw ERR('#N/A');}
        const v=vert?(ra[idx]||[])[0]:(ra[0]||[])[idx];if(v===undefined)throw ERR('#VALUE!');return v;}
      case'IFS':{for(let i=0;i+1<args.length;i+=2)if(toBool(val(args[i],si)))return val(args[i+1],si);throw ERR('#N/A');}
      case'SWITCH':{const x=A(0);let i=1;for(;i+1<args.length;i+=2)if(cmpv(x,val(args[i],si))===0)return val(args[i+1],si);if(i<args.length)return val(args[i],si);throw ERR('#N/A');}
      case'MAXIFS':case'MINIFS':case'AVERAGEIFS':{const vr=R(0).flat();const pairs=[];for(let i=1;i<args.length;i+=2)pairs.push([R(i).flat(),critFn(A(i+1))]);
        const got=vr.filter((v,i)=>typeof v==='number'&&pairs.every(([r,f])=>f(r[i])));
        if(name==='AVERAGEIFS'){if(!got.length)throw ERR('#DIV/0!');return got.reduce((a,b)=>a+b,0)/got.length;}
        return got.length?(name==='MAXIFS'?Math.max(...got):Math.min(...got)):0;}
      case'LARGE':case'SMALL':{const n=nums([args[0]],si).sort((a,b)=>name==='LARGE'?b-a:a-b);const k=toNum(A(1));if(k<1||k>n.length)throw ERR('#NUM!');return n[Math.ceil(k)-1];}
      case'RANK':case'RANK.EQ':case'RANK.AVG':{const x=toNum(A(0)),n=nums([args[1]],si),asc=args[2]&&toNum(A(2))!==0;if(!n.includes(x))throw ERR('#N/A');
        const better=n.filter(v=>asc?v<x:v>x).length;if(name!=='RANK.AVG')return better+1;const eq=n.filter(v=>v===x).length;return better+(eq+1)/2;}
      case'STDEV':case'STDEV.S':case'STDEV.P':case'STDEVP':case'VAR':case'VAR.S':case'VAR.P':case'VARP':{const n=nums(args,si);const pop=/P$/.test(name);
        if(n.length<(pop?1:2))throw ERR('#DIV/0!');const m=n.reduce((a,b)=>a+b,0)/n.length;const v=n.reduce((a,b)=>a+(b-m)*(b-m),0)/(n.length-(pop?0:1));return /^VAR/.test(name)?v:Math.sqrt(v);}
      case'SUBTOTAL':{const k=toNum(A(0))%100,all=toNum(A(0))>100;const vals=[];
        for(const a of args.slice(1)){if(!a.ref){vals.push(...flat(ev(a,si)));continue;}const t=a.ref;const s2=t.sheet?sheetIdx(t.sheet):si;const sh=X.st.sheets[s2];const af=sh&&filterOf(sh);
          const r2=t.r2<0?sh.maxR:t.r2;for(let r=t.r1;r<=r2;r++){const ri=sh.rows.get(r);if(ri&&ri.hidden&&(all||(af&&r>af.r1&&r<=af.r2)))continue;for(let c=t.c1;c<=t.c2;c++)vals.push(cellVal(s2,r,c));}}
        const nn=vals.filter(v=>typeof v==='number');for(const v of vals)if(isErr(v))throw v;
        const sum=nn.reduce((a,b)=>a+b,0),m=nn.length?sum/nn.length:0;const vr=p=>nn.reduce((a,b)=>a+(b-m)*(b-m),0)/(nn.length-(p?0:1));
        switch(k){case 1:if(!nn.length)throw ERR('#DIV/0!');return m;case 2:return nn.length;case 3:return vals.filter(v=>v!==null&&v!=='').length;case 4:return nn.length?Math.max(...nn):0;case 5:return nn.length?Math.min(...nn):0;
          case 6:return nn.reduce((a,b)=>a*b,1);case 7:return Math.sqrt(vr(false));case 8:return Math.sqrt(vr(true));case 9:return sum;case 10:return vr(false);case 11:return vr(true);default:throw ERR('#VALUE!');}}
      case'CHOOSE':{const i=Math.floor(toNum(A(0)));if(i<1||i>=args.length)throw ERR('#VALUE!');return val(args[i],si);}
      case'SUBSTITUTE':{const t=toStr(A(0)),o=toStr(A(1)),nw=toStr(A(2));if(!o)return t;if(args[3]&&!isNil(args[3])){const k=toNum(A(3));let i=-1,c=0;while((i=t.indexOf(o,i+1))>=0){if(++c===k)return t.slice(0,i)+nw+t.slice(i+o.length);}return t;}return t.split(o).join(nw);}
      case'REPLACE':{const t=toStr(A(0)),st=toNum(A(1))-1,n=toNum(A(2));return t.slice(0,st)+toStr(A(3))+t.slice(st+n);}
      case'FIND':case'SEARCH':{const f=toStr(A(0)),t=toStr(A(1)),st=args[2]&&!isNil(args[2])?toNum(A(2))-1:0;let i;
        if(name==='FIND')i=t.indexOf(f,st);else{const m=wild(f,true).exec(t.slice(st));i=m?m.index+st:-1;}if(i<0)throw ERR('#VALUE!');return i+1;}
      case'PROPER':return toStr(A(0)).toLowerCase().replace(/(^|[^\p{L}])(\p{L})/gu,(m,a,b)=>a+b.toUpperCase());
      case'REPT':return toStr(A(0)).repeat(Math.max(0,Math.floor(toNum(A(1)))));
      case'EXACT':return toStr(A(0))===toStr(A(1));
      case'CHAR':return String.fromCharCode(toNum(A(0)));case'CODE':{const t=toStr(A(0));if(!t)throw ERR('#VALUE!');return t.charCodeAt(0);}
      case'WEEKDAY':{const d=xlDow(toNum(A(0)));const ty=args[1]&&!isNil(args[1])?toNum(A(1)):1;return ty===2?(d+6)%7+1:ty===3?(d+6)%7:d+1;}
      case'EOMONTH':case'EDATE':{const d=dateFromSerial(Math.floor(toNum(A(0))));const m=Math.trunc(toNum(A(1)));
        if(name==='EOMONTH')return serialOf(Date.UTC(d.getUTCFullYear(),d.getUTCMonth()+m+1,0));
        const t=new Date(Date.UTC(d.getUTCFullYear(),d.getUTCMonth()+m,1));const last=new Date(Date.UTC(t.getUTCFullYear(),t.getUTCMonth()+1,0)).getUTCDate();
        return serialOf(Date.UTC(t.getUTCFullYear(),t.getUTCMonth(),Math.min(d.getUTCDate(),last)));}
      case'DATEDIF':{const a=dateFromSerial(Math.floor(toNum(A(0)))),b=dateFromSerial(Math.floor(toNum(A(1))));const u=toStr(A(2)).toUpperCase();if(b<a)throw ERR('#NUM!');
        let mo=(b.getUTCFullYear()-a.getUTCFullYear())*12+b.getUTCMonth()-a.getUTCMonth();if(b.getUTCDate()<a.getUTCDate())mo--;
        if(u==='D')return Math.floor(toNum(A(1)))-Math.floor(toNum(A(0)));/* 6.10.14: הפרש המספרים, כמו Excel */if(u==='M')return mo;if(u==='Y')return Math.floor(mo/12);if(u==='YM')return mo%12;
        if(u==='MD'){let d=b.getUTCDate()-a.getUTCDate();if(d<0)d+=new Date(Date.UTC(b.getUTCFullYear(),b.getUTCMonth(),0)).getUTCDate();return d;}
        if(u==='YD'){const t=new Date(Date.UTC(b.getUTCFullYear(),a.getUTCMonth(),a.getUTCDate()));let d=Math.round((b-t)/864e5);if(d<0)d=Math.round((b-new Date(Date.UTC(b.getUTCFullYear()-1,a.getUTCMonth(),a.getUTCDate())))/864e5);return d;}
        throw ERR('#NUM!');}
      case'NETWORKDAYS':case'WORKDAY':{const hol=new Set(args[2]&&!isNil(args[2])?R(2).flat().filter(v=>typeof v==='number').map(Math.floor):[]);
        const work=x=>{const d=xlDow(x);return d!==0&&d!==6&&!hol.has(x);};
        if(name==='NETWORKDAYS'){let a=Math.floor(toNum(A(0))),b=Math.floor(toNum(A(1))),sg=1;if(b<a){[a,b]=[b,a];sg=-1;}let n=0;for(let x=a;x<=b&&n<1e6;x++)if(work(x))n++;return n*sg;}
        let x=Math.floor(toNum(A(0))),k=Math.trunc(toNum(A(1)));if(Math.abs(k)>3e6)throw ERR('#NUM!');/* 6.10.11: מספר ענק לא תוקע את הלשונית */const st=k<0?-1:1;while(k){x+=st;if(work(x))k-=st;}return x;}
      case'HOUR':return Math.floor(daySec(toNum(A(0)))/3600);case'MINUTE':return Math.floor(daySec(toNum(A(0)))/60)%60;case'SECOND':return daySec(toNum(A(0)))%60;
      case'TIME':return((toNum(A(0))*3600+toNum(A(1))*60+toNum(A(2)))/86400)%1;
      case'PI':return Math.PI;case'RAND':return Math.random();case'RANDBETWEEN':{const a=Math.ceil(toNum(A(0))),b=Math.floor(toNum(A(1)));return a+Math.floor(Math.random()*(b-a+1));}
      case'CEILING':case'CEILING.MATH':case'FLOOR':case'FLOOR.MATH':{const x=toNum(A(0));let g=args[1]&&!isNil(args[1])?Math.abs(toNum(A(1))):1;if(!g)return 0;
        return(/^CEIL/.test(name)?Math.ceil(x/g-1e-12):Math.floor(x/g+1e-12))*g;}
      case'SIGN':return Math.sign(toNum(A(0)));case'EXP':return Math.exp(toNum(A(0)));
      case'LN':case'LOG10':case'LOG':{const x=toNum(A(0));if(x<=0)throw ERR('#NUM!');if(name==='LN')return Math.log(x);const b=name==='LOG'&&args[1]&&!isNil(args[1])?toNum(A(1)):10;return Math.log(x)/Math.log(b);}
      case'ISEVEN':return Math.floor(Math.abs(toNum(A(0))))%2===0;case'ISODD':return Math.floor(Math.abs(toNum(A(0))))%2===1;
      case'ISNA':try{val(args[0],si);return false;}catch(e){if(isErr(e))return e.e==='#N/A';throw e;}
      case'ISLOGICAL':try{return typeof val(args[0],si)==='boolean';}catch(_){return false;}
      case'ISNONTEXT':try{return typeof val(args[0],si)!=='string';}catch(_){return true;}
      case'NA':throw ERR('#N/A');case'TRUE':return true;case'FALSE':return false;
      case'N':{const v=A(0);return typeof v==='number'?v:typeof v==='boolean'?(v?1:0):0;}case'T':{const v=A(0);return typeof v==='string'?v:'';}
      case'PMT':case'FV':case'PV':{const r=toNum(A(0)),n=toNum(A(1)),x=toNum(A(2)),f=args[3]&&!isNil(args[3])?toNum(A(3)):0,ty=args[4]&&!isNil(args[4])?toNum(A(4)):0;
        if(name==='PMT'){if(!r)return-(x+f)/n;const q=Math.pow(1+r,n);return-(r*(x*q+f))/((1+r*ty)*(q-1));}
        if(name==='FV'){if(!r)return-(x*n+f);const q=Math.pow(1+r,n);return-(f*q+x*(1+r*ty)*(q-1)/r);}
        if(!r)return-(x*n+f);const q=Math.pow(1+r,n);return-(f+x*(1+r*ty)*(q-1)/r)/q;}
      case'ROWS':{const t=args[0].ref;if(t)return(t.r2<0?1048575:t.r2)-t.r1+1;return R(0).length;}/* 6.10.11: ‎ROWS(A:A)‎ היא 1048576 */
      case'COLUMNS':{const t=args[0].ref;if(t)return t.c2-t.c1+1;return(R(0)[0]||[]).length;}
      case'ROW':{const t=args[0]&&args[0].ref;if(!t)throw new NoFn(name);return t.r1+1;}
      case'COLUMN':{const t=args[0]&&args[0].ref;if(!t)throw new NoFn(name);return t.c1+1;}
      case'INDIRECT':{let t;try{t=tokenize(toStr(A(0)));}catch(_){throw ERR('#REF!');}if(t.length!==1||t[0].t!=='ref')throw ERR('#REF!');return ev({ref:t[0]},si);}
      case'OFFSET':{const t=args[0]&&args[0].ref;if(!t)throw ERR('#VALUE!');const dr=toNum(A(1)),dc=toNum(A(2));const h=args[3]&&!isNil(args[3])?toNum(A(3)):t.r2-t.r1+1,w=args[4]&&!isNil(args[4])?toNum(A(4)):t.c2-t.c1+1;
        const n={...t,r1:t.r1+dr,c1:t.c1+dc,r2:t.r1+dr+h-1,c2:t.c1+dc+w-1,range:h>1||w>1};if(n.r1<0||n.c1<0)throw ERR('#REF!');return ev({ref:n},si);}
      default:throw new NoFn(name);
    }
  }
  const isNil=a=>'lit' in a&&a.lit===null;
  const wild=(p,part)=>new RegExp((part?'':'^')+p.replace(/[.+^${}()|[\]\\]/g,'\\$&').replace(/~\*/g,'\u0001').replace(/~\?/g,'\u0002').replace(/\*/g,'.*').replace(/\?/g,'.').replace(/\u0001/g,'\\*').replace(/\u0002/g,'\\?')+(part?'':'$'),'i');
  // element-by-element arithmetic over ranges, as SUMPRODUCT((A1:A9="x")*B1:B9) needs
  function bop(o,a,b){
    if(isErr(a))return a;if(isErr(b))return b;
    try{switch(o){case'+':return toNum(a)+toNum(b);case'-':return toNum(a)-toNum(b);case'*':return toNum(a)*toNum(b);case'/':{const d=toNum(b);if(d===0)return ERR('#DIV/0!');return toNum(a)/d;}
      case'^':return Math.pow(toNum(a),toNum(b));case'&':return toStr(a)+toStr(b);
      default:{const c=cmpv(a,b);return o==='='?c===0:o==='<>'?c!==0:o==='<'?c<0:o==='>'?c>0:o==='<='?c<=0:c>=0;}}}catch(e){if(isErr(e))return e;throw e;}
  }
  function arr(n,si){
    if(n.ref&&n.ref.range)return rangeVals(si,n.ref);
    if(n.op&&n.r){const a=arr(n.l,si),b=arr(n.r,si);const R1=Math.max(a.length,b.length),C1=Math.max(a[0].length,b[0].length);
      const at=(m,i,j)=>m[m.length===1?0:i][m[0].length===1?0:j];const out=[];for(let i=0;i<R1;i++){const row=[];for(let j=0;j<C1;j++){const x=at(a,i,j),y=at(b,i,j);row.push(x===undefined||y===undefined?ERR('#N/A'):bop(n.op,x,y));}out.push(row);}return out;}
    if(n.op==='u-'||n.op==='u+'){const s2=n.op==='u-'?-1:1;return arr(n.l,si).map(r=>r.map(x=>isErr(x)?x:s2*toNum(x)));}
    let v;try{v=ev(n,si);}catch(e){if(isErr(e))return[[e]];throw e;}return v&&v.rng?v.rng:[[v]];
  }
  const fcache=new Map();
  // a formula outside any cell (conditional formats, validation), moved by dr/dc from where it was written
  function evalF(f,si,dr,dc){
    const k=f+'|'+(dr||0)+'|'+(dc||0);let ast=fcache.get(k);
    if(ast===undefined){try{ast=parseFormula(dr||dc?moveFormula(f,dr||0,dc||0):f);}catch(_){ast=null;}if(fcache.size>5000)fcache.clear();/* 6.10.9: תקרה, כדי שהזיכרון לא יגדל בגלילה */fcache.set(k,ast);}
    if(!ast)return ERR('#NAME?');
    try{const v=ev(ast,si);return v&&v.rng?v.rng:v;}catch(e){if(isErr(e))return e;return ERR('#VALUE!');}
  }
  return{value:cellVal,reset:()=>{memo.clear();rcache.clear();rcache.n=0;X.calcN=(X.calcN||0)+1;},evalF};
}

/* ------------------------------------------------------------ number formats */
function fmtValue(v,code){
  if(typeof v!=='number')return v;
  if(!code||code==='General')return fmtGeneral(v);
  try{const S2=window.XLSX&&XLSX.SSF;if(S2)return S2.format(code,v,X&&X.st&&X.st.d1904?{date1904:true}:undefined);}catch(_){}/* 6.10.11: תאריכים בשיטת 1904 */
  return fmtGeneral(v);
}
const isDateFmt=c=>!!c&&/(^|[^"\\])(d|m|y|h|s)/i.test(c.replace(/"[^"]*"|\[[^\]]*\]/g,''))&&!/^[#0.,%E+-]+$/.test(c);
const FMTS=[['General','כללי'],['#,##0.00','מספר'],['[$₪-40D] #,##0.00','מטבע ₪'],['0.00%','אחוזים'],['dd/mm/yyyy','תאריך'],['h:mm','שעה'],['@','טקסט']];

/* ------------------------------------------------------------ the editor screen */
const ICO={
  chart:'<path d="M3 17h14"/><rect x="4.5" y="9" width="2.6" height="8"/><rect x="8.7" y="5" width="2.6" height="12"/><rect x="12.9" y="11" width="2.6" height="6"/>',
  cBar:'<path d="M3 3v14"/><rect x="3" y="4.5" width="9" height="2.6"/><rect x="3" y="8.7" width="13" height="2.6"/><rect x="3" y="12.9" width="6" height="2.6"/>',
  cLine:'<path d="M3 17h14"/><path d="M3.5 13l4-4 3 2.5 6-6"/>',
  cArea:'<path d="M3 17h14"/><path d="M3 16v-4l4-4 3 3 7-6v11z" fill="currentColor" fill-opacity=".25"/>',
  cPie:'<circle cx="10" cy="10" r="7"/><path d="M10 3v7h7"/>',
  cDonut:'<circle cx="10" cy="10" r="7"/><circle cx="10" cy="10" r="3"/><path d="M10 3v4M16.5 12l-3.7-1"/>',
  fx:'<path d="M8.5 16c1.6 0 2-1.4 2.3-3l1.2-6.5c.3-1.6.8-3 2.5-3"/><path d="M7.5 8h6"/><path d="M12.5 11l4 5M16.5 11l-4 5" stroke-width="1.5"/>',
  fshow:'<rect x="2.5" y="4" width="15" height="12" rx="1.5"/><path d="M5.5 10.5h2.5M5.5 8h2.5"/><path d="M11 7.5c-.7 0-1 .5-1.1 1.2l-.5 3.6c-.1.7-.5 1.2-1.1 1.2M9 9.5h3"/>',
  fnmath:'<path d="M4 6h5M6.5 3.5v5M11.5 6h5M4 13.5l4 4M8 13.5l-4 4M11.5 14h5M11.5 17h5"/>',
  fnstat:'<path d="M3 17h14"/><rect x="4.5" y="10" width="2.5" height="7"/><rect x="9" y="6" width="2.5" height="11"/><rect x="13.5" y="12" width="2.5" height="5"/>',
  fnlogic:'<path d="M10 3l7 7-7 7-7-7z"/><path d="M8.5 8.2c.3-1.3 3.3-1.3 3 .5-.2 1-1.5 1.2-1.5 2.4M10 13.2v.3"/>',
  fntext:'<path d="M4 16l4-11h1l4 11M5.4 12.5h6.2"/><path d="M14 9v7M14 9h3"/>',
  fndate:'<rect x="3" y="4" width="14" height="13" rx="1.5"/><path d="M3 8h14M7 2.5v3M13 2.5v3"/><circle cx="12.5" cy="13" r="2.3"/><path d="M12.5 12v1.1l.8.6"/>',
  fnlookup:'<circle cx="8.5" cy="8.5" r="4.5"/><path d="M12 12l5 5"/><path d="M6.5 8.5h4"/>',
  fnfin:'<circle cx="10" cy="10" r="7"/><path d="M12.3 7.3c-.4-.8-1.3-1.2-2.3-1.2-1.4 0-2.4.8-2.4 1.9 0 2.7 5 1.4 5 4 0 1.1-1 1.9-2.6 1.9-1.1 0-2-.5-2.4-1.3M10 4.5v1.6M10 14v1.6"/>',
  undo:'<path d="M7 5L3 9l4 4"/><path d="M3 9h9a5 5 0 0 1 0 10H8"/>',redo:'<path d="M13 5l4 4-4 4"/><path d="M17 9H8a5 5 0 0 0 0 10h4"/>',
  cut:'<circle cx="6" cy="15" r="2.5"/><circle cx="14" cy="15" r="2.5"/><path d="M7.5 13L14 3M12.5 13L6 3"/>',
  copy:'<rect x="7" y="7" width="10" height="11" rx="1.5"/><path d="M4 13V4a1 1 0 0 1 1-1h8"/>',
  paste:'<rect x="4" y="4" width="12" height="14" rx="1.5"/><path d="M7.5 4V2.5h5V4"/><path d="M7 9h6M7 12h6M7 15h4"/>',
  aright:'<path d="M3 4h14M7 8h10M3 12h14M7 16h10"/>',acenter:'<path d="M3 4h14M5.5 8h9M3 12h14M5.5 16h9"/>',aleft:'<path d="M3 4h14M3 8h10M3 12h14M3 16h10"/>',
  vtop:'<path d="M3 3h14"/><path d="M10 6v11M7 9l3-3 3 3"/>',vmid:'<path d="M3 10h14"/><path d="M10 2v5M8 5l2 2 2-2M10 18v-5M8 15l2-2 2 2"/>',vbot:'<path d="M3 17h14"/><path d="M10 3v11M7 11l3 3 3-3"/>',
  wrap:'<path d="M3 5h14M3 10h11a3 3 0 0 1 0 6h-4"/><path d="M12 14l-2 2 2 2M3 15h4"/>',
  merge:'<rect x="2.5" y="4" width="15" height="12" rx="1"/><path d="M6 10h8M6 10l2-2M6 10l2 2M14 10l-2-2M14 10l-2 2"/>',
  borders:'<rect x="3" y="3" width="14" height="14"/><path d="M3 10h14M10 3v14"/>',
  rowIns:'<rect x="3" y="9" width="14" height="8" rx="1"/><path d="M10 2v5M7.5 4.5h5"/>',colIns:'<rect x="3" y="3" width="8" height="14" rx="1"/><path d="M13 10h5M15.5 7.5v5"/>',
  rowDel:'<rect x="3" y="6" width="14" height="8" rx="1"/><path d="M8 8.5l4 3M12 8.5l-4 3"/>',colDel:'<rect x="6" y="3" width="8" height="14" rx="1"/><path d="M8 8l4 4M12 8l-4 4"/>',
  sum:'<path d="M15 4H5l6 6-6 6h10"/>',find:'<circle cx="8.5" cy="8.5" r="5"/><path d="M12.5 12.5L17 17"/>',
  clear:'<path d="M5 15l3.5-11h3L15 15M6.3 11h7.4"/><path d="M13 13l4 4M17 13l-4 4"/>',
  decP:'<path d="M2 15h2M6 11a2 2 0 0 1 4 0v2a2 2 0 0 1-4 0zM12 11a2 2 0 0 1 4 0v2a2 2 0 0 1-4 0z"/><path d="M13 5h5M16 3l2 2-2 2"/>',
  decM:'<path d="M2 15h2M6 11a2 2 0 0 1 4 0v2a2 2 0 0 1-4 0z"/><path d="M18 5h-5M15 3l-2 2 2 2"/>',
  grow:'<path d="M3 16l4.5-12L12 16M4.6 12h5.8"/><path d="M14 7l2-2.5L18 7"/>',shrink:'<path d="M3 16l4.5-12L12 16M4.6 12h5.8"/><path d="M14 4.5l2 2.5 2-2.5"/>',
  zin:'<circle cx="8.5" cy="8.5" r="5"/><path d="M12.5 12.5L17 17M6.5 8.5h4M8.5 6.5v4"/>',zout:'<circle cx="8.5" cy="8.5" r="5"/><path d="M12.5 12.5L17 17M6.5 8.5h4"/>',
  grid:'<rect x="3" y="3" width="14" height="14"/><path d="M3 7.7h14M3 12.3h14M7.7 3v14M12.3 3v14"/>',sortAZ:'<path d="M4 4h5M4 9h4M4 14h3"/><path d="M14 3v13M11 13l3 3 3-3"/>',sortZA:'<path d="M4 4h3M4 9h4M4 14h5"/><path d="M14 3v13M11 13l3 3 3-3"/>',
  margins:'<rect x="4" y="2.5" width="12" height="15" rx="1"/><path d="M4 6h12M4 14h12M7 2.5v15M13 2.5v15" stroke-dasharray="1.5 1.5"/>',
  orient:'<rect x="2.5" y="6" width="15" height="10" rx="1"/><path d="M6 2.5h5M11 2.5l-1.5-1M11 2.5l-1.5 1"/>',paper:'<path d="M5 2.5h7l3.5 3.5v11.5H5z"/><path d="M12 2.5V6h3.5"/>',
  fit:'<rect x="3" y="3" width="14" height="14" rx="1"/><path d="M7 7l6 6M13 7v6H7"/>',area:'<rect x="3" y="4" width="14" height="12" rx="1" stroke-dasharray="2 1.5"/><path d="M7 9h6M7 12h4"/>',
  areaX:'<rect x="3" y="4" width="14" height="12" rx="1" stroke-dasharray="2 1.5"/><path d="M8 8l4 4M12 8l-4 4"/>',hcenter:'<path d="M3 4h14M5.5 8h9M3 12h14M5.5 16h9"/><path d="M10 2v16" stroke-dasharray="1 1.5"/>',
  print:'<path d="M5.5 7V3h9v4"/><rect x="3" y="7" width="14" height="7" rx="1.5"/><path d="M6 12h8v5H6z"/>',heads:'<rect x="3" y="3" width="14" height="14" rx="1"/><path d="M3 7h14M7 3v14"/><path d="M10 5h1M14 5h1M4.5 10v1M4.5 14v1"/>',
  fx:'<path d="M9 4c-2 0-2.5 1.5-2.8 3L5 16c-.3 1.5-1 2-2 2M3.5 9h6"/><path d="M11 9l5 6M16 9l-5 6"/>',pbreak:'<rect x="3" y="3" width="14" height="14" rx="1"/><path d="M10 3v14M3 10h14" stroke-dasharray="2 1.5"/>',
  freeze:'<rect x="3" y="3" width="14" height="14" rx="1"/><path d="M3 7.5h14M7.5 3v14" stroke-width="2.2"/>',
  cf:'<rect x="3" y="3" width="14" height="14" rx="1.5"/><path d="M3 8h14M3 12.5h14M8 3v14"/><rect x="8.6" y="8.6" width="7.8" height="3.3" fill="currentColor" stroke="none" opacity=".5"/>',
  filter:'<path d="M3 4h14l-5.5 6.5V16l-3 1.5v-7z"/>',funnel:'<path d="M4 5h12l-4.5 5.2V15l-3 1.3v-6.1z" fill="currentColor"/>',
  filterX:'<path d="M3 4h11l-4.5 5.3V15l-2.5 1.3V9.3z"/><path d="M13.5 12.5l4 4M17.5 12.5l-4 4"/>',
  reapply:'<path d="M3 4h10l-4 4.8V14l-2.4 1.2V8.8z"/><path d="M16.5 10.5a3.5 3.5 0 1 1-1-2.5M16 6.5V9h-2.5"/>',
  valid:'<rect x="3" y="3" width="14" height="14" rx="1.5"/><path d="M6.5 10.2l2.4 2.4 4.6-5"/>',
  dup:'<rect x="3" y="3" width="9" height="9" rx="1"/><rect x="8" y="8" width="9" height="9" rx="1"/><path d="M10.5 12.5h4"/>',
  hide:'<path d="M2.5 10s3-5 7.5-5 7.5 5 7.5 5-3 5-7.5 5-7.5-5-7.5-5z"/><circle cx="10" cy="10" r="2.2"/><path d="M3.5 16.5l13-13"/>',
  caret:'<path d="M6 8l4 4 4-4"/>',addSheet:'<path d="M10 4v12M4 10h12"/>'
};
const ic=n=>`<svg viewBox="0 0 20 20" aria-hidden="true" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">${ICO[n]||''}</svg>`;
const B=(cmd,icon,title,extra='')=>`<button type="button" class="xb" data-cmd="${cmd}" title="${title}" aria-label="${title}" ${extra}>${icon}</button>`;
const BL=(cmd,icon,label,title,extra='')=>`<button type="button" class="xb big" data-cmd="${cmd}" title="${title||label}" ${extra}>${ic(icon)}<span>${label}</span></button>`;
const G=(label,inner)=>`<div class="xg"><div class="xg-b">${inner}</div><div class="xg-l">${label}</div></div>`;
const FONTS=['Arial','David','Calibri','Tahoma','Times New Roman','FrankRuehl','Miriam','Narkisim','Heebo','Rubik','Segoe UI','Courier New','Verdana'];
const SIZES=[8,9,10,11,12,14,16,18,20,22,24,26,28,36,48,72];
const COLORS=['000000','404040','7F7F7F','BFBFBF','FFFFFF','C00000','FF0000','FFC000','FFFF00','92D050','00B050','00B0F0','0070C0','002060','7030A0','2E58CC','1F3864','833C0B','385623','7F6000'];
const FILLS=['FFFF00','FFF2CC','FCE4D6','E2EFDA','DDEBF7','D9E1F2','EDEDED','F8CBAD','C6E0B4','BDD7EE','FFD966','F4B084','A9D08E','9BC2E6','8EA9DB','FFC000','FF0000','00B050','2E58CC','16213A'];
function ribbonHtml(){return `
<div class="xpanel" data-panel="home">
 ${G('ביטול',B('undo',ic('undo'),'ביטול (Ctrl+Z)')+B('redo',ic('redo'),'חזרה (Ctrl+Y)'))}
 ${G('לוח',BL('paste','paste','הדבקה','הדבקה (Ctrl+V)')+`<div class="col">${B('cut',ic('cut'),'גזירה (Ctrl+X)')}${B('copy',ic('copy'),'העתקה (Ctrl+C)')}</div>`)}
 ${G('גופן',`<div class="row"><select class="xsel font" data-in="font" aria-label="גופן" title="גופן">${FONTS.map(f=>`<option value="${f}" style="font-family:'${f}'">${f}</option>`).join('')}</select><input class="xsel size" data-in="size" list="xeSizes" inputmode="decimal" aria-label="גודל גופן" title="גודל גופן"><datalist id="xeSizes">${SIZES.map(s=>`<option value="${s}">`).join('')}</datalist>${B('grow',ic('grow'),'הגדלת הגופן')}${B('shrink',ic('shrink'),'הקטנת הגופן')}</div>
  <div class="row">${B('bold','<b class="gl">B</b>','מודגש (Ctrl+B)')}${B('italic','<i class="gl" style="font-family:Georgia,serif">I</i>','נטוי (Ctrl+I)')}${B('underline','<u class="gl">U</u>','קו תחתי (Ctrl+U)')}${B('strike','<s class="gl">ab</s>','קו חוצה')}
  <span class="xsplit">${B('borders',ic('borders'),'גבולות לכל התאים')}${B('bordersMenu',ic('caret'),'עוד גבולות','data-pop="borders"')}</span>
  <span class="xsplit">${B('fill','<svg viewBox="0 0 20 20" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linejoin="round" aria-hidden="true"><path d="M4 10l6-6 6 6-6 6z"/><path d="M16 12s2 2.3 2 3.5a2 2 0 0 1-4 0c0-1.2 2-3.5 2-3.5z"/></svg><i class="cbar" data-bar="fill"></i>','צבע מילוי')}${B('fillMenu',ic('caret'),'בחירת צבע מילוי','data-pop="fill"')}</span>
  <span class="xsplit">${B('color','<span class="gl a">A</span><i class="cbar" data-bar="color"></i>','צבע גופן')}${B('colorMenu',ic('caret'),'בחירת צבע גופן','data-pop="color"')}</span></div>`)}
 ${G('יישור',`<div class="row">${B('vtop',ic('vtop'),'יישור למעלה')}${B('vmid',ic('vmid'),'יישור לאמצע')}${B('vbot',ic('vbot'),'יישור למטה')}${B('wrap',ic('wrap'),'גלישת טקסט')}</div>
  <div class="row">${B('right',ic('aright'),'יישור לימין')}${B('center',ic('acenter'),'מרכוז')}${B('left',ic('aleft'),'יישור לשמאל')}${B('merge',ic('merge'),'מיזוג ומרכוז')}</div>`)}
 ${G('מספר',`<div class="row"><select class="xsel fmt" data-in="fmt" aria-label="עיצוב מספר" title="עיצוב מספר">${FMTS.map(f=>`<option value="${esc(f[0])}">${f[1]}</option>`).join('')}<option value="__custom" hidden>מותאם</option></select></div>
  <div class="row">${B('pct','<b class="gl sm">%</b>','סגנון אחוזים')}${B('thou','<b class="gl sm">000</b>','מפריד אלפים')}${B('decP',ic('decP'),'הוספת ספרה אחרי הנקודה')}${B('decM',ic('decM'),'הסרת ספרה אחרי הנקודה')}</div>`)}
 ${G('סגנונות',BL('cfMenu','cf','עיצוב מותנה','צבע לתאים לפי הערך שלהם, פסי נתונים וסולמות צבעים','data-pop="cf"'))}
 ${G('תאים',`<div class="row">${B('rowIns',ic('rowIns'),'הוספת שורה מעל')}${B('colIns',ic('colIns'),'הוספת עמודה לפני')}</div><div class="row">${B('rowDel',ic('rowDel'),'מחיקת שורות')}${B('colDel',ic('colDel'),'מחיקת עמודות')}</div>`)}
 ${G('עריכה',BL('sum','sum','סכום','סכום אוטומטי (Alt+=)')+`<div class="col">${B('sortAZ',ic('sortAZ'),'מיון מהקטן לגדול')}${B('sortZA',ic('sortZA'),'מיון מהגדול לקטן')}${B('clear',ic('clear'),'ניקוי העיצוב')}</div>`+BL('find','find','חיפוש','חיפוש (Ctrl+F)'))}
</div>
<div class="xpanel" data-panel="insert" hidden>
 ${G('תרשימים',BL('chart','chart','תרשים','הוספת תרשים מהנתונים המסומנים')+CH_TYPES.map(t=>BL('chart_'+t[0],t[2],t[1],'תרשים '+t[1]+' מהנתונים המסומנים')).join(''))}
</div>
<div class="xpanel" data-panel="formulas" hidden>
 ${G('ספריית פונקציות',BL('fnInsert','fx','הוספת פונקציה','חיפוש ובחירה של פונקציה','data-pop="fn-all"')+BL('sumMenu','sum','סכום אוטומטי','סכום, ממוצע, ספירה, מקסימום ומינימום','data-pop="fn-auto"')+FN_CATS.map(c=>BL('fnCat','fn'+c[0],c[1],c[1],`data-pop="fn-${c[0]}"`)).join(''))}
 ${G('ביקורת נוסחאות',BL('formulas','fshow','הצגת נוסחאות','הצגת הנוסחאות בתאים במקום התוצאות','data-toggle'))}
</div>
<div class="xpanel" data-panel="data" hidden>
 ${G('מיון וסינון',`<div class="col">${B('sortAZ',ic('sortAZ'),'מיון מהקטן לגדול')}${B('sortZA',ic('sortZA'),'מיון מהגדול לקטן')}</div>`+BL('filter','filter','סינון','חצים בכותרות לסינון ומיון (Ctrl+Shift+L)','data-toggle')+`<div class="col">${B('fclear',ic('filterX'),'ניקוי כל המסננים')}${B('freapply',ic('reapply'),'החלה מחדש של הסינון')}</div>`)}
 ${G('כלי נתונים',BL('dv','valid','אימות נתונים','רשימה נפתחת בתא, וערכים שמותר להקליד')+BL('dups','dup','הסרת כפילויות','מחיקת שורות כפולות')+BL('cfMenu','cf','עיצוב מותנה','צבע לתאים לפי הערך שלהם','data-pop="cf"'))}
 ${G('שורות ועמודות',BL('hideMenu','hide','הסתרה והצגה','הסתרת שורות או עמודות והחזרתן','data-pop="hide"')+`<div class="col"><button type="button" class="xb txt" data-cmd="rowH">גובה שורה…</button><button type="button" class="xb txt" data-cmd="colW">רוחב עמודה…</button></div>`)}
</div>
<div class="xpanel" data-panel="layout" hidden>
 ${G('הגדרת עמוד',BL('marginsMenu','margins','שוליים','שולי העמוד','data-pop="margins"')+BL('orientMenu','orient','כיוון','לאורך או לרוחב','data-pop="orient"')+BL('paperMenu','paper','גודל','גודל הנייר','data-pop="paper"'))}
 ${G('התאמה לעמוד',BL('fitMenu','fit','התאמה','כמה עמודים יודפסו','data-pop="fit"')+'<div class="col" style="justify-content:center"><label class="num">קנה מידה<input type="number" min="10" max="400" step="5" data-in="scale" dir="ltr"> %</label></div>')}
 ${G('אזור הדפסה',BL('paSet','area','הגדרה','הדפסה רק של התאים המסומנים')+BL('paClear','areaX','ניקוי','ביטול אזור ההדפסה'))}
 ${G('אפשרויות',BL('printGrid','grid','קווי רשת בהדפסה','הדפסת קווי הרשת','data-toggle')+BL('centerH','hcenter','מרכוז בדף','מרכוז הטבלה לרוחב הדף','data-toggle'))}
 ${G('הדפסה',BL('print','print','הדפסה','הדפסה (Ctrl+P)'))}
</div>
<div class="xpanel" data-panel="view" hidden>
 ${G('זום',B('zout',ic('zout'),'הקטנה')+'<span class="zv" id="xeZoomV">100%</span>'+B('zin',ic('zin'),'הגדלה')+'<button type="button" class="xb txt" data-cmd="z100">100%</button><button type="button" class="xb txt" data-cmd="zsel">לפי הבחירה</button>')}
 ${G('הצגה',BL('gridlines','grid','קווי רשת','הצגת קווי הרשת','data-toggle aria-pressed="true"')+BL('headings','heads','כותרות','מספרי השורות ואותיות העמודות','data-toggle aria-pressed="true"')+BL('formulas','fx','נוסחאות','הצגת הנוסחאות במקום התוצאות','data-toggle')+BL('breaks','pbreak','גבולות עמוד','הצגת המקום שבו כל עמוד מודפס נגמר','data-toggle'))}
 ${G('חלון',BL('freezeMenu','freeze','הקפאה','הקפאת שורות ועמודות כך שיישארו במקום בגלילה','data-pop="freeze"'))}
 ${G('הדפסה',BL('print','print','הדפסה','הדפסה (Ctrl+P)'))}
</div>`;}
function shellHtml(){return `
<div class="xe-top">
  <div class="xe-brand"><span class="xe-mark" aria-hidden="true">X</span><b>סימן</b><span class="xe-sub">עורך Excel</span></div>
  <label class="xe-namebox"><input class="xe-name" id="xeName" aria-label="שם הקובץ" dir="auto" spellcheck="false"><span class="xe-ext">.xlsx</span></label>
  <span class="xe-state" id="xeState" role="status"></span><span class="grow"></span>
  <button type="button" class="xe-tb" id="xeDesk" title="פתיחת הגיליון לסימון, חתימה ושיתוף">לחתימה ולסימון</button>
  <button type="button" class="xe-tb" id="xePdf" title="שמירת הגיליון כקובץ PDF">שמירה כ-PDF</button>
  <button type="button" class="xe-tb pri" id="xeSave" title="שמירה כקובץ Excel (Ctrl+S)">שמירה</button>
  <button type="button" class="xe-x" id="xeClose" aria-label="סגירת העורך" title="סגירה">×</button>
</div>
<div class="xe-tabs" role="tablist"><button type="button" role="tab" data-tab="home" aria-selected="true">בית</button><button type="button" role="tab" data-tab="insert" aria-selected="false">הוספה</button><button type="button" role="tab" data-tab="formulas" aria-selected="false">נוסחאות</button><button type="button" role="tab" data-tab="data" aria-selected="false">נתונים</button><button type="button" role="tab" data-tab="layout" aria-selected="false">פריסה</button><button type="button" role="tab" data-tab="view" aria-selected="false">תצוגה</button></div>
<div class="xe-ribbon" id="xeRibbon">${ribbonHtml()}</div>
<div class="xe-fbar"><input id="xeRef" class="xe-ref" aria-label="כתובת התא" dir="ltr" spellcheck="false"><span class="xe-fx">fx</span><input id="xeFx" class="xe-fxin" aria-label="תוכן התא" dir="auto" spellcheck="false" autocomplete="off"></div>
<div class="xe-wrap" id="xeWrap" tabindex="0" aria-label="תאי הגיליון"><table class="xe-grid" id="xeGrid"></table><textarea class="xe-edit" id="xeEdit" hidden spellcheck="false" aria-label="עריכת תא"></textarea></div>
<div class="xe-bottom"><div class="xe-sheets" id="xeSheets"></div><span class="grow"></span><span class="xe-stat" id="xeStat"></span>
  <button type="button" class="xb" data-cmd="zout" aria-label="הקטנה">−</button><input type="range" id="xeZoom" min="50" max="200" step="10" value="100" aria-label="זום"><button type="button" class="xb" data-cmd="zin" aria-label="הגדלה">+</button></div>
<div class="xe-find" id="xeFind" hidden><input id="xeFindIn" placeholder="חיפוש בגיליון" dir="auto" aria-label="חיפוש"><button type="button" class="xb" id="xeFindNext" aria-label="הבא">▼</button><button type="button" class="xb" id="xeFindX" aria-label="סגירה">×</button></div>
<div class="xe-tip" id="xeTip" hidden></div><div class="xe-pop" id="xePop" hidden></div><div class="xe-ac" id="xeAc" hidden></div>
<div id="xePrint"></div>
<div class="xe-dlg" id="xeDlg" hidden><div class="xe-dlg-in" role="dialog" aria-modal="true"></div></div>`;}
const CSS=`
#xed{--xn:var(--navy,#16213A);--xm:var(--marker,#FFD43B);--xg:#217346;--xl:var(--line,#D4DBE5);--xt:var(--ink,#16213A);--xmu:var(--muted,#5D6982);
  position:fixed;inset:0;z-index:900;display:flex;flex-direction:column;background:#fff;color:var(--xt);direction:rtl;font:14px/1.3 "SF-heebo","Heebo",system-ui,sans-serif;-webkit-user-select:none;user-select:none}
#xed button{font:inherit;color:inherit}#xed .grow{flex:1}
#xed .xe-top{display:flex;align-items:center;gap:8px;padding:7px 12px;background:var(--xn);color:#E4EAF4;min-height:48px}
#xed .xe-brand{display:flex;align-items:center;gap:7px;white-space:nowrap}
#xed .xe-brand b{font-size:17px;color:#fff;background:linear-gradient(transparent 58%,rgba(255,212,59,.55) 58%);padding:0 2px}
#xed .xe-mark{width:24px;height:24px;border-radius:5px;background:var(--xg);color:#fff;display:grid;place-items:center;font:700 13px Arial,sans-serif}
#xed .xe-sub{color:rgba(255,255,255,.8);font-size:13px}
#xed .xe-namebox{direction:ltr;display:flex;align-items:center;max-width:340px;min-width:90px;flex:0 1 340px;background:rgba(255,255,255,.08);border:1px solid rgba(255,255,255,.14);border-radius:7px;padding:0 8px;margin-inline-start:10px}
#xed .xe-name{flex:1;min-width:0;background:none;border:0;color:#fff;font:inherit;padding:6px 0;outline:none}
#xed .xe-namebox:focus-within{border-color:var(--xm)}#xed .xe-ext{color:#9AA7BE;font-size:12px}
#xed .xe-state{font-size:12px;color:#9AA7BE;white-space:nowrap}#xed .xe-state.dirty{color:var(--xm)}
#xed .xe-tb{border:1px solid rgba(255,255,255,.22);background:rgba(255,255,255,.06);color:#fff;border-radius:8px;padding:7px 13px;cursor:pointer;white-space:nowrap}
#xed .xe-tb:hover{background:rgba(255,255,255,.14)}#xed .xe-tb.pri{background:var(--xm);border-color:var(--xm);color:var(--xn);font-weight:700}
#xed .xe-x{width:34px;height:34px;border-radius:8px;border:0;background:none;color:#C9D2E1;font-size:22px;cursor:pointer}#xed .xe-x:hover{background:rgba(255,255,255,.12);color:#fff}
#xed .xe-tabs{display:flex;gap:2px;padding:0 10px;background:var(--xn)}
#xed .xe-tabs button{border:0;background:none;color:#C9D2E1;padding:7px 14px 8px;border-radius:8px 8px 0 0;cursor:pointer;position:relative}
#xed .xe-tabs button[aria-selected=true]{background:#F7F8FB;color:var(--xn);font-weight:600}
#xed .xe-tabs button[aria-selected=true]::after{content:"";position:absolute;inset-inline:12px;bottom:3px;height:3px;border-radius:2px;background:var(--xm)}
#xed .xe-ribbon{background:#F7F8FB;border-bottom:1px solid var(--xl);overflow-x:auto;overflow-y:hidden;scrollbar-width:thin}
#xed .xpanel{display:flex;align-items:stretch;min-height:86px;padding:6px 6px 2px;width:max-content}#xed .xpanel[hidden]{display:none}
#xed .xg{display:flex;flex-direction:column;padding:0 8px;border-inline-start:1px solid #E1E6EE}#xed .xg:first-child{border-inline-start:0}
#xed .xg-b{flex:1;display:flex;align-items:center;gap:3px}#xed .xg-b:has(.row){flex-direction:column;align-items:stretch;justify-content:center;gap:4px}
#xed .xg-l{font-size:11px;color:var(--xmu);text-align:center;padding:2px 0 3px;white-space:nowrap}
#xed .xg .row{display:flex;align-items:center;gap:2px}#xed .xg .col{display:flex;flex-direction:column;gap:1px}
#xed .xb{min-width:30px;height:30px;border:1px solid transparent;border-radius:6px;background:none;cursor:pointer;display:inline-grid;place-items:center;padding:0 4px;position:relative}
#xed .xb svg{width:19px;height:19px}#xed .xb:hover{background:#E8ECF3}
#xed .xb[aria-pressed=true]{background:#FFF3C4;border-color:#F2D46B}#xed .xb:disabled{opacity:.35;cursor:default}
#xed .xb.big{flex-direction:column;height:auto;min-height:60px;min-width:52px;gap:3px;padding:4px 6px;font-size:12px;display:inline-flex;align-items:center;justify-content:center}
#xed .xb.big svg{width:24px;height:24px}#xed .xb.txt{font-size:12px;padding:0 8px}
#xed .xb .gl{font:700 16px/1 Georgia,serif}#xed .xb .gl.a{font:600 16px/1 Arial,sans-serif;margin-top:-4px}#xed .xb .gl.sm{font:700 12px/1 Arial,sans-serif}
#xed .xb .cbar{position:absolute;inset-inline:6px;bottom:4px;height:4px;border-radius:1px;background:#C00000}#xed .xb .cbar[data-bar=fill]{background:#FFFF00}
#xed .xsplit{display:inline-flex}#xed .xsplit .xb:first-child{border-start-end-radius:0;border-end-end-radius:0;min-width:28px}
#xed .xsplit .xb:last-child{min-width:16px;padding:0}#xed .xsplit .xb:last-child svg{width:12px;height:12px}
#xed .xsel{height:28px;border:1px solid #CBD3DF;border-radius:6px;background:#fff;font:inherit;font-size:13px;padding:0 6px;color:var(--xt)}
#xed .xsel.font{width:140px}#xed .xsel.size{width:52px;direction:ltr;text-align:center}#xed .xsel.fmt{width:150px}
#xed .zv{min-width:44px;text-align:center;font-size:13px}
#xed .xe-fbar{display:flex;align-items:center;gap:6px;padding:4px 8px;border-bottom:1px solid var(--xl);background:#fff}
#xed .xe-ref{width:90px;height:26px;border:1px solid #CBD3DF;border-radius:5px;padding:0 6px;font:13px Consolas,monospace;text-align:center}
#xed .xe-fx{font:italic 600 14px Georgia,serif;color:var(--xmu);padding:0 4px;border-inline:1px solid #E1E6EE}
#xed .xe-fxin{flex:1;height:26px;border:1px solid transparent;border-radius:5px;padding:0 6px;font:14px Arial,"Heebo",sans-serif;outline:none;-webkit-user-select:text;user-select:text}
#xed .xe-fxin:focus{border-color:var(--xg)}
#xed .xe-wrap{flex:1;overflow:auto;position:relative;outline:none;background:#fff;overscroll-behavior:contain}
#xed .xe-pics{position:absolute;overflow:hidden;pointer-events:none;z-index:6}
#xed .xe-pics img{position:absolute;max-width:none}
#xed .xe-chart{position:absolute;pointer-events:auto;cursor:pointer;user-select:none;touch-action:none}
#xed .xe-chart>svg{display:block}
#xed .xe-chart.on{cursor:move;outline:2px solid #217346;outline-offset:1px}
#xed .xe-ch-bar{position:absolute;top:6px;inset-inline-end:6px;display:flex;gap:6px}
#xed .xe-ch-bar button{font:inherit;font-size:12.5px;border:1px solid #CBD3DF;background:#fff;border-radius:7px;padding:4px 10px;cursor:pointer;box-shadow:0 2px 6px rgba(0,0,0,.12)}
#xed .xe-ch-bar button:hover{background:#E8F3EC;border-color:#217346}
#xed .xe-ch-bar button[data-chact=del]:hover{background:#FDECEC;border-color:#C42B1C;color:#C42B1C}
#xed .xe-ch-rs{position:absolute;bottom:-6px;width:12px;height:12px;background:#fff;border:2px solid #217346;border-radius:3px;cursor:nwse-resize}
#xed .xe-dlg-in.xch{width:min(760px,96vw)}
#xed .xch-types{display:flex;gap:6px;flex-wrap:wrap;margin-bottom:12px}
#xed .xch-ty{display:flex;flex-direction:column;align-items:center;gap:3px;min-width:74px;padding:7px 6px;border:1px solid #CBD3DF;border-radius:10px;background:#fff;font:inherit;font-size:12.5px;cursor:pointer;color:#16213A}
#xed .xch-ty svg{width:24px;height:24px}
#xed .xch-ty[aria-checked=true]{border-color:#217346;background:#E8F3EC;box-shadow:inset 0 0 0 1px #217346}
#xed .xch-body{display:grid;grid-template-columns:minmax(0,1fr) 250px;gap:14px;align-items:start}
#xed .xch-prev{border-radius:8px;overflow:hidden;background:#F5F7FA;min-height:150px}
#xed .xch-prev svg{display:block;width:100%;height:auto}
#xed .xch-opts{display:flex;flex-direction:column;gap:7px;font-size:13px}
#xed .xch-opts .fl{display:flex;flex-direction:column;gap:3px;color:#5D6982}
#xed .xch-opts input:not([type]),#xed .xch-opts input[dir],#xed .xch-opts select{height:32px;border:1px solid #CBD3DF;border-radius:8px;padding:0 9px;font:inherit;color:#16213A;background:#fff}
#xed .xch-opts .ck{display:flex;align-items:center;gap:6px;cursor:pointer}
#xed .xch-ser{display:flex;flex-direction:column;gap:4px;max-height:150px;overflow:auto;border-top:1px solid #EDF0F4;padding-top:6px}
#xed .xch-ser .t{color:#5D6982;font-size:12px}#xed .xch-ser .t.warn{color:#C42B1C}
#xed .xch-ser .sw{width:11px;height:11px;border-radius:2px;flex:none}
@media (max-width:640px){#xed .xch-body{grid-template-columns:1fr}}
@media print{#xed .xe-pics{display:none}}
#xed .xe-grid{border-collapse:collapse;table-layout:fixed;font:11pt Arial,sans-serif;color:#000;width:max-content}
#xed .xe-grid td{height:20px;padding:0 3px;border:1px solid #E1E5EA;white-space:nowrap;overflow:visible;vertical-align:bottom;position:relative;cursor:cell;line-height:1.2}
#xed .xe-grid.nogrid td{border-color:transparent}
#xed .xe-grid td>div{overflow:visible;white-space:nowrap}
#xed .xe-grid td.w>div{white-space:pre-wrap;overflow-wrap:anywhere;overflow:hidden}
#xed .xe-grid td.v{background:#fff}
#xed .xe-grid th{position:sticky;background:#F3F5F8;color:#5D6982;font:11px Arial,sans-serif;border:1px solid #D9DEE6;z-index:2;cursor:default;padding:0}
#xed .xe-grid thead th{top:0;height:22px}#xed .xe-grid tbody th{inset-inline-start:0;min-width:44px;text-align:center}
#xed .xe-grid thead th.corner{inset-inline-start:0;z-index:3}
#xed .xe-grid th.on{background:#CFE3D6;color:#0E4A26;font-weight:700}#xed .xe-grid th[data-col].on{box-shadow:inset 0 -3px 0 #217346}
#xed .xe-grid th .rz{position:absolute;top:0;bottom:0;inset-inline-end:-3px;width:6px;cursor:col-resize;z-index:4}
#xed .xe-grid td.xin{box-shadow:inset 0 0 0 9999px rgba(40,40,40,.17)}
#xed .xe-grid td.et::after,#xed .xe-grid td.eb::after,#xed .xe-grid td.es::after,#xed .xe-grid td.ee::after{content:"";position:absolute;inset:-1px;pointer-events:none;z-index:2;border:0 solid #217346}
#xed .xe-grid td.et::after{border-top-width:2px}#xed .xe-grid td.eb::after{border-bottom-width:2px}#xed .xe-grid td.es::after{border-inline-start-width:2px}#xed .xe-grid td.ee::after{border-inline-end-width:2px}
#xed .xe-grid td.xact{outline:2px solid var(--xg);outline-offset:-2px;z-index:1}
#xed .xe-grid tr.sp td,#xed .xe-grid td.xsp{border:0;padding:0;height:auto}
#xed .xe-edit{position:absolute;z-index:5;margin:0;border:2px solid var(--xg);padding:1px 3px;font:11pt Arial,sans-serif;resize:none;overflow:hidden;background:#fff;box-sizing:border-box;outline:none;-webkit-user-select:text;user-select:text;white-space:pre}
#xed .xe-bottom{display:flex;align-items:center;gap:10px;padding:2px 8px;background:#F7F8FB;border-top:1px solid var(--xl);min-height:32px;font-size:12px;color:var(--xmu)}
#xed .xe-sheets{display:flex;gap:2px;overflow-x:auto;max-width:60vw}
#xed .xe-sheets button{border:1px solid transparent;border-radius:0 0 6px 6px;background:none;padding:4px 12px;cursor:pointer;white-space:nowrap;font-size:13px}
#xed .xe-sheets button.on{background:#fff;border-color:var(--xl);border-top-color:#fff;color:var(--xg);font-weight:700;box-shadow:inset 0 -2px 0 var(--xg)}
#xed .xe-sheets .add{font-size:16px;padding:2px 10px}
#xed .xe-stat{white-space:nowrap}
#xed .xe-bottom input[type=range]{width:100px;accent-color:var(--xg)}
#xed .xe-find{position:absolute;top:150px;inset-inline-start:24px;z-index:20;background:#fff;border:1px solid var(--xl);border-radius:10px;box-shadow:0 12px 30px -10px rgba(22,33,58,.35);padding:6px;display:flex;gap:4px}
#xed .xe-find[hidden]{display:none}#xed .xe-find input{width:220px;height:30px;border:1px solid #CBD3DF;border-radius:6px;padding:0 8px;font:inherit}
#xed .xe-pop{position:fixed;z-index:30;max-height:calc(100vh - 16px);overflow:auto;box-sizing:border-box;background:#fff;border:1px solid var(--xl);border-radius:10px;box-shadow:0 14px 34px -12px rgba(22,33,58,.4);padding:8px;max-width:340px}
#xed .xe-pop[hidden]{display:none}#xed .xe-pop .fnpop{display:flex;flex-direction:column;gap:1px;min-width:250px;max-height:min(420px,58vh);overflow:auto}#xed .xe-pop .mi.fn{display:flex;flex-direction:column;align-items:flex-start;gap:0;padding:5px 9px}#xed .xe-pop .mi.fn small{color:var(--xmu);font-size:11.5px}#xed .xe-pop .fnq{width:100%;box-sizing:border-box;height:32px;border:1px solid var(--xl);border-radius:7px;padding:0 9px;font:inherit;margin-bottom:6px}#xed .xe-pop .fnl{max-height:46vh;overflow:auto;display:flex;flex-direction:column;gap:1px}#xed .xe-pop .mi.fn[hidden]{display:none}#xed .xe-pop h4{margin:2px 2px 6px;font-size:12px;color:var(--xmu);font-weight:600}
#xed .xe-pop .pal{display:grid;grid-template-columns:repeat(10,22px);gap:4px}
#xed .xe-pop .pal button{width:22px;height:22px;border-radius:4px;border:1px solid rgba(0,0,0,.15);cursor:pointer;padding:0}
#xed .xe-pop .mi{display:flex;align-items:center;gap:8px;width:100%;border:0;background:none;padding:7px 10px;border-radius:7px;cursor:pointer;text-align:start;white-space:nowrap}
#xed .xe-pop .mi:hover,#xed .xe-pop .mi.on{background:#EEF2F8}#xed .xe-pop .sep{height:1px;background:var(--xl);margin:5px 0}
#xed .xe-dlg{position:absolute;inset:0;z-index:40;background:rgba(22,33,58,.35);display:grid;place-items:center}#xed .xe-dlg[hidden]{display:none}
#xed .xe-dlg-in{background:#fff;border-radius:14px;padding:18px 20px;width:min(420px,92vw);box-shadow:0 24px 60px -20px rgba(0,0,0,.45)}
#xed .xe-dlg-in h3{margin:0 0 10px;font-size:17px}#xed .xe-dlg-in p{color:var(--xmu);font-size:13px;line-height:1.5;margin:4px 0 0}
#xed .xe-dlg-in .acts{display:flex;gap:8px;justify-content:flex-end;margin-top:16px}
#xed .xe-dlg-in .acts button{border-radius:8px;padding:8px 16px;border:1px solid var(--xl);background:#fff;cursor:pointer}
#xed .xe-dlg-in .acts .pri{background:var(--xn);color:#fff;border-color:var(--xn)}#xed .xe-dlg-in .acts .warn{background:#C0392B;color:#fff;border-color:#C0392B}
#xed .xg-b:has(> .num){flex-direction:column;align-items:stretch;justify-content:center}
#xed .num{display:flex;align-items:center;gap:5px;font-size:12px;color:var(--xmu)}#xed .num input{width:56px;height:26px;border:1px solid #CBD3DF;border-radius:6px;padding:0 5px;font:inherit;color:var(--xt)}
#xed .xe-grid td.pbc{border-inline-end:1.5px dashed #2E58CC!important}#xed .xe-grid td.pbr{border-bottom:1.5px dashed #2E58CC!important}
#xed .xe-grid td.fz{background-color:#fff}#xed .xe-grid tr.fzr td,#xed .xe-grid tr.fzr th{background-color:#fff}
#xed .xe-grid tr.fzr th{background:#F3F5F8}#xed .xe-grid td.fzl{box-shadow:inset -1px 0 0 #8E9AB3}#xed .xe-grid tr.fzlast td{border-bottom:1.5px solid #8E9AB3}
#xed .xe-grid td.fzedge{border-inline-end:1.5px solid #8E9AB3}
#xed #xePrint{display:none}
@media print{html>body>*:not(#xed){display:none!important}html>body>#xed{position:static!important;display:block!important;background:#fff!important;inset:auto!important}#xed>*:not(#xePrint){display:none!important}#xed #xePrint{display:block!important}
  #xePrint table{border-collapse:collapse;table-layout:fixed;font:11pt Arial,sans-serif;color:#000}#xePrint td{padding:0 3px;white-space:nowrap;overflow:hidden;vertical-align:bottom;line-height:1.2}
  #xePrint td.w{white-space:pre-wrap}#xePrint.pg td{border:1px solid #BFBFBF}#xePrint td>div{overflow:hidden}}
#xed .xfh{position:absolute;width:8px;height:8px;background:var(--xg);border:1.5px solid #fff;bottom:-5px;inset-inline-end:-5px;z-index:6;cursor:crosshair;box-sizing:border-box}
#xed .xe-ac{position:fixed;z-index:35;background:#fff;border:1px solid var(--xl);border-radius:8px;box-shadow:0 10px 26px -10px rgba(22,33,58,.4);padding:4px;min-width:220px}
#xed .xe-ac[hidden]{display:none}#xed .xe-ac button{display:flex;gap:10px;align-items:center;width:100%;border:0;background:none;padding:5px 8px;border-radius:6px;cursor:pointer;text-align:start}
#xed .xe-ac button.on,#xed .xe-ac button:hover{background:#E6F2EA}#xed .xe-ac b{font:600 12px Consolas,monospace;color:var(--xg)}#xed .xe-ac small{color:var(--xmu);font-size:12px}
#xed .xe-grid td.hasf{padding-inline-end:20px}
#xed .xfb{position:absolute;inset-inline-end:2px;top:50%;transform:translateY(-50%);width:16px;height:16px;padding:0;border:1px solid #B9C2D0;border-radius:3px;background:#fff;color:#3E4A63;cursor:pointer;display:grid;place-items:center;z-index:2}
#xed .xfb svg{width:12px;height:12px}#xed .xfb.on{background:#D7E6DC;border-color:var(--xg);color:var(--xg)}#xed .xfb:hover{background:#EEF2F8}
#xed .xdd{position:absolute;top:-1px;bottom:-1px;inset-inline-start:100%;width:18px;padding:0;border:1px solid #9AA6B8;background:#F3F5F8;color:#3E4A63;cursor:pointer;z-index:7;display:grid;place-items:center}
#xed .xdd svg{width:12px;height:12px}#xed .xdd:hover{background:#E4E8EF}
#xed .xe-tip{position:absolute;z-index:8;background:#FFFDE7;border:1px solid #D6C96A;border-radius:4px;padding:5px 8px;font-size:12px;max-width:240px;box-shadow:0 4px 12px -6px rgba(0,0,0,.35);pointer-events:none}
#xed .xe-tip[hidden]{display:none}#xed .xe-tip b{display:block;margin-bottom:2px}
#xed .xe-grid th.hb{box-shadow:inset 3px 0 0 -1px #2E58CC}#xed .xe-grid tbody th.hb{box-shadow:inset 0 3px 0 -1px #2E58CC}#xed .xe-grid th.fr{color:#2E58CC;font-weight:700}
#xed .xe-grid th .rzr{position:absolute;inset-inline:0;bottom:-3px;height:6px;cursor:row-resize;z-index:4}
#xed .xe-pop.fpop{width:280px;max-width:92vw}#xed .fsr{width:100%;box-sizing:border-box;height:30px;border:1px solid #CBD3DF;border-radius:6px;padding:0 8px;font:inherit;margin:2px 0 6px}
#xed .fls{max-height:240px;overflow:auto;border:1px solid var(--xl);border-radius:6px;padding:4px 6px;margin-bottom:4px}
#xed .fls label{display:flex;align-items:center;gap:7px;padding:3px 2px;font-size:13px;cursor:pointer;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}#xed .fls label[hidden]{display:none}
#xed .fls label.all{font-weight:600;border-bottom:1px solid #EEF1F5;margin-bottom:2px}
#xed .facts{display:flex;gap:6px;justify-content:flex-end;margin-top:6px}#xed .facts .xe-tb.sm{padding:5px 14px;border-radius:7px;border:1px solid var(--xl);background:#fff;cursor:pointer;color:var(--xt)}#xed .facts .pri{background:var(--xn);color:#fff;border-color:var(--xn)}
#xed .xe-dlg-in{max-height:88vh;overflow:auto;box-sizing:border-box}
#xed .xe-dlg-in .fl{display:flex;flex-direction:column;gap:4px;font-size:12.5px;color:var(--xmu);margin:8px 0 0}#xed .xe-dlg-in .fl[hidden],#xed .xe-dlg-in [hidden]{display:none!important}
#xed .xe-dlg-in .ck{display:flex;align-items:center;gap:7px;font-size:13px;margin:10px 0 0}
#xed .cfbars{display:flex;gap:6px;flex-wrap:wrap;margin:0 2px 6px}#xed .cfbars button{width:34px;height:24px;padding:3px;border:1px solid var(--xl);border-radius:5px;background:#fff;cursor:pointer}#xed .cfbars button:hover{border-color:var(--xg)}
#xed .cfbars i{display:block;width:100%;height:100%;border-radius:2px}
#xed .cfl{max-height:50vh;overflow:auto}#xed .cfr{display:flex;align-items:center;gap:8px;padding:6px 0;border-bottom:1px solid #EEF1F5;font-size:13px}#xed .cfr small{color:var(--xmu);margin-inline-start:auto}
#xed .cfr .sw{width:26px;height:18px;border:1px solid #CBD3DF;border-radius:3px;display:grid;place-items:center;font-style:normal;font-size:11px;flex:none}
#xed .dvl{max-height:260px;overflow:auto;min-width:140px}#xed .dvl .mi.on{background:#D7E6DC;font-weight:600}
#xed .xe-load{position:absolute;inset:0;display:grid;place-items:center;color:var(--xmu);font-size:15px;background:#fff;z-index:6}
@media (max-width:760px){#xed .xe-sub,#xed .xe-state,#xed .xg-l{display:none}#xed .xe-tb{padding:6px 9px;font-size:13px}#xed #xeDesk{display:none}}
#xed .xb{color:#0F1A30}#xed .xg-l{color:#3E4A63!important;font-weight:500}#xed .xb:disabled{opacity:.45}@media (forced-colors:active){#xed .xb svg{forced-color-adjust:auto}}`;

/* ------------------------------------------------------------ runtime */
let X=null;
const q=id=>X.root.querySelector('#'+id);
const cur=()=>X.st.sheets[X.si];
const colPx=(sh,c)=>{const ci=sh.cols.get(c);if(ci&&ci.hidden)return 0;const w=ci&&ci.w!=null?ci.w:sh.defW;return Math.max(4,Math.round(w*7+5));};
const rowPx=(sh,r)=>{const ri=sh.rows.get(r);if(ri&&ri.hidden)return 0;const h=ri&&ri.ht?ri.ht:sh.defH;return Math.max(4,Math.round(h*4/3));};
function geo(sh){
  const g=sh.g||(sh.g={});
  g.rows=Math.min(1048576,Math.max(g.rows||0,sh.maxR+40,60));g.cols=Math.min(16384,Math.max(g.cols||0,sh.maxC+6,26));
  const top=new Float64Array(g.rows+1);for(let r=0;r<g.rows;r++)top[r+1]=top[r]+rowPx(sh,r);g.top=top;
  g.cw=[];for(let c=0;c<g.cols;c++)g.cw.push(colPx(sh,c));return g;
}
const cellAt=(sh,r,c)=>sh.cells.get(key(r,c));
const valueOf=(si,r,c)=>{const v=X.calc.value(si,r,c);return v;};
function display(si,cell,r,c){
  if(!cell)return{t:'',num:false};
  if(cell.f&&X.st.sheets[si].formulas)return{t:'='+cell.f,num:false};
  let v=cell.f&&!cell.array?valueOf(si,r,c):(cell.t==='e'?ERR(cell.v):cell.v);
  if(v===null||v===undefined)return{t:'',num:false};
  if(isErr(v))return{t:v.e,num:false,err:true};
  if(typeof v==='boolean')return{t:v?'TRUE':'FALSE',num:false,bool:true};
  const d=descOf(X.st.st,cell.s);
  if(typeof v==='number'){let t=fmtValue(v,d.fmt==='@'?'General':d.fmt);return{t:String(t),num:true};}
  return{t:String(v),num:false};
}
const BSTY={thin:'1px solid',medium:'2px solid',thick:'3px solid',dashed:'1px dashed',dotted:'1px dotted',double:'3px double',hair:'1px dotted',mediumDashed:'2px dashed',dashDot:'1px dashed',mediumDashDot:'2px dashed',dashDotDot:'1px dotted',mediumDashDotDot:'2px dotted',slantDashDot:'2px dashed'};
function cssOf(s){
  const st=X.st.st;const c=st.css||(st.css=new Map());if(c.has(s))return c.get(s);
  const d=descOf(st,s),f=d.font;let td='';
  // 6.8: only letters, digits, spaces and hyphens of the font name go into the page (a crafted workbook could put HTML there)
  td+=`font-family:'${String(f.name).replace(/[^\w \-֐-׿]/g,'')}',Arial,sans-serif;font-size:${f.sz}pt;`;if(f.b)td+='font-weight:700;';if(f.i)td+='font-style:italic;';
  const dec=[f.u&&'underline',f.strike&&'line-through'].filter(Boolean);if(dec.length)td+=`text-decoration:${dec.join(' ')}${f.u==='double'?' double':''};`;
  if(f.color&&f.color!=='000000')td+=`color:#${f.color};`;if(d.bg)td+=`background:#${d.bg};`;
  // Excel draws "left" and "right" borders mirrored in a right-to-left sheet
  for(const [side,cssSide] of [['top','top'],['bottom','bottom'],['left','inline-start'],['right','inline-end']]){const b=d.bd[side];if(b)td+=`border-${cssSide}:${BSTY[b.style]||'1px solid'} #${b.color};`;}
  td+=`vertical-align:${d.v==='top'?'top':d.v==='center'?'middle':'bottom'};`;
  const o={td,h:d.h,wrap:d.wrap||d.h==='justify',indent:d.indent,bg:!!d.bg};c.set(s,o);return o;
}
const escH=s=>String(s).replace(/[&<>]/g,m=>({'&':'&amp;','<':'&lt;','>':'&gt;'})[m]);
// the HTML for rows ra..rb; o: {lead, headH, left, fc, fr, brk, print}
function rowsHtml(sh,g,ra,rb,vis,o){
  let h='';const covered=new Map();
  for(const m of sh.merges)if(m.r2>=ra&&m.r1<=rb){const a=Math.max(m.r1,ra);for(let r=a;r<=Math.min(m.r2,rb);r++)for(let c=m.c1;c<=m.c2;c++)covered.set(key(r,c),r===a&&c===m.c1?m:true);}
  const lastVisFz=o.fc?vis.filter(c=>c<o.fc).pop():-1;
  for(let r=ra;r<=rb;r++){
    const rh=g.top[r+1]-g.top[r];if(!rh)continue;const fzr=r<o.fr;
    const tops=fzr?`position:sticky;top:${o.headH+g.top[r]}px;z-index:2;`:'';
    h+=`<tr style="height:${rh}px"${fzr?` class="fzr${r===o.fr-1?' fzlast':''}"`:''}>`;
    if(o.lead){const hb=r>0&&!rowPx(sh,r-1),fl=o.F&&o.F.cols.size&&r>o.F.r1&&r<=o.F.r2;
      h+=`<th data-row="${r}"${hb||fl?` class="${hb?'hb':''}${fl?' fr':''}"`:''}${fzr?` style="${tops}z-index:4"`:''}>${r+1}<i class="rzr" data-rzr="${r}"></i></th>`;}
    for(const c of vis){if(c===o.spA)h+=`<td class="xsp"></td>`;/* 6.10.13: מרווח עמודות שלא צוירו */
      const cv=covered.get(key(r,c));if(cv===true)continue;
      let span='',mr=r,mc=c,lastC=c;
      if(cv){mr=cv.r1;mc=cv.c1;lastC=cv.c2;let rs=0;for(let x=Math.max(cv.r1,ra);x<=Math.min(cv.r2,rb);x++)if(rowPx(sh,x))rs++;const cs=vis.filter(x=>x>=cv.c1&&x<=cv.c2).length;span=`${rs>1?` rowspan="${rs}"`:''}${cs>1?` colspan="${cs}"`:''}`;}
      const cls=[];let st='';
      if(c<o.fc){cls.push('fz');st+=`position:sticky;inset-inline-start:${o.lead+o.left.get(c)}px;z-index:${fzr?3:1};`;if(c===lastVisFz)cls.push('fzedge');if(fzr)st+=`top:${o.headH+g.top[r]}px;`;}
      else if(fzr)st+=tops;
      if(o.brk){if(o.brk.cols.has(lastC))cls.push('pbc');if(o.brk.rows.has(cv?Math.min(cv.r2,rb):r))cls.push('pbr');}
      const da=o.print?'':` data-r="${r}" data-c="${c}"${cv?` data-mr="${mr}" data-mc="${mc}"`:''}`;
      const cell=cellAt(sh,mr,mc);
      const fb=o.F&&!o.print&&r===o.F.r1&&c>=o.F.c1&&c<=o.F.c2?`<button type="button" class="xfb${o.F.cols.has(c-o.F.c1)?' on':''}" data-fc="${c}" tabindex="-1" title="סינון ומיון" aria-label="סינון ומיון">${ic(o.F.cols.has(c-o.F.c1)?'funnel':'caret')}</button>`:'';
      if(fb)cls.push('hasf');
      const cfc=o.cf?cfCss(sh,X.st.sheets.indexOf(sh),mr,mc):'';
      if(!cell){h+=`<td${da}${span}${cls.length?` class="${cls.join(' ')}"`:''}${st||cfc?` style="${st}${cfc}"`:''}>${fb}</td>`;continue;}
      const ds=display(X.st.sheets.indexOf(sh),cell,mr,mc),css=cssOf(cell.s);
      const al=css.h&&css.h!=='general'?({left:'left',right:'right',center:'center',centerContinuous:'center',fill:'start',justify:'justify',distributed:'center'}[css.h]||'start'):(ds.num?(sh.rtl?'left':'right'):ds.bool||ds.err?'center':'start');
      const pad=css.indent?`padding-inline-start:${css.indent*9}px;`:'';
      if(ds.t||css.bg)cls.push('v');if(css.wrap)cls.push('w');
      if(cfc&&!cls.includes('v'))cls.push('v');
      h+=`<td${da}${span}${cls.length?` class="${cls.join(' ')}"`:''} style="${css.td}${st}${cfc}"><div dir="${ds.num?'ltr':'auto'}" style="text-align:${al};${pad}">${escH(ds.t)}</div>${fb}</td>`;
    }
    if(o.spB)h+='<td class="xsp"></td>';h+='</tr>';
  }
  return h;
}
const PAPER={1:['Letter',8.5,11],5:['Legal',8.5,14],8:['A3',11.69,16.54],9:['A4',8.27,11.69],11:['A5',5.83,8.27]};
/* 6.10.14: בלי אזור הדפסה מוגדר: עד התא האחרון שמודפס בו משהו (ערך, נוסחה, רקע, גבול, תמונה או תרשים), ולא עד maxC (תא ריק ומעוצב ב-XFD בנה את כל הרוחב) */
const inkOf=sh=>{const m=new Map();return c=>{if(c.f||(c.v!==null&&c.v!==undefined&&c.v!==''))return true;let x=m.get(c.s);
  if(x===undefined){const d=descOf(X.st.st,c.s);x=!!d.bg||Object.values(d.bd||{}).some(Boolean);m.set(c.s,x);}return x;};};
function printArea(sh){if(sh.printArea)return sh.printArea;
  const k=X.hseq+'|'+X.hi+'|'+sh.cells.size;if(sh._pa&&sh._pa.k===k)return sh._pa.a;
  const ink=inkOf(sh);let r2=0,c2=0;
  for(const c of sh.cells.values())if((c.r>r2||c.c>c2)&&ink(c)){r2=Math.max(r2,c.r);c2=Math.max(c2,c.c);}
  for(const o of [...(sh.pics||[]),...(sh.charts||[])])if(o.to){r2=Math.max(r2,o.to.r|0);c2=Math.max(c2,o.to.c|0);}
  for(const m of sh.merges)if(m.r1<=r2&&m.c1<=c2){r2=Math.max(r2,m.r2);c2=Math.max(c2,m.c2);}
  const a={r1:0,c1:0,r2,c2};sh._pa={k,a};return a;}
function pageBreaks(sh){
  const g=geo(sh),p=sh.page;let [,w,h]=PAPER[p.paper]||PAPER[9];if(p.orient==='landscape')[w,h]=[h,w];
  const pw=(w-p.l-p.r)*96,ph=(h-p.t-p.b)*96;const A=printArea(sh);
  let tw=0;for(let c=A.c1;c<=A.c2;c++)tw+=c<g.cols?g.cw[c]:colPx(sh,c);const th=(A.r2+1<=g.rows?g.top[A.r2+1]:g.top[g.rows])-g.top[Math.min(A.r1,g.rows)];
  let scale=p.fit?Math.min(1,p.fw?pw/Math.max(1,tw):1,p.fh?ph/Math.max(1,th):1):(p.scale||100)/100;
  const ew=pw/scale,eh=ph/scale;const cols=new Set(),rows=new Set();
  let acc=0;for(let c=A.c1;c<=A.c2;c++){const x=colPx(sh,c);if(acc+x>ew&&acc>0){cols.add(c-1);acc=0;}acc+=x;}cols.add(A.c2);
  acc=0;for(let r=A.r1;r<=A.r2;r++){const x=rowPx(sh,r);if(acc+x>eh&&acc>0){rows.add(r-1);acc=0;}acc+=x;}rows.add(A.r2);
  return{cols,rows,scale,pages:cols.size*rows.size,w,h};
}
// like Excel: scrolling toward the end of the sheet keeps adding rows and columns (up to Excel's own 1,048,576 × 16,384)
function growOnScroll(w){
  const sh=cur(),g=sh&&sh.g;if(!g)return;
  if(w.scrollTop+w.clientHeight*1.5>=w.scrollHeight&&g.rows<1048576)g.rows=Math.min(1048576,g.rows+200);
  if(Math.abs(w.scrollLeft)+w.clientWidth*1.5>=w.scrollWidth&&g.cols<16384)g.cols=Math.min(16384,g.cols+12);
}
function render(){
  X.cfTick=(X.cfTick||0)+1;
  const sh=cur(),g=geo(sh),wrap=q('xeWrap'),z=X.zoom;
  const lead=sh.headings!==false?46:0,headH=lead?22:0;
  const fr=sh.freeze?Math.min(sh.freeze.r,g.rows):0,fc=sh.freeze?sh.freeze.c:0;
  const pos=wrap.scrollTop/z+g.top[fr];
  let lo=fr,hi=g.rows;while(lo<hi){const m=(lo+hi)>>1;if(g.top[m+1]<=pos)lo=m+1;else hi=m;}const r0=Math.max(fr,lo-8);
  let r1=r0;const vh=wrap.clientHeight/z;while(r1<g.rows&&g.top[r1]<pos+vh+200)r1++;r1=Math.min(g.rows-1,r1+8);
  X.win={r0,r1};
  /* 6.10.13: בגיליון רחב (תא ב-XFD) מציירים רק את העמודות שבתצוגה, ומרווח ריק במקום השאר, כמו בשורות */
  let wc0=0,wc1=g.cols-1,spA=0,spB=0;
  if(g.cols>256){const L=new Float64Array(g.cols+1);for(let c=0;c<g.cols;c++)L[c+1]=L[c]+g.cw[c];
    const fcc=Math.min(fc,g.cols),px=Math.abs(wrap.scrollLeft)/z+L[fcc],vw=wrap.clientWidth/z;
    wc0=fcc;while(wc0<g.cols-1&&L[wc0+1]<px-300)wc0++;wc1=wc0;while(wc1<g.cols-1&&L[wc1]<px+vw+300)wc1++;
    for(const m of sh.merges)if(m.c1<wc0&&m.c2>=wc0&&m.c1>=fcc)wc0=m.c1;
    spA=L[wc0]-L[fcc];spB=L[g.cols]-L[wc1+1];}
  const vis=[];for(let c=0;c<g.cols;c++){if(c>=fc&&c<wc0){c=wc0-1;continue;}if(c>wc1)break;if(g.cw[c]>4||!(sh.cols.get(c)||{}).hidden)vis.push(c);}
  const left=new Map();let acc=0;for(const c of vis){if(c>=fc)break;left.set(c,acc);acc+=g.cw[c];}
  const brk=sh.breaks?pageBreaks(sh):null;X.brk=brk;
  const o={lead,headH,left,fc,fr,brk,F:filterOf(sh),cf:cfRules(sh).length>0,spA:spA>0?vis.find(c=>c>=wc0)??-1:-1,spB:spB>0};
  const spN=(spA>0)+(spB>0),colSp=(w,t)=>`<${t==='col'?'col':t} style="width:${w}px"${t==='col'?'':' class="xsp"'}>${t==='col'?'':`</${t}>`}`;
  let h=`<colgroup>${lead?'<col style="width:46px">':''}${vis.map(c=>`${c===o.spA?colSp(spA,'col'):''}<col style="width:${g.cw[c]}px">`).join('')}${spB>0?colSp(spB,'col'):''}</colgroup>`;
  if(lead)h+=`<thead><tr><th class="corner" data-all="1"></th>${vis.map(c=>`${c===o.spA?colSp(spA,'th'):''}<th data-col="${c}"${c>0&&!colPx(sh,c-1)?' class="hb"':''}${c<fc?` style="inset-inline-start:${lead+left.get(c)}px;z-index:5"`:''}>${colName(c)}<i class="rz" data-rz="${c}"></i></th>`).join('')}${spB>0?colSp(spB,'th'):''}</tr></thead>`;
  h+='<tbody>';
  if(fr)h+=rowsHtml(sh,g,0,fr-1,vis,o);
  const gap=g.top[r0]-g.top[fr];if(gap>0)h+=`<tr class="sp"><td colspan="${vis.length+1+spN}" style="height:${gap}px"></td></tr>`;
  h+=rowsHtml(sh,g,r0,r1,vis,o);
  const rest=g.top[g.rows]-g.top[r1+1];if(rest>0)h+=`<tr class="sp"><td colspan="${vis.length+1+spN}" style="height:${rest}px"></td></tr>`;
  h+='</tbody>';
  const grid=q('xeGrid');grid.innerHTML=h;grid.style.direction=sh.rtl?'rtl':'ltr';
  // 6.6.3: the scrolling area takes the sheet's direction too: a left-to-right sheet opened scrolled to its far end, with column A off screen (on a phone, columns M-Q showed)
  {const d=sh.rtl?'rtl':'ltr';if(wrap.style.direction!==d){wrap.style.direction=d;wrap.scrollLeft=0;}}grid.classList.toggle('nogrid',!sh.grid);grid.style.zoom=z;
  paintSel();
  try{paintPics();}catch(e){console.warn(e);}
}
let rT=0;const renderSoon=()=>{cancelAnimationFrame(rT);rT=requestAnimationFrame(()=>{if(X)render();});};
function paintSel(){
  const s=X.sel,a=X.act;const grid=q('xeGrid');
  // every selected area: the current one and the ones added with Ctrl
  const all=[s,...(X.more||[])];const sh=cur();
  const multi=all.length>1||s.r2>s.r1||s.c2>s.c1;
  for(const td of grid.querySelectorAll('td[data-r]')){
    const r=+(td.dataset.mr??td.dataset.r),c=+(td.dataset.mc??td.dataset.c);
    const m=td.dataset.mr!==undefined||td.colSpan>1||td.rowSpan>1?mergeAt(sh,r,c):null;const r2=m?m.r2:r,c2=m?m.c2:c;
    // like Excel: the cells get a grey tint over their own colour, and each area gets a green frame
    let inA=false,et=false,eb=false,es=false,ee=false;
    for(const x of all){if(r2<x.r1||r>x.r2||c2<x.c1||c>x.c2)continue;inA=true;if(r<=x.r1)et=true;if(r2>=x.r2)eb=true;if(c<=x.c1)es=true;if(c2>=x.c2)ee=true;}
    const act=r===a.r&&c===a.c;
    td.classList.toggle('xin',inA&&!act);
    td.classList.toggle('xact',act);
    td.classList.toggle('et',inA&&multi&&et);td.classList.toggle('eb',inA&&multi&&eb);td.classList.toggle('es',inA&&multi&&es);td.classList.toggle('ee',inA&&multi&&ee);
  }
  for(const th of grid.querySelectorAll('th[data-col]')){const c=+th.dataset.col;th.classList.toggle('on',all.some(x=>c>=x.c1&&c<=x.c2));}
  for(const th of grid.querySelectorAll('th[data-row]')){const r=+th.dataset.row;th.classList.toggle('on',all.some(x=>r>=x.r1&&r<=x.r2));}
  placeHandle();placeDD();updateUI();
}
function tdOf(r,c){return q('xeGrid').querySelector(`td[data-r="${r}"][data-c="${c}"]`)||q('xeGrid').querySelector(`td[data-mr="${r}"][data-mc="${c}"]`);}
function mergeAt(sh,r,c){return sh.merges.find(m=>r>=m.r1&&r<=m.r2&&c>=m.c1&&c<=m.c2)||null;}
function select(r,c,extend){
  const sh=cur();r=Math.max(0,Math.min(1048575,r));c=Math.max(0,Math.min(16383,c));
  const g=sh.g;if(g&&(r>=g.rows-5||c>=g.cols-3)){g.rows=Math.max(g.rows,r+40);g.cols=Math.max(g.cols,c+6);}
  if(extend){const a=X.anchor||X.act;X.sel={r1:Math.min(a.r,r),c1:Math.min(a.c,c),r2:Math.max(a.r,r),c2:Math.max(a.c,c)};X.cursor={r,c};}
  else{if(!X.keepMore)X.more=[];const m=mergeAt(sh,r,c);if(m){r=m.r1;c=m.c1;X.sel={...m};}else X.sel={r1:r,c1:c,r2:r,c2:c};X.act={r,c};X.anchor={r,c};X.cursor={r,c};}
  // a selection always covers whole merged blocks
  for(let i=0;i<3;i++)for(const m of sh.merges)if(m.r2>=X.sel.r1&&m.r1<=X.sel.r2&&m.c2>=X.sel.c1&&m.c1<=X.sel.c2){X.sel.r1=Math.min(X.sel.r1,m.r1);X.sel.c1=Math.min(X.sel.c1,m.c1);X.sel.r2=Math.max(X.sel.r2,m.r2);X.sel.c2=Math.max(X.sel.c2,m.c2);}
  scrollToCell(X.cursor.r,X.cursor.c);paintSel();
}
function scrollToCell(r,c){
  const sh=cur(),g=geo(sh),wrap=q('xeWrap'),z=X.zoom;
  const fr=sh.freeze?sh.freeze.r:0,fc=sh.freeze?sh.freeze.c:0;
  const head=((sh.headings!==false?22:0)+g.top[Math.min(fr,g.rows)])*z;
  if(r>=fr){const y=(g.top[r]-g.top[Math.min(fr,g.rows)])*z,h=(g.top[r+1]-g.top[r])*z;
    if(y<wrap.scrollTop)wrap.scrollTop=y;else if(y+h+head>wrap.scrollTop+wrap.clientHeight)wrap.scrollTop=y+h+head-wrap.clientHeight+4;}
  render();let td=c>=fc?tdOf(r,c):null;
  /* 6.10.13: עמודה רחוקה שלא צוירה: גוללים אליה לפי הרוחבים ומציירים שוב */
  if(!td&&c>=fc&&c<g.cols&&g.cols>256){let x=0;for(let i=fc;i<c;i++)x+=g.cw[i];wrap.scrollLeft=(sh.rtl?-x:x)*z;render();td=tdOf(r,c);}
  if(td){const tr=td.getBoundingClientRect(),wr=wrap.getBoundingClientRect();
    let lead=(sh.headings!==false?46:0)*z;for(let x=0;x<fc;x++)lead+=colPx(sh,x)*z;
    if(sh.rtl){if(tr.right>wr.right-lead)wrap.scrollLeft+=tr.right-(wr.right-lead);else if(tr.left<wr.left)wrap.scrollLeft-=wr.left-tr.left+(wrap.offsetWidth-wrap.clientWidth);}
    else{if(tr.left<wr.left+lead)wrap.scrollLeft-=wr.left+lead-tr.left;else if(tr.right>wr.right)wrap.scrollLeft+=tr.right-wr.right+(wrap.offsetWidth-wrap.clientWidth);}}
}

/* ---------- history ---------- */
const cloneCell=c=>{const n={...c};delete n.ast;return n;};
/* 6.10.11: טווח של נוסחת מערך (ref) זז יחד עם התא הראשי שלו; אם הוא לא מתחיל בתא (נשבר) - טווח של התא עצמו */
const moveArr=(c,dr,dc)=>{if(!c.array)return;const g=parseRange(c.array);c.array=g&&g.r1+dr===c.r&&g.c1+dc===c.c&&g.r2+dr>=c.r&&g.c2+dc>=c.c?rangeStr({r1:g.r1+dr,c1:g.c1+dc,r2:g.r2+dr,c2:g.c2+dc}):refOf(c.r,c.c);};
function snapSheets(all,only){
  const list=only||(all?X.st.sheets.map((_,i)=>i):[X.si]);
  return list.map(i=>{const s=X.st.sheets[i];return{i,cells:new Map([...s.cells].map(([k,v])=>[k,cloneCell(v)])),rows:new Map([...s.rows].map(([k,v])=>[k,{...v,attrs:{...v.attrs}}])),
    cols:new Map([...s.cols].map(([k,v])=>[k,{...v}])),merges:s.merges.map(m=>({...m})),maxR:s.maxR,maxC:s.maxC,dirty:s.dirty,doc:all?ser(s.doc):null};});
}
function restore(snap){for(const s of snap){const sh=X.st.sheets[s.i];Object.assign(sh,{cells:s.cells,rows:s.rows,cols:s.cols,merges:s.merges,maxR:s.maxR,maxC:s.maxC,dirty:true});if(s.doc){sh.doc=parseXml(s.doc);sh.root=sh.doc.documentElement;}}}
// 6.6.2: an edit copies the sheet once, before the change. The copy "after" is taken only when the edit is undone
// (before: two full copies on every edit — on a sheet of 100,000 cells, 200,000 copied cells per typed value).
// History is also capped by size: a very big sheet keeps fewer steps instead of filling the memory.
const HIST_CELLS=1500000;
const snapCells=snap=>snap.reduce((n,s)=>n+s.cells.size+(s.doc?s.doc.length>>7:0),0);/* 6.10.11: גם עותק ה-XML של הגיליון נספר בתקרה (כ-128 תווים לתא) */
const cloneSnap=snap=>snap.map(s=>({...s,cells:new Map([...s.cells].map(([k,v])=>[k,cloneCell(v)]))}));
// 6.10.7: בשינוי של כל החוברת (הוספה ומחיקה של שורות ועמודות) נשמרים גם קובצי החוברת (טבלאות, תרשימים),
// השמות המוגדרים ומודלי התרשימים, כדי ש"ביטול" יחזיר גם אותם ולא רק את התאים
const extSnap=()=>({files:new Map(X.st.files),wb:ser(X.st.wbDoc),cm:X.st.sheets.map(s=>(s.charts||[]).map(c=>c.model?JSON.stringify(c.model):null)),
  /* 6.10.11: מקומות התמונות והתרשימים (בזיכרון ובמסמך הציור), כי הוספה ומחיקה של שורות מזיזה אותם */
  an:X.st.sheets.map(s=>({o:[...(s.pics||[]),...(s.charts||[])].map(o=>[o,o.from&&{...o.from},o.to&&{...o.to}]),
    d:s.drawDoc?[...s.drawDoc.getElementsByTagNameNS(XDR,'from'),...s.drawDoc.getElementsByTagNameNS(XDR,'to')].flatMap(e=>[...e.childNodes].filter(x=>x.nodeType===1).map(x=>[x,x.textContent])):null}))});
// 6.10.9: שינוי בקובצי החוברת מחוץ להיסטוריה (גיליון חדש) מבטל את העותקים, כדי ש"ביטול" לא ימחק אותו
const dropExt=()=>{for(const h of X.hist){h.ext=null;h.extAfter=null;}};
function extRestore(e){const f=X.st.files;f.clear();for(const [k,v] of e.files)f.set(k,v);X.st.wbDoc=parseXml(e.wb);X.wbDirty=true;
  X.st.sheets.forEach((s,i)=>(s.charts||[]).forEach((c,j)=>{const m=e.cm[i]&&e.cm[i][j];if(m)c.model=JSON.parse(m);}));
  for(const a of e.an||[]){for(const [o,f,t] of a.o){o.from=f&&{...f};o.to=t&&{...t};}if(a.d)for(const [x,t] of a.d)x.textContent=t;}
  // 6.10.9: הגיליונות מקושרים לרשומות שלהם בחוברת שנטענה מחדש, עם השם והמצב שבה (אחרת שינוי שם או הסתרה אחרי "ביטול" הלכו לאיבוד)
  const els=kids(kid(X.st.wbDoc.documentElement,'sheets'),'sheet');
  for(const s of X.st.sheets){const id=s.el&&s.el.getAttributeNS(NS.r,'id');const el=id&&els.find(x=>x.getAttributeNS(NS.r,'id')===id);
    if(el){s.el=el;s.name=el.getAttribute('name')||s.name;s.hidden=/hidden/i.test(el.getAttribute('state')||'');}}}
function change(fn,all){
  const before=snapSheets(all),ext=all?extSnap():null;fn();X.cfVer=(X.cfVer||0)+1;X.dvVer=(X.dvVer||0)+1;X.st.st.dxfs=null;
  X.hist.splice(X.hi+1);X.hist.push({si:X.si,all:!!all,before,ext,size:snapCells(before),n:X.hseq=(X.hseq||0)+1});/* 6.10.9: מספר רץ לכל צעד, ל"ביטול" של העוזר */
  let tot=X.hist.reduce((n,h)=>n+h.size*(h.after?2:1),0);
  while(X.hist.length>1&&(X.hist.length>60||tot>HIST_CELLS)){const h=X.hist.shift();tot-=h.size*(h.after?2:1);}
  X.hi=X.hist.length-1;
  for(const s of before)X.st.sheets[s.i].dirty=true;
  X.calc.reset();X.dirty=true;markDirty();render();
}
function undo(){X.cfVer=(X.cfVer||0)+1;X.dvVer=(X.dvVer||0)+1;if(X.hi<0)return hint('אין עוד מה לבטל');const h=X.hist[X.hi--];h.after=snapSheets(h.all,h.before.map(s=>s.i));if(h.ext){h.extAfter=extSnap();extRestore(h.ext);}restore(cloneSnap(h.before));X.si=h.si;X.calc.reset();X.dirty=true;markDirty();buildTabs();render();}
function redo(){X.cfVer=(X.cfVer||0)+1;X.dvVer=(X.dvVer||0)+1;if(X.hi>=X.hist.length-1)return;const h=X.hist[++X.hi];if(!h.after)return;if(h.extAfter)extRestore(h.extAfter);restore(cloneSnap(h.after));X.si=h.si;X.calc.reset();X.dirty=true;markDirty();buildTabs();render();}
function markDirty(){const s=q('xeState');s.textContent=X.dirty?'שינויים שלא נשמרו':(X.savedOnce?'נשמר':'');s.classList.toggle('dirty',X.dirty);}
function hint(m){X.opts.toast(m);}

/* ---------- values ---------- */
function parseInput(s,curFmt){
  if(s===''||s===null)return{empty:true};
  if(s[0]==='='&&s.length>1)return{f:s.slice(1)};
  if(s[0]==="'")return{v:s.slice(1),t:'s'};
  const t=s.trim();const gen=!curFmt||curFmt==='General';
  if(/^(true|false)$/i.test(t))return{v:/^true$/i.test(t),t:'b'};
  let m;
  if(/^[-+]?(\d+\.?\d*|\.\d+)[eE][-+]?\d{1,3}$/.test(t)&&isFinite(+t))return{v:+t,t:'n'};/* 6.10.14: כתיב מדעי (1.5E-10) הוא מספר, כמו ב-Excel */
  if((m=/^([-+]?)([₪$€])?\s?((?:\d{1,3}(?:,\d{3})+|\d+)?(?:\.\d+)?)\s?([₪$€])?$/.exec(t))&&/\d/.test(m[3])&&(m[2]||m[4]||/^[-+]?(\d|\.\d)/.test(t))){
    const n=+(m[1]+m[3].replace(/,/g,''));const cur=m[2]||m[4];
    return{v:n,t:'n',fmt:gen?(cur?(cur==='₪'?'[$₪-40D] #,##0.00':`"${cur}"#,##0.00`):(/,/.test(m[3])?(/\./.test(m[3])?'#,##0.00':'#,##0'):undefined)):undefined};}
  if((m=/^([-+]?(?:\d+\.?\d*|\.\d+))\s?%$/.exec(t)))return{v:+m[1]/100,t:'n',fmt:gen?(/\./.test(m[1])?'0.00%':'0%'):undefined};
  if((m=/^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{2}|\d{4})$/.exec(t))){let y=+m[3];if(y<100)y+=y<30?2000:1900;const d=+m[1],mo=+m[2];
    if(mo>=1&&mo<=12&&d>=1&&d<=31)return{v:serialOf(Date.UTC(y,mo-1,1))+d-1/* 6.10.14: גם 29/02/1900 */,t:'n',fmt:gen||!isDateFmt(curFmt)?'dd/mm/yyyy':undefined};}
  if((m=/^(\d{1,2}):(\d{2})(?::(\d{2}))?$/.exec(t)))return{v:(+m[1]*3600+ +m[2]*60+(+m[3]||0))/86400,t:'n',fmt:gen?(m[3]?'h:mm:ss':'h:mm'):undefined};
  return{v:s,t:'s'};
}
function rawText(cell){
  if(!cell)return'';if(cell.f)return'='+cell.f;
  if(cell.v===null||cell.v===undefined)return'';if(typeof cell.v==='boolean')return cell.v?'TRUE':'FALSE';
  if(cell.t==='n'&&typeof cell.v==='number'){const d=descOf(X.st.st,cell.s);if(isDateFmt(d.fmt))return fmtValue(cell.v,/[hs]/i.test(d.fmt.replace(/"[^"]*"/g,''))&&!/[dy]/i.test(d.fmt)?d.fmt:(/[hs]/i.test(d.fmt)?'dd/mm/yyyy h:mm':'dd/mm/yyyy'));
    if(/%/.test(d.fmt))return numText(+(cell.v*100).toPrecision(15))+'%';return numText(cell.v);}/* 6.10.14: בעריכה כל 15 הספרות, כמו שורת הנוסחאות של Excel (התצוגה בתא מקוצרת) */
  return String(cell.v);
}
function putValue(sh,r,c,s){
  if(r<0||c<0||r>1048575||c>16383)return;/* 6.10.12: הדבקה ליד סוף הגיליון לא יוצרת תאים מחוץ לגיליון (Excel מדווח על קובץ פגום, והמפתח r*16384+c מתנגש בשורה הבאה) */
  let cell=cellAt(sh,r,c);const fmt=cell?descOf(X.st.st,cell.s).fmt:'General';const p=parseInput(s,fmt);
  if(p.empty){if(!cell)return;cell.v=null;cell.f=null;cell.t='n';cell.mod=true;delete cell.ast;if(!cell.s)sh.cells.delete(key(r,c));return;}
  if(!cell){cell={r,c,s:(sh.cols.get(c)||{}).style?+(sh.cols.get(c)).style:0,t:'n',v:null,f:null};sh.cells.set(key(r,c),cell);}
  cell.mod=true;delete cell.ast;delete cell.array;delete cell.sidx;delete cell.vm;delete cell.cm;/* 6.10.11: ערך חדש - בלי התמונה/המערך הישנים */
  if(p.f!==undefined){cell.f=p.f.replace(/^([A-Za-z.]+)\(/,(m,n)=>n.toUpperCase()+'(');cell.v=null;cell.t='n';X.formulaTouched=true;}
  else{cell.f=null;cell.v=p.v;cell.t=p.t;if(p.fmt){cell.s=newXf(X.st.st,cell.s,{fmt:p.fmt});X.styleDirty=true;}}
  if(r>sh.maxR)sh.maxR=r;if(c>sh.maxC)sh.maxC=c;
}
function setInput(r,c,s){change(()=>putValue(cur(),r,c,s));}
function clearCells(){change(()=>{const sh=cur(),s=X.sel;for(const cell of [...sh.cells.values()])if(cell.r>=s.r1&&cell.r<=s.r2&&cell.c>=s.c1&&cell.c<=s.c2){cell.v=null;cell.f=null;cell.t='n';cell.mod=true;delete cell.ast;if(!cell.s)sh.cells.delete(key(cell.r,cell.c));}});}

/* ---------- formatting ---------- */
function eachSelCell(fn,create){
  const sh=cur(),s=X.sel;const n=(s.r2-s.r1+1)*(s.c2-s.c1+1);
  if(create&&n<=60000){for(let r=s.r1;r<=s.r2;r++)for(let c=s.c1;c<=s.c2;c++){let cell=cellAt(sh,r,c);if(!cell){cell={r,c,s:0,t:'n',v:null,f:null,mod:true};sh.cells.set(key(r,c),cell);}fn(cell);}}
  else for(const cell of sh.cells.values())if(cell.r>=s.r1&&cell.r<=s.r2&&cell.c>=s.c1&&cell.c<=s.c2)fn(cell);
}
function style(ch){change(()=>{eachSelCell(cell=>{cell.s=newXf(X.st.st,cell.s,ch);cell.mod=true;},true);X.styleDirty=true;X.st.st.css=null;});}
const actDesc=()=>{const c=cellAt(cur(),X.act.r,X.act.c);return descOf(X.st.st,c?c.s:0);};
function toggleFont(k){const d=actDesc();const on=k==='u'?!!d.font.u:!!d.font[k];style({font:{[k]:on?(k==='u'?null:false):(k==='u'?'single':true)}});}
function borders(kind){
  const sh=cur(),s=X.sel;const T={style:'thin',color:'000000'},K={style:'medium',color:'000000'};
  change(()=>{eachSelCell(cell=>{
    const top=cell.r===s.r1,bot=cell.r===s.r2,lft=cell.c===s.c1,rgt=cell.c===s.c2;let bd=null;
    if(kind==='all')bd={top:T,bottom:T,left:T,right:T};
    else if(kind==='none')bd={top:null,bottom:null,left:null,right:null};
    else if(kind==='outside'||kind==='thick'){const B2=kind==='thick'?K:T;bd={};if(top)bd.top=B2;if(bot)bd.bottom=B2;if(lft)bd.left=B2;if(rgt)bd.right=B2;if(!Object.keys(bd).length)return;}
    else if(kind==='bottom'){if(!bot)return;bd={bottom:T};}else if(kind==='top'){if(!top)return;bd={top:T};}
    else if(kind==='dbottom'){if(!bot)return;bd={bottom:{style:'double',color:'000000'}};}
    cell.s=newXf(X.st.st,cell.s,{bd});cell.mod=true;},true);X.styleDirty=true;X.st.st.css=null;});
}
function setFmt(code){style({fmt:code});}
function decimals(d){
  const f=actDesc().fmt;let code=f;
  if(f==='General'||!/0/.test(f)){const c=cellAt(cur(),X.act.r,X.act.c);const v=c&&typeof c.v==='number'?c.v:0;const dec=(String(v).split('.')[1]||'').length;code=dec>0?'0.'+'0'.repeat(Math.max(0,dec+d)):'0'+(d>0?'.0':'');}
  else code=f.split(';').map(part=>part.replace(/0(\.0+)?(?![0#])/,(m,dp)=>{const n=(dp?dp.length-1:0)+d;return n>0?'0.'+'0'.repeat(n):'0';})).join(';');
  setFmt(code.replace(/\.$/,''));
}
function toggleMerge(){
  const sh=cur(),s=X.sel;const m=mergeAt(sh,X.act.r,X.act.c);
  if(m&&m.r1===s.r1&&m.c1===s.c1&&m.r2===s.r2&&m.c2===s.c2){change(()=>{sh.merges=sh.merges.filter(x=>x!==m);});render();return;}
  if(s.r1===s.r2&&s.c1===s.c2)return;
  let lost=0;for(const c of sh.cells.values())if(c.r>=s.r1&&c.r<=s.r2&&c.c>=s.c1&&c.c<=s.c2&&!(c.r===s.r1&&c.c===s.c1)&&(c.v!==null||c.f))lost++;
  const go=()=>change(()=>{
    for(const c of [...sh.cells.values()])if(c.r>=s.r1&&c.r<=s.r2&&c.c>=s.c1&&c.c<=s.c2&&!(c.r===s.r1&&c.c===s.c1)){c.v=null;c.f=null;c.mod=true;}
    sh.merges=sh.merges.filter(x=>!(x.r2>=s.r1&&x.r1<=s.r2&&x.c2>=s.c1&&x.c1<=s.c2));sh.merges.push({...s});
    let tl=cellAt(sh,s.r1,s.c1);if(!tl){tl={r:s.r1,c:s.c1,s:0,t:'n',v:null,f:null};sh.cells.set(key(s.r1,s.c1),tl);}
    tl.s=newXf(X.st.st,tl.s,{al:{h:'center',v:'center'}});tl.mod=true;X.styleDirty=true;X.st.st.css=null;});
  if(lost)ask('מיזוג תאים','במיזוג נשאר רק הערך של התא הראשון. שאר הערכים יימחקו.',[{v:'x',l:'ביטול'},{v:'ok',l:'מיזוג',cls:'pri'}]).then(a=>{if(a==='ok')go();});else go();
}

/* ---------- rows and columns ---------- */
function structural(axis,at,n){
  const sh=cur(),name=sh.name;
  change(()=>{
    const nm=new Map();
    for(const c of sh.cells.values()){const p=axis==='r'?c.r:c.c;
      if(n<0&&p>=at&&p<at-n)continue;
      if(p>=at){if(axis==='r')c.r+=n;else c.c+=n;c.mod=true;}
      nm.set(key(c.r,c.c),c);}
    sh.cells=nm;
    for(const c of nm.values())if(c.array){const a0=c.array;c.array=shiftRangeStr(a0,axis,at,n)||refOf(c.r,c.c);moveArr(c,0,0);if(c.array!==a0)c.mod=true;}/* 6.10.11: טווח נוסחת המערך זז עם התאים */
    for(const s2 of X.st.sheets)for(const c of s2.cells.values())if(c.f){const nf=shiftFormula(c.f,name,s2===sh,axis,at,n);if(nf!==c.f){c.f=nf;delete c.ast;c.mod=true;s2.dirty=true;}}
    const shiftMap=m=>{const o=new Map();for(const [k,v] of m){if(n<0&&k>=at&&k<at-n)continue;o.set(k>=at?k+n:k,v);}return o;};
    if(axis==='r')sh.rows=shiftMap(sh.rows);else sh.cols=shiftMap(sh.cols);
    sh.merges=sh.merges.map(m=>parseRange(shiftRangeStr(rangeStr(m),axis,at,n))).filter(m=>m&&(m.r1!==m.r2||m.c1!==m.c2));
    const R=sh.root;
    for(const tag of ['conditionalFormatting','dataValidation']){for(const e of [...R.getElementsByTagNameNS(S,tag)]){const v=shiftRangeStr(e.getAttribute('sqref')||'',axis,at,n);if(v)e.setAttribute('sqref',v);else e.parentNode.removeChild(e);}}
    for(const tg of ['formula','formula1','formula2'])for(const e of R.getElementsByTagNameNS(S,tg))e.textContent=shiftFormula(e.textContent,name,true,axis,at,n);/* 6.10.11: גם הנוסחאות של אימות נתונים (formula1/2) */
    /* 6.10.14: אימות ועיצוב מותנה שב-extLst (x14, עם xm:sqref ו-xm:f) זזים כמו הרגילים; כלל שכל הטווח שלו נמחק יוצא */
    for(const e of [...R.getElementsByTagNameNS(XM,'sqref')]){const v=shiftRangeStr(e.textContent,axis,at,n),p=e.parentNode;if(v)e.textContent=v;else if(p&&p.parentNode)p.parentNode.removeChild(p);}
    x14Tidy(R);
    /* 6.10.14: נוסחאות של אימות ועיצוב מותנה בגיליונות האחרים שמצביעות על הגיליון הזה (רשימה מגיליון אחר) זזות גם הן */
    for(const s2 of X.st.sheets){const R2=s2.root;if(!R2)continue;
      for(const e of [...R2.getElementsByTagNameNS(XM,'f'),...(s2===sh?[]:['formula','formula1','formula2'].flatMap(t=>[...R2.getElementsByTagNameNS(S,t)]))]){const nf=shiftFormula(e.textContent,name,s2===sh,axis,at,n);if(nf!==e.textContent){e.textContent=nf;s2.dirty=true;}}}
    for(const tag of ['hyperlink','autoFilter']){for(const e of [...R.getElementsByTagNameNS(S,tag)]){const g0=parseRange(e.getAttribute('ref')||''),v=shiftRangeStr(e.getAttribute('ref')||'',axis,at,n);if(!v){e.parentNode.removeChild(e);continue;}e.setAttribute('ref',v);
      /* 6.10.12: בסינון של הגיליון גם colId (יחסי לתחילת הטווח) זז, ועמודה שנמחקה מוציאה את התנאי שלה — כמו בטבלאות */
      if(tag==='autoFilter'&&axis==='c'&&g0){const g=parseRange(v);for(const fc of [...e.childNodes].filter(x=>x.nodeType===1&&x.localName==='filterColumn')){const ab=g0.c1+(+fc.getAttribute('colId')||0);if(n<0&&ab>=at&&ab<at-n){e.removeChild(fc);continue;}fc.setAttribute('colId',(ab>=at?ab+n:ab)-g.c1);}}}}
    /* 6.10.12: מיון שמור בגיליון (sortState ו-sortCondition, גם בתוך autoFilter) זז עם התאים */
    for(const e of [...R.getElementsByTagNameNS(S,'sortCondition'),...R.getElementsByTagNameNS(S,'sortState')]){const v=shiftRangeStr(e.getAttribute('ref')||'',axis,at,n);if(v)e.setAttribute('ref',v);else if(e.parentNode)e.parentNode.removeChild(e);}
    for(const dn of X.st.wbDoc.getElementsByTagNameNS(S,'definedName')){const nf=shiftFormula(dn.textContent,name,false,axis,at,n);if(nf!==dn.textContent){dn.textContent=nf;X.wbDirty=true;}}
    // 6.10.7: טבלאות של הגיליון (xl/tables): הטווח, הסינון, המיון ועמודות הטבלה זזים יחד עם התאים
    const files=X.st.files,tp=kid(R,'tableParts'),heads=[];
    if(tp){const trl=rels(files,sh.path);
      for(const p of kids(tp,'tablePart')){const rl=trl.find(r=>r.id===p.getAttributeNS(NS.r,'id'));if(!rl)continue;
        const tpath=resolveTarget(sh.path,rl.target),s0=txt(files,tpath);if(!s0)continue;
        const td=parseXml(s0),T=td.documentElement,g0=parseRange(T.getAttribute('ref')||'');if(!g0)continue;
        const ns=shiftRangeStr(rangeStr(g0),axis,at,n);
        if(!ns){// כל הטבלה נמחקה: מוציאים אותה מהגיליון ומהקובץ
          tp.removeChild(p);const left=kids(tp,'tablePart').length;if(left)tp.setAttribute('count',left);else R.removeChild(tp);
          const rp=relsPathOf(sh.path),s1=txt(files,rp);if(s1)put(files,rp,s1.replace(new RegExp(`<Relationship[^>]*Id="${rl.id}"[^>]*/>`),''));
          files.delete(tpath);files.delete(relsPathOf(tpath));ctRemove(files,tpath);continue;}
        const g=parseRange(ns),hr=T.getAttribute('headerRowCount')==='0'?0:1,tr=+(T.getAttribute('totalsRowCount')||0);
        if(g.r2-g.r1<hr+tr)g.r2=g.r1+hr+tr;   // לפחות שורת נתונים אחת, כמו ב-Excel
        const ch=(el,nm)=>[...el.childNodes].filter(e=>e.nodeType===1&&e.localName===nm);
        if(axis==='c'){const tc=ch(T,'tableColumns')[0],cl=tc?ch(tc,'tableColumn'):[];
          if(tc&&cl.length===g0.c2-g0.c1+1){
            if(n<0){for(let c=Math.max(at,g0.c1);c<=Math.min(at-n-1,g0.c2);c++)tc.removeChild(cl[c-g0.c1]);}
            else if(at>g0.c1&&at<=g0.c2){let id=Math.max(0,...cl.map(e=>+e.getAttribute('id')||0));const used=new Set(cl.map(e=>(e.getAttribute('name')||'').toLowerCase()));
              for(let k=0;k<n;k++){let nm,j=1;do nm='עמודה'+(j++);while(used.has(nm.toLowerCase()));used.add(nm);
                const e=td.createElementNS(tc.namespaceURI,(tc.prefix?tc.prefix+':':'')+'tableColumn');e.setAttribute('id',++id);e.setAttribute('name',nm);tc.insertBefore(e,cl[at-g0.c1]);
                if(hr)heads.push([g0.r1,at+k,nm]);}}
            tc.setAttribute('count',ch(tc,'tableColumn').length);}}
        T.setAttribute('ref',rangeStr(g));
        const af=ch(T,'autoFilter')[0];
        if(af){af.setAttribute('ref',rangeStr({...g,r2:g.r2-tr}));
          if(axis==='c')for(const fc of ch(af,'filterColumn')){const ab=g0.c1+(+fc.getAttribute('colId')||0);if(n<0&&ab>=at&&ab<at-n){af.removeChild(fc);continue;}fc.setAttribute('colId',(ab>=at?ab+n:ab)-g.c1);}}
        for(const e of [...td.getElementsByTagNameNS('*','sortCondition'),...td.getElementsByTagNameNS('*','sortState')]){const v=shiftRangeStr(e.getAttribute('ref')||'',axis,at,n);if(v)e.setAttribute('ref',v);else if(e.parentNode)e.parentNode.removeChild(e);}
        put(files,tpath,ser(td));}}
    // 6.10.7: טווחי הסדרות בתרשימים (<c:f>) שמצביעים על הגיליון הזה — בקבצי התרשימים ובתרשימים שנטענו לזיכרון
    for(const p of [...files.keys()])if(/^xl\/charts\/[^/]+\.xml$/.test(p)&&!/\/(style|colors)\d*\.xml$/.test(p)){const s0=txt(files,p);if(!s0||!/:f>|<f>/.test(s0))continue;
      let cd;try{cd=parseXml(s0);}catch(e){continue;}let chg=false;
      for(const e of cd.getElementsByTagNameNS('*','f')){const nf=shiftFormula(e.textContent,name,false,axis,at,n);if(nf!==e.textContent){e.textContent=nf;chg=true;}}
      if(chg)put(files,p,ser(cd));}
    for(const s2 of X.st.sheets)for(const c of s2.charts||[])for(const sr of (c.model&&c.model.series)||[]){
      if(sr.nameRef)sr.nameRef=shiftFormula(sr.nameRef,name,false,axis,at,n);
      for(const d2 of [sr.cat,sr.val])if(d2&&d2.f)d2.f=shiftFormula(d2.f,name,false,axis,at,n);}
    /* 6.10.11: הערות התאים (comments, threadedComments, וה-VML שמציג את ההערה), תמונות ותרשימים זזים עם התאים.
       mv: המקום החדש של שורה/עמודה, או -1 אם נמחקה */
    const mv=p=>n>0?(p>=at?p+n:p):(p>=at-n?p+n:(p>=at?-1:p));
    for(const rl of rels(files,sh.path)){
      const p0=resolveTarget(sh.path,rl.target);
      if(/\/(comments|threadedComment)$/.test(rl.type)){const s0=txt(files,p0);if(!s0)continue;let d;try{d=parseXml(s0);}catch(e){continue;}let chg=false;
        for(const e of [...d.getElementsByTagNameNS('*','comment'),...d.getElementsByTagNameNS('*','threadedComment')]){const p=parseRef(e.getAttribute('ref')||'');if(!p)continue;
          const r=axis==='r'?mv(p.r):p.r,c=axis==='c'?mv(p.c):p.c;if(r===p.r&&c===p.c)continue;chg=true;
          if(r<0||c<0)e.parentNode.removeChild(e);else e.setAttribute('ref',refOf(r,c));}
        if(chg)put(files,p0,ser(d));}
      else if(/\/vmlDrawing$/.test(rl.type)){const s0=txt(files,p0);if(!s0)continue;
        const ns=s0.replace(/<v:shape\b[\s\S]*?<\/v:shape>/g,b=>{if(!/ObjectType="Note"/.test(b))return b;
          const R0=/<x:Row>\s*(\d+)\s*<\/x:Row>/.exec(b),C0=/<x:Column>\s*(\d+)\s*<\/x:Column>/.exec(b);if(!R0||!C0)return b;
          const r=axis==='r'?mv(+R0[1]):+R0[1],c=axis==='c'?mv(+C0[1]):+C0[1];if(r<0||c<0)return'';
          return b.replace(R0[0],()=>'<x:Row>'+r+'</x:Row>').replace(C0[0],()=>'<x:Column>'+c+'</x:Column>').replace(/(<x:Anchor>)([^<]*)(<\/x:Anchor>)/,(m,a1,v,a2)=>{const q=v.split(',').map(x=>+x.trim());if(q.length!==8||q.some(isNaN))return m;
            for(const i of axis==='r'?[2,6]:[0,4]){const y=mv(q[i]);if(y<0){q[i]=at;q[i+1]=0;}else q[i]=y;}return a1+q.join(', ')+a2;});});
        if(ns!==s0)put(files,p0,ns);}
    }
    {const k=axis==='r'?'r':'c',ko=axis==='r'?'ro':'co';
      const sp=p=>{const y=mv(p[k]);if(y<0){p[k]=at;p[ko]=0;}else p[k]=y;};
      /* twoCell: שתי הפינות זזות (ומתמתחות); oneCell: זז בלי לשנות גודל; absolute: לא זז, כמו ב-Excel */
      const sa=(from,to,ea)=>{if(ea==='absolute'||!from)return;const f0=from[k];sp(from);if(to){if(ea==='oneCell')to[k]+=from[k]-f0;else sp(to);}};
      const eaOf=el=>!el||!el.localName?null:el.localName==='oneCellAnchor'?'oneCell':el.localName==='absoluteAnchor'?'absolute':el.getAttribute('editAs');
      for(const p of sh.pics||[])sa(p.from,p.to,p.editAs);
      for(const c of sh.charts||[])sa(c.from,c.to,eaOf(c.el));
      let dw=sh.drawDoc&&sh.drawPath?{doc:sh.drawDoc,path:sh.drawPath}:null;
      if(!dw){const de=kids(R).find(e=>e.localName==='drawing'),rl=de&&rels(files,sh.path).find(r=>r.id===de.getAttributeNS(NS.r,'id'));
        const p=rl&&resolveTarget(sh.path,rl.target),s0=p&&txt(files,p);if(s0){try{dw={doc:parseXml(s0),path:p};}catch(e){}}}/* 6.10.11: בלי XL_CHARTS: עותק מקומי מהקובץ, ש"ביטול" מחזיר יחד עם הקבצים */
      if(dw){let chg=false;const one=(el,nm)=>[...el.childNodes].find(x=>x.nodeType===1&&x.localName===nm);
        const rd=e=>{if(!e)return null;const g=nm=>{const x=one(e,nm);return x?+x.textContent||0:0;};return{c:g('col'),co:g('colOff'),r:g('row'),ro:g('rowOff')};};
        const wr=(e,p)=>{if(!e||!p)return;for(const [nm,v] of [['col',p.c],['colOff',p.co],['row',p.r],['rowOff',p.ro]]){const x=one(e,nm);if(x&&+x.textContent!==v){x.textContent=String(v);chg=true;}}};
        for(const an of [...dw.doc.documentElement.childNodes].filter(x=>x.nodeType===1&&/Anchor$/.test(x.localName))){
          const fe=one(an,'from'),te=one(an,'to'),f=rd(fe),t=rd(te);sa(f,t,eaOf(an));wr(fe,f);wr(te,t);}
        if(chg)put(files,dw.path,ser(dw.doc));}}
    if(axis==='r')sh.maxR=Math.max(0,sh.maxR+n);else sh.maxC=Math.max(0,sh.maxC+n);
    for(const [r,c,v] of heads)putValue(sh,r,c,v);   // 6.10.7: כותרות לעמודות החדשות בטבלה
    X.structChanged=true;if(sh.g){sh.g.rows=0;sh.g.cols=0;}
  },true);
  select(X.act.r,X.act.c);
}
/* columns in a new order — the assistant's "reverseCols" / "reorderCols" ("מק"ט מימין, יח' במפעל משמאל").
   The cells move with their values, formulas and looks; formulas anywhere that point at a moved cell follow it;
   widths, merges, conditional formats, validations, links and filters move too.
   g = the block (columns c1..c2, all rows or only rows r1..r2), perm = the old columns in their new order. */
function reorderCols(g,perm){
  const sh=cur(),name=sh.name,c1=g.c1;
  const to=new Map();perm.forEach((old,i)=>to.set(old,c1+i));
  if(![...to].some(([o,n])=>o!==n))return false;
  const whole=g.r1<=0&&g.r2>=sh.maxR;
  const inR=r=>whole||(r>=g.r1&&r<=g.r2);
  const rect=m=>{if(!m)return m;if(!(to.has(m.c1)&&to.has(m.c2)&&inR(m.r1)&&inR(m.r2)))return m;
    let a=Infinity,b=-Infinity;for(let c=m.c1;c<=m.c2;c++){const n=to.has(c)?to.get(c):c;a=Math.min(a,n);b=Math.max(b,n);}return{...m,c1:a,c2:b};};
  const mapF=(f,own)=>mapRefs(f,(a,b)=>{
    if(a.sheet?a.sheet!==name:!own)return undefined;
    if(!b){if(!to.has(a.c)||!inR(a.r))return undefined;return[{...a,c:to.get(a.c)},null];}
    const m=rect({r1:Math.min(a.r,b.r),r2:Math.max(a.r,b.r),c1:Math.min(a.c,b.c),c2:Math.max(a.c,b.c)});
    if(m.c1===Math.min(a.c,b.c)&&m.c2===Math.max(a.c,b.c))return undefined;
    return[{...a,c:m.c1},{...b,c:m.c2}];});
  const mapSq=sq=>String(sq).split(/\s+/).map(x=>{const r=parseRange(x);return r?rangeStr(rect(r)):x;}).join(' ');
  change(()=>{
    const nm=new Map();
    for(const c of sh.cells.values()){if(to.has(c.c)&&inR(c.r)&&to.get(c.c)!==c.c){const dc=to.get(c.c)-c.c;c.c+=dc;moveArr(c,0,dc);/* 6.10.11: גם טווח נוסחת המערך */c.mod=true;}nm.set(key(c.r,c.c),c);}
    sh.cells=nm;
    for(const s2 of X.st.sheets)for(const c of s2.cells.values())if(c.f){const nf=mapF(c.f,s2===sh);if(nf!==c.f){c.f=nf;delete c.ast;c.mod=true;s2.dirty=true;}}
    if(whole){const o=new Map();for(const [k,v] of sh.cols)o.set(to.has(k)?to.get(k):k,v);
      // a column with no width of its own takes the sheet's default where it lands
      sh.cols=o;}
    sh.merges=sh.merges.map(rect);
    const R=sh.root;
    for(const tag of ['conditionalFormatting','dataValidation'])for(const e of R.getElementsByTagNameNS(S,tag))e.setAttribute('sqref',mapSq(e.getAttribute('sqref')||''));
    for(const tg of ['formula','formula1','formula2'])for(const e of R.getElementsByTagNameNS(S,tg))e.textContent=mapF(e.textContent,true);/* 6.10.11 */
    /* 6.10.14: גם אימות ועיצוב מותנה של x14 (xm:sqref ו-xm:f), ונוסחאות אימות בגיליונות אחרים שמצביעות לכאן */
    for(const e of R.getElementsByTagNameNS(XM,'sqref'))e.textContent=mapSq(e.textContent);
    for(const s2 of X.st.sheets){const R2=s2.root;if(!R2)continue;
      for(const e of [...R2.getElementsByTagNameNS(XM,'f'),...(s2===sh?[]:['formula','formula1','formula2'].flatMap(t=>[...R2.getElementsByTagNameNS(S,t)]))]){const nf=mapF(e.textContent,s2===sh);if(nf!==e.textContent){e.textContent=nf;s2.dirty=true;}}}
    for(const e of R.getElementsByTagNameNS(S,'hyperlink'))if(e.getAttribute('ref'))e.setAttribute('ref',mapSq(e.getAttribute('ref')));
    for(const e of R.getElementsByTagNameNS(S,'autoFilter')){const af=parseRange(e.getAttribute('ref')||'');if(!af)continue;
      for(const fc of kids(e,'filterColumn')){const old=af.c1+(+fc.getAttribute('colId')||0);if(to.has(old)&&inR(af.r1))fc.setAttribute('colId',String(to.get(old)-af.c1));}
      e.setAttribute('ref',rangeStr(rect(af)));}
    for(const dn of X.st.wbDoc.getElementsByTagNameNS(S,'definedName')){const nf=mapF(dn.textContent,false);if(nf!==dn.textContent){dn.textContent=nf;X.wbDirty=true;}}
    X.structChanged=true;if(sh.g){sh.g.rows=0;sh.g.cols=0;}
  },true);
  return true;
}
// the block a reverse / reorder works on: the given range, or the table around the data
function colsBlock(spec){
  const sh=cur();let g=aiRange(spec||'used');if(!g)return null;
  if(!spec||/^(used|all)$/i.test(String(spec).trim())){ // the used columns only, without empty ones at the edges
    let a=Infinity,b=-1;for(const c of sh.cells.values())if(c.v!==null&&c.v!==''||c.f){a=Math.min(a,c.c);b=Math.max(b,c.c);}
    if(b<0)return null;g={...g,c1:a,c2:b};}
  return g;
}
function reverseCols(spec){const g=colsBlock(spec);if(!g||g.c2<=g.c1)return false;const perm=[];for(let c=g.c2;c>=g.c1;c--)perm.push(c);return reorderCols(g,perm);}
const insRows=()=>structural('r',X.sel.r1,X.sel.r2-X.sel.r1+1);
const insCols=()=>structural('c',X.sel.c1,X.sel.c2-X.sel.c1+1);
const delRows=()=>structural('r',X.sel.r1,-(X.sel.r2-X.sel.r1+1));
const delCols=()=>structural('c',X.sel.c1,-(X.sel.c2-X.sel.c1+1));
function sortSel(desc,auto){
  const sh=cur();let s={...X.sel};
  if(auto===undefined)auto=(s.r1===s.r2&&s.c1===s.c2);
  // 5.9.1: a single cell means "the table around it" — the two-dimensional block of filled cells (like Excel),
  // not every column of the sheet. Title rows above the table (merged, or with only a cell or two) are left out,
  // and a header row is detected, so the user does not need to select anything first.
  if(auto)s=region();
  const filled=r=>{let n=0;for(let c=s.c1;c<=s.c2;c++){const x=cellAt(sh,r,c);if(x&&(x.v!==null&&x.v!==''||x.f))n++;}return n;};
  const mergedRow=r=>sh.merges.some(m=>r>=m.r1&&r<=m.r2&&m.c2>=s.c1&&m.c1<=s.c2);
  // the widest row in the block is the table itself; the title lines above it are narrower or merged
  if(auto){let wide=0;for(let r=s.r1;r<=s.r2;r++)wide=Math.max(wide,filled(r));
    let guard=0;
    while(s.r1<s.r2&&guard++<8&&(mergedRow(s.r1)||filled(s.r1)<wide))s.r1++;
    guard=0;while(s.r2>s.r1&&guard++<8&&(mergedRow(s.r2)||filled(s.r2)<=1))s.r2--;}
  if(s.r2<=s.r1){hint('סמנו כמה שורות למיון');return false;}
  if(sh.merges.some(m=>m.r2>=s.r1&&m.r1<=s.r2&&m.c2>=s.c1&&m.c1<=s.c2)){
    // a selection that swallowed a merged title: offer to sort the table under it instead of just refusing
    const g=region();let t={...g};
    const f2=r=>{let n=0;for(let c=t.c1;c<=t.c2;c++){const x=cellAt(sh,r,c);if(x&&(x.v!==null&&x.v!==''||x.f))n++;}return n;};
    let wd=0;for(let r=t.r1;r<=t.r2;r++)wd=Math.max(wd,f2(r));let gd=0;
    while(t.r1<t.r2&&gd++<8&&(sh.merges.some(m=>t.r1>=m.r1&&t.r1<=m.r2&&m.c2>=t.c1&&m.c1<=t.c2)||f2(t.r1)<wd))t.r1++;
    const clean=!sh.merges.some(m=>m.r2>=t.r1&&m.r1<=t.r2&&m.c2>=t.c1&&m.c1<=t.c2);
    if(clean&&t.r2>t.r1&&X.act.c>=t.c1&&X.act.c<=t.c2){X.sel={r1:X.act.r<t.r1?t.r1:X.act.r,c1:X.act.c,r2:X.act.r<t.r1?t.r1:X.act.r,c2:X.act.c};X.act={r:X.sel.r1,c:X.act.c};return sortSel(desc,true);}
    hint('אי אפשר למיין תאים ממוזגים. סמנו את שורות הנתונים בלבד, או לחצו על תא אחד בטבלה ואז על המיון');return false;}
  if(X.act.c<s.c1||X.act.c>s.c2)X.act={...X.act,c:s.c1};
  // a header row: all text, while the row under it has a number somewhere (or is typed differently)
  const types=r=>{const t=[];for(let c=s.c1;c<=s.c2;c++){const x=cellAt(sh,r,c);if(x&&x.v!==null&&x.v!=='')t.push(typeof x.v);}return t;};
  const t0=types(s.r1),t1=types(s.r1+1);
  if(t0.length&&t0.every(t=>t==='string')&&t1.length&&(t1.some(t=>t==='number')||t1.join()!==t0.join()))s.r1++;
  if(s.r2<=s.r1){hint('סמנו כמה שורות למיון');return false;}
  const by=X.act.c;
  change(()=>{
    // the sort key is read BEFORE the row's cells are removed from the sheet (reading it after left every key empty,
    // so nothing actually moved — that was the bug behind "sorting does nothing")
    const rows=[];for(let r=s.r1;r<=s.r2;r++){const k=valueOf(X.si,r,by);const cells=[];for(let c=s.c1;c<=s.c2;c++){const x=cellAt(sh,r,c);if(x)cells.push(x);sh.cells.delete(key(r,c));}rows.push({cells,k});}
    X.calc.reset();
    const rank=v=>v===null||v===undefined||v===''?2:typeof v==='number'?0:1;
    rows.sort((x,y)=>{const a=x.k,b=y.k;const ra=rank(a),rb=rank(b);if(ra!==rb)return ra-rb;if(ra===2)return 0;const d=ra===0?a-b:String(a).localeCompare(String(b),'he',{numeric:true});return desc?-d:d;});
    // 6.6.1: a formula that moves with its row keeps pointing at its own row, as in Excel (=B5*C5 moved to row 2 → =B2*C2)
    rows.forEach((row,i)=>{for(const c of row.cells){const dr=s.r1+i-c.r;c.r=s.r1+i;c.mod=true;delete c.ast;if(c.f&&dr)c.f=moveFormula(c.f,dr,0);moveArr(c,dr,0);if(c.array&&dr)X.formulaTouched=true;/* 6.10.11: Excel יחשב את נוסחת המערך מחדש */sh.cells.set(key(c.r,c.c),c);}});
  });
  select(s.r1,by);X.anchor={r:s.r1,c:by};select(s.r2,s.c2,true);X.act={r:s.r1,c:by};paintSel();hint(`מוינו ${s.r2-s.r1+1} שורות לפי עמודה ${colName(by)}${desc?' (מהגדול לקטן)':''}`);
  return true;// 6.10.9: האם מוין משהו (העוזר מדווח לפי זה)
}
function autoSum(){
  const sh=cur(),{r,c}=X.act;const num=(rr,cc)=>{const x=cellAt(sh,rr,cc);return x&&(typeof x.v==='number'||x.f)&&!(x.f&&/^SUM\(/i.test(x.f)&&false);};
  if(X.sel.r2>X.sel.r1||X.sel.c2>X.sel.c1){const s=X.sel;change(()=>{for(let cc=s.c1;cc<=s.c2;cc++)putValue(sh,s.r2+1,cc,`=SUM(${refOf(s.r1,cc)}:${refOf(s.r2,cc)})`);});select(s.r2+1,s.c1);return;}
  let a=r-1;while(a>=0&&num(a,c))a--;
  if(a<r-1){setInput(r,c,`=SUM(${refOf(a+1,c)}:${refOf(r-1,c)})`);select(r+1,c);return;}
  let b=c-1;while(b>=0&&num(r,b))b--;
  if(b<c-1){setInput(r,c,`=SUM(${refOf(r,b+1)}:${refOf(r,c-1)})`);select(r,c+1);return;}
  startEdit('=SUM()',true);const e=q('xeEdit');e.selectionStart=e.selectionEnd=5;
}

/* ---------- clipboard ---------- */
function selTsv(){
  const s=X.sel;const lines=[];
  for(let r=s.r1;r<=s.r2;r++){const row=[];for(let c=s.c1;c<=s.c2;c++){const t=display(X.si,cellAt(cur(),r,c),r,c).t;row.push(/[\t\n"]/.test(t)?'"'+t.replace(/"/g,'""')+'"':t);}lines.push(row.join('\t'));}
  return lines.join('\r\n');
}
function doCopy(cut){
  const s={...X.sel},sh=cur();const cells=[];
  for(const c of sh.cells.values())if(c.r>=s.r1&&c.r<=s.r2&&c.c>=s.c1&&c.c<=s.c2)cells.push(cloneCell(c));
  const text=selTsv();X.clip={si:X.si,sel:s,cells,text,cut,merges:sh.merges.filter(m=>m.r1>=s.r1&&m.r2<=s.r2&&m.c1>=s.c1&&m.c2<=s.c2).map(m=>({...m}))};
  return text;
}
function parseTsv(t){
  const rows=[];let row=[],cell='',i=0,q2=false;t=t.replace(/\r\n?/g,'\n');
  while(i<t.length){const ch=t[i];
    if(q2){if(ch==='"'){if(t[i+1]==='"'){cell+='"';i++;}else q2=false;}else cell+=ch;}
    else if(ch==='"'&&cell==='')q2=true;else if(ch==='\t'){row.push(cell);cell='';}else if(ch==='\n'){row.push(cell);rows.push(row);row=[];cell='';}else cell+=ch;
    i++;}
  if(cell!==''||row.length)row.push(cell),rows.push(row);
  return rows;
}
function doPaste(text){
  const sh=cur(),{r:r0,c:c0}=X.act;const cl=X.clip;
  if(cl&&cl.text===text){
    const dr=r0-cl.sel.r1,dc=c0-cl.sel.c1;const src=X.st.sheets[cl.si];
    change(()=>{
      if(cl.cut)for(const c of cl.cells){const k=key(c.r,c.c);if(src.cells.get(k)){src.cells.delete(k);}src.dirty=true;}
      if(cl.cut)cutRepoint(src,cl.sel,sh,dr,dc);/* 6.10.14: מה שמצביע על התאים שנגזרו עובר איתם, בכל החוברת */
      for(let r=cl.sel.r1;r<=cl.sel.r2;r++)for(let c=cl.sel.c1;c<=cl.sel.c2;c++)if(r+dr<=1048575&&c+dc<=16383)sh.cells.delete(key(r+dr,c+dc));
      for(const c0_ of cl.cells){const n=cloneCell(c0_);n.r+=dr;n.c+=dc;if(n.r>1048575||n.c>16383)continue;/* 6.10.12: לא מחוץ לגיליון */n.mod=true;delete n.el;delete n.sidx;
        if(n.f&&!cl.cut)n.f=moveFormula(n.f,dr,dc);else if(n.f){n.f=cutRefs(n.f,src.name,sh.name,src.name,cl.sel,sh.name,dr,dc,true);delete n.ast;}/* 6.10.14: גם באותו גיליון: הפניה לתוך הטווח שנגזר זזה איתו */moveArr(n,dr,dc);if(n.array)X.formulaTouched=true;/* 6.10.11: נוסחת מערך לא מחושבת כאן: Excel יחשב אותה בפתיחה */sh.cells.set(key(n.r,n.c),n);sh.maxR=Math.max(sh.maxR,n.r);sh.maxC=Math.max(sh.maxC,n.c);}
      if(cl.cut)src.merges=src.merges.filter(m=>!cl.merges.some(x=>x.r1===m.r1&&x.c1===m.c1));/* 6.10.14: גם באותו גיליון המיזוג עוזב את המקור */
      for(const m of cl.merges){const nm={r1:m.r1+dr,r2:m.r2+dr,c1:m.c1+dc,c2:m.c2+dc};if(nm.r2>1048575||nm.c2>16383)continue;sh.merges=sh.merges.filter(x=>!(x.r2>=nm.r1&&x.r1<=nm.r2&&x.c2>=nm.c1&&x.c1<=nm.c2));sh.merges.push(nm);}
    },cl.cut||cl.si!==X.si);/* 6.10.14: בגזירה כל החוברת נשמרת ל"ביטול" (שמות, אימות, תרשימים) */
    if(cl.cut)X.clip=null;
    X.sel={r1:r0,c1:c0,r2:r0+cl.sel.r2-cl.sel.r1,c2:c0+cl.sel.c2-cl.sel.c1};paintSel();return;
  }
  const rows=parseTsv(text);if(!rows.length)return;
  change(()=>{rows.forEach((row,i)=>row.forEach((v,j)=>putValue(sh,r0+i,c0+j,v)));});
  X.sel={r1:r0,c1:c0,r2:r0+rows.length-1,c2:c0+rows.reduce((m,r)=>Math.max(m,r.length),1)-1};paintSel();
}

/* ---------- editing a cell ---------- */
function startEdit(text,typed){
  const{r,c}=X.act;const td=tdOf(r,c);if(!td){scrollToCell(r,c);}
  const t2=tdOf(r,c);if(!t2)return;
  const rc=t2.getBoundingClientRect(),e=q('xeEdit');const cell=cellAt(cur(),r,c);const d=descOf(X.st.st,cell?cell.s:0);
  X.editing={r,c,typed:!!typed,orig:rawText(cell)};
  Object.assign(e.style,{position:'fixed',left:rc.left+'px',top:rc.top+'px',minWidth:Math.max(rc.width,60)+'px',width:Math.max(rc.width,60)+'px',height:Math.max(rc.height,22)+'px',
    fontFamily:`'${d.font.name}',Arial,sans-serif`,fontSize:(d.font.sz*X.zoom)+'pt',fontWeight:d.font.b?'700':'400',direction:cur().rtl?'rtl':'ltr',textAlign:'start'});
  e.hidden=false;e.value=text===undefined?X.editing.orig:text;e.focus();const n=e.value.length;e.setSelectionRange(n,n);
  q('xeFx').value=e.value;growEdit();
}
function growEdit(){const e=q('xeEdit');if(e.hidden)return;e.style.width='1px';e.style.width=Math.max(parseFloat(e.style.minWidth),e.scrollWidth+8)+'px';e.style.height='auto';e.style.height=Math.max(22,e.scrollHeight)+'px';}
function commitEdit(move){
  const ed=X.editing;if(!ed)return false;const e=q('xeEdit');const v=e.hidden?q('xeFx').value:e.value;
  X.editing=null;e.hidden=true;
  if(v!==ed.orig){const d=dvAt(cur(),ed.r,ed.c);
    if(d&&d.showErr&&v!==''&&v[0]!=='='&&!dvCheck(d,v)){q('xeWrap').focus({preventScroll:true});paintSel();dvFail(d,ed,v,move);return true;}
    setInput(ed.r,ed.c,v);}
  q('xeWrap').focus({preventScroll:true});
  if(move)moveAct(...move);else paintSel();
  return true;
}
function dvFail(d,ed,v,move){
  const msg=esc(d.err||'הערך שהוקלד לא מתאים להגבלות שהוגדרו לתא הזה.'+(d.type==='list'?' אפשר לבחור מהרשימה בחץ שליד התא.':''));const t=esc(d.errT||'ערך לא תקין');
  if(d.style==='information'){setInput(ed.r,ed.c,v);hint(d.err||'הערך לא תואם להגבלות');if(move)moveAct(...move);return;}
  if(d.style==='warning'){ask(t,msg+'<br>להשאיר את הערך בכל זאת?',[{v:'x',l:'לא'},{v:'ok',l:'כן',cls:'pri'}]).then(a=>{if(a==='ok'){setInput(ed.r,ed.c,v);if(move)moveAct(...move);}else{select(ed.r,ed.c);startEdit(v,true);}});return;}
  ask(t,msg,[{v:'x',l:'ביטול'},{v:'retry',l:'ניסיון חוזר',cls:'pri'}]).then(a=>{select(ed.r,ed.c);if(a==='retry')startEdit(v,true);});
}
function cancelEdit(){if(!X.editing)return;X.editing=null;q('xeEdit').hidden=true;q('xeWrap').focus({preventScroll:true});paintSel();}
function moveAct(dr,dc,extend){
  const sh=cur();
  if(extend){const cu=X.cursor||X.act;select(cu.r+dr,cu.c+dc,true);return;}
  let{r,c}=X.act;const m=mergeAt(sh,r,c);
  if(m){if(dr>0)r=m.r2;if(dc>0)c=m.c2;}
  select(r+dr,c+dc);
}
function jump(dr,dc,extend){
  const sh=cur();const cu=extend?(X.cursor||X.act):X.act;let r=cu.r,c=cu.c;
  const has=(a,b)=>{const x=cellAt(sh,a,b);return!!x&&(x.v!==null&&x.v!==''||!!x.f);};
  const lim=dr?Math.max(sh.maxR,r):Math.max(sh.maxC,c);
  const step=()=>{r+=dr;c+=dc;};
  if(has(r,c)&&has(r+dr,c+dc)){while(r+dr>=0&&c+dc>=0&&has(r+dr,c+dc))step();}
  else{step();while(r>=0&&c>=0&&(dr?r:c)<=lim&&!has(r,c))step();if((dr?r:c)>lim||r<0||c<0){r=Math.max(0,Math.min(r,dr?lim:r));c=Math.max(0,Math.min(c,dc?lim:c));}}
  select(Math.max(0,r),Math.max(0,c),extend);
}

/* ---------- find ---------- */
function findNext(){
  const qs=q('xeFindIn').value.toLowerCase();if(!qs)return;const sh=cur();
  const list=[...sh.cells.values()].sort((a,b)=>a.r-b.r||a.c-b.c);const{r,c}=X.act;
  const hit=list.find(x=>(x.r>r||(x.r===r&&x.c>c))&&display(X.si,x,x.r,x.c).t.toLowerCase().includes(qs))||list.find(x=>display(X.si,x,x.r,x.c).t.toLowerCase().includes(qs));
  if(hit)select(hit.r,hit.c);else hint('לא נמצא');
}

/* ---------- pop-up menus and dialogs ---------- */
function pop(anchor,html,onPick){
  const p=q('xePop');p.innerHTML=html;p.hidden=false;X.popFor=anchor;const a=anchor.getBoundingClientRect();
  let x=a.right-p.offsetWidth;if(x<6)x=6;if(x+p.offsetWidth>innerWidth-6)x=innerWidth-6-p.offsetWidth;let y=a.bottom+4;if(y+p.offsetHeight>innerHeight-6)y=Math.max(6,a.top-p.offsetHeight-4);
  p.style.left=x+'px';p.style.top=y+'px';p.onmousedown=e=>{if(!e.target.closest('input'))e.preventDefault();};
  p.onclick=e=>{const b=e.target.closest('[data-v]');if(!b)return;closePop();onPick(b.dataset.v);};return p;
}
function closePop(){const p=q('xePop');if(p.hidden)return;p.hidden=true;p.innerHTML='';X.popFor=null;}
const pal=(list,none)=>`<div class="pal">${list.map(c=>`<button type="button" data-v="${c}" title="#${c}" style="background:#${c}"></button>`).join('')}</div>${none?`<div class="sep"></div><button type="button" class="mi" data-v="none">${none}</button>`:''}`;
function setColor(h){X.color=h;q('xeRibbon').querySelector('[data-bar=color]').style.background='#'+(h||'000000');style({font:{color:h||'000000'}});}
function setFill(h){X.fill=h;q('xeRibbon').querySelector('[data-bar=fill]').style.background=h?'#'+h:'transparent';style({bg:h});}
function openPop(kind,btn){
  if(X.popFor===btn){closePop();return;}
  if(kind.startsWith('fn-')){
    const k=kind.slice(3),it=n=>`<button type="button" class="mi fn" data-v="${n}"><b dir="ltr">${n}</b><small>${FN_HELP[n]||''}</small></button>`;
    let html;
    if(k==='auto')html=['SUM','AVERAGE','COUNT','MAX','MIN'].map(it).join('');
    else if(k==='all')html=`<input class="fnq" placeholder="חיפוש פונקציה…" aria-label="חיפוש פונקציה" dir="auto"><div class="fnl">${Object.keys(FN_HELP).sort().map(it).join('')}</div>`;
    else{const c=FN_CATS.find(x=>x[0]===k);html=c?c[2].filter(n=>FN_HELP[n]).map(it).join(''):'';}
    const auto=k==='auto';
    pop(btn,`<div class="fnpop">${html}</div>`,v=>{if(auto){commitEdit();const s=X.sel;if(v==='SUM')return autoSum();
        const sh=cur();let {r,c}=X.act;let a=r-1;const num=(rr,cc)=>{const x=cellAt(sh,rr,cc);return x&&(typeof x.v==='number'||x.f);};
        if(s.r2>s.r1||s.c2>s.c1){change(()=>{for(let cc=s.c1;cc<=s.c2;cc++)putValue(sh,s.r2+1,cc,`=${v}(${refOf(s.r1,cc)}:${refOf(s.r2,cc)})`);});select(s.r2+1,s.c1);return;}
        while(a>=0&&num(a,c))a--;if(a<r-1){setInput(r,c,`=${v}(${refOf(a+1,c)}:${refOf(r-1,c)})`);select(r+1,c);return;}
        return insertFn(v);}
      insertFn(v);});
    const pp=q('xePop');const inp=pp.querySelector('.fnq');
    if(inp){setTimeout(()=>inp.focus(),30);inp.oninput=()=>{const w=inp.value.trim().toUpperCase(),he=inp.value.trim();for(const b of pp.querySelectorAll('.fnl button'))b.hidden=!!w&&!(b.dataset.v.includes(w)||(FN_HELP[b.dataset.v]||'').includes(he));};
      inp.onkeydown=e=>{e.stopPropagation();if(e.key==='Enter'){const f=[...pp.querySelectorAll('.fnl button')].find(b=>!b.hidden);if(f)f.click();}else if(e.key==='Escape')closePop();};}
    return;
  }
  if(kind==='cf'){const it=(v,l)=>`<button type="button" class="mi" data-v="${v}">${l}</button>`;
    pop(btn,`<h4>סימון תאים לפי כלל</h4>${it('gt','גדול מ…')}${it('lt','קטן מ…')}${it('between','בין…')}${it('eq','שווה ל…')}${it('text','טקסט שמכיל…')}${it('dup','ערכים כפולים…')}
      <div class="sep"></div><h4>עליונים ותחתונים</h4>${it('top','10 העליונים…')}${it('bottom','10 התחתונים…')}${it('above','מעל הממוצע')}${it('below','מתחת לממוצע')}
      <div class="sep"></div><h4>פסי נתונים</h4><div class="cfbars">${BARS.map(([c,l])=>`<button type="button" data-v="bar:${c}" title="${l}" aria-label="פסי נתונים ${l}"><i style="background:linear-gradient(to left,#${c} 0,#${c} 70%,#fff 70%)"></i></button>`).join('')}</div>
      <h4>סולמות צבעים</h4><div class="cfbars">${SCALES.map(([v,l,cs])=>`<button type="button" data-v="sc:${v}" title="${l}" aria-label="${l}"><i style="background:linear-gradient(to left,${cs.map(c=>'#'+c).join(',')})"></i></button>`).join('')}</div>
      <div class="sep"></div>${it('formula','כלל לפי נוסחה…')}<div class="sep"></div>${it('clrSel','ניקוי הכללים מהתאים המסומנים')}${it('clrAll','ניקוי הכללים מכל הגיליון')}${it('manage','ניהול הכללים…')}`,v=>cfPick(v));return;}
  if(kind==='hide'){const it=(v,l)=>`<button type="button" class="mi" data-v="${v}">${l}</button>`;
    pop(btn,`${it('hr','הסתרת השורות המסומנות')}${it('sr','הצגת שורות מוסתרות')}<div class="sep"></div>${it('hc','הסתרת העמודות המסומנות')}${it('sc','הצגת עמודות מוסתרות')}`,v=>{({hr:()=>hideSel('r'),sr:()=>unhideSel('r'),hc:()=>hideSel('c'),sc:()=>unhideSel('c')})[v]();});return;}
  if(kind==='color')pop(btn,`<h4>צבע גופן</h4>${pal(COLORS,'אוטומטי (שחור)')}`,v=>setColor(v==='none'?null:v));
  else if(kind==='fill')pop(btn,`<h4>צבע מילוי</h4>${pal(FILLS,'ללא מילוי')}`,v=>setFill(v==='none'?null:v));
  else if(kind==='margins'){const M=[['normal','רגילים','1.91 למעלה ולמטה, 1.78 בצדדים',.75,.7],['wide','רחבים','2.54 מכל צד',1,1],['narrow','צרים','1.91 למעלה ולמטה, 0.64 בצדדים',.75,.25]];
    pop(btn,M.map(m=>`<button type="button" class="mi" data-v="${m[0]}"><b>${m[1]}</b><small style="margin-inline-start:auto;color:#5D6982">${m[2]} ס״מ</small></button>`).join('')+'<div class="sep"></div><button type="button" class="mi" data-v="custom">שוליים מותאמים…</button>',v=>{
      if(v==='custom')return marginsDialog();const m=M.find(x=>x[0]===v);setPage({t:m[3],b:m[3],l:m[4],r:m[4]});});}
  else if(kind==='orient'){const l=cur().page.orient==='landscape';pop(btn,`<button type="button" class="mi${!l?' on':''}" data-v="portrait">לאורך</button><button type="button" class="mi${l?' on':''}" data-v="landscape">לרוחב</button>`,v=>setPage({orient:v}));}
  else if(kind==='paper')pop(btn,[9,1,5,11,8].map(k=>`<button type="button" class="mi" data-v="${k}"><b>${PAPER[k][0]}</b><small style="margin-inline-start:auto;color:#5D6982">${(PAPER[k][1]*2.54).toFixed(1)} × ${(PAPER[k][2]*2.54).toFixed(1)} ס״מ</small></button>`).join(''),v=>setPage({paper:+v}));
  else if(kind==='fit')pop(btn,[['none','בלי התאמה','מודפס בגודל הרגיל'],['w','כל העמודות בעמוד אחד','לרוחב עמוד אחד'],['all','כל הגיליון בעמוד אחד','מוקטן כדי להיכנס לעמוד']].map(x=>`<button type="button" class="mi" data-v="${x[0]}"><b>${x[1]}</b><small style="margin-inline-start:auto;color:#5D6982">${x[2]}</small></button>`).join(''),v=>{
    if(v==='none')setPage({fit:false,scale:100});else if(v==='w')setPage({fit:true,fw:1,fh:0});else setPage({fit:true,fw:1,fh:1});});
  else if(kind==='freeze')pop(btn,[['top','הקפאת השורה העליונה'],['first','הקפאת העמודה הראשונה'],['here','הקפאה עד התא הנבחר'],['none','ביטול ההקפאה']].map(x=>`<button type="button" class="mi" data-v="${x[0]}">${x[1]}</button>`).join(''),v=>{
    const sh=cur();sh.freeze=v==='top'?{r:1,c:0}:v==='first'?{r:0,c:1}:v==='here'?{r:X.act.r,c:X.act.c}:null;if(sh.freeze&&!sh.freeze.r&&!sh.freeze.c)sh.freeze=null;
    sh.viewDirty=true;touch();q('xeWrap').scrollTop=0;render();});
  else if(kind==='borders')pop(btn,[['all','כל הגבולות'],['outside','גבולות חיצוניים'],['thick','גבול חיצוני עבה'],['top','גבול עליון'],['bottom','גבול תחתון'],['dbottom','גבול תחתון כפול'],['none','בלי גבולות']].map(([v,l])=>`<button type="button" class="mi" data-v="${v}">${l}</button>`).join(''),v=>borders(v));
}
function marginsDialog(){
  const p=cur().page;const cm=v=>(v*2.54).toFixed(2);
  dialog(`<h3>שוליים מותאמים (ס״מ)</h3><div style="display:grid;grid-template-columns:auto 1fr;gap:8px 12px;align-items:center;margin-top:8px">
    ${[['t','למעלה'],['b','למטה'],['r','ימין'],['l','שמאל']].map(([k,l])=>`<label for="xeM${k}" style="font-size:13px;color:#5D6982">${l}</label><input id="xeM${k}" type="number" step="0.1" min="0" dir="ltr" value="${cm(p[k])}" style="height:34px;border:1px solid #CBD3DF;border-radius:8px;padding:0 10px;font:inherit">`).join('')}</div>
    <div class="acts"><button type="button" data-a="x">ביטול</button><button type="button" class="pri" data-a="ok">אישור</button></div>`,a=>{});
  const inn=q('xeDlg').firstElementChild;const vals={};
  inn.querySelectorAll('input').forEach(i=>i.oninput=()=>{vals[i.id.slice(3)]=Math.max(0,(+i.value||0)/2.54);});
  inn.onclick=e=>{const b=e.target.closest('[data-a]');if(!b)return;const ok=b.dataset.a==='ok';q('xeDlg').hidden=true;X.dlgOpen=false;inn.innerHTML='';if(ok&&Object.keys(vals).length)setPage(vals);q('xeWrap').focus();};
}
function dialog(html,onAct){
  const d=q('xeDlg'),inn=d.firstElementChild;inn.innerHTML=html;d.hidden=false;X.dlgOpen=true;
  const close=()=>{d.hidden=true;X.dlgOpen=false;inn.innerHTML='';q('xeWrap').focus({preventScroll:true});};
  inn.onclick=e=>{const b=e.target.closest('[data-a]');if(!b)return;close();onAct(b.dataset.a);};
  inn.onkeydown=e=>{if(e.key==='Escape'){e.preventDefault();close();onAct('x');}};
  setTimeout(()=>{const f=inn.querySelector('button.pri')||inn.querySelector('button');if(f)f.focus();},30);
}
function ask(title,text,btns){return new Promise(res=>dialog(`<h3>${title}</h3><p>${text}</p><div class="acts">${btns.map(b=>`<button type="button" data-a="${b.v}" class="${b.cls||''}">${b.l}</button>`).join('')}</div>`,a=>res(a==='x'?null:a)));}

/* ---------- ribbon state ---------- */
function updateUI(){
  if(!X)return;const sh=cur(),s=X.sel,a=X.act;const cell=cellAt(sh,a.r,a.c);const d=descOf(X.st.st,cell?cell.s:0);const rb=q('xeRibbon');
  q('xeRef').value=s.r1===s.r2&&s.c1===s.c2||mergeAt(sh,a.r,a.c)&&!(s.r2>mergeAt(sh,a.r,a.c).r2||s.c2>mergeAt(sh,a.r,a.c).c2)?refOf(a.r,a.c):rangeStr(s);
  if(!X.editing&&document.activeElement!==q('xeFx'))q('xeFx').value=rawText(cell);
  const press=(cmd,on)=>rb.querySelectorAll(`[data-cmd="${cmd}"]`).forEach(b=>b.setAttribute('aria-pressed',on?'true':'false'));
  press('bold',d.font.b);press('italic',d.font.i);press('underline',!!d.font.u);press('strike',d.font.strike);
  press('right',d.h==='right');press('center',d.h==='center'||d.h==='centerContinuous');press('left',d.h==='left');
  press('vtop',d.v==='top');press('vmid',d.v==='center');press('vbot',!d.v||d.v==='bottom');press('wrap',d.wrap);press('merge',!!mergeAt(sh,a.r,a.c));
  const f=rb.querySelector('[data-in=font]');if(![...f.options].some(o=>o.value===d.font.name))f.append(new Option(d.font.name,d.font.name));f.value=d.font.name;
  const z=rb.querySelector('[data-in=size]');if(document.activeElement!==z)z.value=d.font.sz;
  const fm=rb.querySelector('[data-in=fmt]');const known=FMTS.find(x=>x[0]===d.fmt);fm.value=known?d.fmt:'__custom';
  press('gridlines',sh.grid);press('headings',sh.headings!==false);press('formulas',sh.formulas);press('breaks',sh.breaks);press('printGrid',sh.page.grid);press('centerH',sh.page.hc);
  const sc=rb.querySelector('[data-in=scale]');if(sc&&document.activeElement!==sc)sc.value=sh.page.fit?'':Math.round(sh.page.scale||100);
  rb.querySelector('[data-cmd=paClear]').disabled=!sh.printArea;
  const F=filterOf(sh);press('filter',!!F);rb.querySelector('[data-cmd=fclear]').disabled=!(F&&F.cols.size);rb.querySelector('[data-cmd=freapply]').disabled=!F;
  rb.querySelector('[data-cmd=undo]').disabled=X.hi<0;rb.querySelector('[data-cmd=redo]').disabled=X.hi>=X.hist.length-1;
  // sum, average and count of the selection
  let n=0,sum=0,cnt=0;if((s.r2-s.r1+1)*(s.c2-s.c1+1)>1){for(const c of sh.cells.values())if(c.r>=s.r1&&c.r<=s.r2&&c.c>=s.c1&&c.c<=s.c2){const v=c.f?valueOf(X.si,c.r,c.c):c.v;if(v!==null&&v!==''&&v!==undefined)cnt++;if(typeof v==='number'){n++;sum+=v;}}}
  let pages=sh.breaks&&X.brk?`עמודים להדפסה: ${X.brk.pages}   `:'';
  if(F&&F.cols.size){let tot=0,shown=0;for(let r=F.r1+1;r<=F.r2;r++){tot++;if(!(sh.rows.get(r)||{}).hidden)shown++;}pages=`נמצאו ${shown} מתוך ${tot} רשומות   `+pages;}
  q('xeStat').textContent=pages+(n>1?`ממוצע: ${fmtGeneral(+(sum/n).toFixed(10))}   ספירה: ${cnt}   סכום: ${fmtGeneral(+sum.toFixed(10))}`:(cnt>1?`ספירה: ${cnt}`:''));
}
function buildTabs(){
  const box=q('xeSheets');box.innerHTML='';
  X.st.sheets.forEach((sh,i)=>{if(sh.hidden)return;const b=document.createElement('button');b.type='button';b.textContent=sh.name;b.className=i===X.si?'on':'';b.onclick=()=>switchSheet(i);box.append(b);});
  const add=document.createElement('button');add.type='button';add.className='add';add.title='גיליון חדש';add.setAttribute('aria-label','גיליון חדש');add.textContent='+';add.onclick=addSheet;box.append(add);
}
function switchSheet(i){commitEdit();X.si=i;X.chartSel=null;X.more=[];X.sel={r1:0,c1:0,r2:0,c2:0};X.act={r:0,c:0};q('xeWrap').scrollTop=0;q('xeWrap').scrollLeft=0;buildTabs();render();q('xeWrap').focus({preventScroll:true});}
function addSheet(){
  // 6.10.9: גיליון חדש משנה את קובצי החוברת מחוץ להיסטוריה: העותקים הישנים לא יחזרו עליו, ו"בצע שוב" שאחריו נמחק
  dropExt();X.hist.splice(X.hi+1);
  const st=X.st;let n=st.sheets.length+1;const base=st.heb?'גיליון':'Sheet';while(st.sheets.some(s=>String(s.name).toLowerCase()===(base+n).toLowerCase()))n++;/* 6.10.13: Excel לא מבחין בין sheet1 ל-Sheet1 */
  let k=1;while(st.files.has(`xl/worksheets/sheet${k}.xml`))k++;const path=`xl/worksheets/sheet${k}.xml`;
  put(st.files,path,XML_HEAD+`<worksheet xmlns="${S}" xmlns:r="${NS.r}"><sheetViews><sheetView ${st.heb?'rightToLeft="1" ':''}workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/><sheetData/><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>`);
  ctOverride(st.files,path,OX+'spreadsheetml.worksheet+xml');
  const rid=addRel(st.files,st.wbPart,RT_SHEET,path.replace(/^xl\//,''));
  const sheetsEl=kid(st.wbDoc.documentElement,'sheets');const ids=kids(sheetsEl,'sheet').map(s=>+s.getAttribute('sheetId')||0);
  const el=sNew(st.wbDoc,'sheet',{name:base+n,sheetId:Math.max(0,...ids)+1});el.setAttributeNS(NS.r,'r:id',rid);sheetsEl.append(el);X.wbDirty=true;
  const sh=readSheet(st.files,path,st.sst);sh.name=base+n;sh.el=el;sh.wbIndex=kids(sheetsEl,'sheet').length-1;sh.dirty=true;st.sheets.push(sh);X.dirty=true;markDirty();switchSheet(st.sheets.length-1);
}

/* ---------- commands ---------- */
const CMD={
  undo,redo,
  chart:()=>chartDialog(),chart_col:()=>{X.chartType='col';chartDialog();},chart_bar:()=>{X.chartType='bar';chartDialog();},chart_line:()=>{X.chartType='line';chartDialog();},
  chart_area:()=>{X.chartType='area';chartDialog();},chart_pie:()=>{X.chartType='pie';chartDialog();},chart_doughnut:()=>{X.chartType='doughnut';chartDialog();},
  copy:()=>{const t=doCopy(false);navigator.clipboard&&navigator.clipboard.writeText(t).catch(()=>{});hint('הועתק');},
  cut:()=>{const t=doCopy(true);navigator.clipboard&&navigator.clipboard.writeText(t).catch(()=>{});},
  paste:async()=>{try{const t=await navigator.clipboard.readText();if(t)doPaste(t);}catch(_){hint('הדבקה: Ctrl+V');}},
  bold:()=>toggleFont('b'),italic:()=>toggleFont('i'),underline:()=>toggleFont('u'),strike:()=>toggleFont('strike'),
  grow:()=>{const z=actDesc().font.sz;style({font:{sz:SIZES.find(x=>x>z)||z+2}});},shrink:()=>{const z=actDesc().font.sz;style({font:{sz:[...SIZES].reverse().find(x=>x<z)||Math.max(1,z-1)}});},
  borders:()=>borders('all'),fill:()=>setFill(X.fill===undefined?'FFFF00':X.fill),color:()=>setColor(X.color===undefined?'C00000':X.color),
  vtop:()=>style({al:{v:'top'}}),vmid:()=>style({al:{v:'center'}}),vbot:()=>style({al:{v:null}}),
  wrap:()=>style({al:{wrap:!actDesc().wrap}}),
  right:()=>style({al:{h:actDesc().h==='right'?null:'right'}}),center:()=>style({al:{h:actDesc().h==='center'?null:'center'}}),left:()=>style({al:{h:actDesc().h==='left'?null:'left'}}),
  merge:toggleMerge,
  pct:()=>setFmt('0%'),thou:()=>setFmt('#,##0'),decP:()=>decimals(1),decM:()=>decimals(-1),
  rowIns:insRows,colIns:insCols,rowDel:delRows,colDel:delCols,
  sum:autoSum,sortAZ:()=>sortSel(false),sortZA:()=>sortSel(true),
  clear:()=>{change(()=>{eachSelCell(c=>{c.s=0;c.mod=true;});X.st.st.css=null;});},
  find:()=>{q('xeFind').hidden=false;q('xeFindIn').focus();q('xeFindIn').select();},
  zin:()=>setZoom(X.zoom+.1),zout:()=>setZoom(X.zoom-.1),z100:()=>setZoom(1),
  zsel:()=>{const sh=cur(),g=geo(sh),s=X.sel,w=q('xeWrap');let tw=0;for(let c=s.c1;c<=s.c2;c++)tw+=g.cw[c]||colPx(sh,c);const th=g.top[Math.min(s.r2+1,g.rows)]-g.top[s.r1];
    setZoom(Math.min((w.clientWidth-60)/Math.max(40,tw),(w.clientHeight-40)/Math.max(20,th)));select(s.r1,s.c1);},
  headings:()=>{const sh=cur();sh.headings=sh.headings===false;sh.viewDirty=true;touch();render();},
  formulas:()=>{const sh=cur();sh.formulas=!sh.formulas;sh.viewDirty=true;touch();render();},
  breaks:()=>{const sh=cur();sh.breaks=!sh.breaks;render();},
  printGrid:()=>{const sh=cur();sh.page.grid=!sh.page.grid;sh.pageDirty=true;touch();updateUI();},
  centerH:()=>{const sh=cur();sh.page.hc=!sh.page.hc;sh.pageDirty=true;touch();updateUI();},
  paSet:()=>{const sh=cur();const s=X.sel;if(s.r1===s.r2&&s.c1===s.c2)return hint('סמנו קודם את התאים שיודפסו');sh.printArea={...s};sh.paDirty=true;sh.breaks=true;touch();render();hint('אזור ההדפסה: '+rangeStr(s));},
  paClear:()=>{const sh=cur();if(!sh.printArea)return;sh.printArea=null;sh.paDirty=true;touch();render();},
  print:printSheet,
  filter:toggleFilter,fclear:clearFilters,freapply:reapplyFilter,dv:dvDialog,dups:removeDups,rowH:()=>sizeDialog('r'),colW:()=>sizeDialog('c'),
  gridlines:()=>{const sh=cur();sh.grid=!sh.grid;sh.gridChanged=true;sh.dirty=true;X.dirty=true;markDirty();render();X.root.querySelectorAll('[data-cmd=gridlines]').forEach(b=>b.setAttribute('aria-pressed',sh.grid));}
};
function touch(){const sh=cur();sh.dirty=true;X.dirty=true;markDirty();}
function setPage(ch){const sh=cur();Object.assign(sh.page,ch);sh.pageDirty=true;touch();if(!sh.breaks)sh.breaks=true;render();}

// printing happens in a separate frame that holds only the document, so nothing else on the page can hide it
async function printFrame(html,title){
  const old=document.getElementById('smPrintFrame');if(old)old.remove();
  const fr=document.createElement('iframe');fr.id='smPrintFrame';fr.setAttribute('aria-hidden','true');fr.title=title||'';
  fr.style.cssText='position:fixed;right:0;bottom:0;width:1px;height:1px;border:0;opacity:0;pointer-events:none';
  document.body.append(fr);const d=fr.contentDocument;d.open();d.write(html);d.close();
  try{await Promise.race([d.fonts&&d.fonts.ready,new Promise(r=>setTimeout(r,2500))]);}catch(_){}
  await Promise.all([...d.images].map(i=>i.complete?0:new Promise(r=>{i.onload=i.onerror=r;setTimeout(r,3000);})));
  await new Promise(r=>setTimeout(r,60));
  const w=fr.contentWindow;w.addEventListener('afterprint',()=>setTimeout(()=>fr.remove(),300));
  if(window.__smPrintHook)window.__smPrintHook(w);else{w.focus();w.print();}
}
async function printSheet(){
  if(X.editing)commitEdit();
  const sh=cur(),g=geo(sh),A=printArea(sh),p=sh.page;
  const cols=[];for(let c=A.c1;c<=A.c2;c++)if(colPx(sh,c)>4)cols.push(c);
  const o={lead:0,headH:0,left:new Map(),fc:0,fr:0,brk:null,print:true};
  const ink=inkOf(sh),used=new Set();/* 6.10.14: העמודות שיש בהן משהו להדפיס */
  for(const c of sh.cells.values())if(c.r>=A.r1&&c.r<=A.r2&&c.c>=A.c1&&c.c<=A.c2&&ink(c))used.add(c.c);
  for(const m of [...sh.merges,...[...(sh.pics||[]),...(sh.charts||[])].filter(x=>x.from&&x.to).map(x=>({c1:x.from.c,c2:x.to.c}))])for(let c=m.c1;c<=Math.min(m.c2,m.c1+200);c++)used.add(c);
  /* 6.10.14: גם שורות: בלי אזור הדפסה מוגדר, עמוד של שורות ריקות בין התוכן לתא רחוק לא נבנה (אזור מוגדר מודפס כמו שהוא) */
  const usedR=new Set();if(!sh.printArea){for(const c of sh.cells.values())if(c.r>=A.r1&&c.r<=A.r2&&c.c>=A.c1&&c.c<=A.c2&&ink(c))usedR.add(c.r);
    for(const m of [...sh.merges,...[...(sh.pics||[]),...(sh.charts||[])].filter(x=>x.from&&x.to).map(x=>({r1:x.from.r,r2:x.to.r}))])for(let r=m.r1;r<=Math.min(m.r2,m.r1+200);r++)usedR.add(r);}
  const ur=[...usedR].sort((a,b)=>a-b);
  const totW=cols.reduce((a,c)=>a+colPx(sh,c),0),totH=g.top[Math.min(A.r2+1,g.rows)]-g.top[Math.min(A.r1,g.rows)];
  // the page turns sideways in the print window too, so both layouts are prepared and the window shows the one chosen
  const variant=or=>{
    let [,w,h]=PAPER[p.paper]||PAPER[9];if(or==='landscape')[w,h]=[h,w];
    const pw=(w-p.l-p.r)*96,ph=(h-p.t-p.b)*96;
    const scale=p.fit?Math.min(1,p.fw?pw/Math.max(1,totW):1,p.fh?ph/Math.max(1,totH):1):(p.scale||100)/100;
    const groups=[];let cur2=[],acc=0;const ew=pw/scale;
    for(const c of cols){const x=colPx(sh,c);if(acc+x>ew&&cur2.length){groups.push(cur2);cur2=[];acc=0;}cur2.push(c);acc+=x;}if(cur2.length)groups.push(cur2);
    /* 6.10.14: עמוד בלי שום דבר מודפס לא נבנה, כמו ב-Excel שלא מדפיס עמודים ריקים (ותקרה של 400 עמודים לרוחב) */
    const gp=groups.filter(gr=>gr.some(c=>used.has(c))).slice(0,400);if(gp.length)groups.splice(0,groups.length,...gp);else groups.splice(1);
    let runs=[[A.r1,A.r2]];
    if(!sh.printArea){const eh=ph/scale,rg=[];let s=A.r1;acc=0;for(let r=A.r1;r<=A.r2;r++){const x=rowPx(sh,r);if(acc+x>eh&&acc>0){rg.push([s,r-1]);s=r;acc=0;}acc+=x;}rg.push([s,A.r2]);
      runs=[];let pi=0;for(const [a,b] of rg){while(pi<ur.length&&ur[pi]<a)pi++;if(!(pi<ur.length&&ur[pi]<=b))continue;const l=runs[runs.length-1];if(l&&l[1]===a-1)l[1]=b;else runs.push([a,b]);}
      if(!runs.length)runs=[rg[0]];}/* 6.10.14: רצף של עמודי שורות שיש בהם משהו נבנה יחד, ועמוד ריק באמצע מדולג */
    return`<div class="pv ${or}">${groups.map((vis,i)=>runs.map(([ra,rb],j)=>`<table style="direction:${sh.rtl?'rtl':'ltr'};zoom:${scale};${p.hc?'margin:0 auto;':''}${i||j?'break-before:page;':''}"><colgroup>${vis.map(c=>`<col style="width:${colPx(sh,c)}px">`).join('')}</colgroup><tbody>${rowsHtml(sh,g,ra,rb,vis,o)}</tbody></table>`).join('')).join('')}</div>`;
  };
  const html=`<!doctype html><html lang="he" dir="${sh.rtl?'rtl':'ltr'}"><head><meta charset="utf-8"><base href="${esc(location.href)}"><title>${esc(fileName())}</title><style>
@page{margin:${p.t}in ${p.r}in ${p.b}in ${p.l}in;${p.orient==='landscape'?'size:landscape;':''}}
html,body{margin:0;padding:0;background:#fff}*{-webkit-print-color-adjust:exact;print-color-adjust:exact}
table{border-collapse:collapse;table-layout:fixed;font:11pt Arial,sans-serif;color:#000}
td{padding:0 3px;white-space:nowrap;overflow:hidden;vertical-align:bottom;line-height:1.2;${p.grid?'border:1px solid #BFBFBF;':''}}
td.w{white-space:pre-wrap}td>div{overflow:hidden}tr{break-inside:avoid}
@media (orientation:portrait){.pv.landscape{display:none}}@media (orientation:landscape){.pv.portrait{display:none}}
</style></head><body>${variant('portrait')}${variant('landscape')}</body></html>`;
  await printFrame(html,fileName());
}
function setZoom(z){X.zoom=Math.max(.5,Math.min(2,Math.round(z*10)/10));q('xeZoomV').textContent=Math.round(X.zoom*100)+'%';q('xeZoom').value=Math.round(X.zoom*100);render();}

/* ---------- events ---------- */
function cellFromEvent(e){const td=e.target.closest&&e.target.closest('td[data-r]');if(!td)return null;return{r:+(td.dataset.mr??td.dataset.r),c:+(td.dataset.mc??td.dataset.c)};}
function wire(){
  const R=X.root,wrap=q('xeWrap'),rb=q('xeRibbon');
  R.querySelector('.xe-tabs').onclick=e=>{const b=e.target.closest('[data-tab]');if(!b)return;R.querySelectorAll('.xe-tabs [data-tab]').forEach(x=>x.setAttribute('aria-selected',x===b?'true':'false'));R.querySelectorAll('.xpanel').forEach(p=>p.hidden=p.dataset.panel!==b.dataset.tab);};
  R.addEventListener('mousedown',e=>{if(e.target.closest('button.xb'))e.preventDefault();});
  R.addEventListener('click',e=>{const b=e.target.closest('[data-cmd]');if(!b||b.disabled)return;if(b.dataset.pop){openPop(b.dataset.pop,b);return;}closePop();commitEdit();const f=CMD[b.dataset.cmd];if(f)f();});
  rb.querySelector('[data-in=font]').onchange=e=>{style({font:{name:e.target.value}});wrap.focus();};
  const sz=rb.querySelector('[data-in=size]');const apply=()=>{const v=parseFloat(sz.value);if(v>0)style({font:{sz:v}});};
  sz.onchange=apply;sz.onkeydown=e=>{if(e.key==='Enter'){e.preventDefault();apply();wrap.focus();}};
  const sc=rb.querySelector('[data-in=scale]');sc.onchange=()=>{const v=Math.max(10,Math.min(400,+sc.value||100));setPage({fit:false,scale:v});};
  sc.onkeydown=e=>{if(e.key==='Enter'){e.preventDefault();sc.onchange();wrap.focus();}};
  rb.querySelector('[data-in=fmt]').onchange=e=>{if(e.target.value!=='__custom')setFmt(e.target.value);wrap.focus();};
  // grid
  let drag=false,hdrDrag=null;
  wrap.addEventListener('mousedown',e=>{
    if(e.button!==0)return;if(e.target.closest('.xfh')){startFill(e);return;}
    const fb=e.target.closest('.xfb');if(fb){e.preventDefault();e.stopPropagation();commitEdit();if(X.popFor===fb){closePop();return;}filterMenu(+fb.dataset.fc,fb);return;}
    const dd=e.target.closest('.xdd');if(dd){e.preventDefault();e.stopPropagation();if(X.popFor===dd){closePop();return;}dvOpen(dd);return;}
    const rzr=e.target.closest('[data-rzr]');if(rzr){startRowResize(e,+rzr.dataset.rzr);return;}
    const rz=e.target.closest('[data-rz]');if(rz){startResize(e,+rz.dataset.rz);return;}
    const th=e.target.closest('th');
    if(th){e.preventDefault();commitEdit();const sh=cur(),g=geo(sh);
      // Ctrl adds another area, like in Excel (A and E for a chart); without it the earlier areas are dropped
      const add=(e.ctrlKey||e.metaKey)&&!th.dataset.all&&!e.shiftKey;X.more=add?[...(X.more||[]),{...X.sel}]:[];
      hdrDrag=th.dataset.col!==undefined?'c':th.dataset.row!==undefined?'r':null;
      if(th.dataset.all){X.act={r:0,c:0};X.anchor={r:0,c:0};X.sel={r1:0,c1:0,r2:Math.max(sh.maxR,0),c2:Math.max(sh.maxC,0)};}
      else if(th.dataset.col!==undefined){const c=+th.dataset.col;if(e.shiftKey){X.sel={r1:0,r2:Math.max(sh.maxR,g.rows-1),c1:Math.min(X.anchor.c,c),c2:Math.max(X.anchor.c,c)};}else{X.act={r:0,c};X.anchor={r:0,c};X.sel={r1:0,r2:Math.max(sh.maxR,0),c1:c,c2:c};}}
      else if(th.dataset.row!==undefined){const r=+th.dataset.row;if(e.shiftKey){X.sel={c1:0,c2:Math.max(sh.maxC,0),r1:Math.min(X.anchor.r,r),r2:Math.max(X.anchor.r,r)};}else{X.act={r,c:0};X.anchor={r,c:0};X.sel={r1:r,r2:r,c1:0,c2:Math.max(sh.maxC,0)};}}
      wrap.focus({preventScroll:true});paintSel();return;}
    const p=cellFromEvent(e);if(!p)return;e.preventDefault();
    if(X.chartSel!=null){X.chartSel=null;paintPics();}
    if(X.editing){if(X.editing.r===p.r&&X.editing.c===p.c)return;commitEdit();}
    wrap.focus({preventScroll:true});
    if((e.ctrlKey||e.metaKey)&&!e.shiftKey){X.more=[...(X.more||[]),{...X.sel}];X.keepMore=true;try{select(p.r,p.c);}finally{X.keepMore=false;}}
    else if(e.shiftKey)select(p.r,p.c,true);else select(p.r,p.c);drag=true;
  });
  wrap.addEventListener('mouseover',e=>{
    if(hdrDrag&&(e.buttons&1)){const th=e.target.closest&&e.target.closest('th[data-col],th[data-row]');if(!th)return;const sh=cur();
      if(hdrDrag==='c'&&th.dataset.col!==undefined){const c=+th.dataset.col,a=X.anchor.c;X.sel={r1:0,r2:Math.max(sh.maxR,0),c1:Math.min(a,c),c2:Math.max(a,c)};paintSel();}
      else if(hdrDrag==='r'&&th.dataset.row!==undefined){const r=+th.dataset.row,a=X.anchor.r;X.sel={c1:0,c2:Math.max(sh.maxC,0),r1:Math.min(a,r),r2:Math.max(a,r)};paintSel();}
      return;}
    if(!drag||!(e.buttons&1)){drag=false;return;}const p=cellFromEvent(e);if(p)select(p.r,p.c,true);});
  X.onUp=()=>{drag=false;hdrDrag=null;};window.addEventListener('mouseup',X.onUp);
  wrap.addEventListener('dblclick',e=>{if(e.target.closest('.xfh')){fillDownAuto();return;}const rz=e.target.closest('[data-rz]');if(rz){autoFit(+rz.dataset.rz);return;}const p=cellFromEvent(e);if(p){select(p.r,p.c);startEdit();}});
  wrap.addEventListener('contextmenu',ctxMenu);
  wrap.addEventListener('wheel',e=>{if(e.ctrlKey||e.metaKey){e.preventDefault();setZoom(X.zoom+(e.deltaY<0?.1:-.1));}},{passive:false});
  const ac=q('xeAc');ac.addEventListener('mousedown',e=>e.preventDefault());ac.addEventListener('click',e=>{const b=e.target.closest('[data-fn]');if(b)fnPick(b.dataset.fn);});
  wrap.addEventListener('scroll',()=>{if(X.editing)commitEdit();closePop();growOnScroll(wrap);renderSoon();},{passive:true});
  const ed=q('xeEdit');ed.addEventListener('input',()=>{q('xeFx').value=ed.value;growEdit();fnSuggest(ed);});ed.addEventListener('blur',()=>{q('xeAc').hidden=true;});
  const fx=q('xeFx');
  fx.addEventListener('focus',()=>{if(!X.editing)X.editing={r:X.act.r,c:X.act.c,typed:false,orig:rawText(cellAt(cur(),X.act.r,X.act.c)),fx:true};});
  fx.addEventListener('input',()=>{const e2=q('xeEdit');if(!e2.hidden)e2.value=fx.value;fnSuggest(fx);});
  fx.addEventListener('keydown',e=>{if(fnKey(e))return;if(e.key==='F4'){e.preventDefault();cycleRef(fx);const e2=q('xeEdit');if(!e2.hidden)e2.value=fx.value;return;}if(e.key==='Enter'){e.preventDefault();const e2=q('xeEdit');e2.hidden=true;commitEdit([1,0]);}else if(e.key==='Escape'){e.preventDefault();fx.value=X.editing?X.editing.orig:'';cancelEdit();}});
  fx.addEventListener('blur',()=>{if(X&&X.editing&&X.editing.fx&&q('xeEdit').hidden){const v=fx.value;const ed2=X.editing;X.editing=null;if(v!==ed2.orig){/* 6.10.13: אותה בדיקת אימות נתונים כמו בהקלדה בתא */const d=dvAt(cur(),ed2.r,ed2.c);if(d&&d.showErr&&v!==''&&v[0]!=='='&&!dvCheck(d,v))dvFail(d,ed2,v);else setInput(ed2.r,ed2.c,v);}}});
  const ref=q('xeRef');ref.addEventListener('keydown',e=>{if(e.key!=='Enter')return;e.preventDefault();const g=parseRange(ref.value.replace(/\s/g,''));
    if(!g){hint('כתובת לא תקינה, למשל B7 או A1:C5');return;}select(g.r1,g.c1);if(g.r2>g.r1||g.c2>g.c1){X.sel=g;paintSel();}wrap.focus();});
  ref.addEventListener('focus',()=>ref.select());
  q('xeFindIn').addEventListener('keydown',e=>{if(e.key==='Enter'){e.preventDefault();findNext();}else if(e.key==='Escape'){q('xeFind').hidden=true;wrap.focus();}});
  q('xeFindNext').onclick=findNext;q('xeFindX').onclick=()=>{q('xeFind').hidden=true;wrap.focus();};
  q('xeZoom').oninput=e=>setZoom(+e.target.value/100);
  q('xeSave').onclick=()=>doSave();q('xePdf').onclick=()=>doPdf();q('xeDesk').onclick=()=>doDesk();q('xeClose').onclick=()=>doClose();
  X.onKey=onKey;window.addEventListener('keydown',X.onKey,true);
  X.onCopy=e=>{if(!X||(e.target.closest&&e.target.closest('#shareDlg')))return;if(!R.contains(e.target)&&e.target!==document.body){e.stopImmediatePropagation();return;}
    if(X.editing||['INPUT','TEXTAREA'].includes(e.target.tagName))return;e.stopImmediatePropagation();e.preventDefault();e.clipboardData.setData('text/plain',doCopy(e.type==='cut'));};
  X.onPaste=e=>{if(!X||(e.target.closest&&e.target.closest('#shareDlg')))return;if(['INPUT','TEXTAREA'].includes(e.target.tagName)&&R.contains(e.target))return;e.stopImmediatePropagation();
    if(X.dlgOpen)return;e.preventDefault();const t=e.clipboardData&&e.clipboardData.getData('text/plain');if(t)doPaste(t);};
  window.addEventListener('copy',X.onCopy,true);window.addEventListener('cut',X.onCopy,true);window.addEventListener('paste',X.onPaste,true);
  ['keydown','keyup','keypress','input','change'].forEach(t=>R.addEventListener(t,e=>e.stopPropagation()));
  X.onDrag=e=>{if(!X)return;e.stopImmediatePropagation();e.preventDefault();};window.addEventListener('dragover',X.onDrag,true);window.addEventListener('drop',X.onDrag,true);
  X.onUnload=e=>{if(X&&X.dirty){e.preventDefault();e.returnValue='';}};window.addEventListener('beforeunload',X.onUnload);
  X.onDown=e=>{if(!X)return;const p=q('xePop');if(!p.hidden&&!p.contains(e.target)&&!(X.popFor&&X.popFor.contains(e.target)))closePop();};document.addEventListener('pointerdown',X.onDown,true);
  X.onResize=()=>renderSoon();window.addEventListener('resize',X.onResize);
}
function startResize(e,c){
  e.preventDefault();e.stopPropagation();const sh=cur(),x0=e.clientX,w0=colPx(sh,c),rtl=sh.rtl;
  const mv=ev=>{const dx=(ev.clientX-x0)/X.zoom*(rtl?-1:1);const w=Math.max(8,w0+dx);const ci=sh.cols.get(c)||{};sh.cols.set(c,{...ci,w:Math.max(0,(w-5)/7),custom:'1',hidden:false});render();};
  const up=()=>{removeEventListener('mousemove',mv);removeEventListener('mouseup',up);sh.dirty=true;X.dirty=true;markDirty();};
  addEventListener('mousemove',mv);addEventListener('mouseup',up);
}
function onKey(e){
  if(!X||(e.target.closest&&e.target.closest('#shareDlg')))return;const t=e.target,inRoot=X.root.contains(t);
  if(!inRoot)e.stopImmediatePropagation();
  if(X.dlgOpen){if(!inRoot)e.preventDefault();return;}
  const mod=(e.ctrlKey||e.metaKey)&&!e.altKey,c=e.code,k=e.key;const run=(f,...a)=>{e.preventDefault();f(...a);};
  if(mod&&c==='KeyS')return run(doSave);
  if(mod&&c==='KeyF')return run(CMD.find);
  if(mod&&c==='KeyP')return run(printSheet);
  if(k==='Escape'&&!q('xePop').hidden)return run(closePop);
  const rtl=cur().rtl;
  const editor=t===q('xeEdit');
  if(editor){
    if(fnKey(e))return;
    if(k==='F4'){e.preventDefault();if(cycleRef(q('xeEdit')))q('xeFx').value=q('xeEdit').value;return;}
    if(k==='Enter'&&e.altKey){e.preventDefault();const el=q('xeEdit');const p=el.selectionStart;el.value=el.value.slice(0,p)+'\n'+el.value.slice(el.selectionEnd);el.selectionStart=el.selectionEnd=p+1;growEdit();q('xeFx').value=el.value;return;}
    if(k==='Enter')return run(commitEdit,[e.shiftKey?-1:1,0]);
    if(k==='Tab')return run(commitEdit,[0,e.shiftKey?-1:1]);
    if(k==='Escape')return run(cancelEdit);
    if(X.editing&&X.editing.typed&&/^Arrow/.test(k)){const d={ArrowUp:[-1,0],ArrowDown:[1,0],ArrowLeft:[0,rtl?1:-1],ArrowRight:[0,rtl?-1:1]}[k];return run(commitEdit,d);}
    return;
  }
  if(t!==q('xeWrap'))return;
  if(mod){
    if(c==='KeyZ')return run(e.shiftKey?redo:undo);if(c==='KeyY')return run(redo);
    if(c==='KeyB')return run(CMD.bold);if(c==='KeyI')return run(CMD.italic);if(c==='KeyU')return run(CMD.underline);
    if(c==='KeyA'){e.preventDefault();const sh=cur();X.sel={r1:0,c1:0,r2:Math.max(0,sh.maxR),c2:Math.max(0,sh.maxC)};paintSel();return;}
    if(c==='Home')return run(select,0,0,e.shiftKey);
    if(c==='End'){const sh=cur();return run(select,Math.max(0,sh.maxR),Math.max(0,sh.maxC),e.shiftKey);}
    if(c==='PageDown'||c==='PageUp'){e.preventDefault();const vis=X.st.sheets.map((s2,i)=>s2.hidden?-1:i).filter(i=>i>=0);const i=vis.indexOf(X.si);const n=vis[(i+(c==='PageDown'?1:-1)+vis.length)%vis.length];if(n!==X.si)switchSheet(n);return;}
    if(c==='Semicolon'){e.preventDefault();const d=new Date();setInput(X.act.r,X.act.c,e.shiftKey?`${d.getHours()}:${String(d.getMinutes()).padStart(2,'0')}`:`${d.getDate()}/${d.getMonth()+1}/${d.getFullYear()}`);return;}
    if(c==='KeyD')return run(fillDir,true);if(c==='KeyR')return run(fillDir,false);
    if(c==='KeyL'&&e.shiftKey)return run(toggleFilter);
    if(c==='Digit9')return run(e.shiftKey?unhideSel:hideSel,'r');if(c==='Digit0')return run(e.shiftKey?unhideSel:hideSel,'c');
    if(c==='Space'){e.preventDefault();const sh=cur();X.sel={r1:0,r2:Math.max(sh.maxR,0),c1:X.sel.c1,c2:X.sel.c2};paintSel();return;}
    if(c==='Minus')return run(delDialog);
    if(c==='Equal'&&e.shiftKey){e.preventDefault();const sh=cur(),s2=X.sel;if(s2.c1===0&&s2.c2>=sh.maxC)insRows();else if(s2.r1===0&&s2.r2>=sh.maxR)insCols();
      else ask('הוספה','מה להוסיף?',[{v:'x',l:'ביטול'},{v:'c',l:'עמודות'},{v:'r',l:'שורות',cls:'pri'}]).then(a=>{if(a==='r')insRows();else if(a==='c')insCols();});return;}
    if(/^Arrow/.test(k)){const d={ArrowUp:[-1,0],ArrowDown:[1,0],ArrowLeft:[0,rtl?1:-1],ArrowRight:[0,rtl?-1:1]}[k];return run(jump,d[0],d[1],e.shiftKey);}
    if(c==='KeyC'||c==='KeyX'||c==='KeyV')return;
    return;
  }
  if(X.chartSel!=null&&!['Shift','Control','Alt','Meta'].includes(k)){
    if(k==='Delete'||k==='Backspace')return run(deleteChart,X.chartSel);
    if(k==='Enter')return run(chartDialog,X.chartSel);
    X.chartSel=null;paintPics();if(k==='Escape'){e.preventDefault();return;}}
  if(e.altKey&&(c==='Equal'))return run(autoSum);
  if(e.altKey&&k==='ArrowDown'){e.preventDefault();if(dvOpen(q('xeGrid').querySelector('.xdd')))return;const F=filterOf(cur());if(F&&X.act.r===F.r1&&X.act.c>=F.c1&&X.act.c<=F.c2){const b=q('xeGrid').querySelector(`.xfb[data-fc="${X.act.c}"]`);if(b)filterMenu(X.act.c,b);}return;}
  if(e.shiftKey&&c==='Space'&&!e.ctrlKey&&!e.metaKey){e.preventDefault();const sh=cur();X.sel={r1:X.sel.r1,r2:X.sel.r2,c1:0,c2:Math.max(sh.maxC,0)};paintSel();return;}
  const arrows={ArrowUp:[-1,0],ArrowDown:[1,0],ArrowLeft:[0,rtl?1:-1],ArrowRight:[0,rtl?-1:1]};
  if(arrows[k])return run(moveAct,...arrows[k],e.shiftKey);
  if(k==='Enter')return run(moveAct,e.shiftKey?-1:1,0);
  if(k==='Tab')return run(moveAct,0,e.shiftKey?-1:1);
  if(k==='Home')return run(select,X.act.r,0,e.shiftKey);
  if(k==='PageDown'||k==='PageUp'){const n=Math.max(5,Math.floor(q('xeWrap').clientHeight/(20*X.zoom))-2);return run(moveAct,k==='PageDown'?n:-n,0,e.shiftKey);}
  if(k==='Delete'||k==='Backspace'){if(k==='Backspace'){e.preventDefault();startEdit('',true);return;}return run(clearCells);}
  if(k==='F2')return run(startEdit);
  if(k.length===1&&!e.ctrlKey&&!e.metaKey){startEdit('',true);return;}
}


/* ------------------------------------------------------------ extras: fill handle, menus, function hints, drafts */
// fill handle: drag the small square at the corner of the selection to continue a series or copy
function placeHandle(){
  const old=q('xeGrid').querySelector('.xfh');if(old)old.remove();
  if(X.editing)return;const s=X.sel;const td=tdOf(s.r2,s.c2)||(()=>{const m=mergeAt(cur(),s.r2,s.c2);return m?tdOf(m.r1,m.c1):null;})();if(!td)return;
  const h=document.createElement('i');h.className='xfh';h.title='גררו כדי למלא את התאים הבאים';td.append(h);
}
function startFill(e){
  e.preventDefault();e.stopPropagation();const s0={...X.sel};X.fill0=s0;let tgt=null;
  const mv=ev=>{const el=document.elementFromPoint(ev.clientX,ev.clientY);const td=el&&el.closest&&el.closest('td[data-r]');if(!td)return;
    const r=+(td.dataset.mr??td.dataset.r),c=+(td.dataset.mc??td.dataset.c);
    const dr=r>s0.r2?r-s0.r2:r<s0.r1?r-s0.r1:0,dc=c>s0.c2?c-s0.c2:c<s0.c1?c-s0.c1:0;
    if(!dr&&!dc){tgt=null;X.sel={...s0};}else if(Math.abs(dr)>=Math.abs(dc)){tgt={...s0,r1:Math.min(s0.r1,r),r2:Math.max(s0.r2,r)};X.sel=tgt;}else{tgt={...s0,c1:Math.min(s0.c1,c),c2:Math.max(s0.c2,c)};X.sel=tgt;}
    paintSel();};
  const up=()=>{removeEventListener('mousemove',mv);removeEventListener('mouseup',up);X.fill0=null;if(tgt)doFill(s0,tgt);else{X.sel=s0;paintSel();}};
  addEventListener('mousemove',mv);addEventListener('mouseup',up);
}
function seriesOf(cells){
  // cells: list of source cells (or null) in order; returns fn(i) giving the cell data for position i past the end
  const n=cells.length;const nums=cells.map(c=>c&&!c.f&&typeof c.v==='number'?c.v:null);
  const allNum=n>1&&nums.every(v=>v!==null);
  const step=allNum?(nums[n-1]-nums[0])/(n-1):0;
  const tm=cells.map(c=>c&&!c.f&&typeof c.v==='string'?/^(.*?)(\d+)$/.exec(c.v):null);
  const isDate=n===1&&nums[0]!==null&&isDateFmt(descOf(X.st.st,cells[0].s).fmt);
  return(i,k)=>{ // i: index past the end (0-based), k: source cell to imitate
    const src=cells[k];if(!src)return null;
    if(allNum)return{v:+(nums[n-1]+step*(i+1)).toFixed(10),t:'n'};
    if(isDate)return{v:nums[0]+i+1,t:'n'};
    if(tm[k]&&n===1)return{v:tm[k][1]+(+tm[k][2]+i+1),t:'s'};
    return null;
  };
}
function doFill(s0,t){
  const sh=cur();
  change(()=>{
    const down=t.r1!==s0.r1||t.r2!==s0.r2;
    const lines=down?[...Array(s0.c2-s0.c1+1)].map((_,i)=>s0.c1+i):[...Array(s0.r2-s0.r1+1)].map((_,i)=>s0.r1+i);
    for(const L of lines){
      const src=[];if(down)for(let r=s0.r1;r<=s0.r2;r++)src.push(cellAt(sh,r,L)||null);else for(let c=s0.c1;c<=s0.c2;c++)src.push(cellAt(sh,L,c)||null);
      const n=src.length,ser=seriesOf(src);
      const fwd=down?t.r2>s0.r2:t.c2>s0.c2;
      const span=down?(fwd?t.r2-s0.r2:s0.r1-t.r1):(fwd?t.c2-s0.c2:s0.c1-t.c1);
      for(let i=0;i<span;i++){
        const k=fwd?i%n:(n-1-(i%n));
        const r=down?(fwd?s0.r2+1+i:s0.r1-1-i):L,c=down?L:(fwd?s0.c2+1+i:s0.c1-1-i);
        const from=src[k];const key2=key(r,c);
        if(!from){const ex=sh.cells.get(key2);if(ex){ex.v=null;ex.f=null;ex.t='n';ex.mod=true;delete ex.ast;delete ex.array;delete ex.sidx;}continue;}/* 6.10.12: כמו ניקוי תא: גם הסוג (שגיאה/טקסט) והמערך הישנים יוצאים */
        const cell={r,c,s:from.s,t:from.t,v:from.v,f:null,mod:true};
        const sv=fwd?ser(i,k):null;
        if(from.f)cell.f=moveFormula(from.f,r-from.r,c-from.c);
        else if(sv){cell.v=sv.v;cell.t=sv.t;}
        sh.cells.set(key2,cell);sh.maxR=Math.max(sh.maxR,r);sh.maxC=Math.max(sh.maxC,c);
      }
    }
    if(lines.some(()=>true))X.formulaTouched=X.formulaTouched||[...sh.cells.values()].some(c=>c.mod&&c.f);
  });
  X.sel=t;paintSel();
}
// double-click on the handle: fill down as far as the column next to it has data
function fillDownAuto(){
  const sh=cur(),s=X.sel;const has=(r,c)=>{const x=cellAt(sh,r,c);return !!x&&(x.v!==null&&x.v!==''||!!x.f);};
  let end=s.r2;const side=[s.c1-1,s.c2+1].find(c=>c>=0&&has(s.r2+1,c));if(side===undefined)return;
  while(has(end+1,side))end++;if(end>s.r2)doFill({...s},{...s,r2:end});
}
// right-click menu
function ctxMenu(e){
  const th=e.target.closest&&e.target.closest('th[data-row],th[data-col]');if(th)return headMenu(e,th);
  const p=cellFromEvent(e);if(!p)return;e.preventDefault();commitEdit();
  const s=X.sel;if(!(p.r>=s.r1&&p.r<=s.r2&&p.c>=s.c1&&p.c<=s.c2))select(p.r,p.c);
  const items=[['cut','גזירה','Ctrl+X'],['copy','העתקה','Ctrl+C'],['paste','הדבקה','Ctrl+V'],'-',['rowIns','הוספת שורה מעל'],['colIns','הוספת עמודה לפני'],['rowDel','מחיקת שורות'],['colDel','מחיקת עמודות'],'-',
    ['clearVal','ניקוי התוכן','Delete'],['clear','ניקוי העיצוב'],'-',['sortAZ','מיון מהקטן לגדול'],['sortZA','מיון מהגדול לקטן'],'-',['merge',mergeAt(cur(),X.act.r,X.act.c)?'ביטול המיזוג':'מיזוג ומרכוז'],['freezeHere','הקפאה עד כאן'],'-',['filter',filterOf(cur())?'הסרת הסינון':'סינון'],['dv','אימות נתונים…'],'-',['chart','הוספת תרשים…']];
  const html=items.map(it=>it==='-'?'<div class="sep"></div>':`<button type="button" class="mi" data-v="${it[0]}">${it[1]}${it[2]?`<small style="margin-inline-start:auto;color:#5D6982" dir="ltr">${it[2]}</small>`:''}</button>`).join('');
  const anchor={getBoundingClientRect:()=>({left:e.clientX,right:e.clientX,top:e.clientY,bottom:e.clientY}),contains:()=>false};
  const pp=pop(anchor,html,v=>{if(v==='clearVal')return clearCells();if(v==='freezeHere'){const sh=cur();sh.freeze=X.act.r||X.act.c?{r:X.act.r,c:X.act.c}:null;sh.viewDirty=true;touch();render();return;}const f=CMD[v];if(f)f();});
  pp.style.left=Math.min(e.clientX,innerWidth-pp.offsetWidth-6)+'px';pp.style.top=Math.min(e.clientY,innerHeight-pp.offsetHeight-6)+'px';
}
// function names while typing a formula
const FN_CATS=[['math','מתמטיקה',['SUM','SUMIF','SUMIFS','SUMPRODUCT','PRODUCT','ROUND','ROUNDUP','ROUNDDOWN','INT','ABS','MOD','POWER','SQRT','CEILING','FLOOR','RANDBETWEEN','LOG','SUBTOTAL']],
  ['stat','סטטיסטיקה',['AVERAGE','AVERAGEIF','AVERAGEIFS','COUNT','COUNTA','COUNTBLANK','COUNTIF','COUNTIFS','MAX','MAXIFS','MIN','MINIFS','MEDIAN','LARGE','SMALL','RANK','STDEV','VAR']],
  ['logic','לוגיות',['IF','IFS','IFERROR','IFNA','AND','OR','NOT','SWITCH','CHOOSE']],
  ['text','טקסט',['CONCAT','TEXTJOIN','LEFT','RIGHT','MID','LEN','TRIM','UPPER','LOWER','PROPER','SUBSTITUTE','REPLACE','FIND','SEARCH','TEXT','VALUE','REPT','EXACT']],
  ['date','תאריך ושעה',['TODAY','NOW','DATE','YEAR','MONTH','DAY','WEEKDAY','DATEDIF','EDATE','EOMONTH','NETWORKDAYS','WORKDAY','TIME','HOUR','MINUTE','SECOND']],
  ['lookup','חיפוש והפניה',['XLOOKUP','VLOOKUP','HLOOKUP','INDEX','MATCH','ROWS','COLUMNS','INDIRECT','OFFSET']],
  ['fin','פיננסיות',['PMT','FV','PV']]];
function insertFn(n){
  if(!n)return;const e=q('xeEdit');
  if(X.editing&&!e.hidden){const a=e.selectionStart,b=e.selectionEnd,v=e.value;const pre=v.slice(0,a)+(a===0||v[0]!=='='?'=':'');e.value=pre+n+'()'+v.slice(b);const c=pre.length+n.length+1;e.focus();e.setSelectionRange(c,c);q('xeFx').value=e.value;growEdit();}
  else{startEdit('='+n+'()',true);const c=n.length+2;e.setSelectionRange(c,c);}
  hint(n+': '+(FN_HELP[n]||''));
}
const FN_HELP={SUM:'סכום',AVERAGE:'ממוצע',MIN:'הקטן ביותר',MAX:'הגדול ביותר',COUNT:'ספירת מספרים',COUNTA:'ספירת תאים מלאים',COUNTBLANK:'ספירת תאים ריקים',IF:'אם… אז… אחרת',IFERROR:'ערך חלופי בשגיאה',IFNA:'ערך חלופי כשאין',
  AND:'וגם',OR:'או',NOT:'לא',ROUND:'עיגול',ROUNDUP:'עיגול כלפי מעלה',ROUNDDOWN:'עיגול כלפי מטה',INT:'חלק שלם',ABS:'ערך מוחלט',MOD:'שארית',POWER:'חזקה',SQRT:'שורש',PRODUCT:'מכפלה',MEDIAN:'חציון',
  CONCAT:'חיבור טקסטים',CONCATENATE:'חיבור טקסטים',TEXTJOIN:'חיבור עם מפריד',LEN:'אורך טקסט',LEFT:'תווים משמאל',RIGHT:'תווים מימין',MID:'תווים מהאמצע',UPPER:'אותיות גדולות',LOWER:'אותיות קטנות',TRIM:'הסרת רווחים',
  VALUE:'טקסט למספר',TEXT:'מספר לטקסט בעיצוב',TODAY:'התאריך היום',NOW:'התאריך והשעה עכשיו',YEAR:'שנה',MONTH:'חודש',DAY:'יום',DATE:'תאריך מיום, חודש ושנה',
  ISBLANK:'האם ריק',ISNUMBER:'האם מספר',ISTEXT:'האם טקסט',ISERROR:'האם שגיאה',SUMIF:'סכום לפי תנאי',COUNTIF:'ספירה לפי תנאי',AVERAGEIF:'ממוצע לפי תנאי',SUMIFS:'סכום לפי כמה תנאים',COUNTIFS:'ספירה לפי כמה תנאים',
  VLOOKUP:'חיפוש אנכי',HLOOKUP:'חיפוש אופקי',INDEX:'ערך לפי מיקום',MATCH:'מיקום של ערך',
  XLOOKUP:'חיפוש והחזרת ערך מתאים',SUMPRODUCT:'סכום מכפלות',IFS:'כמה תנאים לפי הסדר',SWITCH:'בחירה לפי ערך',MAXIFS:'הגדול ביותר לפי תנאים',MINIFS:'הקטן ביותר לפי תנאים',AVERAGEIFS:'ממוצע לפי כמה תנאים',
  LARGE:'הערך ה-k בגודלו',SMALL:'הערך ה-k הקטן',RANK:'דירוג',STDEV:'סטיית תקן',VAR:'שונות',SUBTOTAL:'סיכום ביניים (מתעלם משורות מסוננות)',CHOOSE:'בחירה לפי מספר',
  SUBSTITUTE:'החלפת טקסט',REPLACE:'החלפה לפי מיקום',FIND:'מיקום טקסט',SEARCH:'חיפוש טקסט',PROPER:'אות גדולה בכל מילה',REPT:'חזרה על טקסט',EXACT:'השוואה מדויקת',
  WEEKDAY:'היום בשבוע',EOMONTH:'סוף החודש',EDATE:'תאריך בעוד חודשים',DATEDIF:'הפרש בין תאריכים',NETWORKDAYS:'ימי עבודה בין תאריכים',WORKDAY:'תאריך אחרי ימי עבודה',
  HOUR:'שעה',MINUTE:'דקה',SECOND:'שנייה',TIME:'שעה משעות ודקות',CEILING:'עיגול למעלה לכפולה',FLOOR:'עיגול למטה לכפולה',PMT:'תשלום חודשי להלוואה',FV:'ערך עתידי',PV:'ערך נוכחי',
  ROWS:'מספר שורות',COLUMNS:'מספר עמודות',INDIRECT:'הפניה מטקסט',OFFSET:'טווח בהזזה',RANDBETWEEN:'מספר אקראי',LOG:'לוגריתם',ISEVEN:'האם זוגי',ISODD:'האם אי-זוגי'};
function fnSuggest(input){
  const box=q('xeAc');const v=input.value,pos=input.selectionStart;
  const m=v[0]==='='&&/[A-Za-z][A-Za-z.]*$/.exec(v.slice(0,pos));
  if(!m||(pos<v.length&&/[A-Za-z(]/.test(v[pos]))){box.hidden=true;X.ac=null;return;}
  const w=m[0].toUpperCase();const list=Object.keys(FN_HELP).filter(n=>n.startsWith(w)).slice(0,8);
  if(!list.length){box.hidden=true;X.ac=null;return;}
  X.ac={input,list,at:0,start:pos-m[0].length,pos};
  box.innerHTML=list.map((n,i)=>`<button type="button" data-fn="${n}" class="${i?'':'on'}"><b dir="ltr">${n}</b><small>${FN_HELP[n]}</small></button>`).join('');
  const rc=input.getBoundingClientRect();box.hidden=false;
  box.style.left=Math.max(4,Math.min(rc.right-box.offsetWidth,innerWidth-box.offsetWidth-4))+'px';box.style.top=Math.min(rc.bottom+2,innerHeight-box.offsetHeight-4)+'px';
}
function fnPick(n){const a=X.ac;if(!a)return;const i=a.input,v=i.value;n=n||a.list[a.at];
  i.value=v.slice(0,a.start)+n+'('+v.slice(a.pos);const c=a.start+n.length+1;i.setSelectionRange(c,c);q('xeAc').hidden=true;X.ac=null;
  if(i===q('xeEdit')){q('xeFx').value=i.value;growEdit();}else{const e2=q('xeEdit');if(!e2.hidden)e2.value=i.value;}i.focus();}
function fnKey(e){
  const a=X.ac;if(!a||q('xeAc').hidden)return false;
  if(e.key==='ArrowDown'||e.key==='ArrowUp'){e.preventDefault();a.at=(a.at+(e.key==='ArrowDown'?1:-1)+a.list.length)%a.list.length;
    q('xeAc').querySelectorAll('button').forEach((b,i)=>b.classList.toggle('on',i===a.at));return true;}
  if(e.key==='Tab'||(e.key==='Enter'&&!e.shiftKey)){e.preventDefault();fnPick();return true;}
  if(e.key==='Escape'){e.preventDefault();q('xeAc').hidden=true;X.ac=null;return true;}
  return false;
}
// a column fits its widest value on double-click of its edge
function autoFit(c){
  const sh=cur();const cv=document.createElement('canvas').getContext('2d');let w=40;
  for(const cell of sh.cells.values()){if(cell.c!==c)continue;const d=descOf(X.st.st,cell.s);const t=display(X.si,cell,cell.r,cell.c).t;if(!t)continue;
    cv.font=`${d.font.i?'italic ':''}${d.font.b?'700 ':''}${d.font.sz*4/3}px "${d.font.name}",Arial`;w=Math.max(w,Math.min(900,cv.measureText(t).width+14));}
  const ci=sh.cols.get(c)||{};sh.cols.set(c,{...ci,w:Math.max(1,(w-5)/7),custom:'1',hidden:false});sh.dirty=true;X.dirty=true;markDirty();render();
}
// drafts: unsaved work is kept on this device and offered back if the window closes by mistake
const DRAFT={db:null,
  open(){return this.db||(this.db=new Promise((res,rej)=>{const r=indexedDB.open('siman-drafts',1);r.onupgradeneeded=()=>r.result.createObjectStore('d');r.onsuccess=()=>res(r.result);r.onerror=()=>rej(r.error);}));},
  async put(k,v){try{const db=await this.open();await new Promise(r=>{const t=db.transaction('d','readwrite');t.objectStore('d').put(v,k);t.oncomplete=t.onerror=r;});}catch(_){}},
  async get(k){try{const db=await this.open();return await new Promise(r=>{const q2=db.transaction('d').objectStore('d').get(k);q2.onsuccess=()=>r(q2.result||null);q2.onerror=()=>r(null);});}catch(_){return null;}},
  async del(k){try{const db=await this.open();await new Promise(r=>{const t=db.transaction('d','readwrite');t.objectStore('d').delete(k);t.oncomplete=t.onerror=r;});}catch(_){}}
};
const draftKey=()=>'x:'+(X.opts.name||'new');
function startDrafts(){X.draftT=setInterval(async()=>{if(!X||!X.dirty||X.saving||X.editing||X.draftAt===X.calcN)return;try{const b=await buildXlsx();if(X)X.draftAt=X.calcN;   /* 6.6.1: no new draft until something changes (building one resets the calculation too) */if(X)await DRAFT.put(draftKey(),{bytes:b,time:Date.now(),name:fileName()});}catch(_){}},40000);}


/* ------------------------------------------------------------ ranges as lists of rectangles (sqref) */
const sqParse=s=>String(s||'').trim().split(/\s+/).map(x=>parseRange(x.replace(/\$/g,''))).filter(Boolean);
const sqStr=l=>l.map(rangeStr).join(' ');
const inRect=(g,r,c)=>r>=g.r1&&r<=g.r2&&c>=g.c1&&c<=g.c2;
const overlap=(a,b)=>a.r1<=b.r2&&a.r2>=b.r1&&a.c1<=b.c2&&a.c2>=b.c1;
function subRect(a,b){
  if(!overlap(a,b))return[a];const out=[];
  if(a.r1<b.r1)out.push({r1:a.r1,r2:b.r1-1,c1:a.c1,c2:a.c2});if(a.r2>b.r2)out.push({r1:b.r2+1,r2:a.r2,c1:a.c1,c2:a.c2});
  const r1=Math.max(a.r1,b.r1),r2=Math.min(a.r2,b.r2);if(a.c1<b.c1)out.push({r1,r2,c1:a.c1,c2:b.c1-1});if(a.c2>b.c2)out.push({r1,r2,c1:b.c2+1,c2:a.c2});return out;
}
const sqMinus=(list,b)=>list.flatMap(a=>subRect(a,b));
const xmlEl=(d,str)=>d.importNode(parseXml(str.replace(/^<(\w+)/,`<$1 xmlns="${S}"`)).documentElement,true);
// the block of filled cells around the active cell (what Excel picks for sort, filter and remove duplicates)
function region(){
  const sh=cur(),s=X.sel;if(s.r2>s.r1||s.c2>s.c1)return{...s};
  const has=(r,c)=>{const x=cellAt(sh,r,c);return!!x&&(x.v!==null&&x.v!==''||!!x.f);};
  const g={r1:X.act.r,r2:X.act.r,c1:X.act.c,c2:X.act.c};let grew=true;
  while(grew){grew=false;
    const rowHas=r=>{for(let c=Math.max(0,g.c1-1);c<=g.c2+1;c++)if(has(r,c))return true;return false;};
    const colHas=c=>{for(let r=Math.max(0,g.r1-1);r<=g.r2+1;r++)if(has(r,c))return true;return false;};
    if(g.r1>0&&rowHas(g.r1-1)){g.r1--;grew=true;}if(rowHas(g.r2+1)){g.r2++;grew=true;}
    if(g.c1>0&&colHas(g.c1-1)){g.c1--;grew=true;}if(colHas(g.c2+1)){g.c2++;grew=true;}
  }
  return g;
}

/* ------------------------------------------------------------ conditional formatting */
function dxfList(){
  const st=X.st.st;if(st.dxfs)return st.dxfs;
  const out=[];for(const d of kids(kid(st.root,'dxfs'),'dxf')){
    const f=kid(d,'font'),fl=kid(d,'fill');const pf=fl&&kid(fl,'patternFill');const o={};
    if(f){const c=kid(f,'color');if(c)o.color=colorOf(c,st.theme,null);if(kid(f,'b'))o.b=onv(kid(f,'b'));if(kid(f,'i'))o.i=onv(kid(f,'i'));if(kid(f,'strike'))o.strike=onv(kid(f,'strike'));if(kid(f,'u'))o.u=kid(f,'u').getAttribute('val')!=='none';/* 6.10.13: u val=none - בלי קו תחתי */}
    if(pf){const bg=kid(pf,'bgColor')||kid(pf,'fgColor');if(bg)o.bg=colorOf(bg,st.theme,null);}
    const bd=kid(d,'border');if(bd&&kids(bd).some(e=>e.getAttribute('style')))o.bd=colorOf((bd.getElementsByTagNameNS(S,'color')[0])||null,st.theme,'000000');
    out.push(o);}
  return st.dxfs=out;
}
function addDxf(o){
  const st=X.st.st;let el=kid(st.root,'dxfs');
  if(!el){el=sNew(st.doc,'dxfs',{count:0});const after=['tableStyles','colors','extLst'].map(n=>kid(st.root,n)).find(Boolean);st.root.insertBefore(el,after||null);}
  el.append(xmlEl(st.doc,`<dxf>${o.color||o.b?`<font>${o.b?'<b/>':''}${o.color?`<color rgb="FF${o.color}"/>`:''}</font>`:''}${o.bg?`<fill><patternFill><bgColor rgb="FF${o.bg}"/></patternFill></fill>`:''}</dxf>`));
  st.dxfs=null;X.styleDirty=true;return kids(el,'dxf').length-1;
}
const CF_STYLES=[['r','מילוי אדום בהיר עם טקסט אדום כהה',{bg:'FFC7CE',color:'9C0006'}],['y','מילוי צהוב עם טקסט צהוב כהה',{bg:'FFEB9C',color:'9C5700'}],['g','מילוי ירוק עם טקסט ירוק כהה',{bg:'C6EFCE',color:'006100'}],
  ['rf','מילוי אדום בהיר',{bg:'FFC7CE'}],['rt','טקסט אדום',{color:'C00000'}],['b','טקסט מודגש',{b:true}]];
function cfRules(sh){
  if(sh.cfc&&sh.cfc.root===sh.root&&sh.cfc.v===X.cfVer)return sh.cfc.list;
  const list=[];const num=e=>e?e.textContent:null;
  for(const cf of kids(sh.root,'conditionalFormatting')){
    const ranges=sqParse(cf.getAttribute('sqref'));if(!ranges.length)continue;
    for(const r of kids(cf,'cfRule')){
      const fs=kids(r,'formula').map(num);const a=n=>r.getAttribute(n);
      const o={el:r,cf,ranges,type:a('type'),op:a('operator'),f:fs,dxf:a('dxfId')!==null?+a('dxfId'):null,pri:+a('priority')||99,stop:a('stopIfTrue')==='1',text:a('text'),
        rank:+a('rank')||10,percent:a('percent')==='1',bottom:a('bottom')==='1',above:a('aboveAverage')!=='0',equal:a('equalAverage')==='1'};
      const sc=kid(r,'colorScale'),db=kid(r,'dataBar');
      if(sc){o.cfvo=kids(sc,'cfvo').map(v=>({t:v.getAttribute('type'),v:v.getAttribute('val')}));o.colors=kids(sc,'color').map(c=>colorOf(c,X.st.st.theme,'FFFFFF'));}
      if(db){o.cfvo=kids(db,'cfvo').map(v=>({t:v.getAttribute('type'),v:v.getAttribute('val')}));const c=kid(db,'color');o.colors=[colorOf(c,X.st.st.theme,'638EC6')];}
      list.push(o);}
  }
  list.sort((a,b)=>a.pri-b.pri);sh.cfc={root:sh.root,v:X.cfVer,list};return list;
}
// numbers and texts of a rule's cells, worked out once per drawing of the grid
function cfStats(sh,si,R){
  if(R.st&&R.st.t===X.calcN&&R.st.v===X.cfVer)return R.st;   // 6.6.1: once per change of the data, not on every drawing (scrolling)
  const vals=[];for(const g of R.ranges){const r2=Math.min(g.r2,sh.maxR),c2=Math.min(g.c2,sh.maxC);for(const c of sh.cells.values())if(c.r>=g.r1&&c.r<=r2&&c.c>=g.c1&&c.c<=c2){const v=c.f?valueOf(si,c.r,c.c):c.v;if(v!==null&&v!==''&&!isErr(v))vals.push(v);}}
  const nums=vals.filter(v=>typeof v==='number').sort((a,b)=>a-b);const cnt=new Map();for(const v of vals){const k=String(v).toLowerCase();cnt.set(k,(cnt.get(k)||0)+1);}
  const avg=nums.length?nums.reduce((a,b)=>a+b,0)/nums.length:0;
  return R.st={t:X.calcN,v:X.cfVer,nums,cnt,avg,min:nums[0],max:nums[nums.length-1]};
}
function cfvoVal(sh,si,R,v,st){
  const pct=p=>{const n=st.nums;if(!n.length)return 0;const i=(n.length-1)*p;const lo=Math.floor(i);return n[lo]+(n[Math.min(n.length-1,lo+1)]-n[lo])*(i-lo);};
  if(v.t==='min')return st.min;if(v.t==='max')return st.max;if(v.t==='num')return +v.v;
  if(v.t==='percent')return st.min+(st.max-st.min)*(+v.v)/100;if(v.t==='percentile')return pct(+v.v/100);
  if(v.t==='formula'){const x=X.calc.evalF(v.v,si);return typeof x==='number'?x:0;}return 0;
}
const mix=(a,b,t)=>{const p=h=>[0,2,4].map(i=>parseInt(h.slice(i,i+2),16));const A=p(a),B=p(b);return A.map((x,i)=>Math.round(x+(B[i]-x)*t).toString(16).padStart(2,'0')).join('');};
function cfCss(sh,si,r,c){
  const rules=cfRules(sh);if(!rules.length)return'';
  let v=null,got=false;const val=()=>{if(!got){const cell=cellAt(sh,r,c);v=cell?(cell.f?valueOf(si,r,c):(cell.t==='e'?ERR(cell.v):cell.v)):null;got=true;}return v;};
  const out={};let bar='',stop=false;
  for(const R of rules){
    if(stop)break;const g=R.ranges.find(x=>inRect(x,r,c));if(!g)continue;const top=R.ranges[0];
    const x=val();let hit=false;
    try{switch(R.type){
      case'cellIs':{if(x===null||isErr(x))break;const f=i=>{const y=X.calc.evalF(R.f[i]||'0',si,r-top.r1,c-top.c1);return isErr(y)?null:(Array.isArray(y)?y[0][0]:y);};
        const cmp=(a,b)=>typeof a==='number'&&typeof b==='number'?a-b:String(a).toLowerCase().localeCompare(String(b).toLowerCase());
        const a=f(0);if(a===null)break;const d=cmp(x,a);
        switch(R.op){case'greaterThan':hit=d>0;break;case'lessThan':hit=d<0;break;case'greaterThanOrEqual':hit=d>=0;break;case'lessThanOrEqual':hit=d<=0;break;
          case'equal':hit=d===0;break;case'notEqual':hit=d!==0;break;
          case'between':case'notBetween':{const b=f(1);if(b===null)break;const lo=cmp(a,b)<=0?a:b,hi=lo===a?b:a;const inn=cmp(x,lo)>=0&&cmp(x,hi)<=0;hit=R.op==='between'?inn:!inn;break;}}
        break;}
      case'expression':{const y=X.calc.evalF(R.f[0]||'FALSE',si,r-top.r1,c-top.c1);const z=Array.isArray(y)?y[0][0]:y;hit=!isErr(z)&&!!z&&z!=='0';break;}
      case'containsText':case'notContainsText':case'beginsWith':case'endsWith':{const t=String(R.text||'').toLowerCase();const s2=x===null?'':String(display(si,cellAt(sh,r,c),r,c).t).toLowerCase();
        hit=R.type==='containsText'?s2.includes(t):R.type==='notContainsText'?!s2.includes(t):R.type==='beginsWith'?s2.startsWith(t):s2.endsWith(t);break;}
      case'containsBlanks':hit=x===null||String(x).trim()==='';break;case'notContainsBlanks':hit=!(x===null||String(x).trim()==='');break;
      case'containsErrors':hit=isErr(x);break;case'notContainsErrors':hit=!isErr(x);break;
      case'duplicateValues':case'uniqueValues':{if(x===null||x===''||isErr(x))break;const st=cfStats(sh,si,R);const n=st.cnt.get(String(x).toLowerCase())||0;hit=R.type==='duplicateValues'?n>1:n===1;break;}
      case'top10':{if(typeof x!=='number')break;const st=cfStats(sh,si,R);const n=st.nums;if(!n.length)break;let k=R.percent?Math.max(1,Math.floor(n.length*R.rank/100)):R.rank;k=Math.min(k,n.length);
        hit=R.bottom?x<=n[k-1]:x>=n[n.length-k];break;}
      case'aboveAverage':{if(typeof x!=='number')break;const st=cfStats(sh,si,R);hit=R.above?(R.equal?x>=st.avg:x>st.avg):(R.equal?x<=st.avg:x<st.avg);break;}
      case'colorScale':{if(typeof x!=='number'||!R.cfvo||R.cfvo.length<2)break;const st=cfStats(sh,si,R);const pts=R.cfvo.map(p=>cfvoVal(sh,si,R,p,st));
        let col;if(x<=pts[0])col=R.colors[0];else if(x>=pts[pts.length-1])col=R.colors[R.colors.length-1];
        else for(let i=0;i<pts.length-1;i++)if(x>=pts[i]&&x<=pts[i+1]){col=mix(R.colors[i],R.colors[i+1],pts[i+1]===pts[i]?0:(x-pts[i])/(pts[i+1]-pts[i]));break;}
        if(out.bg===undefined)out.bg=col;break;}
      case'dataBar':{if(typeof x!=='number'||!R.cfvo)break;const st=cfStats(sh,si,R);const lo=cfvoVal(sh,si,R,R.cfvo[0],st),hi=cfvoVal(sh,si,R,R.cfvo[1]||{t:'max'},st);
        const p=hi===lo?100:Math.max(0,Math.min(100,(x-lo)/(hi-lo)*100));const col=R.colors[0]||'638EC6';
        if(!bar)bar=`background-image:linear-gradient(to ${sh.rtl?'left':'right'},#${col} 0,#${mix(col,'FFFFFF',.55)} ${p}%,transparent ${p}%);background-size:calc(100% - 4px) 70%;background-position:center;background-repeat:no-repeat;`;break;}
    }}catch(_){hit=false;}
    if(hit&&R.dxf!==null){const d=dxfList()[R.dxf];if(d)for(const k of ['bg','color','b','i','strike','u','bd'])if(d[k]!==undefined&&out[k]===undefined)out[k]=d[k];}
    if(hit&&R.stop)stop=true;
  }
  let css='';if(out.bg)css+=`background-color:#${out.bg};`;if(out.color)css+=`color:#${out.color};`;if(out.b)css+='font-weight:700;';if(out.b===false)css+='font-weight:400;';
  if(out.i)css+='font-style:italic;';if(out.strike)css+='text-decoration:line-through;';if(out.u)css+='text-decoration:underline;';if(out.bd)css+=`box-shadow:inset 0 0 0 1px #${out.bd};`;
  return css+bar;
}
function addRule(attrs,inner,style){
  const sh=cur(),s={...X.sel};
  change(()=>{
    const d=sh.doc;for(const e of sh.root.getElementsByTagNameNS(S,'cfRule'))e.setAttribute('priority',(+e.getAttribute('priority')||1)+1);
    const cf=sNew(d,'conditionalFormatting',{sqref:rangeStr(s)});
    const a={...attrs,priority:1};if(style)a.dxfId=addDxf(style);
    cf.append(xmlEl(d,`<cfRule ${Object.entries(a).filter(([,v])=>v!==undefined&&v!==null).map(([k,v])=>`${k}="${esc(String(v))}"`).join(' ')}>${inner||''}</cfRule>`));
    insertOrdered(sh.root,cf);X.cfVer=(X.cfVer||0)+1;
  },true);
}
const cfVal=v=>{v=String(v).trim();if(v[0]==='=')return esc(v.slice(1));const p=parseInput(v,'General');if(p.t==='n')return String(p.v);if(p.t==='b')return p.v?'TRUE':'FALSE';return esc('"'+v.replace(/"/g,'""')+'"');};
function cfDialog(kind){
  const two=kind==='between',isText=kind==='text',isDup=kind==='dup',isTop=kind==='top'||kind==='bottom',isF=kind==='formula';
  const T={gt:'גדול מ…',lt:'קטן מ…',between:'בין…',eq:'שווה ל…',text:'טקסט שמכיל…',dup:'ערכים כפולים',top:'הערכים העליונים',bottom:'הערכים התחתונים',formula:'כלל לפי נוסחה'}[kind];
  const sel=CF_STYLES.map((x,i)=>`<option value="${i}">${x[1]}</option>`).join('');
  const I='height:34px;border:1px solid #CBD3DF;border-radius:8px;padding:0 10px;font:inherit;width:100%;box-sizing:border-box';
  const ref=rangeStr(X.sel);
  dialog(`<h3>${T}</h3><p style="margin:2px 0 10px;color:#5D6982;font-size:13px">חל על ${ref}</p>
    ${isDup?`<label class="fl">לסמן<select id="xeCv1" style="${I}"><option value="dup">ערכים כפולים</option><option value="uniq">ערכים ייחודיים</option></select></label>`:
      isTop?`<label class="fl">כמה<input id="xeCv1" type="number" min="1" value="10" dir="ltr" style="${I}"></label><label class="ck"><input type="checkbox" id="xeCpct"> באחוזים</label>`:
      isF?`<label class="fl">נוסחה שמחזירה TRUE (לפי התא הראשון, ${refOf(X.sel.r1,X.sel.c1)})<input id="xeCv1" dir="ltr" value="=${refOf(X.sel.r1,X.sel.c1)}>0" style="${I}"></label>`:
      `<label class="fl">${isText?'הטקסט':'ערך'}<input id="xeCv1" dir="auto" style="${I}"></label>${two?`<label class="fl">ועד<input id="xeCv2" dir="auto" style="${I}"></label>`:''}`}
    <label class="fl">עיצוב<select id="xeCst" style="${I}">${sel}</select></label>
    <div class="acts"><button type="button" data-a="x">ביטול</button><button type="button" class="pri" data-a="ok">אישור</button></div>`,()=>{});
  const inn=q('xeDlg').firstElementChild;const v1=q('xeCv1');setTimeout(()=>{v1.focus();v1.select&&v1.select();},40);
  const go=()=>{const a=v1.value.trim(),b=two?q('xeCv2').value.trim():'';const st=CF_STYLES[+q('xeCst').value][2];const pct=isTop&&q('xeCpct').checked;
    if(!isDup&&!a)return v1.focus();
    q('xeDlg').hidden=true;X.dlgOpen=false;inn.innerHTML='';q('xeWrap').focus();
    if(kind==='gt'||kind==='lt'||kind==='eq')addRule({type:'cellIs',operator:{gt:'greaterThan',lt:'lessThan',eq:'equal'}[kind]},`<formula>${cfVal(a)}</formula>`,st);
    else if(two){if(!b)return;addRule({type:'cellIs',operator:'between'},`<formula>${cfVal(a)}</formula><formula>${cfVal(b)}</formula>`,st);}
    else if(isText){const c0=refOf(X.sel.r1,X.sel.c1);addRule({type:'containsText',operator:'containsText',text:a},`<formula>${esc(`NOT(ISERROR(SEARCH("${a.replace(/"/g,'""')}",${c0})))`)}</formula>`,st);}
    else if(isDup)addRule({type:a==='uniq'?'uniqueValues':'duplicateValues'},'',st);
    else if(isTop)addRule({type:'top10',rank:Math.max(1,+a||10),percent:pct?1:null,bottom:kind==='bottom'?1:null},'',st);
    else if(isF)addRule({type:'expression'},`<formula>${esc(a.replace(/^=/,''))}</formula>`,st);
  };
  inn.onclick=e=>{const b=e.target.closest('[data-a]');if(!b)return;if(b.dataset.a==='ok')go();else{q('xeDlg').hidden=true;X.dlgOpen=false;inn.innerHTML='';q('xeWrap').focus();}};
  inn.onkeydown=e=>{if(e.key==='Enter'&&e.target.tagName!=='SELECT'){e.preventDefault();go();}else if(e.key==='Escape'){e.preventDefault();q('xeDlg').hidden=true;X.dlgOpen=false;inn.innerHTML='';q('xeWrap').focus();}};
}
const BARS=[['638EC6','כחול'],['63BE7B','ירוק'],['FF555A','אדום'],['FFB628','כתום'],['008AEF','תכלת'],['D6007B','סגול']];
const SCALES=[['g-y-r','ירוק - צהוב - אדום',['63BE7B','FFEB84','F8696B']],['r-y-g','אדום - צהוב - ירוק',['F8696B','FFEB84','63BE7B']],['g-w','ירוק - לבן',['63BE7B','FCFCFF']],['w-r','לבן - אדום',['FCFCFF','F8696B']],['b-w-r','כחול - לבן - אדום',['5A8AC6','FCFCFF','F8696B']]];
function cfPick(v){
  if(/^(gt|lt|between|eq|text|dup|top|bottom|formula)$/.test(v))return cfDialog(v);
  if(v==='above'||v==='below')return addRule({type:'aboveAverage',aboveAverage:v==='below'?0:null},'',CF_STYLES[v==='below'?0:2][2]);
  if(v.startsWith('bar:'))return addRule({type:'dataBar'},`<dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF${v.slice(4)}"/></dataBar>`);
  if(v.startsWith('sc:')){const s2=SCALES.find(x=>x[0]===v.slice(3))[2];const cf=s2.length===3?'<cfvo type="min"/><cfvo type="percentile" val="50"/><cfvo type="max"/>':'<cfvo type="min"/><cfvo type="max"/>';
    return addRule({type:'colorScale'},`<colorScale>${cf}${s2.map(c=>`<color rgb="FF${c}"/>`).join('')}</colorScale>`);}
  if(v==='clrSel'||v==='clrAll'){const sh=cur(),s={...X.sel};let n=0;
    change(()=>{for(const cf of kids(sh.root,'conditionalFormatting')){const l=sqParse(cf.getAttribute('sqref'));const left=v==='clrAll'?[]:sqMinus(l,s);
      if(left.length!==l.length||left.some((x,i)=>rangeStr(x)!==rangeStr(l[i])))n++;
      if(!left.length)sh.root.removeChild(cf);else cf.setAttribute('sqref',sqStr(left));}X.cfVer=(X.cfVer||0)+1;},true);
    return hint(n?'הכללים נוקו':'אין כאן כללי עיצוב מותנה');}
  if(v==='manage')return cfManage();
}
const CF_NAMES={cellIs:'ערך התא',expression:'נוסחה',containsText:'טקסט מכיל',notContainsText:'טקסט לא מכיל',beginsWith:'מתחיל ב',endsWith:'מסתיים ב',duplicateValues:'ערכים כפולים',uniqueValues:'ערכים ייחודיים',
  top10:'עליונים/תחתונים',aboveAverage:'ממוצע',colorScale:'סולם צבעים',dataBar:'פסי נתונים',iconSet:'סמלים',containsBlanks:'תאים ריקים',notContainsBlanks:'תאים לא ריקים',containsErrors:'שגיאות',timePeriod:'תאריכים'};
const OPS={greaterThan:'>',lessThan:'<',greaterThanOrEqual:'≥',lessThanOrEqual:'≤',equal:'=',notEqual:'≠',between:'בין',notBetween:'לא בין'};
function cfManage(){
  const sh=cur();const rules=cfRules(sh);
  const desc=R=>{let t=CF_NAMES[R.type]||R.type;if(R.type==='cellIs')t+=` ${OPS[R.op]||''} ${R.f.join(' ו-')}`;else if(R.text)t+=` "${R.text}"`;else if(R.type==='top10')t=`${R.bottom?'תחתונים':'עליונים'} ${R.rank}${R.percent?'%':''}`;else if(R.type==='aboveAverage')t=R.above?'מעל הממוצע':'מתחת לממוצע';else if(R.type==='expression')t+=` =${R.f[0]}`;return t;};
  const sw=R=>{if(R.type==='dataBar')return`<i class="sw" style="background:linear-gradient(to left,#${R.colors[0]} 60%,#fff 60%)"></i>`;if(R.type==='colorScale')return`<i class="sw" style="background:linear-gradient(to left,${R.colors.map(c=>'#'+c).join(',')})"></i>`;
    const d=R.dxf!==null?dxfList()[R.dxf]:null;return`<i class="sw" style="background:#${d&&d.bg||'fff'};color:#${d&&d.color||'000'}">א</i>`;};
  const html=rules.length?rules.map((R,i)=>`<div class="cfr">${sw(R)}<span>${esc(desc(R))}</span><small dir="ltr">${esc(sqStr(R.ranges))}</small><button type="button" class="xb" data-a="d${i}" title="מחיקת הכלל" aria-label="מחיקת הכלל">×</button></div>`).join(''):'<p>אין כללי עיצוב מותנה בגיליון הזה.</p>';
  dialog(`<h3>כללי עיצוב מותנה</h3><div class="cfl">${html}</div><div class="acts"><button type="button" class="pri" data-a="x">סגירה</button></div>`,a=>{
    const m=/^d(\d+)$/.exec(a);if(!m)return;const R=rules[+m[1]];change(()=>{const cf=R.el.parentNode;if(!cf)return;cf.removeChild(R.el);if(!kids(cf,'cfRule').length)cf.parentNode.removeChild(cf);X.cfVer=(X.cfVer||0)+1;},true);setTimeout(cfManage,0);});
}

/* ------------------------------------------------------------ data validation (drop-down lists and allowed values) */
function dvList(sh){
  if(sh.dvc&&sh.dvc.root===sh.root&&sh.dvc.v===X.dvVer)return sh.dvc.list;
  const list=[];for(const e of kids(kid(sh.root,'dataValidations'),'dataValidation')){const a=n=>e.getAttribute(n);
    list.push({el:e,ranges:sqParse(a('sqref')),type:a('type')||'none',op:a('operator')||'between',f1:(kid(e,'formula1')||{}).textContent||'',f2:(kid(e,'formula2')||{}).textContent||'',
      blank:a('allowBlank')==='1',noDrop:a('showDropDown')==='1',showErr:a('showErrorMessage')==='1',style:a('errorStyle')||'stop',errT:a('errorTitle')||'',err:a('error')||'',showIn:a('showInputMessage')==='1',inT:a('promptTitle')||'',inp:a('prompt')||''});}
  sh.dvc={root:sh.root,v:X.dvVer,list};return list;
}
const dvAt=(sh,r,c)=>dvList(sh).find(d=>d.ranges.some(g=>inRect(g,r,c)))||null;
function dvItems(d){
  const f=d.f1.trim();if(!f)return[];
  if(f[0]==='"')return f.slice(1,-1).replace(/""/g,'"').split(',').map(x=>x.trim()).filter(Boolean);
  const v=X.calc.evalF(f.replace(/^=/,''),X.si);const flat=Array.isArray(v)?v.flat():[v];
  return [...new Set(flat.filter(x=>x!==null&&x!==''&&!isErr(x)).map(x=>typeof x==='number'?fmtGeneral(x):String(x)))];
}
function dvCheck(d,text){
  if(!d||d.type==='none'||d.type==='custom')return true;if(text===''||text===null)return d.blank||true;
  if(d.type==='list'){const items=dvItems(d).map(x=>x.toLowerCase());return items.includes(String(text).trim().toLowerCase());}
  const p=parseInput(text,'General');let x;
  if(d.type==='textLength')x=String(text).length;else{if(p.t!=='n')return false;x=p.v;if(d.type==='whole'&&!Number.isInteger(x))return false;}
  const num=f=>{const y=X.calc.evalF(f.replace(/^=/,''),X.si);return typeof y==='number'?y:+y;};const a=num(d.f1),b=d.f2?num(d.f2):null;
  switch(d.op){case'between':return x>=Math.min(a,b)&&x<=Math.max(a,b);case'notBetween':return!(x>=Math.min(a,b)&&x<=Math.max(a,b));case'equal':return x===a;case'notEqual':return x!==a;
    case'greaterThan':return x>a;case'lessThan':return x<a;case'greaterThanOrEqual':return x>=a;case'lessThanOrEqual':return x<=a;}return true;
}
// the arrow next to a cell with a list, and the input message
function placeDD(){
  for(const o of q('xeGrid').querySelectorAll('.xdd'))o.remove();const tip=q('xeTip');tip.hidden=true;
  if(X.editing)return;const sh=cur(),a=X.act;const d=dvAt(sh,a.r,a.c);if(!d)return;const td=tdOf(a.r,a.c);if(!td)return;
  if(d.type==='list'&&!d.noDrop){const b=document.createElement('button');b.type='button';b.className='xdd';b.title='בחירה מהרשימה (Alt+חץ למטה)';b.setAttribute('aria-label','בחירה מהרשימה');b.innerHTML=ic('caret');td.append(b);}
  if(d.showIn&&(d.inT||d.inp)){tip.innerHTML=`${d.inT?`<b>${esc(d.inT)}</b>`:''}${d.inp?`<div>${esc(d.inp)}</div>`:''}`;tip.hidden=false;const rc=td.getBoundingClientRect(),wr=q('xeWrap').getBoundingClientRect();
    tip.style.top=(rc.bottom-wr.top+q('xeWrap').scrollTop+4)+'px';tip.style.left=(rc.left-wr.left+q('xeWrap').scrollLeft+(cur().rtl?-Math.max(0,tip.offsetWidth-rc.width):0))+'px';}
}
function dvOpen(anchor){
  const sh=cur(),a=X.act;const d=dvAt(sh,a.r,a.c);if(!d||d.type!=='list')return false;const items=dvItems(d);
  if(!items.length){hint('הרשימה ריקה');return true;}
  const curv=display(X.si,cellAt(sh,a.r,a.c),a.r,a.c).t;
  const p=pop(anchor||tdOf(a.r,a.c)||q('xeWrap'),`<div class="dvl">${items.map(t=>`<button type="button" class="mi${t===curv?' on':''}" data-v="${esc(t)}" dir="auto">${esc(t)}</button>`).join('')}</div>`,v=>{setInput(a.r,a.c,v);q('xeWrap').focus();});
  const on=p.querySelector('.mi.on')||p.querySelector('.mi');if(on){on.focus();on.scrollIntoView({block:'nearest'});}
  p.onkeydown=e=>{const bs=[...p.querySelectorAll('.mi')];const i=bs.indexOf(document.activeElement);
    if(e.key==='ArrowDown'||e.key==='ArrowUp'){e.preventDefault();e.stopPropagation();const n=bs[Math.max(0,Math.min(bs.length-1,i+(e.key==='ArrowDown'?1:-1)))];n&&n.focus();}
    else if(e.key==='Enter'&&i>=0){e.preventDefault();e.stopPropagation();bs[i].click();}else if(e.key==='Escape'){e.preventDefault();closePop();q('xeWrap').focus();}};
  return true;
}
function dvDialog(){
  const sh=cur(),s={...X.sel};const d=dvAt(sh,X.act.r,X.act.c)||{type:'none',op:'between',f1:'',f2:'',blank:true,noDrop:false,style:'stop',err:'',errT:'',inT:'',inp:'',showIn:false};
  const I='height:34px;border:1px solid #CBD3DF;border-radius:8px;padding:0 10px;font:inherit;width:100%;box-sizing:border-box';
  const src=d.type==='list'?(d.f1[0]==='"'?d.f1.slice(1,-1).replace(/""/g,'"'):'='+d.f1):'';
  const show=v=>{for(const e of q('xeDlg').querySelectorAll('[data-for]'))e.hidden=!e.dataset.for.split(' ').includes(v);const op=q('xeVop').value;q('xeVmax').closest('label').hidden=!['between','notBetween'].includes(op)||v==='list'||v==='none';};
  const ops=Object.entries({between:'בין',notBetween:'לא בין',equal:'שווה ל',notEqual:'שונה מ',greaterThan:'גדול מ',lessThan:'קטן מ',greaterThanOrEqual:'גדול או שווה ל',lessThanOrEqual:'קטן או שווה ל'});
  const shown=f=>{if(!f)return'';const n=+f;return isNaN(n)?'='+f:(d.type==='date'?fmtValue(n,'dd/mm/yyyy'):String(n));};
  dialog(`<h3>אימות נתונים</h3><p style="margin:2px 0 10px;color:#5D6982;font-size:13px">חל על ${rangeStr(s)}</p>
    <label class="fl">מה מותר להקליד<select id="xeVt" style="${I}">${[['none','כל ערך'],['list','ערך מתוך רשימה'],['whole','מספר שלם'],['decimal','מספר'],['date','תאריך'],['textLength','אורך טקסט']].map(([v,l])=>`<option value="${v}"${d.type===v?' selected':''}>${l}</option>`).join('')}</select></label>
    <label class="fl" data-for="list">הערכים, מופרדים בפסיקים, או טווח כמו =$A$1:$A$10<input id="xeVsrc" dir="auto" value="${esc(src)}" placeholder="כן, לא, אולי" style="${I}"></label>
    <label class="ck" data-for="list"><input type="checkbox" id="xeVdrop"${d.noDrop?'':' checked'}> חץ לבחירה מהרשימה בתא</label>
    <label class="fl" data-for="whole decimal date textLength">תנאי<select id="xeVop" style="${I}">${ops.map(([v,l])=>`<option value="${v}"${d.op===v?' selected':''}>${l}</option>`).join('')}</select></label>
    <div style="display:flex;gap:8px" data-for="whole decimal date textLength"><label class="fl" style="flex:1">ערך<input id="xeVmin" dir="ltr" value="${esc(shown(d.f1))}" style="${I}"></label><label class="fl" style="flex:1">עד<input id="xeVmax" dir="ltr" value="${esc(shown(d.f2))}" style="${I}"></label></div>
    <label class="ck" data-for="list whole decimal date textLength"><input type="checkbox" id="xeVblank"${d.blank?' checked':''}> מותר להשאיר ריק</label>
    <label class="fl" data-for="list whole decimal date textLength">הודעה כשבוחרים את התא (לא חובה)<input id="xeVin" dir="auto" value="${esc(d.inp)}" style="${I}"></label>
    <label class="fl" data-for="list whole decimal date textLength">הודעה על ערך לא תקין (לא חובה)<input id="xeVerr" dir="auto" value="${esc(d.err)}" style="${I}"></label>
    <label class="fl" data-for="list whole decimal date textLength">כשמקלידים ערך לא תקין<select id="xeVst" style="${I}"><option value="stop"${d.style==='stop'?' selected':''}>לא לאפשר</option><option value="warning"${d.style==='warning'?' selected':''}>להזהיר ולאפשר</option><option value="information"${d.style==='information'?' selected':''}>רק להודיע</option></select></label>
    <div class="acts"><button type="button" data-a="clr" style="margin-inline-end:auto">ניקוי האימות</button><button type="button" data-a="x">ביטול</button><button type="button" class="pri" data-a="ok">אישור</button></div>`,()=>{});
  const inn=q('xeDlg').firstElementChild;const t=q('xeVt');show(t.value);t.onchange=()=>show(t.value);q('xeVop').onchange=()=>show(t.value);
  const close=()=>{q('xeDlg').hidden=true;X.dlgOpen=false;inn.innerHTML='';q('xeWrap').focus();};
  const fval=v=>{v=String(v).trim();if(!v)return'';if(v[0]==='=')return v.slice(1);const p=parseInput(v,'General');return p.t==='n'?String(p.v):null;};
  const write=(spec)=>{change(()=>{const root=sh.root,dd=sh.doc;let box=kid(root,'dataValidations');
      if(box)for(const e of kids(box,'dataValidation')){const l=sqMinus(sqParse(e.getAttribute('sqref')),s);if(!l.length)box.removeChild(e);else e.setAttribute('sqref',sqStr(l));}
      if(spec){if(!box){box=sNew(dd,'dataValidations');insertOrdered(root,box);}box.append(xmlEl(dd,spec));}
      if(box){const n=kids(box,'dataValidation').length;if(!n)root.removeChild(box);else box.setAttribute('count',n);}
      X.dvVer=(X.dvVer||0)+1;},true);paintSel();};
  inn.onclick=e=>{const b=e.target.closest('[data-a]');if(!b)return;const a=b.dataset.a;if(a==='x')return close();if(a==='clr'){close();write(null);hint('האימות הוסר');return;}
    const ty=t.value;if(ty==='none'){close();write(null);return;}
    let f1='',f2='';const op=q('xeVop').value;
    if(ty==='list'){const v=q('xeVsrc').value.trim();if(!v)return q('xeVsrc').focus();
      /* 6.10.12: ב-Excel רשימה כתובה מוגבלת ל-255 תווים; ארוכה ממנה נפתחת כקובץ פגום */
      if(v[0]!=='='&&v.split(/[,،;]/).map(x=>x.trim()).filter(Boolean).join(',').length>255){hint('הרשימה ארוכה מ-255 תווים. כתבו את הערכים בתאים ובחרו טווח, למשל =$A$1:$A$50');return q('xeVsrc').focus();}
      f1=v[0]==='='?esc(v.slice(1)):esc('"'+v.split(/[,،;]/).map(x=>x.trim()).filter(Boolean).join(',').replace(/"/g,'""')+'"');}
    else{f1=fval(q('xeVmin').value);if(f1===null||f1==='')return q('xeVmin').focus();f1=esc(f1);if(['between','notBetween'].includes(op)){f2=fval(q('xeVmax').value);if(f2===null||f2==='')return q('xeVmax').focus();f2=esc(f2);}}
    const inp=q('xeVin').value.trim(),err=q('xeVerr').value.trim();
    const at={type:ty,operator:ty!=='list'&&op!=='between'?op:null,allowBlank:q('xeVblank').checked?1:null,showDropDown:ty==='list'&&!q('xeVdrop').checked?1:null,errorStyle:q('xeVst').value==='stop'?null:q('xeVst').value,
      showInputMessage:inp?1:null,showErrorMessage:1,error:err||null,prompt:inp||null,sqref:sqStr([s])};
    close();write(`<dataValidation ${Object.entries(at).filter(([,v])=>v!==null).map(([k,v])=>`${k}="${esc(String(v))}"`).join(' ')}><formula1>${f1}</formula1>${f2?`<formula2>${f2}</formula2>`:''}</dataValidation>`);hint('האימות נשמר');};
  inn.onkeydown=e=>{if(e.key==='Escape'){e.preventDefault();close();}};
}

/* ------------------------------------------------------------ filters */
function filterOf(sh){
  const af=kid(sh.root,'autoFilter');if(!af)return null;const g=parseRange((af.getAttribute('ref')||'').replace(/\$/g,''));if(!g)return null;
  const cols=new Map();for(const fc of kids(af,'filterColumn')){const id=+fc.getAttribute('colId');const f=kid(fc,'filters'),cu=kid(fc,'customFilters');
    if(f)cols.set(id,{kind:'vals',vals:new Set(kids(f,'filter').map(x=>(x.getAttribute('val')||'').toLowerCase())),blank:f.getAttribute('blank')==='1',el:fc});
    else if(cu)cols.set(id,{kind:'custom',and:cu.getAttribute('and')==='1',list:kids(cu,'customFilter').map(x=>({op:x.getAttribute('operator')||'equal',val:x.getAttribute('val')||''})),el:fc});
    else cols.set(id,{kind:'other',el:fc});}
  return{...g,el:af,cols};
}
function rowPass(sh,F,r){
  for(const [id,f] of F.cols){const c=F.c1+id;const cell=cellAt(sh,r,c);const t=cell?display(X.si,cell,r,c).t:'';
    if(f.kind==='vals'){if(t===''){if(!f.blank)return false;}else if(!f.vals.has(t.toLowerCase()))return false;}
    else if(f.kind==='custom'){const v=cell?(cell.f?valueOf(X.si,r,c):cell.v):null;
      const test=({op,val})=>{const n=+val;const num=typeof v==='number'&&val!==''&&!isNaN(n);
        if(op==='equal'||op==='notEqual'){const rx=new RegExp('^'+val.replace(/[.+^${}()|[\]\\]/g,'\\$&').replace(/\*/g,'.*').replace(/\?/g,'.')+'$','i');const m=num?v===n:rx.test(t);return op==='equal'?m:!m;}
        if(!num)return false;return op==='greaterThan'?v>n:op==='lessThan'?v<n:op==='greaterThanOrEqual'?v>=n:v<=n;};
      const res=f.list.map(test);if(!(f.and?res.every(Boolean):res.some(Boolean)))return false;}
  }
  return true;
}
function applyFilter(sh){
  const F=filterOf(sh);if(!F)return;
  for(let r=F.r1+1;r<=F.r2;r++){const pass=rowPass(sh,F,r);let info=sh.rows.get(r);
    if(!pass){if(!info){info={attrs:{},ht:null,hidden:false};sh.rows.set(r,info);}info.hidden=true;info.attrs.hidden='1';}
    else if(info&&info.hidden){info.hidden=false;delete info.attrs.hidden;}}
  if(sh.g){sh.g.rows=0;}
}
function toggleFilter(){
  const sh=cur();const F=filterOf(sh);
  if(F){change(()=>{for(let r=F.r1+1;r<=F.r2;r++){const i=sh.rows.get(r);if(i&&i.hidden){i.hidden=false;delete i.attrs.hidden;}}sh.root.removeChild(F.el);sh.afTouched=true;},true);hint('הסינון הוסר');return;}
  const g=region();if(g.r2<=g.r1){hint('סמנו טבלה עם שורת כותרות');return;}
  change(()=>{const af=sNew(sh.doc,'autoFilter',{ref:rangeStr(g)});insertOrdered(sh.root,af);sh.afTouched=true;},true);
  hint('נוסף סינון. לחצו על החץ שבכותרת העמודה');
}
function setColFilter(sh,col,spec){
  change(()=>{const F=filterOf(sh);if(!F)return;const id=col-F.c1;
    for(const fc of kids(F.el,'filterColumn'))if(+fc.getAttribute('colId')===id)F.el.removeChild(fc);
    if(spec){const fc=xmlEl(sh.doc,`<filterColumn colId="${id}">${spec}</filterColumn>`);const nx=kids(F.el,'filterColumn').find(x=>+x.getAttribute('colId')>id)||kids(F.el,'sortState')[0]||null;F.el.insertBefore(fc,nx);}
    applyFilter(sh);sh.afTouched=true;},true);
}
function filterMenu(col,anchor){
  const sh=cur();const F=filterOf(sh);if(!F)return;const id=col-F.c1;const curF=F.cols.get(id);
  const vals=new Map();let blanks=false;
  for(let r=F.r1+1;r<=F.r2;r++){
    // values offered are those of rows that the other columns let through, like in Excel
    let ok=true;for(const [k,f] of F.cols){if(k===id)continue;const tmp={...F,cols:new Map([[k,f]])};if(!rowPass(sh,tmp,r)){ok=false;break;}}if(!ok)continue;
    const cell=cellAt(sh,r,col);const t=cell?display(X.si,cell,r,col).t:'';if(t==='')blanks=true;else{const k=t.toLowerCase();if(!vals.has(k))vals.set(k,{t,n:cell&&typeof(cell.f?valueOf(X.si,r,col):cell.v)==='number'?+(cell.f?valueOf(X.si,r,col):cell.v):null});}}
  const list=[...vals.values()].sort((a,b)=>a.n!==null&&b.n!==null?a.n-b.n:String(a.t).localeCompare(String(b.t),'he'));
  const on=new Set(list.map(x=>x.t.toLowerCase()));let onBlank=true;
  if(curF&&curF.kind==='vals'){for(const k of [...on])if(!curF.vals.has(k))on.delete(k);onBlank=curF.blank;}
  const head=display(X.si,cellAt(sh,F.r1,col),F.r1,col).t||colName(col);
  const p=pop(anchor,`<button type="button" class="mi" data-v="asc">מיון מהקטן לגדול</button><button type="button" class="mi" data-v="desc">מיון מהגדול לקטן</button><div class="sep"></div>
    <button type="button" class="mi" data-v="clear"${curF?'':' disabled style="opacity:.45"'}>ניקוי המסנן מ"${esc(head)}"</button><button type="button" class="mi" data-v="custom">מסנן לפי תנאי…</button><div class="sep"></div>
    <input class="fsr" placeholder="חיפוש" dir="auto" aria-label="חיפוש ערכים">
    <div class="fls"><label class="all"><input type="checkbox" data-all> (בחירת הכל)</label>${list.slice(0,2000).map(x=>`<label><input type="checkbox" data-k="${esc(x.t.toLowerCase())}"${on.has(x.t.toLowerCase())?' checked':''}> <span dir="auto">${esc(x.t)}</span></label>`).join('')}${blanks?`<label><input type="checkbox" data-blank${onBlank?' checked':''}> (ריקים)</label>`:''}</div>
    <div class="facts"><button type="button" class="xe-tb sm" data-v="cancel">ביטול</button><button type="button" class="xe-tb sm pri" data-v="ok">אישור</button></div>`,v=>{
      if(v==='asc'||v==='desc'){X.sel={r1:F.r1+1,r2:F.r2,c1:F.c1,c2:F.c2};X.act={r:F.r1+1,c:col};sortSel(v==='desc');select(F.r1,col);return;}
      if(v==='clear')return setColFilter(sh,col,null);
      if(v==='custom')return customFilter(col,head);
      if(v==='ok'){const all=list.every(x=>on.has(x.t.toLowerCase()))&&(!blanks||onBlank);if(all)return setColFilter(sh,col,null);
        if(!on.size&&!onBlank)return hint('בחרו לפחות ערך אחד');
        setColFilter(sh,col,`<filters${onBlank&&blanks?' blank="1"':''}>${list.filter(x=>on.has(x.t.toLowerCase())).map(x=>`<filter val="${esc(x.t)}"/>`).join('')}</filters>`);}
    });
  p.classList.add('fpop');const all=p.querySelector('[data-all]');
  const sync=()=>{const bs=[...p.querySelectorAll('[data-k]')];all.checked=bs.every(b=>b.checked)&&(!p.querySelector('[data-blank]')||p.querySelector('[data-blank]').checked);all.indeterminate=!all.checked&&bs.some(b=>b.checked);};
  p.addEventListener('change',e=>{const b=e.target;if(b.dataset.all!==undefined){const shown=[...p.querySelectorAll('.fls label:not(.all)')].filter(l=>!l.hidden);for(const l of shown){const c=l.querySelector('input');c.checked=b.checked;if(c.dataset.k!==undefined){if(b.checked)on.add(c.dataset.k);else on.delete(c.dataset.k);}else onBlank=b.checked;}}
    else if(b.dataset.k!==undefined){if(b.checked)on.add(b.dataset.k);else on.delete(b.dataset.k);}else if(b.dataset.blank!==undefined)onBlank=b.checked;sync();});
  const sr=p.querySelector('.fsr');sr.oninput=()=>{const t=sr.value.trim().toLowerCase();for(const l of p.querySelectorAll('.fls label:not(.all)'))l.hidden=!!t&&!l.textContent.toLowerCase().includes(t);};
  sr.onkeydown=e=>{e.stopPropagation();if(e.key==='Enter'){e.preventDefault();const vis=[...p.querySelectorAll('.fls label:not(.all)')].filter(l=>!l.hidden).map(l=>l.querySelector('input'));if(sr.value.trim()){on.clear();onBlank=false;for(const c of vis)if(c.dataset.k!==undefined)on.add(c.dataset.k);}p.querySelector('[data-v=ok]').click();}};
  sync();setTimeout(()=>sr.focus(),30);
}
function customFilter(col,head){
  const sh=cur();const I='height:34px;border:1px solid #CBD3DF;border-radius:8px;padding:0 10px;font:inherit;width:100%;box-sizing:border-box';
  const OPS2=[['equal','שווה ל'],['notEqual','שונה מ'],['greaterThan','גדול מ'],['greaterThanOrEqual','גדול או שווה ל'],['lessThan','קטן מ'],['lessThanOrEqual','קטן או שווה ל'],['contains','מכיל'],['notContains','לא מכיל'],['begins','מתחיל ב'],['ends','מסתיים ב']];
  dialog(`<h3>מסנן לפי תנאי</h3><p style="margin:2px 0 10px;color:#5D6982;font-size:13px">העמודה "${esc(head)}"</p>
    <label class="fl">להציג שורות שבהן הערך<select id="xeFop" style="${I}">${OPS2.map(([v,l])=>`<option value="${v}">${l}</option>`).join('')}</select></label>
    <label class="fl">ערך<input id="xeFv" dir="auto" style="${I}"></label>
    <div class="acts"><button type="button" data-a="x">ביטול</button><button type="button" class="pri" data-a="ok">אישור</button></div>`,a=>{
      if(a!=='ok')return;const op=q('xeFop').value,v=q('xeFv').value.trim();if(!v)return;
      const map={contains:['equal',`*${v}*`],notContains:['notEqual',`*${v}*`],begins:['equal',`${v}*`],ends:['equal',`*${v}`]};const[o,val]=map[op]||[op,v];
      setColFilter(sh,col,`<customFilters><customFilter${o==='equal'?'':` operator="${o}"`} val="${esc(val)}"/></customFilters>`);});
  setTimeout(()=>q('xeFv')&&q('xeFv').focus(),40);
}
function clearFilters(){const sh=cur();const F=filterOf(sh);if(!F||!F.cols.size)return hint('אין מסננים פעילים');change(()=>{for(const fc of kids(F.el,'filterColumn'))F.el.removeChild(fc);applyFilter(sh);sh.afTouched=true;},true);}
function reapplyFilter(){const sh=cur();if(!filterOf(sh))return;change(()=>applyFilter(sh),true);hint('הסינון הוחל מחדש');}

/* ------------------------------------------------------------ remove duplicates */
function removeDups(){
  const sh=cur();const g=region();if(g.r2<=g.r1)return hint('סמנו את הטבלה');
  /* 6.10.13: תאים ממוזגים ונוסחאות מערך לא זזים נכון בשורות - מסרבים, כמו Excel */
  const hit=x=>x&&x.r2>=g.r1&&x.r1<=g.r2&&x.c2>=g.c1&&x.c1<=g.c2;
  if(sh.merges.some(hit))return hint('לא ניתן להסיר כפילויות בטווח שיש בו תאים ממוזגים');
  for(const x of sh.cells.values())if(x.array&&hit(parseRange(x.array)||{r1:x.r,c1:x.c,r2:x.r,c2:x.c}))return hint('לא ניתן להסיר כפילויות בטווח שיש בו נוסחת מערך');
  const h0=[];for(let c=g.c1;c<=g.c2;c++){const x=cellAt(sh,g.r1,c);h0.push(x&&typeof x.v==='string'?x.v:'');}
  const hasHead=h0.every(Boolean);
  dialog(`<h3>הסרת כפילויות</h3><p style="margin:2px 0 8px;color:#5D6982;font-size:13px">בטווח ${rangeStr(g)}. שורה נחשבת כפולה כשכל העמודות שמסומנות זהות.</p>
    <label class="ck"><input type="checkbox" id="xeDh"${hasHead?' checked':''}> השורה הראשונה היא כותרות</label>
    <div class="fls" style="max-height:220px">${h0.map((t,i)=>`<label><input type="checkbox" data-dc="${g.c1+i}" checked> ${esc(t||'עמודה '+colName(g.c1+i))}</label>`).join('')}</div>
    <div class="acts"><button type="button" data-a="x">ביטול</button><button type="button" class="pri" data-a="ok">הסרה</button></div>`,a=>{});
  const inn=q('xeDlg').firstElementChild;
  inn.onclick=e=>{const b=e.target.closest('[data-a]');if(!b)return;const ok=b.dataset.a==='ok';const head=q('xeDh').checked;const cols=[...inn.querySelectorAll('[data-dc]')].filter(x=>x.checked).map(x=>+x.dataset.dc);
    q('xeDlg').hidden=true;X.dlgOpen=false;inn.innerHTML='';q('xeWrap').focus();if(!ok)return;if(!cols.length)return hint('בחרו לפחות עמודה אחת');
    const r0=g.r1+(head?1:0);const seen=new Set();const keep=[];let gone=0;
    for(let r=r0;r<=g.r2;r++){const k=JSON.stringify(cols.map(c=>display(X.si,cellAt(sh,r,c),r,c).t.toLowerCase()));if(seen.has(k)){gone++;continue;}seen.add(k);keep.push(r);}
    if(!gone)return hint('לא נמצאו כפילויות');
    change(()=>{const rows=keep.map(r=>{const cells=[];for(let c=g.c1;c<=g.c2;c++){const x=cellAt(sh,r,c);if(x)cells.push(x);}return{r,cells};});
      /* 6.10.13: השורות שהתפנו בסוף - כמו ניקוי תא: העיצוב שהיה שם נשאר, התוכן יוצא */
      const fs=new Map();for(let r=r0+rows.length;r<=g.r2;r++)for(let c=g.c1;c<=g.c2;c++){const x=cellAt(sh,r,c);if(x&&x.s)fs.set(key(r,c),x.s);}
      for(let r=r0;r<=g.r2;r++)for(let c=g.c1;c<=g.c2;c++)sh.cells.delete(key(r,c));
      rows.forEach((row,i)=>{const nr=r0+i;for(const x of row.cells){if(x.f&&nr!==x.r){x.f=moveFormula(x.f,nr-x.r,0);delete x.ast;}x.r=nr;x.mod=true;sh.cells.set(key(nr,x.c),x);}});
      for(let r=r0+rows.length;r<=g.r2;r++)for(let c=g.c1;c<=g.c2;c++){const s=fs.get(key(r,c));if(s)sh.cells.set(key(r,c),{r,c,s,t:'n',v:null,f:null,mod:true});}
    });
    ask('הסרת כפילויות',`הוסרו ${gone} שורות כפולות. נשארו ${keep.length} שורות ייחודיות.`,[{v:'ok',l:'אישור',cls:'pri'}]);};
}

/* ------------------------------------------------------------ rows and columns: hide, show, size */
function setHidden(axis,hide,list){
  const sh=cur();change(()=>{for(const i of list){
    if(axis==='r'){let info=sh.rows.get(i);if(!info){if(!hide)continue;info={attrs:{},ht:null,hidden:false};sh.rows.set(i,info);}info.hidden=hide;if(hide)info.attrs.hidden='1';else delete info.attrs.hidden;}
    else{const ci=sh.cols.get(i);if(!ci&&!hide)continue;sh.cols.set(i,{...(ci||{w:null,style:null,custom:null}),hidden:hide});}}
    if(sh.g){sh.g.rows=0;sh.g.cols=0;}});
}
function hideSel(axis){const s=X.sel;const l=[];for(let i=axis==='r'?s.r1:s.c1;i<=(axis==='r'?s.r2:s.c2);i++)l.push(i);setHidden(axis,true,l);}
function unhideSel(axis){
  const sh=cur(),s=X.sel;const isH=i=>axis==='r'?!!(sh.rows.get(i)||{}).hidden:!!(sh.cols.get(i)||{}).hidden;
  const a=axis==='r'?s.r1:s.c1,b=axis==='r'?s.r2:s.c2;const l=[];for(let i=a;i<=b;i++)if(isH(i))l.push(i);
  if(!l.length){for(let i=a-1;i>=0&&isH(i);i--)l.push(i);for(let i=b+1;isH(i)&&i<a+100000;i++)l.push(i);}
  if(!l.length)return hint(axis==='r'?'אין שורות מוסתרות כאן':'אין עמודות מוסתרות כאן');setHidden(axis,false,l);
}
function sizeDialog(axis){
  const sh=cur(),s=X.sel;const a=axis==='r'?s.r1:s.c1;
  const curV=axis==='r'?((sh.rows.get(a)||{}).ht||sh.defH):((sh.cols.get(a)||{}).w??sh.defW);
  dialog(`<h3>${axis==='r'?'גובה שורה':'רוחב עמודה'}</h3><label class="fl">${axis==='r'?'בנקודות':'בתווים'}<input id="xeSz" type="number" min="0" step="${axis==='r'?1:0.5}" dir="ltr" value="${+(+curV).toFixed(2)}" style="height:34px;border:1px solid #CBD3DF;border-radius:8px;padding:0 10px;font:inherit;width:100%;box-sizing:border-box"></label>
    <div class="acts"><button type="button" data-a="x">ביטול</button><button type="button" class="pri" data-a="ok">אישור</button></div>`,()=>{});
  const inn=q('xeDlg').firstElementChild;setTimeout(()=>{q('xeSz').focus();q('xeSz').select();},40);
  const go=()=>{const v=Math.min(axis==='r'?409:255,Math.max(0,+q('xeSz').value||0));/* 6.10.12: המקסימום של Excel (409 נקודות, 255 תווים) */q('xeDlg').hidden=true;X.dlgOpen=false;inn.innerHTML='';q('xeWrap').focus();
    change(()=>{for(let i=a;i<=(axis==='r'?s.r2:s.c2);i++){if(axis==='r'){let info=sh.rows.get(i);if(!info){info={attrs:{},ht:null,hidden:false};sh.rows.set(i,info);}info.ht=v||null;if(v){info.attrs.ht=String(v);info.attrs.customHeight='1';}else{delete info.attrs.ht;delete info.attrs.customHeight;}}
      else{const ci=sh.cols.get(i)||{style:null};sh.cols.set(i,{...ci,w:v,custom:'1',hidden:v===0});}}if(sh.g){sh.g.rows=0;sh.g.cols=0;}});};
  inn.onclick=e=>{const b=e.target.closest('[data-a]');if(!b)return;if(b.dataset.a==='ok')go();else{q('xeDlg').hidden=true;X.dlgOpen=false;inn.innerHTML='';q('xeWrap').focus();}};
  inn.onkeydown=e=>{if(e.key==='Enter'){e.preventDefault();go();}else if(e.key==='Escape'){q('xeDlg').hidden=true;X.dlgOpen=false;inn.innerHTML='';q('xeWrap').focus();}};
}
function startRowResize(e,r){
  e.preventDefault();e.stopPropagation();const sh=cur(),y0=e.clientY,h0=rowPx(sh,r);
  const mv=ev=>{const h=Math.max(4,h0+(ev.clientY-y0)/X.zoom);let info=sh.rows.get(r);if(!info){info={attrs:{},ht:null,hidden:false};sh.rows.set(r,info);}const pt=+(h*.75).toFixed(2);info.ht=pt;info.attrs.ht=String(pt);info.attrs.customHeight='1';if(sh.g)sh.g.rows=0;render();};
  const up=()=>{removeEventListener('mousemove',mv);removeEventListener('mouseup',up);sh.dirty=true;X.dirty=true;markDirty();};
  addEventListener('mousemove',mv);addEventListener('mouseup',up);
}
function headMenu(e,th){
  e.preventDefault();commitEdit();const sh=cur(),s=X.sel;const isRow=th.dataset.row!==undefined;const i=+(isRow?th.dataset.row:th.dataset.col);
  const inSel=isRow?(i>=s.r1&&i<=s.r2&&s.c1===0):(i>=s.c1&&i<=s.c2&&s.r1===0);
  if(!inSel){if(isRow){X.act={r:i,c:0};X.anchor={r:i,c:0};X.sel={r1:i,r2:i,c1:0,c2:Math.max(sh.maxC,0)};}else{X.act={r:0,c:i};X.anchor={r:0,c:i};X.sel={r1:0,r2:Math.max(sh.maxR,0),c1:i,c2:i};}paintSel();}
  const n=isRow?X.sel.r2-X.sel.r1+1:X.sel.c2-X.sel.c1+1;
  const items=isRow?[['cut','גזירה'],['copy','העתקה'],['paste','הדבקה'],'-',['rowIns',n>1?`הוספת ${n} שורות מעל`:'הוספת שורה מעל'],['rowDel',n>1?`מחיקת ${n} שורות`:'מחיקת השורה'],['clearVal','ניקוי התוכן'],'-',['hideR','הסתרה'],['showR','הצגה'],['htR','גובה השורה…']]
    :[['cut','גזירה'],['copy','העתקה'],['paste','הדבקה'],'-',['colIns',n>1?`הוספת ${n} עמודות`:'הוספת עמודה'],['colDel',n>1?`מחיקת ${n} עמודות`:'מחיקת העמודה'],['clearVal','ניקוי התוכן'],'-',['hideC','הסתרה'],['showC','הצגה'],['wC','רוחב העמודה…'],['fitC','התאמה לתוכן']];
  const html=items.map(it=>it==='-'?'<div class="sep"></div>':`<button type="button" class="mi" data-v="${it[0]}">${it[1]}</button>`).join('');
  const anchor={getBoundingClientRect:()=>({left:e.clientX,right:e.clientX,top:e.clientY,bottom:e.clientY}),contains:()=>false};
  const pp=pop(anchor,html,v=>{const f={clearVal:clearCells,hideR:()=>hideSel('r'),showR:()=>unhideSel('r'),htR:()=>sizeDialog('r'),hideC:()=>hideSel('c'),showC:()=>unhideSel('c'),wC:()=>sizeDialog('c'),
    fitC:()=>{for(let c=X.sel.c1;c<=X.sel.c2;c++)autoFit(c);}}[v]||CMD[v];if(f)f();});
  pp.style.left=Math.min(e.clientX,innerWidth-pp.offsetWidth-6)+'px';pp.style.top=Math.min(e.clientY,innerHeight-pp.offsetHeight-6)+'px';
}

/* ------------------------------------------------------------ keyboard helpers */
function fillDir(down){
  const sh=cur(),s=X.sel;if(down?s.r2===s.r1:s.c2===s.c1)return;
  change(()=>{for(let a=down?s.c1:s.r1;a<=(down?s.c2:s.r2);a++){const src=down?cellAt(sh,s.r1,a):cellAt(sh,a,s.c1);
    for(let b=down?s.r1+1:s.c1+1;b<=(down?s.r2:s.c2);b++){const r=down?b:a,c=down?a:b;
      if(!src){const x=cellAt(sh,r,c);if(x){x.v=null;x.f=null;x.t='n';x.mod=true;delete x.ast;delete x.array;delete x.sidx;}continue;}/* 6.10.12: כמו ניקוי תא */
      const n={r,c,s:src.s,t:src.t,v:src.v,f:src.f?moveFormula(src.f,r-src.r,c-src.c):null,mod:true};sh.cells.set(key(r,c),n);sh.maxR=Math.max(sh.maxR,r);sh.maxC=Math.max(sh.maxC,c);}}});
}
// F4 while typing a formula: A1 → $A$1 → A$1 → $A1 → A1
function cycleRef(el){
  const v=el.value,p=el.selectionStart;if(v[0]!=='=')return false;
  const re=/(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})/g;let m,hit=null;while((m=re.exec(v))){if(p>=m.index&&p<=m.index+m[0].length){hit=m;break;}}
  if(!hit)return false;const st=(hit[1]?2:0)+(hit[3]?1:0);const nx={0:3,3:1,1:2,2:0}[st];
  const t=(nx&2?'$':'')+hit[2]+(nx&1?'$':'')+hit[4];el.value=v.slice(0,hit.index)+t+v.slice(hit.index+hit[0].length);const np=hit.index+t.length;el.setSelectionRange(np,np);return true;
}
function delDialog(){
  const sh=cur(),s=X.sel;if(s.c1===0&&s.c2>=Math.max(sh.maxC,0)&&!(s.r1===0&&s.r2>=sh.maxR))return delRows();if(s.r1===0&&s.r2>=Math.max(sh.maxR,0)&&!(s.c1===0&&s.c2>=sh.maxC))return delCols();
  ask('מחיקה','מה למחוק?',[{v:'x',l:'ביטול'},{v:'c',l:'עמודות שלמות'},{v:'r',l:'שורות שלמות',cls:'pri'}]).then(a=>{if(a==='r')delRows();else if(a==='c')delCols();});
}

/* ------------------------------------------------------------ saving */
const SHEET_ORDER=['sheetPr','dimension','sheetViews','sheetFormatPr','cols','sheetData','sheetCalcPr','sheetProtection','protectedRanges','scenarios','autoFilter','sortState','dataConsolidate','customSheetViews','mergeCells','phoneticPr','conditionalFormatting','dataValidations','hyperlinks','printOptions','pageMargins','pageSetup','headerFooter','rowBreaks','colBreaks','customProperties','cellWatches','ignoredErrors','smartTags','drawing','legacyDrawing','legacyDrawingHF','drawingHF','picture','oleObjects','controls','webPublishItems','tableParts','extLst'];
function insertOrdered(root,el){const i=SHEET_ORDER.indexOf(el.localName);const nx=kids(root).find(c=>SHEET_ORDER.indexOf(c.localName)>i);root.insertBefore(el,nx||null);}
const SHEET_AFTER_MERGE=['phoneticPr','conditionalFormatting','dataValidations','hyperlinks','printOptions','pageMargins','pageSetup','headerFooter','rowBreaks','colBreaks','customProperties','cellWatches','ignoredErrors','smartTags','drawing','legacyDrawing','legacyDrawingHF','picture','oleObjects','controls','webPublishItems','tableParts','extLst'];
function numStr(v){if(!isFinite(v))return'0';return String(v);}
function sheetXml(si,ctx){
  const sh=X.st.sheets[si];const d=sh.doc.cloneNode(true),root=d.documentElement;
  const sd=kid(root,'sheetData')||root.appendChild(sNew(d,'sheetData'));while(sd.firstChild)sd.removeChild(sd.firstChild);
  const pfx=sd.prefix?sd.prefix+':':'';
  // 6.10.7: כל <col> נכתב עם התכונות המקוריות שלו; רק רוחב/הסתרה/סגנון שהשתנו מתעדכנים, וטווח מתפצל רק איפה שצריך.
  // אם לא השתנה דבר, ה-<cols> המקורי נשאר כמו שהוא. max לא נחתך (עד 16384)
  const colAt=v=>{const a={...(v.attrs||{})};let wNew=false;
    if(v.w!=null){if(!(a.width!=null&&+a.width===v.w)){a.width=String(+v.w.toFixed(4));wNew=true;}}else if(!v.attrs)a.width=String(+sh.defW.toFixed(4));
    if(v.hidden){if(!/^(1|true)$/.test(a.hidden||''))a.hidden='1';}else if(/^(1|true)$/.test(a.hidden||''))delete a.hidden;
    if(v.style)a.style=String(v.style);else delete a.style;
    if(v.custom!=null&&v.custom!=='')a.customWidth=String(v.custom);else if(wNew)a.customWidth='1';else delete a.customWidth;
    return a;};
  const runs=[];{const list=[...sh.cols.entries()].filter(e=>e[0]>=0&&e[0]<=16383).sort((a,b)=>a[0]-b[0]);
    let i=0;while(i<list.length){const a=colAt(list[i][1]),k=JSON.stringify(a);let j=i;while(j+1<list.length&&list[j+1][0]===list[j][0]+1&&JSON.stringify(colAt(list[j+1][1]))===k)j++;
      runs.push([list[i][0]+1,list[j][0]+1,k,a]);i=j+1;}}
  const oldCols=kids(kid(root,'cols'),'col').map(e=>{const o={};for(const x of e.attributes)if(x.name!=='min'&&x.name!=='max')o[x.name]=x.value;return[+e.getAttribute('min'),+e.getAttribute('max'),JSON.stringify(o)];});
  const same=kids(root,'cols').length===1&&oldCols.length===runs.length&&runs.every((r,i)=>r[0]===oldCols[i][0]&&r[1]===oldCols[i][1]&&r[2]===oldCols[i][2]);
  if(!same){for(const c of kids(root,'cols'))root.removeChild(c);
    if(runs.length){const ce=sNew(d,'cols');for(const [mn,mx,,a] of runs)ce.append(sNew(d,'col',{min:mn,max:mx,...a}));root.insertBefore(ce,sd);}}
  // 6.10.7: tablePart שהקשר שלו כבר לא קיים (טבלה שנמחקה עם השורות, ואז "בטל") לא נכתב — אחרת הקובץ פגום
  const tps=kid(root,'tableParts');if(tps){const ids=new Set(rels(X.st.files,sh.path).map(r=>r.id));for(const p of kids(tps,'tablePart'))if(!ids.has(p.getAttributeNS(NS.r,'id')))tps.removeChild(p);
    const tn=kids(tps,'tablePart').length;if(tn)tps.setAttribute('count',tn);else root.removeChild(tps);}
  for(const m of kids(root,'mergeCells'))root.removeChild(m);
  if(sh.merges.length){const me=sNew(d,'mergeCells',{count:sh.merges.length});for(const m of sh.merges)me.append(sNew(d,'mergeCell',{ref:rangeStr(m)}));
    const after=kids(root).find(e=>SHEET_AFTER_MERGE.includes(e.localName));root.insertBefore(me,after||null);}
  const dim=kid(root,'dimension');if(dim)dim.setAttribute('ref',sh.cells.size?`A1:${refOf(sh.maxR,sh.maxC)}`:'A1');
  if(sh.gridChanged||sh.viewDirty){
    let svs=kid(root,'sheetViews');if(!svs){svs=sNew(d,'sheetViews');insertOrdered(root,svs);}
    let sv=kid(svs,'sheetView');if(!sv){sv=sNew(d,'sheetView',{workbookViewId:0});svs.append(sv);}
    if(sh.grid)sv.removeAttribute('showGridLines');else sv.setAttribute('showGridLines','0');
    if(sh.headings!==false)sv.removeAttribute('showRowColHeaders');else sv.setAttribute('showRowColHeaders','0');
    if(sh.formulas)sv.setAttribute('showFormulas','1');else sv.removeAttribute('showFormulas');
    if(sh.viewDirty){for(const e of kids(sv,'pane','selection'))sv.removeChild(e);
      if(sh.rtl)sv.setAttribute('rightToLeft','1');else sv.removeAttribute('rightToLeft');
      if(sh.freeze){const f=sh.freeze;const pn=sNew(d,'pane',{xSplit:f.c||null,ySplit:f.r||null,topLeftCell:refOf(f.r,f.c),activePane:f.r&&f.c?'bottomRight':f.r?'bottomLeft':'topRight',state:'frozen'});sv.insertBefore(pn,sv.firstChild);}}
  }
  if(sh.pageDirty){
    const p=sh.page;
    let po=kid(root,'printOptions');if(p.grid||p.hc){if(!po){po=sNew(d,'printOptions');insertOrdered(root,po);}
      if(p.grid)po.setAttribute('gridLines','1');else po.removeAttribute('gridLines');if(p.hc)po.setAttribute('horizontalCentered','1');else po.removeAttribute('horizontalCentered');}
    else if(po){po.removeAttribute('gridLines');po.removeAttribute('horizontalCentered');if(!po.attributes.length)root.removeChild(po);}
    let pm=kid(root,'pageMargins');if(!pm){pm=sNew(d,'pageMargins');insertOrdered(root,pm);}
    for(const [k,a] of [['l','left'],['r','right'],['t','top'],['b','bottom'],['h','header'],['f','footer']])pm.setAttribute(a,+(+p[k]).toFixed(4));
    let ps=kid(root,'pageSetup');if(!ps){ps=sNew(d,'pageSetup');insertOrdered(root,ps);}
    ps.setAttribute('paperSize',p.paper);ps.setAttribute('orientation',p.orient);
    if(p.fit){ps.setAttribute('fitToWidth',p.fw);ps.setAttribute('fitToHeight',p.fh);ps.removeAttribute('scale');}
    else{ps.setAttribute('scale',Math.round(p.scale||100));ps.removeAttribute('fitToWidth');ps.removeAttribute('fitToHeight');}
    let spr=kid(root,'sheetPr');if(!spr){spr=sNew(d,'sheetPr');root.insertBefore(spr,root.firstElementChild);}
    let pp=kid(spr,'pageSetUpPr');if(p.fit){if(!pp){pp=sNew(d,'pageSetUpPr');spr.append(pp);}pp.setAttribute('fitToPage','1');}else if(pp)pp.removeAttribute('fitToPage');
  }
  let s=ser(d);if(!/^<\?xml/.test(s))s=XML_HEAD+s;
  // rows
  const byRow=new Map();for(const c of sh.cells.values()){if(!byRow.has(c.r))byRow.set(c.r,[]);byRow.get(c.r).push(c);}
  const rowsIdx=[...new Set([...byRow.keys(),...sh.rows.keys()])].sort((a,b)=>a-b);
  let x='';
  for(const r of rowsIdx){
    const info=sh.rows.get(r);let at=`r="${r+1}"`;if(info)for(const [k,v] of Object.entries(info.attrs))at+=` ${k}="${esc(v)}"`;
    const cells=(byRow.get(r)||[]).sort((a,b)=>a.c-b.c);
    if(!cells.length&&!info)continue;
    x+=`<${pfx}row ${at}>${cells.map(c=>cellXml(c,si,pfx,ctx)).join('')}</${pfx}row>`;
  }
  return s.replace(/<((?:\w+:)?)sheetData\s*\/>/,(m,p)=>`<${p}sheetData>${x}</${p}sheetData>`);
}
// 6.10.7: פונקציות "חדשות" נשמרות בקובץ עם הקידומת _xlfn. (בלעדיה Excel מציג ‎#NAME?‎). FILTER ו-SORT גם עם _xlws.
const XLFN=['ACOT','ACOTH','AGGREGATE','ARABIC','BASE','BETA.DIST','BETA.INV','BINOM.DIST','BINOM.DIST.RANGE','BINOM.INV','BITAND','BITLSHIFT','BITOR','BITRSHIFT','BITXOR',
  'CEILING.MATH','CEILING.PRECISE','CHISQ.DIST','CHISQ.DIST.RT','CHISQ.INV','CHISQ.INV.RT','CHISQ.TEST','COMBINA','CONCAT','CONFIDENCE.NORM','CONFIDENCE.T','COT','COTH',
  'COVARIANCE.P','COVARIANCE.S','CSC','CSCH','DAYS','DECIMAL','ENCODEURL','ERF.PRECISE','ERFC.PRECISE','EXPON.DIST','F.DIST','F.DIST.RT','F.INV','F.INV.RT','F.TEST','FILTERXML',
  'FLOOR.MATH','FLOOR.PRECISE','FORECAST.ETS','FORECAST.ETS.CONFINT','FORECAST.ETS.SEASONALITY','FORECAST.ETS.STAT','FORECAST.LINEAR','FORMULATEXT','GAMMA','GAMMA.DIST',
  'GAMMA.INV','GAMMALN.PRECISE','GAUSS','HYPGEOM.DIST','IFNA','IFS','IMCOSH','IMCOT','IMCSC','IMCSCH','IMSEC','IMSECH','IMSINH','IMTAN','ISFORMULA','ISOWEEKNUM',
  'LOGNORM.DIST','LOGNORM.INV','MAXIFS','MINIFS','MODE.MULT','MODE.SNGL','MUNIT','NEGBINOM.DIST','NETWORKDAYS.INTL','NORM.DIST','NORM.INV','NORM.S.DIST','NORM.S.INV',
  'NUMBERVALUE','PDURATION','PERCENTILE.EXC','PERCENTILE.INC','PERCENTRANK.EXC','PERCENTRANK.INC','PERMUTATIONA','PHI','POISSON.DIST','QUARTILE.EXC','QUARTILE.INC',
  'RANK.AVG','RANK.EQ','RRI','SEC','SECH','SHEET','SHEETS','SKEW.P','STDEV.P','STDEV.S','SWITCH','T.DIST','T.DIST.2T','T.DIST.RT','T.INV','T.INV.2T','T.TEST','TEXTJOIN',
  'UNICHAR','UNICODE','VAR.P','VAR.S','WEBSERVICE','WEIBULL.DIST','WORKDAY.INTL','XOR','Z.TEST',
  'FILTER','SORT','SORTBY','UNIQUE','SEQUENCE','RANDARRAY','XLOOKUP','XMATCH','LET','LAMBDA','SINGLE','ANCHORARRAY','TEXTBEFORE','TEXTAFTER','TEXTSPLIT','VSTACK','HSTACK',
  'TOCOL','TOROW','WRAPROWS','WRAPCOLS','TAKE','DROP','CHOOSEROWS','CHOOSECOLS','EXPAND','ARRAYTOTEXT','VALUETOTEXT','BYROW','BYCOL','MAP','REDUCE','SCAN','MAKEARRAY',
  'ISOMITTED','IMAGE','GROUPBY','PIVOTBY','PERCENTOF','REGEXTEST','REGEXEXTRACT','REGEXREPLACE','TRIMRANGE'];
const XLFN_RE=new RegExp('(?<![\\w.])('+XLFN.map(s=>s.replace(/\./g,'\\.')).join('|')+')(?=\\s*\\()','gi');
const xlfn=f=>String(f).split(/("(?:[^"]|"")*")/).map((p,i)=>i%2?p:p.replace(XLFN_RE,(m,n)=>{n=n.toUpperCase();return(n==='FILTER'||n==='SORT'?'_xlfn._xlws.':'_xlfn.')+n;})
  .replace(/(?<![\w.])_xlfn\.(FILTER|SORT)(?=\s*\()/gi,(m,n)=>'_xlfn._xlws.'+n.toUpperCase())).join('');
function cellXml(c,si,pfx,ctx){
  if(!c.mod&&c.el&&!c.wasShared&&!(c.el.getElementsByTagNameNS(S,'f')[0]&&c.el.getElementsByTagNameNS(S,'f')[0].getAttribute('t')==='shared'))
    return ser(c.el).replace(/ xmlns(:\w+)?="[^"]*"/g,'');
  const r=refOf(c.r,c.c);let a=`r="${r}"`;if(c.s)a+=` s="${c.s}"`;
  if(c.cm&&c.f)a+=` cm="${esc(c.cm)}"`;if(c.vm&&c.v!==null&&c.v!==undefined&&c.v!=='')a+=` vm="${esc(c.vm)}"`;/* 6.10.11: רק כשיש עדיין נוסחה/ערך */
  if(c.f){
    let v=X.calc.value(si,c.r,c.c);if(v===undefined)v=c.v;
    const f=`<${pfx}f${c.array?` t="array" ref="${c.array}"`:''}>${esc(xlfn(c.f))}</${pfx}f>`;
    if(v===null||v===undefined)return`<${pfx}c ${a}>${f}</${pfx}c>`;
    if(isErr(v))return`<${pfx}c ${a} t="e">${f}<${pfx}v>${esc(v.e)}</${pfx}v></${pfx}c>`;
    if(typeof v==='boolean')return`<${pfx}c ${a} t="b">${f}<${pfx}v>${v?1:0}</${pfx}v></${pfx}c>`;
    if(typeof v==='number')return`<${pfx}c ${a}>${f}<${pfx}v>${numStr(v)}</${pfx}v></${pfx}c>`;
    return`<${pfx}c ${a} t="str">${f}<${pfx}v>${esc(v)}</${pfx}v></${pfx}c>`;
  }
  if(c.v===null||c.v===undefined||c.v==='')return`<${pfx}c ${a}/>`;
  if(c.t==='b')return`<${pfx}c ${a} t="b"><${pfx}v>${c.v?1:0}</${pfx}v></${pfx}c>`;
  if(c.t==='e')return`<${pfx}c ${a} t="e"><${pfx}v>${esc(c.v)}</${pfx}v></${pfx}c>`;
  if(c.t==='n'&&typeof c.v==='number')return`<${pfx}c ${a}><${pfx}v>${numStr(c.v)}</${pfx}v></${pfx}c>`;
  const str=String(c.v);let idx=c.sidx!==undefined&&X.st.sst.list[c.sidx]===str?c.sidx:ctx.addStr(str);
  return`<${pfx}c ${a} t="s"><${pfx}v>${idx}</${pfx}v></${pfx}c>`;
}
async function buildXlsx(){
  if(X.editing)commitEdit();
  try{flushCharts();}catch(e){console.error('charts',e);}
  const st=X.st,files=new Map(st.files);const sst=st.sst;
  const newStrs=[];const strIdx=new Map();
  const ctx={addStr:s=>{if(strIdx.has(s))return strIdx.get(s);const i=sst.list.length+newStrs.length;newStrs.push(s);strIdx.set(s,i);return i;}};
  X.calc.reset();
  // formulas whose result changed get the new result written, so every program shows it
  st.sheets.forEach((sh,i)=>{for(const c of sh.cells.values()){if(!c.f||c.array)continue;const v=X.calc.value(i,c.r,c.c);
    if(c.calcOk===false)continue;const old=c.t==='e'?ERR(c.v):c.v;const same=isErr(v)?isErr(old)&&old.e===v.e:(typeof v==='number'&&typeof old==='number'?Math.abs(v-old)<=1e-9*Math.max(1,Math.abs(v)):v===old);
    if(!same){c.mod=true;sh.dirty=true;}}});
  st.sheets.forEach((sh,i)=>{if(sh.dirty)put(files,sh.path,sheetXml(i,ctx));});
  if(newStrs.length){
    let s=sst.doc?ser(sst.doc):XML_HEAD+`<sst xmlns="${S}" count="0" uniqueCount="0"></sst>`;
    const add=newStrs.map(t=>`<si><t xml:space="preserve">${esc(t)}</t></si>`).join('');
    s=/<sst\b[^>]*\/>\s*$/.test(s)?s.replace(/<sst\b([^>]*)\/>\s*$/,(m,a)=>`<sst${a}>${add}</sst>`):s.replace(/<\/sst>\s*$/,()=>add+'</sst>');   // 6.8: as a function: typed text with "$&" or "$1" was read as a replacement pattern and broke the file
    const n=sst.list.length+newStrs.length;s=s.replace(/uniqueCount="\d+"/,`uniqueCount="${n}"`);if(!/uniqueCount=/.test(s))s=s.replace(/<sst\b/,`<sst uniqueCount="${n}"`);
    put(files,sst.path,s);
    if(!sst.hadPart){ctOverride(files,sst.path,OX+'spreadsheetml.sharedStrings+xml');if(!rels(files,st.wbPart).some(r=>r.type===RT_SST))addRel(files,st.wbPart,RT_SST,sst.path.replace(/^xl\//,''));}
  }
  if(X.styleDirty){const S2=st.st;for(const [el,n] of [[S2.fontsEl,'font'],[S2.fillsEl,'fill'],[S2.bordersEl,'border'],[S2.xfsEl,'xf']])el.setAttribute('count',kids(el,n).length);
    const dx=kid(S2.root,'dxfs');if(dx)dx.setAttribute('count',kids(dx,'dxf').length);
    const nf=kid(S2.root,'numFmts');if(nf)nf.setAttribute('count',kids(nf,'numFmt').length);put(files,S2.path,ser(S2.doc));}
  for(const sh of st.sheets)if(sh.paDirty){
    const root=st.wbDoc.documentElement;let dn=kid(root,'definedNames');
    const old=[...st.wbDoc.getElementsByTagNameNS(S,'definedName')].find(e=>e.getAttribute('name')==='_xlnm.Print_Area'&&+e.getAttribute('localSheetId')===sh.wbIndex);
    if(old)old.parentNode.removeChild(old);
    if(sh.printArea){if(!dn){dn=sNew(st.wbDoc,'definedNames');const after=kids(root).find(e=>['calcPr','oleSize','customWorkbookViews','pivotCaches','smartTagPr','smartTagTypes','webPublishing','fileRecoveryPr','webPublishObjects','extLst'].includes(e.localName));root.insertBefore(dn,after||null);}
      const a=sh.printArea,nm=/^[A-Za-z_][\w.]*$/.test(sh.name)?sh.name:`'${sh.name.replace(/'/g,"''")}'`;
      const e=sNew(st.wbDoc,'definedName',{name:'_xlnm.Print_Area',localSheetId:sh.wbIndex});e.textContent=`${nm}!$${colName(a.c1)}$${a.r1+1}:$${colName(a.c2)}$${a.r2+1}`;dn.append(e);}
    else if(dn&&!kids(dn,'definedName').length)root.removeChild(dn);
    X.wbDirty=true;}
  for(const sh of st.sheets)if(sh.afTouched){
    const root=st.wbDoc.documentElement;let dn=kid(root,'definedNames');
    for(const e of [...st.wbDoc.getElementsByTagNameNS(S,'definedName')])if(e.getAttribute('name')==='_xlnm._FilterDatabase'&&+e.getAttribute('localSheetId')===sh.wbIndex)e.parentNode.removeChild(e);
    const F=filterOf(sh);
    if(F){if(!dn){dn=sNew(st.wbDoc,'definedNames');const after=kids(root).find(e=>['calcPr','oleSize','customWorkbookViews','pivotCaches','smartTagPr','smartTagTypes','webPublishing','fileRecoveryPr','webPublishObjects','extLst'].includes(e.localName));root.insertBefore(dn,after||null);}
      const nm=/^[A-Za-z_][\w.]*$/.test(sh.name)?sh.name:`'${sh.name.replace(/'/g,"''")}'`;const e=sNew(st.wbDoc,'definedName',{name:'_xlnm._FilterDatabase',localSheetId:sh.wbIndex,hidden:1});
      e.textContent=`${nm}!$${colName(F.c1)}$${F.r1+1}:$${colName(F.c2)}$${F.r2+1}`;dn.append(e);}
    else if(dn&&!kids(dn,'definedName').length)root.removeChild(dn);
    X.wbDirty=true;}
  const fchg=X.formulaTouched||X.structChanged;
  if(fchg||X.wbDirty){
    const root=st.wbDoc.documentElement;if(fchg){let cp=kid(root,'calcPr');if(!cp){cp=sNew(st.wbDoc,'calcPr',{calcId:191029});const after=kids(root).find(e=>['oleSize','customWorkbookViews','pivotCaches','smartTagPr','smartTagTypes','webPublishing','fileRecoveryPr','webPublishObjects','extLst'].includes(e.localName));root.insertBefore(cp,after||null);}cp.setAttribute('fullCalcOnLoad','1');}
    put(files,st.wbPart,ser(st.wbDoc));
  }
  // Excel rebuilds the calculation chain by itself.
  /* 6.10.11: גם כשרק גיליון נכתב מחדש: מיון שמזיז נוסחאות, או ניקוי תא עם נוסחה, השאירו ב-calcChain תא בלי נוסחה, ו-Excel סירב לפתוח את הקובץ */
  if(fchg||X.wbDirty||st.sheets.some(s=>s.dirty)){
    const cc=rels(files,st.wbPart).find(r=>/calcChain$/.test(r.type));
    if(cc){const p=resolveTarget(st.wbPart,cc.target);files.delete(p);ctRemove(files,p);const rp=relsPathOf(st.wbPart);put(files,rp,txt(files,rp).replace(new RegExp(`<Relationship[^>]*Id="${cc.id}"[^>]*/>`),''));}
  }
  const z=new JSZip();for(const [p,b] of files)z.file(p,b);
  return z.generateAsync({type:'uint8array',compression:'DEFLATE',compressionOptions:{level:6}});
}

/* ------------------------------------------------------------ pictures on the sheet (a logo, a photo)
   They are shown where Excel shows them, over the cells, and are kept in the file exactly as they were. */
const XDR='http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const RT_DRAW='http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing';
function readPics(files,path,sh){
  sh.pics=[];
  try{
    const dEl=sh.root&&[...sh.root.childNodes].find(n=>n.nodeType===1&&n.localName==='drawing');if(!dEl)return;
    const rid=dEl.getAttributeNS(NS.r,'id');const rl=rels(files,path).find(r=>r.id===rid&&r.type===RT_DRAW);if(!rl)return;
    const dp=resolveTarget(path,rl.target);const ds=txt(files,dp);if(!ds)return;
    const dd=parseXml(ds),drl=rels(files,dp);
    const pos=el=>{if(!el)return null;const g=n=>{const e=[...el.childNodes].find(x=>x.nodeType===1&&x.localName===n);return e?+e.textContent||0:0;};return{c:g('col'),co:g('colOff')/9525,r:g('row'),ro:g('rowOff')/9525};};
    for(const an of [...dd.documentElement.childNodes].filter(n=>n.nodeType===1&&/Anchor$/.test(n.localName))){
      const pic=an.getElementsByTagNameNS(XDR,'pic')[0];if(!pic)continue;
      const blip=pic.getElementsByTagNameNS(NS.a,'blip')[0];const eid=blip&&blip.getAttributeNS(NS.r,'embed');
      const ir=eid&&drl.find(r=>r.id===eid);if(!ir)continue;const ip=resolveTarget(dp,ir.target);const b=files.get(ip);if(!b)continue;
      const kid1=n=>[...an.childNodes].find(x=>x.nodeType===1&&x.localName===n);
      const from=pos(kid1('from')),to=pos(kid1('to'));
      const xe=pic.getElementsByTagNameNS(NS.a,'ext')[0],ex=kid1('ext');const sz=ex||xe;
      let w=sz?(+sz.getAttribute('cx')||0)/9525:0,h=sz?(+sz.getAttribute('cy')||0)/9525:0;
      const absPos=kid1('pos');
      const ext=(/\.(\w+)$/.exec(ip)||[])[1]||'png';const mime=ext==='jpg'?'image/jpeg':ext==='svg'?'image/svg+xml':'image/'+ext;
      if(!/^image\/(png|jpeg|gif|bmp|webp|svg\+xml)$/.test(mime))continue;
      sh.pics.push({from,to,w,h,editAs:an.localName==='oneCellAnchor'?'oneCell':an.localName==='absoluteAnchor'?'absolute':an.getAttribute('editAs'),/* 6.10.11: להזזה עם השורות */abs:absPos?{x:(+absPos.getAttribute('x')||0)/9525,y:(+absPos.getAttribute('y')||0)/9525}:null,url:URL.createObjectURL(new Blob([b],{type:mime}))});
    }
  }catch(e){console.warn('pictures',e);}
  readCharts(files,path,sh);
}
function paintPics(){
  let layer=q('xePics');const sh=cur();
  const charts=(sh.charts||[]).filter(c=>!c.del);
  if(!(sh.pics&&sh.pics.length)&&!charts.length){if(layer)layer.innerHTML='';return;}
  if(!layer){layer=document.createElement('div');layer.id='xePics';layer.className='xe-pics';X.root.append(layer);wireCharts(layer);}
  if(X.chartDrag)return;
  const wrap=q('xeWrap'),grid=q('xeGrid'),z=X.zoom,R=X.root.getBoundingClientRect(),W=wrap.getBoundingClientRect(),g=sh.g;
  const head=grid.querySelector('thead');const hb=head?head.getBoundingClientRect().bottom:W.top;
  const lead=grid.querySelector('thead th.corner');const lb=lead?lead.getBoundingClientRect():null;
  // the visible part of the grid, under the headings
  const clipT=Math.max(W.top,hb),clipL=W.left+(lb&&!sh.rtl?lb.width:0),clipR=W.right-(lb&&sh.rtl?lb.width:0);
  Object.assign(layer.style,{left:(clipL-R.left)+'px',top:(clipT-R.top)+'px',width:Math.max(0,Math.min(clipR,W.left+wrap.clientWidth)-clipL)+'px',height:Math.max(0,W.top+wrap.clientHeight-clipT)+'px'});
  // where a cell starts on screen, worked out from a cell that is drawn (rows far away are not)
  // (a cell that scrolls: frozen rows and columns stay put)
  const anyTd=grid.querySelector('tbody tr:not(.fzr) td[data-r]:not(.fz)')||grid.querySelector('tbody td[data-r]');if(!anyTd){layer.innerHTML='';return;}
  const ar=+anyTd.dataset.r,ac=+anyTd.dataset.c,tb=anyTd.getBoundingClientRect();
  const colX=c=>{let x=0;const a=Math.min(c,ac),b=Math.max(c,ac);for(let i=a;i<b;i++)x+=(g.cw[i]||0);return(c>=ac?x:-x)*z;};
  // columns can come out wider on screen than their saved width, so the heading of the column is the real place
  const cellX=(c,off)=>{const th=grid.querySelector(`thead th[data-col="${c}"]`);if(th){const b=th.getBoundingClientRect();return sh.rtl?b.right-off*z:b.left+off*z;}
    return sh.rtl?tb.right-colX(c)-off*z:tb.left+colX(c)+off*z;};
  const cellY=(r,off)=>tb.top+((g.top[r]||0)-(g.top[ar]||0)+off)*z;
  let h='';
  for(const p of sh.pics||[]){/* 6.10.13: גיליון חדש בלי תמונות (pics לא הוגדר) - תרשים ראשון בו נפל */
    let x,y,w=p.w,hh=p.h;
    if(p.from){x=cellX(p.from.c,p.from.co);y=cellY(p.from.r,p.from.ro);
      if((!w||!hh)&&p.to){const x2=cellX(p.to.c,p.to.co),y2=cellY(p.to.r,p.to.ro);w=Math.abs(x2-x)/z;hh=Math.abs(y2-y)/z;}}
    else if(p.abs){x=sh.rtl?tb.right-p.abs.x*z:tb.left+p.abs.x*z;y=cellY(0,p.abs.y);}
    else continue;
    if(sh.rtl)x-=w*z;
    h+=`<img src="${p.url}" alt="" draggable="false" style="left:${x-clipL}px;top:${y-clipT}px;width:${w*z}px;height:${hh*z}px">`;
  }
  // charts: drawn from the cells, so they follow every change
  (sh.charts||[]).forEach((c,i)=>{
    if(c.del||!c.from||!c.to)return;
    const x=cellX(c.from.c,c.from.co),y=cellY(c.from.r,c.from.ro),x2=cellX(c.to.c,c.to.co),y2=cellY(c.to.r,c.to.ro);
    const w=Math.max(40,Math.abs(x2-x)/z),hh=Math.max(30,Math.abs(y2-y)/z);const L=Math.min(x,x2);
    let pic='';try{pic=XL_CHARTS.svg(c.model,w,hh,chartCells,{pxW:w*z,pxH:hh*z,acc:chAcc(),d1904:!!X.st.d1904});}catch(e){console.warn('chart',e);}
    const on=X.chartSel===i;
    h+=`<div class="xe-chart${on?' on':''}" data-ch="${i}" title="${on?'גוררים כדי להזיז · לחיצה כפולה לעריכה':'לחיצה לבחירת התרשים'}" style="left:${L-clipL}px;top:${y-clipT}px;width:${w*z}px;height:${hh*z}px">${pic}${on?`<div class="xe-ch-bar"><button type="button" data-chact="edit">עריכת התרשים</button><button type="button" data-chact="del">מחיקה</button></div><i class="xe-ch-rs" title="שינוי גודל" style="${sh.rtl?"left:-6px;cursor:nesw-resize":"right:-6px;cursor:nwse-resize"}"></i>`:''}</div>`;
  });
  layer.innerHTML=h;
}
/* ------------------------------------------------------------ charts (xl-charts.js draws and writes them)
   The file's charts are shown over the cells like in Excel, and can be moved, resized, edited or deleted.
   New charts are made from the selected cells ("הוספה" › "תרשים"). Charts no one touched stay in the file exactly as they were. */
const accOf=new WeakMap();
const DEF_ACC=['4472C4','ED7D31','A5A5A5','FFC000','5B9BD5','70AD47'];
const chAcc=()=>X.st.acc||(X.st.acc=accOf.get(X.st.files)||(window.XL_CHARTS?XL_CHARTS.accents(p=>txt(X.st.files,p)):DEF_ACC));
function readCharts(files,path,sh){
  sh.charts=[];if(!window.XL_CHARTS)return;
  try{
    const get=p=>txt(files,p);let acc=accOf.get(files);if(!acc){acc=XL_CHARTS.accents(get);accOf.set(files,acc);}
    const r=XL_CHARTS.readSheet(get,path,ser(sh.doc),acc);
    sh.drawPath=r.drawPath;sh.drawDoc=r.drawDoc;
    if(!r.charts.length)return;
    const g=geo(sh);
    for(const c of r.charts){
      // every chart gets a start cell and an end cell, also when the file gave a size instead
      if(!c.from&&c.abs)c.from=cellOfPx(sh,g,c.abs.x,c.abs.y);
      if(!c.from)continue;
      if(!c.to&&c.ext){const p=pxOfCell(sh,g,c.from);c.to=cellOfPx(sh,g,p.x+c.ext.w,p.y+c.ext.h);}
      if(!c.to)continue;
      sh.charts.push(c);
    }
  }catch(e){console.warn('charts',e);}
}
const colStartPx=(sh,g,c)=>{let x=0;for(let i=0;i<c;i++)x+=i<g.cw.length?g.cw[i]:colPx(sh,i);return x;};
function pxOfCell(sh,g,p){let y;if(p.r<g.top.length)y=g.top[p.r];else{y=g.top[g.top.length-1];for(let r=g.top.length-1;r<p.r;r++)y+=rowPx(sh,r);}return{x:colStartPx(sh,g,p.c)+p.co,y:y+p.ro};}
function cellOfPx(sh,g,x,y){
  x=Math.max(0,x);y=Math.max(0,y);let c=0,acc=0;
  for(;c<16383;c++){const w=c<g.cw.length?g.cw[c]:colPx(sh,c);if(acc+w>x)break;acc+=w;}
  let r=0,top=0;for(;r<1048575;r++){const hh=r+1<g.top.length?g.top[r+1]-g.top[r]:rowPx(sh,r);if(top+hh>y)break;top+=hh;}
  return{c,co:Math.max(0,x-acc),r,ro:Math.max(0,y-top)};
}
// the cells a chart reference points to, as {v, w}: the value and the text shown in the cell. Hidden rows are left out, like in Excel
function chartCells(f){
  const R=XL_CHARTS.splitRef(f);if(!R)return null;
  const si=X.st.sheets.findIndex(s=>String(s.name).toLowerCase()===String(R.sheet).toLowerCase());/* 6.10.13: שם גיליון בלי תלות באותיות גדולות, כמו Excel */if(si<0)return null;
  if((R.r2-R.r1+1)*(R.c2-R.c1+1)>20000)return null;
  const sh=X.st.sheets[si],out=[],line=R.r1===R.r2||R.c1===R.c2;
  for(let r=R.r1;r<=R.r2;r++)for(let c=R.c1;c<=R.c2;c++){
    if(line&&((sh.rows.get(r)||{}).hidden||(sh.cols.get(c)||{}).hidden))continue;
    const cell=cellAt(sh,r,c);if(!cell){out.push({v:null,w:''});continue;}
    let v=cell.f&&!cell.array?valueOf(si,r,c):(cell.t==='e'?null:cell.v);if(isErr(v))v=null;
    const d=display(si,cell,r,c);out.push({v:v===''?null:v,w:d.err?'':d.t});
  }
  return out;
}
function wireCharts(layer){
  layer.addEventListener('wheel',e=>{q('xeWrap').scrollBy(e.deltaX,e.deltaY);},{passive:true});
  layer.addEventListener('dblclick',e=>{const el=e.target.closest('.xe-chart');if(el&&!e.target.closest('[data-chact]'))chartDialog(+el.dataset.ch);});
  layer.addEventListener('contextmenu',e=>{if(e.target.closest('.xe-chart'))e.preventDefault();});
  layer.addEventListener('pointerdown',e=>{
    const el=e.target.closest('.xe-chart');if(!el||e.button!==0)return;
    e.preventDefault();e.stopPropagation();commitEdit();closePop();
    const sh=cur(),i=+el.dataset.ch,c=sh.charts[i];if(!c)return;
    const act=e.target.closest('[data-chact]');
    if(act){if(act.dataset.chact==='del')deleteChart(i);else chartDialog(i);return;}
    if(X.chartSel!==i){X.chartSel=i;paintPics();}
    q('xeWrap').focus({preventScroll:true});
    const box=layer.querySelector(`.xe-chart[data-ch="${i}"]`);if(!box)return;
    const rs=!!e.target.closest('.xe-ch-rs'),x0=e.clientX,y0=e.clientY,L0=parseFloat(box.style.left),T0=parseFloat(box.style.top),W0=box.offsetWidth,H0=box.offsetHeight,rtl=sh.rtl;
    let moved=false,dx=0,dy=0;
    const mv=ev=>{dx=ev.clientX-x0;dy=ev.clientY-y0;if(!moved&&Math.abs(dx)+Math.abs(dy)<4)return;moved=true;X.chartDrag=true;
      if(rs){const w=Math.max(60,rtl?W0-dx:W0+dx),h=Math.max(40,H0+dy);box.style.width=w+'px';box.style.height=h+'px';if(rtl)box.style.left=(L0+W0-w)+'px';
        const s=box.querySelector('svg');if(s){s.setAttribute('width',w);s.setAttribute('height',h);s.setAttribute('preserveAspectRatio','none');}}
      else{box.style.left=(L0+dx)+'px';box.style.top=(T0+dy)+'px';}};
    const up=()=>{removeEventListener('pointermove',mv);removeEventListener('pointerup',up);removeEventListener('pointercancel',up);X.chartDrag=false;
      if(moved){const z=X.zoom,g=geo(sh),dc=(rtl?-dx:dx)/z,dr=dy/z;const a=pxOfCell(sh,g,c.from),b=pxOfCell(sh,g,c.to);
        if(rs)c.to=cellOfPx(sh,g,Math.max(a.x+60/z,b.x+dc),Math.max(a.y+40/z,b.y+dr));
        else{const sx=Math.max(-a.x,dc),sy=Math.max(-a.y,dr);c.from=cellOfPx(sh,g,a.x+sx,a.y+sy);c.to=cellOfPx(sh,g,b.x+sx,b.y+sy);}
        c.moved=true;chartsTouched(sh);}
      paintPics();};
    addEventListener('pointermove',mv);addEventListener('pointerup',up);addEventListener('pointercancel',up);
  });
}
function chartsTouched(sh){sh.chartsDirty=true;X.dirty=true;markDirty();}
function deleteChart(i){
  const sh=cur(),c=sh.charts[i];if(!c)return;
  c.del=true;X.chartSel=null;chartsTouched(sh);paintPics();hint('התרשים נמחק');
}
// a chart made from a block of cells, the way Excel decides: headings, a category column, series by columns or by rows
function chartCell(si,r,c){const sh=X.st.sheets[si],cell=cellAt(sh,r,c);if(!cell)return{v:null};let v=cell.f&&!cell.array?valueOf(si,r,c):cell.v;if(isErr(v))v=null;
  const d=descOf(X.st.st,cell.s);return{v:v===''||v===undefined?null:v,date:typeof v==='number'&&isDateFmt(d.fmt),fmt:d.fmt};}
// several selected areas (Ctrl) become one table: columns side by side (A1:A33 + E1:E33), or rows one under the other
function gFromAreas(areas){
  areas=areas.filter(Boolean);if(areas.length<2)return areas[0]?{...areas[0]}:null;
  const sameCols=areas.every(a=>a.c1===areas[0].c1&&a.c2===areas[0].c2);
  const uniq=a=>[...new Set(a)].sort((x,y)=>x-y);
  if(sameCols){const rows=uniq(areas.flatMap(a=>Array.from({length:a.r2-a.r1+1},(_,k)=>a.r1+k)));
    return{r1:rows[0],r2:rows[rows.length-1],c1:areas[0].c1,c2:areas[0].c2,rows:rows.length===rows[rows.length-1]-rows[0]+1?null:rows};}
  const cols=uniq(areas.flatMap(a=>Array.from({length:a.c2-a.c1+1},(_,k)=>a.c1+k)));
  return{r1:Math.min(...areas.map(a=>a.r1)),r2:Math.max(...areas.map(a=>a.r2)),c1:cols[0],c2:cols[cols.length-1],cols:cols.length===cols[cols.length-1]-cols[0]+1?null:cols};
}
const gRows=g=>g.rows||Array.from({length:g.r2-g.r1+1},(_,k)=>g.r1+k);
const gCols=g=>g.cols||Array.from({length:g.c2-g.c1+1},(_,k)=>g.c1+k);
// the text of the areas, Excel style: A1:A33,E1:E33
function gText(g){
  const runs=list=>{const out=[];let a=list[0],b=a;for(const x of list.slice(1)){if(x===b+1)b=x;else{out.push([a,b]);a=b=x;}}out.push([a,b]);return out;};
  if(g.cols)return runs(g.cols).map(([a,b])=>rangeStr({r1:g.r1,r2:g.r2,c1:a,c2:b})).join(',');
  if(g.rows)return runs(g.rows).map(([a,b])=>rangeStr({r1:a,r2:b,c1:g.c1,c2:g.c2})).join(',');
  return rangeStr(g);
}
function chartGuess(g,byRow){
  const si=X.si,RW=gRows(g),CL=gCols(g),rows=RW.length,cols=CL.length;
  if(g.cols)byRow=false;else if(g.rows)byRow=true;else if(byRow===undefined)byRow=cols>rows;
  const nS=byRow?rows:cols,nP=byRow?cols:rows;const at=(i,j)=>byRow?chartCell(si,RW[i],CL[j]):chartCell(si,RW[j],CL[i]);
  let hdr=false;if(nP>1){let txt=0,num=0;for(let i=0;i<nS;i++)if(typeof at(i,0).v==='string')txt++;for(let i=0;i<nS;i++)for(let j=1;j<Math.min(nP,40);j++)if(typeof at(i,j).v==='number')num++;hdr=txt>0&&num>0;}
  let cat=false;if(nS>1){let n=0,d=0,t=0;for(let j=hdr?1:0;j<nP;j++){const x=at(0,j);if(x.v===null)continue;n++;if(x.date)d++;else if(typeof x.v!=='number')t++;}
    cat=n>0&&(d+t)>=n*.6||hdr&&at(0,0).v===null&&n>0;}
  return{hdr,cat,byRow};
}
function chartSeries(g,o){
  const si=X.si,sh=cur(),RW=gRows(g),CL=gCols(g);const nS=o.byRow?RW.length:CL.length,nP=o.byRow?CL.length:RW.length;
  const rc=(i,j)=>o.byRow?[RW[i],CL[j]]:[RW[j],CL[i]];const at=(i,j)=>chartCell(si,...rc(i,j));
  const j0=o.hdr?1:0,j1=nP-1;if(j1<j0)return{series:[],catFmt:null};
  const R=i=>{const [ra,ca]=rc(i,j0),[rb,cb]=rc(i,j1);return XL_CHARTS.refText(sh.name,ra,ca,rb,cb);};
  let catFmt=null;if(o.cat)for(let j=j0;j<=j1;j++){const x=at(0,j);if(x.v!==null){catFmt=x.date?x.fmt:null;break;}}
  const catRef=o.cat&&nS>1?R(0):null;
  const series=[];
  for(let i=catRef?1:0;i<nS;i++){
    let has=false;for(let j=j0;j<=j1;j++)if(typeof at(i,j).v==='number'){has=true;break;}if(!has)continue;
    const [rn,cn]=rc(i,0);const nm=o.hdr?display(si,cellAt(sh,rn,cn),rn,cn).t:'';
    series.push({name:nm||`סדרה ${series.length+1}`,nameRef:o.hdr&&nm?XL_CHARTS.refText(sh.name,rn,cn,rn,cn):null,
      cat:catRef?{f:catRef,cache:[],num:!!catFmt,fmt:catFmt}:null,val:{f:R(i),cache:[],num:true,fmt:'General'},kind:'bar',pts:{},color:null});
  }
  return{series,catFmt};
}
const CH_TYPES=[['col','עמודות','chart'],['bar','פסים','cBar'],['line','קו','cLine'],['area','שטח','cArea'],['pie','עוגה','cPie'],['doughnut','טבעת','cDonut']];
function chartModel(type,base,S){
  const sh=cur(),m=Object.assign({grouping:'clustered',legend:null,labels:false,pct:false,catName:false,valFmt:null,grid:true,catHide:false,valHide:false,markers:false,hole:50,gap:150,min:null,max:null,vary:false},base||{});
  m.type=type==='col'||type==='bar'?'bar':type;m.dir=type==='bar'?'bar':'col';
  if(m.type!=='bar'&&m.grouping==='clustered')m.grouping='standard';if(m.type==='bar'&&m.grouping==='standard')m.grouping='clustered';
  const pie=m.type==='pie'||m.type==='doughnut';
  m.series=(S||[]).map((s,i)=>({...s,kind:pie?'pie':m.type,color:s.color||XL_CHARTS.autoColor(i,chAcc()),labels:m.labels,pct:m.pct,marker:m.markers}));
  if(pie)m.series=m.series.slice(0,1);
  const horiz=m.type==='bar'&&m.dir==='bar';
  m.catRev=horiz?false:!!sh.rtl;m.valPos=sh.rtl&&!horiz?'r':'l';
  if(pie){m.grid=false;}
  return m;
}
function chartDialog(idx){
  if(!window.XL_CHARTS){hint('רכיב התרשימים עוד נטען, נסו שוב בעוד רגע');return;}
  const sh=cur();if(!sh.charts)sh.charts=[];const old=idx!=null?sh.charts[idx]:null;
  if(old&&old.del)return;
  let g=null,o=null;
  if(!old){g=X.more&&X.more.length?gFromAreas([...X.more,X.sel]):region();if(!g.cols&&!g.rows&&g.r1===g.r2&&g.c1===g.c2){hint('מסמנים קודם את הנתונים לתרשים (עם הכותרות), ואז לוחצים על "תרשים"');return;}o=chartGuess(g);}
  const om=old&&old.model;
  let type=om?(om.type==='bar'?(om.dir==='bar'?'bar':'col'):om.type==='scatter'?'line':om.type):(X.chartType||'col');const type0=type;
  const firstName=()=>{const r=g?chartSeries(g,o).series:[];return r.length===1?r[0].name:'';};
  const st={legend:om?om.legend||'':null,keep:null};
  dialog(`<h3>${old?'עריכת התרשים':'הוספת תרשים'}</h3>
    <div class="xch-types" role="radiogroup" aria-label="סוג התרשים">${CH_TYPES.map(t=>`<button type="button" class="xch-ty" data-ty="${t[0]}" role="radio" aria-checked="false">${ic(t[2])}<span>${t[1]}</span></button>`).join('')}</div>
    <div class="xch-body"><div class="xch-prev" id="xchPrev"></div>
    <div class="xch-opts">
      <label class="fl">כותרת<input id="xchTitle" dir="auto" maxlength="200"></label>
      <label class="fl">טווח הנתונים<input id="xchRange" dir="ltr" spellcheck="false" placeholder="${old?'ריק = הנתונים של התרשים':'A1:A33,E1:E33'}"></label>
      <div id="xchData"><label class="ck"><input type="checkbox" id="xchHdr"> בשורה הראשונה יש כותרות</label>
      <label class="ck"><input type="checkbox" id="xchCat"> <span id="xchCatL"></span></label>
      <label class="ck"><input type="checkbox" id="xchRow"> סדרות לפי שורות</label></div>
      <div class="xch-ser" id="xchSer"></div>
      <label class="ck"><input type="checkbox" id="xchLbl"> ערכים על התרשים</label>
      <label class="fl">מקרא<select id="xchLeg"><option value="">בלי מקרא</option><option value="b">למטה</option><option value="t">למעלה</option><option value="r">בצד</option></select></label>
    </div></div>
    <div class="acts"><button type="button" data-a="x">ביטול</button><button type="button" class="pri" data-a="ok">${old?'עדכון':'הוספה'}</button></div>`,a=>{if(a==='ok')apply();});
  const inn=q('xeDlg').firstElementChild;inn.classList.add('xch');
  const $=id=>inn.querySelector('#'+id);
  if(g)$('xchRange').value=gText(g);
  $('xchTitle').value=om?om.title||'':firstName();$('xchLbl').checked=om?!!om.labels:false;
  let series=[];
  const build=()=>{
    const S=g?chartSeries(g,o).series:om.series.map(s=>({...s}));
    series=S;if(!st.keep||st.keep.length!==S.length)st.keep=S.map(()=>true);
    const pie=type==='pie'||type==='doughnut';
    if(st.legend===null)st.legend=S.length>1||pie?'b':'';
    $('xchLeg').value=st.legend;$('xchData').hidden=!g;
    if(g){$('xchHdr').checked=o.hdr;$('xchCat').checked=o.cat;$('xchRow').checked=o.byRow;$('xchRow').disabled=!!(g.cols||g.rows);
      $('xchHdr').parentNode.lastChild.textContent=o.byRow?' בעמודה הראשונה יש כותרות':' בשורה הראשונה יש כותרות';
      $('xchCatL').textContent=o.byRow?'בשורה הראשונה יש שמות או תאריכים לציר':'בעמודה הראשונה יש שמות או תאריכים לציר';}
    const first=st.keep.indexOf(true);
    $('xchSer').innerHTML=S.length?`<div class="t">${pie?'בעוגה מוצגת סדרה אחת:':'הסדרות בתרשים:'}</div>`+S.map((s,i)=>`<label class="ck"><input type="${pie?'radio':'checkbox'}" name="xchS" data-si="${i}"${pie?(i===first?' checked':''):(st.keep[i]?' checked':'')}> <span class="sw" style="background:#${s.color||XL_CHARTS.autoColor(i,chAcc())}"></span>${escH(s.name||('סדרה '+(i+1)))}</label>`).join(''):'<div class="t warn">לא נמצאו מספרים בטווח הזה</div>';
    preview();
  };
  const model=()=>{
    const pie=type==='pie'||type==='doughnut';let S=series.filter((s,i)=>st.keep[i]);
    const base=om?{...om}:{};delete base.series;
    base.title=$('xchTitle').value.trim()||null;base.labels=$('xchLbl').checked;base.legend=$('xchLeg').value||null;
    if(g){const r=chartSeries(g,o);if(r.catFmt)base.catFmt=r.catFmt;}
    if(pie&&base.labels)base.pct=false;
    return chartModel(type,base,S);
  };
  let lastM=null;
  const preview=()=>{inn.querySelectorAll('.xch-ty').forEach(b=>b.setAttribute('aria-checked',b.dataset.ty===type?'true':'false'));
    try{lastM=model();$('xchPrev').innerHTML=XL_CHARTS.svg(lastM,400,250,chartCells,{acc:chAcc(),d1904:!!X.st.d1904});}catch(e){console.warn(e);$('xchPrev').textContent='';}};
  inn.querySelector('.xch-types').addEventListener('click',e=>{const b=e.target.closest('[data-ty]');if(!b)return;const was=type==='pie'||type==='doughnut';type=b.dataset.ty;const pie=type==='pie'||type==='doughnut';
    if(pie&&!was&&!$('xchLeg').value)st.legend='b';if(pie!==was){const f=st.keep.indexOf(true);if(pie)st.keep=st.keep.map((_,j)=>j===Math.max(0,f));}build();});
  $('xchSer').addEventListener('change',e=>{const i=e.target.closest('[data-si]');if(!i)return;const k=+i.dataset.si;if(i.type==='radio')st.keep=st.keep.map((_,j)=>j===k);else st.keep[k]=i.checked;preview();});
  $('xchTitle').addEventListener('input',preview);$('xchLbl').addEventListener('change',preview);$('xchLeg').addEventListener('change',()=>{st.legend=$('xchLeg').value;preview();});
  const redo=()=>{o={hdr:$('xchHdr').checked,cat:$('xchCat').checked,byRow:o.byRow};st.keep=null;build();};
  $('xchHdr').addEventListener('change',redo);$('xchCat').addEventListener('change',redo);
  $('xchRow').addEventListener('change',()=>{o=chartGuess(g,$('xchRow').checked);st.keep=null;build();});
  $('xchRange').addEventListener('change',()=>{const v=$('xchRange').value.replace(/[\s$]/g,'').replace(/^.*!/,'');if(!v){if(old){g=null;st.keep=null;build();}return;}
    const parts=v.split(/[,;]/).filter(Boolean).map(x=>parseRange(x.replace(/^.*!/,'')));if(!parts.length||parts.some(x=>!x)){hint('טווח לא תקין, למשל A1:C20 או A1:A33,E1:E33');return;}
    g=gFromAreas(parts);o=chartGuess(g);st.keep=null;if(!$('xchTitle').value)$('xchTitle').value=firstName();build();});
  build();
  setTimeout(()=>{const t=$('xchTitle');if(t)t.focus();},40);
  function apply(){
    const m=lastM;if(!m||!m.series.length){hint('אין בטווח הזה מספרים לתרשים');return;}
    X.chartType=type;
    if(old){
      // 6.10.9: רק כותרת / מקרא / ערכים השתנו: מתקנים אותם בקובץ המקורי במקום לכתוב את כל התרשים מחדש
      if(!g&&type===type0&&st.keep.every(Boolean)){const p={};
        if((m.title||null)!==(om.title||null))p.title=m.title||null;if((m.legend||null)!==(om.legend||null))p.legend=m.legend||null;if(!!m.labels!==!!om.labels)p.labels=!!m.labels;
        if(old.graft)old.graft={...old.graft,...p};else old.patch={...(old.patch||{}),...p};/* 6.10.10: שינוי שממתין בתוך הקובץ נשאר שם */old.model={...om,title:m.title,legend:m.legend,labels:m.labels,series:om.series.map(s=>({...s,labels:m.labels}))};}
      else if(om.groups>1||om.axes>1||om.type==='scatter'){hint('בתרשים הזה (משולב, עם ציר משני או פיזור) אפשר לשנות כאן רק את הכותרת, המקרא והערכים על התרשים. שינויים אחרים עושים ב-Excel');return;}
      else{// 6.10.10: נתונים, טווח או סוג: בתוך הקובץ המקורי (graftXml), עם שינויי הכותרת, המקרא והתוויות שעוד לא נשמרו
        const p={...(old.graft||{}),...(old.patch||{})};if((m.title||null)!==(om.title||null))p.title=m.title||null;if((m.legend||null)!==(om.legend||null))p.legend=m.legend||null;if(!!m.labels!==!!om.labels)p.labels=!!m.labels;
        old.graft=p;old.patch=null;old.model=m;}
      old.changed=true;X.chartSel=idx;}
    else{
      // next to the data, like Excel: a column after the table, about 480 × 288 pixels
      // after the last filled column of these rows, and below any chart that is already there
      const g2=geo(sh),src=g;let endC=src.c2;for(const cl of sh.cells.values())if(cl.r>=src.r1&&cl.r<=src.r2&&cl.c>endC&&(cl.v!==null&&cl.v!==''||cl.f))endC=cl.c;
      const from={c:Math.min(endC+2,16375),co:0,r:src.r1,ro:0};/* 6.10.13: לא אחרי XFD - מקום לתרשים ברוחב כ-8 עמודות */let p=pxOfCell(sh,g2,from),to=cellOfPx(sh,g2,p.x+480,p.y+288);
      for(let k=0;k<20;k++){const hit=sh.charts.find(o2=>!o2.del&&o2.from&&o2.to&&!(o2.to.c<from.c||o2.from.c>to.c||o2.to.r<from.r||o2.from.r>to.r));if(!hit)break;
        from.r=Math.min(hit.to.r+2,1048560);p=pxOfCell(sh,g2,from);to=cellOfPx(sh,g2,p.x+480,p.y+288);}
      sh.charts.push({isNew:true,model:m,from,to,name:'תרשים '+(sh.charts.length+1)});X.chartSel=sh.charts.length-1;
      setTimeout(()=>{if(!X)return;scrollToCell(from.r,Math.min(to.c,from.c+5));paintPics();},30);
    }
    chartsTouched(sh);paintPics();hint(old?'התרשים עודכן':'התרשים נוסף. גוררים אותו כדי להזיז, ומהפינה כדי לשנות את הגודל');
  }
}
// writes what changed in the charts into the file's parts, just before saving
function flushCharts(){
  const st=X.st,files=st.files,XC=window.XL_CHARTS;if(!XC)return;
  for(const sh of st.sheets){
    if(!sh.charts)continue;
    // a drawing Siman added must stay linked even after an undo brought back an older copy of the sheet
    if(sh.drawNewRid&&!kids(sh.root).some(e=>e.localName==='drawing')){const de=sh.doc.createElementNS(S,'drawing');de.setAttributeNS(NS.r,'r:id',sh.drawNewRid);insertOrdered(sh.root,de);sh.dirty=true;}
    if(!sh.chartsDirty)continue;
    if(!sh.drawPath&&sh.charts.some(c=>c.isNew&&!c.del)){
      let n=1;while(files.has(`xl/drawings/drawing${n}.xml`))n++;
      sh.drawPath=`xl/drawings/drawing${n}.xml`;
      put(files,sh.drawPath,XML_HEAD+`<xdr:wsDr xmlns:xdr="${XC.NS.xdr}" xmlns:a="${XC.NS.a}"></xdr:wsDr>`);ctOverride(files,sh.drawPath,XC.CT_DRAW);
      const rid=addRel(files,sh.path,XC.RT_DRAW,`../drawings/drawing${n}.xml`);sh.drawNewRid=rid;
      const de=sh.doc.createElementNS(S,'drawing');de.setAttributeNS(NS.r,'r:id',rid);insertOrdered(sh.root,de);sh.dirty=true;
      sh.drawDoc=parseXml(txt(files,sh.drawPath));
    }
    if(!sh.drawPath){sh.charts=sh.charts.filter(c=>!c.del);sh.chartsDirty=false;continue;}
    const dd=sh.drawDoc||(sh.drawDoc=parseXml(txt(files,sh.drawPath)));const root=dd.documentElement,XD=XC.NS.xdr;
    const anchorEl=(c,rid,id)=>dd.importNode(parseXml(XC.anchorXml(c.from,c.to,rid,id,c.name||'תרשים')).documentElement,true);
    let maxId=0;for(const e of dd.getElementsByTagNameNS(XD,'cNvPr'))maxId=Math.max(maxId,+e.getAttribute('id')||0);
    const dropRel=(part,id)=>{const rp=relsPathOf(part);const s0=txt(files,rp);if(s0)put(files,rp,s0.replace(new RegExp(`<Relationship[^>]*Id="${id}"[^>]*/>`),''));};
    for(const c of sh.charts){
      if(c.del){
        if(c.el&&c.el.parentNode)c.el.parentNode.removeChild(c.el);
        if(c.part){dropRel(sh.drawPath,c.rid);
          for(const r of rels(files,c.part)){const t=resolveTarget(c.part,r.target);if(/^xl\/charts\/(colors|style)\d+\.xml$/.test(t)){files.delete(t);ctRemove(files,t);}}
          files.delete(relsPathOf(c.part));files.delete(c.part);ctRemove(files,c.part);}
        continue;
      }
      if(c.isNew){
        let n=1;while(files.has(`xl/charts/chart${n}.xml`))n++;const part=`xl/charts/chart${n}.xml`;
        put(files,part,XC.chartXml(c.model,chartCells,{acc:chAcc(),d1904:!!X.st.d1904}));ctOverride(files,part,XC.CT_CHART);
        const rid=addRel(files,sh.drawPath,XC.RT_CHART,`../charts/chart${n}.xml`);
        const el=anchorEl(c,rid,++maxId);root.appendChild(el);Object.assign(c,{el,part,rid,isNew:false,changed:false,moved:false});
        continue;
      }
      if(c.changed&&c.patch){const s0=txt(files,c.part),nx=s0&&XC.patchXml(s0,c.patch);if(nx)put(files,c.part,nx);c.patch=null;c.changed=false;}// 6.10.9: רק התיקון
      if(c.changed&&c.graft){const s0=txt(files,c.part);let nx=null;try{nx=s0&&XC.graftXml(s0,c.model,chartCells,{acc:chAcc(),d1904:!!X.st.d1904},c.graft);}catch(e){console.warn('graft',e);}
        c.graft=null;if(nx){put(files,c.part,nx);c.changed=false;}}// 6.10.10: בלי לכתוב את כל התרשים מחדש; אם לא הצליח - כתיבה מחדש כמו קודם
      if(c.changed){
        put(files,c.part,XC.chartXml(c.model,chartCells,{acc:chAcc(),d1904:!!X.st.d1904}));
        // the new chart text has no pictures or shapes of its own: only Excel's style and colour files stay linked
        for(const r of rels(files,c.part))if(!/chartStyle|chartColorStyle/.test(r.type))dropRel(c.part,r.id);
        c.changed=false;
      }
      if(c.moved&&c.el){
        if(c.el.localName==='twoCellAnchor'){
          for(const [t,p] of [['from',c.from],['to',c.to]]){const e=[...c.el.childNodes].find(n=>n.nodeType===1&&n.localName===t);if(!e)continue;
            for(const [k,v] of [['col',p.c],['colOff',Math.round(p.co*XC.EMU)],['row',p.r],['rowOff',Math.round(p.ro*XC.EMU)]]){const x=e.getElementsByTagNameNS(XD,k)[0];if(x)x.textContent=String(v);}}
        }else{
          const gf=c.el.getElementsByTagNameNS(XD,'graphicFrame')[0];const el=anchorEl(c,'rIdX',++maxId);const ng=el.getElementsByTagNameNS(XD,'graphicFrame')[0];
          if(gf&&ng)el.replaceChild(gf,ng);c.el.parentNode.replaceChild(el,c.el);c.el=el;
        }
        c.moved=false;
      }
    }
    put(files,sh.drawPath,ser(dd));
    const keepSel=X.chartSel!=null&&st.sheets[X.si]===sh?sh.charts[X.chartSel]:null;
    sh.charts=sh.charts.filter(c=>!c.del);if(st.sheets[X.si]===sh)X.chartSel=keepSel?sh.charts.indexOf(keepSel):null;
    sh.chartsDirty=false;
  }
}
/* ------------------------------------------------------------ opening and closing */
function injectCss(){if(document.getElementById('xeCss'))return;const s=document.createElement('style');s.id='xeCss';s.textContent=CSS;document.head.append(s);}
async function open(opts){
  if(X)await forceClose();
  if(!window.JSZip)throw new Error('ספריות העריכה לא נטענו');
  injectCss();
  const root=document.createElement('div');root.id='xed';root.innerHTML=shellHtml();document.body.append(root);
  X={opts,root,si:0,sel:{r1:0,c1:0,r2:0,c2:0},act:{r:0,c:0},anchor:{r:0,c:0},cursor:{r:0,c:0},hist:[],hi:-1,zoom:1,dirty:false};
  q('xeName').value=(opts.name||'גיליון חדש.xlsx').replace(/\.(xlsx|xlsm|xls)$/i,'');
  const load=document.createElement('div');load.className='xe-load';load.textContent='פותח את הגיליון לעריכה…';q('xeWrap').append(load);
  try{X.st=await prepare(opts.bytes||null);}catch(e){root.remove();X=null;throw e;}
  load.remove();X.calc=makeCalc(X);
  X.si=Math.max(0,X.st.sheets.findIndex(s=>!s.hidden));
  wire();buildTabs();render();q('xeWrap').focus({preventScroll:true});select(0,0);
  if(opts.restored){X.dirty=true;markDirty();}
  else if(window.indexedDB){const d=await DRAFT.get(draftKey());if(d&&d.bytes&&X){
    const when=new Date(d.time).toLocaleString('he-IL',{dateStyle:'short',timeStyle:'short'});
    const a=await ask('נמצאה עבודה שלא נשמרה',`הגיליון ${esc(d.name||'')} נערך כאן ב-${when} ולא נשמר. לפתוח את הגרסה הזו?`,[{v:'drop',l:'לא, לפתוח את הקובץ'},{v:'ok',l:'שחזור',cls:'pri'}]);
    if(a==='ok'){const o={...opts,bytes:d.bytes,restored:true};await forceClose();return open(o);}
    await DRAFT.del(draftKey());}}
  startDrafts();
  return true;
}
const fileName=()=>((q('xeName').value||'').trim().replace(/[\\/:*?"<>|]+/g,'').replace(/\.xlsx$/i,'')||'גיליון')+'.xlsx';
async function build(msg){X.opts.busy(true,msg||'שומר את הגיליון…');try{await nextFrame();return await buildXlsx();}finally{X.opts.busy(false);}}
async function doSave(){
  if(!X||X.saving)return;X.saving=true;
  try{const b=await build();if(await X.opts.save(fileName(),b,'xlsx')){X.dirty=false;X.savedOnce=true;markDirty();DRAFT.del(draftKey());X.opts.toast('נשמר: '+fileName());}}
  catch(e){if(!(e&&e.name==='AbortError')){console.error(e);X.opts.toast('השמירה נכשלה: '+(e.message||e));}}finally{if(X)X.saving=false;}
}
/* 6.10.14: את ה-PDF מצייר OFFICE_EDIT.toPdf לפי התאים שבקובץ, בלי אזור ההדפסה. לכן הוא מקבל עותק שבו כל גיליון מצומצם לאזור של printArea
   (המוגדר, או עד התא האחרון שמודפס בו משהו), כמו בהדפסה. הנוסחאות יוצאות מהעותק: הערכים השמורים נשארים, ונוסחה משותפת לא נשארת בלי התא הראשי שלה */
async function pdfBytes(b){
  const z=await JSZip.loadAsync(b);
  for(const sh of X.st.sheets){if(sh.hidden||!sh.path||!z.file(sh.path))continue;const A=printArea(sh),inA=(r,c)=>r>=A.r1&&r<=A.r2&&c>=A.c1&&c<=A.c2;
    let d;try{d=parseXml(await z.file(sh.path).async('string'));}catch(e){continue;}
    for(const c of [...d.getElementsByTagNameNS(S,'c')]){const a=parseRange(c.getAttribute('r')||'');if(a&&!inA(a.r1,a.c1))c.parentNode.removeChild(c);else{const f=kid(c,'f');if(f)c.removeChild(f);}}
    for(const m of [...d.getElementsByTagNameNS(S,'mergeCell')]){const g=parseRange(m.getAttribute('ref')||'');if(g&&!(inA(g.r1,g.c1)&&inA(g.r2,g.c2)))m.parentNode.removeChild(m);}
    const dm=d.getElementsByTagNameNS(S,'dimension')[0];if(dm)dm.setAttribute('ref',rangeStr(A));
    z.file(sh.path,ser(d));}
  return z.generateAsync({type:'uint8array',compression:'DEFLATE'});
}
async function doPdf(){
  if(!X||X.saving)return;X.saving=true;
  try{const b=await build('מכין PDF…');X.opts.busy(true,'מכין PDF…');const pdf=await X.opts.toPdf(await pdfBytes(b));X.opts.busy(false);const n=fileName().replace(/\.xlsx$/,'.pdf');if(await X.opts.save(n,pdf,'pdf'))X.opts.toast('נשמר: '+n);}
  catch(e){X.opts.busy(false);if(!(e&&e.name==='AbortError')){console.error(e);X.opts.toast('יצירת ה-PDF נכשלה: '+(e.message||e));}}finally{if(X)X.saving=false;}
}
async function doDesk(){
  if(!X||X.saving)return;X.saving=true;
  try{const b=await build('מכין את הגיליון לחתימה…');const f=new File([b],fileName(),{type:XLSX_MIME});const o=X.opts;DRAFT.del(draftKey());await forceClose();await o.toDesk(f);}
  catch(e){console.error(e);if(X){X.saving=false;X.opts.toast('לא הצלחתי לפתוח לחתימה: '+(e.message||e));}}
}
async function doClose(){
  if(!X)return;commitEdit();
  if(X.dirty){const a=await ask('לשמור את השינויים?',`יש שינויים ב-${esc(fileName())} שעוד לא נשמרו.`,[{v:'x',l:'ביטול'},{v:'drop',l:'סגירה בלי לשמור',cls:'warn'},{v:'save',l:'שמירה',cls:'pri'}]);
    if(!a)return;if(a==='save'){await doSave();if(X&&X.dirty)return;}}
  DRAFT.del(draftKey());
  const o=X.opts;await forceClose();o.onClose&&o.onClose();
}
async function forceClose(){
  if(!X)return;const x=X;clearInterval(x.draftT);
  window.removeEventListener('keydown',x.onKey,true);window.removeEventListener('copy',x.onCopy,true);window.removeEventListener('cut',x.onCopy,true);window.removeEventListener('paste',x.onPaste,true);
  window.removeEventListener('dragover',x.onDrag,true);window.removeEventListener('drop',x.onDrag,true);window.removeEventListener('beforeunload',x.onUnload);
  document.removeEventListener('pointerdown',x.onDown,true);window.removeEventListener('resize',x.onResize);window.removeEventListener('mouseup',x.onUp);
  for(const sh of (x.st&&x.st.sheets)||[])for(const p of sh.pics||[])try{URL.revokeObjectURL(p.url);}catch(_){}
  x.root.remove();X=null;
}
/* ---------- the assistant: describes the workbook and makes the changes it is asked for ---------- */
const aiHex=c=>{if(c===null||c===false||c==='none')return null;c=String(c||'').trim().replace(/^#/,'');if(/^[0-9a-f]{3}$/i.test(c))c=c.replace(/./g,x=>x+x);return /^[0-9a-f]{6}$/i.test(c)?c.toUpperCase():undefined;};
const aiCol=s=>{s=String(s).toUpperCase().replace(/[^A-Z]/g,'');let n=0;for(const ch of s)n=n*26+ch.charCodeAt(0)-64;return n-1;};
/* 6.10.12: הטווח שהעוזר מבקש נחתך לגבולות הגיליון (שורה 1048576, עמודה XFD); מחוצה להם נוצרו תאים שהופכים את הקובץ לפגום */
function aiRange(s){const g=aiRange0(s);if(!g)return null;if(g.r2<0||g.c2<0||g.r1>1048575||g.c1>16383)return null;
  return{...g,r1:Math.max(0,g.r1),c1:Math.max(0,g.c1),r2:Math.min(1048575,g.r2),c2:Math.min(16383,g.c2)};}
function aiRange0(s){
  if(s&&typeof s==='object'&&'r1' in s)return s;
  s=String(s||'').trim().toUpperCase().replace(/\$/g,'');
  if(!s||s==='SELECTION')return{...X.sel};
  const sh=cur();
  if(s==='ALL'||s==='USED')return{r1:0,c1:0,r2:Math.max(0,sh.maxR),c2:Math.max(0,sh.maxC)};
  let m=/^([A-Z]{1,3}):([A-Z]{1,3})$/.exec(s);if(m){const a=aiCol(m[1]),b=aiCol(m[2]);return{r1:0,r2:Math.max(0,sh.maxR),c1:Math.min(a,b),c2:Math.max(a,b)};}
  m=/^(\d+):(\d+)$/.exec(s);if(m){const a=+m[1]-1,b=+m[2]-1;return{r1:Math.min(a,b),r2:Math.max(a,b),c1:0,c2:Math.max(0,sh.maxC)};}
  if(/^[A-Z]{1,3}$/.test(s)){const c=aiCol(s);return{r1:0,r2:Math.max(0,sh.maxR),c1:c,c2:c};}
  if(/^\d+$/.test(s)){const r=+s-1;return{r1:r,r2:r,c1:0,c2:Math.max(0,sh.maxC)};}
  const g=parseRange(s);if(!g)return null;
  return{r1:Math.min(g.r1,g.r2),r2:Math.max(g.r1,g.r2),c1:Math.min(g.c1,g.c2),c2:Math.max(g.c1,g.c2)};
}
function aiContext(){
  if(!X)return null;commitEdit();
  const st=X.st,sh=cur();const lines=[];let total=0,cut=false;
  const R=Math.min(sh.maxR,299),C=Math.min(sh.maxC,39);
  for(let r=0;r<=R&&!cut;r++){const vals=[];let any=false;
    for(let c=0;c<=C;c++){const cell=cellAt(sh,r,c);if(!cell){vals.push('');continue;}
      let t=cell.f?'='+cell.f+' → '+display(X.si,{...cell,f:cell.f},r,c).t:display(X.si,cell,r,c).t;
      const d=descOf(st.st,cell.s);const tags=[];if(d.font.b)tags.push('B');if(d.bg)tags.push('bg#'+d.bg);if(d.font.color&&d.font.color!=='000000')tags.push('c#'+d.font.color);
      if(t!==''||tags.length){any=true;vals.push(refOf(r,c)+'='+String(t).slice(0,60)+(tags.length?'{'+tags.join(',')+'}':''));}else vals.push('');}
    if(!any)continue;const l=`שורה ${r+1}: `+vals.filter(Boolean).join(' | ');if(total+l.length>50000){cut=true;break;}lines.push(l);total+=l.length;}
  const merges=sh.merges.slice(0,30).map(rangeStr).join(', ');
  const widths=[];for(let c=0;c<=Math.min(C,15);c++){const ci=sh.cols.get(c);if(ci&&ci.w!=null)widths.push(colName(c)+':'+(+ci.w).toFixed(1));}
  return {kind:'xlsx',name:X.opts.name||'',text:
`סוג הקובץ: חוברת Excel. גיליונות: ${st.sheets.filter(s=>!s.hidden).map(s=>'"'+s.name+'"').join(', ')}. הגיליון הפתוח: "${sh.name}" (${sh.rtl?'מימין לשמאל':'משמאל לימין'}).
טווח בשימוש: A1:${refOf(Math.max(0,sh.maxR),Math.max(0,sh.maxC))}. התאים המסומנים: ${rangeStr(X.sel)}. הקפאה: ${sh.freeze?`${sh.freeze.r} שורות, ${sh.freeze.c} עמודות`:'אין'}.
${merges?'תאים ממוזגים: '+merges+'\n':''}${widths.length?'רוחב עמודות (תווים): '+widths.join(', ')+'\n':''}תוכן הגיליון (תא=ערך, נוסחה מוצגת עם התוצאה, {B}=מודגש, bg=רקע):
${lines.join('\n')||'(הגיליון ריק)'}${cut?'\n…הגיליון ארוך יותר, הוצגו רק השורות הראשונות':''}`};
}
const NUMF={currency:'[$₪-40D] #,##0.00',shekel:'[$₪-40D] #,##0.00',ils:'[$₪-40D] #,##0.00',dollar:'"$"#,##0.00',usd:'"$"#,##0.00',euro:'"€"#,##0.00',
  number:'#,##0.00',thousands:'#,##0',integer:'0',percent:'0%',percent2:'0.00%',date:'dd/mm/yyyy',time:'h:mm',text:'@',general:'General'};
function aiCh(st){
  const ch={};const f={};
  if(st.bold!==undefined)f.b=!!st.bold;if(st.italic!==undefined)f.i=!!st.italic;if(st.strike!==undefined)f.strike=!!st.strike;
  if(st.underline!==undefined)f.u=st.underline?(st.underline==='double'?'double':'single'):null;
  if(+st.size>0)f.sz=Math.max(1,Math.min(409,+st.size));if(st.font)f.name=String(st.font);
  const c=aiHex(st.color);if(c)f.color=c;
  if(Object.keys(f).length)ch.font=f;
  const bg=aiHex(st.fill!==undefined?st.fill:st.background);if(bg!==undefined)ch.bg=bg;
  const al={};const H={right:'right',left:'left',center:'center',justify:'justify',general:null,ימין:'right',שמאל:'left',מרכז:'center'};
  if(st.align!==undefined&&st.align in H)al.h=H[st.align];
  const V={top:'top',middle:'center',center:'center',bottom:null};if(st.valign!==undefined&&st.valign in V)al.v=V[st.valign];
  if(st.wrap!==undefined)al.wrap=!!st.wrap;if(st.indent!==undefined)al.indent=Math.max(0,+st.indent|0)||null;
  if(Object.keys(al).length)ch.al=al;
  const nf=st.numFormat||st.format;if(nf)ch.fmt=NUMF[String(nf).toLowerCase()]||String(nf);
  return ch;
}
function aiEach(s,fn){const sh=cur();const n=(s.r2-s.r1+1)*(s.c2-s.c1+1);if(n>200000)return;
  for(let r=s.r1;r<=s.r2;r++)for(let c=s.c1;c<=s.c2;c++){let cell=cellAt(sh,r,c);if(!cell){cell={r,c,s:0,t:'n',v:null,f:null,mod:true};sh.cells.set(key(r,c),cell);}fn(cell);}}
function aiBorders(s,kind){
  const T={style:'thin',color:'000000'},K={style:'medium',color:'000000'};kind=String(kind||'all');
  aiEach(s,cell=>{const top=cell.r===s.r1,bot=cell.r===s.r2,lft=cell.c===s.c1,rgt=cell.c===s.c2;let bd=null;
    if(kind==='all')bd={top:T,bottom:T,left:T,right:T};else if(kind==='none')bd={top:null,bottom:null,left:null,right:null};
    else if(kind==='outside'||kind==='thick'){const B2=kind==='thick'?K:T;bd={};if(top)bd.top=B2;if(bot)bd.bottom=B2;if(lft)bd.left=B2;if(rgt)bd.right=B2;if(!Object.keys(bd).length)return;}
    else if(kind==='bottom'){if(!bot)return;bd={bottom:T};}else if(kind==='top'){if(!top)return;bd={top:T};}
    else if(kind==='dbottom'||kind==='double'){if(!bot)return;bd={bottom:{style:'double',color:'000000'}};}else return;
    cell.s=newXf(X.st.st,cell.s,{bd});cell.mod=true;});
}
function aiStyleRange(s,st){
  const ch=aiCh(st||{});if(Object.keys(ch).length)aiEach(s,cell=>{cell.s=newXf(X.st.st,cell.s,ch);cell.mod=true;});
  if(st&&st.border)aiBorders(s,st.border);
  X.styleDirty=true;X.st.st.css=null;
}
function aiPut(r,c,v){const sh=cur();
  if(v===null||v===undefined)v='';
  if(typeof v==='number')v=String(v);else if(typeof v==='boolean')v=v?'TRUE':'FALSE';else v=String(v);
  putValue(sh,r,c,v);}
function aiAutoFit(c){const sh=cur();const cv=document.createElement('canvas').getContext('2d');let w=40;
  for(const cell of sh.cells.values()){if(cell.c!==c)continue;const d=descOf(X.st.st,cell.s);const t=display(X.si,cell,cell.r,cell.c).t;if(!t)continue;
    cv.font=`${d.font.i?'italic ':''}${d.font.b?'700 ':''}${d.font.sz*4/3}px "${d.font.name}",Arial`;w=Math.max(w,Math.min(900,cv.measureText(t).width+14));}
  const ci=sh.cols.get(c)||{};sh.cols.set(c,{...ci,w:Math.max(1,(w-5)/7),custom:'1',hidden:false});}
// 6.10.9: שם גיליון חוקי (בלי תווים אסורים, תווי בקרה וגרש בקצוות), עד 31 תווים
const sheetNameOk=n=>n==null?'':String(n).replace(/[\\\/?*\[\]:\u0000-\u001F]/g,'').replace(/^'+|'+$/g,'').trim().slice(0,31);
function renameSheet(sh,nm){
  const old=sh.name,R=f=>renameRefs(f,old,nm),files=X.st.files;
  sh.name=nm;sh.el.setAttribute('name',nm);X.wbDirty=true;X.formulaTouched=true;sh.dirty=true;
  for(const s2 of X.st.sheets){
    for(const c of s2.cells.values())if(c.f){const nf=R(c.f);if(nf!==c.f){c.f=nf;delete c.ast;c.mod=true;s2.dirty=true;}}
    const root=s2.root;
    if(root){const fe=[...root.getElementsByTagNameNS(S,'formula'),...root.getElementsByTagNameNS(S,'formula1'),...root.getElementsByTagNameNS(S,'formula2')];
      for(const x of root.getElementsByTagNameNS(S,'extLst'))fe.push(...x.getElementsByTagNameNS('*','f'));
      for(const e of fe){const nf=R(e.textContent);if(nf!==e.textContent){e.textContent=nf;s2.dirty=true;}}
      for(const e of root.getElementsByTagNameNS(S,'hyperlink')){const l=e.getAttribute('location');if(l&&R(l)!==l){e.setAttribute('location',R(l));s2.dirty=true;}}}
    for(const c of s2.charts||[])for(const sr of (c.model&&c.model.series)||[]){if(sr.nameRef)sr.nameRef=R(sr.nameRef);for(const d of [sr.cat,sr.val])if(d&&d.f)d.f=R(d.f);}
  }
  for(const dn of X.st.wbDoc.getElementsByTagNameNS(S,'definedName'))dn.textContent=R(dn.textContent);
  for(const p of [...files.keys()]){const ch=/^xl\/charts\/[^/]+\.xml$/.test(p)&&!/\/(style|colors)\d*\.xml$/.test(p),pv=/^xl\/pivotCache\/pivotCacheDefinition[^/]*\.xml$/.test(p);if(!ch&&!pv)continue;
    const s0=txt(files,p);if(!s0||!s0.includes(ch?'f>':'worksheetSource'))continue;let d;try{d=parseXml(s0);}catch(e){continue;}let chg=false;
    if(ch){for(const e of d.getElementsByTagNameNS('*','f')){const nf=R(e.textContent);if(nf!==e.textContent){e.textContent=nf;chg=true;}}}
    else for(const e of d.getElementsByTagNameNS('*','worksheetSource'))if((e.getAttribute('sheet')||'').toLowerCase()===old.toLowerCase()){e.setAttribute('sheet',nm);chg=true;}
    if(chg)put(files,p,ser(d));}
}
function aiSheet(name){if(!name)return true;const i=X.st.sheets.findIndex(s=>s.name.toLowerCase()===String(name).toLowerCase());if(i<0)return false;if(i!==X.si){X.si=i;X.sel={r1:0,c1:0,r2:0,c2:0};X.act={r:0,c:0};buildTabs();}return true;}
function aiApply(actions){
  if(!X)throw new Error('העורך סגור');commitEdit();
  const mark={hi:X.hi,si:X.si,sheets:X.st.sheets.length,n0:X.hseq||0};const done=[],skipped=[];
  const one=fn=>change(fn,true);
  for(const a of (Array.isArray(actions)?actions:[]).slice(0,120)){
    if(!a||typeof a!=='object')continue;const op=String(a.op||a.action||'').toLowerCase();
    try{
      if(a.sheet&&!/^(addsheet|newsheet|renamesheet)$/.test(op)&&!aiSheet(a.sheet)){skipped.push(op);continue;}
      if(op==='set'||op==='write'||op==='values'){
        let n=0;
        one(()=>{
          if(a.cells&&typeof a.cells==='object')for(const [ref,v] of Object.entries(a.cells)){const g=aiRange(ref);if(g){aiPut(g.r1,g.c1,v);n++;}}
          const rows=Array.isArray(a.values)?a.values:Array.isArray(a.rows)?a.rows:null;
          if(rows){const g=aiRange(a.range||a.at||a.start||'A1');if(g)rows.slice(0,2000).forEach((row,i)=>(Array.isArray(row)?row:[row]).slice(0,200).forEach((v,j)=>{aiPut(g.r1+i,g.c1+j,v);n++;}));}
          if(a.value!==undefined&&a.range){const g=aiRange(a.range);if(g)for(let r=g.r1;r<=g.r2;r++)for(let c=g.c1;c<=g.c2;c++){aiPut(r,c,a.value);n++;}}
        });
        n?done.push(op):skipped.push(op);
      }
      else if(op==='format'||op==='style'){const g=aiRange(a.range);if(!g){skipped.push(op);continue;}one(()=>aiStyleRange(g,a.style||a.format||a));done.push(op);}
      else if(op==='border'||op==='borders'){const g=aiRange(a.range);if(!g){skipped.push(op);continue;}one(()=>{aiBorders(g,a.kind||a.style||'all');X.styleDirty=true;X.st.st.css=null;});done.push(op);}
      else if(op==='table'||op==='tablestyle'){const g=aiRange(a.range||'used');if(!g){skipped.push(op);continue;}
        const hc=aiHex(a.headerColor)||'1F4E78',ht=aiHex(a.headerText)||'FFFFFF',bc=aiHex(a.bandColor)||'DDEBF7';
        one(()=>{aiBorders(g,'all');aiStyleRange({...g,r2:g.r1},{bold:true,fill:hc,color:ht,align:'center',valign:'middle'});
          if(a.banded!==false)for(let r=g.r1+1;r<=g.r2;r++)if((r-g.r1)%2===0)aiStyleRange({...g,r1:r,r2:r},{fill:bc});
          if(a.autofit!==false)for(let c=g.c1;c<=g.c2;c++)aiAutoFit(c);});done.push(op);}
      else if(op==='merge'||op==='unmerge'){const g=aiRange(a.range);if(!g){skipped.push(op);continue;}const sh=cur();
        one(()=>{sh.merges=sh.merges.filter(x=>!(x.r2>=g.r1&&x.r1<=g.r2&&x.c2>=g.c1&&x.c1<=g.c2));
          if(op==='merge'&&(g.r1!==g.r2||g.c1!==g.c2)){for(const c of sh.cells.values())if(c.r>=g.r1&&c.r<=g.r2&&c.c>=g.c1&&c.c<=g.c2&&!(c.r===g.r1&&c.c===g.c1)){c.v=null;c.f=null;c.t='n';delete c.ast;delete c.array;delete c.sidx;c.mod=true;}/* 6.10.12: כמו ניקוי תא */
            sh.merges.push({...g});let tl=cellAt(sh,g.r1,g.c1);if(!tl){tl={r:g.r1,c:g.c1,s:0,t:'n',v:null,f:null};sh.cells.set(key(g.r1,g.c1),tl);}
            if(a.center!==false){tl.s=newXf(X.st.st,tl.s,{al:{h:'center',v:'center'}});X.styleDirty=true;X.st.st.css=null;}tl.mod=true;}});done.push(op);}
      else if(op==='insertrows'||op==='deleterows'||op==='insertcols'||op==='deletecols'){
        const col=/cols/.test(op),n=Math.max(1,Math.min(1000,+a.count||1));
        /* 6.10.11: עמודה כמספר (at:3) היא עמודה 3; לפני כן aiCol("3") נתן ‎-1‎, ומחיקה הזיזה תאים לעמודה שלילית */
        const ac=a.at!=null?a.at:a.col,at=col?Math.max(0,/^\s*\d+\s*$/.test(String(ac))?+ac-1:aiCol(ac||'A')):Math.max(0,(+a.at||+a.row||1)-1);
        structural(col?'c':'r',at,/^delete/.test(op)?-n:n);done.push(op);}
      else if(op==='colwidth'||op==='width'||op==='autofit'){const g=aiRange(a.cols||a.range||a.col||'used');if(!g){skipped.push(op);continue;}const sh=cur();
        one(()=>{for(let c=g.c1;c<=g.c2;c++){if(op==='autofit'||a.width==='auto'||!(+a.width>0))aiAutoFit(c);else{const ci=sh.cols.get(c)||{style:null};sh.cols.set(c,{...ci,w:Math.min(255,+a.width),custom:'1',hidden:false});/* 6.10.12: המקסימום של Excel */}}if(sh.g){sh.g.rows=0;sh.g.cols=0;}});done.push(op);}
      else if(op==='rowheight'||op==='height'){const g=aiRange(a.rows||a.range||'1');const v=Math.min(409,+a.height);/* 6.10.12: המקסימום של Excel */if(!g||!(v>0)){skipped.push(op);continue;}const sh=cur();
        one(()=>{for(let i=g.r1;i<=g.r2;i++){let info=sh.rows.get(i);if(!info){info={attrs:{},ht:null,hidden:false};sh.rows.set(i,info);}info.ht=v;info.attrs.ht=String(v);info.attrs.customHeight='1';}if(sh.g){sh.g.rows=0;sh.g.cols=0;}});done.push(op);}
      else if(op==='reversecols'||op==='reversecolumns'||op==='mirrorcols'||op==='flipcols'){
        reverseCols(a.range||a.cols||'used')?done.push(op):skipped.push(op);}
      else if(op==='reordercols'||op==='ordercols'||op==='movecols'){
        // "order": the columns from left to right in the new order — letters ("C","A","B") or header texts ("מק\"ט")
        const g=colsBlock(a.range||a.cols||'used');const list=Array.isArray(a.order)?a.order:Array.isArray(a.columns)?a.columns:null;
        if(!g||!list){skipped.push(op);continue;}
        const sh=cur();let hr=Infinity;for(const c of sh.cells.values())if(c.c>=g.c1&&c.c<=g.c2&&c.r>=g.r1&&c.v!=null&&c.v!=='')hr=Math.min(hr,c.r);if(!isFinite(hr))hr=g.r1;const heads=new Map();for(let c=g.c1;c<=g.c2;c++){const h=cellAt(sh,hr,c);if(h&&h.v!=null)heads.set(String(display(X.si,h,hr,c).t).trim(),c);}
        const seen=new Set(),perm=[];
        for(const it of list){let c=null;const t=String(it).trim();
          if(/^[A-Za-z]{1,3}$/.test(t))c=aiCol(t);else if(/^\d+$/.test(t))c=g.c1+(+t)-1;else if(heads.has(t))c=heads.get(t);
          else{for(const [h,cc] of heads)if(h.replace(/["'״׳\s]/g,'')===t.replace(/["'״׳\s]/g,'')){c=cc;break;}}
          if(c!==null&&c>=g.c1&&c<=g.c2&&!seen.has(c)){seen.add(c);perm.push(c);}}
        for(let c=g.c1;c<=g.c2;c++)if(!seen.has(c))perm.push(c); // columns not named keep their order, after the named ones
        reorderCols(g,perm)?done.push(op):skipped.push(op);}
      else if(op==='freeze'){const sh=cur();const r=Math.max(0,+a.rows||0),c=Math.max(0,+a.cols||0);sh.freeze=r||c?{r,c}:null;sh.viewDirty=true;touch();done.push(op);}
      else if(op==='sort'){const g=aiRange(a.range||'used');if(!g){skipped.push(op);continue;}
        const by=a.by!==undefined?(/^\d+$/.test(String(a.by))?g.c1+(+a.by)-1:aiCol(a.by)):g.c1;
        const whole=!a.range||/^(used|all|selection)$/i.test(String(a.range));
        let ok;
        if(whole){const c=Math.max(g.c1,Math.min(g.c2,by)),sh=cur();
          // 6.10.9: מתחילים מתא מלא בעמודת המיון שסביבו יש טבלה (כותרת ושורה ריקה מעל הטבלה עצרו את המיון, ובכל זאת נאמר "מיינתי")
          const rs=[...sh.cells.values()].filter(x=>x.c===c&&x.r>=g.r1&&x.r<=g.r2&&(x.v!==null&&x.v!==''||x.f)).map(x=>x.r).sort((p,q)=>p-q);
          let r0=rs.length?rs[0]:g.r1;
          for(const r of rs.slice(0,60)){X.act={r,c};X.sel={r1:r,c1:c,r2:r,c2:c};const t=region();if(t.r2>r){r0=r;break;}}
          X.act={r:r0,c};X.sel={r1:r0,c1:c,r2:r0,c2:c};ok=sortSel(!!a.desc||a.order==='desc',true);}
        else{let s={...g};if(a.header!==false&&s.r2>s.r1){const h=cellAt(cur(),s.r1,by);if(h&&typeof h.v==='string')s.r1++;}
          X.sel=s;X.act={r:s.r1,c:Math.max(s.c1,Math.min(s.c2,by))};ok=sortSel(!!a.desc||a.order==='desc',false);}
        ok?done.push(op):skipped.push(op);}
      else if(op==='clear'){const g=aiRange(a.range);if(!g){skipped.push(op);continue;}const sh=cur();
        one(()=>{for(const cell of [...sh.cells.values()])if(cell.r>=g.r1&&cell.r<=g.r2&&cell.c>=g.c1&&cell.c<=g.c2){if(a.formats){cell.s=0;}if(a.values!==false){cell.v=null;cell.f=null;cell.t='n';delete cell.ast;}cell.mod=true;}X.st.st.css=null;});done.push(op);}
      else if(op==='direction'||op==='rtl'){const sh=cur();sh.rtl=a.rtl!==undefined?!!a.rtl:a.dir!=='ltr';sh.viewDirty=true;touch();done.push(op);}
      else if(op==='addsheet'||op==='newsheet'){const back=X.si;addSheet();const sh=cur();const nm=sheetNameOk(a.name);/* 6.10.9: שם כפול נבדק בלי תלות באותיות גדולות, כמו ב-Excel */
        if(nm&&!X.st.sheets.some(s=>s!==sh&&s.name.toLowerCase()===nm.toLowerCase())){sh.name=nm;sh.el.setAttribute('name',sh.name);X.wbDirty=true;}X.si=back;X.sel={r1:0,c1:0,r2:0,c2:0};X.act={r:0,c:0};buildTabs();done.push(op);}
      else if(op==='renamesheet'){const lc=x=>String(x).toLowerCase();const sh=a.from?X.st.sheets.find(s=>lc(s.name)===lc(a.from)):cur();const nm=sheetNameOk(a.name);
        if(!sh||!nm||X.st.sheets.some(s=>s!==sh&&lc(s.name)===lc(nm))){skipped.push(op);continue;}
        // 6.10.9: גם הנוסחאות, השמות המוגדרים והתרשימים שמפנים לגיליון מקבלים את השם החדש (אחרת #REF!), בתוך ההיסטוריה כדי שהביטול יחזיר הכול
        if(sh.name!==nm)one(()=>renameSheet(sh,nm));buildTabs();done.push(op);}
      else if(op==='select'||op==='goto'){const g=aiRange(a.range);if(g){X.sel=g;X.act={r:g.r1,c:g.c1};done.push(op);}}
      else skipped.push(op||'?');
    }catch(e){console.warn('assistant action',a,e);skipped.push(op);}
  }
  if(X.si!==mark.si&&X.st.sheets[mark.si]){X.si=mark.si;X.sel={r1:0,c1:0,r2:0,c2:0};X.act={r:0,c:0};}
  X.calc.reset();buildTabs();markDirty();render();paintSel();
  mark.n1=X.hseq||0;// 6.10.9: עד איזה צעד בהיסטוריה הגיע העוזר
  return {done:done.length,skipped:skipped.length,mark};
}
function aiRevert(mark){
  if(!X||!mark)return false;commitEdit();
  // 6.10.9: הצעד הראשון של העוזר נמצא לפי המספר שלו, לא לפי מקום ברשימה (כשההיסטוריה מלאה הצעדים הישנים נזרקים והמקומות זזים)
  if(mark.n0!==undefined&&mark.n1>mark.n0){const i=X.hist.findIndex(h=>h.n===mark.n0+1);
    if(i<0){setTimeout(()=>hint('אי אפשר לבטל את השינוי הזה: הוא כבר לא בהיסטוריית הביטול (היו אחריו הרבה שינויים). אפשר לסגור בלי לשמור'),0);return false;}
    while(X.hi>=i)undo();}
  else if(mark.n0===undefined)while(X.hi>mark.hi)undo();
  // sheets the assistant added are taken out again
  for(let i=mark.sheets;i<X.st.sheets.length;i++){const sh=X.st.sheets[i];if(!sh.hidden){sh.hidden=true;sh.el.setAttribute('state','hidden');X.wbDirty=true;X.dirty=true;}}
  X.si=Math.min(mark.si,X.st.sheets.length-1);buildTabs();render();paintSel();return true;
}
async function shareFile(fmt){
  if(!X)throw new Error('אין גיליון פתוח');if(X.editing)commitEdit();
  const b=await buildXlsx();
  if(fmt!=='pdf')return new File([b],fileName(),{type:XLSX_MIME});
  try{const pdf=await X.opts.toPdf(await pdfBytes(b));return new File([pdf],fileName().replace(/\.xlsx$/i,'')+'.pdf',{type:'application/pdf'});}finally{X&&X.opts.busy(false);}
}
window.XLSX_EDITOR={open,close:forceClose,isOpen:()=>!!X,share:{file:shareFile,name:()=>X?fileName():''},
  assist:{context:aiContext,apply:aiApply,revert:aiRevert,root:()=>X&&X.root},
  _test:{get X(){return X;},reverseCols,reorderCols,colsBlock,filterOf,toggleFilter,setColFilter,applyFilter,addRule,cfPick,cfCss,dvDialog,dvCheck,dvAt,dvItems,removeDups,hideSel,unhideSel,fillDir,cycleRef,region,evalF:(f)=>X.calc.evalF(f,X.si),buildXlsx:()=>buildXlsx(),setInput,select,style,borders,toggleMerge,insRows,insCols,delRows,delCols,sortSel,autoSum,undo,redo,doPaste,doCopy,display:(r,c)=>display(X.si,cellAt(cur(),r,c),r,c).t,parseFormula,moveFormula,shiftFormula}};
})();
