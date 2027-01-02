/* Excel: reading an uploaded roster and making the download. Carried over from the current app. */
const XL = (()=>{
const DOW = ["Sun","Mon","Tue","Wed","Thu","Fri","Sat"], MONTHS = ["jan","feb","mar","apr","may","jun","jul","aug","sep","oct","nov","dec"];
let INFO = {}, ORDER = [];
const info = c => INFO[c] || {label:c, ar:""}, isWork = c => !!(INFO[c] && INFO[c].work), isLeave = c => !!c && c!=="OFF" && !isWork(c), tm = c => (INFO[c] && INFO[c].time) || "";
const mainOf = c => INFO[c] && INFO[c].base || c;
const inkOn = h => { const n=parseInt(String(h).slice(1),16), f=v=>{v/=255;return v<=.03928?v/12.92:((v+.055)/1.055)**2.4}; const l=.2126*f(n>>16)+.7152*f(n>>8&255)+.0722*f(n&255); return l>.32?"#1A1405":"#FFFFFF"; };
const b64ToBytes = b => Uint8Array.from(atob(b), c=>c.charCodeAt(0));
const keyOf = (y,m) => y+"-"+String(m+1).padStart(2,"0");
function setup(list){ INFO = {OFF:{label:"Off day",ar:"إجازة أسبوعية"}}; ORDER = []; list.forEach(x=>{ INFO[x.code]=x; ORDER.push(x.code); }); const i=ORDER.findIndex(c=>!INFO[c].work); ORDER.splice(i<0?ORDER.length:i,0,"OFF"); }
const NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const clone = o => JSON.parse(JSON.stringify(o));
function xmlParse(s){ const d=new DOMParser().parseFromString(s,"application/xml");
  if (d.getElementsByTagName("parsererror").length) throw new Error("The Excel file looks damaged."); return d; }
function xmlOut(d){ const s=new XMLSerializer().serializeToString(d);
  return /^<\?xml/.test(s) ? s : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'+s; }
const kids = (el,name) => el ? [...el.children].filter(e=>e.localName===name) : [];
function cellRC(ref){ const m=/^([A-Z]+)(\d+)$/.exec(ref||""); if(!m) return null;
  let c=0; for(const ch of m[1]) c=c*26+ch.charCodeAt(0)-64; return {r:+m[2]-1, c:c-1}; }
function colName(c){ let s=""; for(c++; c>0; c=Math.floor((c-1)/26)) s=String.fromCharCode(65+(c-1)%26)+s; return s; }
function runText(el){ let s=""; for(const k of el.children){ if(k.localName==="t") s+=k.textContent; else if(k.localName==="r") kids(k,"t").forEach(t=>s+=t.textContent); } return s; }
const partPath = t => t.startsWith("/") ? t.slice(1) : "xl/"+t.replace(/^\.\//,"");

function sheetRows(doc, sst){
  const grid = [];
  for (const row of kids(kids(doc.documentElement,"sheetData")[0],"row")){
    for (const cell of kids(row,"c")){
      const p = cellRC(cell.getAttribute("r")); if(!p) continue;
      const t = cell.getAttribute("t"), v = kids(cell,"v")[0]?.textContent;
      let val = "";
      if (t==="s") val = sst[+v] ?? "";
      else if (t==="inlineStr") val = kids(cell,"is")[0] ? runText(kids(cell,"is")[0]) : "";
      else if (t==="str" || t==="e") val = v ?? "";
      else if (t==="b") val = v==="1";
      else if (v!=null && v!=="") val = Number(v);
      (grid[p.r] ||= [])[p.c] = val;
    }
  }
  let width = 0; for (let r=0; r<grid.length; r++) if (grid[r] && grid[r].length>width) width = grid[r].length;
  return Array.from({length:grid.length}, (_,r)=>Array.from({length:width}, (_,c)=>grid[r]?.[c] ?? ""));
}
// Opens every sheet of the workbook. Each month is one sheet; book.sheets[i] = {name, path, el, doc, rows}.
async function openBook(bytes){
  if (typeof JSZip==="undefined") throw new Error("The Excel reader didn’t load. Check your internet connection.");
  const zip = await JSZip.loadAsync(bytes);
  const read = async p => { const f=zip.file(p); if(!f) throw new Error("This doesn’t look like an .xlsx file."); return xmlParse(await f.async("string")); };
  const wbDoc = await read("xl/workbook.xml"), relsDoc = await read("xl/_rels/workbook.xml.rels");
  const relList = [...relsDoc.getElementsByTagName("Relationship")];
  const relOf = el => relList.find(r=>r.getAttribute("Id")===(el.getAttributeNS(NS_REL,"id") || el.getAttribute("r:id")));
  const sstRel = relList.find(r=>/\/sharedStrings$/.test(r.getAttribute("Type")||""));
  const sstPath = sstRel ? partPath(sstRel.getAttribute("Target")) : null;
  const sstDoc = sstPath && zip.file(sstPath) ? await read(sstPath) : null;
  const sst = sstDoc ? kids(sstDoc.documentElement,"si").map(runText) : [];
  const stRel = relList.find(r=>/\/styles$/.test(r.getAttribute("Type")||""));
  const stylesPath = stRel ? partPath(stRel.getAttribute("Target")) : null;
  const stylesDoc = stylesPath && zip.file(stylesPath) ? await read(stylesPath) : null;
  const sheets = [];
  for (const el of wbDoc.getElementsByTagNameNS(NS_MAIN,"sheet")){
    const rel = relOf(el); if (!rel || !/\/worksheet$/.test(rel.getAttribute("Type")||"")) continue;
    const path = partPath(rel.getAttribute("Target")); if (!zip.file(path)) continue;
    const doc = await read(path);
    sheets.push({name:el.getAttribute("name"), path, el, doc, rows:sheetRows(doc, sst)});
  }
  if (!sheets.length) throw new Error("There’s no sheet in this Excel file.");
  const book = {zip, wbDoc, relsDoc, sstPath, sstDoc, sst, sstMap:new Map(sst.map((s,i)=>[s,i]).reverse()), stylesPath, stylesDoc, sheets};
  return book;
}
function normCode(v){
  let s = String(v ?? "").trim().toUpperCase().replace(/\s+/g,"").replace(/\\/g,"/").replace(/\./g,"/");
  if (!s) return "";
  if (["O","OF","OFFDAY","OFFDAYS"].includes(s)) return "OFF";
  const map = {AL:"A/L", SL:"S/L", HL:"H/L", CL:"C/L", ML:"M/L", FL:"F/L", PL:"P/L", TL:"T/L",
               EDUL:"EDU/L", EDU:"EDU/L", H:"H/L", PH:"H/L", HOL:"H/L", YD:"Y/D", YOUTHDAY:"Y/D"};
  const k = s.replace(/\//g,"");
  if (map[k]) return map[k];
  if (/^HOLIDAY/.test(s)) return "H/L";
  if (/^SICK/.test(s)) return "S/L";
  if (/^EDU|^STUDY/.test(s)) return "EDU/L";
  if (/^YOUTH/.test(s)) return "Y/D";
  // "E 1–9" from our own download: Evening with a special time
  const t = s.match(/^([A-Z]+?)(\d{1,2}(?::\d\d)?[–-]\d{1,2}(?::\d\d)?)$/);
  if (t){ const k = ORDER.filter(c=>INFO[c].base===t[1] && c!==t[1]), f = k.find(c=>String(INFO[c].text).replace(/\s+/g,"").replace("–","-")===s.replace("–","-")) || k[0]; if (f) return f; }
  return s;
}
function monthFrom(v){
  if (typeof v==="number" && v>59) return new Date(Math.round((v-25569)*864e5)).getUTCMonth();   // Excel date
  if (v instanceof Date) return v.getMonth();
  const s = String(v ?? "").trim().toLowerCase();
  if (/^\d{1,2}$/.test(s)) { const n=+s; if(n>=1&&n<=12) return n-1; }
  const i = MONTHS.indexOf(s.slice(0,3));
  return i>=0 ? i : null;
}
// "November 2026", "Nov-26", "11/2026", نوفمبر ... anywhere in a text
const MON_AR = ["يناير","فبراير","مارس","أبريل","مايو","يونيو","يوليو","أغسطس","سبتمبر","أكتوبر","نوفمبر","ديسمبر"];
function monthIn(t){
  const s = String(t ?? "").toLowerCase().replace(/[٠-٩]/g,d=>"٠١٢٣٤٥٦٧٨٩".indexOf(d)).replace(/ابريل/g,"أبريل").replace(/اغسطس/g,"أغسطس").replace(/اكتوبر/g,"أكتوبر"); let m = null, y = null, x;
  if ((x = s.match(/(?:^|[^a-z])(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sept?(?:ember)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)(?![a-z])/))) m = MONTHS.indexOf(x[1].slice(0,3));
  else { const i = MON_AR.findIndex(n=>s.includes(n)); if (i>=0) m = i; }
  if (m===null && (x = s.match(/(?:^|\D)(20\d\d)[-_. \/](0?[1-9]|1[0-2])(?!\d)/))){ y = +x[1]; m = x[2]-1; }
  if (m===null && (x = s.match(/(?:^|\D)(0?[1-9]|1[0-2])[-_. \/](20\d\d)(?!\d)/))){ y = +x[2]; m = x[1]-1; }
  if (m===null) return null;
  if (y===null && (x = s.match(/(?:^|\D)(20[2-9]\d)(?!\d)/))) y = +x[1];
  if (y===null && (x = s.match(/[a-z\u0600-\u06ff][\s\-_'’]*(2\d|3\d)(?!\d)/))) y = 2000 + +x[1];
  return {y, m};
}
const isSerial = v => typeof v==="number" && v>40000 && v<60000, serialDate = v => new Date(Math.round((v-25569)*864e5));
// which month is this sheet? {y, m, sure, clash}. Never guesses silently: when it isn't sure, the manager picks it.
function detectMonth(rows, hr, cells, sheetName, fileName){
  const top = rows.slice(0,hr), now = new Date(), wd = {};
  cells.forEach(({c,d})=>[rows[hr], rows[hr-1], rows[hr+1]].forEach(r=>{ const t = r && r[c]; if (d in wd) return; if (isSerial(t)){ wd[d] = serialDate(t).getUTCDay(); return; } const i = DOW.findIndex(x=>new RegExp("(^|[^a-z])"+x,"i").test(String(t ?? ""))); if (i>=0) wd[d] = i; }));
  const fits = (y,m) => Object.entries(wd).every(([d,i])=>{ const t = new Date(y,m,+d); return t.getMonth()===m && t.getDay()===i; }), some = Object.keys(wd).length>=5, last = Math.max(...cells.map(x=>x.d));
  const yearOf = (y,m) => { if (y) return y; const ys = [0,1,-1].map(k=>now.getFullYear()+k); if (some){ const f = ys.filter(k=>fits(k,m)); if (f.length) return f[0]; } return ys.sort((a,b)=>Math.abs((a-now.getFullYear())*12+m-now.getMonth())-Math.abs((b-now.getFullYear())*12+m-now.getMonth()))[0]; };
  const done = (y,m) => ({y, m, sure:true, clash: some && !fits(y,m)});
  const h = cells.map(x=>rows[hr][x.c]).find(isSerial); if (h){ const d = serialDate(h); return done(d.getUTCFullYear(), d.getUTCMonth()); }
  const yl = parseInt(valueAfter(rows,/^(year|السنة)\s*:?$/i)), yy = yl>2000 && yl<2100 ? yl : null, mv = valueAfter(rows,/^(month|الشهر)\s*:?$/i);
  if (isSerial(mv)){ const d = serialDate(mv); return done(yy || d.getUTCFullYear(), d.getUTCMonth()); }
  const mi = monthIn(mv), ml = mi ? mi.m : monthFrom(mv); if (ml!==null) return done(yearOf(yy || (mi && mi.y), ml), ml);
  const found = []; top.forEach(r=>r.forEach(v=>{ if (isSerial(v)){ const d = serialDate(v); found.push({y:d.getUTCFullYear(), m:d.getUTCMonth()}); } else { const x = monthIn(v); if (x) found.push(x); } }));
  for (const x of [...found.filter(x=>x.y), ...found, monthIn(sheetName), monthIn(fileName)]) if (x) return done(yearOf(x.y || yy, x.m), x.m);
  // only the weekday names are left: offer the closest month they fit
  if (some) for (let k=0;k<14;k++) for (const g of [k,-k]){ const t = new Date(now.getFullYear(), now.getMonth()+g, 1), y = t.getFullYear(), m = t.getMonth(); if (fits(y,m) && new Date(y,m+1,0).getDate()>=last) return {y, m, sure:false, clash:false}; }
  return {y:now.getFullYear(), m:now.getMonth(), sure:false, clash:false};
}
function dayFrom(v){
  if (isSerial(v)) return serialDate(v).getUTCDate();
  if (v instanceof Date) return v.getDate();
  const s = String(v ?? "").trim();
  let m = s.match(/^[A-Za-z]{2,9}\.?\s*(\d{1,2})$/) || s.match(/^(\d{1,2})$/) || s.match(/^(\d{1,2})\s*[A-Za-z]{2,9}$/);
  return m ? +m[1] : null;
}
function valueAfter(rows, re){
  for (const r of rows.slice(0,15)) for (let c=0;c<r.length;c++){
    if (re.test(String(r[c]).trim())) for (let k=c+1;k<r.length;k++) if (String(r[k]).trim()!=="") return r[k];
  }
  return null;
}
// rows of the "daily summary" block under the names, so their numbers can be recalculated on save
function summaryKind(label){
  const s = String(label).toLowerCase().replace(/\s+/g," ").trim();
  if (/^total present/.test(s)) return {present:true};
  if (/^total staff/.test(s)) return {staff:true};
  if (/^off( ?days?)?$/.test(s)) return {codes:["OFF"]};
  if (/^(morning ?1|m1)$/.test(s)) return {codes:["M1"]};
  if (/^morning/.test(s)) return {codes:["M","M1"]};
  if (/^(evening ?1|e1)$/.test(s)) return {codes:["E1"]};
  if (/^evening/.test(s)) return {codes:["E","E1"]};
  if (/^night/.test(s)) return {codes:["N"]};
  if (/^paternity/.test(s)) return {codes:["P/L"]};
  const c = normCode(label); return INFO[c] ? {codes:[c]} : null;
}
function parseRows(rows, sheetName="", fileName=""){
  // header row: the one containing "Employee"
  let hr=-1, nameCol=0;
  for (let r=0;r<rows.length && hr<0;r++) rows[r].forEach((v,c)=>{ if(hr<0 && /^employee/i.test(String(v).trim())){hr=r;nameCol=c;} });
  if (hr<0) throw new Error("Couldn’t find the “Employee” header row in the Excel file.");

  // day columns
  const dayCols = [];
  rows[hr].forEach((v,c)=>{ if(c>nameCol){ const d=dayFrom(v); if(d && d<=31) dayCols.push({c,d}); } });
  if (!dayCols.length) throw new Error("Couldn’t find the day columns (like “Sun 01”).");
  let weeklyCol = -1;
  rows[hr].forEach((v,c)=>{ if(weeklyCol<0 && c!==nameCol && /weekly\s*off|off\s*days?$/i.test(String(v).trim())) weeklyCol=c; });

  // year & month from the top of the sheet, fall back to today
  const when = detectMonth(rows, hr, dayCols, sheetName, fileName), y = when.y, m = when.m;
  const days = when.sure ? new Date(y,m+1,0).getDate() : 31;

  // employees: rows below the header whose cells are mostly shift codes
  const data = {}, names = [], weekly = {}, rowOf = {}, colOf = {}, spell = {}, summary = [];
  dayCols.forEach(({c,d})=>{ if(d<=days && !(d in colOf)) colOf[d]=c; });
  for (let r=hr+1;r<rows.length;r++){
    const name = String(rows[r][nameCol] ?? "").replace(/\s+/g," ").trim();
    if (!name) continue;
    // a second header row (like the EMPLOYEE SUMMARY table under the totals) is not a person
    if (/^(employee|name|staff)\b/i.test(name) || /\bsummary\b/i.test(name)) continue;
    if (dayCols.some(({c})=>/^(working|morning|evening|night|total)\b/i.test(String(rows[r][c] ?? "").trim()))) continue;
    const arr = Array(days).fill(""), raws = {};
    let filled = 0, numeric = 0;
    dayCols.forEach(({c,d})=>{ if(d<=days){
      const raw=rows[r][c];
      if (typeof raw==="number" || /^\s*\d+(\.\d+)?\s*$/.test(String(raw??""))) { numeric++; return; }
      const code=normCode(raw); arr[d-1]=code; if(code){ filled++; raws[code]=String(raw).trim(); } } });
    if (numeric > 0 && numeric >= filled){ const k=summaryKind(name); if(k) summary.push({r, ...k}); continue; }   // totals rows
    let known = 0; arr.forEach(c=>{ if (c && INFO[c]) known++; });
    if (!filled || known < filled*0.6) continue;      // skip notes rows (blank days are allowed: someone who left)
    let key = name, n = 2; while (data[key]) key = name+" ("+(n++)+")";
    data[key]=arr; names.push(key); rowOf[key]=r;
    Object.entries(raws).forEach(([k,v])=>{ if(!spell[k]) spell[k]=v; });
    if (weeklyCol>=0){ const w=String(rows[r][weeklyCol] ?? "").replace(/\s*\/\s*/g," / ").trim(); if(w) weekly[key]=w; }
  }
  if (!names.length) throw new Error("Found the header but no employee rows under it.");
  if (summary.some(s=>s.codes && s.codes.length===1 && s.codes[0]==="M1")) summary.forEach(s=>{ if(s.codes && s.codes.includes("M") ) s.codes=["M"]; });
  if (summary.some(s=>s.codes && s.codes.length===1 && s.codes[0]==="E1")) summary.forEach(s=>{ if(s.codes && s.codes.includes("E") ) s.codes=["E"]; });
  return {year:y, month:m, sure:when.sure, clash:when.clash, names, data, weekly, rowOf, colOf, spell, summary};
}
// every sheet that holds a roster: [{sheet, year, month, sure, clash, names, data, weekly}]
async function read(bytes, fileName=""){ const b = await openBook(bytes), out = []; let err = null;
  b.sheets.forEach(s=>{ try{ const r = parseRows(s.rows, s.name, b.sheets.length===1 ? fileName : ""); out.push({sheet:s.name, year:r.year, month:r.month, sure:r.sure, clash:r.clash, names:r.names, data:r.data, weekly:r.weekly}); }catch(e){ err=e; } });
  if (!out.length) throw err || new Error("No roster was found in this file."); return out; }
// list: [{year, month(0-11), names, data:{name:[codes]}, weekly, from, to}] - one sheet for each
async function make(list, logoSrc){
  if (typeof JSZip==="undefined") throw new Error("JSZip missing");
  const xe = v => String(v??"").replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;").replace(/"/g,"&quot;");
  const col = i => { let s=""; for(i++; i>0; i=Math.floor((i-1)/26)) s=String.fromCharCode(65+(i-1)%26)+s; return s; };
  // ---- style registry (fonts, fills, borders, cell formats) ----
  const fonts=['<font><sz val="11"/><color rgb="FF18202E"/><name val="Calibri"/></font>'], fills=['<fill><patternFill patternType="none"/></fill>','<fill><patternFill patternType="gray125"/></fill>'],
        borders=['<border><left/><right/><top/><bottom/><diagonal/></border>'], xfs=['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'];
  const idx=(arr,x)=>{ let i=arr.indexOf(x); if(i<0){ arr.push(x); i=arr.length-1; } return i; };
  const BC="FFD5DAE2";
  const S = o => {
    const f = idx(fonts, `<font>${o.b?"<b/>":""}<sz val="${o.sz||11}"/><color rgb="FF${o.c||"18202E"}"/><name val="${o.fn||"Calibri"}"/></font>`);
    const fl = o.bg ? idx(fills, `<fill><patternFill patternType="solid"><fgColor rgb="FF${o.bg}"/><bgColor indexed="64"/></patternFill></fill>`) : 0;
    const bd = o.bd===false ? 0 : idx(borders, o.bd==="bottom" ? `<border><left/><right/><top/><bottom style="medium"><color rgb="FFF26A21"/></bottom><diagonal/></border>`
      : `<border><left style="thin"><color rgb="${BC}"/></left><right style="thin"><color rgb="${BC}"/></right><top style="thin"><color rgb="${BC}"/></top><bottom style="thin"><color rgb="${BC}"/></bottom><diagonal/></border>`);
    const al = `<alignment horizontal="${o.h||"center"}" vertical="center"${o.wrap?' wrapText="1"':""}${o.ind?` indent="${o.ind}"`:""}${o.rtl?' readingOrder="2"':""}/>`;
    return idx(xfs, `<xf numFmtId="0" fontId="${f}" fillId="${fl}" borderId="${bd}" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">${al}</xf>`);
  };
  const hex = c => String(c||"#F4F6FA").replace("#","").toUpperCase();
  const colOfCode = c => c==="OFF" ? ["E4E8EE","4A5363"] : INFO[c] ? [hex(INFO[c].color), inkOn(INFO[c].color)==="#FFFFFF"?"FFFFFF":"1A1405"] : ["F4F6FA","18202E"];
  const cell = (r,c,v,st) => v===null||v===undefined||v==="" ? `<c r="${col(c)}${r}" s="${st||0}"/>`
    : typeof v==="number" ? `<c r="${col(c)}${r}" s="${st||0}"><v>${v}</v></c>`
    : `<c r="${col(c)}${r}" s="${st||0}" t="inlineStr"><is><t xml:space="preserve">${xe(v)}</t></is></c>`;

  const sheets = [];
  const oneSheet = M => {
  const YEAR=M.year, MONTH=M.month, NAMES=M.names, DATA=M.data, WEEKLY=M.weekly||{}, from=M.from, to=M.to, DAYS=new Date(YEAR,MONTH+1,0).getDate();
  const MONTHNAME=new Date(YEAR,MONTH,1).toLocaleString("en",{month:"long"}), dowOf=d=>new Date(YEAR,MONTH,d).getDay(), isWE=d=>dowOf(d)>=5;
  const range=[]; for(let d=from; d<=to; d++) range.push(d);
  const hasW = NAMES.some(n=>WEEKLY[n]);
  const c0 = hasW ? 2 : 1;                         // first day column
  const cWork = c0+range.length, cOff = cWork+1, cLeave = cWork+2, NC = cLeave+1;
  const full=(from===1&&to===DAYS);
  const period = full ? `${MONTHNAME} ${YEAR}` : (from===to ? `${from} ${MONTHNAME} ${YEAR}` : `${from} – ${to} ${MONTHNAME} ${YEAR}`);
  const made = new Date().toLocaleString("en-GB",{day:"numeric",month:"short",year:"numeric",hour:"2-digit",minute:"2-digit"});

  const sWhite=S({bd:false,bg:"FFFFFF"}), sAr=S({b:true,sz:18,bd:false,bg:"FFFFFF",h:"left",rtl:false}), sEn=S({sz:11,c:"5D6778",bd:false,bg:"FFFFFF",h:"left"}),
        sTitle=S({b:true,sz:16,c:"F26A21",bd:false,bg:"FFFFFF",h:"left"}), sLine=S({bd:"bottom",bg:"FFFFFF"}),
        sHead=S({b:true,c:"FFFFFF",bg:"18202E",wrap:true}), sHeadL=S({b:true,c:"FFFFFF",bg:"18202E",h:"left",ind:1}),
        sHeadWE=S({b:true,c:"FFFFFF",bg:"3A4457",wrap:true}), sName=S({b:true,bg:"FFFFFF",h:"left",ind:1}), sNameZ=S({b:true,bg:"F4F6FA",h:"left",ind:1}),
        sWk=S({sz:10,c:"5D6778",bg:"FFFFFF",wrap:true}), sWkZ=S({sz:10,c:"5D6778",bg:"F4F6FA",wrap:true}),
        sTot=S({b:true,bg:"FFFFFF"}), sTotZ=S({b:true,bg:"F4F6FA"}), sEmpty=S({bg:"FFFFFF"}),
        sSumL=S({b:true,bg:"EDF0F4",h:"left",ind:1}), sSum=S({bg:"EDF0F4"}), sSumStrongL=S({b:true,c:"FFFFFF",bg:"F26A21",h:"left",ind:1}), sSumStrong=S({b:true,c:"FFFFFF",bg:"F26A21"}),
        sSec=S({b:true,sz:12,bd:false,bg:"FFFFFF",h:"left"}), sLeg=S({sz:10,c:"18202E",bd:false,bg:"FFFFFF",h:"left"}), sFoot=S({sz:9,c:"8A93A3",bd:false,bg:"FFFFFF",h:"left"});
  const codeSt={}; const stCode = c => codeSt[c] ??= (()=>{ const [bg,fg]=colOfCode(c); return S({b:true,c:fg,bg,sz:INFO[c]&&INFO[c].base&&INFO[c].base!==c?8:c.length>3?8:c.length>2?10:11}); })();

  const rows=[]; const merges=[];
  const band=(n,h,first,st,firstCol=1)=>{ const cells=[]; for(let c=0;c<NC;c++) cells.push(cell(n,c, c===firstCol?first:"", c===firstCol?st:sWhite)); rows.push({n,h,cells}); };
  band(1,30,"قسم إدارة مخاطر الاحتيال",sAr); band(2,18,"Fraud Risk Management Department · Bank Sohar International",sEn);
  band(3,26,`Team Shift Roster · ${period}`,sTitle); band(4,8,"",sLine,-1);
  merges.push(`B1:${col(NC-1)}1`,`B2:${col(NC-1)}2`,`B3:${col(NC-1)}3`);
  rows[3].cells=Array.from({length:NC},(_,c)=>cell(4,c,"",sLine));
  rows.push({n:5,h:10,cells:[]});
  // header
  const H=6, hc=[cell(H,0,"Employee",sHeadL)]; if(hasW) hc.push(cell(H,1,"Weekly off",sHead));
  range.forEach((d,i)=>hc.push(cell(H,c0+i,`${DOW[dowOf(d)]}\n${d}`, isWE(d)?sHeadWE:sHead)));
  hc.push(cell(H,cWork,"Work",sHead),cell(H,cOff,"Off",sHead),cell(H,cLeave,"Leave",sHead));
  rows.push({n:H,h:34,cells:hc});
  // people
  let r=H+1;
  NAMES.forEach((n,i)=>{ const z=i%2===1, cs=[cell(r,0,n,z?sNameZ:sName)];
    if(hasW) cs.push(cell(r,1,WEEKLY[n]||"",z?sWkZ:sWk));
    let w=0,o=0,l=0;
    range.forEach((d,j)=>{ const c=DATA[n][d-1]||""; if(isWork(c)) w++; else if(c==="OFF") o++; else if(isLeave(c)) l++;
      cs.push(cell(r,c0+j,INFO[c] && INFO[c].text || c, c?stCode(c):(z?sTotZ:sEmpty))); });
    cs.push(cell(r,cWork,w,z?sTotZ:sTot),cell(r,cOff,o,z?sTotZ:sTot),cell(r,cLeave,l,z?sTotZ:sTot));
    rows.push({n:r,h:20,cells:cs}); r++; });
  // daily totals
  r++;
  const cnt=(d,codes)=>NAMES.filter(n=>codes.includes(DATA[n][d-1])).length;
  const sums=[["Present (working)",d=>NAMES.filter(n=>isWork(DATA[n][d-1])).length,true],
    ...ORDER.filter(k=>isWork(k) && mainOf(k)===k).map(k=>[info(k).label,d=>cnt(d,ORDER.filter(x=>mainOf(x)===k))]),["Off day",d=>cnt(d,["OFF"])],["On leave",d=>NAMES.filter(n=>isLeave(DATA[n][d-1])).length],
    ...ORDER.filter(k=>isLeave(k)).map(k=>["  "+info(k).label+" ("+k+")", d=>cnt(d,[k])])]
    .filter(x=>x[2] || range.some(d=>x[1](d)>0));
  sums.forEach(([lab,f,strong])=>{ const cs=[cell(r,0,lab,strong?sSumStrongL:sSumL)]; if(hasW) cs.push(cell(r,1,"",strong?sSumStrong:sSum));
    range.forEach((d,j)=>cs.push(cell(r,c0+j,f(d),strong?sSumStrong:sSum)));
    cs.push(cell(r,cWork,"",strong?sSumStrong:sSum),cell(r,cOff,"",strong?sSumStrong:sSum),cell(r,cLeave,"",strong?sSumStrong:sSum));
    if(hasW) merges.push(`A${r}:B${r}`);
    rows.push({n:r,h:20,cells:cs}); r++; });
  // legend
  r++; rows.push({n:r,h:20,cells:[cell(r,0,"Key",sSec)]}); r++;
  const used=new Set(); NAMES.forEach(n=>range.forEach(d=>{ const c=DATA[n][d-1]; if(c) used.add(c); }));
  const subsOf = k => ORDER.filter(x=>x!==k && mainOf(x)===k && used.has(x));
  [...ORDER, ...[...used].filter(k=>!ORDER.includes(k))].filter(k=>mainOf(k)===k && (used.has(k) || subsOf(k).length)).forEach(k=>{
    rows.push({n:r,h:18,cells:[cell(r,0,k,stCode(k)), cell(r,1,`${info(k).label}${tm(k)?"  ·  "+[k,...subsOf(k)].map(tm).join("  or  "):""}  ·  ${info(k).ar||""}`,sLeg)]});
    merges.push(`B${r}:${col(Math.min(NC-1,c0+12))}${r}`); r++; });
  r++; rows.push({n:r,h:16,cells:[cell(r,0,`Made ${made} · ${location.hostname}${location.pathname.replace(/index\.html$/,"")}`,sFoot)]});

  const widths=[Math.max(22, Math.min(34, Math.max(...NAMES.map(n=>n.length))+4))]; if(hasW) widths.push(13);
  range.forEach(()=>widths.push(6.2)); widths.push(7,7,7);
  const lastRow=r;
  const sheet=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><dimension ref="A1:${col(NC-1)}${lastRow}"/>
<sheetViews><sheetView workbookViewId="0" showGridLines="0" zoomScale="100"><pane xSplit="${c0}" ySplit="${H}" topLeftCell="${col(c0)}${H+1}" activePane="bottomRight" state="frozen"/></sheetView></sheetViews>
<sheetFormatPr defaultRowHeight="15"/>
<cols>${widths.map((w,i)=>`<col min="${i+1}" max="${i+1}" width="${w}" customWidth="1"/>`).join("")}</cols>
<sheetData>${rows.sort((a,b)=>a.n-b.n).map(x=>`<row r="${x.n}"${x.h?` ht="${x.h}" customHeight="1"`:""}>${x.cells.join("")}</row>`).join("")}</sheetData>
<mergeCells count="${merges.length}">${merges.map(m=>`<mergeCell ref="${m}"/>`).join("")}</mergeCells>
<pageMargins left="0.3" right="0.3" top="0.4" bottom="0.4" header="0.2" footer="0.2"/>
<pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/>
<drawing r:id="rId1"/>
</worksheet>`;
  const sheetName = (full ? `${MONTHNAME.slice(0,3)} ${YEAR}` : `${from}-${to} ${MONTHNAME.slice(0,3)} ${YEAR}`);
  sheets.push({sheet, sheetName});
  };
  list.forEach(oneSheet);
  const styles=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<fonts count="${fonts.length}">${fonts.join("")}</fonts><fills count="${fills.length}">${fills.join("")}</fills><borders count="${borders.length}">${borders.join("")}</borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="${xfs.length}">${xfs.join("")}</cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;
  // logo (light version), placed in A1:A4
  const src=logoSrc, png=b64ToBytes(src.split(",")[1]);
  const im=new Image(); im.src=src; try{ await im.decode(); }catch(e){}
  const lh=72, lw=Math.round((im.naturalWidth||408)*lh/(im.naturalHeight||225)), EMU=9525;
  const drawing=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<xdr:oneCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>${8*EMU}</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>${3*EMU}</xdr:rowOff></xdr:from><xdr:ext cx="${lw*EMU}" cy="${lh*EMU}"/>
<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Bank Sohar logo"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>
<xdr:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>
<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${lw*EMU}" cy="${lh*EMU}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor></xdr:wsDr>`;
  const z=new JSZip(), X='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>', REL="http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  z.file("[Content_Types].xml",`${X}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>${sheets.map((_,i)=>`<Override PartName="/xl/worksheets/sheet${i+1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/drawings/drawing${i+1}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`).join("")}<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>`);
  z.file("_rels/.rels",`${X}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
  z.file("xl/workbook.xml",`${X}<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${REL}"><sheets>${sheets.map((x,i)=>`<sheet name="${xe(x.sheetName)}" sheetId="${i+1}" r:id="rId${i+1}"/>`).join("")}</sheets><definedNames>${sheets.map((x,i)=>`<definedName name="_xlnm.Print_Titles" localSheetId="${i}">'${xe(x.sheetName)}'!$6:$6</definedName>`).join("")}</definedNames></workbook>`);
  z.file("xl/_rels/workbook.xml.rels",`${X}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${sheets.map((_,i)=>`<Relationship Id="rId${i+1}" Type="${REL}/worksheet" Target="worksheets/sheet${i+1}.xml"/>`).join("")}<Relationship Id="rId${sheets.length+1}" Type="${REL}/styles" Target="styles.xml"/></Relationships>`);
  z.file("xl/styles.xml",styles);
  sheets.forEach((x,i)=>{ const n=i+1;
  z.file(`xl/worksheets/sheet${n}.xml`,x.sheet);
  z.file(`xl/worksheets/_rels/sheet${n}.xml.rels`,`${X}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/drawing" Target="../drawings/drawing${n}.xml"/></Relationships>`);
  z.file(`xl/drawings/drawing${n}.xml`,drawing);
  z.file(`xl/drawings/_rels/drawing${n}.xml.rels`,`${X}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/image" Target="../media/image1.png"/></Relationships>`);
  });
  z.file("xl/media/image1.png",png);
  return z.generateAsync({type:"blob",mimeType:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"});
}

return {setup, read, make, inkOn};
})();

/* FRM Roster V2: data, language, time. One file holds the whole app (built from parts). */
"use strict";
const API = "https://script.google.com/macros/s/AKfycbz2N2Zm-ydHI2YeG8Mm_Del9cK5EIFdU6EplRkw3mVE7LhGd_11PyzY_0rwyEltdvj_Dg/exec";   // sign-in codes only
const FB_CFG = {apiKey:"AIzaSyDAE1jx-fSG3T8CrNIfM5XKKJRXwRRujAw",authDomain:"roster-71604.firebaseapp.com",projectId:"roster-71604",
  storageBucket:"roster-71604.firebasestorage.app",messagingSenderId:"438205090608",appId:"1:438205090608:web:8880d0ed519ec969c5d6f5"};
const VAPID = "BHwbqVR-5nKan7PJIYTT0BDFHQnRYPMk4m2JP1pQpX9ItHJwuJ8V-tdjqR-sIkXi8M25NHgeicIBRThuRw9bG5s";
const SDK = "https://www.gstatic.com/firebasejs/10.12.2/";
const VISITOR_PASSWORD = "SIBfraud2027";
const TRIAL = /\/v2\//.test(location.pathname), LOCAL = /^(localhost|127\.0\.0\.1)$/.test(location.hostname);
const DEMO = (TRIAL || LOCAL) && /[?&]demo\b/.test(location.search);          // try the app with made-up changes, nothing is saved

/* ---------- small helpers ---------- */
const $ = (s, r=document) => r.querySelector(s), $$ = (s, r=document) => [...r.querySelectorAll(s)];
const esc = s => String(s ?? "").replace(/[&<>"']/g, c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
const ls = { get(k){ try{ return localStorage.getItem(k); }catch(e){ return null; } }, set(k,v){ try{ v==null ? localStorage.removeItem(k) : localStorage.setItem(k,v); }catch(e){} },
  json(k){ try{ return JSON.parse(localStorage.getItem(k)); }catch(e){ return null; } } };
const pad = n => String(n).padStart(2,"0"), clone = o => JSON.parse(JSON.stringify(o)), norm = s => String(s||"").replace(/\s+/g," ").trim().toLowerCase();
const by = f => (a,b) => f(a)<f(b) ? -1 : f(a)>f(b) ? 1 : 0;
const firstName = n => String(n||"").trim().split(/\s+/)[0];
const initials = n => { const p = String(n||"?").split(/\s+/).filter(x=>x && !/^(al|el)$/i.test(x)); return ((p[0]||"?")[0]+(p.length>1?p[p.length-1][0]:"")).toUpperCase(); };
const loadScript = src => { const L = loadScript.l ||= {}; return L[src] ||= new Promise((ok,no)=>{ const s=document.createElement("script"); s.src=src; s.onload=ok; s.onerror=()=>{ delete L[src]; s.remove(); no(new Error("load")); }; document.head.append(s); }); };

/* ---------- language and theme ---------- */
const LANG = ls.get("roster-lang")==="ar" ? "ar" : "en", AR = LANG==="ar";
const T = (en, ar) => AR ? ar : en;
const LOC = AR ? "ar-OM-u-nu-latn" : "en-GB";
document.documentElement.lang = LANG; document.documentElement.dir = AR ? "rtl" : "ltr";
function applyTheme(){ const t = ls.get("r2-theme") || "dark", dark = t==="dark" || (t==="auto" && matchMedia("(prefers-color-scheme: dark)").matches);
  document.documentElement.dataset.theme = dark ? "dark" : "light"; $('meta[name="theme-color"]')?.setAttribute("content", dark ? "#000000" : "#F2F3F7"); }
applyTheme(); matchMedia("(prefers-color-scheme: dark)").addEventListener?.("change", applyTheme);

/* ---------- time: always Muscat (UTC+4, no daylight saving), wherever the phone is ---------- */
const TZ = 4*3600e3, DAY = 864e5, MIN = 60e3;
const TESTNOW = LOCAL || DEMO ? Number(new URLSearchParams(location.search).get("now")) || 0 : 0, T0 = Date.now();
const wall = () => (TESTNOW ? TESTNOW + Date.now() - T0 : Date.now()) + TZ;                  // read with the UTC functions
const ymdOf = w => new Date(w).toISOString().slice(0,10);
const dayMs = ymd => Date.parse(ymd+"T00:00:00Z");
const addDays = (ymd, n) => ymdOf(dayMs(ymd)+n*DAY);
const today = () => ymdOf(wall());
const ymOf = ymd => ymd.slice(0,7), dOf = ymd => +ymd.slice(8);
const daysIn = ym => { const [y,m] = ym.split("-").map(Number); return new Date(Date.UTC(y,m,0)).getUTCDate(); };
const dow = ymd => new Date(dayMs(ymd)).getUTCDay();
const fmt = (ymd, o) => new Intl.DateTimeFormat(LOC, {timeZone:"UTC", ...o}).format(new Date(dayMs(ymd)));
const fDay = ymd => fmt(ymd, {weekday:"long", day:"numeric", month:"long"}), fShort = ymd => fmt(ymd, {weekday:"short", day:"numeric", month:"short"});
const fMonth = ym => fmt(ym+"-01", {month:"long", year:"numeric"}), fMon = ym => fmt(ym+"-01", {month:"short"});
const clock = m => { m = ((Math.round(m)%1440)+1440)%1440; const h = Math.floor(m/60), x = m%60; return `${h%12||12}:${pad(x)} ${h<12 ? T("AM","ص") : T("PM","م")}`; };
const dur = ms => { const m = Math.max(0, Math.ceil(ms/MIN)), h = Math.floor(m/60), x = m%60; return AR ? [h?h+" س":"", x||!h?x+" د":""].filter(Boolean).join(" ") : [h?h+"h":"", x||!h?x+"m":""].filter(Boolean).join(" "); };
const ago = t => { const m = Math.round((Date.now()-t)/MIN); if (m<1) return T("just now","الآن"); if (m<60) return T(`${m} min ago`,`قبل ${m} د`); if (m<1440) return T(`${Math.round(m/60)} h ago`,`قبل ${Math.round(m/60)} س`);
  return new Intl.DateTimeFormat(LOC,{day:"numeric",month:"short"}).format(new Date(t)); };

/* ---------- shifts and leaves ---------- */
const t1 = (a,b) => [{from:"2000-01-01", a, b}];
const DEFAULTS = {
  shifts: [
    {code:"M",  name:"Morning",   ar:"الصباحية",   color:"#F4BE45", times:t1(420,900),  fixed:true},
    {code:"M1", name:"Morning 1", ar:"الصباحية 1", color:"#CC9416", times:t1(600,1080)},
    {code:"E1", name:"Evening 1", ar:"المسائية 1", color:"#C9562B", times:t1(780,1260)},
    {code:"E",  name:"Evening",   ar:"المسائية",   color:"#F0803C", times:t1(900,1380), fixed:true},
    {code:"N",  name:"Night",     ar:"الليلية",    color:"#6A6EF0", times:t1(1380,1860), fixed:true}],
  leaves: [
    {code:"A/L", name:"Annual leave", ar:"إجازة سنوية", color:"#2F9C8C"}, {code:"S/L", name:"Sick leave", ar:"إجازة مرضية", color:"#D9475B"},
    {code:"H/L", name:"Public holiday leave", ar:"إجازة الأعياد", color:"#6BA539"}, {code:"C/L", name:"Compensatory leave", ar:"إجازة تعويضية", color:"#8E5BD0"},
    {code:"M/L", name:"Marriage leave", ar:"إجازة زواج", color:"#D45AA0"}, {code:"F/L", name:"Funeral leave", ar:"إجازة عزاء", color:"#6B7A90"},
    {code:"P/L", name:"Paternity leave", ar:"إجازة الأبوة", color:"#5C6BC0"}, {code:"T/L", name:"Training leave", ar:"إجازة تدريب", color:"#A0703A"},
    {code:"EDU/L", name:"Study leave", ar:"إجازة دراسية", color:"#3E8ED0"}, {code:"Y/D", name:"Youth Day", ar:"يوم الشباب", color:"#4FA36B"}]
};
const inkOn = XL.inkOn;

/* ---------- state ---------- */
const S = { user:null, role:"", settings:clone(DEFAULTS), rosters:{}, requests:[], att:[], team:[], users:[], screen:null, log:[], loaded:{}, live:"off", ui:{} };
const isManager = () => S.role==="manager", isApprover = () => S.role==="manager" || S.role==="lead", isStaff = () => !!S.role;
const shiftOf = c => S.settings.shifts.find(x=>x.code===c), leaveOf = c => S.settings.leaves.find(x=>x.code===c);
const isWork = c => !!shiftOf(c), isLeave = c => !!c && c!=="OFF" && !isWork(c);
const meta = c => shiftOf(c) || leaveOf(c) || (c==="OFF" ? {code:"OFF", name:"Off day", ar:"إجازة أسبوعية", color:""} : {code:c||"", name:c||"Not on the roster", ar:c||"غير موجود في الجدول", color:""});
// M1 and E1 are not shifts of their own: they are Morning and Evening with another time.
// Everywhere on screen they use the main shift's name, letter and colour, and only their own time is added.
const JOIN = {M1:"M", E1:"E"};
const baseOf = c => { const x = S.settings.shifts.find(s=>s.code===c); if (!x) return c; const p = "parent" in x ? x.parent : JOIN[c]; return p && p!==c && S.settings.shifts.some(s=>s.code===p) ? p : c; };
const isSub = c => baseOf(c)!==c;
const label = c => { const m = meta(baseOf(c)); return AR ? m.ar || m.name : m.name; };
const short = m => { m = ((m%1440)+1440)%1440; const h = Math.floor(m/60)%12||12; return m%60 ? `${h}:${pad(m%60)}` : String(h); };
const subTime = (c, ymd) => { const h = isSub(c) && hoursOf(c, ymd||today()); return h ? `${short(h[0])}–${short(h[1])}` : ""; };     // "1–9"
const codeText = (c, ymd) => c ? baseOf(c)+(isSub(c) ? ` ${subTime(c,ymd)}` : "") : "-";                                                // "E 1–9"
const fullLabel = c => label(c)+(isSub(c) ? `${T(",","،")} ${hoursText(c)}` : "");
const hoursOf = (c, ymd) => { const s = shiftOf(c); if (!s) return null; const t = (s.times||[]).filter(x=>x.from<=ymd).sort(by(x=>x.from)).pop() || (s.times||[])[0]; return t ? [t.a, t.b] : null; };
const hoursText = (c, ymd=today()) => { const h = hoursOf(c, ymd); return h ? `${clock(h[0])} – ${clock(h[1])}` : ""; };
const tint = c => { const m = meta(baseOf(c)); return m.color ? `--c:${m.color};--ci:${inkOn(m.color)}` : ""; };
const rosterOf = ymd => S.rosters[ymOf(ymd)];
const codeOn = (name, ymd) => { const r = rosterOf(ymd); return r && name && r.data[name] ? r.data[name][dOf(ymd)] || "" : ""; };
const nameIn = (r, name) => r ? r.names.find(n=>norm(n)===norm(name)) || "" : "";
const myName = ymd => nameIn(rosterOf(ymd||today()), S.user && S.user.name);
const onRoster = () => S.user && Object.values(S.rosters).some(r=>nameIn(r, S.user.name));
const people = ymd => rosterOf(ymd) ? rosterOf(ymd).names : [];
const startOf = c => (hoursOf(c,today())||[0])[0];
const allShifts = () => S.settings.shifts.slice().sort((a,b)=>startOf(baseOf(a.code))-startOf(baseOf(b.code)) || isSub(a.code)-isSub(b.code) || startOf(a.code)-startOf(b.code)).map(x=>x.code);
const shiftCodes = () => allShifts().filter(c=>!isSub(c));
// the main shifts of one day, with everybody in them
function dayBlocks(ymd){ return shiftCodes().map(code=>{ const h = hoursOf(code, ymd), names = people(ymd).filter(n=>baseOf(codeOn(n,ymd))===code); return {code, ymd, start:dayMs(ymd)+h[0]*MIN, end:dayMs(ymd)+h[1]*MIN, names}; }).filter(b=>b.names.length); }
// who is really here now: each person by his own time. Someone with a special time sits in the main shift that is running
function liveBlocks(w=wall()){ const t = ymdOf(w), out = [];
  for (const d of [addDays(t,-1), t]){ const here = people(d).filter(n=>{ const h = isWork(codeOn(n,d)) && hoursOf(codeOn(n,d),d); return h && dayMs(d)+h[0]*MIN<=w && w<dayMs(d)+h[1]*MIN; }), subs = here.filter(n=>isSub(codeOn(n,d))), run = [];
    shiftCodes().forEach(code=>{ const h = hoursOf(code,d), b = {code, ymd:d, start:dayMs(d)+h[0]*MIN, end:dayMs(d)+h[1]*MIN, live:true}; if (b.start<=w && w<b.end) run.push({...b, names:here.filter(n=>codeOn(n,d)===code)}); });
    subs.forEach(n=>{ const own = baseOf(codeOn(n,d)), b = run.find(x=>x.code===own) || run[0]; if (b) b.names.push(n); else { const h = hoursOf(codeOn(n,d),d); run.push({code:own, ymd:d, start:dayMs(d)+h[0]*MIN, end:dayMs(d)+h[1]*MIN, live:true, names:[n]}); } });
    out.push(...run.filter(b=>b.names.length)); }
  return out; }
// my shift now, or the next one
function myShift(w=wall()){ if (!S.user) return null; const t = ymdOf(w);
  for (let i=-1;i<45;i++){ const d = addDays(t,i), c = codeOn(myName(d), d), h = isWork(c) && hoursOf(c,d); if (!h) continue; const start = dayMs(d)+h[0]*MIN, end = dayMs(d)+h[1]*MIN; if (end>w) return {code:c, ymd:d, start, end, on:start<=w}; }
  return null; }
const notices = (name, ymd) => S.att.filter(a=>norm(a.name)===norm(name) && a.ymd===ymd);

/* ---------- saved copy: the next opening is instant ---------- */
const CACHE = DEMO ? "" : "r2-state"; let cacheT = 0;
function saveCache(){ if (!CACHE) return; clearTimeout(cacheT); cacheT = setTimeout(()=>ls.set(CACHE, JSON.stringify({em:S.user&&S.user.email||"", role:S.role, settings:S.settings, rosters:S.rosters, requests:S.requests.slice(0,60), att:S.att, team:S.team})), 400); }
function loadCache(){ const c = CACHE && ls.json(CACHE); if (!c) return; if (c.settings) S.settings = c.settings; S.rosters = c.rosters||{}; S.att = c.att||[];
  if (S.user && c.em===S.user.email){ S.role = c.role||""; S.requests = c.requests||[]; S.team = c.team||[]; } }
// roster copy that sits next to the page: visitors, blocked networks, first opening
async function loadCopy(){ await loadScript("roster-data.js?t="+Math.floor(Date.now()/6e4)); const c = window.ROSTER_COPY; if (!c) throw new Error("copy");
  if (c.settings) S.settings = c.settings; Object.entries(c.months||{}).forEach(([k,r])=>{ S.rosters[k] = fromLists(k, r); }); }
const fromLists = (ym, r) => ({ym, year:r.year, month:r.month+1, names:r.names, weekly:r.weekly||{}, data:Object.fromEntries(r.names.map(n=>[n, Object.fromEntries((r.data[n]||[]).map((c,i)=>[String(i+1), c]).filter(x=>x[1]))]))});
const toLists = r => ({year:r.year, month:r.month-1, names:r.names, weekly:r.weekly||{}, data:Object.fromEntries(r.names.map(n=>[n, Array.from({length:daysIn(r.ym)},(_,i)=>(r.data[n]||{})[String(i+1)]||"")]))});

/* ---------- the database: Firestore, or an in-memory one for the demo ---------- */
function plain(v){ if (v && typeof v.toMillis==="function") return v.toMillis(); if (Array.isArray(v)) return v.map(plain); if (v && typeof v==="object" && v.constructor===Object) return Object.fromEntries(Object.entries(v).map(([k,x])=>[k,plain(x)])); return v; }
const FireDB = {
  fs:null,
  async open(){
    await loadScript(SDK+"firebase-app-compat.js");
    await Promise.all([loadScript(SDK+"firebase-auth-compat.js"), loadScript(SDK+"firebase-firestore-compat.js")]);
    if (!firebase.apps.length) firebase.initializeApp(FB_CFG);
    const auth = firebase.auth();
    await new Promise(r=>{ const off = auth.onAuthStateChanged(()=>{ off(); r(); }); });
    const want = S.user.email; let c = auth.currentUser ? (await auth.currentUser.getIdTokenResult()).claims : null;
    if (!c || c.em!==want){ const t = S.fbTicket || (await server("fbToken", {token:S.token})).fbToken; S.fbTicket = ""; if (!t) throw new Error("ticket"); await auth.signInWithCustomToken(t); }
    this.fs = firebase.firestore();
    try{ await this.fs.enablePersistence({synchronizeTabs:true}); }catch(e){}
  },
  ref(col, id){ return this.fs.collection(col).doc(id); },
  watch(q, cb, err){
    const bad = e => { console.warn("watch", q.col, e && e.message); err && err(e); };
    if (q.id) return this.ref(q.col,q.id).onSnapshot(d=>cb(d.exists ? {id:d.id, ...plain(d.data({serverTimestamps:"estimate"}))} : null, d.metadata && d.metadata.fromCache), bad);
    let r = this.fs.collection(q.col); (q.where||[]).forEach(w=>{ r = r.where(...w); }); if (q.order) r = r.orderBy(...q.order); if (q.limit) r = r.limit(q.limit);
    return r.onSnapshot(s=>{ const out=[]; s.forEach(d=>out.push({id:d.id, ...plain(d.data({serverTimestamps:"estimate"}))})); cb(out, s.metadata && s.metadata.fromCache); }, bad);
  },
  tx(fn){ return this.fs.runTransaction(t=>fn({ get:async(c,i)=>{ const d=await t.get(this.ref(c,i)); return d.exists ? {id:d.id, ...plain(d.data())} : null; }, set:(c,i,v)=>t.set(this.ref(c,i),v), update:(c,i,v)=>t.update(this.ref(c,i),v), del:(c,i)=>t.delete(this.ref(c,i)) })); },
  batch(ops){ const b = this.fs.batch(); ops.forEach(([k,c,i,v])=>k==="del" ? b.delete(this.ref(c,i)) : b[k](this.ref(c,i), v)); return b.commit(); },
  ts(){ return firebase.firestore.FieldValue.serverTimestamp(); },
  async close(){ try{ await firebase.auth().signOut(); }catch(e){} }
};
const MemDB = {
  d:{}, w:[],
  async open(){},
  rows(q){ const c = this.d[q.col]||{}; if (q.id) return c[q.id] ? clone({id:q.id, ...c[q.id]}) : null;
    let a = Object.entries(c).map(([id,v])=>({id,...v})); (q.where||[]).forEach(([f,o,v])=>{ a = a.filter(x=>o==="==" ? x[f]===v : o===">=" ? x[f]>=v : x[f]<=v); });
    if (q.order) a.sort(by(x=>x[q.order[0]])), q.order[1]==="desc" && a.reverse(); return clone(q.limit ? a.slice(0,q.limit) : a); },
  watch(q, cb){ const x={q,cb}; this.w.push(x); queueMicrotask(()=>cb(this.rows(q), false)); return ()=>{ this.w = this.w.filter(y=>y!==x); }; },
  put(c,i,v,merge){ const C = this.d[c] ||= {}; C[i] = clone(merge ? {...C[i],...v} : v); },
  fire(cols){ this.w.filter(x=>cols.has(x.q.col)).forEach(x=>x.cb(this.rows(x.q), false)); },
  async tx(fn){ await new Promise(r=>setTimeout(r,350)); const ops=[]; const out = await fn({get:async(c,i)=>this.rows({col:c,id:i}), set:(c,i,v)=>ops.push(["set",c,i,v]), update:(c,i,v)=>ops.push(["update",c,i,v]), del:(c,i)=>ops.push(["del",c,i])}); this.run(ops); return out; },
  async batch(ops){ await new Promise(r=>setTimeout(r,350)); this.run(ops); },
  run(ops){ ops.forEach(([k,c,i,v])=>k==="del" ? delete (this.d[c]||{})[i] : this.put(c,i,v,k==="update")); this.fire(new Set(ops.map(o=>o[1]))); },
  ts(){ return Date.now(); }, async close(){}
};
const DB = DEMO ? MemDB : FireDB;

/* ---------- the sign-in server (the existing Apps Script) ---------- */
async function server(action, data){
  const body = {rid:Date.now().toString(36)+"-"+Math.random().toString(36).slice(2,12), action, ...data}; let j;
  const tag = () => new Promise((ok,no)=>{ const cb="__cb"+Math.random().toString(36).slice(2,10), el=document.createElement("script"), end=(f,v)=>{ clearTimeout(t); delete window[cb]; el.remove(); f(v); }, t=setTimeout(()=>end(no,new Error("timeout")),25000);
    window[cb]=v=>end(ok,v); el.onerror=()=>end(no,new Error("load")); el.src=API+"?cb="+cb+"&p="+encodeURIComponent(JSON.stringify(body)); document.head.append(el); });
  try{ j = await (await fetch(API,{method:"POST",body:JSON.stringify(body)})).json(); }
  catch(e){ try{ j = await tag(); }catch(e2){ throw new Error(T("No connection to the server. Check your internet and try again.","ما فيه اتصال بالخادم. تأكد من الإنترنت وحاول مرة ثانية.")); } }
  if (!j || !j.ok){ const e = new Error(j && j.error || T("Something went wrong. Try again.","صار خطأ. حاول مرة ثانية.")); e.code = j && j.code; throw e; }
  return j;
}

/* ---------- session and live data ---------- */
const SES = "swap-session";                                   // shared with the current app: people who are signed in stay signed in
let offs = [], reportOff = null;
function readSession(){ if (DEMO){ const r = new URLSearchParams(location.search).get("demo") || "manager"; const u = {manager:"Mashari Al Aufi", lead:"Hussain Al Lawati", employee:"Salman Al Belushi"}[r] || "Mashari Al Aufi"; S.user={name:u, email:norm(u).replace(/ /g,".")+"@demo.test"}; S.token="demo"; return; }
  const s = ls.json(SES); if (s && s.token && s.user){ S.token = s.token; S.user = {name:s.user.name, email:String(s.user.email||"").toLowerCase()}; } }
const uid = e => String(e||"").toLowerCase().replace(/[\/\s]+/g,"_");
async function connect(){
  offs.forEach(f=>f()); offs = [];
  if (!S.user){ S.live = "copy"; await loadCopy().catch(()=>{}); paint(); return; }
  S.live = "connecting";
  const slow = setTimeout(async()=>{ if (S.live==="connecting"){ await loadCopy().catch(()=>{}); S.live = "blocked"; paint(); } }, 12000);
  try{
    await DB.open();
    const first = new Promise((ok,no)=>{ offs.push(DB.watch({col:"v2_users", id:uid(S.user.email)}, (d,cached)=>{
      if (!d && cached) return;                               // not known yet, wait for the server
      if (!d || !d.active){ S.role = ""; S.noAccess = true; ok(false); paint(); return; }
      const was = S.role; S.noAccess = false; S.user = {...S.user, name:d.name, phone:d.phone||""}; S.role = d.role; ok(true);
      if (was!==d.role || !S.loaded.sub) subscribe(); paint(); }, no)); });
    await first; clearTimeout(slow); S.live = "on"; paint(); if (!DEMO) setTimeout(pushSync, 2500);
  }catch(e){ clearTimeout(slow); console.warn("connect", e);
    if (e.code==="auth"){ signOut(); return; }
    await loadCopy().catch(()=>{}); S.live = "blocked"; paint(); setTimeout(()=>{ if (S.live==="blocked" && navigator.onLine) connect(); }, 60000); }
}
let subs = [];
function subscribe(){
  subs.forEach(f=>f()); subs = []; S.loaded = {sub:true};
  const on = (key, q, f) => subs.push(DB.watch(q, (v,cached)=>{ if (cached && (!v || v.length===0)) return; f(v); S.loaded[key] = true; saveCache(); paint(); }));
  on("settings", {col:"v2_config", id:"settings"}, d=>{ S.noSettings = !d; if (d) S.settings = {shifts:d.shifts, leaves:d.leaves}; });
  on("team", {col:"v2_meta", id:"team"}, d=>{ S.team = d && d.people || []; });
  on("rosters", {col:"v2_rosters", order:["ym","desc"], limit:14}, a=>{ S.rosters = Object.fromEntries(a.map(r=>[r.ym, {...r, weekly:r.weekly||{}}])); S.noRosters = !a.length; });
  on("att", {col:"v2_attendance", where:[["ymd",">=",addDays(today(),-1)]]}, a=>{ S.att = a; });
  if (isApprover()) on("requests", {col:"v2_requests", order:["created","desc"], limit:250}, a=>{ S.requests = a; });
  else { const part = [[],[]]; const mix = i => a => { part[i] = a; S.requests = [...part[0],...part[1]].sort((a,b)=>b.created-a.created); };
    on("requests", {col:"v2_requests", where:[["requester","==",S.user.name]]}, mix(0)); on("requests2", {col:"v2_requests", where:[["colleague","==",S.user.name]]}, mix(1)); }
  if (isManager()){ on("users", {col:"v2_users"}, a=>{ S.users = a.filter(x=>x.active).sort(by(x=>norm(x.name))); });
    on("screen", {col:"v2_config", id:"screen"}, d=>{ S.screen = d || {messages:[],times:{}}; });
    on("log", {col:"v2_log", order:["at","desc"], limit:60}, a=>{ S.log = a; }); }
}
async function signOut(){ if (S.token && !DEMO) server("signOut",{token:S.token}).catch(()=>{});
  const dev = ls.get("r2-device"); if (dev && S.live==="on") await Promise.race([DB.batch([["del","v2_devices",dev]]), new Promise(r=>setTimeout(r,1500))]).catch(()=>{});
  [SES,CACHE,"r2-device","r2-visitor","roster-gate-ok"].filter(Boolean).forEach(k=>ls.set(k,null)); if (window.firebase) await DB.close(); location.replace(location.pathname); }

/* ---------- phone notifications ---------- */
const isIOS = /iP(hone|ad|od)/.test(navigator.userAgent) || (navigator.platform==="MacIntel" && navigator.maxTouchPoints>1);
const installed = () => matchMedia("(display-mode: standalone)").matches || navigator.standalone===true;
function pushState(){ if (!("serviceWorker" in navigator) || !("Notification" in window) || !("PushManager" in window)) return isIOS && !installed() ? "install" : "none"; return Notification.permission; }
async function pushSync(){ if (!isStaff() || pushState()!=="granted" || DEMO) return false;
  try{ await loadScript(SDK+"firebase-messaging-compat.js"); const reg = await navigator.serviceWorker.ready, t = await firebase.messaging().getToken({vapidKey:VAPID, serviceWorkerRegistration:reg}); if (!t) return false;
    const id = t.replace(/[^A-Za-z0-9_-]/g,"_").slice(0,400); if (ls.get("r2-device")!==id){ await DB.batch([["set","v2_devices",id,{email:S.user.email, token:t, device:navigator.userAgent.slice(0,180), at:DB.ts()}]]); ls.set("r2-device",id); } return true;
  }catch(e){ console.warn("push", e); return false; } }

/* ================= ACTIONS: everything that writes ================= */
const fail = (en,ar) => { const e = new Error(T(en,ar)); e.told = true; return e; };
const nice = e => e.told ? e.message : /permission|insufficient/i.test(e.code+" "+e.message) ? T("You don’t have access to do this.","ما عندك صلاحية لهذا الشي.") : /unavailable|offline|network/i.test(e.code+" "+e.message) ? T("No internet connection. Nothing was sent.","ما فيه إنترنت. ما انرسل شي.") : T("It didn’t go through. Try again.","ما تمت العملية. حاول مرة ثانية.");
const needNet = () => { if (!DEMO && !navigator.onLine) throw fail("No internet connection. Nothing was sent.","ما فيه إنترنت. ما انرسل شي."); if (S.live!=="on") throw fail("Still connecting. Try again in a moment.","لسه يتصل. حاول بعد لحظات."); };
const limit = p => Promise.race([p, new Promise((_,no)=>setTimeout(()=>no(fail("The network is too slow. Check the list before sending again.","الشبكة بطيئة. شيّك على القائمة قبل ما ترسل مرة ثانية.")), 20000))]);
const newId = () => Date.now().toString(36).toUpperCase()+Math.random().toString(36).slice(2,6).toUpperCase();
const logOp = text => ["set","v2_log",newId(),{by:S.user.name, text:text.slice(0,900), at:DB.ts()}];

async function sendRequest({type, ym, days, colleague="", note="", x=null}){ needNet();
  const id = newId(), [year,month] = ym.split("-").map(Number), ts = DB.ts();
  const doc = {type, requester:S.user.name, requesterEmail:S.user.email, colleague, year, month, ym, days, dayKeys:days.map(d=>String(d.d)), note:note.slice(0,500), status:type==="Swap" ? "Waiting for colleague" : "Waiting for manager", created:ts, updated:ts, notify:true};
  if (x) doc.x = x; await limit(DB.batch([["set","v2_requests",id,doc]])); return {...doc, id}; }

async function answerRequest(id, act, why=""){ needNet(); const ts = DB.ts();
  return limit(DB.tx(async t=>{
    const r = await t.get("v2_requests", id); if (!r) throw fail("This request was deleted.","هذا الطلب انحذف.");
    const open = s => { if (r.status!==s) throw fail("Someone already answered this request.","أحد رد على هذا الطلب قبلك."); };
    const up = o => t.update("v2_requests", id, {...o, why:why.slice(0,400), updated:ts, notify:true});
    if (act==="accept"){ open("Waiting for colleague"); up({status:"Waiting for manager", colleagueAt:ts}); return "Waiting for manager"; }
    if (act==="decline"){ open("Waiting for colleague"); up({status:"Rejected", colleagueAt:ts}); return "Rejected"; }
    if (act==="cancel"){ if (!/^Waiting/.test(r.status)) open("Waiting for manager"); up({status:"Cancelled"}); return "Cancelled"; }
    const who = {decidedBy:S.user.name, decidedRole:S.role, decidedAt:ts};
    if (act==="reject"){ open("Waiting for manager"); up({...who, status:"Rejected"}); return "Rejected"; }
    const ym = r.ym, ro = r.type==="Early" ? null : await t.get("v2_rosters", ym);
    if (r.type!=="Early" && !ro) throw fail("This month is not in the roster.","هذا الشهر مو موجود في الجدول.");
    const put = (data, n, d, was, now) => { const k = nameIn(ro, n); if (!k) throw fail(`${n} is not on this month’s roster.`,`${n} مو موجود في جدول هذا الشهر.`);
      if ((data[k][d]||"")!==(was||"")) throw fail(`The roster changed since this request: ${n}, ${d}/${r.month}. Ask for a new request.`,`الجدول تغيّر بعد هذا الطلب: ${n}، ${d}/${r.month}. لازم طلب جديد.`); if (now) data[k][d] = now; else delete data[k][d]; };
    if (act==="approve"){ open("Waiting for manager");
      if (ro){ const data = clone(ro.data); r.days.forEach(x=>{ const d=String(x.d); put(data, r.requester, d, x.a, x.b); if (r.type==="Swap") put(data, r.colleague, d, x.b, x.a); });
        t.update("v2_rosters", ym, {data, updated:ts, by:S.user.name, lastReq:id}); }
      else { const d = r.days[0].d, ymd = `${ym}-${pad(d)}`; t.set("v2_attendance", "E_"+id, {type:"Early leave", name:r.requester, y:r.year, m:r.month, d, ymd, shift:r.days[0].a, min:(r.x&&r.x.min)||0, reason:(r.x&&r.x.reason)||"", note:r.note||"", created:ts, notify:true}); }
      up({...who, status:"Approved"}); return "Approved"; }
    if (act==="undo"){ open("Approved");
      if (ro){ const data = clone(ro.data); r.days.forEach(x=>{ const d=String(x.d); put(data, r.requester, d, x.b, x.a); if (r.type==="Swap") put(data, r.colleague, d, x.a, x.b); });
        t.update("v2_rosters", ym, {data, updated:ts, by:S.user.name}); }
      else t.del("v2_attendance", "E_"+id);
      up({status:"Reversed", undoneBy:S.user.name, undoneAt:ts}); return "Reversed"; }
  })); }

async function sendNotice({type, ymd, shift, min=0, reason="", note=""}){ needNet();
  if (notices(S.user.name, ymd).some(a=>a.type===type)) throw fail("You already sent this notice today.","أرسلت هذا البلاغ اليوم من قبل.");
  const doc = {type, name:S.user.name, y:+ymd.slice(0,4), m:+ymd.slice(5,7), d:dOf(ymd), ymd, shift, min, reason, note:note.slice(0,400), created:DB.ts(), notify:true};
  await limit(DB.batch([["set","v2_attendance",`${ymd}_${type}_${uid(S.user.email)}`,doc]])); return doc; }

// changes: [{name, d, to}]
async function saveCells(ym, changes){ needNet(); return limit(DB.tx(async t=>{ const r = await t.get("v2_rosters", ym); if (!r) throw fail("This month is not in the roster.","هذا الشهر مو موجود."); const data = clone(r.data);
  changes.forEach(c=>{ if (!data[c.name]) throw fail(`${c.name} was removed from this month.`,`${c.name} انحذف من هذا الشهر.`); if (c.to) data[c.name][String(c.d)] = c.to; else delete data[c.name][String(c.d)]; });
  t.update("v2_rosters", ym, {data, updated:DB.ts(), by:S.user.name}); const g = {}; changes.forEach(c=>(g[c.name] ||= []).push(`${c.d}: ${codeText(c.from,`${ym}-${pad(c.d)}`)} → ${codeText(c.to,`${ym}-${pad(c.d)}`)}`));
  const [,,i,v] = logOp(`${ym}. `+Object.entries(g).map(([n,a])=>`${n} (${a.join(", ")})`).join("; ")); t.set("v2_log",i,v); })); }
async function savePerson(ym, name, act, val){ needNet(); return limit(DB.tx(async t=>{ const r = await t.get("v2_rosters", ym); const names = r.names.slice(), data = clone(r.data), weekly = {...r.weekly}; let txt;
  if (act==="add"){ if (names.some(n=>norm(n)===norm(name))) throw fail("This name is already on the roster.","هذا الاسم موجود في الجدول."); names.push(name); data[name] = {}; for (let d=1; d<=daysIn(ym); d++) data[name][d] = val.off.includes(dow(`${ym}-${pad(d)}`)) ? "OFF" : val.code; weekly[name] = val.off.map(i=>DOWN[i]).join(" / "); txt = `${ym}. Added ${name}`; }
  if (act==="remove"){ const i = names.indexOf(name); if (i<0) return; if (val>1) for (let d=val; d<=31; d++) delete data[name][d]; else { names.splice(i,1); delete data[name]; delete weekly[name]; } txt = `${ym}. Removed ${name}`+(val>1?` from day ${val}`:""); }
  if (act==="weekly"){ weekly[name] = val; txt = `${ym}. Weekly off for ${name}: ${val}`; }
  t.update("v2_rosters", ym, {names, data, weekly, updated:DB.ts(), by:S.user.name}); const [,,i,v] = logOp(txt); t.set("v2_log",i,v); })); }
const DOWN = ["Sun","Mon","Tue","Wed","Thu","Fri","Sat"];
async function saveMonths(months, file){ needNet(); const ts = DB.ts(), ops = Object.entries(months).map(([ym,r])=>["set","v2_rosters",ym,{...fromLists(ym,r), updated:ts, by:S.user.name}]);
  ops.push(logOp(`Uploaded ${Object.keys(months).join(", ")} from ${file}`)); if (S.noSettings) ops.push(["set","v2_config","settings",{...clone(S.settings), updated:ts}]); return limit(DB.batch(ops)); }
async function deleteMonth(ym){ needNet(); return limit(DB.batch([["del","v2_rosters",ym], logOp(`Deleted ${ym}`)])); }
async function saveSettings(s, text){ needNet(); return limit(DB.batch([["set","v2_config","settings",{shifts:s.shifts, leaves:s.leaves, updated:DB.ts()}], logOp(text)])); }
async function saveUser(u, old){ needNet(); const id = uid(u.email), ops = []; if (S.users.some(x=>x.id===id && (!old || old.id!==id))) throw fail("Another person already has this email.","فيه شخص ثاني بنفس الإيميل.");
  const doc = {name:u.name, email:u.email.toLowerCase(), phone:u.phone||"", role:u.role, active:true, sync:true};
  if (old && old.id!==id) ops.push(["update","v2_users",old.id,{active:false, sync:true}]);
  ops.push(["set","v2_users",id,doc]); const list = S.users.filter(x=>x.id!==id && (!old || x.id!==old.id)).concat({...doc,id}); ops.push(teamOp(list), logOp(`${old?"Changed":"Added"} ${u.name}: ${u.role}`)); return limit(DB.batch(ops)); }
const teamOp = list => ["set","v2_meta","team",{people:list.filter(x=>x.role!=="employee").map(x=>({name:x.name, role:x.role, phone:x.phone||""}))}];
async function removeUser(u){ needNet(); return limit(DB.batch([["update","v2_users",u.id,{active:false, sync:true}], teamOp(S.users.filter(x=>x.id!==u.id)), logOp(`Removed access for ${u.name}`)])); }
async function saveScreen(patch){ needNet(); return limit(DB.batch([[S.screen && S.screen.id ? "update" : "set","v2_config","screen",patch]])); }
async function purge(kind, ids){ needNet(); for (let i=0;i<ids.length;i+=300) await limit(DB.batch(ids.slice(i,i+300).map(x=>["del",kind,x]))); await DB.batch([logOp(`Deleted ${ids.length} old records`)]); }

/* ---------- demo data ---------- */
async function demoData(){ await loadCopy().catch(()=>{}); const D = MemDB.d = {v2_config:{settings:clone(DEFAULTS), screen:{key:"demo", messages:[{id:"a", title:"Handover", text:"Please close all open cases before the end of your shift.", urgent:false, at:new Date().toISOString()}], times:{}}}, v2_rosters:clone(S.rosters), v2_users:{}, v2_requests:{}, v2_attendance:{}, v2_log:{}, v2_meta:{}};
  const t = today(), ro = S.rosters[ymOf(t)]; if (!ro) return; const names = ro.names, em = n => norm(n).replace(/ /g,".")+"@demo.test";
  names.forEach(n=>{ D.v2_users[em(n)] = {name:n, email:em(n), phone:"", role:n==="Mashari Al Aufi"?"manager":"employee", active:true}; }); D.v2_users[em("Hussain Al Lawati")] = {name:"Hussain Al Lawati", email:em("Hussain Al Lawati"), phone:"", role:"lead", active:true};
  D.v2_meta.team = {people:[{name:"Mashari Al Aufi",role:"manager",phone:""},{name:"Hussain Al Lawati",role:"lead",phone:""}]};
  const me = "Salman Al Belushi", R = (id,o) => { const d = o.days; D.v2_requests[id] = {requesterEmail:em(o.requester), colleague:"", year:ro.year, month:ro.month, ym:ro.ym, dayKeys:d.map(x=>String(x.d)), note:"", notify:false, created:Date.now()-o.h*36e5, updated:Date.now()-o.h*36e5, ...o}; };
  const pick = (a,b,from,n) => { const out=[]; for (let d=from; d<=28 && out.length<n; d++){ const x=ro.data[a][d], y=ro.data[b][d]; if (x && y && x!==y && (isWork(x)||x==="OFF") && (isWork(y)||y==="OFF")) out.push({d,a:x,b:y}); } return out; };
  R("D1",{type:"Swap", requester:"Qasim Al Jahdhami", colleague:me, days:pick("Qasim Al Jahdhami",me,8,2), note:"Family event in the evening", status:"Waiting for colleague", h:1});
  R("D2",{type:"Swap", requester:"Mazin Al Faraji", colleague:"Ali Al Busaidi", days:pick("Mazin Al Faraji","Ali Al Busaidi",9,1), status:"Waiting for manager", h:3});
  R("D3",{type:"Change", requester:me, days:[{d:20,a:ro.data[me][20],b:"A/L"},{d:21,a:ro.data[me][21],b:"A/L"}], note:"Travelling with family", status:"Waiting for manager", h:7});
  R("D4",{type:"Change", requester:"Waleed Al Noufli", days:[{d:25,a:"E",b:ro.data["Waleed Al Noufli"][25]}], status:"Approved", decidedBy:"Hussain Al Lawati", decidedRole:"lead", decidedAt:Date.now()-20*36e5, h:30});
  dayBlocks(t).slice(0,1).forEach(b=>{ const [a,c] = b.names; if (a) D.v2_attendance.x1 = {type:"Late", name:a, ymd:t, y:+t.slice(0,4), m:+t.slice(5,7), d:dOf(t), shift:b.code, min:30, reason:"", note:"Traffic", created:Date.now()-36e5}; if (c) D.v2_attendance.x2 = {type:"Absent", name:c, ymd:t, y:+t.slice(0,4), m:+t.slice(5,7), d:dOf(t), shift:b.code, min:0, reason:"Sick / not feeling well", note:"", created:Date.now()-5e6}; }); }

/* ================= ICONS ================= */
const I = (()=>{ const w = p => `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${p}</svg>`;
  return {today:w('<circle cx="12" cy="12" r="9"/><path d="M12 7v5l3.2 2"/>'), roster:w('<rect x="3" y="4.5" width="18" height="16" rx="3"/><path d="M3 10h18M9 10v10.5M15 10v10.5"/>'),
    requests:w('<path d="M7 4 3.5 7.5 7 11"/><path d="M3.5 7.5H17a3.5 3.5 0 0 1 3.5 3.5"/><path d="m17 20 3.5-3.5L17 13"/><path d="M20.5 16.5H7A3.5 3.5 0 0 1 3.5 13"/>'), manage:w('<path d="M4 7h9M18 7h2M4 17h2M11 17h9"/><circle cx="15.5" cy="7" r="2.5"/><circle cx="8.5" cy="17" r="2.5"/>'),
    plus:w('<path d="M12 5v14M5 12h14"/>'), x:w('<path d="M6 6l12 12M18 6 6 18"/>'), check:w('<path d="m5 12.5 4.5 4.500L19 7.5"/>'), back:w('<path d="m15 5-7 7 7 7"/>'), go:w('<path d="m9 5 7 7-7 7"/>'), user:w('<circle cx="12" cy="8" r="4"/><path d="M4.5 20.500a7.5 7.5 0 0 1 15 0"/>'),
    clock:w('<circle cx="12" cy="13" r="8"/><path d="M12 9v4l2.5 2M5 3 2.5 5.500M19 3l2.5 2.5"/>'), door:w('<path d="M10 4H6a2 2 0 0 0-2 2v12a2 2 0 0 0 2 2h4M15 8l4 4-4 4M19 12H9"/>'), absent:w('<circle cx="10" cy="8" r="4"/><path d="M3 20.500a7 7 0 0 1 11-5.700M17 16l4 4M21 16l-4 4"/>'), pen:w('<path d="M16.5 4a2.1 2.1 0 0 1 3 3L8 18.5 4 20l1.5-4Z"/>'),
    down:w('<path d="M12 4v11M7.5 10.5 12 15l4.5-4.500M5 20h14"/>'), up:w('<path d="M12 15V4M7.5 8.5 12 4l4.5 4.500M5 20h14"/>'), bell:w('<path d="M6 9a6 6 0 0 1 12 0c0 6 2.5 7 2.5 7h-17S6 15 6 9M10 20a2.2 2.2 0 0 0 4 0"/>'), tv:w('<rect x="2.5" y="4" width="19" height="13" rx="2.5"/><path d="M8 21h8"/>'), palm:w('<circle cx="12" cy="12" r="4"/><path d="M12 3v2M12 19v2M3 12h2M19 12h2M5.6 5.6 7 7M17 17l1.4 1.400M5.6 18.4 7 17M17 7l1.4-1.4"/>'),
    chart:w('<path d="M5 20v-7M12 20V5M19 20v-10"/>'), log:w('<path d="M4 6h16M4 12h16M4 18h10"/>'), out:w('<path d="M10 4H6a2 2 0 0 0-2 2v12a2 2 0 0 0 2 2h4M16 8l4 4-4 4M20 12H10"/>'), phone:w('<rect x="3" y="7" width="18" height="10" rx="2.5"/><path d="M17.5 12h.01"/>'), wa:w('<path d="M20.5 11.700a8.5 8.5 0 0 1-12.6 7.400L3.5 20.500l1.4-4.300a8.5 8.5 0 1 1 15.6-4.500Z"/><path d="M9 9.500c.5 3 2.5 5 5.5 5.500l1-1.7-2-1-1 .8c-.8-.4-1.3-1-1.7-1.700l.8-1-1-2Z"/>'), trash:w('<path d="M4 7h16M9 7V4h6v3M6.5 7l1 13h9l1-13"/>'), undo:w('<path d="M8 5 4 9l4 4"/><path d="M4 9h10a5.5 5.5 0 0 1 0 11h-3"/>'), cal:w('<rect x="3" y="4.5" width="18" height="16" rx="3"/><path d="M3 10h18M8 2.500v4M16 2.500v4"/>'), img:w('<rect x="3" y="4" width="18" height="16" rx="3"/><circle cx="9" cy="10" r="1.8"/><path d="m4 18 5.5-4.500L13 16l3-2.5 4.5 4"/>')}; })();

/* ================= SHARED PIECES ================= */
const chip = (c, big, ymd) => { const b = baseOf(c), t = subTime(c, ymd); return `<span class="code${big?" big":""}${b&&b.length>3?" lg":""}${c==="OFF"?" off":!c?" none":""}${t?" sub":""}" style="${tint(c)}">${esc(b||"–")}${t?`<small>${t}</small>`:""}</span>`; };
const person = (n, sub="", extra="") => `<span class="pp"><i class="av">${esc(initials(n))}</i><span><b>${esc(n)}</b>${sub?`<small>${sub}</small>`:""}</span>${extra}</span>`;
const btn = (act, txt, o={}) => `<button type="button" class="btn ${o.cls||""}" data-act="${act}" ${o.v!=null?`data-v="${esc(o.v)}"`:""} ${o.dis?"disabled":""}>${o.ic?I[o.ic]:""}<span>${txt}</span></button>`;
const seg = (act, cur, list, lab) => `<div class="seg" role="group" aria-label="${esc(lab||"")}">${list.map(([v,t,n])=>`<button type="button" data-act="${act}" data-v="${esc(v)}" aria-pressed="${cur===v}">${t}${n?`<em>${n}</em>`:""}</button>`).join("")}</div>`;
const empty = (t, sub="") => `<div class="empty"><b>${t}</b>${sub?`<p>${sub}</p>`:""}</div>`;
const head = (t, back, right="") => `<header class="vh">${back?`<a class="icb" href="#/${back}" aria-label="${T("Back","رجوع")}">${I.back}</a>`:""}<h1>${t}</h1>${right}</header>`;
const noticeText = a => a.type==="Absent" ? T("Absent","غائب") : a.type==="Late" ? T(`${a.min} min late`,`متأخر ${a.min} د`) : T(`Leaves ${clock(leaveAt(a))}`,`يطلع ${clock(leaveAt(a))}`);
const leaveAt = a => { const h = hoursOf(a.shift, a.ymd); return h ? h[1]-a.min : 0; };
const isOut = (a, w=wall()) => a.type==="Absent" || (a.type==="Early leave" && dayMs(a.ymd)+leaveAt(a)*MIN<=w);
const crewChip = (n, ymd) => { const a = notices(n, ymd)[0], me = S.user && norm(n)===norm(S.user.name); return `<button type="button" class="crew${me?" me":""}${a?(isOut(a)?" out":" warn"):""}" data-act="who" data-v="${esc(n)}"><i>${esc(initials(n))}</i><span>${esc(n)}</span>${isSub(codeOn(n,ymd))?`<small>${subTime(codeOn(n,ymd),ymd)}</small>`:""}${a?`<em>${noticeText(a)}</em>`:""}</button>`; };

/* ---------- the day dial: 24 hours, noon at the top and midnight at the bottom, like the sun ---------- */
const P = (r, m) => { const a = (m/1440*360+90)*Math.PI/180; return [(200+r*Math.cos(a)).toFixed(2), (200+r*Math.sin(a)).toFixed(2)]; };
const arc = (r, a, b) => { const [x,y] = P(r,a), [X,Y] = P(r,b); return `M${x} ${y}A${r} ${r} 0 ${(b-a)>720?1:0} 1 ${X} ${Y}`; };
function dial(w=wall()){
  const ymd = ymdOf(w), m = (w-dayMs(ymd))/MIN, mine = myShift(w), lanes = [[],[]];
  const bl = [...dayBlocks(addDays(ymd,-1)).filter(b=>b.end>dayMs(ymd)+0 && b.end>w), ...dayBlocks(ymd)];
  const seen = new Set(), arcs = bl.filter(b=>!seen.has(b.code) && seen.add(b.code)).map(b=>{ const a=(b.start-dayMs(b.ymd))/MIN, z=(b.end-dayMs(b.ymd))/MIN, i=lanes[0].some(([p,q])=>a<q&&p<z)?1:0; lanes[i].push([a,z]); return {b,a,z,i}; });
  const ticks = Array.from({length:48},(_,i)=>{ const [x,y]=P(193,i*30),[X,Y]=P(i%2?190:186,i*30); return `<path d="M${x} ${y}L${X} ${Y}" class="${i%6?"":"maj"}"/>`; }).join("");
  const nums = [720,1080,0,360].map(t=>[t,clock(t).replace(":00","")]).map(([t,x])=>{ const [X,Y]=P(112,t); return `<text x="${X}" y="${+Y+5}">${x}</text>`; }).join("");
  const [hx,hy] = P(160,m);
  return `<svg class="dial" viewBox="0 0 400 400" role="img" aria-label="${T("Today’s shifts around the clock","مناوبات اليوم على مدار الساعة")}"><g class="ticks">${ticks}</g><circle cx="200" cy="200" r="160" class="trk"/>
    ${arcs.map(({b,a,z,i})=>`<path d="${arc(i?138:160,a+(i?0:9),z-(i?0:9))}" class="arc${i?" in":""}${b.start<=w&&w<b.end?" on":""}" style="stroke:${meta(b.code).color}" pathLength="1"/>`).join("")}
    ${mine && mine.ymd<=addDays(ymd,1) && mine.start-w<DAY ? `<path d="${arc(177,(mine.start-dayMs(mine.ymd))/MIN,(mine.end-dayMs(mine.ymd))/MIN)}" class="mine"/>`:""}
    <g class="nums">${nums}</g><circle cx="${hx}" cy="${hy}" r="15" class="sun"/><circle cx="${hx}" cy="${hy}" r="6.5" class="sun2"/></svg>`; }

function myLine(w=wall()){ // what the centre of the dial says
  const m = myShift(w), t = ymdOf(w);
  if (!S.user || !onRoster()){ const l = liveBlocks(w), n = l.reduce((a,b)=>a+b.names.filter(x=>!notices(x,b.ymd).some(y=>isOut(y,w))).length,0); return {big:String(n), small:T("on shift now","في المناوبة الآن"), c:l[0]&&l[0].code}; }
  if (!m) return {big:T("Free","حر"), small:T("No shifts coming up in the roster","ما فيه مناوبات قادمة في الجدول"), c:""};
  if (m.on) return {big:dur(m.end-w), small:T(`left in your ${label(m.code)} shift`,`باقي على مناوبتك ${label(m.code)}`), c:m.code, pct:(w-m.start)/(m.end-m.start)};
  const d = m.ymd===t ? T("today","اليوم") : m.ymd===addDays(t,1) ? T("tomorrow","بكرة") : fmt(m.ymd,{weekday:"long"});
  if (m.start-w < DAY) return {big:dur(m.start-w), small:T(`until your ${label(m.code)} shift, ${d}`,`على مناوبتك ${label(m.code)}، ${d}`), c:m.code};
  const c = codeOn(myName(t),t); return {big:c && !isWork(c) ? label(c) : T("Off","إجازة"), small:T(`Back ${d} at ${clock((m.start-dayMs(m.ymd))/MIN)}, ${label(m.code)}`,`ترجع ${d} ${clock((m.start-dayMs(m.ymd))/MIN)}، ${label(m.code)}`), c:m.code, word:1}; }

/* ---------- my week: each day is a 24-hour column, the shift sits at its real time ---------- */
function weekRail(name, from, n=7){ const cols = Array.from({length:n},(_,i)=>{ const d = addDays(from,i), c = codeOn(nameIn(rosterOf(d),name),d), h = hoursOf(c,d), prev = addDays(d,-1), pc = codeOn(nameIn(rosterOf(prev),name),prev), ph = hoursOf(pc,prev), bars = [];
    if (ph && ph[1]>1440) bars.push([0,ph[1]-1440,pc,1]); if (h) bars.push([h[0],Math.min(1440,h[1]),c]);
    return `<button type="button" class="wd${d===today()?" now":""}" data-act="day" data-v="${d}" aria-label="${esc(fDay(d))}: ${esc(label(c))}"><small>${fmt(d,{weekday:"short"})}</small><b>${dOf(d)}</b><span class="col">${bars.map(([a,b,k,t])=>`<i class="${t?"tail":""}" style="${tint(k)};top:${a/14.4}%;height:${(b-a)/14.4}%"></i>`).join("")}${!h && c && c!=="OFF" ? `<i class="lv" style="${tint(c)}"></i>`:""}</span><em style="${tint(c)}">${esc(baseOf(c)||"–")}</em></button>`; }).join("");
  return `<div class="week"><div class="wax" aria-hidden="true"><span>${clock(360)}</span><span>${clock(720)}</span><span>${clock(1080)}</span></div>${cols}</div>`; }

/* ---------- a shift as a full block of its own colour ---------- */
function panel(b, w=wall()){ const on = b.start<=w && w<b.end, past = b.end<=w && b.ymd===ymdOf(w), here = b.names.filter(n=>!notices(n,b.ymd).some(a=>isOut(a,w))).length, h = hoursOf(b.code,b.ymd);
  return `<article class="pan${on?" on":past?" past":""}" style="${tint(b.code)}"><header><div><h3>${esc(label(b.code))}</h3><p>${clock(h[0])} – ${clock(h[1])}</p></div><strong>${here}</strong></header>${on?`<div class="prog"><div class="bar"><i style="width:${((w-b.start)/(b.end-b.start)*100).toFixed(1)}%"></i></div><span>${T(`${dur(b.end-w)} left`,`باقي ${dur(b.end-w)}`)}</span></div>`:b.start>w&&b.start-w<DAY?`<div class="prog"><span>${T(`Starts in ${dur(b.start-w)}`,`تبدأ بعد ${dur(b.start-w)}`)}</span></div>`:""}<div class="crews">${b.names.map(n=>crewChip(n,b.ymd)).join("")}</div></article>`; }
// this month isn't saved yet: say so, never show another day as today
const noToday = () => { const t = today(); return rosterOf(t) || !months().length ? "" : `<div class="warn1"><b>${T(`${fMonth(ymOf(t))} isn’t in the roster yet`,`${fMonth(ymOf(t))} مو موجود في الجدول للحين`)}</b><span>${T(`Saved months: ${months().map(fMonth).join(", ")}`,`الأشهر المحفوظة: ${months().map(fMonth).join("، ")}`)}</span>${isManager()?btn("go",T("Upload it","ارفعه"),{cls:"hot sm",ic:"up",v:"manage/upload"}):""}</div>`; };
const panels = (list, w) => `<div class="pans n${Math.min(list.length,5)}">${list.map(b=>panel(b,w)).join("")}</div>`;
// leave and weekly off are two separate lists, never mixed
function awayLists(d){ const all = people(d).map(n=>[n,codeOn(n,d)]), lv = all.filter(x=>isLeave(x[1])).sort(by(x=>x[1])), off = all.filter(x=>x[1]==="OFF"), none = all.filter(x=>!x[1]);
  const box = (t,a,row) => `<section class="away"><h3>${t}<em>${a.length}</em></h3>${a.length?`<ul>${a.map(row).join("")}</ul>`:`<p class="mut">${T("Nobody.","ما أحد.")}</p>`}</section>`;
  return `<div class="aways">${box(T("On leave","في إجازة"),lv,([n,c])=>`<li style="${tint(c)}"><i class="av c">${esc(initials(n))}</i><b>${esc(n)}</b><span>${esc(label(c))}</span></li>`)}${box(T("Off day","إجازة أسبوعية"),off,([n])=>`<li><i class="av">${esc(initials(n))}</i><b>${esc(n)}</b></li>`)}${none.length?box(T("Not on the roster","غير موجود في الجدول"),none,([n])=>`<li><i class="av">${esc(initials(n))}</i><b>${esc(n)}</b></li>`):""}</div>`; }
// the whole day on one line, with the time now
function dayLine(d){ const w = wall(), P24 = ms => Math.max(0,Math.min(100,(ms-dayMs(d))/DAY*100)), bl = [...dayBlocks(addDays(d,-1)).filter(b=>b.end>dayMs(d)), ...dayBlocks(d)], lanes = [];
  const bars = bl.map(b=>{ let i = lanes.findIndex(e=>e<=b.start); if (i<0) i = lanes.push(0)-1; lanes[i] = b.end; const a = P24(b.start), z = P24(b.end); return {b,a,z,i}; });
  return `<div class="tl" style="--l:${lanes.length||1}" aria-hidden="true"><div class="tlb">${bars.map(({b,a,z,i})=>`<i style="${tint(b.code)};inset-inline-start:${a}%;width:${z-a}%;top:calc(${i}*(100%/var(--l)))"><span>${esc(b.code)}</span></i>`).join("")}${d===today()?`<u style="inset-inline-start:${P24(w)}%"></u>`:""}</div><div class="tlx">${[0,6,12,18,24].map(h=>`<span>${clock(h*60).replace(":00","")}</span>`).join("")}</div></div>`; }

/* ================= TODAY ================= */
function vToday(){
  const w = wall(), t = ymdOf(w), l = myLine(w), live = liveBlocks(w), blocks = dayBlocks(t), sel = S.ui.shift && blocks.find(b=>b.code===S.ui.shift) ? S.ui.shift : (live.filter(b=>b.ymd===t)[0]||blocks.find(b=>b.end>w)||blocks[0]||{}).code;
  const todo = waiting(), away = people(t).map(n=>[n,codeOn(n,t)]).filter(x=>isLeave(x[1])), off = people(t).filter(n=>codeOn(n,t)==="OFF"), b = blocks.find(x=>x.code===sel);
  if (!rosterOf(t) && !Object.keys(S.rosters).length) return head(esc(fDay(t))) + (S.live==="connecting" ? `<div class="load"><i></i></div>` : setupHint());
  return `<div class="today"><section class="stage" style="${tint(l.c)}"><p class="date"><b>${fmt(t,{weekday:"long"})}</b><span>${fmt(t,{day:"numeric",month:"long"})}</span></p>
      <div class="dialbox">${dial(w)}<div class="mid${l.word?" word":""}" id="mid"><strong>${esc(l.big)}</strong><span>${esc(l.small)}</span></div></div>
      <div class="stacts">${S.user && canAsk() ? btn("go", T("New request","طلب جديد"), {cls:"hot", ic:"plus", v:"new"}) : ""}${btn("standby", T("Clock","الساعة"), {cls:"ghost", ic:"phone"})}</div></section>
    <div class="flow">${noToday()}
    ${todo.length ? `<section class="todo"><a href="#/requests"><b>${todo.length}</b><span>${T(todo.length===1?"request needs your answer":"requests need your answer", todo.length===1?"طلب ينتظر ردك":"طلبات تنتظر ردك")}</span>${I.go}</a></section>` : ""}
    <section><div class="sh"><h2>${T("On shift now","في المناوبة الآن")}</h2></div>${live.length ? panels(live,w) : empty(T("Nobody is on shift right now.","ما أحد في المناوبة الآن."))}</section>
    ${S.user && onRoster() ? `<section><div class="sh"><h2>${T("Your week","أسبوعك")}</h2><a class="lnk" href="#/roster/me">${T("Full month","الشهر كامل")}</a></div>${weekRail(S.user.name, t)}</section>` : ""}
    ${blocks.some(x=>x.start>w) ? `<section><div class="sh"><h2>${T("Later today","لاحقاً اليوم")}</h2><a class="lnk" href="#/roster" data-act="stepday" data-v="${t}">${T("Whole day","اليوم كامل")}</a></div>${panels(blocks.filter(x=>x.start>w),w)}</section>` : ""}
    <section>${awayLists(t)}</section></div></div>`; }
const setupHint = () => isManager() ? empty(T("The roster is empty","الجدول فاضي"), T("Upload the Excel file to fill it.","ارفع ملف الإكسل عشان تعبّيه.")) + `<div class="ctr">${btn("go",T("Upload the roster","ارفع الجدول"),{cls:"hot",ic:"up",v:"manage/upload"})}</div>` : empty(T("No roster yet","ما فيه جدول للحين"), T("It shows here as soon as the manager uploads it.","بيطلع هنا أول ما يرفعه المدير."));
const canAsk = () => S.role==="employee" && !!onRoster();
const waiting = () => S.user ? S.requests.filter(r=>(r.status==="Waiting for colleague" && norm(r.colleague)===norm(S.user.name)) || (r.status==="Waiting for manager" && mayDecide(r))) : [];
const mayDecide = r => isManager() || (S.role==="lead" && ![r.requester,r.colleague].some(n=>norm(n)===norm(S.user.name)));

/* ================= ROSTER ================= */
const months = () => Object.keys(S.rosters).sort();
const curMonth = () => { const m = months(); return S.ui.ym && S.rosters[S.ui.ym] ? S.ui.ym : m.includes(ymOf(today())) ? ymOf(today()) : m[m.length-1]; };
const monthBar = (act="month") => `<div class="months" role="group" aria-label="${T("Month","الشهر")}">${months().map(m=>`<button type="button" data-act="${act}" data-v="${m}" aria-pressed="${m===curMonth()}"><b>${fMon(m)}</b><small>${m.slice(0,4)}</small></button>`).join("")}</div>`;
function vRoster(sub){
  const ym = curMonth(); if (!ym) return head(T("Roster","الجدول")) + setupHint();
  const r = S.rosters[ym]; if (sub==="me" && S.user){ S.ui.rview = "person"; S.ui.who = S.user.name; }
  const view = S.ui.edit ? "grid" : S.ui.rview || "grid";
  return `<div class="ros">${head(`${fmt(ym+"-01",{month:"long"})} <span>${ym.slice(0,4)}</span>`, "", `<div class="tools">${isManager() ? btn("edit", S.ui.edit ? T("Done","تم") : T("Edit","تعديل"), {cls:S.ui.edit?"hot":"", ic:S.ui.edit?"check":"pen"}) : ""}${btn("download", T("Download","تنزيل"), {ic:"down"})}</div>`)}
    ${monthBar()}${S.ui.edit ? editBar(r) : seg("rview", view, [["grid",T("Month","الشهر")],["day",T("Day","يوم")],["person",T("Person","شخص")]], T("View","العرض"))}
    ${view==="grid" ? grid(r) : view==="day" ? dayView(r) : personView(r)}</div>`; }
function grid(r){ const n = daysIn(r.ym), ds = Array.from({length:n},(_,i)=>`${r.ym}-${pad(i+1)}`), ed = S.ui.edit, chg = S.ui.chg||{}, t = today(), wk = shiftCodes().filter(c=>r.names.some(p=>Object.values(r.data[p]||{}).some(x=>baseOf(x)===c)));
  const val = (p,d) => { const k = p+"|"+d; return k in chg ? chg[k] : (r.data[p]||{})[d]||""; };
  return `<div class="gridw${ed?" ed":""}" tabindex="0"><table class="grid"><thead><tr><th scope="col" class="nm">${T("Employee","الموظف")}<small>${r.names.length}</small></th>${ds.map(d=>`<th scope="col" class="${d===t?"now":""}${dow(d)>4?" we":""}"><button type="button" data-act="day" data-v="${d}"><small>${fmt(d,{weekday:"short"})}</small>${dOf(d)}</button></th>`).join("")}</tr></thead>
   <tbody>${r.names.map(p=>`<tr${S.user&&norm(p)===norm(S.user.name)?' class="me"':""}><th scope="row" class="nm"><button type="button" data-act="${ed?"person":"who"}" data-v="${esc(p)}">${esc(p)}${r.weekly[p]?`<small>${esc(r.weekly[p])}</small>`:""}</button></th>${ds.map(d=>{ const c = val(p,dOf(d)), ch = (p+"|"+dOf(d)) in chg; const i = dOf(d), B = baseOf(c), rs = !c || i===1 || baseOf(val(p,i-1))!==B, re = !c || i===n || baseOf(val(p,i+1))!==B; return `<td class="${d===t?"now":""}${ch?" ch":""}${rs?" gs":""}${re?" ge":""}">${ed?`<button type="button" data-act="cell" data-v="${esc(p)}|${dOf(d)}" aria-label="${esc(p)} ${esc(fShort(d))}: ${esc(fullLabel(c))}">${chip(c,0,d)}</button>`:chip(c,0,d)}</td>`; }).join("")}</tr>`).join("")}</tbody>
   <tfoot>${wk.map(c=>`<tr style="${tint(c)}"><th scope="row" class="nm">${esc(label(c))}</th>${ds.map(d=>`<td class="${d===t?"now":""}">${r.names.filter(p=>baseOf(val(p,dOf(d)))===c).length||""}</td>`).join("")}</tr>`).join("")}</tfoot></table></div>${legend(r)}`; }
const legend = r => { const used = [...new Set(r.names.flatMap(p=>Object.values(r.data[p]||{})))], mid = r.ym+"-15"; return `<ul class="legend">${[...shiftCodes(),"OFF",...S.settings.leaves.map(x=>x.code)].filter(c=>used.some(x=>baseOf(x)===c)).map(c=>{ const also = used.filter(x=>isSub(x) && baseOf(x)===c).map(x=>hoursText(x,mid)); return `<li>${chip(c)}<span>${esc(label(c))}${isWork(c)?`<small>${[hoursText(c,mid),...also].join(T(" or "," أو "))}</small>`:""}</span></li>`; }).join("")}</ul>`; };
function editBar(r){ const b = S.ui.brush ?? "M", n = Object.keys(S.ui.chg||{}).length, all = [...allShifts().filter(c=>!shiftOf(c).hidden),"OFF",...S.settings.leaves.filter(x=>!x.hidden).map(x=>x.code),""];
  return `<div class="brush"><p>${T("Pick a code, then tap the days. Tap a name to change the person.","اختر الرمز، وبعدها اضغط على الأيام. اضغط على الاسم لتعديل الشخص.")}</p><div class="brs">${all.map(c=>`<button type="button" data-act="brush" data-v="${esc(c)}" aria-pressed="${b===c}" title="${esc(fullLabel(c))}" aria-label="${esc(c?fullLabel(c):T("Empty","فاضي"))}">${chip(c)}</button>`).join("")}</div><div class="row">${btn("addperson",T("Add a person","أضف شخص"),{ic:"plus",cls:"sm"})}</div></div>${n?`<div class="savebar"><span>${T(`${n} ${n===1?"change":"changes"} not saved`,`${n} تعديل غير محفوظ`)}</span>${btn("discard",T("Discard","تجاهل"),{cls:"ghost"})}${btn("savecells",T("Save","حفظ"),{cls:"hot",ic:"check"})}</div>`:""}`; }
function dayView(r){ const t = today(), d = S.ui.day && ymOf(S.ui.day)===r.ym ? S.ui.day : ymOf(t)===r.ym ? t : r.ym+"-01", bl = dayBlocks(d), wk = bl.reduce((a,b)=>a+b.names.length,0);
  return `<div class="strip" id="strip">${Array.from({length:daysIn(r.ym)},(_,i)=>{ const x=`${r.ym}-${pad(i+1)}`, c=S.user?codeOn(nameIn(r,S.user.name),x):""; return `<button type="button" data-act="day" data-v="${x}" aria-pressed="${x===d}" class="${x===t?"now":""}" style="${tint(c)}"><small>${fmt(x,{weekday:"short"})}</small><b>${i+1}</b><i></i></button>`; }).join("")}</div>
   <div class="dh"><div><h2>${fmt(d,{weekday:"long"})}</h2><p>${fmt(d,{day:"numeric",month:"long"})}${d===t?`, ${T("today","اليوم")}`:""}. ${T(`${wk} working`,`${wk} مداومين`)}</p></div>${d!==t&&rosterOf(t)?btn("stepday",T("Go to today","ارجع لليوم"),{v:t,cls:"sm"}):""}<button type="button" class="icb" data-act="stepday" data-v="${addDays(d,-1)}" aria-label="${T("Previous day","اليوم السابق")}">${I.back}</button><button type="button" class="icb" data-act="stepday" data-v="${addDays(d,1)}" aria-label="${T("Next day","اليوم التالي")}">${I.go}</button></div>
   ${noToday()}${bl.length?dayLine(d)+panels(bl):empty(T("No shifts on this day.","ما فيه مناوبات في هذا اليوم."))}${awayLists(d)}`; }
function personView(r){ const n = nameIn(r, S.ui.who) || nameIn(r, S.user&&S.user.name) || r.names[0], days = daysIn(r.ym), t = today(), cnt = {}, sub = {}; for (let d=1; d<=days; d++){ const c = (r.data[n]||{})[d]; if (!c) continue; cnt[baseOf(c)] = (cnt[baseOf(c)]||0)+1; if (isSub(c)) sub[c] = (sub[c]||0)+1; }
  const work = Object.entries(cnt).filter(x=>isWork(x[0])).reduce((a,x)=>a+x[1],0), subs = b => Object.entries(sub).filter(x=>baseOf(x[0])===b).map(([c,x])=>T(`${x} at ${hoursText(c,r.ym+"-15")}`,`${x} من ${hoursText(c,r.ym+"-15")}`)).join(", ");
  return `<section class="hero1"><div class="moon" aria-hidden="true"></div><p>${T("Fraud Risk Management","قسم إدارة مخاطر الاحتيال")}</p><h2>${esc(n)}</h2><span>${fMonth(r.ym)}${r.weekly[n]?`, ${T("weekly off","الإجازة الأسبوعية")} ${esc(r.weekly[n])}`:""}</span><div class="row">${btn("wall",T("Wallpaper","خلفية"),{ic:"img",v:n,cls:"hot"})}${btn("ics",T("Add to my calendar","أضفها لتقويمي"),{ic:"cal",v:n})}</div></section>
   <label class="pick"><span>${T("Choose another employee","اختر موظف ثاني")}</span><select data-chg="who">${r.names.map(x=>`<option${x===n?" selected":""}>${esc(x)}</option>`).join("")}</select></label>
   <div class="pcal"><div class="pstat"><strong>${work}</strong><span>${T("working days","يوم عمل")}</span><ul>${Object.entries(cnt).sort((a,b)=>b[1]-a[1]).map(([c,x])=>`<li>${chip(c)}<span>${esc(label(c))}${subs(c)?`<small>${subs(c)}</small>`:""}</span><b>${x}</b></li>`).join("")}</ul></div>
   <div class="cal">${[0,1,2,3,4,5,6].map(i=>`<small>${fmt(addDays("2026-11-01",i),{weekday:"short"})}</small>`).join("")}${"<span></span>".repeat(dow(r.ym+"-01"))}${Array.from({length:days},(_,i)=>{ const d=`${r.ym}-${pad(i+1)}`, c=(r.data[n]||{})[i+1]; return `<button type="button" data-act="day" data-v="${d}" class="cd${d===t?" now":""}${c==="OFF"||!c?" o":""}" style="${tint(c)}" aria-label="${esc(fDay(d))}: ${esc(fullLabel(c))}"><b>${i+1}</b><em>${esc(c?codeText(c,d):"")}</em></button>`; }).join("")}</div></div>`; }

/* ================= REQUESTS ================= */
const STATUS = {"Waiting for colleague":["wait",T("Waiting for colleague","ينتظر الزميل")],"Waiting for manager":["wait",T("Waiting for approval","ينتظر الموافقة")],Approved:["ok",T("Approved","تمت الموافقة")],Rejected:["no",T("Not approved","مرفوض")],Cancelled:["mute",T("Cancelled","ملغي")],Reversed:["no",T("Approval undone","ألغيت الموافقة")]};
const kind = r => r.type==="Swap" ? T("Swap","تبديل") : r.type==="Early" ? T("Early leave","خروج مبكر") : T("Change","تغيير");
const whoDid = r => r.status==="Approved" && r.decidedBy ? T(`Approved by ${r.decidedBy}`,`تمت الموافقة من قبل ${r.decidedBy}`) : r.status==="Rejected" ? T(`Rejected by ${r.decidedBy||r.colleague||"manager"}`,`رفضه ${r.decidedBy||r.colleague||"المدير"}`) : r.status==="Reversed" ? T(`Undone by ${r.undoneBy}`,`ألغاها ${r.undoneBy}`) : (STATUS[r.status]||["",r.status])[1];
const rYmd = (r,d) => `${r.year}-${pad(r.month)}-${pad(d)}`;
const reqDays = r => r.type==="Early" ? `<div class="rd"><span class="rdd">${esc(fShort(rYmd(r,(r.days[0]||{}).d||1)))}</span>${chip((r.days[0]||{}).a)}<b class="rdt">${T(`${r.x&&r.x.min||"?"} min early`,`قبل النهاية بـ ${r.x&&r.x.min||"?"} د`)}</b></div>` : r.days.map(x=>`<div class="rd"><span class="rdd">${esc(fShort(rYmd(r,x.d)))}</span>${r.type==="Swap"?`<span class="rs"><small>${esc(firstName(r.requester))}</small>${chip(x.a,0,rYmd(r,x.d))}${I.go}${chip(x.b,0,rYmd(r,x.d))}</span><span class="rs"><small>${esc(firstName(r.colleague))}</small>${chip(x.b,0,rYmd(r,x.d))}${I.go}${chip(x.a,0,rYmd(r,x.d))}</span>`:`<span class="rs">${chip(x.a,0,rYmd(r,x.d))}${I.go}${chip(x.b,0,rYmd(r,x.d))}</span>`}</div>`).join("");
function reqCard(r, open){ const [cls] = STATUS[r.status]||["mute"], me = S.user && norm(S.user.name), mine = norm(r.requester)===me, col = norm(r.colleague)===me, A = [];
  if (r.status==="Waiting for colleague" && col) A.push(btn("decline",T("Decline","أرفض"),{v:r.id,cls:"no"}), btn("accept",T("Accept the swap","أوافق على التبديل"),{v:r.id,cls:"hot",ic:"check"}));
  if (r.status==="Waiting for manager" && mayDecide(r) && isApprover()) A.push(btn("reject",T("Reject","رفض"),{v:r.id,cls:"no"}), btn("approve",T("Approve","موافقة"),{v:r.id,cls:"hot",ic:"check"}));
  if (mine && /^Waiting/.test(r.status)) A.push(btn("cancel",T("Cancel request","إلغاء الطلب"),{v:r.id,cls:"ghost"}));
  if (r.status==="Approved" && isManager() && !r.old) A.push(btn("undo",T("Undo approval","إلغاء الموافقة"),{v:r.id,cls:"ghost",ic:"undo"}));
  return `<article class="req ${cls}${open?" open":""}" id="r-${esc(r.id)}"><div class="rh"><i class="av">${esc(initials(r.requester))}</i><div><b>${esc(r.requester)}${r.type==="Swap"?` <span>${T("with","مع")}</span> ${esc(r.colleague)}`:""}</b><small>${kind(r)}, ${ago(r.created)}</small></div><em class="st">${esc(whoDid(r))}</em></div><div class="rds">${reqDays(r)}</div>${r.x&&r.x.reason?`<p class="nt">${esc(reasonAr(r.x.reason))}</p>`:""}${r.note?`<p class="nt">${esc(r.note)}</p>`:""}${r.why?`<p class="nt why">${T("Reason","السبب")}: ${esc(r.why)}</p>`:""}${A.length?`<div class="ra">${A.join("")}</div>`:""}</article>`; }
function vRequests(id){ if (!isStaff()) return head(T("Requests","الطلبات")) + signHint();
  const w = waiting(), me = norm(S.user.name), mine = S.requests.filter(r=>norm(r.requester)===me || norm(r.colleague)===me), tab = id ? "one" : S.ui.rtab || (w.length||!mine.length&&isApprover() ? "todo" : isApprover() ? "all" : "mine");
  const list = tab==="one" ? S.requests.filter(r=>r.id===id) : tab==="todo" ? w : tab==="mine" ? mine : S.requests;
  return `<div class="rqs">${head(T("Requests","الطلبات"), tab==="one"?"requests":"", canAsk()?btn("go",T("New request","طلب جديد"),{cls:"hot",ic:"plus",v:"new"}):"")}${tab==="one"?"":seg("rtab",tab,[["todo",T("For you","لك"),w.length],...(canAsk()?[["mine",T("Mine","طلباتي")]]:[]),...(isApprover()?[["all",T("Everyone","الكل")]]:[])],T("Show","عرض"))}
   <div class="list">${list.slice(0,S.ui.more||40).map(r=>reqCard(r,tab==="one")).join("") || (S.loaded.requests||S.live!=="connecting" ? (tab==="todo" ? empty(T("Nothing is waiting for you","ما فيه شي ينتظرك"),T("New requests show here the moment they’re sent.","الطلبات الجديدة تطلع هنا أول ما تنرسل.")) : empty(T("No requests yet","ما فيه طلبات للحين"))) : `<div class="load"><i></i></div>`)}</div>${list.length>(S.ui.more||40)?`<div class="ctr">${btn("more",T("Show more","عرض المزيد"))}</div>`:""}</div>`; }
const signHint = () => empty(T("For the FRM team","لموظفي القسم"), T("Sign in with your work email to send and follow requests.","سجّل دخولك بإيميلك عشان ترسل الطلبات وتتابعها.")) + `<div class="ctr">${btn("signin",T("Sign in","تسجيل الدخول"),{cls:"hot"})}</div>`;

/* ---------- new request ---------- */
const ABSENT_WHY = [["Sick / not feeling well","مريض / تعبان"],["Family emergency","ظرف عائلي طارئ"],["Medical appointment","موعد طبي"],["Bereavement","عزاء"],["Transport problem","مشكلة في المواصلات"],["Personal reason","ظرف شخصي"],["Other","سبب آخر"]];
const EARLY_WHY = [["Family emergency","ظرف عائلي طارئ"],["Medical appointment","موعد طبي"],["Feeling unwell","تعبان"],["Family commitment","التزام عائلي"],["Study / exam","دراسة / اختبار"],["Official errand","مراجعة رسمية"],["Personal reason","ظرف شخصي"],["Other","سبب آخر"]];
const reasonAr = r => AR ? (([...ABSENT_WHY,...EARLY_WHY].find(x=>x[0]===r)||[])[1] || r) : r;
const N = () => S.ui.nw ||= {type:"", days:[], to:{}, mate:"", note:"", min:0, why:"", code:"OFF"};
function dutyDay(){ const w = wall(), t = ymdOf(w), y = addDays(t,-1), h = hoursOf(codeOn(myName(y),y),y); if (h && dayMs(y)+h[1]*MIN>w) return y; return t; }   // a night shift still belongs to yesterday
const swappable = c => isWork(c) || c==="OFF";
function vNew(type){ if (!isStaff()) return head(T("New request","طلب جديد"),"requests") + signHint(); if (!canAsk()) return head(T("New request","طلب جديد"),"requests")+empty(T("Requests are sent by employees on the roster.","الطلبات يرسلها الموظفون الموجودون في الجدول."));
  const n = N(); n.type = type||"";
  const opts = [["swap","requests",T("Swap a shift","تبديل مناوبة"),T("Trade days with a colleague","تبادل أيام مع زميل")],["change","pen",T("Change a shift or ask for leave","تغيير مناوبة أو طلب إجازة"),T("Goes straight for approval","يروح للموافقة على طول")],["late","clock",T("I’ll be late","بتأخر"),T("Tell the team about today","بلّغ الفريق عن اليوم")],["early","door",T("Leave early","خروج مبكر"),T("Needs approval, up to 2 hours","يحتاج موافقة، ساعتين بالكثير")],["absent","absent",T("I can’t come today","ما أقدر أداوم اليوم"),T("Report an absence","بلاغ غياب")]];
  if (!type) return `<div class="nw">${head(T("New request","طلب جديد"),"requests")}<div class="opts">${opts.map(([k,ic,a,b])=>`<a href="#/new/${k}" class="opt k-${k}"><i>${I[ic]}</i><span><b>${a}</b><small>${b}</small></span>${I.go}</a>`).join("")}</div></div>`;
  const title = (opts.find(o=>o[0]===type)||[])[2]; return `<div class="nw">${head(title,"new")}${type==="swap"||type==="change" ? newDays(type,n) : newToday(type,n)}</div>`; }
function newDays(type, n){ const ms = months().filter(m=>m>=ymOf(today()) && nameIn(S.rosters[m],S.user.name)); if (!ms.length) return empty(T("Your name isn’t on the coming rosters.","اسمك مو موجود في الجداول القادمة."));
  const ym = ms.includes(n.ym) ? n.ym : n.ym = ms[0], r = S.rosters[ym], me = nameIn(r,S.user.name), t = today(), sw = type==="swap"; n.days = n.days.filter(d=>`${ym}-${pad(d)}`>=t);
  const cells = Array.from({length:daysIn(ym)},(_,i)=>{ const d=i+1, ymd=`${ym}-${pad(d)}`, c=(r.data[me]||{})[d]||"", on=n.days.includes(d), nu=!sw&&on?n.to[d]:""; return `<button type="button" class="cd${on?" sel":""}${c==="OFF"?" o":""}" ${ymd<t||(sw&&!swappable(c))?"disabled":""} data-act="nday" data-v="${d}" aria-pressed="${on}" style="${tint(nu||c)}" aria-label="${esc(fDay(ymd))}: ${esc(fullLabel(c))}"><b>${d}</b><em>${esc(nu||c?codeText(nu||c,ymd):"–")}</em></button>`; }).join("");
  const mates = sw && n.days.length ? r.names.filter(p=>p!==me && !S.team.some(m=>norm(m.name)===norm(p))).map(p=>({p, cs:n.days.map(d=>(r.data[p]||{})[d]||"")})).filter(x=>x.cs.every(swappable) && x.cs.some((c,i)=>c!==((r.data[me]||{})[n.days[i]]||""))) : [];
  if (n.mate && !mates.some(x=>x.p===n.mate)) n.mate = ""; const ready = n.days.length && (sw ? n.mate : n.note.trim().length>2 && n.days.some(d=>n.to[d]!==((r.data[me]||{})[d]||"")));
  return `<div class="steps"><section><h2>${sw?T("Which days?","أي أيام؟"):T("Pick the new shift, then the days","اختر المناوبة الجديدة، وبعدها الأيام")}</h2>${!sw?`<div class="brs">${[...allShifts().filter(c=>!shiftOf(c).hidden),"OFF",...S.settings.leaves.filter(x=>!x.hidden).map(x=>x.code)].map(c=>`<button type="button" data-act="ncode" data-v="${esc(c)}" aria-pressed="${n.code===c}" class="bl">${chip(c)}<span>${esc(fullLabel(c))}</span></button>`).join("")}</div>`:""}
   ${ms.length>1?seg("nmonth",ym,ms.map(m=>[m,fMonth(m)]),T("Month","الشهر")):`<p class="mut">${fMonth(ym)}</p>`}<div class="cal">${[0,1,2,3,4,5,6].map(i=>`<small>${fmt(addDays("2026-11-01",i),{weekday:"short"})}</small>`).join("")}${"<span></span>".repeat(dow(ym+"-01"))}${cells}</div></section>
   <section>${sw?`<h2>${T("With whom?","مع مين؟")}</h2>${!n.days.length?`<p class="mut">${T("Pick the days first. Then you see who can swap.","اختر الأيام أول، وبعدها يطلع لك مين يقدر يبدّل.")}</p>`:mates.length?`<div class="mates">${mates.map(x=>`<button type="button" data-act="nmate" data-v="${esc(x.p)}" aria-pressed="${n.mate===x.p}"><i class="av">${esc(initials(x.p))}</i><b>${esc(x.p)}</b><span>${x.cs.map(c=>chip(c)).join("")}</span></button>`).join("")}</div>`:`<p class="mut">${T("Nobody can swap all of these days. Try fewer days.","ما أحد يقدر يبدّل كل هذي الأيام. جرّب أيام أقل.")}</p>`}`:""}
   <label class="fld"><span>${sw?T("Note (optional)","ملاحظة (اختياري)"):T("Reason","السبب")}</span><textarea id="nnote" rows="3" maxlength="500" data-in="note">${esc(n.note)}</textarea></label>${btn("nsend",sw?T(`Send to ${n.mate?firstName(n.mate):"colleague"}`,`أرسل ${n.mate?"إلى "+firstName(n.mate):"للزميل"}`):T("Send for approval","أرسل للموافقة"),{cls:"hot wide",dis:!ready})}</section></div>`; }
function newToday(type, n){ const d = dutyDay(), c = codeOn(myName(d),d); if (!isWork(c)) return empty(T("You’re not on a shift today","ما عندك مناوبة اليوم"),T("This notice is only for the day of your shift.","هذا البلاغ ليوم مناوبتك فقط."));
  const why = type==="absent" ? ABSENT_WHY : type==="early" ? EARLY_WHY : null, mins = type==="late" ? [15,30,60,90,120,180] : type==="early" ? [30,60,90,120] : null, h = hoursOf(c,d);
  const ready = (!mins||n.min) && (!why||n.why) && (type==="late"||type==="early"||n.why==="Other" ? n.note.trim().length>2 : true);
  return `<div class="steps one"><section><div class="duty" style="${tint(c)}"><b>${esc(label(c))}</b><span>${esc(fDay(d))}</span><em>${hoursText(c,d)}</em></div>
   ${mins?`<h2>${type==="late"?T("How late?","كم بتتأخر؟"):T("How early?","قبل النهاية بكم؟")}</h2><div class="mins">${mins.map(m=>`<button type="button" data-act="nmin" data-v="${m}" aria-pressed="${n.min===m}"><b>${m<60?m:m/60}</b><small>${m<60?T("min","د"):T("h","س")}</small></button>`).join("")}</div>${n.min?`<p class="calc">${type==="late"?T(`You arrive around ${clock(h[0]+n.min)}`,`توصل حوالي ${clock(h[0]+n.min)}`):T(`You leave at ${clock(h[1]-n.min)}`,`تطلع الساعة ${clock(h[1]-n.min)}`)}</p>`:""}`:""}
   ${why?`<h2>${T("Why?","ليش؟")}</h2><div class="whys">${why.map(([e,a])=>`<button type="button" data-act="nwhy" data-v="${esc(e)}" aria-pressed="${n.why===e}">${T(e,a)}</button>`).join("")}</div>`:""}
   <label class="fld"><span>${type==="absent"&&n.why!=="Other"?T("Note (optional)","ملاحظة (اختياري)"):type==="late"?T("Reason","السبب"):T("Write the reason","اكتب السبب")}</span><textarea id="nnote" rows="3" maxlength="400" data-in="note">${esc(n.note)}</textarea></label>${btn("nsend",type==="early"?T("Ask for approval","أرسل للموافقة"):T("Tell the team","بلّغ الفريق"),{cls:"hot wide",dis:!ready})}</section></div>`; }

/* ================= MANAGE ================= */
const MAN = () => [["upload","up",T("Upload a roster","رفع الجدول"),T("From the monthly Excel file","من ملف الإكسل الشهري")],["shifts","clock",T("Shifts and times","المناوبات والأوقات"),T("Hours, colours, new shifts","الأوقات والألوان ومناوبات جديدة")],["leaves","palm",T("Leave types","أنواع الإجازات"),T("Names, short codes, colours","الأسماء والاختصارات والألوان")],["people","user",T("People and roles","الموظفون والأدوار"),T(`${S.users.length} people`,`${S.users.length} شخص`)],["reports","chart",T("Attendance report","تقرير الحضور"),T("Late, early leave, absent","تأخير، خروج مبكر، غياب")],["screen","tv",T("Office screen","شاشة المكتب"),T("Messages and timing","الرسائل والأوقات")],["log","log",T("Activity","السجل"),T("Who changed what","مين غيّر ويش")]];
function vManage(sub, arg){ if (!isManager()) return head(T("Manage","الإدارة"))+empty(T("Only the manager can open this.","هذي الصفحة للمدير فقط."));
  const f = {shifts:()=>codesPage("shifts"), leaves:()=>codesPage("leaves"), people:peoplePage, upload:uploadPage, reports:reportPage, screen:screenPage, log:logPage}[sub];
  const menu = `<nav class="mmenu" aria-label="${T("Manage","الإدارة")}">${MAN().map(([k,ic,a,b])=>`<a href="#/manage/${k}" ${k===sub?'aria-current="page"':""}><i>${I[ic]}</i><span><b>${a}</b><small>${b}</small></span>${I.go}</a>`).join("")}</nav>`;
  return f ? `<div class="man sub">${menu}<div class="mbody">${f()}</div></div>` : `<div class="man">${head(T("Manage","الإدارة"))}${menu}</div>`; }
function codesPage(k){ const sh = k==="shifts", list = sh ? allShifts().map(shiftOf) : S.settings[k], M = MAN().find(x=>x[0]===k), vis = list.filter(x=>!x.hidden), hid = list.filter(x=>x.hidden);
  const row = x => `<button type="button" class="crow${x.hidden?" hid":""}${sh&&isSub(x.code)?" kid":""}" data-act="codeedit" data-v="${k}|${esc(x.code)}">${chip(x.code,1)}<span><b>${sh&&isSub(x.code)?T(`${label(x.code)}, special time`,`${label(x.code)}، وقت خاص`):esc(AR?x.ar||x.name:x.name)}</b><small>${sh?hoursText(x.code)+(isSub(x.code)?`. ${T("Code in the Excel file","الرمز في الإكسل")}: ${esc(x.code)}`:""):esc(AR?x.name:x.ar||"")}</small>${sh&&x.times.some(t=>t.from>today())?`<small class="soon">${x.times.filter(t=>t.from>today()).map(t=>T(`From ${fShort(t.from)}: ${clock(t.a)} – ${clock(t.b)}`,`من ${fShort(t.from)}: ${clock(t.a)} – ${clock(t.b)}`)).join(", ")}</small>`:""}</span>${I.pen}</button>`;
  return head(M[2],"manage",btn("codenew",sh?T("New shift or time","مناوبة أو وقت جديد"):T("New leave","إجازة جديدة"),{cls:"hot",ic:"plus",v:k}))+`<div class="crows">${vis.map(row).join("")}</div>${hid.length?`<h2 class="dt s">${T("Hidden","مخفي")}</h2><div class="crows">${hid.map(row).join("")}</div>`:""}`; }
const ROLE = {manager:T("Manager","مدير"), lead:T("Team leader","تيم ليدر"), employee:T("Employee","موظف")};
function peoplePage(){ const q = norm(S.ui.pq), g = ["manager","lead","employee"].map(r=>[r,S.users.filter(u=>u.role===r && (!q||norm(u.name+" "+u.email).includes(q)))]);
  return head(T("People and roles","الموظفون والأدوار"),"manage",btn("usernew",T("Add a person","أضف شخص"),{cls:"hot",ic:"plus"}))+`<label class="fld srch"><span class="vis">${T("Search","بحث")}</span><input id="pq" type="search" data-in="pq" placeholder="${T("Search by name or email","ابحث بالاسم أو الإيميل")}" value="${esc(S.ui.pq||"")}"></label>${g.map(([r,a])=>a.length?`<h2 class="dt s">${ROLE[r]} <em>${a.length}</em></h2><div class="urows">${a.map(u=>`<button type="button" class="urow r-${r}" data-act="useredit" data-v="${esc(u.id)}">${person(u.name,esc(u.email))}${I.pen}</button>`).join("")}</div>`:"").join("")}`; }
const upMonths = x => { const [y,m] = ymOf(today()).split("-").map(Number), a = Array.from({length:31},(_,i)=>new Date(Date.UTC(y,m-1+i-18,1)).toISOString().slice(0,7)); return [...new Set([...a, x.hint, x.ym].filter(Boolean))].sort(); };
function uploadPage(){ const u = S.ui.up; return head(T("Upload a roster","رفع الجدول"),"manage")+`<p class="mut">${T("Use the same monthly Excel file. Each month in the file is saved on its own, and a new upload of a month replaces it.","استخدم نفس ملف الإكسل الشهري. كل شهر في الملف ينحفظ بروحه، ولو رفعت شهر مرة ثانية يحل محل القديم.")}</p>
   ${u ? `<div class="upv"><h2>${esc(u.file)}</h2>${u.items.map((x,i)=>{ const r = x.r, cur = x.ym && S.rosters[x.ym], n = x.ym ? daysIn(x.ym) : 31, dif = cur ? r.names.reduce((a,p)=>a+Array.from({length:n},(_,k)=>(r.data[p][k]||"")!==((cur.data[p]||{})[k+1]||"")).filter(Boolean).length,0) : 0, bad = [...new Set(r.names.flatMap(p=>r.data[p]).filter(c=>c && c!=="OFF" && !isWork(c) && !leaveOf(c)))], filled = Array.from({length:n},(_,k)=>r.names.some(p=>r.data[p][k])).filter(Boolean).length, twice = x.on && x.ym && u.items.some((y,j)=>j!==i && y.on && y.ym===x.ym);
      return `<div class="upm${x.on?"":" skip"}${x.on&&(!x.ym||twice)?" need":""}"><input type="checkbox" data-chg="upm" value="${i}" ${x.on?"checked":""} aria-label="${esc(r.sheet)}"><div><label class="upl"><span>${T("Month","الشهر")}</span><select id="upym${i}" data-chg="upym" data-i="${i}"><option value="" ${x.ym?"":"selected"} disabled>${T("Choose the month","اختر الشهر")}</option>${upMonths(x).map(m=>`<option value="${m}" ${m===x.ym?"selected":""}>${fMonth(m)}</option>`).join("")}</select></label>
      <small>${T("Sheet","شيت")} “${esc(r.sheet)}”, ${T(`${r.names.length} people`,`${r.names.length} شخص`)}${x.ym?`. ${!cur?T("New month","شهر جديد"):dif?T(`Replaces ${fMonth(x.ym)}, ${dif} days change`,`يحل محل ${fMonth(x.ym)}، ${dif} يوم يتغير`):T("Same as the saved one","مثل المحفوظ")}`:""}</small>
      ${!x.ym?`<small class="bad">${T(`The file doesn’t say which month it is. By the weekdays it could be ${fMonth(x.hint)}.`,`الملف ما فيه اسم الشهر. من أيام الأسبوع ممكن يكون ${fMonth(x.hint)}.`)}</small>`:""}${twice?`<small class="bad">${T("Another sheet has the same month. Change one of them.","فيه شيت ثاني بنفس الشهر. غيّر واحد منهم.")}</small>`:""}${x.ym&&x.ym===x.hint&&r.clash?`<small class="bad">${T("The weekday names in the file don’t match this month. Check it before saving.","أسماء الأيام في الملف ما تطابق هذا الشهر. شيّك قبل ما تحفظ.")}</small>`:""}${x.ym&&filled<n?`<small class="bad">${T(`Only ${filled} of ${n} days are filled. The rest will be empty.`,`فيه ${filled} يوم بس من ${n}. الباقي بيكون فاضي.`)}</small>`:""}${bad.length?`<small class="bad">${T("Unknown codes","رموز غير معروفة")}: ${esc(bad.join(", "))}. ${T("Add them in Shifts or Leave types.","أضفها في المناوبات أو الإجازات.")}</small>`:""}</div></div>`; }).join("")}<div class="row">${btn("upclear",T("Choose another file","اختر ملف ثاني"),{cls:"ghost"})}${btn("upsave",T("Save to the roster","احفظ في الجدول"),{cls:"hot",ic:"check",dis:!!upProblem(u)})}</div></div>`
     : `<label class="drop" id="drop"><input type="file" accept=".xlsx" data-chg="file">${I.up}<b>${T("Choose the Excel file","اختر ملف الإكسل")}</b><small>${T("or drop it here","أو اسحبه هنا")}</small></label><div class="ctr">${btn("upsite",T("Use the file that is already on the website","استخدم الملف الموجود في الموقع"),{cls:"ghost"})}</div>`}
   ${months().length?`<h2 class="dt s">${T("Saved months","الأشهر المحفوظة")}</h2><ul class="mlist">${months().slice().reverse().map(m=>`<li><b>${fMonth(m)}</b><span>${T(`${S.rosters[m].names.length} people`,`${S.rosters[m].names.length} شخص`)}</span><button type="button" class="icb" data-act="delmonth" data-v="${m}" aria-label="${T("Delete","حذف")} ${fMonth(m)}">${I.trash}</button></li>`).join("")}</ul>`:""}`; }
function reportPage(){ const ym = S.ui.rym || ymOf(today()); if (S.ui.repFor!==ym && S.live==="on"){ S.ui.repFor = ym; S.rep = null; reportOff && reportOff(); reportOff = DB.watch({col:"v2_attendance", where:[["ymd",">=",ym+"-01"],["ymd","<=",ym+"-31"]]}, a=>{ S.rep = a; paint(); }); }
  const a = S.rep || [], g = {}; a.forEach(x=>{ const p = g[x.name] ||= {n:x.name, L:0, Lm:0, E:0, Em:0, A:0, list:[]}; p.list.push(x); if (x.type==="Late"){ p.L++; p.Lm+=x.min; } else if (x.type==="Absent") p.A++; else { p.E++; p.Em+=x.min; } });
  const rows = Object.values(g).sort((x,y)=>y.list.length-x.list.length), sum = k => rows.reduce((t,r)=>t+r[k],0), ms = [...new Set([...months(),ym])].sort(), hm = m => m?dur(m*MIN):"";
  return head(T("Attendance report","تقرير الحضور"),"manage",rows.length?btn("repxls",T("Excel","إكسل"),{ic:"down"}):"")+`<div class="months">${ms.map(m=>`<button type="button" data-act="rmonth" data-v="${m}" aria-pressed="${m===ym}"><b>${fMon(m)}</b><small>${m.slice(0,4)}</small></button>`).join("")}</div>
   ${!S.rep?`<div class="load"><i></i></div>`:!rows.length?empty(T("No notices this month","ما فيه بلاغات هذا الشهر")):`<div class="tot"><div><b>${sum("L")}</b><span>${T("late","تأخير")}</span><small>${hm(sum("Lm"))}</small></div><div><b>${sum("E")}</b><span>${T("left early","خروج مبكر")}</span><small>${hm(sum("Em"))}</small></div><div><b>${sum("A")}</b><span>${T("absent","غياب")}</span></div></div><div class="rep">${rows.map(p=>`<details><summary>${person(p.n)}<span class="nums3"><i class="l">${p.L||"–"}</i><i class="e">${p.E||"–"}</i><i class="a">${p.A||"–"}</i></span></summary><ul>${p.list.sort(by(x=>x.ymd)).map(x=>`<li><b>${fShort(x.ymd)}</b>${chip(x.shift)}<span>${noticeText(x)}</span><small>${esc([reasonAr(x.reason),x.note].filter(Boolean).join(". "))}</small></li>`).join("")}</ul></details>`).join("")}</div>`}
   <h2 class="dt s">${T("Old records","السجلات القديمة")}</h2><p class="mut">${T("Delete a whole month of notices or answered requests.","حذف شهر كامل من البلاغات أو الطلبات المنتهية.")}</p><div class="row">${btn("purge",T(`Delete ${fMonth(ym)} notices`,`حذف بلاغات ${fMonth(ym)}`),{cls:"no sm",v:"att",dis:!a.length})}${btn("purge",T(`Delete ${fMonth(ym)} requests`,`حذف طلبات ${fMonth(ym)}`),{cls:"no sm",v:"req",dis:!S.requests.some(r=>r.ym===ym && !/^Waiting/.test(r.status))})}</div>`; }
const SCR = [["board","Main roster","الجدول الرئيسي",60,10,180],["msgs","Messages","الرسائل",10,5,120],["day24","24-hour dial","قرص 24 ساعة",15,5,120],["crew","Crew on shift","فريق المناوبة",15,5,120],["people","Each person’s month","شهر كل موظف",20,5,120],["week","The week ahead","الأسبوع القادم",20,5,120],["month","Team calendar","تقويم الفريق",15,5,120],["glance","Attendance today","الحضور اليوم",15,5,120],["prayer","Prayer times","أوقات الصلاة",15,5,120],["handover","Shift change","تسليم المناوبة",15,5,120]];
function screenPage(){ const s = S.screen||{messages:[],times:{}}, url = s.key ? new URL("tv.html?key="+s.key, location.href.split("#")[0].split("?")[0]).href : "";
  return head(T("Office screen","شاشة المكتب"),"manage",btn("msgnew",T("New message","رسالة جديدة"),{cls:"hot",ic:"plus"}))+`<h2 class="dt s">${T("Messages on the screen","الرسائل على الشاشة")}</h2>${(s.messages||[]).length?`<div class="crows">${s.messages.map(m=>`<button type="button" class="crow msg${m.urgent?" urg":""}" data-act="msgedit" data-v="${esc(m.id)}"><span><b>${esc(m.title||T("No title","بدون عنوان"))}${m.urgent?` <em>${T("Urgent","عاجل")}</em>`:""}</b><small>${esc(m.text)}</small></span>${I.pen}</button>`).join("")}</div>`:empty(T("No messages","ما فيه رسائل"),T("Write one and it shows on the TV within a minute.","اكتب رسالة وتطلع على التلفزيون خلال دقيقة."))}
   <h2 class="dt s">${T("How long each screen shows (seconds)","مدة كل شاشة (بالثواني)")}</h2><div class="times">${SCR.map(([k,e,a,d,lo,hi])=>`<label><span>${T(e,a)}</span><input type="number" inputmode="numeric" min="${lo}" max="${hi}" data-time="${k}" value="${(s.times||{})[k]||d}"></label>`).join("")}</div><div class="row">${btn("timesave",T("Save times","احفظ المدة"),{cls:"hot"})}</div>${url?`<h2 class="dt s">${T("Link for the TV","رابط التلفزيون")}</h2><p class="mut">${T("Open it once on the TV. Keep it private: it shows attendance.","افتحه مرة وحدة على التلفزيون. لا تشاركه: فيه بيانات الحضور.")}</p><div class="row"><code class="url">${esc(url)}</code>${btn("copyurl",T("Copy","نسخ"),{v:url,cls:"sm"})}</div>`:""}`; }
const logPage = () => head(T("Activity","السجل"),"manage")+(S.log.length?`<ul class="logl">${S.log.map(l=>`<li><b>${esc(l.by)}</b><span dir="ltr">${esc(l.text)}</span><small>${ago(l.at)}</small></li>`).join("")}</ul>`:empty(T("No changes yet","ما فيه تغييرات للحين")));

/* ================= ME ================= */
function vMe(){ const p = pushState(), th = ls.get("r2-theme")||"dark";
  return `<div class="mep">${head(T("You","حسابك"))}<section class="idc">${S.user?`<i class="av xl">${esc(initials(S.user.name))}</i><div><b>${esc(S.user.name)}</b><span>${ROLE[S.role]||""}</span><small>${esc(S.user.email)}</small></div>`:`<div><b>${T("Visitor","زائر")}</b><span>${T("You can see the roster only.","تقدر تشوف الجدول فقط.")}</span></div>`}</section>
   <section class="sets"><div><span>${T("Language","اللغة")}</span>${seg("lang",LANG,[["en","English"],["ar","العربية"]],"Language")}</div><div><span>${T("Look","المظهر")}</span>${seg("theme",th,[["dark",T("Dark","داكن")],["light",T("Light","فاتح")],["auto",T("Auto","تلقائي")]],"Theme")}</div>
   ${isStaff()?`<div><span>${T("Notifications","الإشعارات")}<small>${p==="granted"?T("On for this phone","شغّالة على هذا الجهاز"):p==="denied"?T("Blocked. Allow them in the phone settings for this app.","محظورة. اسمح لها من إعدادات الجوال لهذا التطبيق."):p==="install"?T("First add the app to your home screen: Share, then Add to Home Screen.","أول شي أضف التطبيق للشاشة الرئيسية: مشاركة، وبعدها إضافة للشاشة الرئيسية."):p==="none"?T("This browser doesn’t support them.","هذا المتصفح ما يدعمها."):T("Know about requests right away","تعرف عن الطلبات أول بأول")}</small></span>${p==="default"?btn("push",T("Turn on","تشغيل"),{cls:"hot sm",ic:"bell"}):""}</div>`:""}
   <div><span>${T("Clock screen","شاشة الساعة")}<small>${T("Or turn your phone sideways on the Today page","أو لف جوالك بالعرض في صفحة اليوم")}</small></span>${btn("standby",T("Open","فتح"),{cls:"sm",ic:"phone"})}</div><div><span>${T("Opening animation","حركة البداية")}</span>${btn("splash",T("Play","تشغيل"),{cls:"sm"})}</div></section>
   <div class="ctr">${S.user?btn("signout",T("Sign out","تسجيل الخروج"),{cls:"no",ic:"out"}):btn("signin",T("Sign in","تسجيل الدخول"),{cls:"hot"})}</div></div>`; }

/* ================= SHELL AND ROUTES ================= */
const route = () => { const p = location.hash.replace(/^#\/?/,"").split("/").map(decodeURIComponent); return [p[0]||"today", p[1]||"", p[2]||""]; };
const go = h => { if (location.hash==="#/"+h) paint(); else location.hash = "#/"+h; };
function nav(cur){ const n = waiting().length, it = (k,ic,t,b) => `<a href="#/${k}" ${cur===k?'aria-current="page"':""}>${I[ic]}<span>${t}</span>${b?`<em>${b>99?"99+":b}</em>`:""}</a>`;
  return it("today","today",T("Today","اليوم"))+it("roster","roster",T("Roster","الجدول"))+(S.user?it("requests","requests",T("Requests","الطلبات"),n):"")+(isManager()?it("manage","manage",T("Manage","الإدارة")):"")+it("me","user",T("You","حسابك")); }
let painting = 0, lastKey = "", lastHTML = "", lastNav = "";
function paint(){ if (!painting) painting = requestAnimationFrame(()=>{ painting = 0; draw(); }); }
function draw(){
  if (!S.user && !visitor()){ gate(); return; } $("#gate").hidden = true; $("#app").hidden = false;
  const [a,b,c] = route(), tab = a==="new" ? "requests" : a, key = [a,b,c].join("/"), v = $("#view"), fresh = key!==lastKey, now = liveBlocks()[0];
  document.documentElement.style.setProperty("--now", now ? meta(now.code).color : "#6A6EF0");
  const nv = nav(tab); if (nv!==lastNav){ $("#nav").innerHTML = nv; lastNav = nv; } sideInfo(); document.documentElement.style.setProperty("--nowi", now ? inkOn(meta(now.code).color) : "#FFFFFF");
  const bar = S.noAccess ? T("Your email isn’t on the team list. Ask the manager to add you.","إيميلك مو في قائمة الفريق. اطلب من المدير يضيفك.") : DEMO ? T("Demo. Nothing you do here is saved.","نسخة تجربة. أي شي تسويه هنا ما ينحفظ.") : S.live==="blocked" ? T("No live connection. You’re seeing the last copy.","ما فيه اتصال مباشر. تشوف آخر نسخة.") : ""; $("#bar").textContent = bar; $("#bar").hidden = !bar;
  const html = ({today:vToday, roster:()=>vRoster(b), requests:()=>vRequests(b), new:()=>vNew(b), manage:()=>vManage(b,c), me:vMe}[a] || vToday)();
  if (!fresh && html===lastHTML) return;
  const put = () => { const keep = fresh ? [] : $$(".gridw,.strip,.months",v).map(e=>[e.className.split(" ")[0], e.scrollLeft, e.scrollTop]), ae = document.activeElement, id = !fresh && ae && v.contains(ae) ? ae.id || (ae.dataset.act ? `[data-act="${ae.dataset.act}"][data-v="${CSS.escape(ae.dataset.v||"")}"]` : "") : "", sel = ae && ae.selectionStart;
    v.innerHTML = html; lastKey = key; lastHTML = html; v.dataset.page = a;
    keep.forEach(([c,x,y])=>{ const e = $("."+c,v); if (e){ e.scrollLeft = x; e.scrollTop = y; } });
    if (id){ const e = id[0]==="[" ? $(id,v) : document.getElementById(id); if (e){ e.focus({preventScroll:true}); try{ if (sel!=null) e.setSelectionRange(sel,sel); }catch(x){} } }
    if (fresh){ scrollTo(0,0); center(); } };
  if (fresh && lastKey && document.startViewTransition && !document.hidden && !reduced()) { const t = document.startViewTransition(put); [t.ready,t.finished].forEach(p=>p.catch(()=>{})); } else put();
}
function sideInfo(){ const e = $("#side2"), w = wall(), h = `<b>${clock((w-dayMs(ymdOf(w)))/MIN)}</b><span>${esc(fShort(ymdOf(w)))}</span><a href="#/me">${S.user?`<i class="av">${esc(initials(S.user.name))}</i><span><strong>${esc(S.user.name)}</strong><small>${ROLE[S.role]||""}</small></span>`:`<i class="av">${I.user}</i><span><strong>${T("Visitor","زائر")}</strong></span>`}</a>`; if (e._h!==h){ e.innerHTML = h; e._h = h; } }
const reduced = () => matchMedia("(prefers-reduced-motion: reduce)").matches;
function center(){ const g = $(".gridw"); if (g){ const t = $("thead th.now",g); if (t) g.scrollLeft += t.getBoundingClientRect().left - g.getBoundingClientRect().left - g.clientWidth/2; } $$(".strip,.months").forEach(s=>{ const e = $('[aria-pressed="true"]',s); if (e) s.scrollLeft += e.getBoundingClientRect().left - s.getBoundingClientRect().left - s.clientWidth/2 + 20; }); }
addEventListener("hashchange", ()=>{ closeSheet(); if (route()[0]!=="new") S.ui.nw = null; S.ui.more = 0; paint(); });

/* ================= SHEET (dialog), TOAST ================= */
let sheetBack = null, toastT = 0;
function sheet(html, onSubmit){ closeSheet(); sheetBack = document.activeElement; const s = $("#sheet"); s.innerHTML = `<form class="sbox" role="dialog" aria-modal="true"><button type="button" class="icb sx" data-act="closesheet" aria-label="${T("Close","إغلاق")}">${I.x}</button>${html}</form>`; s.hidden = false; document.body.classList.add("lock");
  $("form",s).onsubmit = async e => { e.preventDefault(); const b = $('[type="submit"]',s); if (b && b.disabled) return; if (b) b.disabled = true; try{ await onSubmit?.(Object.fromEntries(new FormData(e.target)), e.target); }catch(x){ console.warn(x); toast(nice(x),1); } if (b && b.isConnected) b.disabled = false; };
  const f = $("[autofocus]",s) || $(".sbox",s); if (f.matches(".sbox")) f.tabIndex = -1; f.focus({preventScroll:true}); return s; }
function closeSheet(){ const s = $("#sheet"); if (s.hidden) return; s.hidden = true; s.innerHTML = ""; document.body.classList.remove("lock"); sheetBack?.isConnected && sheetBack.focus({preventScroll:true}); }
const ask = (title, text, ok, o={}) => new Promise(res=>{ let done = false; sheet(`<h2>${title}</h2>${text?`<p>${text}</p>`:""}${o.input?`<label class="fld"><span>${o.input}</span><textarea name="why" rows="3" maxlength="400" ${o.need?"required minlength=3":""} autofocus></textarea></label>`:""}<div class="row end"><button type="button" class="btn ghost" data-act="closesheet"><span>${T("Keep as it is","خلّه مثل ما هو")}</span></button><button type="submit" class="btn ${o.cls||"hot"}"><span>${ok}</span></button></div>`, d=>{ done = true; closeSheet(); res(d.why||true); }); const mo = new MutationObserver(()=>{ if ($("#sheet").hidden){ mo.disconnect(); setTimeout(()=>!done && res(false)); } }); mo.observe($("#sheet"),{attributes:true}); });
function toast(t, bad){ const e = $("#toast"); e.textContent = t; e.className = "toast show"+(bad?" bad":""); clearTimeout(toastT); toastT = setTimeout(()=>e.className="toast", 4200); }
const run = async (f, ok) => { try{ const r = await f(); if (ok) toast(ok); return r===undefined ? true : r; }catch(e){ console.warn(e); toast(nice(e),1); return false; } };

/* ================= THE SENDING MOMENT: the day ring turns, then closes into a check ================= */
async function moment(job, wait, done){
  const el = $("#fx"), cols = S.settings.shifts.filter(x=>x.fixed).map(x=>x.color), C = 2*Math.PI*84; el.hidden = false; el.className = "fx go"; document.body.classList.add("lock");
  el.innerHTML = `<div class="fxin" role="status"><svg viewBox="0 0 240 240"><g class="spinr">${cols.map((c,i)=>`<circle cx="120" cy="120" r="84" style="stroke:${c};stroke-dasharray:${C*.26} ${C};stroke-dashoffset:${-C*i/3}"/>`).join("")}</g><circle class="full" cx="120" cy="120" r="84" pathLength="1"/><path class="tick" d="m84 124 25 25 50-56" pathLength="1"/><g class="rays">${Array.from({length:24},(_,i)=>`<path d="M120 14v${i%2?-10:-18}" transform="rotate(${i*15} 120 120)" style="stroke:${cols[i%3]}"/>`).join("")}</g></svg><h2>${wait}</h2><p></p><div class="fxa"></div></div>`;
  const t0 = performance.now(), shut = () => { el.hidden = true; el.innerHTML = ""; document.body.classList.remove("lock"); };
  try{ const r = await job(); await new Promise(x=>setTimeout(x, Math.max(0, 900-(performance.now()-t0)))); const d = done(r); el.className = "fx ok"; navigator.vibrate?.([12,60,22]); $("h2",el).textContent = d.title; $("p",el).textContent = d.text||"";
    $(".fxa",el).innerHTML = (d.wa||[]).map(x=>`<a class="btn" target="_blank" rel="noopener" href="${esc(x.href)}">${I.wa}<span>${esc(x.label)}</span></a>`).join("")+`<button type="button" class="btn hot" autofocus><span>${T("Done","تم")}</span></button>`; const b = $("button",el); b.onclick = ()=>{ shut(); d.then && go(d.then); }; b.focus(); return r;
  }catch(e){ console.warn(e); shut(); toast(nice(e),1); return false; } }

/* ---------- WhatsApp texts ---------- */
const wa = (text, phone="") => { let p = String(phone).replace(/\D/g,"").replace(/^00/,""); if (p.length===8) p = "968"+p; return `https://wa.me/${p}?text=${encodeURIComponent(text)}`; };
const appLink = h => location.href.split(/[?#]/)[0]+"#/"+h;
const bosses = (text, lab) => (S.team.length ? S.team : [{name:T("the manager","المدير"), phone:""}]).slice(0,3).map(m=>({label:`${lab} ${firstName(m.name)}`, href:wa(text, m.phone)}));
function reqText(r){ const L = r.type==="Early" ? [`${fDay(rYmd(r,r.days[0].d))}: ${noticeText({type:"Early leave",shift:r.days[0].a,ymd:rYmd(r,r.days[0].d),min:r.x.min})}`] : r.days.map(x=>`${fShort(rYmd(r,x.d))}: ${r.type==="Swap"?`${firstName(r.requester)} ${codeText(x.a,rYmd(r,x.d))} → ${codeText(x.b,rYmd(r,x.d))}, ${firstName(r.colleague)} ${codeText(x.b,rYmd(r,x.d))} → ${codeText(x.a,rYmd(r,x.d))}`:`${codeText(x.a,rYmd(r,x.d))} → ${codeText(x.b,rYmd(r,x.d))}`}`); return `*${kind(r)}*\n${r.requester}\n\n${L.join("\n")}${r.note?`\n\n${r.note}`:""}\n\n${appLink("requests/"+r.id)}`; }
const noticeMsg = a => `*${label(a.shift)}, ${fDay(a.ymd)}*\n${a.name}: ${noticeText(a)}\n${[reasonAr(a.reason),a.note].filter(Boolean).join("\n")}`;

/* ================= WHAT BUTTONS DO ================= */
const A = {
  go:v=>go(v), closesheet:closeSheet, signin:()=>{ ls.set("r2-visitor",null); G.step = "email"; S.ui.gate = true; gate(); }, signout:async()=>{ if (await ask(T("Sign out of this phone?","تسجيل الخروج من هذا الجهاز؟"),"",T("Sign out","تسجيل الخروج"),{cls:"no"})) signOut(); },
  lang:v=>{ if (v!==LANG){ ls.set("roster-lang",v); location.reload(); } }, theme:v=>{ ls.set("r2-theme",v); applyTheme(); paint(); }, splash:()=>splash(true), standby:()=>standby(true),
  push:async()=>{ const p = await Notification.requestPermission(); if (p==="granted") toast(await pushSync() ? T("Notifications are on.","الإشعارات شغّالة.") : T("Couldn’t turn them on. Open the app again and retry.","ما تفعّلت. افتح التطبيق مرة ثانية وجرّب.")); paint(); },
  pickshift:v=>{ S.ui.shift = v; paint(); }, month:v=>{ if (Object.keys(S.ui.chg||{}).length){ toast(T("Save or discard your changes first.","احفظ تعديلاتك أو تجاهلها أول."),1); return; } S.ui.ym = v; S.ui.day = ""; paint(); setTimeout(center,40); }, rview:v=>{ S.ui.rview = v; if (route()[1]) go("roster"); paint(); setTimeout(center,40); },
  stepday:v=>{ const r = S.rosters[ymOf(v)]; if (!r) return toast(T("That month isn’t in the roster.","هذا الشهر مو موجود في الجدول."),1); S.ui.ym = ymOf(v); S.ui.day = v; S.ui.rview = "day"; paint(); setTimeout(center,40); },
  day:v=>{ if (route()[0]==="roster" && S.ui.rview==="day" && !S.ui.edit){ S.ui.day = v; paint(); return; } daySheet(v); },
  who:n=>{ const t = today(), a = S.att.filter(x=>norm(x.name)===norm(n) && x.ymd>=addDays(t,-1)), c = codeOn(nameIn(rosterOf(t),n),t); sheet(`<div class="wh">${person(n, esc(label(c))+(isWork(c)?`, ${hoursText(c,t)}`:""))}</div>${a.map(x=>`<div class="note1 ${x.type==="Absent"?"out":"warn"}"><b>${noticeText(x)}</b><span>${fShort(x.ymd)}</span><p>${esc([reasonAr(x.reason),x.note].filter(Boolean).join(". "))}</p>${isManager()?btn("delatt",T("Delete this notice","حذف هذا البلاغ"),{cls:"no sm",v:x.id}):""}</div>`).join("")}${weekRail(n,t)}<div class="row end">${btn("full",T("Full month","الشهر كامل"),{v:n})}</div>`); },
  full:n=>{ closeSheet(); S.ui.who = n; S.ui.rview = "person"; go("roster"); paint(); },
  delatt:async id=>{ closeSheet(); if (await ask(T("Delete this notice?","حذف هذا البلاغ؟"),T("It also goes from the report.","بينحذف من التقرير بعد."),T("Delete","حذف"),{cls:"no"})) run(()=>DB.batch([["del","v2_attendance",id], logOp("Deleted a notice: "+id)]), T("Deleted.","انحذف.")); },
  rtab:v=>{ S.ui.rtab = v; S.ui.more = 0; paint(); }, more:()=>{ S.ui.more = (S.ui.more||40)+40; paint(); },
  accept:id=>act(id,"accept"), decline:id=>act(id,"decline"), approve:id=>act(id,"approve"), reject:id=>act(id,"reject"), cancel:id=>act(id,"cancel"), undo:id=>act(id,"undo"),
  // new request
  nday:v=>{ const n = N(), d = +v, i = n.days.indexOf(d), sw = n.type==="swap"; if (sw) i<0 ? n.days.push(d) : n.days.splice(i,1); else if (i>=0 && n.to[d]===n.code){ n.days.splice(i,1); delete n.to[d]; } else { if (i<0) n.days.push(d); n.to[d] = n.code; } n.days.sort((a,b)=>a-b); paint(); },
  ncode:v=>{ N().code = v; paint(); }, nmonth:v=>{ Object.assign(N(),{ym:v,days:[],to:{},mate:""}); paint(); }, nmate:v=>{ N().mate = v; paint(); }, nmin:v=>{ N().min = +v; paint(); }, nwhy:v=>{ N().why = v; paint(); }, nsend:sendNew,
  // roster editing
  edit:()=>{ if (S.ui.edit && Object.keys(S.ui.chg||{}).length){ toast(T("Save or discard your changes first.","احفظ تعديلاتك أو تجاهلها أول."),1); return; } S.ui.edit = !S.ui.edit; S.ui.chg = {}; paint(); setTimeout(center,40); },
  brush:v=>{ S.ui.brush = v; paint(); }, cell:v=>{ const c = S.ui.chg ||= {}, [n,d] = v.split("|"), old = (S.rosters[curMonth()].data[n]||{})[d]||"", b = S.ui.brush ?? "M", cur = v in c ? c[v] : old; if (cur===b) delete c[v]; else if (b===old) delete c[v]; else c[v] = b; paint(); },
  discard:()=>{ S.ui.chg = {}; paint(); }, savecells:async()=>{ const ym = curMonth(), c = S.ui.chg, list = Object.entries(c).map(([k,to])=>{ const [name,d] = k.split("|"); return {name, d:+d, to, from:(S.rosters[ym].data[name]||{})[d]||""}; }); if (await run(()=>saveCells(ym,list), T("Saved. Everyone sees it now.","انحفظ. الكل يشوفه الحين."))){ S.ui.chg = {}; paint(); } },
  addperson:()=>{ const ym = curMonth(); sheet(`<h2>${T(`Add a person to ${fMonth(ym)}`,`أضف شخص إلى ${fMonth(ym)}`)}</h2><label class="fld"><span>${T("Full name, as in the team list","الاسم الكامل مثل قائمة الموظفين")}</span><input name="name" required minlength="3" autofocus></label><label class="fld"><span>${T("Usual shift","المناوبة المعتادة")}</span><select name="code">${allShifts().filter(c=>!shiftOf(c).hidden).map(c=>`<option value="${c}">${esc(fullLabel(c))}</option>`).join("")}</select></label>${offDays([5,6])}<div class="row end"><button type="submit" class="btn hot"><span>${T("Add","أضف")}</span></button></div>`, async(d,f)=>{ await savePerson(ym, d.name.replace(/\s+/g," ").trim(), "add", {code:d.code, off:$$('[name="off"]:checked',f).map(x=>+x.value)}); closeSheet(); toast(T("Added.","انضاف.")); }); },
  person:n=>{ const ym = curMonth(), r = S.rosters[ym], off = DOWN.map((d,i)=>new RegExp("\\b"+d,"i").test(r.weekly[n]||"")?i:-1).filter(i=>i>=0); sheet(`<h2>${esc(n)}</h2><p>${fMonth(ym)}</p>${offDays(off)}<label class="fld"><span>${T("Remove from the roster","إزالة من الجدول")}</span><select name="rm"><option value="">${T("No, keep","لا، يبقى")}</option><option value="1">${T("The whole month","الشهر كامل")}</option>${Array.from({length:daysIn(ym)-1},(_,i)=>`<option value="${i+2}">${T("From","من")} ${fShort(`${ym}-${pad(i+2)}`)}</option>`).join("")}</select></label><div class="row end"><button type="submit" class="btn hot"><span>${T("Save","حفظ")}</span></button></div>`, async(d,f)=>{ if (d.rm) await savePerson(ym,n,"remove",+d.rm); else await savePerson(ym,n,"weekly",$$('[name="off"]:checked',f).map(x=>DOWN[x.value]).join(" / ")); closeSheet(); toast(T("Saved.","انحفظ.")); }); },
  download:()=>{ const ym = curMonth(), n = daysIn(ym); sheet(`<h2>${T("Download the roster","تنزيل الجدول")}</h2><div class="dl"><label><input type="radio" name="what" value="month" checked><span><b>${fMonth(ym)}</b><small>${T("Excel, one sheet","إكسل، شيت واحد")}</small></span></label><label><input type="radio" name="what" value="all"><span><b>${T("All months","كل الأشهر")}</b><small>${T("Excel, each month on its own sheet","إكسل، كل شهر في شيت")}</small></span></label><label><input type="radio" name="what" value="png"><span><b>${T("Picture","صورة")}</b><small>${T("To share on WhatsApp","للمشاركة في الواتساب")}</small></span></label></div><div class="two2"><label class="fld"><span>${T("From day","من يوم")}</span><input type="number" name="a" min="1" max="${n}" value="1" required></label><label class="fld"><span>${T("To day","إلى يوم")}</span><input type="number" name="b" min="1" max="${n}" value="${n}" required></label></div><div class="row end"><button type="submit" class="btn hot">${I.down}<span>${T("Download","تنزيل")}</span></button></div>`, async d=>{ const a = Math.min(+d.a,+d.b), b = Math.max(+d.a,+d.b); if (d.what==="png") return teamPng(ym,a,b); await excel(d.what==="all" ? months().map(m=>[m,1,daysIn(m)]) : [[ym,a,b]]); closeSheet(); }); },
  ics:n=>ics(n), wall:n=>run(()=>wallpaper(n, curMonth())),
  // manage
  codenew:k=>codeSheet(k,null), codeedit:v=>{ const i = v.indexOf("|"); codeSheet(v.slice(0,i), v.slice(i+1)); }, usernew:()=>userSheet(null), useredit:id=>userSheet(S.users.find(u=>u.id===id)),
  upclear:()=>{ S.ui.up = null; paint(); }, upsave:async()=>{ const u = S.ui.up, pick = u.items.filter(x=>x.on); if (upProblem(u)) return; const m = Object.fromEntries(pick.map(x=>[x.ym, upRoster(x)])), ks = Object.keys(m).sort(); const r = await moment(()=>saveMonths(m,u.file), T("Saving the roster","نحفظ الجدول"), ()=>({title:T("Saved","انحفظ"), text:`${ks.map(fMonth).join(T(", ","، "))}. ${T("Everyone sees it now.","الكل يشوفه الحين.")}`, then:"roster"})); if (r!==false){ S.ui.up = null; S.ui.ym = ks.includes(ymOf(today())) ? ymOf(today()) : ks[ks.length-1]; S.ui.rview = ""; S.ui.day = ""; paint(); } },
  upsite:()=>run(async()=>{ const path = TRIAL ? "../roster.xlsx" : "roster.xlsx", r = await fetch(path+"?t="+Date.now()); if (!r.ok) throw fail("The file wasn’t found on the website.","الملف مو موجود في الموقع."); await readFile(await r.arrayBuffer(), "roster.xlsx"); }),
  delmonth:async m=>{ if (await ask(T(`Delete ${fMonth(m)}?`,`حذف ${fMonth(m)}؟`),T("The whole month goes from the app for everyone. Download it first if you need a copy.","الشهر كامل بينحذف من التطبيق للكل. نزّله أول لو تحتاج نسخة."),T("Delete","حذف"),{cls:"no"})) { if (await run(()=>deleteMonth(m),T(`${fMonth(m)} was deleted.`,`انحذف ${fMonth(m)}.`))){ delete S.rosters[m]; if (S.ui.ym===m) S.ui.ym = ""; S.ui.day = ""; saveCache(); paint(); } } },
  rmonth:v=>{ S.ui.rym = v; paint(); }, repxls:()=>run(reportXls), purge:async k=>{ const ym = S.ui.rym||ymOf(today()), ids = k==="att" ? (S.rep||[]).map(x=>x.id) : S.requests.filter(r=>r.ym===ym && !/^Waiting/.test(r.status)).map(r=>r.id); if (await ask(T(`Delete ${ids.length} records?`,`حذف ${ids.length} سجل؟`),T("This can’t be undone.","ما يمكن التراجع عنه."),T("Delete","حذف"),{cls:"no"})) run(()=>purge(k==="att"?"v2_attendance":"v2_requests",ids),T("Deleted.","انحذف.")); },
  msgnew:()=>msgSheet(null), msgedit:id=>msgSheet(S.screen.messages.find(m=>m.id===id)), timesave:()=>{ const t = {}; for (const i of $$("[data-time]")){ if (!i.checkValidity() || !i.value){ i.focus(); toast(T(`Use ${i.min} to ${i.max} seconds.`,`من ${i.min} إلى ${i.max} ثانية.`),1); return; } t[i.dataset.time] = +i.value; } run(()=>saveScreen({times:t}),T("Saved. The TV uses it within a minute.","انحفظ. التلفزيون يستخدمه خلال دقيقة.")); },
  copyurl:async v=>{ try{ await navigator.clipboard.writeText(v); toast(T("Copied.","انتسخ.")); }catch(e){ toast(T("Press and hold the link to copy it.","اضغط مطوّل على الرابط لنسخه."),1); } },
  gate:v=>{ G.step = v; G.err = ""; gate(); }, resend:()=>sendCode()
};
const upRoster = x => { const [y,m] = x.ym.split("-").map(Number), n = daysIn(x.ym); return {year:y, month:m-1, names:x.r.names, weekly:x.r.weekly, data:Object.fromEntries(x.r.names.map(p=>[p, Array.from({length:n},(_,i)=>x.r.data[p][i]||"")]))}; };
const upProblem = u => { const on = u.items.filter(x=>x.on); return !on.length ? "none" : on.some(x=>!x.ym) ? "month" : new Set(on.map(x=>x.ym)).size<on.length ? "twice" : ""; };
const offDays = on => `<fieldset class="offs"><legend>${T("Weekly off","الإجازة الأسبوعية")}</legend>${DOWN.map((d,i)=>`<label><input type="checkbox" name="off" value="${i}" ${on.includes(i)?"checked":""}><span>${fmt(addDays("2026-11-01",i),{weekday:"short"})}</span></label>`).join("")}</fieldset>`;
function daySheet(d){ const bl = dayBlocks(d); sheet(`<h2>${esc(fDay(d))}</h2><div class="dsp">${bl.length?panels(bl):empty(T("No shifts on this day.","ما فيه مناوبات في هذا اليوم."))}${awayLists(d)}</div>`); }
async function act(id, a){ const r = S.requests.find(x=>x.id===id); if (!r) return; let why = ""; const Q = {
    decline:[T("Decline this swap?","ترفض هذا التبديل؟"),T("Decline","أرفض"),"no",T("Tell your colleague why","قول لزميلك ليش"),1], reject:[T("Reject this request?","ترفض هذا الطلب؟"),T("Reject","رفض"),"no",T("Reason","السبب"),1], cancel:[T("Cancel your request?","تلغي طلبك؟"),T("Cancel request","إلغاء الطلب"),"no","",0], undo:[T("Undo this approval?","تلغي هذه الموافقة؟"),T("Undo approval","إلغاء الموافقة"),"no",T("Reason","السبب"),1]}[a];
  if (Q){ why = await ask(Q[0], a==="undo"&&r.type!=="Early"?T("The roster goes back to how it was.","الجدول يرجع مثل ما كان."):"", Q[1], {cls:Q[2], input:Q[3], need:Q[4]}); if (!why) return; if (why===true) why = ""; }
  const W = {accept:T("Sending your answer","نرسل ردك"),approve:T("Updating the roster","نحدّث الجدول")}[a] || T("Sending","نرسل");
  moment(()=>answerRequest(id,a,why), W, s=>({title:{accept:T("You accepted the swap","وافقت على التبديل"),approve:T("Approved","تمت الموافقة"),decline:T("Declined","انرفض"),reject:T("Rejected","انرفض"),cancel:T("Cancelled","انلغى"),undo:T("Approval undone","انلغت الموافقة")}[a], text:a==="accept"?T("It’s now waiting for approval.","الحين ينتظر الموافقة."):a==="approve"?(r.type==="Early"?T(`${firstName(r.requester)} can leave early.`,`${firstName(r.requester)} يقدر يطلع مبكر.`):T("The roster is already updated for everyone.","الجدول تحدّث عند الكل.")):""})); }
async function sendNew(){ const n = N(), type = n.type, d = dutyDay(); n.note = ($("#nnote")?.value||"").trim(); const sent = T("Sending","نرسل");
  if (type==="swap" || type==="change"){ const r = S.rosters[n.ym], me = nameIn(r,S.user.name), sw = type==="swap", days = n.days.map(x=>({d:x, a:(r.data[me]||{})[x]||"", b:sw?(r.data[n.mate]||{})[x]||"":n.to[x]})).filter(x=>x.a!==x.b);
    return moment(()=>sendRequest({type:sw?"Swap":"Change", ym:n.ym, days, colleague:sw?n.mate:"", note:n.note}), sent, q=>({title:T("Sent","انرسل"), text:sw?T(`${firstName(n.mate)} answers first, then it goes for approval.`,`${firstName(n.mate)} يرد أول، وبعدها يروح للموافقة.`):T("You get a notification when it’s answered.","بيوصلك إشعار أول ما يردون."), wa:sw?[{label:T(`Tell ${firstName(n.mate)}`,`خبّر ${firstName(n.mate)}`),href:wa(reqText(q))}]:bosses(reqText(q),T("Tell","خبّر")), then:"requests"})); }
  const c = codeOn(myName(d),d);
  if (type==="early") return moment(()=>sendRequest({type:"Early", ym:ymOf(d), days:[{d:dOf(d),a:c,b:c}], note:n.note, x:{min:n.min, reason:n.why, leave:clock(hoursOf(c,d)[1]-n.min)}}), sent, q=>({title:T("Sent for approval","انرسل للموافقة"), text:T("Stay until it’s approved.","انتظر لين تجي الموافقة."), wa:bosses(reqText(q),T("Tell","خبّر")), then:"requests"}));
  return moment(()=>sendNotice({type:type==="late"?"Late":"Absent", ymd:d, shift:c, min:type==="late"?n.min:0, reason:type==="late"?"":n.why, note:n.note}), sent, a=>({title:T("The team knows","الفريق صار يعرف"), text:type==="late"?T("Drive safely.","سوق على مهلك."):T("Take care.","ما تشوف شر."), wa:[{label:T("Share to the group","شارك في المجموعة"),href:wa(noticeMsg(a))}], then:"today"})); }

/* ---------- manager sheets ---------- */
const freeColour = () => { const used = new Set([...S.settings.shifts,...S.settings.leaves].map(x=>x.color.toUpperCase())); return ["#12A5C9","#B7C43A","#E5508A","#00A36C","#9C6BFF","#FF9F7A","#7A8B2B","#3F6FE0","#C77DFF","#B08968"].find(c=>!used.has(c)) || "#"+Math.floor(Math.random()*0xFFFFFF).toString(16).padStart(6,"0").toUpperCase(); };
function codeSheet(k, code){ const sh = k==="shifts", old = code && S.settings[k].find(x=>x.code===code), col = old ? old.color : freeColour(), h = old && sh ? hoursOf(code,today()) : [420,900], tv = m => `${pad(Math.floor(m%1440/60))}:${pad(m%60)}`, used = old && Object.values(S.rosters).some(r=>r.names.some(n=>Object.values(r.data[n]||{}).includes(code)));
  const kid = sh && old && isSub(code); sheet(`<h2>${old?esc(kid?fullLabel(code):AR?old.ar||old.name:old.name):sh?T("New shift or time","مناوبة أو وقت جديد"):T("New leave type","إجازة جديدة")}</h2><div class="prev"><span class="code big" id="pv" style="--c:${col};--ci:${inkOn(col)}">${esc(code||"?")}</span></div>
   <div class="two2"><label class="fld"><span>${T("Name in English","الاسم بالإنجليزي")}</span><input name="name" dir="ltr" required minlength="2" maxlength="40" value="${esc(old?old.name:"")}" ${old?"":"autofocus"}></label><label class="fld"><span>${T("Name in Arabic","الاسم بالعربي")}</span><input name="ar" dir="rtl" maxlength="40" value="${esc(old?old.ar||"":"")}"></label></div>
   <div class="two2"><label class="fld"><span>${T("Short code","الاختصار")}</span><input name="code" dir="ltr" required maxlength="6" pattern="[A-Za-z][A-Za-z0-9\\/]*" value="${esc(code||"")}" ${old?"readonly":""}></label><label class="fld"><span>${T("Colour","اللون")}</span><input type="color" name="color" value="${col}"></label></div>
   ${sh&&!(old&&old.fixed)?`<label class="fld"><span>${T("Part of","تابعة لـ")}</span><select name="parent"><option value="">${T("A shift of its own","مناوبة مستقلة")}</option>${shiftCodes().filter(c=>c!==code).map(c=>`<option value="${c}" ${(old?baseOf(code)===c:false)?"selected":""}>${T(`${label(c)}, with a special time`,`${label(c)}، بوقت خاص`)}</option>`).join("")}</select><small>${T("With a special time it shows inside the main shift, with the same colour.","لو بوقت خاص، تطلع داخل المناوبة الرئيسية وبنفس لونها.")}</small></label>`:""}${sh?`<div class="two2"><label class="fld"><span>${T("Starts","تبدأ")}</span><input type="time" name="a" required value="${tv(h[0])}"></label><label class="fld"><span>${T("Ends","تنتهي")}</span><input type="time" name="b" required value="${tv(h[1])}"></label></div>${old?`<label class="fld"><span>${T("New times start from","الوقت الجديد يبدأ من")}</span><input type="date" name="from" value="${today()}"><small>${T("Days before this keep the old times.","الأيام اللي قبله تبقى على الوقت القديم.")}</small></label>`:""}`:""}
   <div class="row end">${old&&!old.fixed?`<button type="button" class="btn no" id="cdel"><span>${old.hidden?T("Show again","إظهار"):used?T("Hide","إخفاء"):T("Delete","حذف")}</span></button>`:""}<button type="submit" class="btn hot"><span>${T("Save","حفظ")}</span></button></div>${old&&used&&!old.fixed&&!old.hidden?`<p class="mut">${T("This code is on a saved roster. Hiding keeps the old months right.","هذا الرمز مستخدم في جدول محفوظ. الإخفاء يخلي الأشهر القديمة سليمة.")}</p>`:""}`, async d=>{
    const s = clone(S.settings), c = (code || d.code).toUpperCase().trim(), mins = t => { const [a,b] = t.split(":").map(Number); return a*60+b; };
    if (!old && (c==="OFF" || [...s.shifts,...s.leaves].some(x=>x.code===c))) throw fail("This short code is already used.","هذا الاختصار مستخدم.");
    if (!d.parent && [...s.shifts,...s.leaves].some(x=>x.code!==c && !isSub(x.code) && x.color.toLowerCase()===d.color.toLowerCase())) throw fail("Another code already has this colour. Pick a different one.","فيه رمز ثاني بنفس اللون. اختر لون غيره.");
    const o = old ? s[k].find(x=>x.code===code) : {code:c}; Object.assign(o,{name:d.name.trim(), ar:d.ar.trim(), color:d.color}); if (sh && !(old && old.fixed)) o.parent = d.parent||""; let txt = `${old?"Changed":"Added"} ${c} (${o.name})`;
    if (sh){ let a = mins(d.a), b = mins(d.b); if (b<=a) b += 1440; if (!old) o.times = [{from:"2000-01-01",a,b}]; else { const cur = hoursOf(code, d.from||today()); if (cur[0]!==a || cur[1]!==b){ o.times = o.times.filter(x=>x.from<(d.from||today())).concat({from:d.from||today(),a,b}); if (o.times.length===1) o.times[0].from = "2000-01-01"; txt += `, ${d.a}-${d.b} from ${d.from}`; } } }
    if (sh && o.parent && s[k].some(x=>x.parent===c)) throw fail("Other times belong to this shift, so it can’t be part of another one.","فيه أوقات تابعة لهذي المناوبة، فما تصير تابعة لغيرها."); if (!old) s[k].push(o); await saveSettings(s, txt); closeSheet(); toast(T("Saved. It changed everywhere.","انحفظ، وتغيّر في كل مكان.")); });
  const pv = $("#pv"), f = $("#sheet form"); f.oninput = () => { const p = f.parent && f.parent.value, k = p ? meta(p).color : f.color.value; pv.textContent = (p || f.code.value || "?").toUpperCase(); pv.style.cssText = `--c:${k};--ci:${inkOn(k)}`; f.color.closest(".fld").style.visibility = p ? "hidden" : ""; }; f.oninput();
  $("#cdel")?.addEventListener("click", async()=>{ const s = clone(S.settings); if (old.hidden || used) s[k].find(x=>x.code===code).hidden = !old.hidden; else s[k] = s[k].filter(x=>x.code!==code); if (await run(()=>saveSettings(s, `${old.hidden?"Showed":used?"Hid":"Deleted"} ${code}`),T("Saved.","انحفظ."))) closeSheet(); }); }
function userSheet(u){ const names = [...new Set(months().slice(-2).flatMap(m=>S.rosters[m].names))].filter(n=>!S.users.some(x=>norm(x.name)===norm(n))), self = u && u.id===uid(S.user.email);
  sheet(`<h2>${u?esc(u.name):T("Add a person","أضف شخص")}</h2><label class="fld"><span>${T("Name, exactly as in the roster","الاسم مثل ما هو في الجدول")}</span><input name="name" required minlength="3" list="nmz" value="${esc(u?u.name:"")}" ${u?"":"autofocus"}><datalist id="nmz">${names.map(n=>`<option value="${esc(n)}">`).join("")}</datalist></label><label class="fld"><span>${T("Email","الإيميل")}</span><input type="email" name="email" dir="ltr" required value="${esc(u?u.email:"")}" ${self?"readonly":""}></label><label class="fld"><span>${T("WhatsApp number (optional)","رقم الواتساب (اختياري)")}</span><input type="tel" name="phone" dir="ltr" value="${esc(u?u.phone:"")}"></label>
   <fieldset class="roles"><legend>${T("Role","الدور")}</legend>${[["employee",T("Sees the roster, sends requests","يشوف الجدول ويرسل طلبات")],["lead",T("Also approves and rejects requests","زيادة عليها يوافق ويرفض الطلبات")],["manager",T("Everything","كل شي")]].map(([r,t])=>`<label><input type="radio" name="role" value="${r}" ${(u?u.role:"employee")===r?"checked":""} ${self&&r!=="manager"?"disabled":""}><span><b>${ROLE[r]}</b><small>${t}</small></span></label>`).join("")}</fieldset>
   <div class="row end">${u&&!self?`<button type="button" class="btn no" id="udel"><span>${T("Remove access","إزالة الدخول")}</span></button>`:""}<button type="submit" class="btn hot"><span>${T("Save","حفظ")}</span></button></div>${u?"":`<p class="mut">${T("They can sign in with a code about a minute after you save.","يقدر يسجّل دخول بالكود بعد دقيقة تقريباً من الحفظ.")}</p>`}`, async d=>{ await saveUser({...d, name:d.name.replace(/\s+/g," ").trim(), email:d.email.trim(), role:self?"manager":d.role}, u); closeSheet(); toast(T("Saved.","انحفظ.")); });
  $("#udel")?.addEventListener("click", async()=>{ if (await ask(T(`Remove ${esc(u.name)}?`,`إزالة ${esc(u.name)}؟`),T("They can’t open requests any more. The roster doesn’t change.","ما بيقدر يفتح الطلبات. الجدول ما يتغير."),T("Remove access","إزالة الدخول"),{cls:"no"})) run(()=>removeUser(u),T("Removed.","انشال.")); }); }
function msgSheet(m){ sheet(`<h2>${m?T("Edit message","تعديل الرسالة"):T("New message","رسالة جديدة")}</h2><label class="fld"><span>${T("Title (optional)","العنوان (اختياري)")}</span><input name="title" maxlength="80" value="${esc(m?m.title:"")}"></label><label class="fld"><span>${T("Message","الرسالة")}</span><textarea name="text" rows="4" required minlength="2" maxlength="400" autofocus>${esc(m?m.text:"")}</textarea></label><label class="sw"><input type="checkbox" name="urgent" ${m&&m.urgent?"checked":""}><span>${T("Urgent: show it first","عاجل: اعرضها أول")}</span></label><div class="row end">${m?`<button type="button" class="btn no" id="mdel"><span>${T("Delete","حذف")}</span></button>`:""}<button type="submit" class="btn hot"><span>${T("Post","انشر")}</span></button></div>`, async d=>{ const o = {id:m?m.id:newId(), title:d.title.trim(), text:d.text.trim(), urgent:!!d.urgent, at:new Date().toISOString()}; await saveScreen({messages:[o,...(S.screen.messages||[]).filter(x=>x.id!==o.id)]}); closeSheet(); toast(T("Posted. It shows within a minute.","انتشرت. بتطلع خلال دقيقة.")); });
  $("#mdel")?.addEventListener("click", async()=>{ if (await run(()=>saveScreen({messages:S.screen.messages.filter(x=>x.id!==m.id)}),T("Deleted.","انحذفت."))) closeSheet(); }); }

/* ================= FILES ================= */
const save = (blob, name) => { const a = document.createElement("a"); a.href = URL.createObjectURL(blob); a.download = name; document.body.append(a); a.click(); setTimeout(()=>{ URL.revokeObjectURL(a.href); a.remove(); },2000); };
async function saveOrShare(blob, name){ const f = new File([blob],name,{type:blob.type}); if (isIOS && navigator.canShare?.({files:[f]})){ try{ await navigator.share({files:[f]}); return; }catch(e){ if (e.name==="AbortError") return; } } save(blob,name); }
const xlSetup = () => XL.setup([...allShifts().map(shiftOf).map(x=>({code:x.code,base:baseOf(x.code),text:codeText(x.code),label:x.name,ar:x.ar,color:meta(baseOf(x.code)).color,work:true,time:(([a,b])=>`${en12(a)} – ${en12(b)}`)(hoursOf(x.code,today()))})), ...S.settings.leaves.map(x=>({code:x.code,label:x.name,ar:x.ar,color:x.color}))]);
const en12 = m => { m%=1440; const h=Math.floor(m/60); return `${h%12||12}:${pad(m%60)} ${h<12?"AM":"PM"}`; };
async function excel(list){ await loadScript("jszip.min.js"); xlSetup(); const blob = await XL.make(list.map(([ym,a,b])=>({...toLists(S.rosters[ym]), from:a, to:b})), $("#logoL").src), [ym,a,b] = list[0]; save(blob, list.length>1 ? "Team-Roster-all-months.xlsx" : `Team-Roster-${ym}${a===1&&b===daysIn(ym)?"":`-days-${a}-${b}`}.xlsx`); }
async function readFile(buf, name){ await loadScript("jszip.min.js"); xlSetup(); let m; try{ m = await XL.read(buf, name); }catch(e){ console.warn(e); throw fail("This file can’t be read as a roster. Use the monthly Excel file (.xlsx).","ما قدرنا نقرأ هذا الملف كجدول. استخدم ملف الإكسل الشهري (.xlsx)."); }
  S.ui.up = {file:name, items:m.map(r=>({r, ym:r.sure ? `${r.year}-${pad(r.month+1)}` : "", hint:`${r.year}-${pad(r.month+1)}`, on:true}))}; paint(); }
async function reportXls(){ await loadScript("jszip.min.js"); const ym = S.ui.rym||ymOf(today()), g = {}; S.rep.forEach(x=>{ const p = g[x.name] ||= [x.name,0,0,0,0,0]; if (x.type==="Late"){ p[1]++; p[2]+=x.min; } else if (x.type==="Absent") p[5]++; else { p[3]++; p[4]+=x.min; } });
  const sheets = [["Summary",[["Employee","Late","Late minutes","Left early","Early minutes","Absent"],...Object.values(g)]],["Notices",[["Date","Employee","Type","Shift","Minutes","Reason","Note"],...S.rep.slice().sort(by(x=>x.ymd)).map(x=>[x.ymd,x.name,x.type,x.shift,x.min,x.reason,x.note])]]], z = new JSZip(), X='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>', R="http://schemas.openxmlformats.org/officeDocument/2006/relationships", M="http://schemas.openxmlformats.org/spreadsheetml/2006/main", CT="application/vnd.openxmlformats-officedocument.spreadsheetml.";
  z.file("[Content_Types].xml",`${X}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${CT}sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="${CT}styles+xml"/>${sheets.map((_,i)=>`<Override PartName="/xl/worksheets/sheet${i+1}.xml" ContentType="${CT}worksheet+xml"/>`).join("")}</Types>`);
  z.file("_rels/.rels",`${X}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
  z.file("xl/workbook.xml",`${X}<workbook xmlns="${M}" xmlns:r="${R}"><sheets>${sheets.map(([n],i)=>`<sheet name="${n}" sheetId="${i+1}" r:id="rId${i+1}"/>`).join("")}</sheets></workbook>`);
  z.file("xl/_rels/workbook.xml.rels",`${X}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${sheets.map((_,i)=>`<Relationship Id="rId${i+1}" Type="${R}/worksheet" Target="worksheets/sheet${i+1}.xml"/>`).join("")}<Relationship Id="rId9" Type="${R}/styles" Target="styles.xml"/></Relationships>`);
  z.file("xl/styles.xml",`${X}<styleSheet xmlns="${M}"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF18202E"/></patternFill></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2"><xf xfId="0"/><xf fontId="1" fillId="2" applyFont="1" applyFill="1" xfId="0"/></cellXfs></styleSheet>`);
  sheets.forEach(([,rows],i)=>z.file(`xl/worksheets/sheet${i+1}.xml`,`${X}<worksheet xmlns="${M}"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols>${rows[0].map((h,c)=>`<col min="${c+1}" max="${c+1}" width="${Math.min(50,Math.max(10,...rows.map(r=>String(r[c]??"").length+3)))}" customWidth="1"/>`).join("")}</cols><sheetData>${rows.map((r,y)=>`<row r="${y+1}">${r.map((v,c)=>{ const ref=String.fromCharCode(65+c)+(y+1), s=y?"":' s="1"'; return typeof v==="number"?`<c r="${ref}"${s}><v>${v}</v></c>`:`<c r="${ref}"${s} t="inlineStr"><is><t xml:space="preserve">${esc(v).replace(/&#39;/g,"'")}</t></is></c>`; }).join("")}</row>`).join("")}</sheetData></worksheet>`));
  save(await z.generateAsync({type:"blob",mimeType:CT+"sheet"}), `Attendance-${ym}.xlsx`); }
function ics(n){ const t = today(), ev = [], z = ms => new Date(ms-TZ).toISOString().replace(/[-:]|\.\d{3}/g,""); months().filter(m=>m>=ymOf(t)).forEach(m=>{ for (let i=1;i<=daysIn(m);i++){ const d=`${m}-${pad(i)}`, c=codeOn(n,d), h=hoursOf(c,d); if (!h || d<t) continue; ev.push(["BEGIN:VEVENT",`UID:${d}-${c.replace(/\W/g,"")}-${n.replace(/\W+/g,"")}@frm-roster`,`DTSTAMP:${z(wall())}`,`DTSTART:${z(dayMs(d)+h[0]*MIN)}`,`DTEND:${z(dayMs(d)+h[1]*MIN)}`,`SUMMARY:${meta(baseOf(c)).name} shift`,"LOCATION:Fraud Risk Management","BEGIN:VALARM","TRIGGER:-PT1H","ACTION:DISPLAY",`DESCRIPTION:${meta(baseOf(c)).name} shift in 1 hour`,"END:VALARM","END:VEVENT"].join("\r\n")); } });
  if (!ev.length) return toast(T("No coming shifts to add.","ما فيه مناوبات قادمة."),1); save(new Blob([["BEGIN:VCALENDAR","VERSION:2.0","PRODID:-//FRM//Roster//EN","CALSCALE:GREGORIAN","X-WR-CALNAME:FRM shifts",...ev,"END:VCALENDAR"].join("\r\n")],{type:"text/calendar;charset=utf-8"}), `${n} shifts.ics`); toast(T(`${ev.length} shifts ready. Open the file to add them.`,`${ev.length} مناوبة جاهزة. افتح الملف لإضافتها.`)); }
const rr = (c,x,y,w,h,r) => { c.beginPath(); c.roundRect(x,y,w,h,r); c.fill(); };
const F = (w,s) => `${w} ${s}px Tajawal, sans-serif`;
const fitF = (c,t,w,s,max) => { do{ c.font = F(w,s); s -= 2; }while(c.measureText(t).width>max && s>18); };
const blobOf = cv => new Promise(r=>cv.toBlob(r,"image/png"));
const PIC = {bg1:"#0B1020", bg2:"#1A2033", ink:"#F2F4F8", mut:"#9AA4B5", line:"#2A3246", hot:"#F26A21", off:["#262E40","#B7C0CF"]};
const picCol = c => { const k = meta(baseOf(c)).color; return k ? [k, inkOn(k)] : PIC.off; };
const EN_MONTH = ym => new Intl.DateTimeFormat("en-GB",{timeZone:"UTC",month:"long",year:"numeric"}).format(new Date(ym+"-01T00:00:00Z"));
const enHours = (c,ym) => { const h = hoursOf(c,ym+"-15"); return h ? `${en12(h[0])} – ${en12(h[1])}` : ""; };
async function picLogo(){ await document.fonts.ready; await Promise.all([500,700,800].map(w=>document.fonts.load(F(w,40),"Aق"))).catch(()=>{}); const im = new Image(); im.src = $(".splash .mW").src; await im.decode().catch(()=>{}); return im; }
// night-blue sheet with the two half circles and the orange line of the bank's mark
function picGround(c,W,H,x,y,r){ const g = c.createLinearGradient(0,0,W,H); g.addColorStop(0,PIC.bg2); g.addColorStop(1,PIC.bg1); c.fillStyle = g; c.fillRect(0,0,W,H);
  c.save(); c.globalAlpha = .075; c.fillStyle = "#fff"; c.beginPath(); c.arc(x,y,r,Math.PI/2,Math.PI*1.5); c.fill(); c.beginPath(); c.arc(x+r*.12,y+r*.57,r,-Math.PI/2,Math.PI/2); c.fill(); c.restore(); }
// what each main shift and leave adds up to; special times are written under their shift
function picCount(codes){ const t = {}; codes.forEach(c=>{ if (!c) return; const b = baseOf(c), o = t[b] ||= {n:0, sub:{}}; o.n++; if (isSub(c)) o.sub[c] = (o.sub[c]||0)+1; }); return [...shiftCodes(),"OFF",...S.settings.leaves.map(x=>x.code),...Object.keys(t)].filter((k,i,a)=>t[k] && a.indexOf(k)===i).map(k=>({k, ...t[k]})); }

/* the phone wallpaper: bank mark, department, the person's name, his month. 1080 x 2340 */
async function wallpaper(n, ym){ const im = await picLogo(), W=1080, H=2340, cv=Object.assign(document.createElement("canvas"),{width:W,height:H}), c=cv.getContext("2d"), r=S.rosters[ym], days=daysIn(ym), lead=dow(ym+"-01"), arr=Array.from({length:days},(_,i)=>(r.data[n]||{})[i+1]||"");
  picGround(c,W,H,W*.86,H*.17,330); c.fillStyle=PIC.hot; c.fillRect(W*.88-5,H*.17-330,10,660*1.15);
  const g=c.createRadialGradient(W/2,1300,50,W/2,1300,900); g.addColorStop(0,"rgba(242,106,33,.13)"); g.addColorStop(1,"rgba(242,106,33,0)"); c.fillStyle=g; c.fillRect(0,0,W,H);
  c.textAlign="center"; c.textBaseline="alphabetic"; let y=600; const lh=170, lw=im.naturalWidth*lh/im.naturalHeight; c.drawImage(im,(W-lw)/2,y,lw,lh);      // below the lock-screen clock
  y+=238; c.fillStyle=PIC.ink; c.direction="rtl"; c.font=F(700,42); c.fillText("قسم إدارة مخاطر الاحتيال",W/2,y); c.direction="ltr"; y+=42; c.fillStyle=PIC.mut; c.font=F(500,28); c.fillText("Fraud Risk Management Department",W/2,y); y+=30; c.fillStyle=PIC.hot; rr(c,W/2-40,y,80,6,3);
  y+=98; c.fillStyle=PIC.ink; fitF(c,n,800,78,W-130); c.fillText(n,W/2,y); y+=54; c.fillStyle=PIC.hot; c.font=F(700,38); c.fillText(EN_MONTH(ym),W/2,y); const wk=r.weekly[n]; if (wk){ y+=44; c.fillStyle=PIC.mut; c.font=F(500,28); c.fillText(`Weekly off: ${wk}`,W/2,y); }
  const keys=picCount(arr), mx=64, gap=11, cw=(W-2*mx-6*gap)/7, rows=Math.ceil((lead+days)/7), legH=Math.ceil(keys.length/2)*60, woff=DOWN.map((d,i)=>new RegExp("\\b"+d,"i").test(wk||"")?i:-1); y+=60; const top=y+20, ch=Math.max(70,Math.min(rows>5?94:110,Math.floor((H-90-legH-44-top)/rows)-gap));
  DOWN.forEach((d,i)=>{ c.fillStyle=woff.includes(i)?PIC.hot:PIC.mut; c.font=F(700,26); c.fillText(d,mx+i*(cw+gap)+cw/2,y); });
  arr.forEach((code,i)=>{ const k=lead+i, x=mx+(k%7)*(cw+gap), yy=top+Math.floor(k/7)*(ch+gap), [bg,fg]=picCol(code), st=subTime(code,`${ym}-${pad(i+1)}`), b=baseOf(code); c.fillStyle=bg; rr(c,x,yy,cw,ch,20); c.fillStyle=fg; c.textAlign="left"; c.globalAlpha=.85; c.font=F(700,25); c.fillText(i+1,x+13,yy+31); if (st){ c.textAlign="right"; c.font=F(700,22); c.fillText(st,x+cw-11,yy+31); } c.globalAlpha=1; c.textAlign="center"; c.font=F(800,b.length>3?27:b.length>2?34:42); c.fillText(b||"–",x+cw/2,yy+ch-16); });
  y=top+rows*(ch+gap)+50; const colW=(W-2*mx-40)/2; keys.forEach((o,i)=>{ const x=mx+(i%2)*(colW+40), ly=y+Math.floor(i/2)*60, [bg,fg]=picCol(o.k); c.font=F(800,21); const w=Math.max(56,c.measureText(o.k).width+18); c.fillStyle=bg; rr(c,x,ly-28,w,38,11); c.fillStyle=fg; c.textAlign="center"; c.fillText(o.k,x+w/2,ly-2); c.textAlign="right"; c.fillStyle=PIC.ink; c.font=F(800,29); c.fillText(o.n,x+colW,ly);
    const m=meta(o.k), subs=Object.entries(o.sub).map(([s,q])=>`${q} at ${enHours(s,ym)}`).join(", "), t=isWork(o.k)?`${m.name}  ${enHours(o.k,ym)}`:m.name; c.textAlign="left"; c.fillStyle=PIC.ink; fitF(c,t,500,24,colW-w-62); c.fillText(t,x+w+13,subs?ly-12:ly-3); if (subs){ c.fillStyle=PIC.mut; fitF(c,subs,500,20,colW-w-62); c.fillText(subs,x+w+13,ly+12); } });
  showPic(await blobOf(cv), `Roster ${n} ${EN_MONTH(ym)}.png`); }

/* the whole team as a picture */
async function teamPng(ym, a, b){ const im=await picLogo(), r=S.rosters[ym], ds=Array.from({length:b-a+1},(_,i)=>a+i), P=80, NW=400, OW=r.names.some(n=>r.weekly[n])?210:0, CW=70, G=5, RH=54, TW=230, code=(n,d)=>(r.data[n]||{})[d]||"", grid=ds.length*(CW+G), W=Math.max(1500,P*2+NW+OW+grid+TW), TX=P+NW+OW, full=a===1&&b===daysIn(ym), title=full?EN_MONTH(ym):`${a===b?a:`${a} – ${b}`} ${EN_MONTH(ym)}`;
  const sums=[["Present",n=>isWork(n),PIC.hot],...shiftCodes().map(k=>[meta(k).name,c=>baseOf(c)===k,meta(k).color]),["Off day",c=>c==="OFF","#5A6478"],["On leave",c=>isLeave(c),"#2F9C8C"]].filter(s=>s[0]==="Present"||r.names.some(n=>ds.some(d=>s[1](code(n,d))))), keys=picCount(r.names.flatMap(n=>ds.map(d=>code(n,d))));
  const y0=P+150+70, top=y0+92, end=top+r.names.length*(RH+G), sTop=end+34, lTop=sTop+sums.length*48+72, m=document.createElement("canvas").getContext("2d"); m.font=F(500,26);
  const leg=keys.map(o=>{ const t=meta(o.k).name+(isWork(o.k)?`  ${[enHours(o.k,ym),...Object.keys(o.sub).map(s=>enHours(s,ym))].join(" or ")}`:""); return {...o,t,w:70+12+m.measureText(t).width+44}; }), lines=[[]]; let lw=0; leg.forEach(o=>{ if (lw+o.w>W-2*P && lines.at(-1).length){ lines.push([]); lw=0; } lines.at(-1).push(o); lw+=o.w; });
  const H=lTop+lines.length*58+80, q=Math.min(1,Math.sqrt(15e6/(W*H))), cv=Object.assign(document.createElement("canvas"),{width:Math.round(W*q),height:Math.round(H*q)}), c=cv.getContext("2d"); c.scale(q,q); c.direction="ltr"; picGround(c,W,H,W-200,P+60,250); c.fillStyle=PIC.hot; c.fillRect(0,0,W,9);
  const h=150, w=im.naturalWidth*h/im.naturalHeight; c.drawImage(im,P,P,w,h); c.fillStyle=PIC.line; c.fillRect(P+w+40,P+8,2,h-16); c.fillStyle=PIC.ink; c.font=F(700,46); c.textAlign="left"; c.fillText("قسم إدارة مخاطر الاحتيال",P+w+78,P+68); c.fillStyle=PIC.mut; c.font=F(500,30); c.fillText("Fraud Risk Management Department",P+w+78,P+116);
  c.textAlign="right"; c.fillStyle=PIC.hot; c.font=F(700,32); c.fillText("Team roster",W-P,P+44); c.fillStyle=PIC.ink; fitF(c,title,800,84,W-P*2-w-760); c.fillText(title,W-P,P+128); c.textAlign="center";
  const X=i=>TX+i*(CW+G), wx=TX+grid+TW*.27, ox=TX+grid+TW*.75; ds.forEach((d,i)=>{ const k=dow(`${ym}-${pad(d)}`), we=k>4; if (we){ c.fillStyle="rgba(242,106,33,.10)"; rr(c,X(i)-3,y0-6,CW+6,end-y0+6,14); } c.fillStyle=we?PIC.hot:PIC.mut; c.font=F(700,23); c.fillText(DOWN[k],X(i)+CW/2,y0+30); c.fillStyle=we?PIC.hot:PIC.ink; c.font=F(800,34); c.fillText(d,X(i)+CW/2,y0+68); });
  c.fillStyle=PIC.mut; c.font=F(700,25); c.fillText("Work",wx,y0+66); c.fillText("Off",ox,y0+66); if (OW) c.fillText("Weekly off",P+NW+OW/2-6,y0+66); c.textAlign="left"; c.fillText("Employee",P+8,y0+66);
  r.names.forEach((n,j)=>{ const y=top+j*(RH+G), mid=y+RH/2+10; if (j%2===0){ c.fillStyle="rgba(255,255,255,.04)"; rr(c,P-10,y-2,W-2*P+20,RH+4,13); } c.textAlign="left"; c.fillStyle=PIC.ink; fitF(c,n,700,29,NW-26); c.fillText(n,P+8,mid); c.textAlign="center"; if (OW){ c.fillStyle=PIC.mut; fitF(c,r.weekly[n]||"",500,24,OW-16); c.fillText(r.weekly[n]||"",P+NW+OW/2-6,mid); }
    ds.forEach((d,i)=>{ const k=code(n,d); if (!k) return; const [bg,fg]=picCol(k), st=subTime(k,`${ym}-${pad(d)}`), bb=baseOf(k); c.fillStyle=bg; rr(c,X(i),y,CW,RH,12); c.fillStyle=fg; c.font=F(800,bb.length>3?19:bb.length>2?23:27); c.fillText(bb,X(i)+CW/2,st?y+27:mid); if (st){ c.font=F(700,18); c.fillText(st,X(i)+CW/2,y+46); } }); c.fillStyle=PIC.ink; c.font=F(800,29); c.fillText(ds.filter(d=>isWork(code(n,d))).length,wx,mid); c.fillStyle="#B7C0CF"; c.fillText(ds.filter(d=>code(n,d)==="OFF").length,ox,mid); });
  c.fillStyle=PIC.line; c.fillRect(P,sTop-16,W-2*P,2); sums.forEach(([t,f,col],j)=>{ const y=sTop+j*48+34; if (!j){ c.fillStyle="rgba(242,106,33,.13)"; rr(c,P-10,y-33,NW+OW+grid+20,45,12); } c.fillStyle=col; rr(c,P+8,y-20,23,23,7); c.textAlign="left"; c.fillStyle=j?PIC.mut:PIC.ink; c.font=F(j?500:800,27); c.fillText(t,P+46,y); c.textAlign="center"; c.fillStyle=j?PIC.ink:PIC.hot; c.font=F(800,27); ds.forEach((d,i)=>c.fillText(r.names.filter(n=>f(code(n,d))).length,X(i)+CW/2,y)); });
  lines.forEach((l,j)=>{ let x=P+8; const y=lTop+j*58; l.forEach(o=>{ const [bg,fg]=picCol(o.k); c.fillStyle=bg; rr(c,x,y-31,70,42,12); c.fillStyle=fg; c.textAlign="center"; c.font=F(800,o.k.length>3?19:23); c.fillText(o.k,x+35,y-2); c.textAlign="left"; c.fillStyle=PIC.ink; c.font=F(500,26); c.fillText(o.t,x+82,y-1); x+=o.w; }); });
  showPic(await blobOf(cv), `Team Roster ${title}.png`); }
// see the picture first; the save tap is a fresh tap, so phones always allow it
function showPic(blob, name){ const url = URL.createObjectURL(blob), f = new File([blob],name,{type:blob.type}), can = navigator.canShare?.({files:[f]}) && matchMedia("(pointer:coarse)").matches; const s = sheet(`<h2>${T("Your picture is ready","الصورة جاهزة")}</h2><div class="pic"><img src="${url}" alt="${esc(name)}"></div><div class="row end"><a class="btn ${can?"":"hot"}" download="${esc(name)}" href="${url}">${I.down}<span>${T("Download","تنزيل")}</span></a>${can?`<button type="button" class="btn hot" id="pshare">${I.up}<span>${T("Save or share","حفظ أو مشاركة")}</span></button>`:""}</div>`); $("#pshare",s)?.addEventListener("click", ()=>navigator.share({files:[f]}).catch(()=>{})); }

/* ================= CLOCK SCREEN (phone on its side) ================= */
let wl = null, sbManual = false;
function standby(open){ const el = $("#standby"); if (open){ sbManual = true; drawStandby(); el.hidden = false; document.body.classList.add("lock"); document.documentElement.requestFullscreen?.().catch(()=>{}); navigator.wakeLock?.request("screen").then(x=>wl=x).catch(()=>{}); } else { sbManual = false; el.hidden = true; el.innerHTML = ""; document.body.classList.remove("lock"); wl?.release?.(); wl = null; if (document.fullscreenElement) document.exitFullscreen?.(); } }
function sideways(){ const m = matchMedia("(orientation: landscape) and (max-height: 520px) and (pointer: coarse)").matches, el = $("#standby"); if (m && el.hidden && route()[0]==="today" && !$("#app").hidden && $("#sheet").hidden && $("#splash").hidden){ standby(true); sbManual = false; } else if (!m && !el.hidden && !sbManual) standby(false); }
function drawStandby(){ const w = wall(), l = myLine(w), m = Math.floor((w-dayMs(ymdOf(w)))/MIN), live = liveBlocks(w), h = Math.floor(m/60), mine = myShift(w), el = $("#standby"), name = S.user && onRoster();
  el.style.cssText = tint(l.c || (live[0]&&live[0].code)); const up = Array.from({length:5},(_,i)=>addDays(ymdOf(w),i));
  const html = `<div class="sbc" dir="ltr"><b>${h%12||12}</b><i></i><b>${pad(m%60)}</b></div><div class="sbr"><p>${esc(fDay(ymdOf(w)))}</p><h2>${esc(l.big)}</h2><span>${esc(l.small)}</span>${l.pct!=null?`<div class="bar"><i style="width:${(l.pct*100).toFixed(1)}%"></i></div>`:""}<div class="sbl">${name ? up.map(d=>{ const c = codeOn(myName(d),d); return `<span style="${tint(c)}"><small>${fmt(d,{weekday:"short"})}</small>${chip(c)}</span>`; }).join("") : live.flatMap(b=>b.names).slice(0,8).map(n=>`<span class="nm">${esc(firstName(n))}</span>`).join("")}</div></div>`;
  if (el._h!==html || !el.innerHTML){ el.innerHTML = html; el._h = html; } }

/* ================= OPENING ================= */
function splash(force){ const el = $("#splash"), t = today(), first = force || ls.get("r2-splash")!==t, quick = reduced(); ls.set("r2-splash",t); el.className = "splash "+(quick?"still":first?"long":"short"); el.hidden = false; document.body.classList.add("lock");
  $("#spl").innerHTML = `<svg viewBox="0 0 400 400" aria-hidden="true">${S.settings.shifts.filter(x=>x.fixed).map((s,i)=>`<path d="${arc(168,(s.times[0].a%1440)+14,(s.times[0].a%1440)+466)}" pathLength="1" style="stroke:${s.color};color:${s.color};--i:${i}"/>`).join("")}<g class="sdot"><circle cx="200" cy="32" r="9"/></g></svg>`;
  el.style.animation = "none"; void el.offsetWidth; el.style.animation = "";
  return new Promise(r=>{ let over = false; const end = ()=>{ if (over) return; over = true; clearTimeout(tm); el.classList.add("out"); setTimeout(()=>{ el.hidden = true; if ($("#sheet").hidden && $("#standby").hidden) document.body.classList.remove("lock"); r(); sideways(); }, quick?0:420); }, tm = setTimeout(end, quick?500:first?4300:1150); el.onclick = end; }); }
document.addEventListener("touchmove", e=>{ if (!$("#splash").hidden || !$("#fx").hidden) e.preventDefault(); }, {passive:false});

/* ================= WELCOME ================= */
const G = {step:"start", email:"", err:"", busy:false};
const visitor = () => !S.ui.gate && (ls.get("r2-visitor")===VISITOR_PASSWORD || ls.get("roster-gate-ok")===VISITOR_PASSWORD);
function gate(){ const g = $("#gate"); $("#app").hidden = true; g.hidden = false; const err = G.err ? `<p class="gerr" role="alert">${esc(G.err)}</p>` : "", sub = t => `<button type="submit" class="btn hot wide" ${G.busy?"disabled":""}><span>${G.busy?T("One moment","لحظة"):t}</span></button>`, back = s => `<button type="button" class="btn ghost" data-act="gate" data-v="${s}"><span>${T("Back","رجوع")}</span></button>`;
  const box = {start:`<h1>${T("Your shifts, right now","مناوباتك، الحين")}</h1><div class="gb">${btn("gate",T("Sign in with work email","الدخول بإيميل العمل"),{cls:"hot wide",v:"email"})}${btn("gate",T("View the roster as a visitor","عرض الجدول كزائر"),{cls:"wide",v:"visit"})}</div>`,
    email:`<h1>${T("What’s your email?","ويش إيميلك؟")}</h1><p>${T("We send you a 6-digit code.","بنرسل لك رمز من 6 أرقام.")}</p><form data-f="email"><label class="fld"><span>${T("Work email","إيميل العمل")}</span><input id="gi" type="email" autocomplete="email" inputmode="email" dir="ltr" required value="${esc(G.email)}"></label>${err}${sub(T("Send the code","أرسل الرمز"))}</form>${back("start")}`,
    code:`<h1>${T("Enter the code","أدخل الرمز")}</h1><p>${T("Sent to","انرسل إلى")} <b dir="ltr">${esc(G.email)}</b></p><form data-f="code"><label class="fld"><span>${T("6-digit code","الرمز")}</span><input id="gi" class="otp" inputmode="numeric" autocomplete="one-time-code" dir="ltr" maxlength="8" required></label>${err}${sub(T("Sign in","دخول"))}</form>${btn("resend",T("Send a new code","أرسل رمز جديد"),{cls:"ghost",dis:G.busy})}${back("email")}`,
    visit:`<h1>${T("Visitor password","كلمة مرور الزائر")}</h1><form data-f="visit"><label class="fld"><span>${T("Password","كلمة المرور")}</span><input id="gi" type="password" autocomplete="current-password" dir="ltr" required></label>${err}${sub(T("View the roster","عرض الجدول"))}</form>${back("start")}`}[G.step];
  const html = `<div class="gbox"><div class="glogo"></div>${box}</div><div class="glang">${seg("lang",LANG,[["en","English"],["ar","العربية"]],"Language")}</div>`; if (g._h===html) return; g._h = html; g.innerHTML = html; if (G.step!=="start") setTimeout(()=>$("#gi")?.focus(),30); }
async function sendCode(){ G.busy = true; G.err = ""; gate(); try{ await server("requestCode",{email:G.email}); G.step = "code"; }catch(e){ G.err = e.message; } G.busy = false; gate(); }
document.addEventListener("submit", async e=>{ const k = e.target.dataset.f; if (!k) return; e.preventDefault(); if (G.busy) return; const v = $("#gi").value.trim();
  if (k==="email"){ G.email = v.toLowerCase(); return sendCode(); }
  if (k==="visit"){ if (v!==VISITOR_PASSWORD){ G.err = T("That password isn’t right.","كلمة المرور غير صحيحة."); return gate(); } ls.set("r2-visitor",v); S.ui.gate = false; await connect(); return paint(); }
  const code = v.replace(/[٠-٩]/g,d=>"٠١٢٣٤٥٦٧٨٩".indexOf(d)).replace(/\D/g,""); if (code.length!==6){ G.err = T("The code has 6 digits.","الرمز من 6 أرقام."); return gate(); } G.busy = true; G.err = ""; gate();
  try{ const j = await server("verifyCode",{email:G.email,code}); ls.set(SES,JSON.stringify({token:j.token,user:j.user})); S.fbTicket = j.fbToken||""; G.busy = false; S.ui.gate = false; readSession(); paint(); connect(); }catch(x){ G.busy = false; G.err = x.message; gate(); } });

/* ================= EVENTS ================= */
document.addEventListener("click", e=>{ if (e.target.closest('#nav a[href="#/roster"]') && !S.ui.edit){ S.ui.rview = ""; S.ui.day = ""; if (route()[0]==="roster") paint(); } if (e.target.id==="sheet") return closeSheet(); if (e.target.closest("#standby")) return standby(false); const b = e.target.closest("[data-act]"); if (!b || b.disabled) return; const f = A[b.dataset.act]; if (f){ if (b.closest("#nav,.seg,.brs,.mins")) navigator.vibrate?.(6); f(b.dataset.v, b); } });
document.addEventListener("keydown", e=>{ if (e.key==="Escape"){ if (!$("#sheet").hidden) closeSheet(); else if (!$("#standby").hidden) standby(false); }
  if (e.key==="Tab"){ const box = [$("#fx"),$("#sheet")].find(x=>!x.hidden); if (box){ const f = $$('a[href],button:not(:disabled),input:not(:disabled),select,textarea',box).filter(x=>x.offsetParent); if (!f.length) return; const i = f.indexOf(document.activeElement); if (e.shiftKey ? i<=0 : i===f.length-1){ e.preventDefault(); f[e.shiftKey?f.length-1:0].focus(); } else if (i<0){ e.preventDefault(); f[0].focus(); } } } });
document.addEventListener("input", e=>{ const k = e.target.dataset.in; if (k==="note"){ N().note = e.target.value; paint(); } if (k==="pq"){ S.ui.pq = e.target.value; paint(); } });
document.addEventListener("change", e=>{ const k = e.target.dataset.chg; if (k==="who"){ S.ui.who = e.target.value; paint(); } if (k==="upm"){ S.ui.up.items[+e.target.value].on = e.target.checked; paint(); } if (k==="upym"){ S.ui.up.items[+e.target.dataset.i].ym = e.target.value; paint(); } if (k==="file" && e.target.files[0]){ const f = e.target.files[0]; run(async()=>readFile(await f.arrayBuffer(), f.name)); } });
document.addEventListener("dragover", e=>{ if ($("#drop")) e.preventDefault(); });
document.addEventListener("drop", e=>{ if ($("#drop") && e.dataTransfer.files[0]){ e.preventDefault(); const f = e.dataTransfer.files[0]; run(async()=>readFile(await f.arrayBuffer(), f.name)); } });
addEventListener("beforeunload", e=>{ if (Object.keys(S.ui.chg||{}).length) e.preventDefault(); });
["resize","orientationchange"].forEach(x=>addEventListener(x, ()=>{ sideways(); clearTimeout(S.rz); S.rz = setTimeout(paint,120); }));
addEventListener("online", ()=>{ if (S.live==="blocked") connect(); });
let lastDay = today(), lastMin = -1;
setInterval(()=>{ const w = wall(), m = Math.floor(w/MIN); if (m===lastMin) return; lastMin = m; if (today()!==lastDay){ lastDay = today(); if (S.live==="on" && S.role) subscribe(); } if (!$("#standby").hidden) drawStandby(); if (!$("#app").hidden) sideInfo(); if (!$("#app").hidden && (route()[0]==="today" || S.ui.rview==="day")) paint(); const n = waiting().length; try{ n ? navigator.setAppBadge?.(n) : navigator.clearAppBadge?.(); }catch(e){} }, 1000);
if ("serviceWorker" in navigator && !DEMO && location.protocol==="https:" || LOCAL && /[?&]sw\b/.test(location.search)) { const had = navigator.serviceWorker.controller; navigator.serviceWorker.addEventListener("controllerchange", ()=>{ if (had && !Object.keys(S.ui.chg||{}).length && !S.ui.nw && !S.ui.up && $("#sheet").hidden && $("#fx").hidden && $("#gate").hidden) location.reload(); }); navigator.serviceWorker.register("sw.js").catch(()=>{}); }

/* ================= START ================= */
(async()=>{ readSession(); if (DEMO) await demoData(); else loadCache(); const sp = /[?&]nosplash/.test(location.search) ? ($("#splash").hidden = true, null) : splash(false); draw(); if (S.user || visitor()) connect(); await sp; if (/[?&]nosplash/.test(location.search)) document.body.classList.remove("lock"); sideways(); })();
