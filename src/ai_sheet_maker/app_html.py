# Copyright (c) 2026 离雨 / Muse (GitHub: 3141156041-create)
# SPDX-License-Identifier: MIT · Watermark: MUSE-WM-b8eecdfe-e5e27a19
"""Clean minimal window: AI generate + Excel-like editable grid.

Single file, no external assets.  The grid edits cells and formulas
live (SUM / AVERAGE / IF / RANK / SUMIF ...), supports insert/delete
rows and columns with formula reference shifting, undo/redo, range
copy/paste, sorting, bold/fill/alignment and multiple sheets; the
edited document is exported through /api/export.
"""

HTML = r"""<!DOCTYPE html>
<html lang="zh-CN"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>AI表格工坊</title>
<style>
*{box-sizing:border-box}body{margin:0;font-family:-apple-system,"Segoe UI",
"Microsoft YaHei",sans-serif;background:#fff;color:#1c1c1e}
#app{display:flex;min-height:100vh}
aside{width:216px;flex:none;background:#f5f5f7;border-right:1px solid #e5e5ea;
padding:20px 14px;display:flex;flex-direction:column;gap:4px}
.brand{display:flex;gap:10px;align-items:center;padding:2px 8px 14px}
.brand svg{width:40px;height:40px;border-radius:10px}
.brand b{font-size:16px}.brand span{display:block;font-size:11px;color:#8e8e93}
.nav{padding:8px 10px;border-radius:8px;cursor:pointer;font-size:14px}
.nav.on{background:#e8e8ed;font-weight:600}
.side-foot{margin-top:auto;font-size:12px;color:#8e8e93;padding:8px}
main{flex:1;padding:24px 30px;min-width:0}
h1{font-size:25px;margin:0 0 4px}.sub{color:#8e8e93;margin:0 0 16px}
textarea{width:100%;border:1px solid #d1d1d6;border-radius:12px;
padding:12px 14px;font-size:15px;resize:vertical;min-height:58px;
font-family:inherit}
textarea:focus{outline:2px solid #16a34a;border-color:transparent}
.row{display:flex;gap:10px;align-items:center;flex-wrap:wrap;margin:12px 0}
.btn{background:#16a34a;color:#fff;border:0;border-radius:999px;
padding:9px 20px;font-size:14px;cursor:pointer}
.btn:disabled{opacity:.5}.btn.gray{background:#e8e8ed;color:#1c1c1e}
select,input[type=number],input[type=text]{border:1px solid #d1d1d6;
border-radius:999px;padding:7px 12px;background:#fff;font-size:13px}
label{font-size:13px;color:#636366}
.chips{display:flex;flex-wrap:wrap;gap:8px;margin:8px 0 4px}
.chip{background:#f5f5f7;border:1px solid #e5e5ea;border-radius:999px;
padding:6px 14px;font-size:13px;cursor:pointer}
.chip:hover{background:#e8e8ed}.chip.on{background:#1c1c1e;color:#fff}
.card{border:1px solid #e5e5ea;border-radius:14px;padding:16px;margin-top:16px}
.muted{color:#8e8e93;font-size:13px}.err{color:#dc2626}
.banner{background:#f0fdf4;border:1px solid #bbf7d0;border-radius:12px;
padding:10px 16px;margin-bottom:14px;display:none}
.toolbar{display:flex;gap:6px;align-items:center;flex-wrap:wrap;
border:1px solid #e5e5ea;border-bottom:0;border-radius:12px 12px 0 0;
padding:8px 10px;background:#fbfbfc}
.tbtn{border:1px solid transparent;background:transparent;border-radius:8px;
padding:6px 10px;font-size:13px;cursor:pointer;color:#1c1c1e}
.tbtn:hover{background:#e8e8ed}.tbtn:disabled{opacity:.35;cursor:default}
.tbtn b{font-size:14px}
.sep{width:1px;height:20px;background:#e5e5ea;margin:0 3px}
.swatch{width:18px;height:18px;border-radius:5px;border:1px solid #d1d1d6;
cursor:pointer;padding:0}
.fxbar{display:flex;gap:0;align-items:stretch;border:1px solid #e5e5ea;
border-bottom:0;background:#fff}
.fxaddr{width:64px;flex:none;text-align:center;padding:8px 0;
font-size:13px;font-weight:600;border-right:1px solid #e5e5ea}
.fxmark{width:36px;flex:none;text-align:center;padding:8px 0;
font-style:italic;color:#8e8e93;border-right:1px solid #e5e5ea}
#fx{flex:1;border:0;outline:0;padding:8px 12px;font-size:14px;
font-family:inherit;background:transparent;color:inherit}
.gridwrap{border:1px solid #e5e5ea;border-radius:0 0 12px 12px;
overflow:auto;max-height:540px;background:#fff}
table.grid{border-collapse:collapse;font-size:13px;table-layout:fixed}
table.grid th,table.grid td{border:1px solid #e3e3e8;padding:0;
height:26px;overflow:hidden;white-space:nowrap}
table.grid th{background:#f5f5f7;color:#636366;font-weight:600;
text-align:center;font-size:12px;user-select:none;position:relative}
table.grid th.rowh{width:42px;min-width:42px}
table.grid td{padding:3px 8px;cursor:cell;user-select:none;
text-overflow:ellipsis}
table.grid td.num{text-align:right}
table.grid td.ctr{text-align:center}
table.grid td.sel{outline:2px solid #16a34a;outline-offset:-2px}
table.grid td.inrange{background:#dcfce7}
table.grid td.titlecell{font-size:16px;font-weight:700;color:#fff;
height:34px}
table.grid td.subcell{color:#8e8e93;font-size:12px}
table.grid td.headcell{font-weight:700;color:#fff;text-align:center}
table.grid td.sumcell{font-weight:700}
table.grid td input,table.grid td select{width:100%;height:100%;
border:0;outline:0;font:inherit;background:#fff;color:#1c1c1e;
padding:2px 6px}
.resize{position:absolute;right:0;top:0;width:7px;height:100%;
cursor:col-resize}
.tabs{display:flex;gap:6px;align-items:center;margin-top:10px;flex-wrap:wrap}
.tab{padding:6px 16px;border:1px solid #e5e5ea;border-radius:999px;
font-size:13px;cursor:pointer;background:#f5f5f7}
.tab.on{background:#16a34a;color:#fff;border-color:#16a34a;font-weight:600}
.tplgrid{display:grid;grid-template-columns:repeat(auto-fill,minmax(210px,1fr));
gap:12px;margin-top:14px}
.tpl{border:1px solid #e5e5ea;border-radius:14px;padding:16px;
cursor:pointer;background:#fff}
.tpl:hover{border-color:#16a34a}
.tpl b{font-size:15px}.tpl span{display:block;color:#8e8e93;
font-size:12px;margin-top:6px;line-height:1.5}
.tpl em{display:inline-block;font-style:normal;font-size:11px;color:#16a34a;
background:#f0fdf4;border-radius:999px;padding:2px 9px;margin-bottom:8px}
canvas{width:100%;height:250px}
.dropzone{border:2px dashed #d1d1d6;border-radius:16px;padding:44px 24px;
text-align:center;background:#fbfbfc;margin-top:16px}
.dropzone.over{border-color:#16a34a;background:#f0fdf4}
.dropzone b{font-size:17px;display:block;margin-bottom:6px}
.dropzone .muted{display:block;margin:10px 0 16px}
.fileinfo{margin-top:14px;font-size:13px;color:#636366;line-height:1.7}
.fileinfo .warn{color:#b45309}
@media(prefers-color-scheme:dark){body{background:#1c1c1e;color:#f2f2f7}
aside{background:#2c2c2e;border-color:#3a3a3c}.nav.on{background:#3a3a3c}
textarea,select,input[type=number],input[type=text]{background:#2c2c2e;
color:#f2f2f7;border-color:#48484a}.chip{background:#2c2c2e;
border-color:#3a3a3c}.chip.on{background:#f2f2f7;color:#1c1c1e}
.card,.tpl{border-color:#3a3a3c;background:#242426}
.dropzone{background:#242426;border-color:#48484a}
.dropzone.over{background:#14532d;border-color:#16a34a}
.fileinfo{color:#aeaeb2}
.toolbar{background:#242426;border-color:#3a3a3c}
.tbtn{color:#f2f2f7}.tbtn:hover{background:#3a3a3c}.sep{background:#3a3a3c}
.fxbar{background:#1c1c1e;border-color:#3a3a3c}
.fxaddr,.fxmark{border-color:#3a3a3c}
.gridwrap{background:#1c1c1e;border-color:#3a3a3c}
table.grid th{background:#2c2c2e;color:#aeaeb2}
table.grid th,table.grid td{border-color:#333336}
table.grid td.inrange{background:#14532d}
table.grid td input,table.grid td select{background:#1c1c1e;color:#f2f2f7}
.tab{background:#2c2c2e;border-color:#3a3a3c}
.btn.gray{background:#3a3a3c;color:#f2f2f7}}
</style></head><body><div id="app">
<aside>
<div class="brand">__ICON_SVG__<div><b id="b-title"></b>
<span id="b-ver"></span></div></div>
<div class="nav on" data-page="make" id="nav-make"></div>
<div class="nav" data-page="upload" id="nav-upload"></div>
<div class="nav" data-page="templates" id="nav-templates"></div>
<div class="nav" data-page="guide" id="nav-guide"></div>
<div class="side-foot"><div id="engine"></div>
<div id="privacy" style="margin-top:6px"></div>
<button class="btn gray" id="upd" style="margin-top:10px;padding:6px 14px;
font-size:13px"></button>
<select id="lang" style="margin-top:10px;width:100%"></select></div>
</aside>
<main>
<div class="banner" id="banner"></div>
<section id="page-make">
<h1 id="h-title"></h1><p class="sub" id="h-sub"></p>
<textarea id="prompt"></textarea>
<div class="chips" id="chips"></div>
<div class="row">
<button class="btn" id="gen"></button>
<label id="style-label"></label>
<select id="theme"><option value="">Auto</option>
<option value="blue">Blue</option><option value="green">Green</option>
<option value="orange">Orange</option><option value="purple">Purple</option>
<option value="pink">Pink</option><option value="teal">Teal</option>
<option value="mono">Mono</option></select>
<label id="chart-label"></label>
<select id="chart"><option value="">Auto</option>
<option value="bar" id="c-bar"></option>
<option value="line" id="c-line"></option>
<option value="pie" id="c-pie"></option>
<option value="none" id="c-none"></option></select>
<label id="rows-label"></label>
<input type="number" id="rows" min="1" max="200" placeholder="10"
style="width:72px">
<button class="btn" id="dl" disabled></button>
<button class="btn gray" id="open-file"></button>
<span class="muted" id="status"></span></div>
<input type="file" id="file-input" accept=".xlsx,.xlsm,.csv,.tsv,.txt"
style="display:none">
<details style="margin-bottom:14px"><summary class="muted"
id="paste-label"></summary>
<textarea id="paste" style="margin-top:10px"></textarea>
<div class="row"><button class="btn gray" id="gen-csv"></button></div>
</details>
<div id="editor" style="display:none">
<div class="toolbar" id="toolbar"></div>
<div class="fxbar"><div class="fxaddr" id="fxaddr">A1</div>
<div class="fxmark">fx</div><input id="fx" spellcheck="false"></div>
<div class="gridwrap" id="gridwrap"><table class="grid" id="grid"></table></div>
<div class="tabs" id="tabs"></div>
<p class="muted" id="grid-hint"></p>
</div>
<div class="card" id="chart-card" style="display:none">
<canvas id="chart-canvas" width="1000" height="290"></canvas></div>
</section>
<section id="page-upload" style="display:none">
<h1 id="upload-title"></h1><p class="sub" id="upload-sub"></p>
<div class="dropzone" id="dropzone">
<b id="upload-drop"></b>
<span class="muted" id="upload-hint"></span>
<button class="btn" id="upload-choose"></button>
</div>
<div class="fileinfo" id="file-info"></div>
</section>
<section id="page-templates" style="display:none">
<h1 id="tpl-title"></h1><p class="sub" id="tpl-sub"></p>
<input type="text" id="tpl-search" style="width:280px">
<div class="chips" id="tpl-cats"></div>
<div class="tplgrid" id="tpl-grid"></div>
</section>
<section id="page-guide" style="display:none">
<h1 id="guide-title"></h1>
<div class="card"><p id="g1"></p><p id="g2"></p><p id="g3"></p>
<p class="muted" id="g4"></p></div>
</section>
</main></div>
<script>
const UI=__UI_JSON__,EXAMPLES=__EXAMPLES_JSON__,TEMPLATES=__TEMPLATES_JSON__;
let lang="zh-CN",state={},doc=null,sheetIdx=0;
let sel={r:4,c:0},rangeEnd=null,editing=null;
let undoStack=[],redoStack=[],dirty=false;
const $=id=>document.getElementById(id);
const LANGS=[["zh-CN","中文"],["en","English"],["ja","日本語"],["ko","한국어"],
["es","Español"],["fr","Français"],["de","Deutsch"],["pt","Português"],
["ru","Русский"],["ar","العربية"]];
const THEMES={blue:["#2563eb","#1e40af","#dbeafe","#eff6ff"],
green:["#16a34a","#166534","#dcfce7","#f0fdf4"],
orange:["#ea580c","#9a3412","#ffedd5","#fff7ed"],
purple:["#7c3aed","#5b21b6","#ede9fe","#f5f3ff"],
pink:["#db2777","#9d174d","#fce7f3","#fdf2f8"],
teal:["#0d9488","#115e59","#ccfbf1","#f0fdf9"],
mono:["#374151","#111827","#e5e7eb","#f9fafb"]};
function t(k){return (UI[lang]||UI["zh-CN"])[k]||k}
function esc(s){return String(s==null?"":s).replace(/&/g,"&amp;")
 .replace(/</g,"&lt;").replace(/"/g,"&quot;")}
function colName(i){let s="";i++;while(i>0){const m=(i-1)%26;
 s=String.fromCharCode(65+m)+s;i=(i-m-1)/26}return s}
function colIndex(name){let n=0;for(const ch of name)
 n=n*26+(ch.charCodeAt(0)-64);return n-1}
function sheet(){return doc.sheets[sheetIdx]}
function ncols(){return sheet().columns.length}
function dataRows(){return sheet().rows.length}
function summaryRow(){return sheet().summary?4+dataRows():0}
function maxRow(){return Math.max(summaryRow(),3+dataRows())+8}
function addr(r,c){return colName(c)+r}

/* ---------------- raw cells ---------------- */
function rawCell(sh,r,c){
 if(r===1)return c===0?sh.title:"";
 if(r===2)return c===0?sh.subtitle:"";
 if(r===3)return (sh.columns[c]||{}).name||"";
 const di=r-4;
 if(di>=0&&di<sh.rows.length)return sh.rows[di][c];
 if(sh.summary&&r===4+sh.rows.length)return sh.summary[c];
 return ""}
function rawText(v){
 if(v==null)return "";
 if(typeof v==="object")return v.f||"";
 return String(v)}
function materializeSummary(sh){
 if(!sh.summary)return;
 const row=sh.summary.slice();
 while(row.length<sh.columns.length)row.push("");
 sh.rows.push(row);sh.summary=null}
function setRaw(sh,r,c,text){
 text=text==null?"":String(text);
 if(r===1){if(c===0){sh.title=text;doc.title=text}return}
 if(r===2){if(c===0)sh.subtitle=text;return}
 if(r===3){ensureCol(sh,c);sh.columns[c].name=text;return}
 ensureCol(sh,c);
 const di=r-4;
 if(sh.summary&&r===4+sh.rows.length){
  sh.summary[c]=parseInput(text);return}
 if(sh.summary&&r>4+sh.rows.length)materializeSummary(sh);
 while(sh.rows.length<=di)sh.rows.push([]);
 sh.rows[di][c]=parseInput(text)}
function ensureCol(sh,c){
 while(sh.columns.length<=c)
  sh.columns.push({name:"列"+(sh.columns.length+1),type:"text",width:16});
 sh.rows.forEach(row=>{while(row.length<sh.columns.length)row.push("")});
 if(sh.summary)while(sh.summary.length<sh.columns.length)
  sh.summary.push("")}
function parseInput(text){
 const s=text.trim();
 if(s.startsWith("="))return {f:s,v:null};
 if(s!==""&&/^-?\d+(\.\d+)?$/.test(s))return parseFloat(s);
 if(/^-?\d+(\.\d+)?%$/.test(s))return parseFloat(s)/100;
 return text}

/* ---------------- formula engine ---------------- */
function tokenize(src){
 const toks=[];let i=0;
 while(i<src.length){const ch=src[i];
  if(ch===" "||ch==="\t"){i++;continue}
  if(ch==='"'){let j=i+1,out="";
   while(j<src.length){if(src[j]==='"'){
     if(src[j+1]==='"'){out+='"';j+=2}else break}
    else out+=src[j++]}
   toks.push({t:"str",v:out});i=j+1;continue}
  if(/[0-9.]/.test(ch)){const m=/^\d*\.?\d+/.exec(src.slice(i));
   toks.push({t:"num",v:parseFloat(m[0])});i+=m[0].length;continue}
  if(ch==="'"){const j=src.indexOf("'",i+1);
   if(j<0)throw "#NAME?";
   toks.push({t:"sheet",v:src.slice(i+1,j)});i=j+1;continue}
  if(/[A-Za-z_一-鿿]/.test(ch)){
   const m=/^[A-Za-z_一-鿿][A-Za-z0-9_.一-鿿]*/.exec(src.slice(i));
   toks.push({t:"name",v:m[0]});i+=m[0].length;continue}
  if(ch==="$"){toks.push({t:"op",v:"$"});i++;continue}
  const two=src.substr(i,2);
  if(["<=",">=","<>"].includes(two)){toks.push({t:"op",v:two});i+=2;continue}
  if("+-*/(),:!<>=&%".includes(ch)){toks.push({t:"op",v:ch});i++;continue}
  throw "#NAME?"}
 toks.push({t:"end"});return toks}
function parseFormula(src){
 const toks=tokenize(src.slice(1));let pos=0;
 const peek=()=>toks[pos],next=()=>toks[pos++];
 function expect(v){if(next().v!==v)throw "#VALUE!"}
 function parseCmp(){let l=parseConcat();
  while(["=","<>","<",">","<=",">="].includes(peek().v))
   l={k:"bin",op:next().v,l,r:parseConcat()};return l}
 function parseConcat(){let l=parseAdd();
  while(peek().v==="&"){next();l={k:"bin",op:"&",l,r:parseAdd()}}return l}
 function parseAdd(){let l=parseMul();
  while(peek().v==="+"||peek().v==="-")
   l={k:"bin",op:next().v,l,r:parseMul()};return l}
 function parseMul(){let l=parseUnary();
  while(peek().v==="*"||peek().v==="/")
   l={k:"bin",op:next().v,l,r:parseUnary()};return l}
 function parseUnary(){
  if(peek().v==="-"){next();return {k:"neg",x:parseUnary()}}
  if(peek().v==="+"){next();return parseUnary()}
  let x=parseAtom();
  while(peek().v==="%"){next();x={k:"pct",x}}
  return x}
 function parseAtom(){
  const tk=next();
  if(tk.t==="num")return {k:"num",v:tk.v};
  if(tk.t==="str")return {k:"str",v:tk.v};
  if(tk.v==="("){const x=parseCmp();expect(")");return x}
  if(tk.v==="$"||tk.t==="name"||tk.t==="sheet"){
   let sheetName=null,nameTok=tk;
   if(tk.t==="sheet"||(tk.t==="name"&&peek().v==="!"&&
       !/^[A-Za-z]{1,3}\d+$/.test(tk.v))){
    sheetName=tk.v;expect("!");nameTok=next();
    if(nameTok.v==="$")nameTok=next()}
   else if(tk.v==="$")nameTok=next();
   if(nameTok.t!=="name")throw "#NAME?";
   const name=nameTok.v;
   if(peek().v==="("){next();const args=[];
    if(peek().v!==")"){args.push(parseCmp());
     while(peek().v===","){next();args.push(parseCmp())}}
    expect(")");return {k:"call",name:name.toUpperCase(),args}}
   const m=/^([A-Za-z]{1,3})(\d+)$/.exec(name);
   if(!m){
    if(name.toUpperCase()==="TRUE")return {k:"num",v:1};
    if(name.toUpperCase()==="FALSE")return {k:"num",v:0};
    throw "#NAME?"}
   const ref={k:"ref",sheet:sheetName,c:colIndex(m[1].toUpperCase()),
    r:parseInt(m[2])};
   if(peek().v===":"){next();let end=next();
    if(end.v==="$")end=next();
    const m2=/^([A-Za-z]{1,3})(\d+)$/.exec(end.v||"");
    if(!m2)throw "#REF!";
    return {k:"range",sheet:sheetName,r1:ref.r,c1:ref.c,
     r2:parseInt(m2[2]),c2:colIndex(m2[1].toUpperCase())}}
   return ref}
  throw "#VALUE!"}
 const ast=parseCmp();
 if(peek().t!=="end")throw "#VALUE!";
 return ast}
let evalCache={},evalStack=new Set();
function findSheet(name){
 if(!name)return sheet();
 return doc.sheets.find(s=>s.name===name)||null}
function cellValue(sh,r,c){
 const key=doc.sheets.indexOf(sh)+":"+r+":"+c;
 if(key in evalCache)return evalCache[key];
 if(evalStack.has(key))throw "#循环引用";
 const raw=rawCell(sh,r,c);
 let v;
 if(raw&&typeof raw==="object"&&raw.f){
  evalStack.add(key);
  try{v=evalAst(parseFormula(raw.f),sh)}
  finally{evalStack.delete(key)}
 }else v=(raw==null?"":raw);
 evalCache[key]=v;return v}
function num(v){
 if(typeof v==="number")return v;
 if(v===""||v==null)return 0;
 const n=parseFloat(String(v).replace(/[¥,]/g,""));
 if(isNaN(n))throw "#VALUE!";
 return n}
function rangeValues(node,sh){
 const target=findSheet(node.sheet)||sh,out=[];
 for(let r=Math.min(node.r1,node.r2);r<=Math.max(node.r1,node.r2);r++)
  for(let c=Math.min(node.c1,node.c2);c<=Math.max(node.c1,node.c2);c++)
   out.push(cellValue(target,r,c));
 return out}
function flatArg(node,sh){
 if(node.k==="range")return rangeValues(node,sh);
 return [evalAst(node,sh)]}
function evalAst(node,sh){
 switch(node.k){
 case "num":case "str":return node.v;
 case "neg":return -num(evalAst(node.x,sh));
 case "pct":return num(evalAst(node.x,sh))/100;
 case "ref":{const target=findSheet(node.sheet);
   if(!target)throw "#REF!";
   return cellValue(target,node.r,node.c)}
 case "range":return rangeValues(node,sh)[0];
 case "bin":{
  if(node.op==="&")return String(evalAst(node.l,sh))+
   String(evalAst(node.r,sh));
  const l=evalAst(node.l,sh),r=evalAst(node.r,sh);
  if(["=","<>","<",">","<=",">="].includes(node.op)){
   const a=(typeof l==="number"||typeof r==="number")?num(l):String(l);
   const b=(typeof l==="number"||typeof r==="number")?num(r):String(r);
   return { "=":a===b,"<>":a!==b,"<":a<b,">":a>b,"<=":a<=b,
    ">=":a>=b}[node.op]?1:0}
  const a=num(l),b=num(r);
  if(node.op==="+")return a+b;
  if(node.op==="-")return a-b;
  if(node.op==="*")return a*b;
  if(node.op==="/"){if(b===0)throw "#DIV/0!";return a/b}
  throw "#VALUE!"}
 case "call":{
  const name=node.name,args=node.args;
  if(name==="IF")return num(evalAst(args[0],sh))?
   (args[1]?evalAst(args[1],sh):1):(args[2]?evalAst(args[2],sh):0);
  if(name==="TODAY")return new Date().toISOString().slice(0,10);
  const nums=()=>args.flatMap(a=>flatArg(a,sh))
   .filter(v=>v!==""&&v!=null).map(num);
  if(name==="SUM")return nums().reduce((a,b)=>a+b,0);
  if(name==="AVERAGE"){const a=nums();
   if(!a.length)throw "#DIV/0!";
   return a.reduce((x,y)=>x+y,0)/a.length}
  if(name==="MIN")return Math.min(...nums());
  if(name==="MAX")return Math.max(...nums());
  if(name==="COUNT")return nums().length;
  if(name==="COUNTA")return args.flatMap(a=>flatArg(a,sh))
   .filter(v=>v!==""&&v!=null).length;
  if(name==="ROUND"){const v=num(evalAst(args[0],sh));
   const d=args[1]?num(evalAst(args[1],sh)):0;
   return Math.round(v*Math.pow(10,d))/Math.pow(10,d)}
  if(name==="ABS")return Math.abs(num(evalAst(args[0],sh)));
  if(name==="INT")return Math.floor(num(evalAst(args[0],sh)));
  if(name==="MOD")return num(evalAst(args[0],sh))%
   num(evalAst(args[1],sh));
  if(name==="POWER")return Math.pow(num(evalAst(args[0],sh)),
   num(evalAst(args[1],sh)));
  if(name==="SQRT")return Math.sqrt(num(evalAst(args[0],sh)));
  if(name==="RANK"){const v=num(evalAst(args[0],sh));
   const a=flatArg(args[1],sh).map(num);
   return 1+a.filter(x=>x>v).length}
  if(name==="COUNTIF"||name==="SUMIF"){
   const crit=evalAst(args[1],sh);
   const range=flatArg(args[0],sh);
   const sums=name==="SUMIF"&&args[2]?flatArg(args[2],sh):range;
   let total=0;
   range.forEach((v,i)=>{if(matchCrit(v,crit))
    total+=name==="COUNTIF"?1:num(sums[i])});
   return total}
  if(name==="CONCAT")return args.flatMap(a=>flatArg(a,sh)).join("");
  throw "#NAME?"}
 }
 throw "#VALUE!"}
function matchCrit(v,crit){
 if(typeof crit==="string"){
  const m=/^(>=|<=|<>|>|<|=)(.+)$/.exec(crit);
  if(m){const b=parseFloat(m[2]);
   if(!isNaN(b)){const a=num(v);
    return {">":a>b,"<":a<b,">=":a>=b,"<=":a<=b,"=":a===b,
     "<>":a!==b}[m[1]]}}
  return String(v)===crit}
 return num(v)===num(crit)}
function displayValue(sh,r,c){
 try{return cellValue(sh,r,c)}
 catch(e){return String(e)}}
function formatValue(v,type){
 if(v==null||v==="")return "";
 if(typeof v!=="number")return String(v);
 if(type==="percent")return (v*100).toFixed(1)+"%";
 if(type==="money")return "¥"+v.toLocaleString(undefined,
  {minimumFractionDigits:2,maximumFractionDigits:2});
 if(type==="money0")return "¥"+Math.round(v).toLocaleString();
 if(type==="int")return Math.round(v).toLocaleString();
 return v.toLocaleString(undefined,{maximumFractionDigits:2})}

/* ---------------- history ---------------- */
function snapshot(){return JSON.stringify(doc)}
function pushHistory(){
 undoStack.push(snapshot());
 if(undoStack.length>60)undoStack.shift();
 redoStack=[];markDirty();syncToolbar()}
function markDirty(){dirty=true;
 $("status").textContent=t("edited");saveLocal()}
function saveLocal(){try{localStorage.setItem("ai-sheet-doc",
 JSON.stringify(doc))}catch(e){}}
function undo(){if(!undoStack.length)return;
 redoStack.push(snapshot());
 doc=JSON.parse(undoStack.pop());afterDocChange()}
function redo(){if(!redoStack.length)return;
 undoStack.push(snapshot());
 doc=JSON.parse(redoStack.pop());afterDocChange()}
function afterDocChange(){
 sheetIdx=Math.min(sheetIdx,doc.sheets.length-1);
 sel={r:Math.min(sel.r,maxRow()),c:Math.min(sel.c,ncols()-1)};
 renderAll();markDirty()}

/* ---------------- formula reference shifting ---------------- */
function shiftFormula(f,fn){
 let out="",i=0;
 while(i<f.length){
  if(f[i]==='"'){let j=i+1;
   while(j<f.length&&f[j]!=='"')j++;
   out+=f.slice(i,j+1);i=j+1;continue}
  const m=/^(\$?)([A-Za-z]{1,3})(\$?)(\d+)/.exec(f.slice(i));
  const prev=i?f[i-1]:"";
  if(m&&!/[A-Za-z0-9_.]/.test(prev)&&f[i+m[0].length]!=="("){
   const c=colIndex(m[2].toUpperCase()),r=parseInt(m[4]);
   const res=fn(r,c,m[1]==="$",m[3]==="$");
   out+=res===null?"#REF!":(m[1]+colName(res.c)+m[3]+res.r);
   i+=m[0].length;continue}
  out+=f[i++]}
 return out}
function mapAllFormulas(fn,onlySheet){
 doc.sheets.forEach((sh,si)=>{
  if(onlySheet!=null&&si!==onlySheet)return;
  const mapCell=v=>{
   if(v&&typeof v==="object"&&v.f)
    return {f:shiftFormula(v.f,(r,c,ac,ar)=>fn(si,r,c,ac,ar)),v:null};
   return v};
  sh.rows=sh.rows.map(row=>row.map(mapCell));
  if(sh.summary)sh.summary=sh.summary.map(mapCell)})}
function insertRow(at){
 pushHistory();
 const sh=sheet();
 if(at<=3)at=4;
 if(sh.summary&&at>4+sh.rows.length)materializeSummary(sh);
 const di=at-4;
 if(di<sh.rows.length)sh.rows.splice(di,0,
  Array(ncols()).fill(""));
 else while(sh.rows.length<di)sh.rows.push(Array(ncols()).fill(""));
 mapAllFormulas((si,r,c,ac,ar)=>si===sheetIdx&&r>=at&&!ar?
  {r:r+1,c}:{r,c});
 renderAll()}
function deleteRow(at){
 if(at<=3)return;
 if(sheet().summary&&at>4+sheet().rows.length)return;
 pushHistory();
 const sh=sheet(),di=at-4;
 if(di<sh.rows.length)sh.rows.splice(di,1);
 else if(sh.summary&&at===4+sh.rows.length)sh.summary=null;
 mapAllFormulas((si,r,c,ac,ar)=>{
  if(si!==sheetIdx||ar)return {r,c};
  if(r===at)return null;
  return {r:r>at?r-1:r,c}});
 sel.r=Math.max(4,sel.r-1);renderAll()}
function insertCol(at){
 pushHistory();
 const sh=sheet();
 sh.columns.splice(at,0,{name:"新列",type:"text",width:16});
 sh.rows.forEach(row=>row.splice(at,0,""));
 if(sh.summary)sh.summary.splice(at,0,"");
 if(sh.chart){if(sh.chart.category>=at)sh.chart.category++;
  sh.chart.values=sh.chart.values.map(v=>v>=at?v+1:v)}
 mapAllFormulas((si,r,c,ac,ar)=>si===sheetIdx&&c>=at&&!ac?
  {r,c:c+1}:{r,c});
 renderAll()}
function deleteCol(at){
 if(ncols()<=1)return;
 pushHistory();
 const sh=sheet();
 sh.columns.splice(at,1);
 sh.rows.forEach(row=>row.splice(at,1));
 if(sh.summary)sh.summary.splice(at,1);
 if(sh.chart){sh.chart.values=sh.chart.values
   .filter(v=>v!==at).map(v=>v>at?v-1:v);
  if(!sh.chart.values.length)sh.chart=null}
 mapAllFormulas((si,r,c,ac,ar)=>{
  if(si!==sheetIdx||ac)return {r,c};
  if(c===at)return null;
  return {r,c:c>at?c-1:c}});
 sel.c=Math.max(0,Math.min(sel.c,ncols()-1));renderAll()}
function sortRows(dir){
 pushHistory();
 const sh=sheet(),c=sel.c;
 const order=sh.rows.map((row,i)=>i).sort((a,b)=>{
  evalCache={};
  const va=displayValue(sh,4+a,c),vb=displayValue(sh,4+b,c);
  const cmp=(typeof va==="number"&&typeof vb==="number")?va-vb:
   String(va).localeCompare(String(vb),"zh");
  return dir*cmp});
 const newPos={};order.forEach((oldIdx,newIdx)=>
  newPos[4+oldIdx]=4+newIdx);
 sh.rows=order.map(i=>sh.rows[i]);
 mapAllFormulas((si,r,cc,ac,ar)=>si===sheetIdx&&newPos[r]&&!ar?
  {r:newPos[r],c:cc}:{r,c:cc});
 renderAll()}

/* ---------------- rendering ---------------- */
function themeColors(){return THEMES[doc.theme]||THEMES.blue}
function renderGrid(){
 evalCache={};
 const sh=sheet(),cols=ncols(),rows=maxRow();
 const [main,dark,light,alt]=themeColors();
 let html="<colgroup><col style='width:42px'>";
 sh.columns.forEach(c=>html+="<col style='width:"+
  Math.max(56,(c.width||16)*8)+"px'>");
 html+="</colgroup><tr><th class='rowh'></th>";
 for(let c=0;c<cols;c++)
  html+="<th data-col='"+c+"'>"+colName(c)+
   "<span class='resize' data-resize='"+c+"'></span></th>";
 html+="</tr>";
 const r1=Math.min(sel.r,rangeEnd?rangeEnd.r:sel.r);
 const r2=Math.max(sel.r,rangeEnd?rangeEnd.r:sel.r);
 const c1=Math.min(sel.c,rangeEnd?rangeEnd.c:sel.c);
 const c2=Math.max(sel.c,rangeEnd?rangeEnd.c:sel.c);
 for(let r=1;r<=rows;r++){
  html+="<tr><th class='rowh'>"+r+"</th>";
  if(r<=2){
   const st=(sh.cell_styles||{})[r+":0"]||{};
   const cls=r===1?"titlecell":"subcell";
   const bg=st.fill?("#"+st.fill):(r===1?main:"transparent");
   html+="<td colspan='"+cols+"' data-r='"+r+"' data-c='0' class='"+
    cls+(sel.r===r?" sel":"")+"' style='background:"+bg+
    (st.bold?";font-weight:700":"")+"'>"+
    esc(displayValue(sh,r,0))+"</td></tr>";
   continue}
  for(let c=0;c<cols;c++){
   const col=sh.columns[c];
   const st=(sh.cell_styles||{})[r+":"+c]||{};
   let cls="",style="";
   if(r===3){cls="headcell";style="background:"+(st.fill?"#"+st.fill:dark)}
   else if(sh.summary&&r===summaryRow()){
    cls="sumcell";style="background:"+(st.fill?"#"+st.fill:light)}
   else{
    if(col.type==="money"||col.type==="money0"||col.type==="int"||
       col.type==="number"||col.type==="percent")cls="num";
    if(col.type==="center"||col.type==="date")cls="ctr";
    const di=r-4;
    if(di>=0&&di<sh.rows.length&&di%2===1)style="background:"+alt;
    if(st.fill)style="background:#"+st.fill}
   if(st.bold)style+=";font-weight:700";
   if(st.align)style+=";text-align:"+st.align;
   if(st.color)style+=";color:#"+st.color;
   if(r>=r1&&r<=r2&&c>=c1&&c<=c2&&!(r===sel.r&&c===sel.c))
    cls+=" inrange";
   if(r===sel.r&&c===sel.c)cls+=" sel";
   const v=displayValue(sh,r,c);
   const text=r===3?String(v):formatValue(v,col.type);
   html+="<td data-r='"+r+"' data-c='"+c+"' class='"+cls+
    "' style='"+style+"'>"+esc(text)+"</td>"}
  html+="</tr>"}
 $("grid").innerHTML=html;
 $("fxaddr").textContent=addr(sel.r,sel.c);
 if(document.activeElement!==$("fx"))
  $("fx").value=rawText(rawCell(sh,sel.r,sel.c));
 const fmtSel=$("fmt");
 if(fmtSel)fmtSel.value=sh.columns[sel.c].type||"text";
 drawChart()}
function renderTabs(){
 $("tabs").innerHTML=doc.sheets.map((s,i)=>
  "<span class='tab"+(i===sheetIdx?" on":"")+"' data-sheet='"+i+"'>"+
  esc(s.name)+"</span>").join("")}
function syncToolbar(){
 const u=$("tb-undo"),r=$("tb-redo");
 if(u)u.disabled=!undoStack.length;
 if(r)r.disabled=!redoStack.length}
function renderAll(){renderGrid();renderTabs();syncToolbar()}
function select(r,c,extend){
 sel={r:Math.max(1,Math.min(maxRow(),r)),
      c:Math.max(0,Math.min(ncols()-1,c))};
 if(!extend)rangeEnd=null;
 renderGrid();
 const td=document.querySelector(
  "td[data-r='"+sel.r+"'][data-c='"+sel.c+"']");
 if(td)td.scrollIntoView({block:"nearest",inline:"nearest"})}

/* ---------------- editing ---------------- */
function commitCell(r,c,text){
 pushHistory();
 setRaw(sheet(),r,c,text);
 renderAll()}
function startEdit(r,c,initial){
 if(editing)return;
 const td=document.querySelector(
  "td[data-r='"+r+"'][data-c='"+c+"']");
 if(!td)return;
 editing={r,c};
 const sh=sheet();
 const colNameText=(sh.columns[c]||{}).name;
 const options=r>3?(sh.validations||{})[colNameText]:null;
 const cur=initial!=null?initial:rawText(rawCell(sh,r,c));
 td.classList.add("sel");
 if(options&&initial==null){
  td.innerHTML="<select>"+options.map(o=>
   "<option"+(o===cur?" selected":"")+">"+esc(o)+"</option>")
   .join("")+"</select>";
  const s=td.querySelector("select");s.focus();
  s.onchange=()=>{editing=null;commitCell(r,c,s.value);
   select(r+1,c)};
  s.onblur=()=>{if(editing){editing=null;renderGrid()}};
  return}
 td.innerHTML="<input spellcheck='false'>";
 const inp=td.querySelector("input");
 inp.value=cur;inp.focus();
 inp.setSelectionRange(cur.length,cur.length);
 let done=false;
 const finish=(move)=>{
  if(done)return;done=true;editing=null;
  commitCell(r,c,inp.value);
  if(move)select(r+move[0],c+move[1])};
 inp.onkeydown=e=>{
  e.stopPropagation();
  if(e.key==="Enter"){e.preventDefault();finish([1,0])}
  else if(e.key==="Tab"){e.preventDefault();
   finish([0,e.shiftKey?-1:1])}
  else if(e.key==="Escape"){done=true;editing=null;renderGrid()}};
 inp.onblur=()=>finish(null)}
$("grid").addEventListener("mousedown",e=>{
 const rz=e.target.closest("[data-resize]");
 if(rz){startResize(e,parseInt(rz.dataset.resize));return}
 const td=e.target.closest("td[data-r]");
 if(!td||editing)return;
 const r=parseInt(td.dataset.r),c=parseInt(td.dataset.c);
 if(e.shiftKey){rangeEnd={r,c};renderGrid()}
 else{sel={r,c};rangeEnd=null;renderGrid();
  const move=ev=>{
   const t2=document.elementFromPoint(ev.clientX,ev.clientY);
   const td2=t2&&t2.closest?t2.closest("td[data-r]"):null;
   if(td2){rangeEnd={r:parseInt(td2.dataset.r),
     c:parseInt(td2.dataset.c)};renderGrid()}};
  const up=()=>{document.removeEventListener("mousemove",move);
   document.removeEventListener("mouseup",up)};
  document.addEventListener("mousemove",move);
  document.addEventListener("mouseup",up)}});
$("grid").addEventListener("dblclick",e=>{
 const td=e.target.closest("td[data-r]");
 if(td)startEdit(parseInt(td.dataset.r),parseInt(td.dataset.c))});
function startResize(e,c){
 e.preventDefault();e.stopPropagation();
 const startX=e.clientX,startW=sheet().columns[c].width||16;
 pushHistory();
 const move=ev=>{sheet().columns[c].width=
   Math.max(6,Math.min(48,startW+(ev.clientX-startX)/8));
  renderGrid()};
 const up=()=>{document.removeEventListener("mousemove",move);
  document.removeEventListener("mouseup",up);markDirty()};
 document.addEventListener("mousemove",move);
 document.addEventListener("mouseup",up)}
$("fx").addEventListener("keydown",e=>{
 if(e.key==="Enter"){commitCell(sel.r,sel.c,$("fx").value);
  select(sel.r+1,sel.c);$("gridwrap").focus()}
 if(e.key==="Escape")renderGrid()});
$("gridwrap").tabIndex=0;
$("gridwrap").style.outline="none";
document.addEventListener("keydown",e=>{
 if(!doc||editing)return;
 const tag=(document.activeElement||{}).tagName;
 if(tag==="INPUT"||tag==="TEXTAREA"||tag==="SELECT")return;
 if($("page-make").style.display==="none")return;
 const k=e.key;
 if((e.ctrlKey||e.metaKey)&&k.toLowerCase()==="z"){
  e.preventDefault();e.shiftKey?redo():undo();return}
 if((e.ctrlKey||e.metaKey)&&k.toLowerCase()==="y"){
  e.preventDefault();redo();return}
 if((e.ctrlKey||e.metaKey)&&k.toLowerCase()==="s"){
  e.preventDefault();download();return}
 if((e.ctrlKey||e.metaKey)&&k.toLowerCase()==="d"){
  e.preventDefault();fillDown();return}
 if(k==="ArrowDown"){e.preventDefault();
  e.shiftKey?extendRange(1,0):select(sel.r+1,sel.c)}
 else if(k==="ArrowUp"){e.preventDefault();
  e.shiftKey?extendRange(-1,0):select(sel.r-1,sel.c)}
 else if(k==="ArrowRight"){e.preventDefault();
  e.shiftKey?extendRange(0,1):select(sel.r,sel.c+1)}
 else if(k==="ArrowLeft"){e.preventDefault();
  e.shiftKey?extendRange(0,-1):select(sel.r,sel.c-1)}
 else if(k==="Tab"){e.preventDefault();
  select(sel.r,sel.c+(e.shiftKey?-1:1))}
 else if(k==="Enter"||k==="F2"){e.preventDefault();
  startEdit(sel.r,sel.c)}
 else if(k==="Delete"||k==="Backspace"){e.preventDefault();
  deleteSelection()}
 else if(k.length===1&&!e.ctrlKey&&!e.metaKey&&!e.altKey){
  e.preventDefault();startEdit(sel.r,sel.c,k)}});
function extendRange(dr,dc){
 const base=rangeEnd||{...sel};
 rangeEnd={r:Math.max(1,Math.min(maxRow(),base.r+dr)),
  c:Math.max(0,Math.min(ncols()-1,base.c+dc))};
 renderGrid()}
function selBounds(){
 const a=sel,b=rangeEnd||sel;
 return {r1:Math.min(a.r,b.r),r2:Math.max(a.r,b.r),
  c1:Math.min(a.c,b.c),c2:Math.max(a.c,b.c)}}
function deleteSelection(){
 pushHistory();
 const {r1,r2,c1,c2}=selBounds();
 for(let r=r1;r<=r2;r++)for(let c=c1;c<=c2;c++)
  if(r>2)setRaw(sheet(),r,c,"");
 renderAll()}
function fillDown(){
 const {r1,r2,c1,c2}=selBounds();
 if(r2<=r1)return;
 pushHistory();
 for(let c=c1;c<=c2;c++){
  const src=rawText(rawCell(sheet(),r1,c));
  for(let r=r1+1;r<=r2;r++){
   let text=src;
   if(text.startsWith("="))
    text=shiftFormula(text,(rr,cc,ac,ar)=>
     ({r:ar?rr:rr+(r-r1),c:cc}));
   setRaw(sheet(),r,c,text)}}
 renderAll()}
document.addEventListener("copy",e=>{
 if(!doc||editing)return;
 const tag=(document.activeElement||{}).tagName;
 if(tag==="INPUT"||tag==="TEXTAREA")return;
 const {r1,r2,c1,c2}=selBounds(),lines=[];
 for(let r=r1;r<=r2;r++){const cells=[];
  for(let c=c1;c<=c2;c++)
   cells.push(rawText(rawCell(sheet(),r,c)));
  lines.push(cells.join("\t"))}
 e.clipboardData.setData("text/plain",lines.join("\n"));
 e.preventDefault()});
document.addEventListener("paste",e=>{
 if(!doc||editing)return;
 const tag=(document.activeElement||{}).tagName;
 if(tag==="INPUT"||tag==="TEXTAREA")return;
 const text=e.clipboardData.getData("text/plain");
 if(!text)return;
 e.preventDefault();pushHistory();
 text.replace(/\r/g,"").split("\n").forEach((line,i)=>{
  if(line===""&&i>0)return;
  line.split("\t").forEach((cell,j)=>
   setRaw(sheet(),sel.r+i,sel.c+j,cell))});
 renderAll()});

/* ---------------- toolbar ---------------- */
function buildToolbar(){
 const fills=["FFF3CD","DCFCE7","DBEAFE","FCE7F3","E5E7EB","FFFFFF"];
 $("toolbar").innerHTML=
  "<button class='tbtn' id='tb-undo' title='Ctrl+Z'>↩ "+t("undo")+"</button>"+
  "<button class='tbtn' id='tb-redo' title='Ctrl+Y'>↪ "+t("redo")+"</button>"+
  "<span class='sep'></span>"+
  "<button class='tbtn' id='tb-addrow'>＋"+t("add_row")+"</button>"+
  "<button class='tbtn' id='tb-delrow'>−"+t("del_row")+"</button>"+
  "<button class='tbtn' id='tb-addcol'>＋"+t("add_col")+"</button>"+
  "<button class='tbtn' id='tb-delcol'>−"+t("del_col")+"</button>"+
  "<span class='sep'></span>"+
  "<button class='tbtn' id='tb-bold'><b>B</b> "+t("bold")+"</button>"+
  fills.map(f=>"<button class='swatch' data-fill='"+f+
   "' title='"+t("fill")+"' style='background:#"+f+"'></button>").join("")+
  "<button class='tbtn' data-align='left'>⇤</button>"+
  "<button class='tbtn' data-align='center'>⇔</button>"+
  "<button class='tbtn' data-align='right'>⇥</button>"+
  "<span class='sep'></span>"+
  "<button class='tbtn' id='tb-asc'>"+t("sort_asc")+"</button>"+
  "<button class='tbtn' id='tb-desc'>"+t("sort_desc")+"</button>"+
  "<label>"+t("format")+"</label><select id='fmt'>"+
  ["text","int","number","money","money0","percent","date","center"]
   .map(v=>"<option value='"+v+"'>"+v+"</option>").join("")+"</select>"+
  "<span class='sep'></span>"+
  "<button class='tbtn' id='tb-addsheet'>＋"+t("add_sheet")+"</button>"+
  "<button class='tbtn' id='tb-delsheet'>−"+t("del_sheet")+"</button>";
 $("tb-undo").onclick=undo;$("tb-redo").onclick=redo;
 $("tb-addrow").onclick=()=>insertRow(sel.r);
 $("tb-delrow").onclick=()=>deleteRow(sel.r);
 $("tb-addcol").onclick=()=>insertCol(sel.c);
 $("tb-delcol").onclick=()=>deleteCol(sel.c);
 $("tb-bold").onclick=()=>applyStyle(st=>st.bold=!st.bold);
 document.querySelectorAll("[data-fill]").forEach(b=>
  b.onclick=()=>applyStyle(st=>st.fill=b.dataset.fill));
 document.querySelectorAll("[data-align]").forEach(b=>
  b.onclick=()=>applyStyle(st=>st.align=b.dataset.align));
 $("tb-asc").onclick=()=>sortRows(1);
 $("tb-desc").onclick=()=>sortRows(-1);
 $("fmt").onchange=e=>{pushHistory();
  sheet().columns[sel.c].type=e.target.value;renderAll()};
 $("tb-addsheet").onclick=()=>{pushHistory();
  doc.sheets.push({name:"工作表"+(doc.sheets.length+1),
   title:"新工作表",subtitle:"",note:"",columns:[
    {name:"项目",type:"text",width:20},
    {name:"数值",type:"number",width:16},
    {name:"备注",type:"text",width:20}],
   rows:[["示例",100,""]],summary:null,chart:null,
   validations:{},color_scale:true,cell_styles:{}});
  sheetIdx=doc.sheets.length-1;sel={r:4,c:0};renderAll()};
 $("tb-delsheet").onclick=()=>{if(doc.sheets.length<=1)return;
  pushHistory();doc.sheets.splice(sheetIdx,1);
  sheetIdx=Math.max(0,sheetIdx-1);renderAll()}}
function applyStyle(fn){
 pushHistory();
 const sh=sheet();sh.cell_styles=sh.cell_styles||{};
 const {r1,r2,c1,c2}=selBounds();
 for(let r=r1;r<=r2;r++)for(let c=c1;c<=c2;c++){
  const key=r+":"+c;
  sh.cell_styles[key]=sh.cell_styles[key]||{};
  fn(sh.cell_styles[key])}
 renderAll()}
$("tabs").addEventListener("click",e=>{
 const tab=e.target.closest("[data-sheet]");
 if(tab){sheetIdx=parseInt(tab.dataset.sheet);
  sel={r:4,c:0};rangeEnd=null;renderAll()}});
$("tabs").addEventListener("dblclick",e=>{
 const tab=e.target.closest("[data-sheet]");
 if(!tab)return;
 const i=parseInt(tab.dataset.sheet);
 const name=prompt("工作表名称",doc.sheets[i].name);
 if(name){pushHistory();doc.sheets[i].name=name.slice(0,31);
  renderAll()}});

/* ---------------- chart ---------------- */
function drawChart(){
 const sh=sheet(),chart=sh.chart,cv=$("chart-canvas");
 if(!chart||!chart.values||!chart.values.length){
  $("chart-card").style.display="none";return}
 evalCache={};
 const labels=[],values=[];
 sh.rows.forEach((row,i)=>{
  labels.push(String(displayValue(sh,4+i,chart.category||0)));
  const v=displayValue(sh,4+i,chart.values[0]);
  values.push(typeof v==="number"?v:0)});
 if(!values.some(v=>v!==0)){
  $("chart-card").style.display="none";return}
 $("chart-card").style.display="";
 const ctx=cv.getContext("2d"),W=cv.width,H=cv.height;
 ctx.clearRect(0,0,W,H);
 const colors=["#2563eb","#16a34a","#ea580c","#7c3aed","#db2777",
  "#0d9488","#ca8a04","#dc2626"];
 ctx.fillStyle=getComputedStyle(document.body).color;
 ctx.font="14px sans-serif";ctx.fillText(chart.title||"",8,20);
 if(chart.type==="pie"){
  const total=values.reduce((a,b)=>a+b,0)||1;let a=-Math.PI/2;
  values.forEach((v,i)=>{const s=v/total*Math.PI*2;
   ctx.beginPath();ctx.moveTo(230,165);
   ctx.arc(230,165,112,a,a+s);ctx.closePath();
   ctx.fillStyle=colors[i%8];ctx.fill();a+=s;
   ctx.fillStyle=getComputedStyle(document.body).color;
   ctx.fillText(labels[i]+" "+(v/total*100).toFixed(1)+"%",
    400,55+i*22)});return}
 const max=Math.max(...values,1),step=(W-90)/values.length;
 const bw=Math.min(58,step-12);
 if(chart.type==="line"){
  ctx.strokeStyle=colors[1];ctx.lineWidth=2.5;ctx.beginPath();
  values.forEach((v,i)=>{const x=55+i*step+bw/2,
   y=H-48-(H-95)*v/max;i?ctx.lineTo(x,y):ctx.moveTo(x,y)});
  ctx.stroke()}
 values.forEach((v,i)=>{const x=55+i*step,h=(H-95)*v/max;
  if(chart.type!=="line"){ctx.fillStyle=colors[1];
   ctx.fillRect(x,H-48-h,bw,h)}
  else{ctx.fillStyle=colors[1];ctx.beginPath();
   ctx.arc(x+bw/2,H-48-h,4,0,7);ctx.fill()}
  ctx.fillStyle=getComputedStyle(document.body).color;
  ctx.fillText(String(labels[i]).slice(0,7),x,H-26);
  ctx.fillText(v.toLocaleString(),x,H-54-h)})}

/* ---------------- generate / download ---------------- */
async function api(path,body){const r=await fetch(path,{method:"POST",
 headers:{"Content-Type":"application/json"},body:JSON.stringify(body||{})});
 const d=await r.json();if(!r.ok)throw new Error(d.error||r.status);return d}
async function generate(csv){
 $("gen").disabled=true;$("status").textContent=t("working");
 $("status").className="muted";
 try{const body={prompt:$("prompt").value,theme:$("theme").value,
   chart:$("chart").value,rows:parseInt($("rows").value)||null};
  if(csv)body.csv=$("paste").value;
  const d=await api("/api/generate",body);
  doc=d.doc;sheetIdx=0;sel={r:4,c:0};rangeEnd=null;
  undoStack=[];redoStack=[];dirty=false;openedName="";
  $("editor").style.display="";$("dl").disabled=false;
  $("dl").textContent=t("download");
  buildToolbar();renderAll();saveLocal();
  $("status").textContent=(d.preview.engine==="ollama"
   ?t("engine_model")+" · "+d.preview.model:t("engine_rules"));
 }catch(e){$("status").textContent=t("failed")+": "+e.message;
  $("status").className="err"}
 $("gen").disabled=false}
function docForExport(){
 const copy=JSON.parse(JSON.stringify(doc));
 copy.sheets.forEach((sh,si)=>{
  const fix=row=>(row||[]).map((v,c)=>{
   if(v&&typeof v==="object"&&v.f){
    evalCache={};
    const saveIdx=sheetIdx;sheetIdx=si;
    const di=sh.rows.indexOf(row);
    let val=null;
    try{val=cellValue(doc.sheets[si],
      row===sh.summary?4+sh.rows.length:4+di,c)}
    catch(e){val=null}
    sheetIdx=saveIdx;
    return {f:v.f,v:(typeof val==="number"||typeof val==="string")
     ?val:null}}
   return v});
  sh.rows=sh.rows.map(fix);
  if(sh.summary)sh.summary=fix(sh.summary)});
 return copy}
async function download(){
 if(!doc)return;
 try{const d=await api("/api/export",{doc:docForExport()});
  const a=document.createElement("a");
  a.href="data:application/vnd.openxmlformats-officedocument."+
   "spreadsheetml.sheet;base64,"+d.data_b64;
  a.download=d.filename;a.click();
  dirty=false;$("status").textContent=d.filename;
 }catch(e){$("status").textContent=t("failed")+": "+e.message;
  $("status").className="err"}}
$("gen").onclick=()=>generate(false);
$("gen-csv").onclick=()=>generate(true);
$("dl").onclick=download;
$("prompt").addEventListener("keydown",e=>{
 if(e.key==="Enter"&&(e.ctrlKey||e.metaKey))generate(false)});
$("theme").onchange=()=>{if(doc&&$("theme").value){
 pushHistory();doc.theme=$("theme").value;renderAll()}};
$("chart").onchange=()=>{if(!doc)return;pushHistory();
 const v=$("chart").value,sh=sheet();
 if(v==="none")sh.chart=null;
 else if(v){const numCol=sh.columns.findIndex(c=>
   ["money","money0","int","number","percent"].includes(c.type));
  sh.chart={type:v,title:sh.title+" 图表",category:0,
   values:[numCol<0?1:numCol]}}
 renderAll()};

/* ---------------- upload & edit ---------------- */
let openedName="";
function fileToB64(file){return new Promise((resolve,reject)=>{
 const reader=new FileReader();
 reader.onload=()=>resolve(String(reader.result).split(",")[1]||"");
 reader.onerror=()=>reject(new Error("read failed"));
 reader.readAsDataURL(file)})}
async function importFile(file){
 if(!file)return;
 if(doc&&dirty&&!confirm(t("upload_replace")))return;
 $("file-info").textContent=t("upload_opening")+" "+file.name;
 $("status").textContent=t("upload_opening");
 try{
  if(file.size>20*1024*1024)throw new Error("20MB");
  const data_b64=await fileToB64(file);
  const d=await api("/api/import",{filename:file.name,data_b64});
  doc=d.doc;sheetIdx=0;sel={r:4,c:0};rangeEnd=null;
  undoStack=[];redoStack=[];dirty=false;openedName=file.name;
  show("make");
  $("editor").style.display="";$("dl").disabled=false;
  $("dl").textContent=t("upload_save");
  buildToolbar();renderAll();saveLocal();
  const warns=(d.info.warnings||[]).map(w=>t("warn_"+w));
  $("status").textContent=t("upload_done")+" "+file.name;
  $("file-info").innerHTML="<b>"+esc(file.name)+"</b> · "+
   d.info.sheets+" "+t("sheets")+" · "+d.info.rows+" "+t("rows")+
   (warns.length?"<br><span class='warn'>"+
    warns.map(esc).join("<br>")+"</span>":"");
  if(warns.length)$("status").textContent+=" · "+warns.join("；");
 }catch(e){
  $("file-info").innerHTML="<span class='err'>"+
   esc(t("upload_failed")+": "+e.message)+"</span>";
  $("status").textContent=t("upload_failed")+": "+e.message;
  $("status").className="err"}}
$("upload-choose").onclick=()=>$("file-input").click();
$("open-file").onclick=()=>$("file-input").click();
$("file-input").onchange=e=>{
 importFile(e.target.files[0]);e.target.value=""};
const dz=$("dropzone");
["dragenter","dragover"].forEach(ev=>dz.addEventListener(ev,e=>{
 e.preventDefault();dz.classList.add("over")}));
["dragleave","drop"].forEach(ev=>dz.addEventListener(ev,e=>{
 e.preventDefault();dz.classList.remove("over")}));
dz.addEventListener("drop",e=>importFile(e.dataTransfer.files[0]));
dz.addEventListener("click",e=>{
 if(e.target.id!=="upload-choose")$("file-input").click()});
document.addEventListener("dragover",e=>e.preventDefault());
document.addEventListener("drop",e=>{
 e.preventDefault();
 if(e.target.closest&&e.target.closest("#dropzone"))return;
 if(e.dataTransfer.files.length)importFile(e.dataTransfer.files[0])});
document.addEventListener("keydown",e=>{
 if((e.ctrlKey||e.metaKey)&&e.key.toLowerCase()==="o"){
  e.preventDefault();$("file-input").click()}});

/* ---------------- templates page ---------------- */
let tplCat="";
function renderTemplates(){
 const cats=[...new Set(TEMPLATES.map(x=>x[0]))];
 $("tpl-cats").innerHTML=["",...cats].map(c=>
  "<span class='chip"+(tplCat===c?" on":"")+"' data-cat='"+esc(c)+"'>"+
  esc(c||t("all"))+"</span>").join("");
 document.querySelectorAll("[data-cat]").forEach(el=>
  el.onclick=()=>{tplCat=el.dataset.cat;renderTemplates()});
 const q=($("tpl-search").value||"").trim();
 $("tpl-grid").innerHTML=TEMPLATES
  .filter(x=>(!tplCat||x[0]===tplCat)&&
   (!q||x[1].includes(q)||x[2].includes(q)))
  .map(x=>"<div class='tpl' data-prompt='"+esc(x[2])+"'><em>"+
   esc(x[0])+"</em><b>"+esc(x[1])+"</b><span>"+esc(x[2])+
   "</span></div>").join("");
 document.querySelectorAll(".tpl").forEach(el=>
  el.onclick=()=>{$("prompt").value=el.dataset.prompt;
   show("make");generate()})}
$("tpl-search").addEventListener("input",renderTemplates);

/* ---------------- shell ---------------- */
function show(page){document.querySelectorAll(".nav").forEach(n=>
 n.classList.toggle("on",n.dataset.page===page));
 ["make","upload","templates","guide"].forEach(p=>
 $("page-"+p).style.display=p===page?"":"none");
 if(page==="templates")renderTemplates()}
document.querySelectorAll(".nav").forEach(n=>
 n.onclick=()=>show(n.dataset.page));
function chips(el){el.innerHTML="";EXAMPLES.forEach(ex=>{
 const c=document.createElement("span");c.className="chip";
 c.textContent=ex;
 c.onclick=()=>{$("prompt").value=ex;generate()};
 el.appendChild(c)})}
function applyLang(){
 document.documentElement.lang=lang;
 document.documentElement.dir=lang==="ar"?"rtl":"ltr";
 document.title=t("title");$("b-title").textContent=t("title");
 $("b-ver").textContent=t("version_label")+" "+(state.version||"");
 $("nav-make").textContent=t("nav_make");
 $("nav-upload").textContent=t("nav_upload");
 $("nav-templates").textContent=t("nav_templates");
 $("nav-guide").textContent=t("nav_guide");
 $("h-title").textContent=t("title");$("h-sub").textContent=t("sub");
 $("prompt").placeholder=t("prompt_ph");
 $("gen").textContent=t("generate");
 $("dl").textContent=openedName?t("upload_save"):t("download");
 $("style-label").textContent=t("style");
 $("chart-label").textContent=t("chart");
 $("rows-label").textContent=t("rows");
 $("c-bar").textContent=t("chart_bar");
 $("c-line").textContent=t("chart_line");
 $("c-pie").textContent=t("chart_pie");
 $("c-none").textContent=t("chart_none");
 $("paste-label").textContent=t("paste_label");
 $("paste").placeholder=t("paste_ph");
 $("gen-csv").textContent=t("from_data");
 $("privacy").textContent=t("privacy");
 $("upd").textContent=t("check_update");
 $("upload-title").textContent=t("upload_title");
 $("upload-sub").textContent=t("upload_sub");
 $("upload-drop").textContent=t("upload_drop");
 $("upload-hint").textContent=t("upload_hint");
 $("upload-choose").textContent=t("upload_choose");
 $("open-file").textContent=t("nav_upload");
 $("tpl-title").textContent=t("nav_templates");
 $("tpl-sub").textContent=t("templates_sub");
 $("tpl-search").placeholder=t("search_templates");
 $("guide-title").textContent=t("nav_guide");
 $("g1").textContent=t("guide1");$("g2").textContent=t("guide2");
 $("g3").textContent=t("guide3");$("g4").textContent=t("grid_hint");
 $("grid-hint").textContent=t("grid_hint");
 $("engine").textContent=state.model?t("model_ready")+" · "+state.model
   :t("model_none");
 if(doc){buildToolbar();renderAll()}
 renderTemplates()}
$("upd").onclick=async()=>{try{const d=await api("/api/update",{});
 if(d.update){$("banner").style.display="";
  $("banner").innerHTML=t("new_version")+" v"+d.latest+
  ' <button class="btn" id="dl-upd">'+t("download_update")+"</button>";
  $("dl-upd").onclick=()=>api("/api/update/download",{})}
 else $("status").textContent=t("up_to_date")}catch(e){}};
const selLang=$("lang");LANGS.forEach(([v,n])=>{
 const o=document.createElement("option");
 o.value=v;o.textContent=n;selLang.appendChild(o)});
selLang.onchange=()=>{lang=selLang.value;applyLang()};
chips($("chips"));
fetch("/api/state").then(r=>r.json()).then(d=>{state=d;applyLang();
 let restored=false;
 try{const saved=localStorage.getItem("ai-sheet-doc");
  if(saved){const parsed=JSON.parse(saved);
   if(parsed&&parsed.sheets&&parsed.sheets.length){
    doc=parsed;sheetIdx=0;sel={r:4,c:0};
    $("editor").style.display="";$("dl").disabled=false;
    buildToolbar();renderAll();restored=true}}}catch(e){}
 if(!restored){if(d.example)$("prompt").value=d.example;generate()}});
applyLang();
const startPage=location.hash.replace("#","");
if(["upload","templates","guide"].includes(startPage))show(startPage);
setInterval(()=>fetch("/api/ping").catch(()=>{}),4000);
</script></body></html>
"""
