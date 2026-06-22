import { useState, useEffect, useRef, useCallback, useMemo } from "react";
import * as XLSX from "xlsx";
import {
  Upload, FileText, FileSpreadsheet, Table2, Columns, BookOpen, Download,
  ChevronRight, Check, X, AlertTriangle, RefreshCw, Eye, ArrowRightLeft,
  Pencil, Trash2, Plus, Globe, Map, Calendar, Hash, Type, ToggleLeft,
  FolderOpen, Layers, SplitSquareHorizontal, Merge, Info, RotateCcw,
  CheckSquare, Square, ArrowUp, ArrowDown, FileDown, Loader2, Sparkles
} from "lucide-react";

// ══════════════════════════════════════════════════════════════════════════════
// ENCODAGE
// ══════════════════════════════════════════════════════════════════════════════
const ENCODINGS = [
  { label: "UTF-8", value: "UTF-8" },
  { label: "UTF-8 avec BOM", value: "UTF-8-BOM" },
  { label: "UTF-16 LE", value: "UTF-16LE" },
  { label: "UTF-16 BE", value: "UTF-16BE" },
  { label: "Latin-1 / ISO-8859-1", value: "ISO-8859-1" },
  { label: "Windows-1252 (ANSI)", value: "windows-1252" },
  { label: "MacRoman", value: "macintosh" },
];

function detectEncoding(buffer) {
  const b = new Uint8Array(buffer);
  if (b[0]===0xEF&&b[1]===0xBB&&b[2]===0xBF) return {enc:"UTF-8",hasBOM:true,confidence:"BOM UTF-8"};
  if (b[0]===0xFF&&b[1]===0xFE) return {enc:"UTF-16LE",hasBOM:true,confidence:"BOM UTF-16 LE"};
  if (b[0]===0xFE&&b[1]===0xFF) return {enc:"UTF-16BE",hasBOM:true,confidence:"BOM UTF-16 BE"};
  let utf8=0,lat=0; const n=Math.min(b.length,4000); let i=0;
  while(i<n){
    const c=b[i];
    if(c===0x00) return {enc:"UTF-16LE",hasBOM:false,confidence:"Octets nuls → UTF-16"};
    if(c<0x80){i++;continue;}
    let sl=0;
    if((c&0xE0)===0xC0)sl=2; else if((c&0xF0)===0xE0)sl=3; else if((c&0xF8)===0xF0)sl=4;
    if(sl>0){let ok=true;for(let j=1;j<sl&&i+j<n;j++)if((b[i+j]&0xC0)!==0x80){ok=false;break;}
      if(ok){utf8+=sl;i+=sl;continue;}}
    if(c>=0x80&&c<=0xFF)lat++;i++;
  }
  if(utf8>0&&lat===0) return {enc:"UTF-8",hasBOM:false,confidence:`UTF-8 (score ${utf8})`};
  if(lat>utf8){const w=[...b.slice(0,n)].some(x=>x>=0x80&&x<=0x9F);
    return w?{enc:"windows-1252",hasBOM:false,confidence:`Windows-1252 (${lat} oct.)`}
            :{enc:"ISO-8859-1",hasBOM:false,confidence:`Latin-1 (${lat} oct.)`};}
  return {enc:"UTF-8",hasBOM:false,confidence:"ASCII / UTF-8"};
}

function decodeBuffer(buffer,enc){
  try{return new TextDecoder(enc==="UTF-8-BOM"?"UTF-8":enc).decode(buffer);}
  catch{return new TextDecoder("UTF-8").decode(buffer);}
}

function encodeText(text,enc){
  const e=new TextEncoder().encode(text);
  if(enc==="UTF-8-BOM"){const bom=new Uint8Array([0xEF,0xBB,0xBF]),r=new Uint8Array(bom.length+e.length);r.set(bom);r.set(e,bom.length);return r.buffer;}
  return e.buffer;
}

// ══════════════════════════════════════════════════════════════════════════════
// CSV
// ══════════════════════════════════════════════════════════════════════════════
function detectDelimiter(text){
  const line=(text.replace(/^\uFEFF/,"").split(/\r?\n/)[0])||"";
  const c={",":0,";":0,"\t":0,"|":0};let inQ=false;
  for(const ch of line){if(ch==='"'){inQ=!inQ;continue;}if(!inQ&&ch in c)c[ch]++;}
  return Object.entries(c).sort((a,b)=>b[1]-a[1])[0][0];
}

function parseCSV(text,delim){
  const rows=text.replace(/^\uFEFF/,"").trim().split(/\r?\n/);
  return rows.map(line=>{
    const cells=[];let cur="",inQ=false;
    for(let i=0;i<line.length;i++){
      const c=line[i];
      if(c==='"'){inQ=!inQ;continue;}
      if(c===delim&&!inQ){cells.push(cur.trim());cur="";continue;}
      cur+=c;
    }
    cells.push(cur.trim());return cells;
  });
}

function toCSV(rows,delim){
  return rows.map(row=>row.map(cell=>{
    const s=String(cell??"");
    return s.includes(delim)||s.includes('"')||s.includes("\n")?`"${s.replace(/"/g,'""')}"`:s;
  }).join(delim)).join("\n");
}

// ══════════════════════════════════════════════════════════════════════════════
// DÉTECTION DE TYPES
// ══════════════════════════════════════════════════════════════════════════════
const DATE_PATTERNS = [
  // Avec heure (à tester EN PREMIER pour éviter confusion avec dates seules)
  { re:/^\d{2}\/\d{2}\/\d{4}\s+\d{2}:\d{2}/,      fmt:"dd/mm/yyyy HH:MM" },
  { re:/^\d{4}-\d{2}-\d{2}\s+\d{2}:\d{2}/,          fmt:"yyyy-mm-dd HH:MM" },
  { re:/^\d{2}\/\d{2}\/\d{4}\s+\d{2}:\d{2}:\d{2}/, fmt:"dd/mm/yyyy HH:MM:SS" },
  { re:/^\d{4}-\d{2}-\d{2}T/,                           fmt:"ISO 8601"   },
  // Dates seules
  { re:/^\d{4}-\d{2}-\d{2}$/,          fmt:"yyyy-mm-dd" },
  { re:/^\d{2}\/\d{2}\/\d{4}$/,      fmt:"dd/mm/yyyy" },
  { re:/^\d{2}-\d{2}-\d{4}$/,          fmt:"dd-mm-yyyy" },
  { re:/^\d{2}\.\d{2}\.\d{4}$/,      fmt:"dd.mm.yyyy" },
  { re:/^\d{2}\/\d{2}\/\d{2}$/,      fmt:"dd/mm/yy"   },
  { re:/^\d{1,2}\/\d{1,2}\/\d{4}$/,  fmt:"d/m/yyyy"   },
  { re:/^\d{4}\/\d{2}\/\d{2}$/,      fmt:"yyyy/mm/dd" },
];

const BOOL_VALUES = new Set(["true","false","oui","non","yes","no","1","0","vrai","faux"]);

function detectColType(values){
  const vals = values.map(v => String(v ?? "").trim()).filter(v => v !== "");
  if(vals.length === 0) return "vide";
  const sample = vals.slice(0, 100);
  const pct = n => n / sample.length;

  // Booléen : >= 90% des valeurs reconnues
  const boolCount = sample.filter(v => BOOL_VALUES.has(v.toLowerCase())).length;
  if(pct(boolCount) >= 0.9) return "booléen";

  // Date : pattern couvrant >= 80% des valeurs non-vides
  for(const {re,fmt} of DATE_PATTERNS){
    const matched = sample.filter(v => re.test(v)).length;
    if(pct(matched) >= 0.8) return `date:${fmt}`;
  }

  // Numérique : >= 90%
  const numRe = /^-?[\d\s]+([\.\,]\d+)?$/;
  const numCount = sample.filter(v => numRe.test(v.replace(/\s/g,""))).length;
  if(pct(numCount) >= 0.9) return "numérique";

  return "texte";
}

function detectAllTypes(rows){
  if(rows.length < 2) return [];
  const headers = rows[0];
  return headers.map((_, ci) => {
    const vals = rows.slice(1).map(r => r[ci] ?? "");
    return detectColType(vals);
  });
}

// ══════════════════════════════════════════════════════════════════════════════
// REFORMATAGE DE DATE
// ══════════════════════════════════════════════════════════════════════════════
const DATE_FORMATS = [
  "yyyy-mm-dd","dd/mm/yyyy","mm/dd/yyyy","dd-mm-yyyy","dd.mm.yyyy",
  "yyyy/mm/dd","dd/mm/yy","dd/mm/yyyy HH:MM","dd/mm/yyyy HH:MM:SS",
  "yyyy-mm-dd HH:MM","ISO 8601",
];

function parseDateValue(val, fmt){
  val = val.trim();
  let y,m,d;
  if(fmt==="ISO 8601") return new Date(val);
  // Formats avec heure : extraire seulement la partie date
  if(fmt==="dd/mm/yyyy HH:MM"||fmt==="dd/mm/yyyy HH:MM:SS"){
    const datePart=val.split(/\s+/)[0]||val;
    const p=datePart.split("/");d=p[0];m=p[1];y=p[2];
  } else if(fmt==="yyyy-mm-dd HH:MM"){
    const datePart=val.split(/\s+/)[0]||val;
    const p=datePart.split("-");y=p[0];m=p[1];d=p[2];
  } else if(fmt==="yyyy-mm-dd"){[y,m,d]=val.split("-");}
  else if(fmt==="yyyy/mm/dd"){[y,m,d]=val.split("/");}
  else if(fmt==="dd/mm/yyyy"||fmt==="dd/mm/yy"){const p=val.split("/");d=p[0];m=p[1];y=p[2];if(y&&y.length===2)y="20"+y;}
  else if(fmt==="mm/dd/yyyy"){const p=val.split("/");m=p[0];d=p[1];y=p[2];}
  else if(fmt==="dd-mm-yyyy"){const p=val.split("-");d=p[0];m=p[1];y=p[2];}
  else if(fmt==="dd.mm.yyyy"){const p=val.split(".");d=p[0];m=p[1];y=p[2];}
  else if(fmt==="d/m/yyyy"){const p=val.split("/");d=p[0];m=p[1];y=p[2];}
  if(!y||!m||!d) return null;
  const dt=new Date(+y,+m-1,+d);
  return isNaN(dt.getTime())?null:dt;
}

function formatDate(dt, fmt){
  if(!dt) return "";
  const pad=n=>String(n).padStart(2,"0");
  const y=dt.getFullYear(),m=pad(dt.getMonth()+1),d=pad(dt.getDate());
  const yy=String(y).slice(-2);
  if(fmt==="yyyy-mm-dd") return `${y}-${m}-${d}`;
  if(fmt==="dd/mm/yyyy") return `${d}/${m}/${y}`;
  if(fmt==="mm/dd/yyyy") return `${m}/${d}/${y}`;
  if(fmt==="dd-mm-yyyy") return `${d}-${m}-${y}`;
  if(fmt==="dd.mm.yyyy") return `${d}.${m}.${y}`;
  if(fmt==="yyyy/mm/dd") return `${y}/${m}/${d}`;
  if(fmt==="dd/mm/yy")   return `${d}/${m}/${yy}`;
  if(fmt==="ISO 8601")   return dt.toISOString();
  return `${y}-${m}-${d}`;
}

function convertDateCol(rows, colIdx, fromFmt, toFmt){
  return rows.map((row, ri) => {
    if(ri===0) return row;
    const val = row[colIdx] ?? "";
    if(!val) return row;
    const dt = parseDateValue(val, fromFmt);
    const newVal = dt ? formatDate(dt, toFmt) : val;
    const newRow = [...row]; newRow[colIdx] = newVal; return newRow;
  });
}

// ══════════════════════════════════════════════════════════════════════════════
// GÉO
// ══════════════════════════════════════════════════════════════════════════════
function detectGeoColumns(headers){
  const hi=headers.map(h=>h.toLowerCase().replace(/[^a-z0-9_]/g,""));
  // Latitude : y_wgs84, lat, latitude — mais PAS x_wgs84 (qui est longitude)
  const latKeys=["latitude","lat_dd","lat"];
  const lonKeys=["longitude","lon_dd","lng","lon"];
  const wgsKeys=["wgs84","wgs"];

  // Chercher d'abord les colonnes wgs84 explicites
  const xwgs=hi.findIndex(h=>h.startsWith("x")&&wgsKeys.some(k=>h.includes(k)));
  const ywgs=hi.findIndex(h=>h.startsWith("y")&&wgsKeys.some(k=>h.includes(k)));

  // Si on trouve x_wgs84 et y_wgs84 : x=longitude, y=latitude (convention géographique)
  if(xwgs>=0&&ywgs>=0){
    const nameI=hi.findIndex(h=>["nom_station","nom_com","name","label","titre","title","station"].some(k=>h.includes(k)));
    return{latI:ywgs,lonI:xwgs,nameI};
  }

  // Sinon : détection classique
  const f=(keys)=>hi.findIndex(h=>keys.some(k=>h===k||h.startsWith(k)));
  const latI=f(latKeys);
  const lonI=f(lonKeys);
  const nameI=hi.findIndex(h=>["nom","name","label","titre","title"].some(k=>h.includes(k)));
  return{latI,lonI,nameI};
}

function toGeoJSON(rows,latI,lonI){
  const[headers,...data]=rows;
  const features=data.map(row=>{
    const lat=parseFloat(row[latI]),lon=parseFloat(row[lonI]);
    if(isNaN(lat)||isNaN(lon))return null;
    const props={};headers.forEach((h,i)=>{props[h]=row[i]??"";});
    return{type:"Feature",geometry:{type:"Point",coordinates:[lon,lat]},properties:props};
  }).filter(Boolean);
  return JSON.stringify({type:"FeatureCollection",features},null,2);
}

function toKML(rows,latI,lonI,nameI){
  const[headers,...data]=rows;
  const pm=data.map(row=>{
    const lat=parseFloat(row[latI]),lon=parseFloat(row[lonI]);
    if(isNaN(lat)||isNaN(lon))return"";
    const name=nameI>=0?(row[nameI]??""):"";
    const desc=headers.map((h,i)=>`${h}: ${row[i]??""}`).join("&#10;");
    return`    <Placemark>\n      <name>${name}</name>\n      <description>${desc}</description>\n      <Point><coordinates>${lon},${lat},0</coordinates></Point>\n    </Placemark>`;
  }).filter(Boolean).join("\n");
  return`<?xml version="1.0" encoding="UTF-8"?>\n<kml xmlns="http://www.opengis.net/kml/2.2">\n  <Document>\n${pm}\n  </Document>\n</kml>`;
}

// ══════════════════════════════════════════════════════════════════════════════
// EXPORT TABLEUR
// ══════════════════════════════════════════════════════════════════════════════
function exportSpreadsheet(rows, dictEntries, filename, format){
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(rows);
  XLSX.utils.book_append_sheet(wb, ws, "Données");
  if(dictEntries && dictEntries.length > 0){
    const dr=[["Colonne","Description","Type","Unité","Valeurs autorisées","Remarques"],
      ...dictEntries.map(e=>[e.colonne,e.description,e.type,e.unite,e.valeurs,e.remarques])];
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(dr), "Dictionnaire");
  }
  XLSX.writeFile(wb, filename, { bookType: format });
}

// ══════════════════════════════════════════════════════════════════════════════
// DICTIONNAIRE
// ══════════════════════════════════════════════════════════════════════════════
function parseDictionary(text, ext){
  if(ext==="json"){
    try{
      const data=JSON.parse(text);
      if(Array.isArray(data)){
        const kc=["colonne","column","champ","field","nom","name"].find(k=>data[0]?.[k]!==undefined);
        return data.map(row=>({
          colonne:row[kc]??row[Object.keys(row)[0]]??"",
          description:row.description??row.desc??"",
          type:row.type??"",unite:row.unite??row.unit??"",
          valeurs:row.valeurs??row.values??"",remarques:row.remarques??row.notes??"",
        }));
      }
      return Object.entries(data).map(([k,v])=>({
        colonne:k,description:typeof v==="string"?v:(v.description??""),
        type:typeof v==="object"?(v.type??""):"",unite:typeof v==="object"?(v.unite??""):"",
        valeurs:typeof v==="object"?(v.valeurs??""):"",remarques:typeof v==="object"?(v.remarques??""):"",
      }));
    }catch{return[];}
  }
  if(ext==="csv"){
    const rows=parseCSV(text,detectDelimiter(text));
    if(rows.length<2)return[];
    const h=rows[0].map(x=>x.toLowerCase().trim());
    const idx=keys=>{for(const k of keys){const i=h.indexOf(k);if(i>=0)return i;}return-1;};
    const iC=idx(["colonne","column","champ","field","nom","name"]);
    const iD=idx(["description","desc","libelle","libellé","definition","définition"]);
    const iT=idx(["type","type_donnee"]);const iU=idx(["unite","unité","unit"]);
    const iV=idx(["valeurs","values","modalites","modalités"]);const iR=idx(["remarques","notes","remarque"]);
    return rows.slice(1).filter(r=>r.some(Boolean)).map(row=>({
      colonne:iC>=0?row[iC]??"":"",description:iD>=0?row[iD]??"":"",
      type:iT>=0?row[iT]??"":"",unite:iU>=0?row[iU]??"":"",
      valeurs:iV>=0?row[iV]??"":"",remarques:iR>=0?row[iR]??"":"",
    }));
  }
  // Texte brut : heuristique "champ : description"
  const lines=text.split(/\r?\n/).map(l=>l.trim()).filter(Boolean);
  return lines.map(line=>{
    const m=line.match(/^([A-Za-z_][A-Za-z0-9_\-\s]{1,40}?)\s*[:\–\-]\s*(.+)$/);
    return m?{colonne:m[1].trim(),description:m[2].trim(),type:"",unite:"",valeurs:"",remarques:""}:null;
  }).filter(Boolean);
}

// ── Chargement de PDF.js depuis cdnjs ──────────────────────────────────────
const PDFJS_VER = "3.4.120";
const PDFJS_CDN = `https://cdnjs.cloudflare.com/ajax/libs/pdf.js/${PDFJS_VER}`;

function loadPDFJS(){
  return new Promise((resolve,reject)=>{
    if(window.pdfjsLib){resolve(window.pdfjsLib);return;}
    const s=document.createElement("script");
    s.src=`${PDFJS_CDN}/pdf.min.js`;
    s.onload=()=>{
      // Désactiver le worker (évite les problèmes CORS dans l'artifact)
      window.pdfjsLib.GlobalWorkerOptions.workerSrc = "";
      window.pdfjsLib.disableWorker = true;
      resolve(window.pdfjsLib);
    };
    s.onerror=()=>reject(new Error(`Impossible de charger PDF.js depuis cdnjs`));
    document.head.appendChild(s);
  });
}

// ── Extraction du texte d'un PDF (Uint8Array) ─────────────────────────────
async function extractPDFText(uint8){
  const pdfjs=await loadPDFJS();
  // Toujours passer une copie fraîche pour éviter la détachment du buffer
  const copy=new Uint8Array(uint8);
  const pdf=await pdfjs.getDocument({data:copy}).promise;
  let fullText="";
  for(let i=1;i<=pdf.numPages;i++){
    const page=await pdf.getPage(i);
    const content=await page.getTextContent();
    const byY={};
    content.items.forEach(item=>{
      if(!item.str)return;
      const y=Math.round(item.transform[5]);
      if(!byY[y])byY[y]=[];
      byY[y].push({x:item.transform[4],text:item.str});
    });
    Object.keys(byY).map(Number).sort((a,b)=>b-a).forEach(y=>{
      const line=byY[y].sort((a,b)=>a.x-b.x).map(i=>i.text).join(" ").trim();
      if(line)fullText+=line+"\n";
    });
    fullText+="\n";
  }
  return fullText;
}

// ── Parser spécialisé pour PDF dictionnaire ────────────────────────────────
// Reconnaît les noms de champs (snake_case ou identifiants) en début de ligne
// suivis d'une description, en ignorant les lignes de titre/entête
function parsePDFDictText(text){
  const entries=[];
  const lines=text.split(/\n/).map(l=>l.trim()).filter(Boolean);

  // Mots clés à ignorer (entêtes de tableau, titres de section)
  const skipRe=/^(Champ|Description|Valeurs|possible|Air Pays|Page |Dictionnaire|Source|Mesures|Période|Département|Produit|■|Note sur)/i;

  // Pattern de champ : commence par un identifiant snake_case ou minuscules_underscores
  // suivi d'un espace et du début de la description
  const fieldRe=/^([a-z][a-z0-9_]{1,40}(?:\s*\([^)]{1,20}\))?)\s+(.{10,})/;

  // Collecter les sections (identifiées par ■)
  let currentSection="";

  for(let i=0;i<lines.length;i++){
    const line=lines[i];

    // Détecter les sections
    if(line.startsWith("■")){currentSection=line.replace(/^■\s*/,"").trim();continue;}
    if(skipRe.test(line))continue;

    const m=line.match(fieldRe);
    if(!m)continue;

    const fieldName=m[1].trim();
    let description=m[2].trim();

    // Récupérer les lignes suivantes si elles ressemblent à une suite de description
    // (ne commencent pas par un nouveau champ)
    let valeurs="";
    let j=i+1;
    while(j<lines.length){
      const next=lines[j].trim();
      if(!next||skipRe.test(next)||next.match(/^[a-z][a-z0-9_]{2,}\s+/))break;
      // Lignes de valeurs possibles (contiennent | ou commencent par Ex :)
      if(next.includes("|")||next.startsWith("Ex :")||next.startsWith("Format :")){
        valeurs+=(valeurs?" ":"")+next;
        j++;
      } else if(next.length>5&&!next.match(/^[A-Z]{2,}/)){
        description+=" "+next;
        j++;
      } else break;
    }
    i=j-1;

    // Détecter l'unité depuis la description
    let unite="";
    const uniteM=description.match(/(?:en|unit[eé]\s*:)\s*(µg\/m[³3]|mg\/m[³3]|m[èe]tres?|degrés?|%)/i);
    if(uniteM)unite=uniteM[1];

    // Détecter le type depuis la description
    let type="texte";
    if(/nombre|décimal|numérique|concentration|coordonn/i.test(description))type="numérique";
    else if(/vrai|faux|true|false|booléen/i.test(description+valeurs))type="booléen";
    else if(/date|format\s*:|jj\/mm/i.test(description+valeurs))type="date";

    entries.push({colonne:fieldName,description:description.trim(),type,unite,valeurs:valeurs.trim(),remarques:currentSection});
  }
  return entries;
}

// ══════════════════════════════════════════════════════════════════════════════
// TÉLÉCHARGEMENT
// ══════════════════════════════════════════════════════════════════════════════
function dlBuffer(buffer,name,mime){
  const url=URL.createObjectURL(new Blob([buffer],{type:mime}));
  const a=document.createElement("a");
  a.href=url; a.download=name;
  a.style.display="none";
  document.body.appendChild(a);
  a.click();
  setTimeout(()=>{ document.body.removeChild(a); URL.revokeObjectURL(url); },200);
}
function dlText(text,name,mime){dlBuffer(new TextEncoder().encode(text).buffer,name,mime);}

// ══════════════════════════════════════════════════════════════════════════════
// NETTOYAGE DES NOMS DE COLONNES (fonction pure, niveau module)
// ══════════════════════════════════════════════════════════════════════════════
function sanitizeColName(name, mode){
  if(!mode||mode==="none") return name;
  let s = name;
  if(mode==="strict"){
    s = s.normalize("NFD").replace(/[̀-ͯ]/g,""); // supprimer accents
    s = s.toLowerCase();
    s = s.replace(/[^a-z0-9]+/g,"_");
    s = s.replace(/^_+|_+$/g,"");
  } else {
    // simple : espaces et symboles courants → _
    s = s.replace(/[\s()\[\]{}.,:;!?@#$%^&*+=<>'"~-]+/g,"_");
    s = s.replace(/^_+|_+$/g,"");
  }
  return s || name;
}

// ══════════════════════════════════════════════════════════════════════════════
// CONSTANTES
// ══════════════════════════════════════════════════════════════════════════════
const DELIMITERS=[
  {label:"Virgule  ,",value:","},
  {label:"Point-virgule  ;",value:";"},
  {label:"Tabulation  ⇥",value:"\t"},
  {label:"Pipe  |",value:"|"},
];
const DD={",":",",";":";","\t":"⇥","|":"|"};
const TYPE_COLOR={
  "texte":     {bg:"#1a2030",color:"#6080c0",label:"TXT"},
  "numérique": {bg:"#1a2518",color:"#60a860",label:"NUM"},
  "booléen":   {bg:"#201a28",color:"#a060c0",label:"BOOL"},
  "vide":      {bg:"#1a1a1a",color:"#444",   label:"∅"},
};
function typeStyle(t){
  if(t&&t.startsWith("date:")) return {bg:"#201818",color:"#c07050",label:"DATE"};
  return TYPE_COLOR[t]||TYPE_COLOR["texte"];
}

const TABS=["données","colonnes","dictionnaire","export"];
// Pas de JSX au niveau module — composant dédié
function TabIcon({tab}){
  if(tab==="données")      return <Table2 size={13} strokeWidth={2}/>;
  if(tab==="colonnes")     return <Columns size={13} strokeWidth={2}/>;
  if(tab==="dictionnaire") return <BookOpen size={13} strokeWidth={2}/>;
  if(tab==="export")       return <Download size={13} strokeWidth={2}/>;
  return null;
}
const TLABEL={données:"Données",colonnes:"Colonnes",dictionnaire:"Dictionnaire",export:"Export"};

// ══════════════════════════════════════════════════════════════════════════════
// APP
// ══════════════════════════════════════════════════════════════════════════════
export default function DataPermute(){
  const [fileName,setFileName]=useState(null);
  const [rawBuffer,setRawBuffer]=useState(null);
  const [rawText,setRawText]=useState("");
  const [rows,setRows]=useState([]);
  const [colOrder,setColOrder]=useState([]);
  const [colNames,setColNames]=useState([]);
  const [colTypes,setColTypes]=useState([]); // détection auto par colonne source
  const [colTypesOverride,setColTypesOverride]=useState({}); // overrides manuels srcIdx→type

  // Type effectif d'une colonne source (override > auto)
  const getEffectiveType=(si)=>colTypesOverride[si]??colTypes[si]??"texte";

  // date reformatting : map srcIdx → {from, to}
  const [dateFormats,setDateFormats]=useState({});

  const [detectedEnc,setDetectedEnc]=useState(null);
  const [inputEnc,setInputEnc]=useState("UTF-8");
  const [outputEnc,setOutputEnc]=useState("UTF-8");
  const [detectedDelim,setDetectedDelim]=useState(",");
  const [inputDelim,setInputDelim]=useState(",");
  const [outputDelim,setOutputDelim]=useState(";");
  const [outputFormat,setOutputFormat]=useState("csv");
  // Nettoyage des noms de colonnes à l'export : "none" | "simple" | "strict"
  const [colNameSanitize,setColNameSanitize]=useState("none");
  // Renommage automatique colonnes géo pour compatibilité uMap/QGIS
  const [renameGeoForExport,setRenameGeoForExport]=useState(false);
  // Nom personnalisé du fichier exporté (vide = utiliser le nom source)
  const [exportFileName,setExportFileName]=useState("");
  const [geoConfig,setGeoConfig]=useState({latI:-1,lonI:-1,nameI:-1});

  // colonnes
  const [dragCol,setDragCol]=useState(null);
  const [mergeA,setMergeA]=useState(0);
  const [mergeB,setMergeB]=useState(1);
  const [mergeSep,setMergeSep]=useState(" ");
  const [mergeTarget,setMergeTarget]=useState("fusion");
  const [splitCol,setSplitCol]=useState(0);
  const [splitSep,setSplitSep]=useState("-");

  // sélecteur d'onglets tableur
  const [sheetSelectorData,setSheetSelectorData]=useState(null); // {fileName, ext, sheets:[{name,rows}]}
  const [savedSheetData,setSavedSheetData]=useState(null);       // conservé après confirmation
  const [currentSheetName,setCurrentSheetName]=useState("");     // onglet actuellement chargé
  const [selectedSheet,setSelectedSheet]=useState("");

  // dictionnaire
  const [dictEntries,setDictEntries]=useState([]);
  const [dictRawText,setDictRawText]=useState("");
  const [dictLoading,setDictLoading]=useState(false);
  // Candidats PDF : champs détectés avant validation manuelle
  // Structure : [{colonne, description, type, unite, valeurs, remarques, selected, edited}]
  const [dictCandidates,setDictCandidates]=useState(null);
  const [dictPDFBuffer,setDictPDFBuffer]=useState(null); // Uint8Array pour le viewer canvas
  const [dictDragOver,setDictDragOver]=useState(false);
  const dictFileRef=useRef();

  // UI
  const [activeTab,setActiveTab]=useState("données");
  const [step,setStep]=useState("idle");
  const [dragOver,setDragOver]=useState(false);
  const [notification,setNotification]=useState("");
  const fileRef=useRef();

  const notify=msg=>{setNotification(msg);setTimeout(()=>setNotification(""),3200);};

  const initCols=parsed=>{
    const n=parsed[0]?.length??0;
    setColOrder(Array.from({length:n},(_,i)=>i));
    setColNames(parsed[0]?[...parsed[0]]:[]);
  };

  const recomputeTypes=useCallback((parsedRows)=>{
    setColTypes(detectAllTypes(parsedRows));
  },[]);

  // ── Chargement ──
  const loadFile=useCallback(async file=>{
    if(!file)return;
    const ext=file.name.split(".").pop().toLowerCase();
    const isSpreadsheet=["xlsx","xls","ods"].includes(ext);

    // Lire le fichier en ArrayBuffer
    let rawBuf;
    try{ rawBuf=await file.arrayBuffer(); }
    catch(e){ notify("✕ Erreur lecture : "+e.message); return; }

    // ── Détection GZIP : magic bytes 1f 8b ──
    const header=new Uint8Array(rawBuf.slice(0,2));
    const isGzip=header[0]===0x1f&&header[1]===0x8b;
    let buf=rawBuf;
    let wasGzip=false;

    if(isGzip){
      try{
        // DecompressionStream API — disponible dans tous les navigateurs modernes
        const ds=new DecompressionStream("gzip");
        const writer=ds.writable.getWriter();
        const reader=ds.readable.getReader();
        writer.write(new Uint8Array(rawBuf));
        writer.close();
        const chunks=[];
        while(true){
          const {done,value}=await reader.read();
          if(done)break;
          chunks.push(value);
        }
        const total=chunks.reduce((s,c)=>s+c.length,0);
        const decompressed=new Uint8Array(total);
        let offset=0;
        for(const chunk of chunks){ decompressed.set(chunk,offset); offset+=chunk.length; }
        buf=decompressed.buffer;
        wasGzip=true;
      }catch(e){
        notify("✕ Décompression GZIP échouée : "+e.message);
        return;
      }
    }

    if(isSpreadsheet){
      try{
        const wb=XLSX.read(buf,{type:"array"});
        const sheets=wb.SheetNames.map(name=>{
          const ws=wb.Sheets[name];
          const aoa=XLSX.utils.sheet_to_json(ws,{header:1,defval:"",raw:false});
          return {name, rows:aoa.map(row=>row.map(c=>String(c??"").trim()))};
        });
        setSheetSelectorData({fileName:file.name, ext, sheets});
        setSelectedSheet(sheets[0]?.name||"");
        notify(`✓ ${file.name} chargé — ${sheets.length} onglet(s) — choisir un onglet`);
      }catch(err){
        notify("✕ Erreur lecture tableur : "+(err.message||String(err)));
      }
      return;
    }

    // CSV / TSV / TXT (éventuellement décompressé)
    const enc=detectEncoding(buf);
    const text=decodeBuffer(buf,enc.enc);
    const delim=detectDelimiter(text);
    const parsed=parseCSV(text,delim);
    const geo=detectGeoColumns(parsed[0]||[]);
    setFileName(file.name);setRawBuffer(buf);setRawText(text);setRows(parsed);
    setDetectedEnc(enc);setInputEnc(enc.enc);setOutputEnc(enc.enc);
    setDetectedDelim(delim);setInputDelim(delim);
    setOutputDelim(delim===";"?",":";");
    setGeoConfig(geo);initCols(parsed);recomputeTypes(parsed);
    setDateFormats({});setColTypesOverride({});setDictCandidates(null);setDictPDFBuffer(null);
    setSavedSheetData(null);setCurrentSheetName("");setRenameGeoForExport(false);setExportFileName("");
    setStep("loaded");setActiveTab("données");
    const gzipNote=wasGzip?" · GZIP décompressé":"";
    notify(`✓ ${file.name} — ${parsed.length-1} lignes · ${DD[delim]} · ${enc.confidence}${gzipNote}`);
  },[]);

  // Confirmer la sélection d'un onglet tableur
  const confirmSheet=(sheetName)=>{
    const src=sheetSelectorData||savedSheetData;
    if(!src)return;
    const sheet=src.sheets.find(s=>s.name===sheetName);
    if(!sheet)return;
    const parsed=sheet.rows;
    const geo=detectGeoColumns(parsed[0]||[]);
    const fakeEnc={enc:"UTF-8",hasBOM:false,confidence:`${src.ext.toUpperCase()} — onglet "${sheetName}"`};
    setFileName(src.fileName);setRawBuffer(null);setRawText("");setRows(parsed);
    setDetectedEnc(fakeEnc);setInputEnc("UTF-8");setOutputEnc("UTF-8");
    setDetectedDelim(",");setInputDelim(",");setOutputDelim(";");
    setGeoConfig(geo);initCols(parsed);recomputeTypes(parsed);
    setDateFormats({});setColTypesOverride({});setDictCandidates(null);setDictPDFBuffer(null);
    setSavedSheetData(src);        // conserver pour pouvoir re-ouvrir
    setCurrentSheetName(sheetName);
    setSheetSelectorData(null);
    setStep("loaded");setActiveTab("données");
    notify(`✓ Onglet "${sheetName}" — ${parsed.length-1} lignes · ${parsed[0]?.length} colonnes`);
  };

  // Tout effacer — retour à l'état initial
  const resetAll=()=>{
    setFileName(null);setRawBuffer(null);setRawText("");setRows([]);
    setColOrder([]);setColNames([]);setColTypes([]);setColTypesOverride({});
    setDetectedEnc(null);setInputEnc("UTF-8");setOutputEnc("UTF-8");
    setDetectedDelim(",");setInputDelim(",");setOutputDelim(";");
    setGeoConfig({latI:-1,lonI:-1,nameI:-1});
    setDateFormats({});setDictCandidates(null);setDictPDFBuffer(null);
    setSheetSelectorData(null);setSavedSheetData(null);setCurrentSheetName("");
    setStep("idle");setActiveTab("données");
    notify("✓ Fichier source effacé");
  };

  const changeInputEnc=enc=>{
    setInputEnc(enc);if(!rawBuffer)return;
    const text=decodeBuffer(rawBuffer,enc);
    setRawText(text);const p=parseCSV(text,inputDelim);
    setRows(p);setGeoConfig(detectGeoColumns(p[0]||[]));initCols(p);recomputeTypes(p);
  };

  const reparse=delim=>{
    const p=parseCSV(rawText,delim);
    setRows(p);setGeoConfig(detectGeoColumns(p[0]||[]));initCols(p);recomputeTypes(p);
  };

  // ── Vue finale avec conversions de dates et filtre colonnes ──
  const getFinalRows=useCallback((sanitizeMode, geoRename)=>{
    const mode=sanitizeMode??colNameSanitize;
    const doGeoRename=geoRename??renameGeoForExport;
    let r=rows;
    // Appliquer les conversions de dates
    Object.entries(dateFormats).forEach(([srcIdxStr,{from,to}])=>{
      const si=parseInt(srcIdxStr);
      if(from&&to&&from!==to) r=convertDateCol(r,si,from,to);
    });
    // Filtrer + renommer colonnes (+ sanitize + renommage géo)
    return r.map((row,ri)=>
      colOrder.map(ci=>{
        const rawName=colNames[ci]??rows[0][ci]??`col_${ci}`;
        if(ri!==0) return row[ci]??"";
        let name=sanitizeColName(rawName,mode);
        // Renommage géo : x_wgs*/y_wgs* → Longitude/Latitude
        if(doGeoRename){
          const lo=name.toLowerCase();
          if(ci===geoConfig.latI||lo==="y_wgs84"||lo==="y_wgs"||lo==="latitude_wgs84") name="Latitude";
          else if(ci===geoConfig.lonI||lo==="x_wgs84"||lo==="x_wgs"||lo==="longitude_wgs84") name="Longitude";
        }
        return name;
      })
    );
  },[rows,colOrder,colNames,dateFormats,colNameSanitize,renameGeoForExport,geoConfig]);

  const orderedHeaders=colOrder.map(i=>colNames[i]??rows[0]?.[i]??`col_${i}`);

  // ── Aperçu texte (pour Données et Export) ──
  const dataPreview=useMemo(()=>{
    if(!rows.length)return"";
    const preview=[orderedHeaders,...rows.slice(1,9).map(row=>colOrder.map(i=>row[i]??""))];
    return toCSV(preview,inputDelim);
  },[rows,colOrder,colNames,inputDelim]);

  const exportPreview=useMemo(()=>{
    if(!rows.length)return"";
    const fr=getFinalRows();
    if(outputFormat==="csv") return toCSV(fr,outputDelim).split("\n").slice(0,10).join("\n");
    if(outputFormat==="json"){
      const[h,...d]=fr;
      return JSON.stringify(d.slice(0,5).map(row=>{const o={};h.forEach((k,i)=>{o[k]=row[i]??"";});return o;}),null,2).slice(0,800)+"…";
    }
    if(outputFormat==="geojson"){const gi=colOrder.indexOf(geoConfig.latI),ni=colOrder.indexOf(geoConfig.lonI);return toGeoJSON(fr,gi,ni).slice(0,800)+"…";}
    if(outputFormat==="kml"){const gi=colOrder.indexOf(geoConfig.latI),ni=colOrder.indexOf(geoConfig.lonI),nmi=geoConfig.nameI>=0?colOrder.indexOf(geoConfig.nameI):-1;return toKML(fr,gi,ni,nmi).slice(0,600)+"…";}

    return "";
  },[rows,colOrder,colNames,dateFormats,colNameSanitize,renameGeoForExport,outputFormat,outputDelim,geoConfig,dictEntries]);

  // ── Manipulation colonnes ──
  const moveCol=(oi,dir)=>{
    const next=oi+dir;if(next<0||next>=colOrder.length)return;
    setColOrder(p=>{const a=[...p];[a[oi],a[next]]=[a[next],a[oi]];return a;});
  };
  const deleteCol=oi=>{ setColOrder(p=>p.filter((_,i)=>i!==oi));notify("Colonne supprimée"); };
  const renameCol=(oi,v)=>{ const si=colOrder[oi]; setColNames(p=>{const n=[...p];n[si]=v;return n;}); };
  const onColDragStart=i=>setDragCol(i);
  const onColDrop=i=>{
    if(dragCol===null||dragCol===i)return;
    setColOrder(p=>{const a=[...p];const[r]=a.splice(dragCol,1);a.splice(i,0,r);return a;});
    setDragCol(null);
  };

  const mergeCols=()=>{
    if(mergeA===mergeB)return notify("Choisir deux colonnes différentes");
    const newRows=rows.map((row,ri)=>{
      const a=row[colOrder[mergeA]]??"",b=row[colOrder[mergeB]]??"";
      return ri===0?[...row,mergeTarget]:[...row,`${a}${mergeSep}${b}`];
    });
    setRows(newRows);
    setColOrder(p=>[...p,newRows[0].length-1]);
    setColNames(p=>[...p,mergeTarget]);
    recomputeTypes(newRows);
    notify(`✓ Colonnes fusionnées → "${mergeTarget}"`);
  };

  const splitColFn=()=>{
    const si=colOrder[splitCol];
    const maxParts=Math.max(...rows.slice(1).map(r=>(r[si]??"").split(splitSep).length));
    const baseName=colNames[si]??rows[0]?.[si]??"col";
    const newRows=rows.map((row,ri)=>{
      if(ri===0) return [...row,...Array.from({length:maxParts},(_,k)=>`${baseName}_${k+1}`)];
      const parts=(row[si]??"").split(splitSep);
      while(parts.length<maxParts)parts.push("");
      return [...row,...parts];
    });
    const addedIdx=Array.from({length:maxParts},(_,k)=>rows[0].length+k);
    setRows(newRows);
    setColOrder(p=>[...p,...addedIdx]);
    setColNames(newRows[0]);
    recomputeTypes(newRows);
    notify(`✓ Colonne scindée en ${maxParts} partie(s)`);
  };

  // ── Date reformatage ──
  const setDateFormat=(srcIdx,key,val)=>{
    setDateFormats(prev=>{
      const cur=prev[srcIdx]||{};
      const effectiveType=getEffectiveType(srcIdx);
      const detectedFrom=effectiveType.startsWith("date:")?effectiveType.replace("date:",""):cur.from??"";
      const updated={...cur,[key]:val};
      if(!updated.from) updated.from=detectedFrom;
      return {...prev,[srcIdx]:updated};
    });
  };

  // ── Export dictionnaire ──
  const exportDict=(fmt)=>{
    const cols=["colonne","description","type","unite","valeurs","remarques"];
    const aoa=[cols,...dictEntries.map(e=>cols.map(k=>e[k]??""))];
    if(fmt==="csv"){
      const csv=aoa.map(r=>r.map(c=>{
        const s=String(c??  "");
        return (s.includes(",")||s.includes('"')||s.includes("\n"))
          ?'"'+s.replace(/"/g,'""')+'"'
          :s;
      }).join(",")).join("\n");
      const buf=new TextEncoder().encode("\uFEFF"+csv).buffer;
      const url=URL.createObjectURL(new Blob([buf],{type:"text/csv;charset=utf-8"}));
      const a=document.createElement("a");a.href=url;a.download="dictionnaire.csv";a.click();URL.revokeObjectURL(url);
    } else {
      const wb=XLSX.utils.book_new();
      const ws=XLSX.utils.aoa_to_sheet(aoa);
      ws["!cols"]=[{wch:20},{wch:50},{wch:12},{wch:10},{wch:40},{wch:30}];
      XLSX.utils.book_append_sheet(wb,ws,"Dictionnaire");
      XLSX.writeFile(wb,"dictionnaire."+fmt,{bookType:fmt});
    }
    notify("✓ Dictionnaire exporté en "+fmt.toUpperCase());
  };

  // ── Dictionnaire ──
  const loadDict=async file=>{
    if(!file)return;
    const ext=file.name.split(".").pop().toLowerCase();

    if(ext==="pdf"){
      setDictLoading(true);
      notify("⏳ Extraction du PDF en cours…");
      try{
        const rawBuf=await file.arrayBuffer();
        // Créer deux copies indépendantes : PDF.js transfère (détache) le buffer original
        const uint8ForText  =new Uint8Array(rawBuf.slice(0));
        const uint8ForViewer=new Uint8Array(rawBuf.slice(0));
        const rawText=await extractPDFText(uint8ForText);
        const entries=parsePDFDictText(rawText);
        setDictRawText(rawText);
        setDictPDFBuffer(uint8ForViewer);
        setDictCandidates(entries.map(e=>({...e,_id:Math.random(),selected:true})));
        notify(`✓ PDF chargé — ${entries.length} champ(s) pré-détectés — sélectionnez dans le viewer`);
      }catch(err){
        console.error("Erreur PDF:",err);
        notify("✕ Erreur PDF : "+(err.message||String(err)));
      }finally{setDictLoading(false);}
      return;
    }

    // CSV / JSON / TXT
    const r=new FileReader();
    r.onload=e=>{
      const text=e.target.result;
      const entries=parseDictionary(text,ext);
      setDictEntries(entries);
      setDictRawText("");
      setDictPDFBuffer(null);
      setDictCandidates(null);
      notify(entries.length>0?`✓ Dictionnaire — ${entries.length} entrée(s)`:"⚠ Aucune entrée détectée");
    };
    r.readAsText(file,"UTF-8");
  };

  const matchDict=col=>dictEntries.find(e=>e.colonne.toLowerCase().trim()===col.toLowerCase().trim());

  // ── Export ──
  const doExport=()=>{
    try{
      const base=exportFileName.trim()||((fileName||"data").replace(/\.[^.]+$/,""));
      const fr=getFinalRows();
      if(!fr||fr.length<1){notify("⚠ Aucune donnée à exporter");return;}
      if(outputFormat==="csv"){
        const csv=toCSV(fr,outputDelim);
        const buf=encodeText(csv,outputEnc);
        dlBuffer(buf,`${base}_converti.csv`,`text/csv;charset=utf-8`);
        notify(`✓ CSV exporté (${outputEnc})`);
      } else if(outputFormat==="json"){
        const[h,...d]=fr;
        const json=JSON.stringify(d.map(row=>{const o={};h.forEach((k,i)=>{o[k]=row[i]??"";});return o;}),null,2);
        dlText(json,`${base}.json`,"application/json;charset=utf-8");
        notify("✓ JSON exporté !");
      } else if(outputFormat==="geojson"){
        const gLatI=colOrder.indexOf(geoConfig.latI);
        const gLonI=colOrder.indexOf(geoConfig.lonI);
        dlText(toGeoJSON(fr,gLatI,gLonI),`${base}.geojson`,"application/geo+json;charset=utf-8");
        notify("✓ GeoJSON exporté !");
      } else if(outputFormat==="kml"){
        const gLatI=colOrder.indexOf(geoConfig.latI);
        const gLonI=colOrder.indexOf(geoConfig.lonI);
        const gNameI=geoConfig.nameI>=0?colOrder.indexOf(geoConfig.nameI):-1;
        dlText(toKML(fr,gLatI,gLonI,gNameI),`${base}.kml`,"application/vnd.google-earth.kml+xml;charset=utf-8");
        notify("✓ KML exporté !");
      } else {
        notify("⚠ Format non géré : "+outputFormat);
      }
    }catch(err){
      console.error("doExport error:",err);
      notify("✕ Erreur export : "+(err.message||String(err)));
    }
  };

  // headers défini en premier (utilisé par canGeo et geoNeedsRename)
  const headers=rows[0]??[];

  // canGeo : les colonnes lat/lon doivent exister dans les headers ET être présentes dans colOrder
  const canGeo = geoConfig.latI >= 0 && geoConfig.lonI >= 0
    && colOrder.includes(geoConfig.latI) && colOrder.includes(geoConfig.lonI);

  // Détection du besoin de renommage : colonnes géo avec noms non-standard pour uMap
  const UMAP_LAT_NAMES = ["lat","latitude"];
  const UMAP_LON_NAMES = ["lon","lng","longitude"];
  const geoNeedsRename = canGeo && (() => {
    const latName=(colNames[geoConfig.latI]??headers[geoConfig.latI]??"").toLowerCase();
    const lonName=(colNames[geoConfig.lonI]??headers[geoConfig.lonI]??"").toLowerCase();
    return !UMAP_LAT_NAMES.includes(latName) || !UMAP_LON_NAMES.includes(lonName);
  })();
  const currentLatName = colNames[geoConfig.latI]??headers[geoConfig.latI]??"";
  const currentLonName = colNames[geoConfig.lonI]??headers[geoConfig.lonI]??"";

  // ══ RENDER ══════════════════════════════════════════════════════════════════
  return (
    <div style={{minHeight:"100vh",background:"#0d0f14",fontFamily:"'IBM Plex Mono','Courier New',monospace",color:"#e8e4d9",position:"relative"}}>
      <div style={{position:"fixed",inset:0,pointerEvents:"none",backgroundImage:"linear-gradient(rgba(255,200,80,0.03) 1px,transparent 1px),linear-gradient(90deg,rgba(255,200,80,0.03) 1px,transparent 1px)",backgroundSize:"40px 40px",zIndex:0}}/>

      {notification&&(
        <div className={`dp-toast${notification.startsWith("✕")?" error":notification.startsWith("⚠")?" warning":" success"}`}>
          {notification.startsWith("✓")?<Check size={14} strokeWidth={2.5} style={{color:"var(--green)",flexShrink:0}}/>
          :notification.startsWith("✕")?<X size={14} strokeWidth={2.5} style={{color:"var(--red)",flexShrink:0}}/>
          :notification.startsWith("⏳")?<Loader2 size={14} className="dp-spin" style={{color:"var(--accent)",flexShrink:0}}/>
          :<Info size={14} strokeWidth={2} style={{color:"var(--accent)",flexShrink:0}}/>}
          <span style={{fontFamily:"var(--font-ui)",lineHeight:1.4}}>{notification.replace(/^[✓✕⚠⏳]\s*/,"")}</span>
        </div>
      )}

      <div className="dp-container" style={{position:"relative",zIndex:1}}>

        {/* Header */}
        <header style={{marginBottom:36}}>
          <div style={{display:"flex",alignItems:"baseline",gap:12,flexWrap:"wrap"}}>
            <h1 className="dp-h1" style={{margin:0,fontSize:"clamp(32px,4.5vw,54px)",fontWeight:200,letterSpacing:"0.18em",fontFamily:"'Inter',system-ui,sans-serif",color:"#ffc850",textTransform:"uppercase"}}>Data Permute</h1>
          </div>
          <div style={{marginTop:14,marginBottom:4,maxWidth:700}}>
            <p style={{margin:"0 0 6px",color:"var(--text)",fontSize:13,fontFamily:"var(--font-ui)",lineHeight:1.6,fontWeight:400}}>
              Outil de transformation de fichiers de données — fonctionne entièrement dans le navigateur.
            </p>
            <p style={{margin:"0 0 6px",color:"var(--text2)",fontSize:12,fontFamily:"var(--font-ui)",lineHeight:1.7}}>
              Importez des <strong style={{color:"var(--text)"}}>CSV, TSV, XLSX, XLS ou ODS</strong>, inspectez et retravaillez les données — changer le délimiteur ou l'encodage, réorganiser ou renommer les colonnes, fusionner ou scinder des champs, convertir des formats de date — puis exportez vers <strong style={{color:"var(--text)"}}>CSV, JSON, GeoJSON ou KML</strong>.
            </p>
            <p style={{margin:0,color:"var(--text2)",fontSize:12,fontFamily:"var(--font-ui)",lineHeight:1.7}}>
              Intègre un module de <strong style={{color:"var(--text)"}}>dictionnaire de données</strong> acceptant CSV, JSON ou PDF, avec un viewer interactif pour sélectionner les champs directement depuis le document.
            </p>
          </div>
          <div style={{marginTop:14,height:2,background:"linear-gradient(90deg,#ffc850,transparent)"}}/>
        </header>

        {/* Zone chargement */}
        <Section label="01" title="Fichier source">
          <DropZone dragOver={dragOver}
            onDragOver={e=>{e.preventDefault();setDragOver(true);}}
            onDragLeave={()=>setDragOver(false)}
            onDrop={e=>{e.preventDefault();setDragOver(false);loadFile(e.dataTransfer.files[0]);}}
            onClick={()=>fileRef.current.click()}>
            <div className="dz-icon">
              {fileName
                ? <FileText size={40} strokeWidth={1.5}/>
                : <Upload size={40} strokeWidth={1.5}/>}
            </div>
            {fileName?(
              <>
                <div className="dz-title" style={{color:"var(--accent)"}}>{fileName}</div>
                <div className="dz-sub">Cliquer pour charger un autre fichier</div>
              </>
            ):(
              <>
                <div className="dz-title">Déposer un fichier ou cliquer pour parcourir</div>
                <div className="dz-sub">Glisser-déposer ou cliquer</div>
                <div className="dz-formats">
                  {["CSV","TSV","XLSX","XLS","ODS","GZ"].map(f=><span key={f} className="dz-fmt">{f}</span>)}
                </div>
              </>
            )}
            <input ref={fileRef} type="file" accept=".csv,.tsv,.txt,.csv.gz,.gz,.xlsx,.xls,.ods" style={{display:"none"}} onChange={e=>loadFile(e.target.files[0])}/>
          </DropZone>
          {step!=="idle"&&detectedEnc&&(
            <div style={{marginTop:12,display:"flex",gap:7,flexWrap:"wrap",alignItems:"center"}}>
              <Pill label="Lignes" value={rows.length-1}/>
              <Pill label="Colonnes" value={colOrder.length}/>
              {detectedEnc.confidence.startsWith("Tableur")||detectedEnc.confidence.match(/^(XLSX|XLS|ODS)/)
                ? <Pill label="Source" value={detectedEnc.confidence} accent/>
                : <><Pill label="Délimiteur" value={DD[detectedDelim]} accent/><Pill label="Encodage" value={detectedEnc.enc} accent/><Pill label="Méthode" value={detectedEnc.confidence}/></>
              }
              {/* Bouton changer d'onglet si tableur */}
              {savedSheetData&&!sheetSelectorData&&(
                <button onClick={()=>{setSheetSelectorData(savedSheetData);setSelectedSheet(currentSheetName);}}
                  style={{...IB,fontSize:10,color:"#ffc850",borderColor:"rgba(255,200,80,0.4)",marginLeft:4}}>
                  ⇄ Changer d'onglet
                </button>
              )}
              {/* Bouton annuler le fichier */}
              {step!=="idle"&&!sheetSelectorData&&(
                <button onClick={resetAll}
                  style={{...IB,fontSize:10,color:"#a06050",marginLeft:"auto"}}>
                  ✕ Annuler le fichier
                </button>
              )}
            </div>
          )}

          {/* ── Sélecteur d'onglets tableur ── */}
          {sheetSelectorData&&(
            <SheetSelector
              data={sheetSelectorData}
              selected={selectedSheet}
              onSelect={setSelectedSheet}
              onConfirm={confirmSheet}
              onCancel={()=>setSheetSelectorData(null)}
            />
          )}
        </Section>

        {/* TABS */}
        {step!=="idle"&&(
          <>
            <div className="dp-tabs">
              {TABS.map(tab=>(
                <button key={tab} onClick={()=>setActiveTab(tab)} className={`dp-tab${activeTab===tab?" active":""}`}>
                  <TabIcon tab={tab}/>
                  {TLABEL[tab]}
                  {tab==="dictionnaire"&&dictEntries.length>0&&<span className="tab-badge">{dictEntries.length}</span>}
                </button>
              ))}
            </div>

            <div className="dp-panel">

              {/* ══ DONNÉES ══ */}
              {activeTab==="données"&&(
                <div className="dp-tab-content">
                  <div className="dp-grid2" style={{marginBottom:18}}>
                    <div>
                      <Label>Délimiteur d'entrée</Label>
                      <select value={inputDelim} onChange={e=>{setInputDelim(e.target.value);reparse(e.target.value);}} className="dp-select">
                        {DELIMITERS.map(o=><option key={o.value} value={o.value}>{o.label}</option>)}
                      </select>
                    </div>
                    <div>
                      <Label>Encodage d'entrée</Label>
                      <select value={inputEnc} onChange={e=>changeInputEnc(e.target.value)} className="dp-select">
                        {ENCODINGS.map(o=><option key={o.value} value={o.value}>{o.label}</option>)}
                      </select>
                    </div>
                  </div>

                  {/* Aperçu tableau avec types */}
                  <Label>Aperçu source — {rows.length-1} lignes × {colOrder.length} colonnes</Label>
                  <div className="dp-table-wrap" style={{marginBottom:16}}>
                    <table className="dp-table">
                      <thead>
                        <tr>
                          {colOrder.map((si,oi)=>{
                            const name=colNames[si]??headers[si]??`col_${si}`;
                            const t=getEffectiveType(si);
                            const ts=typeStyle(t);
                            const entry=matchDict(name);
                            return(
                              <th key={oi} style={{padding:"7px 10px",textAlign:"left",fontWeight:700,background:"#0f1218",borderBottom:"2px solid #ffc850",color:"#ffc850",whiteSpace:"nowrap"}}>
                                <div style={{display:"flex",alignItems:"center",gap:5}}>
                                  <span style={{fontSize:9,background:ts.bg,color:ts.color,padding:"1px 5px",borderRadius:2,fontWeight:700}}>{ts.label}</span>
                                  <span>{name}</span>
                                  {entry&&<span title={entry.description} style={{color:"#80a860",cursor:"help",fontSize:10}}>●</span>}
                                </div>
                              </th>
                            );
                          })}
                        </tr>
                      </thead>
                      <tbody>
                        {rows.slice(1,9).map((row,ri)=>(
                          <tr key={ri} style={{background:ri%2===0?"rgba(255,255,255,0.01)":"transparent"}}>
                            {colOrder.map((ci,oi)=>(
                              <td key={oi} style={{padding:"5px 10px",borderBottom:"1px solid #181c22",color:"#b0a898",maxWidth:160,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}}>
                                {row[ci]??""}
                              </td>
                            ))}
                          </tr>
                        ))}
                      </tbody>
                    </table>
                    {rows.length>9&&<div style={{fontSize:10,color:"#444",padding:"5px 10px"}}>… {rows.length-9} lignes supplémentaires</div>}
                  </div>

                  {/* Aperçu texte brut */}
                  <Label>Aperçu brut (CSV entrant)</Label>
                  <PreviewPre text={dataPreview}/>
                  {dictEntries.length>0&&<div style={{marginTop:6,fontSize:10,color:"#80a860"}}>● = colonne décrite dans le dictionnaire</div>}
                </div>
              )}

              {/* ══ COLONNES ══ */}
              {activeTab==="colonnes"&&(
                <div className="dp-tab-content">
                  <Label>Réorganiser (glisser) · Renommer · Supprimer</Label>
                  <div style={{display:"flex",flexDirection:"column",gap:5,marginBottom:24}}>
                    {colOrder.map((si,oi)=>{
                      const t=getEffectiveType(si);
                      const ts=typeStyle(t);
                      const isDate=t.startsWith("date:");
                      const detectedFmt=isDate?t.replace("date:",""):"";
                      const df=dateFormats[si]||{};
                      return(
                        <div key={oi}>
                          <div draggable onDragStart={()=>onColDragStart(oi)} onDragOver={e=>e.preventDefault()} onDrop={()=>onColDrop(oi)}
                            style={{display:"flex",alignItems:"center",gap:7,background:dragCol===oi?"rgba(255,200,80,0.08)":"rgba(255,255,255,0.02)",border:"1px solid #222",borderRadius:3,padding:"5px 9px",cursor:"grab"}}>
                            <span style={{color:"#333",fontSize:13,userSelect:"none"}}>⣿</span>
                            <span style={{fontSize:9,background:ts.bg,color:ts.color,padding:"1px 5px",borderRadius:2,fontWeight:700,minWidth:30,textAlign:"center"}}>{ts.label}</span>
                            <input value={colNames[si]??headers[si]??""} onChange={e=>renameCol(oi,e.target.value)}
                              style={{flex:1,background:"transparent",border:"none",borderBottom:"1px solid #2a2e36",color:"#e8e4d9",fontFamily:"inherit",fontSize:12,padding:"2px 4px",outline:"none"}}/>
                            {colNames[si]&&colNames[si]!==(headers[si]??"")&&<span style={{fontSize:9,color:"#604080"}}>← {headers[si]}</span>}
                            <button onClick={()=>moveCol(oi,-1)} disabled={oi===0} style={IB}>↑</button>
                            <button onClick={()=>moveCol(oi,1)} disabled={oi===colOrder.length-1} style={IB}>↓</button>
                            <button onClick={()=>deleteCol(oi)} style={{...IB,color:"#a04040"}} title="Supprimer">✕</button>
                          </div>
                          {/* Sélecteur de type manuel */}
                          <div style={{marginLeft:44,marginTop:2,display:"flex",alignItems:"center",gap:8}}>
                            <span style={{fontSize:10,color:"#555"}}>Type :</span>
                            <select value={t} onChange={e=>{
                              const newType=e.target.value;
                              setColTypesOverride(prev=>({...prev,[si]:newType}));
                            }} style={{...SS,width:180,fontSize:10,padding:"2px 6px",background:"#0a0c10"}}>
                              <option value="texte">texte</option>
                              <option value="numérique">numérique</option>
                              <option value="booléen">booléen</option>
                              <option value="vide">vide / ignorer</option>
                              {DATE_FORMATS.map(f=><option key={f} value={`date:${f}`}>date : {f}</option>)}
                            </select>
                            {colTypesOverride[si]&&<span style={{fontSize:9,color:"#8070a0"}}>modifié manuellement</span>}
                            {colTypesOverride[si]&&<button onClick={()=>setColTypesOverride(prev=>{const n={...prev};delete n[si];return n;})} style={{...IB,fontSize:9,padding:"1px 5px",color:"#555"}}>↺ auto</button>}
                          </div>
                          {/* Sous-panneau date */}
                          {isDate&&(
                            <div style={{marginLeft:44,marginTop:3,padding:"8px 12px",background:"rgba(192,112,80,0.06)",border:"1px solid rgba(192,112,80,0.2)",borderRadius:3,display:"flex",alignItems:"center",gap:10,flexWrap:"wrap"}}>
                              <span style={{fontSize:10,color:"#c07050"}}>📅 Format détecté : <strong>{detectedFmt}</strong></span>
                              <span style={{fontSize:10,color:"#666"}}>Convertir :</span>
                              <div style={{display:"flex",alignItems:"center",gap:6}}>
                                <select value={df.from||detectedFmt} onChange={e=>setDateFormat(si,"from",e.target.value)} style={{...SS,width:130,fontSize:10,padding:"3px 6px"}}>
                                  {DATE_FORMATS.map(f=><option key={f} value={f}>{f}</option>)}
                                </select>
                                <span style={{color:"#555",fontSize:12}}>→</span>
                                <select value={df.to||""} onChange={e=>setDateFormat(si,"to",e.target.value)} style={{...SS,width:130,fontSize:10,padding:"3px 6px"}}>
                                  <option value="">— garder tel quel —</option>
                                  {DATE_FORMATS.map(f=><option key={f} value={f}>{f}</option>)}
                                </select>
                              </div>
                              {df.to&&df.to!==df.from&&<span style={{fontSize:10,color:"#80a860"}}>✓ conversion active</span>}
                            </div>
                          )}
                        </div>
                      );
                    })}
                  </div>

                  {/* Fusion */}
                  <div style={{borderTop:"1px solid #1e2228",paddingTop:18,marginBottom:18}}>
                    <Label>Fusionner deux colonnes</Label>
                    <div style={{display:"flex",gap:8,flexWrap:"wrap",alignItems:"flex-end"}}>
                      <MiniSel label="Colonne A" value={mergeA} onChange={setMergeA} options={colOrder.map((si,oi)=>({label:colNames[si]??headers[si],value:oi}))}/>
                      <MiniInput label="Séparateur" value={mergeSep} onChange={setMergeSep} width={60}/>
                      <MiniSel label="Colonne B" value={mergeB} onChange={setMergeB} options={colOrder.map((si,oi)=>({label:colNames[si]??headers[si],value:oi}))}/>
                      <MiniInput label="Nom résultat" value={mergeTarget} onChange={setMergeTarget} width={120}/>
                      <Btn onClick={mergeCols}>Fusionner →</Btn>
                    </div>
                  </div>

                  {/* Scission */}
                  <div style={{borderTop:"1px solid #1e2228",paddingTop:18}}>
                    <Label>Scinder une colonne</Label>
                    <div style={{display:"flex",gap:8,flexWrap:"wrap",alignItems:"flex-end"}}>
                      <MiniSel label="Colonne" value={splitCol} onChange={setSplitCol} options={colOrder.map((si,oi)=>({label:colNames[si]??headers[si],value:oi}))}/>
                      <MiniInput label="Séparateur" value={splitSep} onChange={setSplitSep} width={70}/>
                      <Btn onClick={splitColFn}>Scinder →</Btn>
                    </div>
                  </div>
                </div>
              )}

              {/* ══ DICTIONNAIRE ══ */}
              {activeTab==="dictionnaire"&&(
                <div className="dp-tab-content">
                  {/* Zone de chargement */}
                  {dictCandidates===null&&(
                    <div onDragOver={e=>{e.preventDefault();setDictDragOver(true);}} onDragLeave={()=>setDictDragOver(false)}
                      onDrop={e=>{e.preventDefault();setDictDragOver(false);loadDict(e.dataTransfer.files[0]);}}
                      onClick={()=>!dictLoading&&dictFileRef.current.click()}
                      style={{border:`2px dashed ${dictDragOver?"#ffc850":dictLoading?"#4a3a1a":"#2a2e36"}`,borderRadius:4,padding:"24px 18px",textAlign:"center",cursor:dictLoading?"wait":"pointer",marginBottom:18,background:dictDragOver?"rgba(255,200,80,0.04)":"rgba(255,255,255,0.01)"}}>
                      <div style={{marginBottom:10,color:"var(--accent)",display:"flex",justifyContent:"center"}}>{dictLoading?<Loader2 size={28} className="dp-spin"/>:<BookOpen size={28} strokeWidth={1.5}/>}</div>
                      <div style={{fontSize:11,color:"#aaa"}}>
                        {dictLoading?<span style={{color:"var(--accent)"}}>Extraction du PDF en cours…</span>
                          :dictEntries.length>0?<span style={{color:"#ffc850"}}>{dictEntries.length} entrée(s) — cliquer pour remplacer</span>
                          :"Charger un dictionnaire — CSV · JSON · TXT · PDF"}
                      </div>
                      <div style={{fontSize:10,color:"#555",marginTop:5}}>PDF : viewer interactif — cliquer sur le texte pour composer les champs</div>
                      <input ref={dictFileRef} type="file" accept=".csv,.json,.txt,.pdf" style={{display:"none"}} onChange={e=>loadDict(e.target.files[0])}/>
                    </div>
                  )}

                  {/* ── Viewer PDF interactif ── */}
                  {dictCandidates!==null&&dictPDFBuffer!==null&&(
                    <PDFFieldSelector
                      pdfBuffer={dictPDFBuffer}
                      initialCandidates={dictCandidates}
                      orderedHeaders={orderedHeaders}
                      onConfirm={confirmed=>{
                        setDictEntries(confirmed.map(({_id,...rest})=>rest));
                        setDictCandidates(null);
                        setDictPDFBuffer(null);
                        notify(`✓ ${confirmed.length} champ(s) confirmé(s)`);
                      }}
                      onCancel={()=>{setDictCandidates(null);setDictPDFBuffer(null);}}
                    />
                  )}

                  {/* ── Éditeur tabulaire (mode Modifier / CSV/JSON) ── */}
                  {dictCandidates!==null&&dictPDFBuffer===null&&(
                    <div>
                      <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:10,flexWrap:"wrap",gap:8}}>
                        <div style={{display:"flex",gap:7,alignItems:"center"}}>
                          <span style={{fontSize:11,color:"#888"}}>{dictCandidates.filter(c=>c.selected).length}/{dictCandidates.length} sélectionné(s)</span>
                          <button onClick={()=>setDictCandidates(p=>p.map(c=>({...c,selected:true})))} style={{...IB,fontSize:9}}><CheckSquare size={11}/> Tout sélectionner</button>
                          <button onClick={()=>setDictCandidates(p=>p.map(c=>({...c,selected:false})))} style={{...IB,fontSize:9}}><Square size={11}/> Tout désélectionner</button>
                          <button onClick={()=>setDictCandidates(p=>[...p,{_id:Date.now()+Math.random(),colonne:"",description:"",type:"texte",unite:"",valeurs:"",remarques:"",selected:true}])} style={{...IB,fontSize:9,color:"#80a860"}}><Plus size={11}/> Ajouter</button>
                        </div>
                        <div style={{display:"flex",gap:7}}>
                          <button onClick={()=>{setDictCandidates(null);}} style={{...IB,fontSize:10,color:"#a06050"}}><X size={11}/> Annuler</button>
                          <Btn accent onClick={()=>{
                            const ok=dictCandidates.filter(c=>c.selected&&c.colonne.trim());
                            setDictEntries(ok.map(({_id,selected,...r})=>r));
                            setDictCandidates(null);
                            notify(`✓ ${ok.length} champ(s) confirmé(s)`);
                          }}>Confirmer →</Btn>
                        </div>
                      </div>
                      <div className="dp-table-wrap" style={{maxHeight:460,overflowY:"auto"}}>
                        <table className="dp-table">
                          <thead style={{position:"sticky",top:0,zIndex:2}}>
                            <tr><th style={TH}></th><th style={{...TH,minWidth:110}}>Colonne</th><th style={{...TH,minWidth:180}}>Description</th><th style={{...TH,width:85}}>Type</th><th style={{...TH,width:65}}>Unité</th><th style={{...TH,minWidth:120}}>Valeurs</th><th style={{...TH,width:50}}>CSV</th><th style={{...TH,width:22}}></th></tr>
                          </thead>
                          <tbody>
                            {dictCandidates.map((c,i)=>{
                              const found=orderedHeaders.some(h=>h.toLowerCase().trim()===c.colonne.toLowerCase().trim());
                              const upd=(k,v)=>setDictCandidates(p=>{const n=[...p];n[i]={...n[i],[k]:v};return n;});
                              return(
                                <tr key={c._id} style={{background:c.selected?(i%2===0?"rgba(255,200,80,0.03)":"transparent"):"rgba(0,0,0,0.15)",opacity:c.selected?1:0.4}}>
                                  <td style={{...TD,textAlign:"center",padding:"4px 6px"}}><input type="checkbox" checked={c.selected} onChange={e=>upd("selected",e.target.checked)} style={{accentColor:"#ffc850",cursor:"pointer"}}/></td>
                                  <td style={TD}><input value={c.colonne} onChange={e=>upd("colonne",e.target.value)} style={{background:"transparent",border:"none",borderBottom:`1px solid ${found?"#406030":"#2a2e36"}`,color:found?"#a0d070":"#ffc850",fontFamily:"inherit",fontSize:11,width:"100%",padding:"2px 0",outline:"none"}}/></td>
                                  <td style={TD}><textarea value={c.description} onChange={e=>upd("description",e.target.value)} rows={2} style={{background:"transparent",border:"none",borderBottom:"1px solid #1e2228",color:"#b0a898",fontFamily:"inherit",fontSize:10,width:"100%",padding:"2px 0",outline:"none",resize:"vertical",lineHeight:1.4}}/></td>
                                  <td style={TD}><select value={c.type} onChange={e=>upd("type",e.target.value)} style={{...SS,fontSize:10,padding:"2px 4px"}}><option value="texte">texte</option><option value="numérique">numérique</option><option value="date">date</option><option value="booléen">booléen</option><option value="code">code</option></select></td>
                                  <td style={TD}><input value={c.unite} onChange={e=>upd("unite",e.target.value)} style={{background:"transparent",border:"none",borderBottom:"1px solid #1e2228",color:"#8090c0",fontFamily:"inherit",fontSize:10,width:"100%",padding:"2px 0",outline:"none"}}/></td>
                                  <td style={TD}><textarea value={c.valeurs} onChange={e=>upd("valeurs",e.target.value)} rows={2} style={{background:"transparent",border:"none",borderBottom:"1px solid #1e2228",color:"#b0a898",fontFamily:"inherit",fontSize:10,width:"100%",padding:"2px 0",outline:"none",resize:"vertical",lineHeight:1.4}}/></td>
                                  <td style={{...TD,textAlign:"center"}}>{found?<span style={{color:"#80a860",fontSize:12}}>✓</span>:<span style={{color:"#604040"}}>—</span>}</td>
                                  <td style={{...TD,padding:"4px 3px"}}><button onClick={()=>setDictCandidates(p=>p.filter((_,j)=>j!==i))} style={{...IB,fontSize:9,color:"#a04040",padding:"1px 4px"}}>✕</button></td>
                                </tr>
                              );
                            })}
                          </tbody>
                        </table>
                      </div>
                    </div>
                  )}

                  {/* ── Vue dictionnaire validé ── */}
                  {dictCandidates===null&&(
                    <>
                      {dictEntries.length>0?(
                        <>
                          <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:12,flexWrap:"wrap",gap:8}}>
                            <span style={{fontSize:11,color:"#888"}}>{dictEntries.length} entrée(s)</span>
                            <div style={{display:"flex",gap:7,flexWrap:"wrap",alignItems:"center"}}>
                              {["csv","xlsx","ods"].map(fmt=>(
                                <button key={fmt} onClick={()=>exportDict(fmt)}
                                  style={{...IB,fontSize:10,color:"#80c890",borderColor:"#406040"}}>
                                  ⬇ {fmt.toUpperCase()}
                                </button>
                              ))}
                              <button onClick={()=>setDictCandidates(dictEntries.map(e=>({...e,_id:Math.random(),selected:true})))} style={{...IB,fontSize:10}}><Pencil size={11}/> Modifier</button>
                              <button onClick={()=>setDictEntries([])} style={{...IB,fontSize:10,color:"#a06050"}}><Trash2 size={11}/> Vider</button>
                            </div>
                          </div>
                          <div className="dp-table-wrap">
                            <table className="dp-table">
                              <thead><tr>{["Colonne","Description","Type","Unité","Valeurs","Section","CSV"].map((h,i)=><th key={i} style={TH}>{h}</th>)}</tr></thead>
                              <tbody>
                                {dictEntries.map((e,i)=>{
                                  const found=orderedHeaders.some(h=>h.toLowerCase().trim()===e.colonne.toLowerCase().trim());
                                  return(<tr key={i} style={{background:i%2===0?"rgba(255,255,255,0.01)":"transparent"}}>
                                    <td style={TD}><span style={{color:found?"#a0d070":"#ffc850"}}>{e.colonne}</span></td>
                                    <td style={{...TD,maxWidth:220}}>{e.description}</td>
                                    <td style={TD}><span style={{color:"#8090c0"}}>{e.type}</span></td>
                                    <td style={TD}>{e.unite}</td>
                                    <td style={{...TD,maxWidth:150}}>{e.valeurs}</td>
                                    <td style={{...TD,maxWidth:100,fontSize:10,color:"#555"}}>{e.remarques}</td>
                                    <td style={{...TD,textAlign:"center"}}>{found?<span style={{color:"#80a860"}}>✓</span>:<span style={{color:"#604040"}}>—</span>}</td>
                                  </tr>);
                                })}
                              </tbody>
                            </table>
                          </div>
                        </>
                      ):<div style={{fontSize:12,color:"#444",textAlign:"center",padding:24}}>Aucun dictionnaire chargé.</div>}
                    </>
                  )}
                </div>
              )}

              {/* ══ EXPORT ══ */}
              {activeTab==="export"&&(
                <div className="dp-tab-content">
                  <div className="dp-export-grid">
                    <div>
                      <Label>Format de sortie</Label>
                      <div style={{display:"flex",flexDirection:"column",gap:7,marginTop:6}}>
                        {[
                          {v:"csv",   label:"CSV — délimiteur personnalisé"},
                          {v:"json",  label:"JSON — tableau d'objets"},
                          {v:"geojson",label:"GeoJSON — points géo",disabled:!canGeo},
                          {v:"kml",   label:"KML — Google Earth / QGIS",disabled:!canGeo},
                        ].map(({v,label,disabled})=>(
                          <label key={v} style={{display:"flex",alignItems:"center",gap:7,cursor:disabled?"not-allowed":"pointer",opacity:disabled?0.35:1,fontSize:11}}>
                            <input type="radio" name="fmt" value={v} checked={outputFormat===v} disabled={disabled} onChange={()=>{
                              setOutputFormat(v);
                              // Auto-cocher le renommage géo pour les formats carto si besoin
                              if((v==="geojson"||v==="kml")&&geoNeedsRename) setRenameGeoForExport(true);
                              if(v==="csv"||v==="json") {} // garder le réglage tel quel
                            }} style={{accentColor:"#ffc850"}}/>
                            {label}
                          </label>
                        ))}
                      </div>
                    </div>
                    <div>
                      {outputFormat==="csv"&&(
                        <>
                          <Label>Délimiteur de sortie</Label>
                          <select value={outputDelim} onChange={e=>setOutputDelim(e.target.value)} className="dp-select">
                            {DELIMITERS.map(o=><option key={o.value} value={o.value}>{o.label}</option>)}
                          </select>
                          <div style={{marginTop:14}}>
                            <Label>Encodage de sortie</Label>
                            <select value={outputEnc} onChange={e=>setOutputEnc(e.target.value)} className="dp-select">
                              {ENCODINGS.map(o=><option key={o.value} value={o.value}>{o.label}</option>)}
                            </select>
                          </div>
                        </>
                      )}
                      {(outputFormat==="geojson"||outputFormat==="kml")&&canGeo&&(
                        <div style={{padding:12,background:"rgba(255,200,80,0.04)",border:"1px solid rgba(255,200,80,0.14)",borderRadius:3}}>
                          <div style={{fontSize:10,color:"#ffc850",marginBottom:8,letterSpacing:"0.1em"}}>COLONNES GÉO</div>
                          <ColSelector label="Latitude"  value={geoConfig.latI}  headers={headers} onChange={v=>setGeoConfig(g=>({...g,latI:v}))}/>
                          <div style={{marginTop:8}}><ColSelector label="Longitude" value={geoConfig.lonI} headers={headers} onChange={v=>setGeoConfig(g=>({...g,lonI:v}))}/></div>
                          {outputFormat==="kml"&&<div style={{marginTop:8}}><ColSelector label="Nom (opt.)" value={geoConfig.nameI} headers={headers} onChange={v=>setGeoConfig(g=>({...g,nameI:v}))} allowNone/></div>}
                        </div>
                      )}
                      {/* ── Renommage géo pour compatibilité uMap ── */}
                      {canGeo&&(
                        <div style={{marginTop:14,padding:"10px 12px",background:geoNeedsRename?"rgba(255,200,80,0.06)":"rgba(128,168,96,0.05)",border:`1px solid ${geoNeedsRename?"rgba(255,200,80,0.2)":"rgba(128,168,96,0.2)"}`,borderRadius:3}}>
                          <div style={{display:"flex",alignItems:"flex-start",gap:10}}>
                            <div style={{flex:1}}>
                              <div style={{fontSize:11,fontFamily:"var(--font-ui)",fontWeight:600,color:geoNeedsRename?"var(--accent)":"var(--green)",marginBottom:4}}>
                                {geoNeedsRename
                                  ? "⚠ Colonnes géo non standard pour uMap / Leaflet"
                                  : "✓ Noms de colonnes géo compatibles uMap"}
                              </div>
                              {geoNeedsRename&&(
                                <div style={{fontSize:11,fontFamily:"var(--font-ui)",color:"var(--text2)",lineHeight:1.5,marginBottom:8}}>
                                  uMap attend <code style={{color:"var(--accent)"}}>Latitude</code> / <code style={{color:"var(--accent)"}}>Longitude</code>.<br/>
                                  Actuellement : <code style={{color:"var(--text2)"}}>{currentLatName}</code> / <code style={{color:"var(--text2)"}}>{currentLonName}</code>
                                </div>
                              )}
                              {geoNeedsRename&&(
                                <label style={{display:"flex",alignItems:"center",gap:7,cursor:"pointer",fontSize:11,fontFamily:"var(--font-ui)"}}>
                                  <input type="checkbox"
                                    checked={renameGeoForExport}
                                    onChange={e=>setRenameGeoForExport(e.target.checked)}
                                    style={{accentColor:"var(--accent)",width:14,height:14}}/>
                                  <span>Renommer automatiquement à l'export → <strong>Latitude</strong> / <strong>Longitude</strong></span>
                                </label>
                              )}
                            </div>
                          </div>
                        </div>
                      )}

                      {/* Nettoyage des noms de colonnes */}
                      <div style={{marginTop:14}}>
                        <Label>Noms de colonnes à l'export</Label>
                        <div style={{display:"flex",flexDirection:"column",gap:6,marginTop:6}}>
                          {[
                            {v:"none",   label:"Tels quels — aucune modification"},
                            {v:"simple", label:"Simple — espaces et () remplacés par _"},
                            {v:"strict", label:"Strict — minuscules, sans accents, alphanum + _"},
                          ].map(({v,label})=>(
                            <label key={v} style={{display:"flex",alignItems:"center",gap:7,cursor:"pointer",fontSize:11,fontFamily:"var(--font-ui)"}}>
                              <input type="radio" name="sanitize" value={v}
                                checked={colNameSanitize===v}
                                onChange={()=>setColNameSanitize(v)}
                                style={{accentColor:"#ffc850"}}/>
                              {label}
                            </label>
                          ))}
                        </div>
                        {/* Aperçu du nettoyage sur les colonnes actuelles */}
                        {colNameSanitize!=="none"&&orderedHeaders.length>0&&(
                          <div style={{marginTop:10,padding:"8px 10px",background:"rgba(255,200,80,0.04)",border:"1px solid rgba(255,200,80,0.15)",borderRadius:3}}>
                            <div style={{fontSize:10,color:"var(--text3)",marginBottom:6,letterSpacing:"0.1em",textTransform:"uppercase",fontFamily:"var(--font-ui)"}}>Aperçu des noms transformés</div>
                            <div style={{display:"flex",flexDirection:"column",gap:3,maxHeight:120,overflowY:"auto"}}>
                              {orderedHeaders.filter((_,i)=>i<8).map((h,i)=>{
                                const cleaned=sanitizeColName(h,colNameSanitize);
                                const changed=cleaned!==h;
                                return(
                                  <div key={i} style={{display:"flex",alignItems:"center",gap:8,fontSize:10,fontFamily:"var(--font-data)"}}>
                                    <span style={{color:changed?"var(--text2)":"var(--text3)",minWidth:140,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}}>{h}</span>
                                    {changed&&<>
                                      <span style={{color:"var(--text3)"}}>→</span>
                                      <span style={{color:"var(--green)",fontWeight:600}}>{cleaned}</span>
                                    </>}
                                    {!changed&&<span style={{color:"var(--text3)",fontSize:9}}>inchangé</span>}
                                  </div>
                                );
                              })}
                              {orderedHeaders.length>8&&<div style={{fontSize:10,color:"var(--text3)"}}>… {orderedHeaders.length-8} autres colonnes</div>}
                            </div>
                          </div>
                        )}
                      </div>

                      {/* Résumé */}
                      <div style={{marginTop:14,background:"rgba(255,200,80,0.03)",border:"1px solid #1e2228",borderRadius:3,padding:12,fontSize:11,lineHeight:1.9,fontFamily:"var(--font-ui)"}}>
                        <div>📄 <span style={{color:"#888"}}>Fichier :</span> <span style={{color:"#ffc850"}}>{fileName??"—"}</span></div>
                        <div>📐 <span style={{color:"#888"}}>Colonnes :</span> <span style={{color:"#ccc"}}>{colOrder.length}</span>/{headers.length}</div>
                        <div>📝 <span style={{color:"#888"}}>Lignes :</span> <span style={{color:"#ccc"}}>{rows.length-1}</span></div>
                        {Object.values(dateFormats).some(d=>d.to&&d.to!==d.from)&&
                          <div>📅 <span style={{color:"#888"}}>Dates converties :</span> <span style={{color:"#c07050"}}>oui</span></div>}
                        {colNameSanitize!=="none"&&
                          <div>🔤 <span style={{color:"#888"}}>Noms colonnes :</span> <span style={{color:"#80c890"}}>{colNameSanitize==="strict"?"nettoyage strict":"nettoyage simple"}</span></div>}
                        {renameGeoForExport&&geoNeedsRename&&
                          <div>📍 <span style={{color:"#888"}}>Colonnes géo :</span> <span style={{color:"var(--accent)"}}>renommées Latitude / Longitude</span></div>}
                      </div>
                    </div>
                  </div>

                  {/* Aperçu export */}
                  <Label>Aperçu du fichier de sortie — {outputFormat.toUpperCase()}</Label>
                  <PreviewPre text={exportPreview}/>

                  {/* Nom du fichier exporté */}
                  <div style={{marginTop:18,display:"flex",alignItems:"center",gap:10,flexWrap:"wrap"}}>
                    <div style={{flex:1,minWidth:200}}>
                      <Label>Nom du fichier (optionnel)</Label>
                      <div style={{display:"flex",alignItems:"center",gap:0}}>
                        <input
                          value={exportFileName}
                          onChange={e=>setExportFileName(e.target.value)}
                          placeholder={`${(fileName||"data").replace(/\.[^.]+$/,"")} (nom par défaut)`}
                          style={{
                            flex:1, background:"var(--bg3)", color:"var(--text)",
                            border:"1px solid var(--border2)",
                            borderRight:"none",
                            borderRadius:"var(--radius-sm) 0 0 var(--radius-sm)",
                            padding:"7px 10px", fontFamily:"var(--font-ui)",
                            fontSize:12, outline:"none",
                          }}
                        />
                        <span style={{
                          padding:"7px 10px", background:"var(--bg3)",
                          border:"1px solid var(--border2)",
                          borderRadius:"0 var(--radius-sm) var(--radius-sm) 0",
                          fontSize:11, color:"var(--text3)", fontFamily:"var(--font-data)",
                          whiteSpace:"nowrap",
                        }}>.{outputFormat==="geojson"?"geojson":outputFormat==="kml"?"kml":outputFormat==="json"?"json":"csv"}</span>
                      </div>
                    </div>
                    {exportFileName.trim()&&(
                      <button onClick={()=>setExportFileName("")}
                        style={{...IB,fontSize:10,alignSelf:"flex-end",marginBottom:1}}>
                        <X size={11}/> Réinitialiser
                      </button>
                    )}
                  </div>

                  <div style={{marginTop:12}}>
                    <Btn accent onClick={doExport} icon={<FileDown size={14}/>}>Télécharger</Btn>
                  </div>
                </div>
              )}

            </div>
          </>
        )}

      </div>
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=IBM+Plex+Mono:wght@400;500;700&family=Inter:wght@200;400;500;600;700&display=swap');
        *, *::before, *::after { box-sizing: border-box; }

        /* ── Tokens ── */
        :root {
          --bg:        #0d0f14;
          --bg2:       #161a20;
          --bg3:       #0f1218;
          --border:    #1e2228;
          --border2:   #2a2e36;
          --accent:    #ffc850;
          --accent2:   rgba(255,200,80,0.12);
          --accent3:   rgba(255,200,80,0.06);
          --text:      #e8e4d9;
          --text2:     #9a9488;
          --text3:     #5a5650;
          --green:     #80a860;
          --red:       #a06050;
          --blue:      #6080c0;
          --font-ui:   'Inter', system-ui, -apple-system, sans-serif;
          --font-data: 'IBM Plex Mono', 'Courier New', monospace;
          --radius:    6px;
          --radius-sm: 3px;
          --shadow:    0 4px 24px rgba(0,0,0,0.4);
          --trans:     0.15s ease;
        }

        /* ── Base ── */
        body { margin: 0; background: var(--bg); color: var(--text); }
        input, select, textarea, button { font-family: var(--font-ui); }

        /* ── Animations ── */
        @keyframes fadeIn    { from{opacity:0;transform:translateY(-6px);}to{opacity:1;transform:none;} }
        @keyframes slideIn   { from{opacity:0;transform:translateX(12px);}to{opacity:1;transform:none;} }
        @keyframes tabFadeIn { from{opacity:0;transform:translateY(5px);}to{opacity:1;transform:none;} }
        @keyframes spin      { to{transform:rotate(360deg);} }
        @keyframes pulse     { 0%,100%{opacity:1;}50%{opacity:0.5;} }

        /* ── Contenu onglet : transition au changement ── */
        .dp-tab-content { animation: tabFadeIn 0.18s ease; }

        /* ── Toast ── */
        .dp-toast {
          position:fixed; top:20px; right:20px; z-index:200;
          display:flex; align-items:center; gap:10px;
          background:#1a1e24; color:var(--text);
          padding:12px 16px; border-radius:var(--radius);
          border-left:3px solid var(--accent);
          box-shadow:var(--shadow);
          font-family:var(--font-ui); font-size:13px;
          animation:slideIn .22s ease;
          max-width:360px;
        }
        .dp-toast.success { border-color:var(--green); }
        .dp-toast.error   { border-color:var(--red); }

        /* ── Dropzone ── */
        .dp-dropzone {
          border: 2px dashed var(--border2);
          border-radius: var(--radius);
          padding: 36px 24px;
          text-align: center;
          cursor: pointer;
          transition: border-color var(--trans), background var(--trans), transform var(--trans);
          background: var(--accent3);
          position: relative; overflow: hidden;
        }
        .dp-dropzone:hover, .dp-dropzone.drag-over {
          border-color: var(--accent);
          background: var(--accent2);
          transform: translateY(-1px);
        }
        .dp-dropzone .dz-icon {
          color: var(--accent);
          opacity: 0.7;
          transition: opacity var(--trans), transform var(--trans);
          margin-bottom: 12px;
        }
        .dp-dropzone:hover .dz-icon, .dp-dropzone.drag-over .dz-icon {
          opacity: 1; transform: translateY(-3px);
        }
        .dp-dropzone .dz-title {
          font-family: var(--font-ui); font-size: 14px; font-weight: 600;
          color: var(--text); margin-bottom: 6px;
        }
        .dp-dropzone .dz-sub {
          font-family: var(--font-ui); font-size: 12px; color: var(--text2);
          margin-bottom: 14px;
        }
        .dp-dropzone .dz-formats {
          display: flex; gap: 6px; justify-content: center; flex-wrap: wrap;
        }
        .dp-dropzone .dz-fmt {
          font-family: var(--font-data); font-size: 10px; font-weight: 700;
          padding: 2px 8px; border-radius: 2px;
          background: rgba(255,200,80,0.08); color: var(--accent);
          border: 1px solid rgba(255,200,80,0.2);
          letter-spacing: 0.05em;
        }

        /* ── Boutons ── */
        .dp-btn {
          display:inline-flex; align-items:center; gap:6px;
          font-family:var(--font-ui); font-size:12px; font-weight:600;
          padding:8px 18px; border-radius:var(--radius-sm);
          cursor:pointer; transition:all var(--trans);
          letter-spacing:0.02em; white-space:nowrap;
        }
        .dp-btn-primary {
          background:var(--accent); color:#0d0f14;
          border:2px solid var(--accent);
        }
        .dp-btn-primary:hover { background:#ffd870; border-color:#ffd870; transform:translateY(-1px); box-shadow:0 4px 12px rgba(255,200,80,0.3); }
        .dp-btn-outline {
          background:transparent; color:var(--accent);
          border:2px solid var(--accent);
        }
        .dp-btn-outline:hover { background:var(--accent2); transform:translateY(-1px); }
        .dp-btn-ghost {
          background:transparent; color:var(--text2);
          border:1px solid var(--border2);
        }
        .dp-btn-ghost:hover { background:rgba(255,255,255,0.04); color:var(--text); border-color:#3a3e46; }
        .dp-btn-danger { color:var(--red) !important; border-color:rgba(160,96,80,0.4) !important; }
        .dp-btn-danger:hover { background:rgba(160,96,80,0.1) !important; }
        .dp-btn-green  { color:var(--green) !important; border-color:rgba(128,168,96,0.4) !important; }
        .dp-btn-green:hover  { background:rgba(128,168,96,0.1) !important; }

        /* ── Onglets ── */
        .dp-tabs { display:flex; border-bottom:1px solid var(--border); overflow-x:auto; scrollbar-width:none; }
        .dp-tabs::-webkit-scrollbar { display:none; }
        .dp-tab {
          display:flex; align-items:center; gap:7px;
          font-family:var(--font-ui); font-size:12px; font-weight:500;
          padding:11px 18px; border:none; border-bottom:2px solid transparent;
          background:transparent; color:var(--text3); cursor:pointer;
          transition:color var(--trans), border-color var(--trans), background var(--trans);
          white-space:nowrap; margin-bottom:-1px;
        }
        .dp-tab:hover { color:var(--text2); background:rgba(255,255,255,0.02); }
        .dp-tab.active { color:var(--accent); border-bottom-color:var(--accent); background:var(--bg2); }
        .dp-tab .tab-badge {
          background:var(--accent); color:#0d0f14;
          border-radius:10px; padding:0px 5px; font-size:9px; font-weight:700;
        }

        /* ── Labels & inputs ── */
        .dp-label {
          font-family:var(--font-ui); font-size:11px; font-weight:600;
          color:var(--text3); letter-spacing:0.06em; text-transform:uppercase;
          margin-bottom:6px; display:flex; align-items:center; gap:6px;
        }
        .dp-select {
          background:var(--bg3); color:var(--text); border:1px solid var(--border2);
          border-radius:var(--radius-sm); padding:7px 10px;
          font-family:var(--font-ui); font-size:12px; width:100%; cursor:pointer;
          outline:none; transition:border-color var(--trans);
        }
        .dp-select:focus, .dp-select:hover { border-color:var(--accent); }

        /* ── Pills ── */
        .dp-pill {
          display:inline-flex; gap:7px; align-items:center;
          background:rgba(255,255,255,0.03); border:1px solid var(--border);
          padding:4px 10px; border-radius:20px; font-family:var(--font-ui); font-size:11px;
        }
        .dp-pill.accent {
          background:rgba(255,200,80,0.07); border-color:rgba(255,200,80,0.22);
        }
        .dp-pill .pill-label { color:var(--text3); }
        .dp-pill .pill-value { color:var(--text); font-weight:600; font-family:var(--font-data); font-size:11px; }
        .dp-pill.accent .pill-value { color:var(--accent); }

        /* ── Section ── */
        .dp-section-title {
          display:flex; align-items:center; gap:10px; margin-bottom:16px;
        }
        .dp-section-num {
          font-family:var(--font-data); font-size:10px; color:var(--accent);
          font-weight:700; letter-spacing:0.2em;
        }
        .dp-section-name {
          font-family:var(--font-ui); font-size:13px; font-weight:700; color:var(--text);
        }
        .dp-section-line { flex:1; height:1px; background:var(--border); }

        /* ── Tableau aperçu ── */
        .dp-table { border-collapse:collapse; width:100%; font-size:12px; }
        .dp-table th {
          padding:8px 12px; text-align:left; font-weight:600;
          background:var(--bg3); border-bottom:2px solid var(--accent);
          color:var(--accent); white-space:nowrap;
          font-family:var(--font-ui); font-size:11px;
        }
        .dp-table td {
          padding:6px 12px; border-bottom:1px solid var(--border);
          color:#b0a898; font-family:var(--font-data); font-size:11px;
          max-width:180px; overflow:hidden; text-overflow:ellipsis; white-space:nowrap;
        }
        .dp-table tr:hover td { background:rgba(255,255,255,0.02); }

        /* ── Type badges ── */
        .dp-type { display:inline-flex; align-items:center; gap:3px; padding:1px 6px; border-radius:3px; font-size:9px; font-weight:700; font-family:var(--font-data); }

        /* ── PreviewPre ── */
        .dp-preview {
          background:var(--bg3); border:1px solid var(--border); border-radius:var(--radius-sm);
          padding:14px; font-family:var(--font-data); font-size:11px; line-height:1.7;
          color:#90b070; margin:0; max-height:240px; overflow:auto;
          white-space:pre-wrap; word-break:break-all;
        }

        /* ── Panneau onglet ── */
        .dp-panel {
          background:var(--bg2); border:1px solid var(--border);
          border-top:none; padding:22px; margin-bottom:28px;
        }

        /* ── Spinner ── */
        .dp-spin { animation: spin 0.8s linear infinite; }

        /* ── Responsive PC ── */
        .dp-container { max-width:980px; margin:0 auto; padding:34px 18px 80px; }
        @media(min-width:1440px){ .dp-container{ max-width:1200px; } }
        @media(min-width:1920px){ .dp-container{ max-width:1440px; } }
        .dp-grid2 { display:grid; grid-template-columns:1fr 1fr; gap:20px; }
        @media(max-width:960px){ .dp-grid2{ grid-template-columns:1fr; } }
        .dp-pdf-split { display:grid; grid-template-columns:1fr 340px; gap:12px; height:600px; }
        @media(max-width:1100px){ .dp-pdf-split{ grid-template-columns:1fr; height:auto; } }
        @media(max-width:1100px){ .dp-pdf-split > div:first-child{ height:400px; } }
        .dp-table-wrap { overflow-x:auto; border-radius:var(--radius-sm); border:1px solid var(--border); }
        .dp-export-grid { display:grid; grid-template-columns:1fr 1fr; gap:22px; margin-bottom:22px; }
        @media(max-width:960px){ .dp-export-grid{ grid-template-columns:1fr; } }
      `}</style>
    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// SOUS-COMPOSANTS
// ══════════════════════════════════════════════════════════════════════════════
// Styles inline partagés (éléments non-className)
const SS={background:"var(--bg3)",color:"var(--text)",border:"1px solid var(--border2)",borderRadius:"var(--radius-sm)",padding:"7px 10px",fontFamily:"var(--font-ui)",fontSize:12,width:"100%",cursor:"pointer",outline:"none",transition:"border-color var(--trans)"};
const TD={padding:"6px 12px",borderBottom:"1px solid var(--border)",color:"#b0a898",verticalAlign:"top",fontFamily:"var(--font-data)",fontSize:11};
const TH={padding:"8px 12px",background:"var(--bg3)",borderBottom:"2px solid var(--accent)",color:"var(--accent)",textAlign:"left",whiteSpace:"nowrap",fontWeight:600,fontSize:11,fontFamily:"var(--font-ui)"};
const IB={display:"inline-flex",alignItems:"center",gap:4,background:"transparent",border:"1px solid var(--border2)",color:"var(--text2)",borderRadius:"var(--radius-sm)",padding:"4px 8px",fontFamily:"var(--font-ui)",fontSize:11,cursor:"pointer",transition:"all var(--trans)"};

function DropZone({dragOver,onDragOver,onDragLeave,onDrop,onClick,children}){
  return <div onDragOver={onDragOver} onDragLeave={onDragLeave} onDrop={onDrop} onClick={onClick}
    className={`dp-dropzone${dragOver?" drag-over":""}`}>{children}</div>;
}

function Section({label,title,children}){
  return <div style={{marginBottom:28}}>
    <div className="dp-section-title">
      <span className="dp-section-num">{label}</span>
      <span className="dp-section-name">{title}</span>
      <div className="dp-section-line"/>
    </div>
    {children}
  </div>;
}

function Label({children}){return <div className="dp-label">{children}</div>;}

function Pill({label,value,accent}){
  return <div className={`dp-pill${accent?" accent":""}`}>
    <span className="pill-label">{label}</span>
    <span className="pill-value">{value}</span>
  </div>;
}

function PreviewPre({text}){
  return <pre className="dp-preview">{text||"—"}</pre>;
}

function ColSelector({label,value,headers,onChange,allowNone}){
  return <div>
    <Label>{label}</Label>
    <select value={value} onChange={e=>onChange(Number(e.target.value))} className="dp-select">
      {allowNone&&<option value={-1}>— aucune —</option>}
      {headers.map((h,i)=><option key={i} value={i}>{h||`col_${i}`}</option>)}
    </select>
  </div>;
}

function MiniSel({label,value,onChange,options}){
  return <div>
    <div style={{fontSize:10,color:"#555",marginBottom:3}}>{label}</div>
    <select value={value} onChange={e=>onChange(Number(e.target.value))} style={{...SS,width:160}}>
      {options.map(o=><option key={o.value} value={o.value}>{o.label}</option>)}
    </select>
  </div>;
}

function MiniInput({label,value,onChange,width=80}){
  return <div>
    <div style={{fontSize:10,color:"#555",marginBottom:3}}>{label}</div>
    <input value={value} onChange={e=>onChange(e.target.value)} style={{...SS,width}}/>
  </div>;
}

function Btn({children,onClick,accent,icon,disabled}){
  return <button
    onClick={disabled?undefined:onClick}
    disabled={!!disabled}
    className={`dp-btn ${accent?"dp-btn-primary":"dp-btn-outline"}`}
    style={{
      opacity:disabled?0.45:1,
      cursor:disabled?"not-allowed":"pointer",
      // Fallback inline si les CSS vars ne sont pas résolues
      background:accent?(disabled?"#c8a040":"#ffc850"):"transparent",
      color:accent?"#0d0f14":"#ffc850",
      border:accent?"2px solid #ffc850":"2px solid #ffc850",
    }}>
    {icon&&<span style={{display:"flex",alignItems:"center",lineHeight:0}}>{icon}</span>}
    {children}
  </button>;
}

// ══════════════════════════════════════════════════════════════════════════════
// VIEWER PDF CANVAS + TEXTE CLIQUABLE
// ══════════════════════════════════════════════════════════════════════════════
function PDFPageViewer({ pdfBuffer, onTextClick, clickMode, highlightSet }) {
  const [pages, setPages] = useState([]);
  const [status, setStatus] = useState("loading");

  useEffect(() => {
    if (!pdfBuffer) return;
    let active = true;
    setStatus("loading");
    (async () => {
      try {
        const pdfjs = await loadPDFJS();
        // Copie fraîche pour éviter le buffer détaché
        const data = new Uint8Array(pdfBuffer instanceof Uint8Array ? pdfBuffer : new Uint8Array(pdfBuffer));
        const pdf = await pdfjs.getDocument({ data }).promise;
        const result = [];

        // Fonction de transform robuste (API changée entre versions PDF.js)
        const utilTransform = (vpt, itm) => {
          if (pdfjs.Util && pdfjs.Util.transform) return pdfjs.Util.transform(vpt, itm);
          // Fallback : multiplication manuelle de matrices 2x3
          return [
            vpt[0]*itm[0]+vpt[2]*itm[1],
            vpt[1]*itm[0]+vpt[3]*itm[1],
            vpt[0]*itm[2]+vpt[2]*itm[3],
            vpt[1]*itm[2]+vpt[3]*itm[3],
            vpt[0]*itm[4]+vpt[2]*itm[5]+vpt[4],
            vpt[1]*itm[4]+vpt[3]*itm[5]+vpt[5],
          ];
        };

        for (let pn = 1; pn <= pdf.numPages; pn++) {
          if (!active) return;
          const page = await pdf.getPage(pn);
          const vp = page.getViewport({ scale: 1.5 });

          // Rendu canvas
          let imgSrc = "";
          try {
            const canvas = document.createElement("canvas");
            canvas.width = Math.round(vp.width);
            canvas.height = Math.round(vp.height);
            const ctx = canvas.getContext("2d");
            if (ctx) {
              await page.render({ canvasContext: ctx, viewport: vp }).promise;
              imgSrc = canvas.toDataURL("image/jpeg", 0.82);
            }
          } catch(canvasErr) { console.warn("Canvas render err:", canvasErr); }

          // Texte cliquable
          const tc = await page.getTextContent();
          const items = tc.items
            .filter(it => it.str && it.str.trim().length > 0)
            .map(it => {
              try {
                const tx = utilTransform(vp.transform, it.transform);
                const fh = Math.abs(tx[3]) || 10;
                return {
                  text: it.str.trim(),
                  xl: tx[4] / vp.width * 100,
                  yt: (tx[5] - fh * 1.1) / vp.height * 100,
                  wr: Math.max(2, (it.width || 20) * Math.abs(vp.scale||1) / vp.width * 100),
                  hr: Math.max(1.5, fh * 1.4 / vp.height * 100),
                };
              } catch { return null; }
            })
            .filter(it => it && it.yt >= -2 && it.yt <= 102 && it.xl >= -1 && it.xl <= 102);

          if (active) result.push({ src: imgSrc, vw: vp.width, vh: vp.height, items });
        }
        if (active) { setPages(result); setStatus("ready"); }
      } catch (e) { if (active) setStatus("err:" + e.message); }
    })();
    return () => { active = false; };
  }, [pdfBuffer]);

  if (status === "loading") return <div style={{ textAlign:"center", padding:32, color:"#666", fontSize:11 }}>⏳ Rendu des pages en cours…</div>;
  if (status.startsWith("err")) return <div style={{ color:"#a06050", fontSize:11, padding:12 }}>✕ Erreur rendu PDF : {status.slice(4)}</div>;

  const hoverBg = clickMode === "colonne" ? "rgba(255,200,80,0.45)" : "rgba(128,200,144,0.45)";

  return (
    <div style={{ padding:4 }}>
      {pages.map((pg, pi) => (
        <div key={pi} style={{ marginBottom:12 }}>
          <div style={{ fontSize:9, color:"#444", padding:"2px 6px", background:"#0a0c10", borderBottom:"1px solid #111" }}>Page {pi + 1}</div>
          <div style={{ position:"relative", lineHeight:0, minHeight:200, background: pg.src?"transparent":"#f8f8f0" }}>
            {pg.src && <img src={pg.src} style={{ display:"block", width:"100%", userSelect:"none" }} alt="" draggable={false} />}
            {!pg.src && <div style={{ padding:8, fontSize:10, color:"#888", textAlign:"center" }}>Rendu visuel indisponible — cliquer sur les zones de texte ci-dessous</div>}
            {pg.items.map((it, ii) => {
              const known = highlightSet && highlightSet.has(it.text.toLowerCase());
              return (
                <span key={ii} title={it.text}
                  onClick={e => { e.stopPropagation(); onTextClick(it.text); }}
                  style={{
                    position:"absolute", left:it.xl+"%", top:it.yt+"%",
                    width:it.wr+"%", height:it.hr+"%",
                    cursor:"pointer", boxSizing:"border-box",
                    background: known ? "rgba(255,200,80,0.2)" : "transparent",
                    border: known ? "1px solid rgba(255,200,80,0.4)" : "none",
                    borderRadius:1,
                  }}
                  onMouseEnter={e => e.currentTarget.style.background = hoverBg}
                  onMouseLeave={e => e.currentTarget.style.background = known ? "rgba(255,200,80,0.2)" : "transparent"}
                />
              );
            })}
          </div>
        </div>
      ))}
    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// SÉLECTEUR DE CHAMPS DEPUIS LE PDF (split-panel)
// ══════════════════════════════════════════════════════════════════════════════
function PDFFieldSelector({ pdfBuffer, initialCandidates, orderedHeaders, onConfirm, onCancel }) {
  const [cands, setCands] = useState(() =>
    (initialCandidates || []).map(e => ({ ...e, _id: e._id ?? Math.random(), selected: e.selected !== false }))
  );
  const [cur, setCur] = useState({ colonne:"", description:"", type:"texte", unite:"", valeurs:"" });
  const [clickMode, setClickMode] = useState("colonne");
  const listRef = useRef();

  const knownSet = new Set(cands.map(c => c.colonne.toLowerCase().trim()).filter(Boolean));
  const selCount = cands.filter(c => c.selected && c.colonne.trim()).length;

  const handleTextClick = text => {
    if (clickMode === "colonne") {
      setCur(c => ({ ...c, colonne: text }));
      setClickMode("description");
    } else {
      setCur(c => ({ ...c, description: c.description ? c.description + " " + text : text }));
    }
  };

  const addCur = () => {
    if (!cur.colonne.trim()) return;
    const newEntry = { ...cur, _id: Date.now() + Math.random(), selected: true };
    setCands(p => [...p, newEntry]);
    setCur({ colonne:"", description:"", type:"texte", unite:"", valeurs:"" });
    setClickMode("colonne");
    setTimeout(() => listRef.current?.scrollTo({ top: 99999, behavior:"smooth" }), 60);
  };

  const updCur = (k, v) => setCur(c => ({ ...c, [k]: v }));

  // Styles inline locaux
  const inpStyle = (active) => ({
    flex:1, background:"#0a0c10",
    border:`1px solid ${active?"#ffc850":"#2a2e36"}`,
    color:"#ffc850", fontFamily:"inherit", fontSize:11,
    padding:"4px 7px", borderRadius:2, outline:"none",
  });
  const taStyle = (active) => ({
    flex:1, background:"#0a0c10",
    border:`1px solid ${active?"#80c890":"#2a2e36"}`,
    color:"#b0a898", fontFamily:"inherit", fontSize:10,
    padding:"4px 7px", borderRadius:2, outline:"none", resize:"vertical",
  });

  return (
    <div className="dp-pdf-split">

      {/* ── Panneau PDF ── */}
      <div style={{ border:"1px solid #1e2228", borderRadius:3, display:"flex", flexDirection:"column", overflow:"hidden", minWidth:0 }}>
        <div style={{ padding:"6px 12px", background:"#0a0c10", borderBottom:"1px solid #1e2228", display:"flex", gap:14, fontSize:10, alignItems:"center", flexShrink:0 }}>
          <span style={{ fontWeight:clickMode==="colonne"?700:400, color:clickMode==="colonne"?"#ffc850":"#444" }}>① Nom du champ</span>
          <span style={{ color:"#333" }}>→</span>
          <span style={{ fontWeight:clickMode==="description"?700:400, color:clickMode==="description"?"#80c890":"#444" }}>② Description (optionnel)</span>
          <span style={{ marginLeft:"auto", color:"#444", fontSize:9 }}>Surligné = déjà sélectionné</span>
        </div>
        <div style={{ flex:1, overflowY:"auto" }}>
          <PDFPageViewer pdfBuffer={pdfBuffer} onTextClick={handleTextClick} clickMode={clickMode} highlightSet={knownSet} />
        </div>
      </div>

      {/* ── Panneau droit ── */}
      <div style={{ display:"flex", flexDirection:"column", gap:10, minWidth:0 }}>

        {/* Champ en cours de saisie */}
        <div style={{ padding:12, background:"rgba(255,200,80,0.04)", border:"1px solid rgba(255,200,80,0.15)", borderRadius:3, flexShrink:0 }}>
          <div style={{ fontSize:10, color:"#ffc850", marginBottom:10, letterSpacing:"0.1em" }}>CHAMP EN COURS</div>

          <div style={{ display:"flex", alignItems:"center", gap:6, marginBottom:7 }}>
            <span style={{ fontSize:10, color:clickMode==="colonne"?"#ffc850":"#555", width:48, flexShrink:0 }}>Nom</span>
            <input value={cur.colonne} onChange={e=>updCur("colonne",e.target.value)}
              onFocus={()=>setClickMode("colonne")}
              placeholder="cliquer dans le PDF ou saisir"
              style={inpStyle(clickMode==="colonne")} />
          </div>

          <div style={{ display:"flex", alignItems:"flex-start", gap:6, marginBottom:7 }}>
            <span style={{ fontSize:10, color:clickMode==="description"?"#80c890":"#555", width:48, flexShrink:0, paddingTop:4 }}>Desc.</span>
            <textarea value={cur.description} onChange={e=>updCur("description",e.target.value)}
              onFocus={()=>setClickMode("description")} rows={2}
              placeholder="cliquer ou saisir"
              style={taStyle(clickMode==="description")} />
          </div>

          <div style={{ display:"flex", gap:6, marginBottom:8 }}>
            <select value={cur.type} onChange={e=>updCur("type",e.target.value)}
              style={{ flex:1, background:"#0a0c10", color:"#e8e4d9", border:"1px solid #2a2e36", borderRadius:2, padding:"3px 6px", fontFamily:"inherit", fontSize:10, cursor:"pointer" }}>
              <option value="texte">texte</option>
              <option value="numérique">numérique</option>
              <option value="date">date</option>
              <option value="booléen">booléen</option>
              <option value="code">code</option>
            </select>
            <input value={cur.unite} onChange={e=>updCur("unite",e.target.value)}
              placeholder="unité"
              style={{ width:55, background:"#0a0c10", border:"1px solid #2a2e36", color:"#8090c0", fontFamily:"inherit", fontSize:10, padding:"3px 6px", borderRadius:2, outline:"none" }} />
          </div>

          <div style={{ display:"flex", gap:7 }}>
            <button onClick={addCur} disabled={!cur.colonne.trim()} style={{
              background: cur.colonne.trim()?"rgba(128,168,96,0.15)":"transparent",
              border:`1px solid ${cur.colonne.trim()?"#80a860":"#333"}`,
              color: cur.colonne.trim()?"#80a860":"#444",
              borderRadius:2, padding:"5px 12px", fontFamily:"inherit", fontSize:10,
              cursor: cur.colonne.trim()?"pointer":"not-allowed",
            }}><Plus size={11}/> Ajouter</button>
            <button onClick={()=>{setCur({colonne:"",description:"",type:"texte",unite:"",valeurs:""});setClickMode("colonne");}} style={{ background:"transparent", border:"1px solid #2a2e36", color:"#555", borderRadius:2, padding:"5px 10px", fontFamily:"inherit", fontSize:10, cursor:"pointer" }}><X size={11}/> Effacer</button>
          </div>
        </div>

        {/* Liste des champs sélectionnés */}
        <div ref={listRef} style={{ flex:1, overflowY:"auto", border:"1px solid #1a1e24", borderRadius:3, minHeight:0 }}>
          <div style={{ position:"sticky", top:0, padding:"5px 10px", background:"#0f1218", borderBottom:"1px solid #1e2228", display:"flex", justifyContent:"space-between", alignItems:"center" }}>
            <span style={{ fontSize:10, color:"#ffc850", fontWeight:700 }}>{selCount} champ(s) sélectionné(s)</span>
            <div style={{ display:"flex", gap:5 }}>
              <button onClick={()=>setCands(p=>p.map(c=>({...c,selected:true})))} style={{ ...IB, fontSize:9, padding:"1px 5px" }}><CheckSquare size={11}/> Tout sélectionner</button>
              <button onClick={()=>setCands(p=>p.map(c=>({...c,selected:false})))} style={{ ...IB, fontSize:9, padding:"1px 5px" }}><Square size={11}/> Tout désélectionner</button>
            </div>
          </div>

          {cands.length === 0
            ? <div style={{ fontSize:11, color:"#444", textAlign:"center", padding:16 }}>Aucun champ — sélectionner depuis le PDF</div>
            : cands.map((c, i) => {
              const inCSV = orderedHeaders.some(h => h.toLowerCase() === c.colonne.toLowerCase());
              return (
                <div key={c._id} style={{ display:"flex", alignItems:"center", gap:6, padding:"5px 9px", borderBottom:"1px solid #111", background: c.selected?"rgba(255,200,80,0.02)":"transparent", opacity: c.selected?1:0.4 }}>
                  <input type="checkbox" checked={c.selected}
                    onChange={e=>setCands(p=>{const n=[...p];n[i]={...n[i],selected:e.target.checked};return n;})}
                    style={{ accentColor:"#ffc850", cursor:"pointer", flexShrink:0 }} />
                  <div style={{ flex:1, minWidth:0 }}>
                    <div style={{ fontSize:11, color: inCSV?"#a0d070":"#ffc850", overflow:"hidden", textOverflow:"ellipsis", whiteSpace:"nowrap" }} title={c.description || c.colonne}>
                      {c.colonne || <span style={{ color:"#555", fontStyle:"italic" }}>(vide)</span>}
                    </div>
                    {c.description && <div style={{ fontSize:9, color:"#666", overflow:"hidden", textOverflow:"ellipsis", whiteSpace:"nowrap" }}>{c.description.slice(0,50)}{c.description.length>50?"…":""}</div>}
                  </div>
                  {inCSV && <span style={{ fontSize:8, color:"#406030", flexShrink:0 }}>CSV</span>}
                  <span style={{ fontSize:9, color:"#555", flexShrink:0 }}>{c.type}</span>
                  <button onClick={()=>setCands(p=>p.filter((_,j)=>j!==i))} style={{ background:"transparent", border:"none", color:"#704040", cursor:"pointer", fontSize:12, padding:"0 2px", flexShrink:0 }}>✕</button>
                </div>
              );
            })
          }
        </div>

        {/* Boutons d'action */}
        <div style={{ display:"flex", justifyContent:"space-between", gap:8, flexShrink:0 }}>
          <button onClick={onCancel} style={{ ...IB, fontSize:10, color:"#a06050" }}><X size={11}/> Annuler</button>
          <Btn accent onClick={() => onConfirm(cands.filter(c => c.selected && c.colonne.trim()))}>
            Confirmer ({selCount}) →
          </Btn>
        </div>
      </div>
    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// SÉLECTEUR D'ONGLETS TABLEUR
// ══════════════════════════════════════════════════════════════════════════════
function SheetSelector({ data, selected, onSelect, onConfirm, onCancel }) {
  const sheet = data.sheets.find(s => s.name === selected) || data.sheets[0];
  const previewRows = sheet?.rows?.slice(0, 8) || [];
  const headers = previewRows[0] || [];
  const dataRows = previewRows.slice(1);

  // Statistiques de l'onglet courant
  const totalRows = (sheet?.rows?.length || 1) - 1;
  const totalCols = headers.length;

  return (
    <div style={{ marginTop: 16, border: "1px solid rgba(255,200,80,0.25)", borderRadius: 4, overflow: "hidden" }}>

      {/* En-tête */}
      <div style={{ padding: "10px 16px", background: "rgba(255,200,80,0.06)", borderBottom: "1px solid rgba(255,200,80,0.15)", display: "flex", alignItems: "center", justifyContent: "space-between", flexWrap: "wrap", gap: 8 }}>
        <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
          <span style={{ fontSize: 11, color: "#ffc850", fontWeight: 700, letterSpacing: "0.08em" }}>
            
          </span>
          <span style={{ fontSize: 10, color: "#666" }}>
            {data.sheets.length} onglet{data.sheets.length > 1 ? "s" : ""}
          </span>
        </div>
        <button onClick={onCancel} style={{ ...IB, fontSize: 10, color: "#a06050" }}>✕ Annuler</button>
      </div>

      {/* Onglets */}
      <div style={{ display: "flex", overflowX: "auto", background: "#0f1218", borderBottom: "1px solid #1a1e24", padding: "0 8px" }}>
        {data.sheets.map(s => (
          <button key={s.name} onClick={() => onSelect(s.name)} style={{
            background: "transparent",
            color: selected === s.name ? "#ffc850" : "#555",
            border: "none",
            borderBottom: selected === s.name ? "2px solid #ffc850" : "2px solid transparent",
            padding: "8px 14px",
            fontFamily: "inherit", fontSize: 11, fontWeight: selected === s.name ? 700 : 400,
            cursor: "pointer", whiteSpace: "nowrap",
            transition: "color .15s",
          }}>
            {s.name}
            <span style={{ marginLeft: 6, fontSize: 9, color: selected === s.name ? "#a08030" : "#444" }}>
              {(s.rows.length - 1)} lg
            </span>
          </button>
        ))}
      </div>

      {/* Stats + aperçu */}
      <div style={{ padding: 14 }}>
        <div style={{ display: "flex", gap: 8, marginBottom: 12, flexWrap: "wrap" }}>
          <Pill label="Lignes" value={totalRows} />
          <Pill label="Colonnes" value={totalCols} />
          <Pill label="Onglet" value={selected} accent />
        </div>

        {/* Aperçu des données brutes */}
        <div style={{ marginBottom: 12 }}>
          <div style={{ fontSize: 10, color: "#5a5650", letterSpacing: "0.14em", marginBottom: 6, textTransform: "uppercase" }}>
            Aperçu — 7 premières lignes
          </div>
          <div style={{ overflowX: "auto", borderRadius: 3, border: "1px solid #1a1e24", maxHeight: 220 }}>
            <table style={{ borderCollapse: "collapse", width: "100%", fontSize: 11 }}>
              <thead>
                <tr>
                  {headers.map((h, i) => (
                    <th key={i} style={{ padding: "6px 10px", background: "#0f1218", borderBottom: "2px solid #ffc850", color: "#ffc850", textAlign: "left", whiteSpace: "nowrap", fontWeight: 700, fontSize: 10 }}>
                      {h || <span style={{ color: "#444" }}>col_{i}</span>}
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {dataRows.map((row, ri) => (
                  <tr key={ri} style={{ background: ri % 2 === 0 ? "rgba(255,255,255,0.01)" : "transparent" }}>
                    {headers.map((_, ci) => (
                      <td key={ci} style={{ padding: "4px 10px", borderBottom: "1px solid #181c22", color: "#b0a898", maxWidth: 160, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>
                        {row[ci] ?? ""}
                      </td>
                    ))}
                  </tr>
                ))}
              </tbody>
            </table>
            {totalRows > 7 && (
              <div style={{ fontSize: 10, color: "#444", padding: "5px 10px" }}>
                … {totalRows - 7} lignes supplémentaires non affichées
              </div>
            )}
          </div>
        </div>

        {/* Aperçu export (sortie CSV) */}
        <div style={{ marginBottom: 14 }}>
          <div style={{ fontSize: 10, color: "#5a5650", letterSpacing: "0.14em", marginBottom: 6, textTransform: "uppercase" }}>
            Aperçu sortie CSV (virgule)
          </div>
          <pre style={{ background: "#090b0f", border: "1px solid #1e2228", borderRadius: 3, padding: 10, fontSize: 10, lineHeight: 1.6, color: "#90b070", margin: 0, maxHeight: 120, overflowY: "auto", whiteSpace: "pre-wrap", wordBreak: "break-all" }}>
            {previewRows.slice(0, 6).map(row =>
              row.map(c => {
                const s = String(c ?? "");
                return s.includes(",") || s.includes('"') ? `"${s.replace(/"/g, '""')}"` : s;
              }).join(",")
            ).join("\n")}
          </pre>
        </div>

        {/* Bouton confirmation */}
        <Btn accent onClick={() => onConfirm(selected)}>
          Charger l'onglet "{selected}" →
        </Btn>
      </div>
    </div>
  );
}
