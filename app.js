import * as pdfjsLib from "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/4.10.38/pdf.min.mjs";
import { createClient } from "https://esm.sh/@supabase/supabase-js@2";

pdfjsLib.GlobalWorkerOptions.workerSrc =
  "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/4.10.38/pdf.worker.min.mjs";

const $ = id => document.getElementById(id);
const state = { pdfFile:null, priceList:new Map(), items:[], procedureFile:null, procedureRules:null, pdfLayout:[], shippingMethod:"", salesPerson:"" };

const PN_REGEX = /^\d{2,4}-\d{4}-\d{2}(?:-\d{2})?$/;

const RULES = {
  taxRate: 0.0825,
  taxableCustomers: ["XTO", "BTA", "BTA OIL & GAS", "BURLESON"],
  nonTaxableCustomers: ["COTERRA", "DIAMONDBACK"],
  noDeliveryCustomers: ["SUMMIT"],
  afterHoursDelivery: 450,
  endUserDelivery: 350,
  inspectionTrigger: "1014-0142-00",
  inspectionPN: "1004-0009-00",
  inspectionPrice: 450,
  stampCustomers: ["XTO"],
  diamondbackAFE: true
};

const ASSET_DB_NAME="salesOrderAuditorAssets";
function openAssetDB(){
  return new Promise((resolve,reject)=>{
    if(!("indexedDB" in window)){reject(new Error("IndexedDB is not available in this browser."));return;}
    const req=indexedDB.open(ASSET_DB_NAME,1);
    req.onupgradeneeded=()=>{if(!req.result.objectStoreNames.contains("files"))req.result.createObjectStore("files");};
    req.onsuccess=()=>resolve(req.result);req.onerror=()=>reject(req.error||new Error("Could not open local file storage."));
  });
}
async function saveOriginalAsset(kind,file){
  const db=await openAssetDB();
  await new Promise((resolve,reject)=>{
    const tx=db.transaction("files","readwrite");tx.objectStore("files").put({blob:file,name:file.name,type:file.type||"application/octet-stream",savedAt:new Date().toISOString()},kind);
    tx.oncomplete=resolve;tx.onerror=()=>reject(tx.error||new Error("Could not save original file."));
  });db.close();
}
async function getOriginalAsset(kind){
  const db=await openAssetDB();const result=await new Promise((resolve,reject)=>{
    const req=db.transaction("files","readonly").objectStore("files").get(kind);req.onsuccess=()=>resolve(req.result||null);req.onerror=()=>reject(req.error);
  });db.close();return result;
}
function downloadBlob(blob,fileName){
  const url=URL.createObjectURL(blob),a=document.createElement("a");a.href=url;a.download=fileName;document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),1000);
}
async function downloadStoredAsset(kind){
  try{
    const original=await getOriginalAsset(kind);
    if(original?.blob){downloadBlob(original.blob,original.name||kind);return;}
  }catch(err){console.warn("Original file storage unavailable:",err);}
  if(kind==="priceList"){
    if(!state.priceList.size){alert("No Price List is currently loaded.");return;}
    const rows=[["PartNumber","Pricing_UnitPrice0"],...Array.from(state.priceList.entries()).map(([pn,price])=>[pn,price])];
    const csv=rows.map(row=>row.map(v=>'"'+String(v).replace(/"/g,'""')+'"').join(",")).join("\r\n");
    const meta=JSON.parse(localStorage.getItem("soPriceListMeta_v2")||"null");
    const name=(meta?.fileName||"OSI_Price_List").replace(/\.(xlsx?|csv)$/i,"")+"_backup.csv";
    downloadBlob(new Blob([csv],{type:"text/csv;charset=utf-8"}),name);
    alert("The original Excel file was not saved by the earlier app version. A CSV backup of the loaded PN and prices has been downloaded.");
    return;
  }
  if(!state.procedureRules){alert("No Procedure is currently loaded.");return;}
  const meta=JSON.parse(localStorage.getItem("soaProcedureMeta_v2")||"null");
  const name=(meta?.fileName||"Sales_Order_Procedure").replace(/\.pdf$/i,"")+"_rules_backup.json";
  downloadBlob(new Blob([JSON.stringify(state.procedureRules,null,2)],{type:"application/json"}),name);
  alert("The original PDF was not saved by the earlier app version. A JSON backup of the extracted Procedure rules has been downloaded. Keep the original PDF separately.");
}
let supabase=null, cloudUser=null;
async function initCloud(){
  try{
    const response=await fetch("/api/config",{cache:"no-store"});
    if(!response.ok) throw new Error("Vercel configuration endpoint is unavailable.");
    const config=await response.json();
    if(!config.supabaseUrl||!config.supabaseAnonKey) throw new Error("Supabase environment variables are not configured in Vercel.");
    supabase=createClient(config.supabaseUrl,config.supabaseAnonKey);
    const {data:{session}}=await supabase.auth.getSession();
    cloudUser=session?.user||null; updateAuthUI();
    supabase.auth.onAuthStateChange((_event,session)=>{
      cloudUser=session?.user||null; updateAuthUI();
      if(cloudUser){ loadSharedHistory(); loadSharedConfigAssets(); }
    });
    if(cloudUser){ await loadSharedHistory(); await loadSharedConfigAssets(); }
  }catch(err){if($("authMessage"))$("authMessage").textContent="Shared history is not connected yet: "+err.message+" Local auditing remains available.";}
}
async function uploadSharedConfigAsset(kind,file){
  if(!supabase||!cloudUser) return false;
  const path=kind==="priceList"?"price-list.xlsx":"sales-order-procedure.pdf";
  const {error}=await supabase.storage.from("shared-config").upload(path,file,{upsert:true,contentType:file.type||"application/octet-stream",cacheControl:"0"});
  if(error) throw error;
  const status=$(kind==="priceList"?"priceListStatus":"procedureStatus");
  status.textContent += " · Shared version updated for all users.";
  return true;
}
async function loadSharedConfigAssets(){
  if(!supabase||!cloudUser)return;
  for(const [kind,path,name] of [
    ["priceList","price-list.xlsx","Shared_Price_List.xlsx"],
    ["procedure","sales-order-procedure.pdf","Shared_Sales_Order_Procedure.pdf"]
  ]){
    try{
      const {data,error}=await supabase.storage.from("shared-config").download(path);
      if(error){ if(!/not found|object not found|404/i.test(error.message||"")) console.warn("Shared "+kind+" download:",error.message); continue; }
      const file=new File([data],name,{type:kind==="priceList"?"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet":"application/pdf",lastModified:Date.now()});
      if(kind==="priceList") loadPriceList({target:{files:[file]},shared:true});
      else await loadProcedure({target:{files:[file]},shared:true});
      const status=$(kind==="priceList"?"priceListStatus":"procedureStatus");
      if(status) status.textContent += " · Loaded from shared storage.";
    }catch(err){console.warn("Could not load shared "+kind+":",err);}
  }
}
function updateAuthUI(){
  if(!$("authState"))return;
  $("authState").textContent=cloudUser?"Signed in: "+cloudUser.email:"Not signed in";
  $("signInBtn").hidden=!!cloudUser;$("signOutBtn").hidden=!cloudUser;
  $("authMessage").textContent=cloudUser?"Shared history connected. Audits can be saved and checked across authorized users.":"Sign in to enable shared history and duplicate detection. Local auditing remains available.";
}
async function signInCloud(){
  if(!supabase){$("authMessage").textContent="Cloud connection is not ready. Refresh and try again.";return;}
  const email=$("authEmail").value.trim(),password=$("authPassword").value;
  if(!email||!password){$("authMessage").textContent="Enter your company email and password.";return;}
  $("signInBtn").disabled=true;
  try{const {error}=await supabase.auth.signInWithPassword({email,password});if(error)throw error;$("authPassword").value="";await loadSharedHistory();}
  catch(err){$("authMessage").textContent="Sign-in failed: "+err.message;}
  finally{$("signInBtn").disabled=false;}
}
async function signOutCloud(){if(!supabase)return;const {error}=await supabase.auth.signOut();if(error){$("authMessage").textContent=error.message;return;}cloudUser=null;updateAuthUI();}
async function loadSharedHistory(){
  if(!supabase||!cloudUser)return;
  const {data,error}=await supabase.from("audit_records").select("*").order("created_at",{ascending:false}).limit(500);
  if(error){$("authMessage").textContent="Shared history could not be loaded: "+error.message;return;}
  const remote=(data||[]).map(x=>({so:x.document_number,customer:x.customer,date:x.created_at,status:x.audit_status,errors:x.error_count,deliveryDate:x.delivery_date||"",deliveryTime:x.delivery_time||"",padKey:x.pad_key||"",soldToWell:x.sold_to_well||"",shipToWell:x.ship_to_well||"",hasDeliveryCharge:!!x.has_delivery_charge,deliveryCovered:false,documentType:x.document_type,documentSnapshot:x.document_snapshot||null}));
  const local=JSON.parse(localStorage.getItem("soAuditHistory")||"[]");
  const merged=[...remote,...local.filter(x=>!remote.some(y=>normalize(y.so)===normalize(x.so)&&(y.documentType||"so")===(x.documentType||"so")))];
  localStorage.setItem("soAuditHistory",JSON.stringify(merged.slice(0,700)));renderHistory();
  $("authMessage").textContent="Shared history loaded: "+remote.length+" record(s).";
}
function duplicateAuditRecord(d){
  const type=$("documentType").value==="quote"?"quote":"so",number=normalize(d.so);
  if(!number)return null;
  return (JSON.parse(localStorage.getItem("soAuditHistory")||"[]")).find(x=>(x.documentType||"so")===type&&normalize(x.so)===number)||null;
}
function buildDocumentSnapshot(d){
  const cleanText=value=>normalize(value);
  const items=(d.items||[]).map(x=>({
    pn:cleanText(x.pn),desc:cleanText(x.desc),qty:Number(x.qty||0),
    price:Number(Number(x.price||0).toFixed(2)),discount:Number(Number(x.discount||0).toFixed(3))
  })).sort((a,b)=>JSON.stringify(a).localeCompare(JSON.stringify(b)));
  return {
    customer:cleanText(d.customer),soldTo:cleanText(d.soldTo),shipTo:cleanText(d.shipTo),
    soldToWell:cleanText(d.soldToWell),shipToWell:cleanText(d.shipToWell),
    contact:cleanText(d.contact),phone:cleanText(d.phone),date:String(d.date||""),
    time:String(d.time||""),deliveryText:cleanText(d.deliveryText),
    shippingMethod:cleanText(d.shippingMethod),salesPerson:cleanText(d.salesPerson),
    notes:cleanText(d.notes),subtotal:Number(Number(d.subtotal||0).toFixed(2)),
    tax:Number(Number(d.tax||0).toFixed(2)),total:Number(Number(d.total||0).toFixed(2)),items
  };
}
function findDuplicateOrderContent(d){
  if($("documentType").value==="quote")return null;
  const snapshot=JSON.stringify(buildDocumentSnapshot(d));
  return (JSON.parse(localStorage.getItem("soAuditHistory")||"[]")).find(x=>
    (x.documentType||"so")==="so" &&
    normalize(x.so)!==normalize(d.so) &&
    x.documentSnapshot &&
    JSON.stringify(x.documentSnapshot)===snapshot
  )||null;
}
async function saveSharedAudit(d,errorCount){
  if(!supabase||!cloudUser)return;
  const type=$("documentType").value==="quote"?"quote":"so";
  const deliveryItems=d.items.filter(x=>/DELIVERY\\s+CHARGE|AFTER\\s+HOURS\\s+DELIVERY|END\\s+USER\\s+DELIVERY|RUSH\\s+DELIVERY/i.test(x.desc)||["1004-0002-00","1004-0005-00","1004-0011-00"].includes(x.pn));
  const payload={document_type:type,document_number:String(d.so||"").trim(),customer:d.customer||"",salesperson:d.salesPerson||"",sold_to:d.soldTo||"",ship_to:d.shipTo||"",sold_to_well:d.soldToWell||"",ship_to_well:d.shipToWell||"",pad_key:deliveryPadKey(d.shipToWell||d.soldToWell)||"",delivery_date:type==="so"?(d.date||null):null,delivery_time:type==="so"?(d.time||null):null,has_delivery_charge:deliveryItems.length>0,delivery_charge_items:deliveryItems,line_items:d.items,document_snapshot:buildDocumentSnapshot(d),subtotal:d.subtotal,tax:d.tax,total:d.total,audit_status:errorCount?"NOT APPROVED":"APPROVED",error_count:errorCount,audited_by:cloudUser.id};
  if(!payload.document_number)return;
  const {error}=await supabase.from("audit_records").insert(payload);
  if(error){$("authMessage").textContent=error.code==="23505"?"Duplicate document number: already exists in shared history.":"Shared upload failed: "+error.message;return;}
  $("authMessage").textContent="Audit uploaded to shared history.";await loadSharedHistory();
}

function resetAuditSummary(message="Document changed. Analyze it and run the audit to see the current result."){
  $("resultBanner").className="result neutral";
  $("resultBanner").textContent=message;
}
$("signInBtn").onclick=signInCloud;
$("signOutBtn").onclick=signOutCloud;
$("pdfInput").addEventListener("change", e => {
  resetAuditSummary();
  state.pdfFile = e.target.files[0] || null;
  $("fileName").textContent = state.pdfFile ? state.pdfFile.name : "No PDF selected";
  $("analyzeBtn").disabled = !state.pdfFile;
});
$("dropzone").addEventListener("dragover", e => { e.preventDefault(); $("dropzone").classList.add("drag"); });
$("dropzone").addEventListener("dragleave", () => $("dropzone").classList.remove("drag"));
$("dropzone").addEventListener("drop", e => {
  e.preventDefault(); $("dropzone").classList.remove("drag");
  resetAuditSummary();
  state.pdfFile = e.dataTransfer.files[0];
  if(state.pdfFile?.type === "application/pdf"){
    $("fileName").textContent = state.pdfFile.name; $("analyzeBtn").disabled = false;
  }
});
$("analyzeBtn").onclick = analyzePDF;
$("documentType").addEventListener("change",()=>{ resetAuditSummary("Audit type changed. Analyze the document and run the audit again."); const q=$("documentType").value==="quote"; const labelFor=id=>$(id).closest("label"); $("soNumber").closest("label").childNodes[0].textContent=q?"Quote Number":"SO Number"; $("soldTo").closest("label").childNodes[0].textContent=q?"Quote To":"Sold To"; $("deliveryDate").closest("label").childNodes[0].textContent=q?"Quote Date":"Delivery Date"; $("deliveryTime").closest("label").childNodes[0].textContent=q?"Quote Expiration":"Delivery Time"; $("deliveryText").closest("label").childNodes[0].textContent=q?"Shipping":"Delivery Text"; ["contact","phone"].forEach(id=>{labelFor(id).style.display=q?"none":"";}); $("procedureHeading").textContent=q?"4. Quote Review":"4. Sales Order Procedure"; });
$("documentType").dispatchEvent(new Event("change"));
$("auditBtn").onclick = runAudit;
$("addItemBtn").onclick = () => addItem();
$("xlsxInput").onchange = loadPriceList;
$("procedureInput").onchange = loadProcedure;
$("downloadPriceListBtn").onclick=()=>downloadStoredAsset("priceList");
$("downloadProcedureBtn").onclick=()=>downloadStoredAsset("procedure");
$("saveDraftBtn").onclick = saveDraft;
$("loadDraftBtn").onclick = loadDraft;
$("exportHistoryBtn").onclick = exportHistory;
$("clearHistoryBtn").onclick = () => {
  if(confirm("Clear all local history?")) { localStorage.removeItem("soAuditHistory"); renderHistory(); }
};

function money(n){ return Number(n||0).toLocaleString("en-US",{style:"currency",currency:"USD"}); }
function normalize(s){ return String(s||"").toUpperCase().replace(/\s+/g," ").trim(); }
function customerKey(s){
  const x=normalize(s);
  if(x.includes("DIAMONDBACK")) return "DIAMONDBACK";
  if(x.includes("COTERRA")) return "COTERRA";
  if(/\bXTO(?:\s+ENERGY)?(?:\s+INC\.?)?\b/.test(x)) return "XTO";
  if(x.includes("BTA")) return "BTA";
  if(x.includes("SUMMIT")) return "SUMMIT";
  if(x.includes("BURLESON")) return "BURLESON";
  if(x.includes("APACHE")) return "APACHE";
  return x;
}
function parseMoney(s){
  if(s==null) return null;
  const x=String(s).replace(/[$,]/g,"").match(/-?\d+(?:\.\d+)?/);
  return x ? Number(x[0]) : null;
}
function setValue(id,v){ $(id).value = v ?? ""; }

async function extractPDFText(file){
  const buf=await file.arrayBuffer();
  const pdf=await pdfjsLib.getDocument({data:buf}).promise;
  const pages=[];
  const allTexts=[];
  for(let pageNo=1;pageNo<=pdf.numPages;pageNo++){
    const page=await pdf.getPage(pageNo);
    const content=await page.getTextContent();
    const items=content.items.map(x=>({
      text:x.str||"",
      x:x.transform?.[4]??0,
      y:x.transform?.[5]??0,
      w:x.width??0
    })).filter(x=>x.text.trim());

    const rows=[];
    for(const item of items){
      let row=rows.find(r=>Math.abs(r.y-item.y)<6);
      if(!row){row={y:item.y,items:[]};rows.push(row);}
      row.items.push(item);
    }
    rows.sort((a,b)=>b.y-a.y);
    rows.forEach(r=>r.items.sort((a,b)=>a.x-b.x));
    const lines=rows.map(r=>({
      y:r.y,
      items:r.items,
      text:r.items.map(x=>x.text).join(" ").replace(/\s+/g," ").trim()
    }));
    pages.push({pageNo,items,rows:lines});
    allTexts.push(lines.map(x=>x.text).join("\n"));
  }
  state.pdfLayout=pages;
  return allTexts.join("\n");
}

function findPartyColumn(label){
  const target=normalize(label).replace(/:$/,"");
  for(const page of state.pdfLayout||[]){
    for(const row of page.rows){
      const sorted=[...row.items].sort((a,b)=>a.x-b.x);
      let labelItem=null;
      for(let i=0;i<sorted.length;i++){
        const one=normalize(sorted[i].text).replace(/:$/,"");
        const two=i+1<sorted.length ? normalize(sorted[i].text+" "+sorted[i+1].text).replace(/:$/,"") : "";
        if(one===target || two===target){ labelItem=sorted[i]; break; }
      }
      if(!labelItem) continue;
      const isSold=target==="SOLD TO";
      let otherX=null;
      for(let i=0;i<sorted.length;i++){
        const one=normalize(sorted[i].text).replace(/:$/,"");
        const two=i+1<sorted.length ? normalize(sorted[i].text+" "+sorted[i+1].text).replace(/:$/,"") : "";
        const opposite=isSold?"SHIP TO":"SOLD TO";
        if(one===opposite || two===opposite){ otherX=sorted[i].x; break; }
      }
      if(otherX===null) continue;
      const soldX=isSold?labelItem.x:otherX;
      const shipX=isSold?otherX:labelItem.x;
      return {page,rowY:row.y,soldX,shipX,midpoint:(soldX+shipX)/2,labelX:labelItem.x};
    }
  }
  return null;
}

function columnBlockFromLayout(label){
  const found=findPartyColumn(label);
  if(!found) return [];
  const {page,rowY,midpoint,soldX,shipX}=found;
  const isSold=normalize(label)==="SOLD TO";
  const rows=page.rows
    .filter(r=>r.y<rowY && r.y>rowY-150)
    .map(r=>{
      const texts=r.items.filter(it=>{
        // Split the page into two independent columns using the midpoint
        // between the actual Sold To and Ship To headings. This prevents
        // the left company from leaking into the Ship To result.
        return isSold
          ? it.x >= soldX-10 && it.x < midpoint
          : it.x >= midpoint && it.x < (shipX+330);
      }).sort((a,b)=>a.x-b.x).map(it=>it.text);
      return {y:r.y,text:texts.join(" ").replace(/\s+/g," ").trim()};
    })
    .filter(r=>r.text);
  return rows;
}

function extractShipWellDirect(){
  // Robust fallback for Odessa PDFs where the well is on the line directly
  // beneath the Ship To company, but the generic party parser misses it.
  for(const page of state.pdfLayout||[]){
    const found=findPartyColumn("Ship To");
    if(!found || found.page!==page) continue;
    const {rowY,shipX}=found;
    const rows=page.rows
      .filter(r=>r.y<rowY && r.y>rowY-90)
      .map(r=>({
        y:r.y,
        text:r.items
          .filter(it=>it.x>=shipX-8 && it.x<610)
          .sort((a,b)=>a.x-b.x)
          .map(it=>it.text).join(" ").replace(/\s+/g," ").trim()
      }))
      .filter(r=>r.text);
    let companySeen=false;
    for(const row of rows){
      let candidate=cleanPartyLine(row.text);
      if(!candidate || isAddressLine(candidate)) continue;
      if(!companySeen){
        companySeen=true;
        // Sometimes PDF.js combines the company and well into one text row.
        const combined=candidate.match(/^(?:APACHE|XTO ENERGY INC|PIONEER(?: NATURAL RESOURCES)?|OCCIDENTAL PERMIAN)\s+(.+\d[^,]*)[,]?$/i);
        if(combined && looksLikeWell(combined[1])) return combined[1].trim();
        continue;
      }
      candidate=candidate.split(",")[0].trim();
      if(looksLikeWell(candidate)) return candidate;
    }
  }
  return "";
}

function cleanPartyLine(x){
  return String(x||"").replace(/\s+/g," ").replace(/,$/,"").trim();
}
function isAddressLine(x){
  const n=normalize(x);
  return !n ||
    /^(?:P\.?\s*O\.?\s+BOX)\s+\d+\b/.test(n) ||
    /^\d+\s+/.test(n) ||
    /\b(?:STREET|ST|ROAD|RD|AVENUE|AVE|HIGHWAY|HWY|DRIVE|DR|LANE|LN|BOULEVARD|BLVD|PARKWAY|PKWY|WAY)\b/.test(n) ||
    /\b(?:TX|OK|LA|CO|ND|NM|PA|KS|WY|UT)\s+\d{5}(?:-\d{4})?\b/.test(n) ||
    /^ODESSA SEPARATOR/.test(n) ||
    /^1001 E\. PEARL/.test(n) ||
    /^DELIVERY TICKET/.test(n) ||
    /^SHIPPING METHOD/.test(n) ||
    /^CUSTOMER P\/?O/.test(n) ||
    /^INVENTORY LOCATION/.test(n) ||
    /^432[-\s]/.test(n) ||
    /^SO\d+/.test(n);
}
function looksLikeWell(x){
  const n=normalize(x);
  if(!n || isAddressLine(n)) return false;
  // Reject fragments of the billing company/address that PDF text extraction
  // can split into a separate token row (for example "INC 810").
  if(/^(?:INC|LLC|CORP|CORPORATION|COMPANY)\s+\d+(?:\s+\d+)?$/.test(n)) return false;
  if(/^(?:XTO|ENERGY|BTA|APACHE|DIAMONDBACK|ODESSA)\s+(?:INC|CORP|LLC)?\s*\d*$/i.test(n)) return false;
  // A well must contain a number and enough identifying text to avoid
  // treating a company suffix or a street-number fragment as its name.
  if(!/\d/.test(n)) return false;
  const alphaTokens=n.split(/\s+/).filter(token=>/[A-Z]/.test(token));
  const numberTokens=n.split(/\s+/).filter(token=>/\d/.test(token));
  // Accept short but valid well names such as "SCRRU 207" (one word + one number).
  // PO BOX address lines are explicitly excluded by isAddressLine above.
  if(alphaTokens.length===0 || (alphaTokens.length===1 && numberTokens.length<1)) return false;
  if(/^(?:\d{1,2}[\/\-]\d{1,2}[\/\-]\d{2,4}|\d{1,2}:\d{2})/.test(n)) return false;
  if(/^(?:DELIVERY|SHIP DATES?|SALES PERSON|CONTACT|CUSTOMER P\/?O|INVENTORY|DELIVERY TICKET|SHIPPING METHOD)/i.test(n)) return false;
  return true;
}

function extractCompanyAndWell(label, fallbackText){
  const block=columnBlockFromLayout(label);
  if(block.length){
    const useful=[];
    for(const r of block){
      const candidate=cleanPartyLine(r.text);
      if(!candidate || isAddressLine(candidate)) continue;
      if(/^(?:DELIVERY TICKET|SHIPPING METHOD|CUSTOMER P\/?O|INVENTORY LOCATION|DELIVERY|SHIP DATES?|SALES PERSON|CONTACT)\b/i.test(candidate)) break;
      useful.push(candidate);
      if(useful.length>=3) break;
    }
    const company=useful[0]||"";
    let well="";
    for(let i=1;i<useful.length;i++){
      const candidate=useful[i];
      if(!looksLikeWell(candidate)) continue;

      // In some Odessa PDFs the well is split across two visual lines:
      // "DAVIDSON" / "HALE 62E 5H,". Rejoin the preceding name fragment.
      // A trailing comma marks the end of the Ship To well line; never append
      // city/address text such as "FORT WORTH" from later lines.
      let wellText=candidate.split(",")[0].trim();
      if(i>1){
        const previous=useful[i-1];
        if(previous && !/\d/.test(previous) && !isAddressLine(previous) &&
           !/^(?:XTO ENERGY INC|BTA OIL & GAS|COTERRA(?: ENERGY)?|DIAMONDBACK(?: ENERGY)?|APACHE(?: CORP| CORPORATION)?)$/i.test(previous)){
          wellText=previous+" "+wellText;
        }
      }
      if(looksLikeWell(wellText)){ well=wellText; break; }
    }
    return {company,well};
  }

  // Text-layer fallback. Look at the label, then the company and the next
  // non-address line. This handles PDFs where the column coordinates are
  // missing or the text is emitted in an unusual order.
  const raw=String(fallbackText||"");
  const lab=label.replace(/\s+/g," ");
  const other=label.toLowerCase()==="sold to" ? "Ship To" : "(?:Delivery Ticket|Odessa Separator Inc|Shipping Method)";
  const flat=raw.replace(/\s+/g," ");
  const rx=new RegExp(lab+"\s*:?\s*(.{2,160}?)(?=\s+"+other+")","i");
  const m=flat.match(rx);
  if(m){
    const chunk=cleanPartyLine(m[1]);
    // Prefer a known company at the start of the block.
    const companyMatch=chunk.match(/^(PIONEER NATURAL RESOURCES|XTO ENERGY INC|BTA OIL & GAS|COTERRA(?: ENERGY)?|DIAMONDBACK(?: ENERGY)?|APACHE(?: CORP| CORPORATION)?|CHEVRON(?: USA)?|EXXON MOBIL)(?=\s|$)/i);
    const company=companyMatch?cleanPartyLine(companyMatch[1]):cleanPartyLine(chunk.split(/\s+(?=\d+\s)/)[0]||chunk);
    const rest=chunk.slice(company.length).trim();
    const parts=rest.split(/\s+(?=[A-Z][A-Z0-9 &'./-]*\d)/).map(x=>String(x||"").trim()).filter(Boolean);
    let well="";
    for(let i=0;i<parts.length;i++){
      // The well line may end with a comma before the city/state address.
      // Treat that comma as a hard boundary so "FORT WORTH" is never appended.
      let candidate=parts[i].split(",")[0].trim();
      if(!looksLikeWell(candidate)) continue;

      // PDF text extraction can split a multi-word well across runs:
      // "DAVIDSON" + "HALE 62E 5H,". Join a preceding alphabetic fragment.
      if(i>0){
        const previous=parts[i-1].split(",")[0].trim();
        const isKnownCompany=/^(?:XTO ENERGY INC|BTA OIL & GAS|COTERRA(?: ENERGY)?|DIAMONDBACK(?: ENERGY)?|APACHE(?: CORP| CORPORATION)?)$/i.test(previous);
        if(previous && !/\d/.test(previous) && !isKnownCompany && !isAddressLine(previous)){
          candidate=previous+" "+candidate;
        }
      }
      if(looksLikeWell(candidate)){ well=candidate; break; }
    }
    return {company,well};
  }
  return {company:"",well:""};
}

function firstMatch(text, regex){
  const m=text.match(regex); return m ? (m[1]||m[0]).trim() : "";
}

function parseSO(text){
  const lines=text.split(/\r?\n/).map(x=>x.replace(/\s+/g," ").trim()).filter(Boolean);
  const t=lines.join(" ");

  const so=firstMatch(t, /\bSO[-\s]?(\d{4,})\b/i);
  const shippingMethodMatch=t.match(/Shipping\s+Method\s*:?\s*(Field\s+Service)\b/i);
  state.shippingMethod=shippingMethodMatch?shippingMethodMatch[1].replace(/\s+/g," ").trim():"";

  // Phone formats seen on Odessa SOs include "+ 1 4322907927".
  const phone=firstMatch(t, /(\+\s*1\s*\d{10}|\+?1[\s.-]?\(?\d{3}\)?[\s.-]?\d{3}[\s.-]?\d{4})/);

  // Delivery date/time can appear in the Notes as:
  //   Delivery: 9/24/2026 4:00 PM
  // but many Odessa SOs also repeat the date under every item as:
  //   Ship Dates:
  //   1 by 9/24/2026
  // Prefer the explicit Delivery line, then fall back to Ship Dates.
  const deliveryLine = t.match(/Delivery\s*:\s*(\d{1,2}[\/\-]\d{1,2}[\/\-]\d{4})(?:\s+((?:0?[1-9]|1[0-2]):[0-5]\d\s*(?:AM|PM)))?/i);
  const shipDateLine = t.match(/Ship\s+Dates?\s*:\s*\d+\s+by\s+(\d{1,2}[\/\-]\d{1,2}[\/\-]\d{4})/i);
  const date = deliveryLine?.[1] || shipDateLine?.[1] || '';
  const time = deliveryLine?.[2] || '';

  // Sold To / Ship To are two side-by-side columns in the Odessa PDF.
  // The previous parser flattened both columns into one line, which could
  // produce an empty Customer and a Ship To containing the entire address.
  const soldBlock=extractCompanyAndWell("Sold To",t);
  const shipBlock=extractCompanyAndWell("Ship To",t);

  // Company names are extracted from each column's own PDF coordinates.
  // Do not override Ship To with a regex over flattened text: PDF.js may emit
  // both companies on the same visual line, causing the Sold To company to
  // be selected for both fields.
  // Odessa SO structure: the company normally appears in both Sold To and
  // Ship To. The well can appear on the following line in the party block.
  // Customer must come from the company name, never from the address/well.
  let customer=soldBlock.company || shipBlock.company || "";
  let soldTo=soldBlock.company || customer || "";
  let shipTo=shipBlock.company || customer || "";
  let soldToWell=soldBlock.well || "";
  let shipToWell=shipBlock.well || "";
  if(!shipToWell) shipToWell=extractShipWellDirect();

  // Last-resort company detection from the flattened text. This is only a
  // fallback; coordinate-based extraction above is the primary parser.
  if(!customer){
    const companyMatch=t.match(/(?:Sold To|Ship To)\s*:\s*(XTO ENERGY INC|BTA OIL & GAS|COTERRA(?: ENERGY)?|DIAMONDBACK[^\s]*)/i);
    if(companyMatch) customer=companyMatch[1].trim();
    soldTo=soldTo||customer;
    shipTo=shipTo||customer;
  }
  // Odessa SO convention: the well name is in the SHIP TO block,
  // immediately below the customer/company line. Do not infer a well from
  // Sold To because the next line there is normally the billing address.
  soldToWell="";
  if(!shipToWell){
    for(const page of state.pdfLayout||[]){
      for(const row of page.rows){
        const rt=normalize(row.text);
        if(rt!=="SHIP TO:" && rt!=="SHIP TO") continue;

        // PDF coordinates increase downward. Look only BELOW the Ship To
        // header and stay inside the Ship To column.
        const labelItem=row.items.find(it=>normalize(it.text).includes("SHIP TO"));
        const soldItem=row.items.find(it=>normalize(it.text).includes("SOLD TO"));
        // Anchor extraction to the Ship To column itself, not merely
        // to the left edge of the Sold To column.
        const minX=labelItem ? labelItem.x-10 : (soldItem ? soldItem.x+350 : 0);
        const nextRows=page.rows
          .filter(r=>r.y<row.y && r.y>row.y-120)
          .map(r=>({
            y:r.y,
            text:r.items
              .filter(it=>it.x>=minX)
              .sort((a,b)=>a.x-b.x)
              .map(it=>it.text).join(" ").replace(/\s+/g," ").trim()
          }))
          .filter(r=>r.text);

        // First non-address line is the company; the next suitable line is
        // the well. This avoids interpreting "810 HOUSTON STREET" as a well.
        const candidates=nextRows.map(r=>cleanPartyLine(r.text)).filter(x=>x && !isAddressLine(x));
        if(candidates.length>1){
          const well=candidates.slice(1).find(x=>looksLikeWell(x));
          if(well) shipToWell=well;
        }
      }
    }
  }

  const salespersonLine=lines.find(x=>/^Sales\s*person\s*:/i.test(x))||"";
  state.salesPerson=salespersonLine.replace(/^Sales\s*person\s*:\s*/i,"").trim();

  const contactLine=lines.find(x=>/^Contact\s*:/i.test(x))||"";
  const contact=contactLine.replace(/^Contact\s*:\s*/i,"").replace(/\s*-\s*(?:\+\s*1\s*)?\d[\d\s().-]+$/,"").trim();

  setValue("soNumber",so);
  setValue("customer",customer);
  setValue("soldTo",soldTo);
  setValue("shipTo",shipTo);
  setValue("soldToWell",soldToWell);
  setValue("shipToWell",shipToWell);
  setValue("phone",phone);
  setValue("contact",contact);
  setValue("salesPerson",state.salesPerson);

  if(date){
    const [m,d,y]=date.split(/[\/\-]/);
    setValue("deliveryDate",`${y}-${String(m).padStart(2,"0")}-${String(d).padStart(2,"0")}`);
  }
  if(time){
    const tm=time.match(/(\d{1,2}):(\d{2})\s*(AM|PM)/i);
    if(tm){
      let h=Number(tm[1]); if(tm[3].toUpperCase()==="PM" && h<12) h+=12; if(tm[3].toUpperCase()==="AM" && h===12) h=0;
      setValue("deliveryTime",`${String(h).padStart(2,"0")}:${tm[2]}`);
    }
  }
  // Keep a visible trace of where the delivery date came from. This helps
  // verify the parser when a SO uses Ship Dates instead of a Delivery note.
  if(date){
    const sourceLabel = deliveryLine ? "Delivery note" : "Ship Dates";
    const currentDeliveryText = $("deliveryText").value || "";
    if(!currentDeliveryText) setValue("deliveryText", `${sourceLabel}: ${date}${time ? ` ${time}` : ""}`);
  }

  // Preserve the complete Notes section for documented zero-charge/reinstalled items.
  const notesIdx=lines.findIndex(x=>/^Notes\s*:/i.test(x));
  let extractedNotes="";
  if(notesIdx>=0){
    const noteLines=[];
    for(let i=notesIdx;i<lines.length;i++){
      if(i>notesIdx && /^(?:Subtotal|Tax|Total|Sign|Date)\s*$/i.test(lines[i])) break;
      noteLines.push(lines[i]);
    }
    extractedNotes=noteLines.join(" ").replace(/^Notes\s*:\s*/i,"").trim();
  }
  // STAMP phrases may be highlighted outside the Notes block in Odessa SO PDFs.
  // Keep the full Notes text, while also preserving any recognized stamp instruction
  // found anywhere in the extracted PDF text (same behavior as the prior version).
  const recognizedStampPhrase=[
    "PLEASE GET STAMPED",
    "GET STAMP!",
    "GET THE STAMP!",
    "PLEASE PROVIDE AFE & GL ACCOUNT"
  ].find(phrase=>t.toUpperCase().includes(phrase));
  if(recognizedStampPhrase && !extractedNotes.toUpperCase().includes(recognizedStampPhrase)){
    extractedNotes=(extractedNotes+" "+recognizedStampPhrase).trim();
  }
  setValue("notes",extractedNotes);

  // Totals in Odessa PDFs can be stacked vertically:
  // Total -> amount -> Tax -> amount -> Subtotal -> amount.
  const totalIdx=lines.findIndex(x=>/^Total\s*$/i.test(x));
  let totalVal=null, taxVal=null, subtotalVal=null;
  if(totalIdx>=0){
    totalVal=parseMoney(lines[totalIdx+1]);
    for(let i=totalIdx+1;i<Math.min(lines.length,totalIdx+12);i++){
      if(/^Tax\s*$/i.test(lines[i])) taxVal=parseMoney(lines[i+1]);
      if(/^Subtotal\s*$/i.test(lines[i])) subtotalVal=parseMoney(lines[i+1]);
    }
  }
  // Fallback for inline formats.
  if(totalVal==null) totalVal=parseMoney(firstMatch(t, /Total\s*\$?\s*([\d,]+\.\d{2})/i));
  if(taxVal==null) taxVal=parseMoney(firstMatch(t, /(?:Sale Tax|Tax)\s*\$?\s*([\d,]+\.\d{2})/i));
  if(subtotalVal==null) subtotalVal=parseMoney(firstMatch(t, /Subtotal\s*\$?\s*([\d,]+\.\d{2})/i));

  setValue("subtotal",subtotalVal);
  setValue("tax",taxVal);
  setValue("total",totalVal);

  $("itemsBody").innerHTML="";
  state.items=[];

  // Odessa item parser V1.6
  // Do NOT require the line to start with "Ln# + PN". PDF.js can position
  // the line number and PN as separate text runs. Instead, locate every PN
  // globally inside the item-table text and parse the first Qty/UnitPrice/EA
  // Amount pattern that follows it.
  const itemRows=[];
  const pnRegex=/\b\d{2,4}-\d{4}-\d{2}(?:-\d{2})?\b/g;
  // In Odessa PDFs the "Return Policy" block is on page 1 BEFORE the
  // actual item rows on page 2. Therefore it cannot be used as item-table end.
  // Start at the first table header, then scan the rest of the document.
  const tableStart=t.search(/Ln#\s+Description\s+Rev\s+Quantity\s+Unit Price/i);
  const from=tableStart>=0 ? tableStart : 0;
  const itemArea=t.slice(from);
  const pns=[...itemArea.matchAll(pnRegex)];
  const seen=new Set();

  pns.forEach((m,idx)=>{
    const pn=m[0];
    if(seen.has(pn)) return;
    seen.add(pn);

    const next=pns[idx+1];
    const segment=itemArea.slice(m.index + pn.length, next ? next.index : itemArea.length)
      .replace(/\s+/g," ").trim();

    // First occurrence after the PN is the item's Qty / Unit Price / Amount.
    // This intentionally does not require it to be at the end of the segment,
    // because "Ship Dates" follows every item in the Odessa PDF.
    // Unit prices may contain 3+ decimal places (e.g. credit-card fee $45.948/EA),
    // while the extended line amount is normally displayed to 2 decimals.
    const priceMatch=segment.match(/(?:^|\s)(\d+(?:\.\d+)?)\s+([\d,]+\.\d{2,4})\s*\/EA(?:\s+(\d+(?:\.\d+)?)(?:%)?)?\s+([\d,]+\.\d{2})(?:\s|$)/);
    // Some SOs leave Unit Price blank and show only Amount $0.00 for a reinstalled tool.
    const zeroAmountMatch=!priceMatch ? segment.match(/(?:^|\s)(\d+(?:\.\d+)?)\s+0\.00(?:\s|$)/) : null;
    if(!priceMatch && !zeroAmountMatch) return;

    const rowMatch=priceMatch||zeroAmountMatch;
    const qty=Number(rowMatch[1]);
    const price=priceMatch ? Number(priceMatch[2].replace(/,/g,"")) : 0;
    const discount=priceMatch && priceMatch[3]!=null ? Number(priceMatch[3]) : 0;
    const amount=priceMatch ? Number(priceMatch[4].replace(/,/g,"")) : 0;

    let desc=segment.slice(0,rowMatch.index + (rowMatch[0].match(/^\s*/)?.[0].length||0)).trim();

    // Remove Rev immediately before Qty when present.
    const rev=desc.match(/^(.*)\s+(\d+)\s*$/);
    if(rev && Number(rev[2]) !== qty) desc=rev[1].trim();

    itemRows.push({pn,desc,qty,price,amount,discount});
  });

  itemRows.forEach(x=>addItem(x.pn,x.desc,x.qty,x.price,x.discount));
  $("status").textContent = `PDF read: ${itemRows.length} item(s) detected. Review the fields and run the audit.`;
  $("status").className = itemRows.length ? "status ok" : "status bad";
}

function addItem(pn="",desc="",qty=1,price="",discount=""){
  const tr=document.createElement("tr");
  tr.innerHTML=`<td><input class="pn" value="${escapeHtml(pn)}"></td>
    <td><input class="desc" value="${escapeHtml(desc)}"></td>
    <td><input class="qty" type="number" min="0" step="1" value="${qty}"></td>
    <td><input class="price" type="number" min="0" step="0.01" value="${price}"></td>
    <td><input class="discount" type="number" min="0" max="100" step="0.01" value="${discount}"></td>
    <td class="listPrice">—</td>
    <td><button class="danger remove">✕</button></td>`;
  tr.querySelector(".remove").onclick=()=>tr.remove();
  tr.querySelector(".pn").oninput=updateListPriceRow;
  tr.querySelector(".price").oninput=updateListPriceRow;
  $("itemsBody").appendChild(tr);
  updateListPriceRow({target:tr.querySelector(".pn")});
}
function escapeHtml(s){return String(s).replaceAll("&","&amp;").replaceAll("<","&lt;").replaceAll('"',"&quot;");}
function updateListPriceRow(e){
  const tr=e.target.closest("tr"), pn=normalize(tr.querySelector(".pn").value);
  const p=state.priceList.get(pn);
  tr.querySelector(".listPrice").textContent=p==null?"—":money(p);
}
function loadPriceList(e){
  const file=e.target.files && e.target.files[0]; if(!file)return;
  saveOriginalAsset("priceList",file).catch(err=>console.warn("Could not preserve original Price List:",err));
  const reader=new FileReader();
  reader.onload=async ev=>{
    try{
      const wb=XLSX.read(ev.target.result,{type:"array",raw:true});
      const sheetName=wb.SheetNames.find(n=>normalize(n)==="PN LIST");
      if(!sheetName) throw new Error(`Worksheet not found "PN LIST". Available sheets: ${wb.SheetNames.join(", ")}`);
      const rows=XLSX.utils.sheet_to_json(wb.Sheets[sheetName],{defval:"",raw:true});
      if(!rows.length) throw new Error("The PN LIST worksheet is empty.");
      const keys=Object.keys(rows[0]);
      const pnKey=keys.find(k=>normalize(k)==="PARTNUMBER");
      const priceKey=keys.find(k=>normalize(k)==="PRICING_UNITPRICE0");
      if(!pnKey || !priceKey) throw new Error("The PN LIST worksheet must contain PartNumber and Pricing_UnitPrice0.");
      const map=new Map();
      rows.forEach(row=>{
        const pn=normalize(row[pnKey]);
        if(!PN_REGEX.test(pn)) return;
        const raw=row[priceKey];
        const price=typeof raw==="number" ? raw : parseMoney(raw);
        if(price!=null && Number.isFinite(price)) map.set(pn,price);
      });
      if(!map.size) throw new Error("No valid prices were found in Pricing_UnitPrice0.");
      state.priceList=map;
      localStorage.setItem("soPriceList_v2",JSON.stringify([...map.entries()]));
      localStorage.setItem("soPriceListMeta_v2",JSON.stringify({fileName:file.name,sheetName,pnKey,priceKey,count:map.size,loadedAt:new Date().toISOString()}));
      localStorage.removeItem("soPriceList");
      document.querySelectorAll(".pn").forEach(x=>updateListPriceRow({target:x}));
      $("priceListStatus").textContent=`🟢 Price List loaded: ${map.size.toLocaleString()} PN | Hoja: ${sheetName} | ${priceKey}`;
      $("priceListStatus").className="status ok";
      renderConfigurationStatus();
      if(!e.shared && cloudUser){
        try{await uploadSharedConfigAsset("priceList",file);}
        catch(err){$("priceListStatus").textContent+=" · Shared upload failed: "+err.message;}
      }else if(!e.shared && !cloudUser){
        $("priceListStatus").textContent+=" · Sign in to share this file with other users.";
      }
    }catch(err){ $("priceListStatus").textContent="❌ Unable to read the Excel file: "+err.message; $("priceListStatus").className="status bad"; renderConfigurationStatus(); }
  };
  reader.readAsArrayBuffer(file);
}

function renderConfigurationStatus(){
  const priceMeta=JSON.parse(localStorage.getItem("soPriceListMeta_v2")||"null");
  const procedureMeta=JSON.parse(localStorage.getItem("soaProcedureMeta_v2")||"null");
  const priceReady=state.priceList instanceof Map && state.priceList.size>0;
  const procedureReady=!!state.procedureRules;
  const complete=priceReady && procedureReady;
  const details=[];
  details.push('<div class="config-file"><span class="config-dot '+(priceReady?"ready":"missing")+'"></span><div><strong>Price List</strong><small>'+(priceReady?(escapeHtml(priceMeta?.fileName||"Excel loaded")+" · "+(priceMeta?.count||state.priceList.size).toLocaleString()+" PN"+(priceMeta?.sheetName?" · Hoja "+escapeHtml(priceMeta.sheetName):"")):"Not uploaded")+'</small></div></div>');
  details.push('<div class="config-file"><span class="config-dot '+(procedureReady?"ready":"missing")+'"></span><div><strong>Sales Order Procedure</strong><small>'+(procedureReady?(escapeHtml(procedureMeta?.fileName||"Procedure uploaded")+" · "+escapeHtml(state.procedureRules.version||"Version not identified")):"Not uploaded")+'</small></div></div>');
  const box=$("configurationStatus");
  if(!box) return;
  box.className="config-status "+(complete?"complete":"incomplete");
  box.innerHTML='<div class="config-heading"><div><strong>'+(complete?"✓ SETUP COMPLETE":"⚠ SETUP INCOMPLETE")+'</strong><small>'+(complete?"Both documents are available in this browser. You can now audit Sales Orders.":"Upload the missing documents to enable reliable auditing.")+'</small></div><span class="config-count">'+(Number(priceReady)+Number(procedureReady))+"/2"+'</span></div><div class="config-files">'+details.join("")+'</div><p class="config-footnote">Files remain stored locally in this browser and are not shared with other users.</p>';
}

function restorePriceList(){
  try{
    const raw=localStorage.getItem("soPriceList_v2");
    state.priceList=raw?new Map(JSON.parse(raw)):new Map();
    const meta=JSON.parse(localStorage.getItem("soPriceListMeta_v2")||"null");
    $("priceListStatus").textContent=state.priceList.size
      ? `🟢 Local Price List available: ${state.priceList.size.toLocaleString()} PN${meta?.sheetName?` | ${meta.sheetName}`:""}`
      : "No Price List has been uploaded yet.";
    $("priceListStatus").className=state.priceList.size?"status ok":"status";
    renderConfigurationStatus();
  }catch{ state.priceList=new Map(); $("priceListStatus").textContent="No Price List has been uploaded yet."; renderConfigurationStatus(); }
}

function cleanProcedureName(s){
  return normalize(String(s||"").replace(/[•\r\n]+/g," ").replace(/\s+/g," ").replace(/[.;]+$/g,"").trim());
}

function parseProcedureLists(text,fileName=""){
  // REV021 moved this section to page 17 and renumbered it from section 7
  // to section 2. Locate it by its stable title, not by page/section number.
  const n=normalize(text);
  const heading="INFORMATION TO CONSIDER WHEN CREATING THE SALES ORDER";
  const start=n.lastIndexOf(heading);
  const source=start>=0 ? n.slice(start+heading.length) : n;

  const taxableIdx=source.indexOf("TAXABLE");
  const stampIdx=source.indexOf("STAMP",taxableIdx>=0?taxableIdx+7:0);
  const discountIdx=source.indexOf("DISCOUNT",stampIdx>=0?stampIdx+5:0);
  const confirmationIdx=source.indexOf("CONFIRMATION CHECK",discountIdx>=0?discountIdx+8:0);

  if(taxableIdx<0||stampIdx<0||discountIdx<0||confirmationIdx<0){
    throw new Error("Could not correctly identify the TAXABLE, STAMP, DISCOUNT, and CONFIRMATION CHECK sections. Make sure you uploaded Procedure REV021 or a compatible revision.");
  }

  const taxableText=source.slice(taxableIdx+7,stampIdx).trim();
  const stampText=source.slice(stampIdx+5,discountIdx).trim();
  const discountText=source.slice(discountIdx+8,confirmationIdx).trim();
  const splitCustomers=section=>section.split(",").map(cleanProcedureName).filter(Boolean);
  const taxable=splitCustomers(taxableText);
  const stamp=splitCustomers(stampText);

  // Explicit Procedure relationships / aliases.
  const aliases=[];
  const exxonToXto=/EXXON MOBIL\s*\(\s*ALL EXXON ORDERS WILL BE XTO\s*\)/i.test(source)
    ||/ALL EXXON ORDERS WILL BE XTO/i.test(source);
  if(exxonToXto){
    aliases.push({from:"EXXON MOBIL",to:"XTO ENERGY",reason:"ALL EXXON ORDERS WILL BE XTO"});
    if(!taxable.some(x=>/\bXTO\b/.test(x))) taxable.push("XTO ENERGY");
    if(!stamp.some(x=>/\bXTO\b/.test(x))) stamp.push("XTO ENERGY");
  }

  const hasXtoTaxable=/\bXTO(?:\s+ENERGY)?(?:\s+INC\.?|\s+YELLOWJACKET)?\b/i.test(taxableText);
  const hasXtoStamp=/\bXTO(?:\s+ENERGY)?(?:\s+INC\.?|\s+YELLOWJACKET)?\b/i.test(stampText);
  if(hasXtoTaxable&&!taxable.some(x=>/\bXTO\b/i.test(x))) taxable.push("XTO ENERGY");
  if(hasXtoStamp&&!stamp.some(x=>/\bXTO\b/i.test(x))) stamp.push("XTO ENERGY");

  // Discount entries: REV021 contains both "(25%)" and "THRU TUBING 25%" formats.
  const discounts=[];
  const pctRe=/([^,]+?)\s*\((\d+(?:\.\d+)?)%\)/g;
  let pm;
  while((pm=pctRe.exec(discountText))){
    const name=cleanProcedureName(pm[1]);
    if(name) discounts.push({name,percent:Number(pm[2])});
  }
  const noParen=[...discountText.matchAll(/(?:^|,)\s*(THRU TUBING)\s+(\d+(?:\.\d+)?)%/g)];
  noParen.forEach(x=>discounts.push({name:cleanProcedureName(x[1]),percent:Number(x[2])}));
  const seenDiscount=new Set();
  const uniqueDiscounts=discounts.filter(x=>{
    const k=`${x.name}|${x.percent}`;
    if(seenDiscount.has(k)) return false;
    seenDiscount.add(k);
    return true;
  });

  // Preserve the operational instructions after the discount/tax section too.
  const extraInfoIdx=source.indexOf("EXTRA INFO",confirmationIdx);
  const extraInfo=extraInfoIdx>=0?source.slice(extraInfoIdx):"";
  const revisionMatch=String(fileName).match(/REV\s*0*(\d+)/i)||n.match(/REV\s*0*(\d+)/i);
  const rev=revisionMatch?.[1]?String(Number(revisionMatch[1])):"21";

  const extraPricingRules=parseExtraPricingRules(extraInfo);
  return {
    version:`REV ${rev}`,
    taxable:[...new Set(taxable)],
    stamp:[...new Set(stamp)],
    discounts:uniqueDiscounts,
    aliases,
    extraInfo,
    extraPricingRules,
    loadedAt:new Date().toISOString()
  };
}

function parseExtraPricingRules(extraInfo){
  // Convert explicit pricing instructions in EXTRA INFO into structured data.
  // Example: "For Donovan's orders with Riley Permian or Devon, the Compact 350 Sand Lift will be for $5,500."
  const text=String(extraInfo||"").replace(/[•\r]/g," ").replace(/\s+/g," ").trim();
  const rules=[];
  const add=(customers,product,price,salesperson,source)=>{
    const amount=parseMoney(price);
    if(amount==null || !product) return;
    rules.push({type:"fixed_unit_price",customers:customers.map(cleanProcedureName).filter(Boolean),
      salesperson:cleanProcedureName(salesperson||""),product:cleanProcedureName(product),price:amount,source:String(source||"").trim()});
  };
  const conditional=/FOR\s+([A-Z][A-Z .'-]*?)[’']S\s+ORDERS\s+WITH\s+(.+?),\s+THE\s+(.+?)\s+WILL\s+BE\s+FOR\s+\$([\d,]+(?:\.\d{1,2})?)/gi;
  let m;
  while((m=conditional.exec(text))) add(m[2].split(/\s+OR\s+|\s*\/\s*/i),m[3],m[4],m[1],m[0]);
  const direct=/([A-Z][A-Z0-9 &'./-]{2,}?):\s*([A-Z0-9 &'./-]+?)\s+FOR\s+\$([\d,]+(?:\.\d{1,2})?)/gi;
  while((m=direct.exec(text))) add(m[1].split(/\s*(?:\/|\bAND\b)\s*/i),m[2],m[3],"",m[0]);
  return rules.filter((rule,index,all)=>all.findIndex(x=>x.price===rule.price&&x.product===rule.product&&x.salesperson===rule.salesperson&&x.customers.join("|")===rule.customers.join("|"))===index);
}
function matchesExtraPricingRule(item,customer,salesperson,rule){
  const c=normalize(customer),sp=normalize(salesperson);
  if(rule.customers?.length&&!rule.customers.some(name=>procedureCustomerMatch(c,name))) return false;
  // If the Sales Order includes a salesperson, enforce the Procedure restriction.
  // Some SO PDFs do not print a salesperson; in that case, still apply the explicit
  // customer + product + fixed-price rule instead of silently falling back to Excel.
  if(rule.salesperson && sp && !sp.includes(normalize(rule.salesperson))) return false;
  const tokens=normalize(rule.product).split(/\s+/).filter(x=>x.length>2&&!["THE","FOR","WILL","BE","PRICE"].includes(x));
  const desc=normalize(item.desc);
  return tokens.length>0&&tokens.filter(token=>desc.includes(token)).length>=Math.max(1,Math.ceil(tokens.length*0.7));
}

function procedureCustomerMatch(customer, entry){
  const c=normalize(customer), e=normalize(entry);
  if(!c || !e) return false;

  const ck=customerKey(c);

  // Canonical XTO matching: Sales Orders can say XTO, XTO ENERGY,
  // or XTO ENERGY INC., while the Procedure may say XTO ENERGY.
  if(ck==="XTO" && /\bXTO(?:\s+ENERGY)?(?:\s+INC\.?)?\b/.test(e)) return true;

  const aliases=state.procedureRules?.aliases || [];
  for(const a of aliases){
    const from=normalize(a.from), to=normalize(a.to);
    if(ck==="XTO" && to && e.includes(to)) return true;
    if(ck==="XTO" && from && e.includes(from)) return true;
    if(from && c.includes(from) && (e.includes(from) || (to && e.includes(to)))) return true;
  }

  if(e.includes("EXXON MOBIL") && /ALL EXXON ORDERS WILL BE XTO/.test(e)) return ck==="XTO";
  if(e==="ALL PUMP SHOPS") return /PUMP SHOP/.test(c);
  return c===e || c.includes(e) || e.includes(c);
}

function procedureRuleDisplayName(entry){
  const e=normalize(entry);
  if(e.includes("EXXON MOBIL") && e.includes("ALL EXXON ORDERS WILL BE XTO"))
    return "EXXON MOBIL → XTO";
  return entry;
}

function findProcedureDiscount(customer){
  const p=state.procedureRules;
  if(!p) return null;
  return p.discounts.find(x=>procedureCustomerMatch(customer,x.name)) || null;
}
function procedureHas(customer, list){
  return !!(list||[]).find(x=>procedureCustomerMatch(customer,x));
}

async function loadProcedure(e){
  const file=e.target.files && e.target.files[0];
  if(!file) return;
  try{
    const text=await extractPDFText(file);
    const rules=parseProcedureLists(text,file.name);
    if(Number((rules.version.match(/\d+/)||[])[0]||0)<21)
      throw new Error("The app already requires REV021 or later. Upload Procedure REV021 or a newer revision.");
    state.procedureFile=file;
    saveOriginalAsset("procedure",file).catch(err=>console.warn("Could not preserve original Procedure:",err));
    state.procedureRules=rules;
    localStorage.setItem("soaProcedureRules_v2",JSON.stringify(rules));
    localStorage.setItem("soaProcedureMeta_v2",JSON.stringify({fileName:file.name,loadedAt:rules.loadedAt,version:rules.version}));
    const total=rules.taxable.length+rules.stamp.length+rules.discounts.length+(rules.extraPricingRules||[]).length;
    const xtoTax=rules.taxable.some(x=>/\bXTO\b/i.test(x));
    const xtoStamp=rules.stamp.some(x=>/\bXTO\b/i.test(x));
    $("procedureStatus").textContent=`🟢 Procedure loaded: ${file.name} | ${rules.version} | ${total} rules (${rules.taxable.length} taxable, ${rules.stamp.length} stamp, ${rules.discounts.length} discount, ${(rules.extraPricingRules||[]).length} special pricing) | XTO TAXABLE: ${xtoTax?"YES":"NO"} | XTO STAMP: ${xtoStamp?"YES":"NO"}`;
    $("procedureStatus").className="status ok";
    renderConfigurationStatus();
    if(!e.shared && cloudUser){
      try{await uploadSharedConfigAsset("procedure",file);}
      catch(uploadErr){$("procedureStatus").textContent+=" · Shared upload failed: "+uploadErr.message;}
    }else if(!e.shared && !cloudUser){
      $("procedureStatus").textContent+=" · Sign in to share this file with other users.";
    }
  }catch(err){
    state.procedureRules=null;
    $("procedureStatus").textContent="❌ Unable to read the Procedure: "+err.message;
    $("procedureStatus").className="status bad";
    renderConfigurationStatus();
  }
}

function restoreProcedure(){
  try{
    const raw=localStorage.getItem("soaProcedureRules_v2");
    if(raw){
      state.procedureRules=JSON.parse(raw);
      const meta=JSON.parse(localStorage.getItem("soaProcedureMeta_v2")||"null");
      const p=state.procedureRules;
      const revision=Number((String(p.version||"").match(/\d+/)||[])[0]||0);
      if(revision<21){
        state.procedureRules=null;
        $("procedureStatus").textContent=`⚠ The saved Procedure is ${p.version||"an earlier version"}. Upload Procedure REV021 to enable the current rules.`;
        $("procedureStatus").className="status bad";
        return;
      }
      $("procedureStatus").textContent=`🟢 Local Procedure available: ${p.version}${meta?.fileName?` | ${meta.fileName}`:""} | ${p.taxable.length} taxable · ${p.stamp.length} stamp · ${p.discounts.length} discount`;
      $("procedureStatus").className="status ok";
      renderConfigurationStatus();
      return;
    }
  }catch{}
  $("procedureStatus").textContent="Upload the Sales Order Procedure to enable dynamic rules.";
  $("procedureStatus").className="status";
  renderConfigurationStatus();
}

function parseQuote(text){
 const lines=text.split(/\r?\n/).map(x=>x.replace(/\s+/g," ").trim()).filter(Boolean), t=lines.join(" ");
 const q=(t.match(/\bQ\d{5,}\b/i)||[])[0]||"";
 const date=(t.match(/\b(\d{1,2}\/\d{1,2}\/\d{4})\s+\d{1,2}:\d{2}\s*(?:AM|PM)\b/i)||[])[1]||"";
 // Extract Quote To and Ship To from the company row immediately following the header.
 let quoteTo="",shipTo="",shipWell="";
 const headerIdx=lines.findIndex(x=>/Quote To:/i.test(x)&&/Ship To:/i.test(x));
 if(headerIdx>=0){
   const header=lines[headerIdx];
   const subsequent=lines.slice(headerIdx+1,headerIdx+4);
   const companies=subsequent.filter(x=>!/^\d{1,2}\/\d{1,2}\/\d{4}/.test(x)&&!/^Terms\b/i.test(x));
   if(companies.length){
     const first=companies[0].split(/\s{2,}|\s+(?=MGP-|[A-Z]+-\d)/);
     // PDF.js often joins both column names into one line; use the repeating company text.
     const vals=companies[0].match(/PGER AMERICAN|[A-Z][A-Z0-9 &.'-]{3,}/gi)||[];
     quoteTo=(vals[0]||companies[0]).trim();
     shipTo=(vals[1]||quoteTo).trim();
   }
   if(companies.length>1)shipWell=(companies[1].match(/\b[A-Z0-9-]+\b/)||[])[0]||"";
 }
 // For this Odessa template, the customer name repeats on the next row; prevent header/date text contamination.
 // Read the well identifier from this PDF's Ship To block; never reuse a prior quote's well.
 const shipBlock=(t.match(/Ship To:\s*([\s\S]*?)(?=\s+Terms\b)/i)||[])[1]||"";
 const wellMatch=shipBlock.match(/\b([A-Z]{2,6}-\d{1,3}[A-Z]?)\b/i);
 if(wellMatch) shipWell=wellMatch[1].toUpperCase();
 if(/PGER AMERICAN/i.test(shipBlock)){quoteTo="PGER AMERICAN";shipTo="PGER AMERICAN";}

 const salesperson=(t.match(/Salesperson:\s*([^]+?)\s+Subtotal/i)||[])[1]?.trim()||"";
 const subtotal=parseMoney((t.match(/Subtotal\s+([\d,]+\.\d{2})/i)||[])[1]);
 const tax=parseMoney((t.match(/Tax\s+([\d,]+\.\d{2})/i)||[])[1]);
 const total=parseMoney((t.match(/Total\s+([\d,]+\.\d{2})/i)||[])[1]);
 setValue("soNumber",q);setValue("customer",quoteTo);setValue("soldTo",quoteTo);setValue("shipTo",shipTo);setValue("soldToWell","");setValue("shipToWell",shipWell);setValue("contact","");setValue("phone","");
 if(date){const [m,d,y]=date.split("/");setValue("deliveryDate",y+"-"+m.padStart(2,"0")+"-"+d.padStart(2,"0"));}
 setValue("deliveryTime","");setValue("deliveryText","");setValue("notes","");state.salesPerson=salesperson;
 setValue("subtotal",subtotal);setValue("tax",tax);setValue("total",total);
 const itemLines=[];
 const pnRx=/\b\d{2,4}-\d{4}-\d{2}(?:-\d{2})?\b/g;
 const pnMatches=[...t.matchAll(pnRx)];
 for(let i=0;i<pnMatches.length;i++){
   const current=pnMatches[i], next=pnMatches[i+1];
   const before=t.slice(Math.max(0,current.index-90),current.index);
   const after=t.slice(current.index+current[0].length,next?next.index:t.length);
   const segment=(before+" "+after).replace(/\s+/g," ").trim();
   // PDF text extraction can reorder the Disc% / Extended columns ahead of the PN.
   // Find Qty + Unit Price independently; do not require the price block at segment end.
   const unitMatch=after.match(/\b(\d+(?:\.\d+)?)\s+([\d,]+\.\d{2})\s*\/\s*EA\b/i);
   if(!unitMatch)continue;
   const qty=Number(unitMatch[1]),price=Number(unitMatch[2].replace(/,/g,""));
   const trailing=after.slice(unitMatch.index+unitMatch[0].length);
   const trailingNums=[...trailing.matchAll(/\b\d+(?:\.\d+)?\b/g)].map(m=>Number(m[0].replace(/,/g,"")));
   let discount=0,amount=qty*price;
   // If a percentage and extended amount follow /EA, capture both.
   const post=trailing.match(/^\s*(\d+(?:\.\d+)?)\s+([\d,]+\.\d{2})/);
   if(post){discount=Number(post[1]);amount=Number(post[2].replace(/,/g,""));}
   // Blank Disc% cells mean 0%. Never infer discounts from values before this PN:
   // those may be the previous line's Extended amount or this line's Rev column.
   let desc=after.slice(0,unitMatch.index).replace(/^\s*\d+\s+/,"").replace(/\s+/g," ").trim();
   desc=desc.replace(/\s+[A-E]\s*$/,"").trim();
   itemLines.push({pn:current[0],desc,qty,price,discount,amount});
 }
 $("itemsBody").innerHTML="";state.items=[];itemLines.forEach(x=>addItem(x.pn,x.desc,x.qty,x.price,x.discount));
 setValue("notes",lines.filter(x=>/^ITEM\s+\d+:/i.test(x)).join(" | "));
 $("status").textContent="Quote PDF read: "+itemLines.length+" item(s) detected. Review the fields and run the audit."; $("status").className="status ok";
}
async function analyzePDF(){
  resetAuditSummary("Document analyzed. Review the extracted data, then run the audit.");
  $("status").textContent="Reading PDF…"; $("status").className="status";
  try{ const text=await extractPDFText(state.pdfFile); state.rawPdfText=text; if($("documentType")?.value==="quote") parseQuote(text); else parseSO(text); }
  catch(err){ $("status").textContent="Error reading PDF: "+err.message; $("status").className="status bad"; }
}

function getData(){
  const items=[...document.querySelectorAll("#itemsBody tr")].map(tr=>({
    pn:tr.querySelector(".pn").value.trim(),
    desc:tr.querySelector(".desc").value.trim(),
    qty:Number(tr.querySelector(".qty").value||0),
    price:Number(tr.querySelector(".price").value||0),
    discount:Number(tr.querySelector(".discount")?.value||0)
  })).filter(x=>x.pn);
  return {
    so:$("soNumber").value.trim(), customer:$("customer").value.trim(),
    soldTo:$("soldTo").value.trim(), shipTo:$("shipTo").value.trim(),
    soldToWell:$("soldToWell").value.trim(), shipToWell:$("shipToWell").value.trim(),
    contact:$("contact").value.trim(), phone:$("phone").value.trim(),
    date:$("deliveryDate").value, time:$("deliveryTime").value,
    deliveryText:$("deliveryText").value.trim(), shippingMethod:state.shippingMethod||"", salesPerson:state.salesPerson||"", notes:$("notes").value.trim(),
    subtotal:Number($("subtotal").value||0), tax:Number($("tax").value||0), total:Number($("total").value||0), items
  };
}

function addResult(list,name,ok,detail,kind=""){
  list.push({name,ok,detail,kind});
}
function deliveryPadKey(well){
  let value=normalize(well||"");
  if(!value) return "";
  // Treat sibling well identifiers such as 1H / 2H / 3H as one pad.
  // Keep the shared pad name (e.g. BIG EDDY UNIT DI31 WEST 10-7).
  value=value.replace(/\s+\d{1,3}[A-Z]$/,"");
  value=value.replace(/\bWELL\b/g,"").replace(/[,.]+$/g,"").replace(/\s+/g," ").trim();
  return value;
}
function findPriorPadDelivery(d){
  const pad=deliveryPadKey(d.shipToWell||d.soldToWell);
  if(!pad||!d.date||!d.time) return null;
  let history=[];
  try{history=JSON.parse(localStorage.getItem("soAuditHistory")||"[]");}catch(_){return null;}
  const customer=customerKey(d.customer||d.soldTo);
  const currentSO=normalize(d.so);
  const matches=entry=>{
    const entryPad=deliveryPadKey(entry.shipToWell||entry.soldToWell||entry.padKey||"");
    return entry.hasDeliveryCharge===true &&
      entry.deliveryCovered!==true &&
      (entryPad===pad || entry.padKey===pad) &&
      entry.deliveryDate===d.date &&
      String(entry.deliveryTime||"").slice(0,5)===String(d.time||"").slice(0,5) &&
      customerKey(entry.customer)===customer &&
      normalize(entry.so)!==currentSO;
  };
  return history.find(matches)||null;
}
function deliveryExpected(d){
  const customer=customerKey(d.customer);
  const text=normalize(d.deliveryText);
  if(customer==="SUMMIT" || /CUSTOMER PICKUP|WAREHOUSE PICKUP|PICKUP/.test(text)) return {type:"NONE",price:0,reason:"No Delivery Charge"};
  if(!d.date || !d.time) return {type:"UNKNOWN",price:null,reason:"Fecha/hora no disponible"};
  const dt=new Date(`${d.date}T${d.time}:00`);
  const day=dt.getDay(), mins=dt.getHours()*60+dt.getMinutes();
  if(day===0 || day===6 || mins<480 || mins>1020) return {type:"AFTER HOURS",price:RULES.afterHoursDelivery,reason:"Outside business hours / weekend"};
  return {type:"END USER",price:RULES.endUserDelivery,reason:"Monday through Friday, 8 AM–5 PM"};
}
function hasPhrase(text, phrases){ const n=normalize(text); return phrases.some(p=>n.includes(p)); }
function runQuoteReview(){
  const d=getData(), r=[], suggestions=[];
  if(state.priceList.size){
    const priceIssues=[],unknown=[];
    d.items.forEach(x=>{const lp=state.priceList.get(normalize(x.pn)); if(lp==null)unknown.push(x.pn); else if(Math.abs(Number(x.price)-Number(lp))>0.01)priceIssues.push(x.pn+": Quote unit price "+money(x.price)+" vs Price List "+money(lp));});
    addResult(r,"Unit Prices vs Excel",priceIssues.length===0,priceIssues.length?priceIssues.join(" | "):"Recognized item unit prices match the uploaded Price List.");
    if(unknown.length)addResult(r,"Special / unlisted part numbers",true,"REVIEW: not found in Price List: "+[...new Set(unknown)].join(", "),"warning");
  }else addResult(r,"Unit Prices vs Excel",true,"REVIEW: Price List not uploaded; manually verify quote unit prices.","warning");
  // Quote discount audit: validate customer discount rules from the uploaded Procedure,
  // and independently verify that discounts are mathematically applied to line values.
  const quoteDiscountRule=state.procedureRules?findProcedureDiscount(d.customer||d.soldTo):null;
  if(quoteDiscountRule){
    const discountProblems=[];
    d.items.forEach(x=>{
      if(Math.abs((x.discount||0)-quoteDiscountRule.percent)>0.01)
        discountProblems.push(x.pn+": discount "+(x.discount||0)+"% vs company-required "+quoteDiscountRule.percent+"%");
    });
    addResult(r,"Company Discount",discountProblems.length===0,
      discountProblems.length?discountProblems.join(" | "):"Procedure: "+(d.customer||d.soldTo)+" requires "+quoteDiscountRule.percent+"% discount; all quote lines match.");
  }else if(state.procedureRules){
    addResult(r,"Company Discount",true,
      "REVIEW: no discount rule found for "+(d.customer||d.soldTo)+" in uploaded Procedure. Confirm whether a discount applies.","warning");
  }else{
    addResult(r,"Company Discount",true,"REVIEW: upload current Procedure to verify whether this company has an authorized discount.","warning");
  }
  const discountMathIssues=d.items.filter(x=>Number(x.discount||0)<0||Number(x.discount||0)>100);
  addResult(r,"Discount Application",discountMathIssues.length===0,
    discountMathIssues.length?"ERROR: invalid discount percentage on "+discountMathIssues.map(x=>x.pn).join(", "):
    "Discount percentages are within valid range. Extended values and subtotal are checked using quantity × unit price × (1 − discount%).");
  const calc=d.items.reduce((sum,x)=>sum+(x.qty*x.price*(1-(x.discount||0)/100)),0);
  addResult(r,"Extended Price / Subtotal",Math.abs(calc-d.subtotal)<=0.02,
    Math.abs(calc-d.subtotal)<=0.02 ? "Line extensions and subtotal appear consistent." : "ERROR: calculated line-item sum "+money(calc)+" differs from entered subtotal "+money(d.subtotal)+".");
  addResult(r,"Tax",true,"REVIEW: verify tax treatment for this customer and quote.");
  addResult(r,"Total",Math.abs(d.subtotal+d.tax-d.total)<=0.02,
    Math.abs(d.subtotal+d.tax-d.total)<=0.02 ? "Subtotal plus tax matches total." : "ERROR: subtotal plus tax does not match total.");
  const sold=normalize(d.soldTo), ship=normalize(d.shipTo);
  const strip=s=>normalize(s).replace(/[.,&]/g," ").replace(/\b(?:LLC|INC|INCORPORATED|CORP|CORPORATION|CO|COMPANY|LTD|LIMITED|LP|LLP|PLC)\b/g," ").replace(/\s+/g," ").trim();
  addResult(r,"Quote To vs Ship To",!sold||!ship||strip(sold)===strip(ship),
    !sold||!ship||strip(sold)===strip(ship)?"Company names match or are not both present.":"ERROR: Quote To and Ship To appear to be different companies.");
  addResult(r,"Quote Expiration",true,d.date?"REVIEW: confirm quote expiration date/validity.":"REVIEW: expiration date not identified; confirm if required.","warning");
  addResult(r,"Lead Time",true,"REVIEW: confirm lead time is stated when required.","warning");
  addResult(r,"Shipping",true,"REVIEW: confirm shipping method, cost, and conditions.","warning");
  addResult(r,"Chemical Information",true,"REVIEW: confirm chemical notes or special requirements when applicable.","warning");
  addResult(r,"Required Information",true,"REVIEW: manually confirm required quote fields and information.","warning");
  const duplicate=duplicateAuditRecord(d);
  if(duplicate)addResult(r,"Duplicate Quote",false,"ERROR: Quote "+d.so+" already exists in shared/local audit history ("+duplicate.status+"). Verify whether this is a duplicate before proceeding.");
  const errors=r.filter(x=>x.ok===false).length;
  $("resultBanner").className="result "+(errors?"bad":"ok");
  $("resultBanner").textContent=errors?("QUOTE REVIEW — "+errors+" error(s) identified"): "QUOTE REVIEW COMPLETE — "+r.filter(x=>x.kind==="warning").length+" review item(s); no blocking errors identified.";
  $("results").innerHTML=r.map(x=>'<div class="audit-row"><div class="name">'+escapeHtml(x.name)+'</div><div>'+escapeHtml(x.detail)+'</div><div class="'+(x.kind==="warning"?"obs":x.ok?"pass":"fail")+'">'+(x.kind==="warning"?"REVIEW":x.ok?"OK":"ERROR")+'</div></div>').join("");
  $("suggestions").innerHTML="";
  saveHistory(d,errors,r,suggestions);
}
function runAudit(){
  const d=getData(), r=[], suggestions=[];
  if($('documentType')?.value==='quote'){runQuoteReview();return;}
  const c=customerKey(d.customer);
  const notesNormalized=normalize(d.notes);

  addResult(r,"TAXES / STAMP / DISCOUNT / EXTRA INFO",true,"Initial review completed. Specific checks are listed below.");
  const duplicate=duplicateAuditRecord(d);
  if(duplicate)addResult(r,"Previously Audited Sales Order",true,"NOTE: Sales Order "+d.so+" was already audited on "+new Date(duplicate.date).toLocaleString()+". This is an informational notice only; it does not affect approval status.","warning");
  const duplicateContent=findDuplicateOrderContent(d);
  if(duplicateContent)addResult(r,"Duplicate Order Content",false,"ERROR: This Sales Order has the same details and line items as previously audited SO "+duplicateContent.so+". Only the SO number is different. Verify whether this order was submitted twice.");
  const sold=customerKey(d.soldTo), ship=customerKey(d.shipTo);
  // Sold To vs Ship To: normalize legal suffixes and explicitly supported company aliases.
  // Keep alias matching exact after normalization to avoid approving unrelated companies
  // based on a broad substring or partial-name match.
  const companyComparisonKey=s=>{
    const key=normalize(s)
      .replace(/[.,&]/g," ")
      .replace(/\b(?:LLC|L L C|INC|INCORPORATED|CORP|CORPORATION|CO|COMPANY|LTD|LIMITED|LP|LLP|PLC)\b/g," ")
      .replace(/\s+/g," ").trim();
    const aliases=[
      {canonical:"VTX",names:["VTX","VTX OPERATING"]},
      // Approved Sold To / Ship To exception: Maverick Natural Resources
      // may use Diversified Oil and Gas as the Ship To entity.
      {canonical:"MAVERICK NATURAL RESOURCES",names:["MAVERICK NATURAL RESOURCES","DIVERSIFIED OIL AND GAS"]}
    ];
    const match=aliases.find(group=>group.names.includes(key));
    return match?match.canonical:key;
  };
  const companyOK=!sold||!ship||companyComparisonKey(d.soldTo)===companyComparisonKey(d.shipTo);
  const wellsOK=!d.soldToWell||!d.shipToWell||normalize(d.soldToWell)===normalize(d.shipToWell);
  const companyDetail=!companyOK
    ? "ERROR: Sold To ("+d.soldTo+") and Ship To ("+d.shipTo+") are different companies. Confirm with the salesperson before approval."
    : "Companies match.";
  addResult(r,"Sold To vs Ship To",companyOK && wellsOK,
    !companyOK ? companyDetail
      : (!wellsOK ? "ERROR: Well differs between Sold To and Ship To." : "Same company / well matches or is not specified."));
  addResult(r,"Contact phone",!!d.phone,"Phone found.");

  // Chemical formulation audit: compare CD#### suffixes in item descriptions
  // against the chemical type explicitly stated in Sales Order Notes.
  const cdFormulations={
    "1000":{label:"100% SCALE",types:["SCALE"]},
    "1232":{label:"75% CORROSION / 25% PARAFFIN",types:["CORROSION","PARAFFIN"]},
    "5500":{label:"100% FOAMER",types:["FOAM"]},
    "1252":{label:"50% SCALE / 50% CORROSION",types:["SCALE","CORROSION"]},
    "1326":{label:"33% SCALE / 33% CORROSION / 33% PARAFFIN",types:["SCALE","CORROSION","PARAFFIN"]},
    "1327":{label:"50% SCALE / 25% CORROSION / 25% PARAFFIN",types:["SCALE","CORROSION","PARAFFIN"]},
    "1702":{label:"75% SCALE / 25% CORROSION",types:["SCALE","CORROSION"]},
    "2003":{label:"100% CORROSION",types:["CORROSION"]},
    "2025":{label:"75% CORROSION / 12.5% SCALE / 12.5% PARAFFIN",types:["CORROSION","SCALE","PARAFFIN"]},
    "2028":{label:"50% CORROSION / 25% SCALE / 25% PARAFFIN",types:["CORROSION","SCALE","PARAFFIN"]},
    "2029":{label:"75% CORROSION / 25% SCALE",types:["CORROSION","SCALE"]},
    "2131":{label:"50% SCALE / 50% PARAFFIN",types:["SCALE","PARAFFIN"]},
    "3030":{label:"50% CORROSION / 50% PARAFFIN",types:["CORROSION","PARAFFIN"]},
    "3000":{label:"100% PARAFFIN",types:["PARAFFIN"]},
    "8019":{label:"75% SCALE / 25% ACID SURFACTANT",types:["SCALE","SURFACTANT"]},
    "3020":{label:"75% PARAFFIN / 25% CORROSION",types:["PARAFFIN","CORROSION"]},
    "3125":{label:"50% PARAFFIN / 25% CORROSION / 25% SCALE",types:["PARAFFIN","CORROSION","SCALE"]},
    "8003":{label:"100% ACID SURFACTANT",types:["SURFACTANT"]},
    "7003":{label:"100% SUPER SCAVENGER",types:["SCAVENGER"]},
    "4045":{label:"60% THPS / 20% SCALE / 20% CORROSION",types:["THPS","SCALE","CORROSION"]},
    "4000":{label:"100% THPS",types:["THPS"]},
    "1100":{label:"SCALE INHIBITOR",types:["SCALE"]}
  };
  const noteChemicalTypes=[];
  const chemicalNotePatterns=[
    ["CORROSION",/\b(?:CORROSION|CORROSION INHIBITOR|CORROSION CONTROL)\b/],
    ["PARAFFIN",/\b(?:PARAFFIN|WAX|WAX INHIBITOR)\b/],
    ["SCALE",/\b(?:SCALE|SCALE INHIBITOR|SCALE CONTROL)\b/],
    ["FOAM",/\b(?:FOAM|FOAMER|FOAMING)\b/],
    ["SURFACTANT",/\b(?:SURFACTANT|ACID SURFACTANT)\b/],
    ["SCAVENGER",/\b(?:SCAVENGER|H2S SCAVENGER|SUPER SCAVENGER)\b/],
    ["THPS",/\bTHPS\b/]
  ];
  chemicalNotePatterns.forEach(([type,pattern])=>{if(pattern.test(notesNormalized))noteChemicalTypes.push(type);});
  const cdItems=d.items.map(item=>{
    // Prefer the extracted item description; if PDF column/line reconstruction
    // omitted the suffix, recover CD#### from the original PDF text for this PN.
    let match=normalize(item.desc||"").match(/\bCD\s*(\d{4})\b/);
    if(!match && state.rawPdfText){
      const raw=String(state.rawPdfText);
      const pnIndex=raw.indexOf(item.pn);
      if(pnIndex>=0){
        const nextPN=raw.slice(pnIndex+item.pn.length).search(/\b\d{2,4}-\d{4}-\d{2}(?:-\d{2})?\b/);
        const segment=raw.slice(pnIndex+item.pn.length,nextPN>=0?pnIndex+item.pn.length+nextPN:pnIndex+item.pn.length+350);
        match=normalize(segment).match(/\bCD\s*(\d{4})\b/);
      }
    }
    return match?{item,code:match[1],formulation:cdFormulations[match[1]]}:null;
  }).filter(Boolean);
  if(cdItems.length){
    const unknownCodes=cdItems.filter(x=>!x.formulation);
    const mismatches=cdItems.filter(x=>x.formulation&&noteChemicalTypes.some(type=>!x.formulation.types.includes(type)));
    if(!noteChemicalTypes.length){
      addResult(r,"Chemical designation vs Notes",true,
        "REVIEW: CD formulation code(s) found ("+cdItems.map(x=>"CD"+x.code).join(", ")+"), but Notes do not specify a recognizable chemical type. Confirm the intended chemistry.","warning");
    }else if(unknownCodes.length){
      addResult(r,"Chemical designation vs Notes",true,
        "REVIEW: chemical formulation not found in the approved CD table for "+unknownCodes.map(x=>"CD"+x.code).join(", ")+". Verify the code and intended chemistry.","warning");
    }else if(mismatches.length){
      addResult(r,"Chemical designation vs Notes",false,
        "ERROR: Notes indicate "+noteChemicalTypes.join(", ")+", but the following item formulation(s) do not contain that chemistry: "+
        mismatches.map(x=>"PN "+x.item.pn+" (CD"+x.code+" = "+x.formulation.label+")").join("; ")+
        ". Confirm the correct chemical formulation or update the Sales Order Notes.");
    }else{
      addResult(r,"Chemical designation vs Notes",true,
        "Chemical type(s) in Notes ("+noteChemicalTypes.join(", ")+") match the CD formulation(s): "+
        cdItems.map(x=>"PN "+x.item.pn+" (CD"+x.code+" = "+x.formulation.label+")").join("; ")+".");
    }
  }

  const de=deliveryExpected(d);
  const deliveryText=normalize(d.deliveryText);
  const deliveryItems=d.items.filter(x=>/DELIVERY\s+CHARGE|AFTER\s+HOURS\s+DELIVERY|END\s+USER\s+DELIVERY/i.test(x.desc)||x.pn==="1004-0002-00");
  const hasEndUserItem=deliveryItems.some(x=>/END\s+USER\s+DELIVERY/i.test(x.desc)||x.pn==="1004-0002-00");
  const hasAfterHoursItem=deliveryItems.some(x=>/AFTER\s+HOURS\s+DELIVERY/i.test(x.desc));
  // RUSH DELIVERY is a special expedited service: it may be charged at any hour/day and replaces the standard End User / After Hours delivery tariff.
  const rushDeliveryItems=d.items.filter(x=>/RUSH\s+DELIVERY/i.test(normalize(x.desc)) || x.pn==="1004-0011-00");
  // PICK UP CHARGE identifies an OSI/Field Services pickup service, which is billable.
  // This is distinct from PICKED UP FROM OSI in Notes, which means the customer
  // collected the tools themselves and no outbound Delivery Charge is required.
  const pickupChargeItems=d.items.filter(x=>
    /PICK\s*UP\s+CHARGE|PICKUP\s+CHARGE/i.test(x.desc) || x.pn==="1004-0003-00"
  );
  const fieldServicePickup=pickupChargeItems.length>0;
  // Notes may explicitly confirm that the customer picked up the order at OSI.
  // In that case, a missing outbound Delivery Charge is valid.
  const pickedUpFromOSI=/\b(?:PICKED\s+UP\s+FROM\s+OSI|CPU|CUSTOMER\s+PICK\s*UP|CUSTOMER\s+PICKUP)\b/.test(notesNormalized);
  // DART SERVICE (PN 1004-0016-00) is a standalone service charge.
  // When it is the only line item, no separate Delivery Charge is required.
  const dartServiceOnly=d.items.length>0 && d.items.every(x=>normalize(x.pn)==="1004-0016-00");
  const deliveryItemAmount=deliveryItems.reduce((sum,x)=>sum+(Number(x.amount)||Number(x.price||0)*Number(x.qty||1)),0);
  const deliveryPriceMatch=
    deliveryText.includes("AFTER HOURS") ? RULES.afterHoursDelivery :
    deliveryText.includes("END USER") ? RULES.endUserDelivery :
    hasAfterHoursItem ? RULES.afterHoursDelivery :
    hasEndUserItem ? RULES.endUserDelivery : null;
  let delOK=true;
  let deliveryDetail="";
  let deliveryKind="";

  // Rush Delivery overrides the standard delivery schedule and tariff, regardless of order time/day.
  if(dartServiceOnly && deliveryItems.length===0){
    delOK=true;
    deliveryDetail="Only DART SERVICE (PN 1004-0016-00) is billed. A separate Delivery Charge is not required.";
  }else if(rushDeliveryItems.length){
    delOK=true;
    deliveryDetail="RUSH DELIVERY found: "+rushDeliveryItems.map(x=>x.pn+" "+x.desc+" ("+money(x.price)+" x "+x.qty+")").join(" | ")+". Rush Delivery is a special expedited service, valid at any time, and replaces the standard End User / After Hours Delivery Charge.";
  }else if(pickedUpFromOSI && deliveryItems.length===0){
    // A PICK UP CHARGE remains a separate billable OSI pickup service.
    delOK=true;
    deliveryDetail='Notes confirm "PICKED UP FROM OSI". No Delivery Charge is required because the customer picked up the order at OSI.';
  }else if(fieldServicePickup && deliveryItems.length===0){
    delOK=true;
    deliveryKind="warning";
    deliveryDetail=(normalize(d.shippingMethod)==="FIELD SERVICE"?"Shipping Method: FIELD SERVICE. ":"")+
      "PICK UP CHARGE found: "+pickupChargeItems.map(x=>x.pn+" "+x.desc+" ("+money(x.price)+" x "+x.qty+")").join(" | ")+
      ". No Delivery Charge was found. Verify whether the customer will pick up the tool at OSI after the repair.";
  }else if(deliveryItems.length===0 && de.type!=="UNKNOWN" && de.type!=="NONE" && findPriorPadDelivery(d)){
    const prior=findPriorPadDelivery(d);
    delOK=true;
    deliveryDetail="Delivery Charge covered by previously audited Sales Order "+prior.so+" for the same customer, pad, delivery date, and time. The shared trip is charged only once.";
  }else if(de.type==="UNKNOWN"){
    // Without date/time the schedule and applicable tariff cannot be verified.
    // If a pickup and outbound charge coexist, flag the missing validation.
    delOK=!fieldServicePickup;
    deliveryKind=fieldServicePickup && deliveryItems.length>0?"warning":"";
    deliveryDetail="Date/time could not be validated; the Delivery Charge schedule and rate cannot be confirmed."+
      (fieldServicePickup?" PICK UP CHARGE and Delivery Charge were both found, but the charge must be confirmed against the schedule.":"");
  }else if(de.type==="NONE"){
    delOK=deliveryItems.length===0;
    deliveryDetail=deliveryItems.length
      ?"No Delivery Charge was expected for this case, but the following was found: "+deliveryItems.map(x=>x.pn+" "+x.desc+" ("+money(x.price)+" x "+x.qty+")").join(" | ")+"."
      :"No charge required. "+de.reason;
  }else{
    // Apply the same schedule/type/price checks whether or not PICK UP CHARGE
    // is present. A pickup charge does not make an incorrect delivery fee valid.
    const hasExpectedItem=de.type==="END USER" ? hasEndUserItem : hasAfterHoursItem;
    const expectedPrice=de.price;
    const itemPriceOK=deliveryItems.some(x=>
      (de.type==="END USER"
        ? (normalize(x.desc).includes("END USER DELIVERY") || x.pn==="1004-0002-00")
        : normalize(x.desc).includes("AFTER HOURS DELIVERY")) &&
      Math.abs(Number(x.price)-expectedPrice)<=0.01
    );
    delOK=hasExpectedItem && itemPriceOK;
    deliveryDetail=de.type+" — "+money(de.price)+". "+de.reason+
      (deliveryItems.length
        ?" Found on the Sales Order: "+deliveryItems.map(x=>x.pn+" "+x.desc+" ("+money(x.price)+" x "+x.qty+")").join(" | ")+"."
        :" No matching Delivery Charge item was found on the Sales Order.")+
      (fieldServicePickup?" PICK UP CHARGE was also found; the Delivery Charge was still validated against the applicable schedule and rate.":"");
  }
  addResult(r,"Delivery Charge",delOK,deliveryDetail,deliveryKind);

  const hasTrigger=d.items.some(x=>x.pn==="1014-0142-00");
  // Notes references that require an Inspection Fee for consignment,
  // inventory and refurbishment-related orders.
  const inspectionNoteKeywords=["FROM CONSIGNMENT","REFURBISHMENT","REFURBISH","REFURB"];
  const inspectionNoteMatches=inspectionNoteKeywords.filter(keyword=>{
    const keywordPattern=keyword.replace(/\s+/g,"\s+");
    return new RegExp("\b"+keywordPattern+"\b").test(notesNormalized);
  });
  // COI alone is not sufficient: an order may simply be returning old tools
  // to COI. Inspection Fee applies when COI tools are being used/sent out to
  // the customer, not when tools are being brought back to COI.
  const coiMention=/\bCOI\b/.test(notesNormalized);
  const coiReturnOnly=coiMention &&
    /\b(BRING\s+BACK|RETURN|RETURNING|SEND\s+BACK|SHIP\s+BACK)\b/.test(notesNormalized) &&
    /\b(OLD|USED|EXISTING)?\s*TOOLS?\b/.test(notesNormalized);
  const coiOutboundToCustomer=coiMention &&
    /\b(DELIVER|DELIVERY|SEND|SHIP|TAKE|PROVIDE|USE|USING)\b/.test(notesNormalized) &&
    /\b(CUSTOMER|CLIENT|LOCATION|WELL|SITE)\b/.test(notesNormalized);
  if(coiOutboundToCustomer && !coiReturnOnly) inspectionNoteMatches.push("COI tools for customer delivery");
  const inspectionNoteTrigger=inspectionNoteMatches.length>0;
  const hasInspection=d.items.some(x=>
    x.pn==="1004-0009-00" || /INSPECTION\s+FEE/.test(normalize(x.desc))
  );
  const inspectionRequired=hasTrigger||inspectionNoteTrigger;
  const inspectionReasons=[
    hasTrigger?"PN 1014-0142-00":null,
    inspectionNoteTrigger?"Notes keyword(s) detected: "+inspectionNoteMatches.join(", "):null
  ].filter(Boolean);
  addResult(r,"Inspection Fee",!inspectionRequired||hasInspection,
    inspectionRequired&&!hasInspection
      ?"ERROR: INSPECTION FEE is required because "+inspectionReasons.join(" and ")+", but the fee was not found on the Sales Order."
      :inspectionRequired
        ?"Inspection Fee found. Rule triggered by "+inspectionReasons.join(" and ")+"."
        :"No condition requiring an Inspection Fee was found.");

  let priceErrors=[], specialPNs=[], reinstalledZeroItems=[];
  d.items.forEach(x=>{
    const lp=state.priceList.get(normalize(x.pn));
    const pnInNotes=notesNormalized.includes(normalize(x.pn));
    const reinstalledMention=/\b(REINSTALLED|REINSTALL|REUSED|RE-USED|REUTILIZED|REUTILIZADO|REINSTALADO|REINSTALADA)\b/.test(notesNormalized);
    const justifiedZero=Number(x.price)===0 && pnInNotes && reinstalledMention;
    // REV021: ESP Vortex Desander sold to Permian Resources has a fixed
    // special unit price of $3,333, overriding the standard Price List.
    const permianVortexDesander=/PERMIAN RESOURCES/.test(normalize(d.customer)) &&
      /ESP VORTEX DESANDER/.test(normalize(x.desc));
    // REV021: OXY and Occidental Permian refer to the same customer pricing rule
    // for Sand Lift Compact. This $5,500 special price overrides the standard Excel list.
    const normalizedCustomer=normalize(d.customer||d.soldTo||"");
    const normalizedDescription=normalize(x.desc||"");
    const oxyCustomer=normalizedCustomer.includes("OXY") || normalizedCustomer.includes("OCCIDENTAL PERMIAN");
    const isSandLiftCompact=normalizedDescription.includes("SAND LIFT COMPACT") ||
      normalize(x.pn)==="719-0024-00";
    const oxySandLiftCompact=oxyCustomer && isSandLiftCompact;
    // Apply fixed-price instructions extracted from the currently uploaded Procedure.
    const dynamicPriceRule=(state.procedureRules?.extraPricingRules||[])
      .find(rule=>matchesExtraPricingRule(x,d.customer||d.soldTo,d.salesPerson,rule));
    if(dynamicPriceRule){
      if(Math.abs(Number(x.price)-dynamicPriceRule.price)>0.01){
        priceErrors.push(`${x.pn}: Procedure rule (${dynamicPriceRule.source}) requires ${money(dynamicPriceRule.price)}; Sales Order ${money(x.price)}.`);
      }
    }else if(oxySandLiftCompact){
      if(Math.abs(Number(x.price)-5500)>0.01){
        priceErrors.push(`${x.pn}: OXY / Occidental Permian Sand Lift Compact must be $5,500.00 per REV021; Sales Order ${money(x.price)}.`);
      }
    }else if(permianVortexDesander){
      if(Math.abs(Number(x.price)-3333)>0.01){
        priceErrors.push(`${x.pn}: ESP Vortex Desander para Permian Resources must be $3,333.00; Sales Order ${money(x.price)}.`);
      }
    }else if(justifiedZero && lp!=null){
      reinstalledZeroItems.push({pn:x.pn,listPrice:lp});
    }else if(lp==null){
      // Special/custom part numbers may not be included in the standard OSI Price List.
      specialPNs.push(x.pn);
    }else if(Math.abs(Number(lp)-Number(x.price))>0.01){
      priceErrors.push(`${x.pn}: Sales Order ${money(x.price)} vs. Price List ${money(lp)}`);
    }
  });
  const priceListReady=state.priceList.size>0;
  const priceResultOK=priceListReady && priceErrors.length===0;
  addResult(r,"Prices vs Excel",priceResultOK,
    priceListReady
      ? (priceErrors.length?priceErrors.join(" | "):"All recognized part numbers match the uploaded Price List.")
      : "ERROR: Price List not uploaded; prices cannot be checked against Excel.");
  if(specialPNs.length){
    const uniqueSpecialPNs=[...new Set(specialPNs)];
    addResult(r,"Special part numbers not found",true,
      `The following part numbers are not listed in the Price List: ${uniqueSpecialPNs.join(", ")}. Confirm the name/description and price directly with the salesperson before processing the order.`,"warning");
  }
  if(reinstalledZeroItems.length){
    addResult(r,"Reused / reinstalled tool",true,
      "$0.00 price accepted because the Sales Order notes identify the same part number as REINSTALLED/REUSED. Verify that the tool was reinstalled and that a new unit should not be charged. Part number: "+reinstalledZeroItems.map(x=>x.pn+" (Price List price "+money(x.listPrice)+")").join(" | "),"warning");
  }
  if(!priceListReady) suggestions.push("Upload your OSI LIST PRICE to enable price verification.");

  const procedureReady=!!state.procedureRules;
  let taxOK=true, taxDetail="";
  const taxableRequired=procedureReady && procedureHas(d.customer,state.procedureRules.taxable);
  const expectedTax=Math.round(d.subtotal*0.0825*100)/100;
  if(taxableRequired){
    taxOK=Math.abs(d.tax-expectedTax)<=0.01;
    const alias=state.procedureRules.aliases?.find(a=>
      normalize(a.to) && customerKey(d.customer)==="XTO" && normalize(a.to)==="XTO"
    );
    const aliasNote=alias ? ` Regla aplicada por alias: ${alias.from} → ${alias.to} (${alias.reason}).` : "";
    taxDetail=`Procedure: ${state.procedureRules.version} identifies ${d.customer} as TAXABLE → Expected tax at 8.25%: ${money(expectedTax)}.${aliasNote}`;
  }else if(procedureReady){
    taxOK=Math.abs(d.tax)<0.01;
    taxDetail=taxOK?`Procedure: ${d.customer} is not listed as TAXABLE → Tax $0.00.`:`ERROR: ${d.customer} is not listed as TAXABLE, but the Sales Order includes tax ${money(d.tax)}.`;
  }else{
    taxOK=false;
    taxDetail="ERROR: upload the current Sales Order Procedure before approving the Sales Order.";
  }
  addResult(r,"TAX Calculation",taxOK,taxDetail);

  const stampRequired=procedureReady ? procedureHas(d.customer,state.procedureRules.stamp) : false;
  const stampOK=procedureReady ? (!stampRequired || hasPhrase(d.notes,["PLEASE GET STAMPED","GET STAMP!","GET THE STAMP!","PLEASE PROVIDE AFE & GL ACCOUNT"])) : false;
  addResult(r,"STAMP phrase",stampOK,
    procedureReady
      ? (stampRequired ? `Procedure: ${state.procedureRules.version} requires STAMP; the Sales Order Notes must contain a STAMP phrase. If the rule comes from EXXON MOBIL, it applies to XTO based on the note “ALL EXXON ORDERS WILL BE XTO”.` : "The company is not listed under STAMP in the Procedure.")
      : "ERROR: upload the current Sales Order Procedure before approving the Sales Order.");

  const discountRule=procedureReady ? findProcedureDiscount(d.customer) : null;
  if(procedureReady && discountRule){
    const discountErrors=[];
    d.items.forEach(x=>{
      if(/DELIVERY CHARGE|INSPECTION FEE/i.test(x.desc)) return;
      if(Math.abs((x.discount||0)-discountRule.percent)>0.01)
        discountErrors.push(`${x.pn}: Sales Order discount ${x.discount||0}% vs. required ${discountRule.percent}%`);
    });
    addResult(r,"DISCOUNT",discountErrors.length===0,
      discountErrors.length?discountErrors.join(" | "):`Procedure: ${d.customer} requires ${discountRule.percent}% and all applicable items have that discount.`);
  }else if(procedureReady){
    addResult(r,"DISCOUNT",true,`The company ${d.customer} is not listed under DISCOUNT in the Procedure.`);
  }else{
    addResult(r,"DISCOUNT",false,"ERROR: upload the current Sales Order Procedure before approving the Sales Order.");
  }

  const allPriced=d.items.length>0 && d.items.every(x=>x.price>0);
  addResult(r,"All items have a price",allPriced,allPriced?"All items have a price.":"ERROR: one or more items are missing a price.");

  const grs=d.items.some(x=>/GRS|GAS RELEASE SYSTEM/i.test(x.desc));
  const hasReverseTrigger=d.items.some(x=>x.pn==="1015-0006-00"||x.pn==="1015-0008-00");
  if(!grs && hasReverseTrigger) suggestions.push("GRS NOTE: The configuration contains a part number that may require a GRS/Reverse Flow review. Confirm the configuration before approval.");

  if(c==="DIAMONDBACK" && !hasPhrase(d.notes,["AFE & GL","PLEASE PROVIDE AFE & GL ACCOUNT"]))
    suggestions.push("Diamondback: confirm that AFE & GL Account are included.");

  // REV021 — Additional customer/product-specific instructions.
  const hasDesc=(pattern)=>d.items.some(x=>pattern.test(normalize(x.desc)));

  if(c==="DIAMONDBACK"){
    const grsItems=d.items.filter(x=>/\bGRS\b|GAS RELEASE SYSTEM/.test(normalize(x.desc)));
    if(grsItems.length){
      const bad=grsItems.filter(x=>Math.abs((x.discount||0)-25)>0.01);
      addResult(r,"Diamondback — GRS discount",bad.length===0,
        bad.length?bad.map(x=>`${x.pn}: discount ${x.discount||0}% vs. required 25%.`).join(" | "):
        "REV021: Diamondback GRS equipment must have a 25% discount.");
    }
  }

  if(/VALENCE OPERATING/.test(normalize(d.customer))){
    const signOK=hasPhrase(d.notes,["MUST GET COMPANY MAN SIGN"]);
    const taxExempt=Math.abs(d.tax)<0.01;
    addResult(r,"Valence — signature and Tax Exempt",signOK&&taxExempt,
      `REV021 requires the note “MUST GET COMPANY MAN SIGN” and Tax Exempt treatment. Note: ${signOK?"present":"MISSING"}; Tax: ${money(d.tax)}.`);
  }

  if(hasDesc(/SLOTTED GAS SHIELD/)){
    const dipTube=hasDesc(/DIP TUBE/);
    addResult(r,"Slotted Gas Shield — Dip Tube",dipTube,
      dipTube?"Dip Tube included.":"REV021: every Slotted Gas Shield must include a Dip Tube.");
  }

  if(hasDesc(/G[- ]?FORCE PACKERLESS/)){
    const companion=hasDesc(/OAL SPACER SUB|PUP JOINT/);
    addResult(r,"G-Force Packerless — accessory",companion,
      companion?"OAL Spacer Sub o Pup Joint incluido.":"REV021: agregar un OAL Spacer Sub o un Pup Joint al G-Force Packerless.");
  }

  if(hasDesc(/SAFETY SHEAR JOINT/)){
    const screwCount=/\b\d+\s*(?:SCREWS?|BOLTS?)\b|\b(?:SCREWS?|BOLTS?)\s*[:#-]?\s*\d+\b/i.test(d.notes);
    addResult(r,"Safety Shear Joint — tornillos",true,
      screwCount?"The Notes section includes the screw quantity.":"REV021: specify the required number of screws in Notes for the Safety Shear Joint.","warning");
  }

  if(/CONSIGNMENT/.test(notesNormalized)){
    const zeroValue=Math.abs(d.total)<0.01;
    addResult(r,"Consignment — Sales Order value",zeroValue,
      zeroValue?"Consignment order with a total value of $0.00.":"REV021: consignment orders must have a Sales Order total of $0.00.");
  }

  if((/OXY|PERMIAN RESOURCES|COTERRA|APACHE/.test(normalize(d.customer))) &&
     hasDesc(/SAND LIFT|DESANDER/)){
    addResult(r,"Consignment — tool verification",true,
      "REV021: check the on-site consignment spreadsheet and cross-reference it with Field Services; if tools are on consignment, complete the applicable reinstallation worksheet.","warning");
  }

  if(/FIREBIRD/.test(normalize(d.customer))){
    addResult(r,"Firebird — entity change",true,
      "REV021 states that, effective 09/23/2026, all Firebird orders must be changed to Continental. Confirm that the order is created under Continental.","warning");
  }

  if(/CRESCENT ENERGY/.test(normalize(d.customer))){
    const crescentErrors=[];
    d.items.filter(x=>/DESANDER/.test(normalize(x.desc))).forEach(x=>{
      const expected=/BORONIZED/.test(normalize(x.desc))?4900:3000;
      if(Math.abs(x.price-expected)>0.01) crescentErrors.push(`${x.pn}: ${money(x.price)} vs. required ${money(expected)}.`);
    });
    if(d.items.some(x=>/DESANDER/.test(normalize(x.desc)))){
      addResult(r,"Crescent Energy — desander pricing",crescentErrors.length===0,
        crescentErrors.length?crescentErrors.join(" | "):"REV021: Desander $3,000 / Boronized Desander $4,900.");
    }
  }

  if(/OXY|OCCIDENTAL PERMIAN/.test(normalize(d.customer))){
    const compact=d.items.filter(x=>/SAND LIFT COMPACT/.test(normalize(x.desc)));
    if(compact.length){
      const bad=compact.filter(x=>Math.abs(x.price-5500)>0.01);
      addResult(r,"OXY / Occidental Permian — Sand Lift Compact",bad.length===0,
        bad.length?bad.map(x=>`${x.pn}: ${money(x.price)} vs. required $5,500.`).join(" | "):
        "REV021: Sand Lift Compact must be priced at $5,500.");
    }
  }

  if(c==="XTO" && /NEIL JOHNSON/.test(normalize(d.salesPerson)) &&
     d.items.some(x=>/GRSB|GAS RELEASE SYSTEM BYPASS/.test(normalize(x.desc)))){
    const afterHoursQty=d.items.filter(x=>/AFTER HOURS DELIVERY/.test(normalize(x.desc))).reduce((sum,x)=>sum+x.qty,0);
    addResult(r,"XTO Neil — After Hours para GRSB",afterHoursQty>=2,
      afterHoursQty>=2?"Two or more After Hours Delivery units were found.":
      `REV021: all XTO orders for Neil Johnson containing GRSB require two After Hours Delivery charges. Quantity found: ${afterHoursQty}.`);
  }



  if(hasDesc(/PMM/)){
    const sixScrews=/\b6\s+SCREWS?\b/i.test(d.notes);
    const pressure=/\b4500\s*PSI\b/i.test(d.notes);
    addResult(r,"PMM — configuration",true,
      sixScrews&&pressure?"Notes specify 6 screws and 4,500 psi.":
      "REV021: verify that PMM has 6 screws, a 4,500 psi set pressure, and a tag showing the pressure and well name.","warning");
  }

  // Procedure-driven fixed-price instructions are validated in Prices vs Excel.

  if(/OXY/.test(normalize(d.customer))){
    addResult(r,"OXY — well entity",true,
      "REV021: check DrillingEdge to determine whether the well belongs to OXY NM or OXY USA; these are separate entities with different tax treatments.","warning");
  }

  if(/PERMIAN RESOURCES/.test(normalize(d.customer)) &&
     hasDesc(/ESP VORTEX DESANDER/)){
    const vortexItems=d.items.filter(x=>/ESP VORTEX DESANDER/.test(normalize(x.desc)));
    const wrong=vortexItems.filter(x=>Math.abs(Number(x.price)-3333)>0.01);
    addResult(r,"Permian Resources — ESP Vortex Desander",wrong.length===0,
      wrong.length
        ? wrong.map(x=>`${x.pn}: Sales Order price ${money(x.price)}; REV021 special price $3,333.00.`).join(" | ")
        : "REV021: ESP Vortex Desander for Permian Resources validated at the special price of $3,333.00 per unit.");
  }

  const cardFee=d.items.find(x=>normalize(x.pn).replace(/[^A-Z0-9]/g,"")==="1002000200");
  if(/CREDIT CARD|CREDIT CARD PAYMENT|PAYMENT AT THE OFFICE/.test(notesNormalized)||cardFee){
    // Use the order value excluding the processing-fee line itself and excluding tax.
    // Subtotal includes the fee; total includes both fee and tax.
    const feeActual=cardFee
      ? (Number(cardFee.amount)>0 ? Number(cardFee.amount) : Number(cardFee.price||0)*Number(cardFee.qty||1))
      : 0;
    const orderSubtotal=Number(d.subtotal)||Math.max(0,Number(d.total||0)-Number(d.tax||0));
    const baseValue=Math.max(0,orderSubtotal-feeActual);
    const feeExpected=Math.round(baseValue*0.0375*100)/100;
    // Allow a small rounding/calculation variance of 0.10 percentage points.
    const feeTolerance=Math.max(0.02,baseValue*0.001);
    const effectiveRate=baseValue>0?(feeActual/baseValue)*100:0;
    const feeOK=!!cardFee&&Math.abs(feeActual-feeExpected)<=feeTolerance;
    addResult(r,"Credit card processing fee",feeOK,
      feeOK
        ? `REV021: credit card processing fee validated at ${effectiveRate.toFixed(3)}% of the order value excluding the fee and tax (${money(baseValue)}). Fee charged: ${money(feeActual)}; expected 3.75%: ${money(feeExpected)}.`
        : `REV021: part number 1002-0002-00 is required for 3.75% of the order value excluding the fee and tax. Base: ${money(baseValue)}; expected: ${money(feeExpected)}; found: ${cardFee?money(feeActual):"not found"}.`+
          " Also verify that TAX is applied to the fee when the customer is taxable.");
  }

  if(procedureReady && !procedureHas(d.customer,state.procedureRules.taxable) &&
     !RULES.nonTaxableCustomers.some(x=>procedureCustomerMatch(d.customer,x)) &&
     !procedureHas(d.customer,state.procedureRules.stamp) &&
     !findProcedureDiscount(d.customer)){
    addResult(r,"Tax status — company confirmation",true,
      "REV021: the company is not listed under TAXABLE, STAMP, or DISCOUNT. If it is new or uncommon, confirm with the salesperson whether TAX should be applied.","warning");
  }

  if(!procedureReady) suggestions.push("Upload Sales Order Procedure REV021 or a later revision to enable dynamic TAXABLE/STAMP/DISCOUNT rules.");

  const errors=r.filter(x=>!x.ok);
  $("resultBanner").textContent=errors.length?`🔴 NOT APPROVED — ${errors.length} error(s)`:"🟢 APPROVED — 0 errors";
  $("resultBanner").className="result "+(errors.length?"bad":"ok");
  $("results").innerHTML=r.map(x=>`<div class="audit-row"><div class="name">${x.name}</div><div>${escapeHtml(x.detail)}</div><div class="${x.kind==='warning'?'obs':(x.ok?'pass':'fail')}">${x.kind==='warning'?'⚠ REVIEW':(x.ok?'✓ OK':'✕ ERROR')}</div></div>`).join("");
  $("suggestions").innerHTML=suggestions.length?`<div class="suggestions"><strong>Corrections / notes</strong><ul>${suggestions.map(x=>`<li>${escapeHtml(x)}</li>`).join("")}</ul></div>`:"";
  saveHistory(d,errors.length,r,suggestions);
}

function saveDraft(){
  localStorage.setItem("soDraft",JSON.stringify(getData()));
  $("status").textContent="Draft saved locally."; $("status").className="status ok";
}
function loadDraft(){
  try{
    const d=JSON.parse(localStorage.getItem("soDraft")||"null");
    if(!d){
      $("status").textContent="No saved draft was found.";
      $("status").className="status";
      return;
    }
    ["soNumber","customer","soldTo","shipTo","soldToWell","shipToWell","contact","phone","deliveryDate","deliveryTime","deliveryText","notes","subtotal","tax","total"].forEach(k=>setValue(k,d[k]));
    $("itemsBody").innerHTML=""; (d.items||[]).forEach(x=>addItem(x.pn,x.desc,x.qty,x.price,x.discount||0));
    $("status").textContent="Local draft loaded successfully.";
    $("status").className="status ok";
  }catch(err){
    $("status").textContent="Unable to load draft: "+err.message;
    $("status").className="status bad";
  }
}
function saveHistory(d,errorCount,results,suggestions){
  const alreadyRecorded=!!duplicateAuditRecord(d);
  const h=JSON.parse(localStorage.getItem("soAuditHistory")||"[]");
  const deliveryResult=results.find(x=>x.name==="Delivery Charge");
  const deliveryItems=d.items.filter(x=>/DELIVERY\s+CHARGE|AFTER\s+HOURS\s+DELIVERY|END\s+USER\s+DELIVERY|RUSH\s+DELIVERY/i.test(x.desc)||["1004-0002-00","1004-0005-00","1004-0011-00"].includes(x.pn));
  const padKey=deliveryPadKey(d.shipToWell||d.soldToWell);
  h.unshift({
    so:d.so,customer:d.customer,date:new Date().toISOString(),
    status:errorCount?"NOT APPROVED":"APPROVED",errors:errorCount,
    deliveryDate:d.date||"",deliveryTime:d.time||"",padKey,
    hasDeliveryCharge:deliveryItems.length>0,
    deliveryCovered:!!deliveryResult?.detail?.includes("covered by previously audited Sales Order")
  });
  const documentType=$("documentType").value==="quote"?"quote":"so";
  h.unshift({
    so:d.so,customer:d.customer,date:new Date().toISOString(),
    status:errorCount?"NOT APPROVED":"APPROVED",errors:errorCount,
    deliveryDate:d.date||"",deliveryTime:d.time||"",padKey,
    hasDeliveryCharge:deliveryItems.length>0,
    deliveryCovered:!!deliveryResult?.detail?.includes("covered by previously audited Sales Order"),
    documentSnapshot:buildDocumentSnapshot(d),
    soldToWell:d.soldToWell||"",shipToWell:d.shipToWell||"",
    documentType
  });
  localStorage.setItem("soAuditHistory",JSON.stringify(h.slice(0,300)));
  renderHistory();
  if(!alreadyRecorded) saveSharedAudit(d,errorCount).catch(err=>{$("authMessage").textContent="Shared upload failed: "+err.message;});
}
function renderHistory(){
  const h=JSON.parse(localStorage.getItem("soAuditHistory")||"[]");
  $("history").innerHTML=h.length?h.map(x=>`<div class="history-item"><strong>${escapeHtml(x.so||"SO")}</strong> — ${escapeHtml(x.customer)} — ${x.status} — ${x.errors} error(s) <span class="small">${new Date(x.date).toLocaleString()}</span></div>`).join(""):"<span class='small'>No audit records saved.</span>";
}
function exportHistory(){
  const blob=new Blob([localStorage.getItem("soAuditHistory")||"[]"],{type:"application/json"});
  const a=document.createElement("a");a.href=URL.createObjectURL(blob);a.download="so-audit-history.json";a.click();URL.revokeObjectURL(a.href);
}

restorePriceList(); restoreProcedure(); renderHistory();
initCloud();
