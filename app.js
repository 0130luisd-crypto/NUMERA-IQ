(() => {
  "use strict";
  const DB_NAME = "NUMERA_IQ_DB";
  const DB_VERSION = 1;
  let db;
  let pendingImport = [];
  const $ = id => document.getElementById(id);
  const MONTHS = {"ENERO":1,"FEBRERO":2,"MARZO":3,"ABRIL":4,"MAYO":5,"JUNIO":6,"JULIO":7,"AGOSTO":8,"SEPTIEMBRE":9,"SETIEMBRE":9,"OCTUBRE":10,"NOVIEMBRE":11,"DICIEMBRE":12};

  function openDB() {
    return new Promise((resolve, reject) => {
      const req = indexedDB.open(DB_NAME, DB_VERSION);
      req.onupgradeneeded = () => {
        const d = req.result;
        if (!d.objectStoreNames.contains("draws")) {
          const store = d.createObjectStore("draws", {keyPath:"key"});
          store.createIndex("date", "date", {unique:false});
          store.createIndex("time", "time", {unique:false});
        }
        if (!d.objectStoreNames.contains("meta")) d.createObjectStore("meta", {keyPath:"key"});
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
  }
  function txStore(name, mode="readonly") { return db.transaction(name, mode).objectStore(name); }
  function getAll() {
    return new Promise((resolve,reject) => {
      const r=txStore("draws").getAll(); r.onsuccess=()=>resolve(r.result||[]); r.onerror=()=>reject(r.error);
    });
  }
  function getMeta(key) {
    return new Promise((resolve,reject)=>{const r=txStore("meta").get(key);r.onsuccess=()=>resolve(r.result?.value);r.onerror=()=>reject(r.error);});
  }
  function setMeta(key,value) {
    return new Promise((resolve,reject)=>{const r=txStore("meta","readwrite").put({key,value});r.onsuccess=()=>resolve();r.onerror=()=>reject(r.error);});
  }
  function saveMany(rows) {
    return new Promise((resolve,reject)=>{
      const tx=db.transaction("draws","readwrite"), store=tx.objectStore("draws");
      rows.forEach(row=>store.put(row));
      tx.oncomplete=()=>resolve();tx.onerror=()=>reject(tx.error);tx.onabort=()=>reject(tx.error);
    });
  }
  const keyOf = (date,time) => `${date}|${time}`;
  function normalizeResult(raw) {
    const s=String(raw??"").trim().replace(/\s+/g,"");
    const m=s.match(/^(\d{3})\*(\d{4})$/);
    if(!m) throw new Error("El resultado debe tener exactamente el formato 000*0000.");
    return {full:`${m[1]}*${m[2]}`,pick3:m[1]};
  }
  function monthNumber(value) {
    const s=String(value??"").trim().toUpperCase().normalize("NFD").replace(/[\u0300-\u036f]/g,"");
    return MONTHS[s] || null;
  }
  function excelDate(y,m,d) { return `${y}-${String(m).padStart(2,"0")}-${String(d).padStart(2,"0")}`; }

  // La hoja está organizada por pares de columnas: Mediodía/Día y Noche.
  // El calendario comienza en noviembre de 2023; cada pareja representa un mes.
  function parseWorkbook(file) {
    return new Promise((resolve,reject)=>{
      if(!window.XLSX) return reject(new Error("No se pudo cargar el lector de Excel. Conéctate a Internet y vuelve a abrir la aplicación."));
      const reader=new FileReader();
      reader.onerror=()=>reject(new Error("No se pudo leer el archivo."));
      reader.onload=e=>{
        try{
          const wb=XLSX.read(e.target.result,{type:"array"});
          const ws=wb.Sheets[wb.SheetNames[0]];
          const a=XLSX.utils.sheet_to_json(ws,{header:1,raw:true,defval:null});
          if(!a || a.length<3 || (a[1]||[]).length<3) throw new Error("La hoja no tiene la estructura esperada.");
          let year=2023, previousMonth=11, records=[], warnings=[];
          const maxCol=Math.max(...a.map(r=>(r||[]).length));
          for(let c=1;c<maxCol;c+=2){
            const month=monthNumber((a[0]||[])[c]);
            if(!month){warnings.push(`No se reconoció el mes de la columna ${c+1}.`);continue;}
            if(records.length>0 && month<previousMonth) year++;
            // La primera pareja debe ser noviembre de 2023. El año avanza al pasar diciembre a enero.
            if(records.length===0 && month!==11) throw new Error("El primer mes no es noviembre. Revisa que hayas seleccionado el Excel corregido.");
            if(records.length>0 && month===previousMonth) {
              // No se espera que un mismo mes aparezca en dos parejas consecutivas.
              warnings.push(`Mes repetido en la columna ${c+1}: ${month}.`);
            }
            previousMonth=month;
            const time1=String((a[1]||[])[c]??"").trim().toUpperCase();
            const time2=String((a[1]||[])[c+1]??"").trim().toUpperCase();
            const timeMap=x=> (x==="M"||x==="D")?"MEDIODIA":(x==="N"?"NOCHE":null);
            const t1=timeMap(time1), t2=timeMap(time2);
            if(!t1||!t2) warnings.push(`Etiquetas de horario no reconocidas en ${month}/${year}.`);
            for(let r=2;r<a.length;r++){
              const day=Number((a[r]||[])[0]);
              if(!Number.isInteger(day)||day<1||day>31) continue;
              [[c,t1],[c+1,t2]].forEach(([col,time])=>{
                const raw=(a[r]||[])[col];
                if(raw===null||raw===undefined||String(raw).trim()==="") return;
                if(!time){warnings.push(`Resultado sin horario: fila ${r+1}, columna ${col+1}.`);return;}
                try{
                  const {full,pick3}=normalizeResult(raw);
                  const date=excelDate(year,month,day);
                  records.push({key:keyOf(date,time),date,time,full,pick3,source:"importado"});
                }catch(err){warnings.push(`Valor inválido en fila ${r+1}, columna ${col+1}: ${raw}`);}
              });
            }
          }
          const unique=new Map();
          records.forEach(x=>unique.set(x.key,x));
          records=[...unique.values()].sort((x,y)=>x.date.localeCompare(y.date)||(x.time==="MEDIODIA"?-1:1));
          resolve({records,warnings,sheet:wb.SheetNames[0]});
        }catch(err){reject(err);}
      };
      reader.readAsArrayBuffer(file);
    });
  }

  function showView(name) {
    document.querySelectorAll(".view").forEach(v=>v.classList.toggle("active",v.id===name));
    document.querySelectorAll(".nav-item").forEach(b=>b.classList.toggle("active",b.dataset.view===name));
    if(name==="data") renderRecords();
    window.scrollTo({top:0,behavior:"smooth"});
  }
  document.querySelectorAll("[data-view]").forEach(b=>b.addEventListener("click",()=>showView(b.dataset.view)));

  function setToday() {
    const d=new Date(); $("drawDate").value=`${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,"0")}-${String(d.getDate()).padStart(2,"0")}`;
  }
  $("drawResult").addEventListener("input",()=>{
    const s=$("drawResult").value;
    $("pickPreview").textContent=/^\d{3}\*\d{4}$/.test(s)?s.slice(0,3):"---";
  });
  $("drawForm").addEventListener("submit",async e=>{
    e.preventDefault();
    const msg=$("formMessage");msg.classList.remove("error");
    try{
      const date=$("drawDate").value,time=$("drawTime").value,{full,pick3}=normalizeResult($("drawResult").value);
      if(!date) throw new Error("Selecciona la fecha del sorteo.");
      const row={key:keyOf(date,time),date,time,full,pick3,source:"manual"};
      await saveMany([row]);msg.textContent=`Guardado: ${full}. Pick 3 ${pick3} actualizado automáticamente.`;
      $("drawResult").value="";$("pickPreview").textContent="---";await refresh();
    }catch(err){msg.textContent=err.message;msg.classList.add("error");}
  });

  $("analyzeFile").addEventListener("click",async()=>{
    const file=$("excelFile").files[0], msg=$("importMessage"), preview=$("importPreview");
    msg.textContent="";msg.classList.remove("error");$("commitImport").disabled=true;pendingImport=[];
    if(!file){msg.textContent="Selecciona primero el archivo Excel.";msg.classList.add("error");return;}
    try{
      const result=await parseWorkbook(file);pendingImport=result.records;
      const days=new Set(pendingImport.map(x=>x.date));
      preview.innerHTML=`<b>Hoja:</b> ${escapeHtml(result.sheet)}<br><b>Registros válidos:</b> ${pendingImport.length.toLocaleString("es")}<br><b>Fechas cubiertas:</b> ${days.size}<br><b>Primer registro:</b> ${pendingImport[0]?.date||"—"}<br><b>Último registro:</b> ${pendingImport[pendingImport.length-1]?.date||"—"}<br><b>Observaciones:</b> ${result.warnings.length}<br>${result.warnings.length?`<details><summary>Ver observaciones</summary>${result.warnings.slice(0,30).map(escapeHtml).join("<br>")}</details>`:"No se detectaron problemas de formato."}`;
      $("commitImport").disabled=!pendingImport.length;
      msg.textContent="Lectura terminada. Revisa el resumen antes de guardar.";
    }catch(err){msg.textContent=err.message;msg.classList.add("error");}
  });
  $("commitImport").addEventListener("click",async()=>{
    if(!pendingImport.length)return;
    const existing=await getAll(), existingKeys=new Set(existing.map(x=>x.key));
    const newRows=pendingImport.filter(x=>!existingKeys.has(x.key));
    await saveMany(newRows);
    await setMeta("imported",true);
    $("importMessage").textContent=`Importación terminada: ${newRows.length.toLocaleString("es")} nuevos registros; ${pendingImport.length-newRows.length} ya existían y no se duplicaron.`;
    $("importMessage").classList.remove("error");pendingImport=[];$("commitImport").disabled=true;await refresh();
  });

  function escapeHtml(s){return String(s).replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));}
  async function renderRecords(){
    const rows=(await getAll()).sort((a,b)=>b.date.localeCompare(a.date)||(a.time==="NOCHE"?-1:1)).slice(0,100);
    $("recordsBody").innerHTML=rows.length?rows.map(r=>`<tr><td>${r.date}</td><td>${r.time==="MEDIODIA"?"Mediodía":"Noche"}</td><td>${r.full}</td><td>${r.pick3}</td></tr>`).join(""):'<tr><td colspan="4">Todavía no hay registros.</td></tr>';
  }
  async function refresh(){
    const rows=await getAll();const mids=rows.filter(x=>x.time==="MEDIODIA").length,nights=rows.filter(x=>x.time==="NOCHE").length;
    $("totalDraws").textContent=rows.length.toLocaleString("es");$("totalPick3").textContent=rows.length.toLocaleString("es");
    $("midCount").textContent=mids.toLocaleString("es");$("nightCount").textContent=nights.toLocaleString("es");
    const latest=rows.slice().sort((a,b)=>b.date.localeCompare(a.date)||(a.time==="NOCHE"?-1:1))[0];
    $("lastDraw").textContent=latest?`${latest.date} · ${latest.time==="MEDIODIA"?"Mediodía":"Noche"} · ${latest.full}`:"—";
    $("importStatus").textContent=await getMeta("imported")?"Importado":"Pendiente";
  }
  $("exportJson").addEventListener("click",async()=>{
    const payload={app:"NUMERA IQ",version:1,exportedAt:new Date().toISOString(),draws:await getAll()};
    const blob=new Blob([JSON.stringify(payload,null,2)],{type:"application/json"}),url=URL.createObjectURL(blob),a=document.createElement("a");
    a.href=url;a.download="NUMERA_IQ_respaldo.json";a.click();URL.revokeObjectURL(url);
  });
  $("restoreJson").addEventListener("change",async e=>{
    const f=e.target.files[0];if(!f)return;
    try{const p=JSON.parse(await f.text());if(!Array.isArray(p.draws))throw new Error("El respaldo no contiene la lista de sorteos.");
      const clean=p.draws.map(x=>{const {full,pick3}=normalizeResult(x.full);if(!x.date||!["MEDIODIA","NOCHE"].includes(x.time))throw new Error("El respaldo contiene un registro inválido.");return {...x,key:keyOf(x.date,x.time),full,pick3};});
      await saveMany(clean);await refresh();alert(`Respaldo restaurado: ${clean.length} registros revisados.`);
    }catch(err){alert("No se pudo restaurar: "+err.message);}finally{e.target.value="";}
  });

  (async()=>{try{db=await openDB();setToday();await refresh();}catch(e){alert("No se pudo iniciar la base local: "+e.message);}})();
})();