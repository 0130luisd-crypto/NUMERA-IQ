(() => {
  "use strict";
  const DB_NAME = "NUMERA_IQ_DB";
  const DB_VERSION = 1;
  let db;
  let pendingImport = [];
  let statsViewId = null;
  let patternsViewId = null;
  let haladeraViewId = null;
  let annualReady = false;
  let transitionsViewId = null;
  let sequencesViewId = null;
  let annualLast = null;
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
    if(statsViewId && name===statsViewId) renderStats();
    if(patternsViewId && name===patternsViewId) renderMirrors();
    if(haladeraViewId && name===haladeraViewId) renderHaladera();
    if(annualReady && patternsViewId && name===patternsViewId) renderAnnual();
    if(transitionsViewId && name===transitionsViewId) renderTransitions();
    if(sequencesViewId && name===sequencesViewId) renderSequences();
    if(advancedPatternsViewId && name===advancedPatternsViewId){renderCycles();renderRelations();}
    if(advancedPredictionsViewId && name===advancedPredictionsViewId){renderCombined();renderForecast();renderBacktest();}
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
    if(statsViewId) renderStats();
    if(patternsViewId) renderMirrors();
    if(haladeraViewId) renderHaladera();
    if(transitionsViewId) renderTransitions();
    if(sequencesViewId) renderSequences();
    if(advancedPatternsViewId){renderCycles();renderRelations();}
    if(advancedPredictionsViewId){renderCombined();renderForecast();renderBacktest();}
    if(annualReady) renderAnnual();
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

  /* ============================================================
     ESTADÍSTICAS DE FIJOS 00-99
     Solo LEE los registros (getAll). No escribe nada en IndexedDB.
     ============================================================ */

  /*FIJOS-PURE-START*/
  const SLOT_ORDER = {MEDIODIA:0, NOCHE:1};

  // El fijo son los dígitos 2 y 3 del Pick 3 (ej.: 354*5678 -> 54).
  function fijoOf(row) {
    const pick = /^\d{3}$/.test(String(row.pick3 ?? "")) ? String(row.pick3) : String(row.full ?? "").slice(0, 3);
    return /^\d{3}$/.test(pick) ? pick.slice(1, 3) : null;
  }

  // mode: "TODOS" | "MEDIODIA" | "NOCHE"
  function computeFijoStats(rows, mode) {
    const seq = rows
      .filter(r => mode === "TODOS" || r.time === mode)
      .filter(r => fijoOf(r) !== null)
      .sort((a, b) => a.date.localeCompare(b.date) || (SLOT_ORDER[a.time] - SLOT_ORDER[b.time]));
    const stats = [];
    for (let i = 0; i < 100; i++) {
      stats.push({fijo: String(i).padStart(2, "0"), count: 0, first: 0, last: 0, lastDate: null, lastTime: null, avg: null});
    }
    seq.forEach((r, idx) => {
      const s = stats[Number(fijoOf(r))];
      const pos = idx + 1; // posición cronológica del sorteo dentro de los analizados
      if (!s.count) s.first = pos;
      s.count++;
      s.last = pos;
      s.lastDate = r.date;
      s.lastTime = r.time;
    });
    // Intervalo medio = (posición de la última aparición - posición de la primera) / (apariciones - 1)
    stats.forEach(s => { s.avg = s.count >= 2 ? (s.last - s.first) / (s.count - 1) : null; });
    return {
      total: seq.length,
      stats,
      firstDate: seq.length ? seq[0].date : null,
      lastDate: seq.length ? seq[seq.length - 1].date : null
    };
  }
  /*FIJOS-PURE-END*/

  const fmtDate = d => d ? d.split("-").reverse().join("/") : "—";
  const fmtAvg = n => n.toLocaleString("es", {minimumFractionDigits: 1, maximumFractionDigits: 1});
  const slotName = t => t === "MEDIODIA" ? "Mediodía" : "Noche";

  function injectStatsStyles() {
    if ($("fxStyles")) return;
    const st = document.createElement("style");
    st.id = "fxStyles";
    st.textContent = `
      .fx-wrap{display:grid;gap:12px;margin-top:12px}
      .fx-card{background:rgba(255,255,255,.06);border:1px solid rgba(255,255,255,.12);border-radius:18px;padding:14px}
      .fx-card h2{margin:0 0 4px;font-size:18px}
      .fx-card h3{margin:0 0 8px;font-size:15px}
      .fx-sub{margin:0 0 12px;opacity:.75;font-size:13px;line-height:1.45}
      .fx-controls{display:grid;grid-template-columns:1fr 1fr;gap:10px}
      .fx-controls label{display:grid;gap:4px;font-size:12px;opacity:.9}
      .fx-controls select{width:100%;padding:10px;border-radius:12px;border:1px solid rgba(255,255,255,.2);background:rgba(0,0,0,.25);color:inherit;font-size:16px;color-scheme:dark}
      .fx-kpis{display:grid;grid-template-columns:1fr 1fr;gap:10px}
      .fx-kpi{background:rgba(255,255,255,.05);border-radius:14px;padding:10px}
      .fx-kpi small{display:block;opacity:.7;font-size:12px;margin-bottom:4px}
      .fx-kpi b{font-size:16px}
      .fx-wide{grid-column:1/-1}
      .fx-chip{display:inline-block;min-width:30px;text-align:center;padding:2px 8px;margin:2px;border-radius:999px;background:rgba(90,200,250,.18);font-weight:700;font-variant-numeric:tabular-nums}
      .fx-scroll{max-height:62vh;overflow:auto;border-radius:12px;-webkit-overflow-scrolling:touch}
      .fx-table{width:100%;border-collapse:collapse;font-size:13px;white-space:normal}
      .fx-table th{position:sticky;top:0;background:#13213f;text-align:left;font-size:12px;padding:8px 6px;z-index:1}
      .fx-table td{padding:7px 6px;border-bottom:1px solid rgba(255,255,255,.08);vertical-align:middle}
      .fx-zero td{opacity:.6}
      .fx-note{font-size:12px;line-height:1.5;opacity:.75;margin:10px 0 0}
    `;
    document.head.appendChild(st);
  }

  function setupFijosStats() {
    try {
      const btn = [...document.querySelectorAll(".nav-item")].find(b => /estad|stat/i.test((b.textContent || "") + " " + (b.dataset.view || "")));
      const view = btn ? $(btn.dataset.view) : null;
      if (!view) { console.warn("NUMERA IQ: no se encontró la sección Estadísticas."); return; }
      statsViewId = btn.dataset.view;
      injectStatsStyles();
      const box = document.createElement("div");
      box.id = "fijosStats";
      box.className = "fx-wrap";
      box.innerHTML = `
        <div class="fx-card">
          <h2>Estadísticas de fijos</h2>
          <p class="fx-sub">Se cuenta solo el fijo (los dos últimos dígitos del Pick 3) del 00 al 99. No se incluyen centenas ni corridos.</p>
          <div class="fx-controls">
            <label>Horario
              <select id="fxMode">
                <option value="TODOS">Todos los horarios</option>
                <option value="MEDIODIA">Mediodía</option>
                <option value="NOCHE">Noche</option>
              </select>
            </label>
            <label>Ordenar tabla
              <select id="fxSort">
                <option value="num">Por número</option>
                <option value="most">Más frecuentes</option>
                <option value="least">Menos frecuentes</option>
              </select>
            </label>
          </div>
        </div>
        <div id="fxBody" class="fx-wrap" style="margin-top:0"></div>`;
      view.appendChild(box);
      $("fxMode").addEventListener("change", renderStats);
      $("fxSort").addEventListener("change", renderStats);
    } catch (err) {
      console.warn("NUMERA IQ: error al preparar estadísticas", err);
      statsViewId = null;
    }
  }

  async function renderStats() {
    const body = $("fxBody");
    if (!body) return;
    try {
      const rows = await getAll();
      const mode = $("fxMode").value, sort = $("fxSort").value;
      const modeLabel = {TODOS: "todos los horarios", MEDIODIA: "Mediodía", NOCHE: "Noche"}[mode];
      const res = computeFijoStats(rows, mode);
      if (!res.total) {
        body.innerHTML = `<div class="fx-card">No hay sorteos guardados para ${modeLabel}.</div>`;
        return;
      }
      const appeared = res.stats.filter(s => s.count > 0);
      const never = res.stats.filter(s => s.count === 0);
      const maxC = Math.max(...appeared.map(s => s.count));
      const minC = Math.min(...appeared.map(s => s.count));
      const top = appeared.filter(s => s.count === maxC);
      const low = appeared.filter(s => s.count === minC);
      const chips = (list, limit = 12) =>
        list.slice(0, limit).map(s => `<span class="fx-chip">${s.fijo}</span>`).join("") +
        (list.length > limit ? ` <small>y ${list.length - limit} más</small>` : "");

      const sorted = res.stats.slice();
      if (sort === "most") sorted.sort((a, b) => b.count - a.count || a.fijo.localeCompare(b.fijo));
      else if (sort === "least") sorted.sort((a, b) => a.count - b.count || a.fijo.localeCompare(b.fijo));

      const rowsHtml = sorted.map(s => {
        const last = s.count ? `${fmtDate(s.lastDate)} · ${slotName(s.lastTime)}` : "Aún no ha salido";
        const avg = s.avg !== null ? fmtAvg(s.avg) : (s.count === 1 ? "1 sola vez" : "—");
        return `<tr class="${s.count ? "" : "fx-zero"}"><td><span class="fx-chip">${s.fijo}</span></td><td>${s.count}</td><td>${last}</td><td>${avg}</td></tr>`;
      }).join("");

      body.innerHTML = `
        <div class="fx-card">
          <h3>Resumen · ${modeLabel}</h3>
          <div class="fx-kpis">
            <div class="fx-kpi"><small>Sorteos analizados</small><b>${res.total.toLocaleString("es")}</b></div>
            <div class="fx-kpi"><small>Periodo</small><b>${fmtDate(res.firstDate)} – ${fmtDate(res.lastDate)}</b></div>
            <div class="fx-kpi fx-wide"><small>Fijo más frecuente (${maxC} ${maxC === 1 ? "vez" : "veces"})</small>${chips(top)}</div>
            <div class="fx-kpi fx-wide"><small>Fijos menos frecuentes entre los que han salido (${minC} ${minC === 1 ? "vez" : "veces"})</small>${chips(low)}</div>
            <div class="fx-kpi fx-wide"><small>Fijos que todavía no han aparecido (${never.length})</small>${never.length ? chips(never, 30) : "Todos los fijos han aparecido al menos una vez."}</div>
          </div>
        </div>
        <div class="fx-card">
          <h3>Los 100 fijos</h3>
          <div class="fx-scroll">
            <table class="fx-table">
              <thead><tr><th>Fijo</th><th>Veces</th><th>Última aparición</th><th>Intervalo medio</th></tr></thead>
              <tbody>${rowsHtml}</tbody>
            </table>
          </div>
          <p class="fx-note"><b>Cómo se calcula el intervalo medio:</b> cada sorteo analizado ocupa una posición (1, 2, 3…) en orden cronológico; si coinciden en fecha, Mediodía va antes que Noche. El intervalo medio es (posición de la última aparición − posición de la primera) ÷ (apariciones − 1), expresado en sorteos. Con menos de 2 apariciones no se puede calcular.</p>
        </div>`;
    } catch (err) {
      body.innerHTML = `<div class="fx-card">No se pudieron calcular las estadísticas: ${escapeHtml(err.message)}</div>`;
    }
  }

  /* ============================================================
     PATRONES · ESPEJOS DE FIJOS
     Solo LEE los registros (getAll). No escribe nada en IndexedDB.
     ============================================================ */

  /*MIRROR-PURE-START*/
  const MIRROR_DIGIT = {"0":"5","1":"6","2":"7","3":"8","4":"9","5":"0","6":"1","7":"2","8":"3","9":"4"};

  // Sustituye cada dígito por su correspondiente, conservando el orden (54 -> 09).
  function mirrorOf(fijo) {
    return String(fijo).split("").map(d => MIRROR_DIGIT[d]).join("");
  }

  // mode: "TODOS" | "MEDIODIA" | "NOCHE"
  function computeMirrorStats(rows, mode) {
    const seq = rows
      .filter(r => mode === "TODOS" || r.time === mode)
      .filter(r => fijoOf(r) !== null)
      .sort((a, b) => a.date.localeCompare(b.date) || (SLOT_ORDER[a.time] - SLOT_ORDER[b.time]))
      .map((r, i) => ({pos: i + 1, fijo: fijoOf(r), date: r.date, time: r.time}));
    const occ = Array.from({length: 100}, () => []);
    seq.forEach(x => occ[Number(x.fijo)].push(x));
    const list = [];
    for (let n = 0; n < 100; n++) {
      const fijo = String(n).padStart(2, "0");
      const mirror = mirrorOf(fijo);
      const occF = occ[n], occM = occ[Number(mirror)];
      // Cada aparición del fijo se une con la primera aparición posterior de su espejo
      // que todavía no esté usada; así ninguna relación se cuenta dos veces.
      const pairs = [];
      let j = 0;
      for (const f of occF) {
        while (j < occM.length && occM[j].pos <= f.pos) j++;
        if (j >= occM.length) break;
        pairs.push({f, m: occM[j], gap: occM[j].pos - f.pos});
        j++;
      }
      const sum = pairs.reduce((t, p) => t + p.gap, 0);
      list.push({
        fijo, mirror,
        countF: occF.length,
        countM: occM.length,
        pairs,
        matches: pairs.length,
        avg: pairs.length ? sum / pairs.length : null,
        lastPair: pairs.length ? pairs[pairs.length - 1] : null,
        lastF: occF.length ? occF[occF.length - 1] : null,
        lastM: occM.length ? occM[occM.length - 1] : null
      });
    }
    return {total: seq.length, list};
  }
  /*MIRROR-PURE-END*/

  let mxData = null;
  const fmtShort = d => { if (!d) return "—"; const [y, m, dd] = d.split("-"); return `${dd}/${m}/${y.slice(2)}`; };

  function injectMirrorStyles() {
    if ($("mxStyles")) return;
    const st = document.createElement("style");
    st.id = "mxStyles";
    st.textContent = `
      .mx-top{display:flex;justify-content:space-between;align-items:center;gap:8px;padding:8px 0;border-bottom:1px solid rgba(158,176,206,.12);font-size:13px}
      .mx-top:last-child{border:0}
      .mx-top b{font-variant-numeric:tabular-nums;font-size:15px}
      .mx-top span{color:#9eb0ce;font-size:12px;text-align:right}
      .mx-table{width:100%;border-collapse:collapse;font-size:12px;white-space:normal}
      .mx-table th{position:sticky;top:0;background:#13213f;text-align:left;font-size:10px;padding:8px 4px;z-index:1}
      .mx-table td{padding:8px 4px;border-bottom:1px solid rgba(255,255,255,.08);font-variant-numeric:tabular-nums}
      .mx-table tr[data-f]{cursor:pointer}
      .mx-table .mx-n{font-weight:800;font-size:14px}
      .mx-zero td{opacity:.55}
      .mx-detail td{background:rgba(73,201,232,.07);font-size:12px;line-height:1.6;padding:10px 8px}
      .mx-detail ol{margin:6px 0 0;padding-left:18px}
    `;
    document.head.appendChild(st);
  }

  function setupMirrors() {
    try {
      const btn = [...document.querySelectorAll(".nav-item")].find(b => /patron|pattern/i.test((b.textContent || "") + " " + (b.dataset.view || "")));
      const view = btn ? $(btn.dataset.view) : null;
      if (!view) { console.warn("NUMERA IQ: no se encontró la sección Patrones."); return; }
      patternsViewId = btn.dataset.view;
      injectStatsStyles();
      injectMirrorStyles();
      const box = document.createElement("div");
      box.id = "mirrorBox";
      box.className = "fx-wrap";
      box.innerHTML = `
        <div class="fx-card">
          <h2>Espejos de fijos</h2>
          <p class="fx-sub">Cuántas veces, después de salir un fijo, aparece más tarde su espejo. Espejos: 0↔5 · 1↔6 · 2↔7 · 3↔8 · 4↔9.</p>
          <div class="fx-controls">
            <label>Sorteo
              <select id="mxMode">
                <option value="TODOS">Todos</option>
                <option value="MEDIODIA">Mediodía</option>
                <option value="NOCHE">Noche</option>
              </select>
            </label>
            <label>Ordenar tabla
              <select id="mxSort">
                <option value="num">Por número</option>
                <option value="most">Más coincidencias</option>
              </select>
            </label>
          </div>
        </div>
        <div id="mxBody" class="fx-wrap" style="margin-top:0"></div>`;
      view.appendChild(box);
      $("mxMode").addEventListener("change", renderMirrors);
      $("mxSort").addEventListener("change", renderMirrors);
      $("mxBody").addEventListener("click", e => {
        const tr = e.target.closest("tr[data-f]");
        if (!tr || !mxData) return;
        const next = tr.nextElementSibling;
        if (next && next.classList.contains("mx-detail")) { next.remove(); return; }
        const d = document.createElement("tr");
        d.className = "mx-detail";
        d.innerHTML = `<td colspan="7">${mirrorDetailHtml(mxData.list[Number(tr.dataset.f)])}</td>`;
        tr.after(d);
      });
    } catch (err) {
      console.warn("NUMERA IQ: error al preparar espejos", err);
      patternsViewId = null;
    }
  }

  function mirrorDetailHtml(it) {
    const at = x => x ? `${fmtDate(x.date)} · ${slotName(x.time)}` : "—";
    const last = it.pairs.slice(-10).reverse();
    const items = last.map(p => `<li>${fmtDate(p.f.date)} (${slotName(p.f.time)}) → ${fmtDate(p.m.date)} (${slotName(p.m.time)}) · ${p.gap} ${p.gap === 1 ? "sorteo" : "sorteos"}</li>`).join("");
    return `<b>${it.fijo} → ${it.mirror}</b><br>` +
      `Última vez del fijo ${it.fijo}: ${at(it.lastF)}<br>` +
      `Última vez del espejo ${it.mirror}: ${at(it.lastM)}<br>` +
      (it.matches ? `Últimas coincidencias${it.matches > 10 ? " (10 más recientes)" : ""}:<ol>${items}</ol>` : "Todavía no hay coincidencias.");
  }

  async function renderMirrors() {
    const body = $("mxBody");
    if (!body) return;
    try {
      const rows = await getAll();
      const mode = $("mxMode").value, sort = $("mxSort").value;
      const modeLabel = {TODOS: "todos los sorteos", MEDIODIA: "Mediodía", NOCHE: "Noche"}[mode];
      const res = computeMirrorStats(rows, mode);
      mxData = res;
      if (!res.total) {
        body.innerHTML = `<div class="fx-card">No hay sorteos guardados para ${modeLabel}.</div>`;
        return;
      }
      const top = res.list.filter(x => x.matches > 0)
        .sort((a, b) => b.matches - a.matches || a.fijo.localeCompare(b.fijo))
        .slice(0, 10);
      const topHtml = top.length
        ? top.map(x => `<div class="mx-top"><b>${x.fijo} → ${x.mirror}</b><span>${x.matches} ${x.matches === 1 ? "coincidencia" : "coincidencias"} · intervalo ${fmtAvg(x.avg)}</span></div>`).join("")
        : "Todavía no hay coincidencias.";
      const sorted = res.list.slice();
      if (sort === "most") sorted.sort((a, b) => b.matches - a.matches || a.fijo.localeCompare(b.fijo));
      const rowsHtml = sorted.map(x => {
        const last = x.lastPair ? fmtShort(x.lastPair.m.date) : "—";
        const avg = x.avg !== null ? fmtAvg(x.avg) : "—";
        return `<tr data-f="${Number(x.fijo)}" class="${x.matches ? "" : "mx-zero"}"><td class="mx-n">${x.fijo}</td><td class="mx-n">${x.mirror}</td><td>${x.countF}</td><td>${x.countM}</td><td>${x.matches}</td><td>${avg}</td><td>${last}</td></tr>`;
      }).join("");
      body.innerHTML = `
        <div class="fx-card">
          <h3>Pares con más coincidencias · ${modeLabel}</h3>
          ${topHtml}
        </div>
        <div class="fx-card">
          <h3>Los 100 fijos y sus espejos</h3>
          <div class="fx-scroll">
            <table class="mx-table">
              <thead><tr><th>Fijo</th><th>Espejo</th><th>Veces fijo</th><th>Veces espejo</th><th>Coinc.</th><th>Interv.</th><th>Última</th></tr></thead>
              <tbody>${rowsHtml}</tbody>
            </table>
          </div>
          <p class="fx-note">Coinc.: veces que el espejo salió después del fijo. Interv.: promedio de sorteos entre ambos. Última: fecha de la última coincidencia. Toca una fila para ver el detalle.</p>
        </div>`;
    } catch (err) {
      body.innerHTML = `<div class="fx-card">No se pudieron calcular los espejos: ${escapeHtml(err.message)}</div>`;
    }
  }

  /* ============================================================
     PATRONES · HALADERA DIRECTA POR CHARADA
     Solo LEE los registros (getAll). No escribe nada en IndexedDB.
     ============================================================ */

  /*HALADERA-PURE-START*/
  // Tabla oficial: el índice es el número de origen (00-99) y el valor es su asociado.
  const HALADERA_TABLE = [
    "20","61","97","50","14","25","86","87","82","13",
    "18","58","13","03","62","95","31","21","10","11",
    "00","73","25","81","33","05","80","16","30","71",
    "33","16","23","68","97","13","16","70","70","29",
    "61","42","56","95","16","48","02","60","54","59",
    "51","04","62","35","37","18","78","56","11","82",
    "47","01","14","90","69","24","06","68","33","64",
    "37","29","79","21","47","84","25","15","13","72",
    "26","23","08","48","28","92","06","07","02","09",
    "63","71","68","95","72","43","12","02","78","11"
  ];

  function haladeraOf(fijo) {
    return HALADERA_TABLE[Number(fijo)];
  }

  // mode: "TODOS" | "MEDIODIA" | "NOCHE"
  function computeHaladeraStats(rows, mode) {
    const seq = rows
      .filter(r => mode === "TODOS" || r.time === mode)
      .filter(r => fijoOf(r) !== null)
      .sort((a, b) => a.date.localeCompare(b.date) || (SLOT_ORDER[a.time] - SLOT_ORDER[b.time]))
      .map((r, i) => ({pos: i + 1, fijo: fijoOf(r), date: r.date, time: r.time}));
    const occ = Array.from({length: 100}, () => []);
    seq.forEach(x => occ[Number(x.fijo)].push(x));
    const list = [];
    for (let n = 0; n < 100; n++) {
      const origin = String(n).padStart(2, "0");
      const target = haladeraOf(origin);
      const occO = occ[n], occT = occ[Number(target)];
      // Cada aparición del origen se une con la primera aparición posterior del asociado
      // que todavía no esté usada; cada aparición del asociado se usa como máximo una vez.
      const pairs = [];
      let j = 0;
      for (const o of occO) {
        while (j < occT.length && occT[j].pos <= o.pos) j++;
        if (j >= occT.length) break;
        pairs.push({f: o, m: occT[j], gap: occT[j].pos - o.pos});
        j++;
      }
      const sum = pairs.reduce((t, p) => t + p.gap, 0);
      list.push({
        origin, target,
        countO: occO.length,
        countT: occT.length,
        pairs,
        matches: pairs.length,
        pct: occO.length ? pairs.length / occO.length * 100 : null, // coincidencias / apariciones del origen x 100
        avg: pairs.length ? sum / pairs.length : null,
        lastPair: pairs.length ? pairs[pairs.length - 1] : null,
        lastO: occO.length ? occO[occO.length - 1] : null,
        lastT: occT.length ? occT[occT.length - 1] : null
      });
    }
    return {total: seq.length, list};
  }
  /*HALADERA-PURE-END*/

  let hxData = null;
  const fmtPct = n => n === null ? "N/D" : n.toLocaleString("es", {minimumFractionDigits: 1, maximumFractionDigits: 1}) + "%";

  function injectHaladeraStyles() {
    if ($("hxStyles")) return;
    const st = document.createElement("style");
    st.id = "hxStyles";
    st.textContent = `
      .hx-table th,.hx-table td{padding-left:3px;padding-right:3px}
      .hx-table th{font-size:9px}
    `;
    document.head.appendChild(st);
  }

  function setupHaladera() {
    try {
      const btn = [...document.querySelectorAll(".nav-item")].find(b => /patron|pattern/i.test((b.textContent || "") + " " + (b.dataset.view || "")));
      const view = btn ? $(btn.dataset.view) : null;
      if (!view) { console.warn("NUMERA IQ: no se encontró la sección Patrones."); return; }
      haladeraViewId = btn.dataset.view;
      injectStatsStyles();
      injectMirrorStyles();
      injectHaladeraStyles();
      const box = document.createElement("div");
      box.id = "haladeraBox";
      box.className = "fx-wrap";
      box.style.marginTop = "14px";
      box.innerHTML = `
        <div class="fx-card">
          <h2>Haladera Directa por Charada</h2>
          <p class="fx-sub">Cuántas veces, después de salir un número, aparece más tarde el número que le corresponde en la tabla.</p>
          <div class="fx-controls">
            <label>Sorteo
              <select id="hxMode">
                <option value="TODOS">Todos</option>
                <option value="MEDIODIA">Mediodía</option>
                <option value="NOCHE">Noche</option>
              </select>
            </label>
            <label>Ordenar tabla
              <select id="hxSort">
                <option value="num">Por número</option>
                <option value="most">Por coincidencias</option>
              </select>
            </label>
          </div>
        </div>
        <div id="hxBody" class="fx-wrap" style="margin-top:0"></div>`;
      view.appendChild(box);
      $("hxMode").addEventListener("change", renderHaladera);
      $("hxSort").addEventListener("change", renderHaladera);
      $("hxBody").addEventListener("click", e => {
        const tr = e.target.closest("tr[data-f]");
        if (!tr || !hxData) return;
        const next = tr.nextElementSibling;
        if (next && next.classList.contains("mx-detail")) { next.remove(); return; }
        const d = document.createElement("tr");
        d.className = "mx-detail";
        d.innerHTML = `<td colspan="8">${haladeraDetailHtml(hxData.list[Number(tr.dataset.f)])}</td>`;
        tr.after(d);
      });
    } catch (err) {
      console.warn("NUMERA IQ: error al preparar Haladera", err);
      haladeraViewId = null;
    }
  }

  function haladeraDetailHtml(it) {
    const at = x => x ? `${fmtDate(x.date)} · ${slotName(x.time)}` : "—";
    const last = it.pairs.slice(-10).reverse();
    const items = last.map(p => `<li>${fmtDate(p.f.date)} (${slotName(p.f.time)}) → ${fmtDate(p.m.date)} (${slotName(p.m.time)}) · ${p.gap} ${p.gap === 1 ? "sorteo" : "sorteos"}</li>`).join("");
    return `<b>${it.origin} → ${it.target}</b><br>` +
      `Última vez del ${it.origin}: ${at(it.lastO)}<br>` +
      `Última vez del ${it.target}: ${at(it.lastT)}<br>` +
      (it.matches ? `Últimas coincidencias${it.matches > 10 ? " (10 más recientes)" : ""}:<ol>${items}</ol>` : "Todavía no hay coincidencias.");
  }

  async function renderHaladera() {
    const body = $("hxBody");
    if (!body) return;
    try {
      const rows = await getAll();
      const mode = $("hxMode").value, sort = $("hxSort").value;
      const modeLabel = {TODOS: "todos los sorteos", MEDIODIA: "Mediodía", NOCHE: "Noche"}[mode];
      const res = computeHaladeraStats(rows, mode);
      hxData = res;
      if (!res.total) {
        body.innerHTML = `<div class="fx-card">No hay sorteos guardados para ${modeLabel}.</div>`;
        return;
      }
      const top = res.list.filter(x => x.matches > 0)
        .sort((a, b) => b.matches - a.matches || a.origin.localeCompare(b.origin))
        .slice(0, 10);
      const topHtml = top.length
        ? top.map(x => `<div class="mx-top"><b>${x.origin} → ${x.target}</b><span>${x.matches} ${x.matches === 1 ? "coincidencia" : "coincidencias"} · ${fmtPct(x.pct)} · intervalo ${fmtAvg(x.avg)}</span></div>`).join("")
        : "Todavía no hay coincidencias.";
      const sorted = res.list.slice();
      if (sort === "most") sorted.sort((a, b) => b.matches - a.matches || a.origin.localeCompare(b.origin));
      const rowsHtml = sorted.map(x => {
        const last = x.lastPair ? fmtShort(x.lastPair.m.date) : "—";
        const avg = x.avg !== null ? fmtAvg(x.avg) : "—";
        return `<tr data-f="${Number(x.origin)}" class="${x.matches ? "" : "mx-zero"}"><td class="mx-n">${x.origin}</td><td class="mx-n">${x.target}</td><td>${x.countO}</td><td>${x.countT}</td><td>${x.matches}</td><td>${fmtPct(x.pct)}</td><td>${avg}</td><td>${last}</td></tr>`;
      }).join("");
      body.innerHTML = `
        <div class="fx-card">
          <h3>Relaciones con más coincidencias · ${modeLabel}</h3>
          ${topHtml}
        </div>
        <div class="fx-card">
          <h3>Los 100 números y su asociado</h3>
          <div class="fx-scroll">
            <table class="mx-table hx-table">
              <thead><tr><th>Origen</th><th>Asoc.</th><th>Veces orig.</th><th>Veces asoc.</th><th>Coinc.</th><th>%</th><th>Interv.</th><th>Última</th></tr></thead>
              <tbody>${rowsHtml}</tbody>
            </table>
          </div>
          <p class="fx-note">Coinc.: veces que el asociado salió después del origen. %: coincidencias ÷ apariciones del origen × 100. Interv.: promedio de sorteos entre ambos. Última: fecha de la última coincidencia. Toca una fila para ver el historial.</p>
        </div>`;
    } catch (err) {
      body.innerHTML = `<div class="fx-card">No se pudo calcular la Haladera: ${escapeHtml(err.message)}</div>`;
    }
  }

  /* ============================================================
     PATRONES · TABLA ANUAL DE PICK 3 · MOTOR CENTRAL DE REFERENCIAS
     Solo LEE los registros (get / getAll). No escribe ni borra nada en IndexedDB.
     Reutiliza fijoOf, computeFijoStats, computeMirrorStats, computeHaladeraStats,
     mirrorOf y HALADERA_TABLE sin modificarlos.
     ============================================================ */

  /*REFERENCE-PURE-START*/
  const isLeapYear = y => (y % 4 === 0 && y % 100 !== 0) || y % 400 === 0;
  const daysInMonth = (y, m) => [31, isLeapYear(y) ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31][m - 1];
  const isoOf = (y, m, d) => `${y}-${String(m).padStart(2, "0")}-${String(d).padStart(2, "0")}`;

  function parseISODate(s) {
    const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(s ?? ""));
    if (!m) return null;
    const y = Number(m[1]), mo = Number(m[2]), d = Number(m[3]);
    if (mo < 1 || mo > 12 || d < 1 || d > daysInMonth(y, mo)) return null;
    return {y, m: mo, d};
  }

  function previousDay(p) {
    if (p.d > 1) return {y: p.y, m: p.m, d: p.d - 1};
    if (p.m > 1) return {y: p.y, m: p.m - 1, d: daysInMonth(p.y, p.m - 1)};
    return {y: p.y - 1, m: 12, d: 31};
  }

  // ÚNICO lugar donde se calculan las fechas de referencia. Devuelve la fecha y el horario
  // del sorteo histórico que hay que consultar (no consulta la base de datos).
  function computeReference(dateStr, time) {
    const p = parseISODate(dateStr);
    if (!p) return {ok: false, error: "La fecha no es válida."};
    if (time !== "MEDIODIA" && time !== "NOCHE") return {ok: false, error: "El horario no es válido."};

    // NOCHE → MEDIODÍA del día inmediatamente anterior (sin excepciones de marzo).
    // Día 1 de cualquier mes: NOCHE del día 1 del mes anterior (en enero, el 1 de diciembre del año anterior).
    if (time === "NOCHE") {
      if (p.d === 1) {
        const y = p.m === 1 ? p.y - 1 : p.y;
        const m = p.m === 1 ? 12 : p.m - 1;
        return {ok: true, date: isoOf(y, m, 1), time: "NOCHE", rule: "PRIMER_DIA"};
      }
      const r = previousDay(p);
      return {ok: true, date: isoOf(r.y, r.m, r.d), time: "MEDIODIA", rule: "NOCHE"};
    }

    // MEDIODÍA → NOCHE del día anterior, pero del mes anterior.
    // Excepción especial de marzo (solo Mediodía):
    if (p.m === 3 && p.d === 30) {
      const r = isLeapYear(p.y) ? {y: p.y, m: 2, d: 29} : {y: p.y, m: 1, d: 29};
      return {ok: true, date: isoOf(r.y, r.m, r.d), time: "NOCHE", rule: "MARZO"};
    }
    if (p.m === 3 && p.d === 31) {
      return {ok: true, date: isoOf(p.y, 1, 30), time: "NOCHE", rule: "MARZO"};
    }
    // Día 1 de cualquier mes: la referencia es el día 1 del mes anterior
    // (en enero, el 1 de diciembre del año anterior).
    if (p.d === 1) {
      const y = p.m === 1 ? p.y - 1 : p.y;
      const m = p.m === 1 ? 12 : p.m - 1;
      return {ok: true, date: isoOf(y, m, 1), time: "MEDIODIA", rule: "PRIMER_DIA"};
    }
    const prev = previousDay(p);
    const ty = prev.m === 1 ? prev.y - 1 : prev.y;
    const tm = prev.m === 1 ? 12 : prev.m - 1;
    if (prev.d <= daysInMonth(ty, tm)) {
      return {ok: true, date: isoOf(ty, tm, prev.d), time: "NOCHE", rule: "GENERAL"};
    }
    return {ok: false, error: "No se pudo calcular la fecha de referencia."};
  }

  // Descompone el resultado completo 000*0000 conservándolo SIEMPRE como texto.
  function splitResult(full) {
    const m = /^(\d{3})\*(\d{4})$/.exec(String(full ?? ""));
    if (!m) return null;
    const pick3 = m[1], co = m[2];
    return {
      full: `${pick3}*${co}`,
      pick3,
      centena: pick3.slice(0, 1),
      fijo: pick3.slice(1),
      corridos: co,
      corrido1: co.slice(0, 2),
      corrido2: co.slice(2)
    };
  }

  // Resultado escrito a mano: acepta 098*7456 o 0987456 y lo devuelve como texto 000*0000.
  function parseManualResult(text) {
    const t = String(text ?? "").trim().replace(/\s+/g, "");
    const m = /^(\d{3})\*(\d{4})$/.exec(t) || /^(\d{3})(\d{4})$/.exec(t);
    return m ? `${m[1]}*${m[2]}` : null;
  }

  // Los dos corridos como un solo número de cuatro dígitos → tres pares contiguos y su viraje
  // (el viraje invierte los dos dígitos: 56 → 65). Ej.: 5678 → 56, 67, 78.
  function corridoPairs(corridos) {
    const c = String(corridos);
    return [0, 1, 2].map(i => {
      const pair = c.slice(i, i + 2);
      return {index: i + 1, pair, viraje: pair.charAt(1) + pair.charAt(0)};
    });
  }

  function drawSequence(rows, mode) {
    return rows
      .filter(r => mode === "TODOS" || r.time === mode)
      .filter(r => fijoOf(r) !== null)
      .sort((a, b) => a.date.localeCompare(b.date) || (SLOT_ORDER[a.time] - SLOT_ORDER[b.time]))
      .map((r, i) => ({pos: i + 1, fijo: fijoOf(r), date: r.date, time: r.time}));
  }

  function fijoProfile(rows, fijo) {
    const out = {};
    ["TODOS", "MEDIODIA", "NOCHE"].forEach(mode => {
      const res = computeFijoStats(rows, mode);
      const s = res.stats[Number(fijo)];
      const seq = drawSequence(rows, mode);
      const occ = seq.filter(x => x.fijo === fijo);
      const gaps = occ.slice(1).map((x, i) => x.pos - occ[i].pos);
      out[mode] = {
        total: res.total,
        count: s.count,
        pct: res.total ? s.count / res.total * 100 : null,
        avg: s.avg,
        minGap: gaps.length ? Math.min(...gaps) : null,
        maxGap: gaps.length ? Math.max(...gaps) : null,
        rank: 1 + res.stats.filter(x => x.count > s.count).length,
        tied: res.stats.filter(x => x.count === s.count).length,
        last: s.count ? {date: s.lastDate, time: s.lastTime} : null,
        recent: occ.slice(-5).reverse()
      };
    });
    return out;
  }

  // Perfil de un número (par o viraje) buscado como fijo en el histórico de la base elegida.
  function numberProfile(num, fstats, seq, refRec) {
    const s = fstats.stats[Number(num)];
    const occ = seq.filter(x => x.fijo === num);
    const refSlot = SLOT_ORDER[refRec.time];
    const before = seq.filter(x => x.date < refRec.date || (x.date === refRec.date && SLOT_ORDER[x.time] <= refSlot)).length;
    const later = occ.filter(x => x.pos > before);
    return {
      num,
      count: s.count,
      avg: s.avg,
      last: s.count ? {date: s.lastDate, time: s.lastTime} : null,
      laterCount: later.length,
      firstLater: later.length ? {date: later[0].date, time: later[0].time, gap: later[0].pos - before} : null
    };
  }

  // Cuenta hechos estrictamente posteriores al registro de referencia.
  // La comparación usa fecha + horario, nunca índices de una lista filtrada.
  function isAfterReference(row, record) {
    return row.date > record.date ||
      (row.date === record.date && SLOT_ORDER[row.time] > SLOT_ORDER[record.time]);
  }

  function summarizeLater(items, totalLater) {
    const first = items.length ? items[0] : null;
    const last = items.length ? items[items.length - 1] : null;
    return {
      count: items.length,
      total: totalLater,
      pct: totalLater ? items.length / totalLater * 100 : null,
      first: first ? {date:first.date,time:first.time,gap:first.pos} : null,
      last: last ? {date:last.date,time:last.time} : null,
      recent: items.slice(-10).reverse()
    };
  }

  // Emparejamiento cronológico uno a uno. La propia referencia inicia la búsqueda
  // y cada aparición destino se utiliza como máximo una vez.
  function laterAssociation(seq, record, origin, target) {
    const after = seq.filter(x => isAfterReference(x, record));
    const origins = [{date:record.date,time:record.time,fijo:origin}, ...after.filter(x => x.fijo === origin)];
    const targets = after.filter(x => x.fijo === target);
    const pairs = [];
    let j = 0;
    for (const o of origins) {
      while (j < targets.length && !isAfterReference(targets[j], o)) j++;
      if (j >= targets.length) break;
      const m = targets[j];
      const gap = after.filter(x => isAfterReference(x, o) && !isAfterReference(x, m)).length + 1;
      pairs.push({f:o,m,gap});
      j++;
    }
    return {targetCount:targets.length, matches:pairs.length, pairs, firstTarget:targets[0] || null, lastTarget:targets[targets.length-1] || null};
  }

  function computeAfterReference(rows, record, mode, parts, fijo) {
    const seq = drawSequence(rows, mode);
    const later = seq.filter(x => isAfterReference(x, record)).map((x,i) => ({...x,pos:i+1}));
    const fixedOccurrences = n => later.filter(x => x.fijo === n);
    const fixed = summarizeLater(fixedOccurrences(fijo), later.length);
    const mirrorNumber = mirrorOf(fijo);
    const mirror = laterAssociation(seq, record, fijo, mirrorNumber);
    const charadaNumber = haladeraOf(fijo);
    const charada = laterAssociation(seq, record, fijo, charadaNumber);
    const rowByKey = new Map(rows.map(r => [keyOf(r.date,r.time), r]));
    const componentOccurrences = (kind, value) => {
      const matches = later.filter(x => {
        const row = rowByKey.get(keyOf(x.date,x.time));
        if (!row) return false;
        const sp = splitResult(row.full);
        return sp && sp[kind] === value;
      });
      return summarizeLater(matches, later.length);
    };
    return {
      totalLater: later.length,
      fixed,
      mirror: {number:mirrorNumber,...mirror},
      charada: {number:charadaNumber,...charada},
      centena: componentOccurrences("centena", parts.centena),
      corrido1: componentOccurrences("corrido1", parts.corrido1),
      corrido2: componentOccurrences("corrido2", parts.corrido2)
    };
  }

  // Análisis integrado. Recibe el registro de referencia ya encontrado; conserva
  // intactos los cálculos históricos y agrega un bloque independiente de hechos posteriores.
  function computeAnnualAnalysis(rows, record, mode) {
    const parts = splitResult(record.full);
    const fijo = fijoOf(record);
    const fstats = computeFijoStats(rows, mode);
    const seq = drawSequence(rows, mode);
    return {
      mode,
      parts,
      fijo,
      profile: fijoProfile(rows, fijo),
      mirror: computeMirrorStats(rows, mode).list[Number(fijo)],
      hal: computeHaladeraStats(rows, mode).list[Number(fijo)],
      afterReference: computeAfterReference(rows, record, mode, parts, fijo),
      pairs: corridoPairs(parts.corridos).map(p => ({
        ...p,
        pairProfile: numberProfile(p.pair, fstats, seq, record),
        virajeProfile: numberProfile(p.viraje, fstats, seq, record)
      }))
    };
  }
  /*REFERENCE-PURE-END*/

  // Lectura exacta por clave "fecha|HORARIO". Solo lectura.
  function getDrawRecord(date, time) {
    return new Promise((resolve, reject) => {
      const r = txStore("draws").get(keyOf(date, time));
      r.onsuccess = () => {
        const x = r.result;
        resolve(x && x.date === date && x.time === time ? x : null);
      };
      r.onerror = () => reject(r.error);
    });
  }

  // Motor central: calcula la referencia, consulta IndexedDB y devuelve el registro o su ausencia.
  async function getReferenceDraw(date, time) {
    const requested = {date, time};
    const calc = computeReference(date, time);
    if (!calc.ok) return {status: "INVALID", error: calc.error, requested};
    const reference = {date: calc.date, time: calc.time};
    const record = await getDrawRecord(calc.date, calc.time);
    if (!record) return {status: "MISSING", requested, reference, record: null};
    const parts = splitResult(record.full);
    if (!parts) return {status: "CORRUPT", requested, reference, record};
    return {status: "FOUND", requested, reference, found: {date: record.date, time: record.time}, record, parts};
  }

  function injectAnnualStyles() {
    if ($("anStyles")) return;
    const st = document.createElement("style");
    st.id = "anStyles";
    st.textContent = `
      .fx-controls input[type=date]{width:100%;padding:10px;border-radius:12px;border:1px solid rgba(255,255,255,.2);background:rgba(0,0,0,.25);color:inherit;font-size:16px;color-scheme:dark;min-height:44px}
      .an-tag{display:inline-block;font-size:9px;letter-spacing:.8px;font-weight:900;padding:3px 8px;border-radius:999px;margin-bottom:8px}
      .an-t-hist{color:#4bd6a0;background:rgba(75,214,160,.12);border:1px solid rgba(75,214,160,.35)}
      .an-t-stat{color:#49c9e8;background:rgba(73,201,232,.12);border:1px solid rgba(73,201,232,.35)}
      .an-t-rel{color:#8fb0ff;background:rgba(71,124,255,.14);border:1px solid rgba(71,124,255,.4)}
      .an-t-exp{color:#ffc46b;background:rgba(255,196,107,.12);border:1px solid rgba(255,196,107,.4)}
      .an-big{font-size:28px;font-weight:900;letter-spacing:3px;color:var(--cyan);font-variant-numeric:tabular-nums;margin:2px 0 12px}
      .an-warn{border-color:rgba(255,139,139,.55)!important;background:rgba(255,139,139,.08)!important}
      .an-warn b{color:var(--danger)}
      .an-ol{margin:8px 0 0;padding-left:18px;font-size:12px;line-height:1.6}
      .an-line{display:flex;justify-content:space-between;gap:10px;padding:8px 0;border-bottom:1px solid rgba(158,176,206,.12);font-size:13px}
      .an-line:last-child{border:0}
      .an-line span{color:#9eb0ce}
      .an-line b{text-align:right;font-variant-numeric:tabular-nums}
      .an-table small{display:block;opacity:.7;font-size:10px}
      .an-sum{margin:0;padding-left:18px;font-size:13px;line-height:1.65}
      .an-manual{display:block;font-size:12px;margin:12px 0}
      .an-manual input{display:block;width:100%;margin-top:7px;padding:12px;border-radius:12px;border:1px solid rgba(255,255,255,.25);background:rgba(0,0,0,.25);color:inherit;font-size:16px;letter-spacing:2px}
    `;
    document.head.appendChild(st);
  }


  // Módulo 1: transiciones entre fijos. Solo lectura; no modifica IndexedDB.
  function setupTransitions() {
    try {
      const btn = [...document.querySelectorAll(".nav-item")].find(b => /patron|pattern/i.test((b.textContent || "") + " " + (b.dataset.view || "")));
      const view = btn ? $(btn.dataset.view) : null;
      if (!view) { console.warn("NUMERA IQ: no se encontró la sección Patrones para transiciones."); return; }
      transitionsViewId = btn.dataset.view;
      const box = document.createElement("div");
      box.id = "transitionsBox";
      box.className = "fx-wrap";
      box.innerHTML = `
        <div class="fx-card">
          <h2>Transiciones entre fijos</h2>
          <p class="fx-sub">Muestra qué fijo aparece en el siguiente sorteo después de cada fijo de origen. Se conserva el orden cronológico y se cuentan únicamente los dos últimos dígitos del Pick 3.</p>
          <div class="fx-controls">
            <label>Secuencia
              <select id="trMode">
                <option value="TODOS">Todos · Mediodía → Noche</option>
                <option value="MEDIODIA">Solo Mediodía · siguiente Mediodía</option>
                <option value="NOCHE">Solo Noche · siguiente Noche</option>
              </select>
            </label>
            <label>Fijo de origen
              <select id="trOrigin">${Array.from({length:100},(_,i)=>`<option value="${String(i).padStart(2,"0")}">${String(i).padStart(2,"0")}</option>`).join("")}</select>
            </label>
          </div>
          <div id="trSummary" class="fx-kpis"></div>
        </div>
        <div id="trBody" class="fx-wrap" style="margin-top:0"></div>`;
      view.appendChild(box);
      $("trMode").addEventListener("change", renderTransitions);
      $("trOrigin").addEventListener("change", renderTransitions);
    } catch (err) {
      console.warn("NUMERA IQ: error al preparar transiciones", err);
      transitionsViewId = null;
    }
  }

  async function renderTransitions() {
    const body = $("trBody");
    if (!body) return;
    try {
      const rows = await getAll();
      const mode = $("trMode").value;
      const origin = $("trOrigin").value;
      const ordered = rows
        .filter(r => r && /^\d{4}-\d{2}-\d{2}$/.test(String(r.date)) && /^\d{3}$/.test(String(r.pick3)))
        .filter(r => mode === "TODOS" || r.time === mode)
        .sort((a,b) => a.date.localeCompare(b.date) ||
          ((a.time === "MEDIODIA" ? 0 : 1) - (b.time === "MEDIODIA" ? 0 : 1)));
      const transitions = [];
      for (let i=0; i<ordered.length-1; i++) {
        const a=ordered[i], b=ordered[i+1];
        const from=String(a.pick3).slice(1,3).padStart(2,"0");
        const to=String(b.pick3).slice(1,3).padStart(2,"0");
        transitions.push({from,to,fromRecord:a,toRecord:b});
      }
      const selected = transitions.filter(x=>x.from===origin);
      const counts = new Map();
      selected.forEach(x=>{
        const item=counts.get(x.to)||{to:x.to,count:0,last:null};
        item.count++;
        if(!item.last || x.toRecord.date > item.last.date ||
          (x.toRecord.date===item.last.date && x.toRecord.time==="NOCHE")) item.last=x.toRecord;
        counts.set(x.to,item);
      });
      const ranked=[...counts.values()].sort((a,b)=>b.count-a.count || a.to.localeCompare(b.to));
      const total=selected.length;
      const unique=ranked.length;
      const latest=selected.length ? selected[selected.length-1].fromRecord : null;
      const originMirror=mirrorOf(origin);
      const mirrorHits=selected.filter(x=>x.to===originMirror).length;
      const mirrorPct=total ? mirrorHits/total*100 : 0;
      const summary=$("trSummary");
      summary.innerHTML=`
        <div class="fx-kpi"><small>Transiciones desde ${origin}</small><b>${total.toLocaleString("es")}</b></div>
        <div class="fx-kpi"><small>Destinos diferentes</small><b>${unique}</b></div>
        <div class="fx-kpi"><small>Espejo directo de ${origin} (${originMirror})</small><b>${mirrorHits} · ${mirrorPct.toLocaleString("es",{minimumFractionDigits:1,maximumFractionDigits:1})}%</b></div>
        <div class="fx-kpi"><small>Última aparición del origen</small><b>${latest ? `${latest.date} · ${latest.time==="MEDIODIA"?"Mediodía":"Noche"}` : "—"}</b></div>`;
      if (!ordered.length) {
        body.innerHTML='<div class="fx-card">No hay registros válidos para esta selección.</div>';
        return;
      }
      if (!total) {
        body.innerHTML=`<div class="fx-card">El fijo ${origin} no tiene transiciones disponibles en esta secuencia.</div>`;
        return;
      }
      body.innerHTML=`
        <div class="fx-card">
          <h3>Destinos después del fijo ${origin}</h3>
          <p class="fx-sub">Porcentaje = apariciones de cada destino ÷ total de transiciones observadas desde ${origin}. El último destino corresponde al sorteo siguiente. La columna “Espejo” muestra el espejo de cada destino; se resalta cuando el destino es el espejo directo del origen (${originMirror}).</p>
          <div class="fx-scroll">
            <table class="mx-table an-table">
              <thead><tr><th>Fijo siguiente</th><th>Espejo</th><th>Veces</th><th>%</th><th>Última vez como destino</th></tr></thead>
              <tbody>${ranked.map(x=>`<tr${x.to===originMirror?' style="background:rgba(73,201,232,.12)"':''}><td><b>${x.to}</b>${x.to===originMirror?' ★':''}</td><td>${mirrorOf(x.to)}</td><td>${x.count}</td><td>${(x.count/total*100).toLocaleString("es",{minimumFractionDigits:1,maximumFractionDigits:1})}%</td><td>${x.last.date} · ${x.last.time==="MEDIODIA"?"Mediodía":"Noche"}</td></tr>`).join("")}</tbody>
            </table>
          </div>
          <p class="fx-note">Espejo directo: ${origin} → ${originMirror}. Se cuentan únicamente las veces en que el sorteo inmediatamente siguiente tuvo exactamente ese fijo. Base: ${mode==="TODOS"?"todos los sorteos, ordenados Mediodía antes de Noche":mode==="MEDIODIA"?"solo Mediodía":"solo Noche"}. Se excluye el último sorteo de la secuencia porque no tiene un sorteo posterior disponible. Los porcentajes describen el histórico y no predicen el siguiente resultado.</p>
        </div>`;
    } catch(err) {
      body.innerHTML=`<div class="fx-card an-warn"><b>No se pudo calcular las transiciones.</b><p class="fx-note">${escapeHtml(err.message)}</p></div>`;
    }
  }

  // Módulo 2: detector de secuencias repetidas de fijos. Solo lectura.
  function setupSequences() {
    try {
      const btn = [...document.querySelectorAll(".nav-item")].find(b => /patron|pattern/i.test((b.textContent || "") + " " + (b.dataset.view || "")));
      const view = btn ? $(btn.dataset.view) : null;
      if (!view) { console.warn("NUMERA IQ: no se encontró la sección Patrones para secuencias."); return; }
      sequencesViewId = btn.dataset.view;
      const box = document.createElement("div");
      box.id = "sequencesBox";
      box.className = "fx-wrap";
      box.innerHTML = `
        <div class="fx-card">
          <h2>Detector de secuencias repetidas</h2>
          <p class="fx-sub">Busca grupos de fijos que ya aparecieron en el mismo orden y muestra qué fijo salió inmediatamente después. Solo utiliza los dos últimos dígitos del Pick 3.</p>
          <div class="fx-controls">
            <label>Longitud de la secuencia
              <select id="sqLength"><option value="2">2 fijos</option><option value="3" selected>3 fijos</option><option value="4">4 fijos</option><option value="5">5 fijos</option></select>
            </label>
            <label>Orden de sorteos
              <select id="sqMode"><option value="TODOS">Todos · Mediodía → Noche</option><option value="MEDIODIA">Solo Mediodía</option><option value="NOCHE">Solo Noche</option></select>
            </label>
          </div>
          <div id="sqSummary" class="fx-kpis"></div>
        </div>
        <div id="sqBody" class="fx-wrap" style="margin-top:0"></div>`;
      view.appendChild(box);
      $("sqLength").addEventListener("change", renderSequences);
      $("sqMode").addEventListener("change", renderSequences);
    } catch (err) {
      console.warn("NUMERA IQ: error al preparar detector de secuencias", err);
      sequencesViewId = null;
    }
  }

  async function renderSequences() {
    const body = $("sqBody");
    if (!body) return;
    try {
      const mode = $("sqMode").value;
      const length = Number($("sqLength").value);
      const rows = (await getAll())
        .filter(r => r && /^\d{4}-\d{2}-\d{2}$/.test(String(r.date)) && fijoOf(r) !== null)
        .filter(r => mode === "TODOS" || r.time === mode)
        .sort((a,b) => a.date.localeCompare(b.date) || ((SLOT_ORDER[a.time] ?? 9) - (SLOT_ORDER[b.time] ?? 9)))
        .map(r => ({fijo:fijoOf(r),date:r.date,time:r.time}));
      const groups = new Map();
      for (let i=0; i + length < rows.length; i++) {
        const seqRows = rows.slice(i, i + length);
        const next = rows[i + length];
        const key = seqRows.map(x=>x.fijo).join(" · ");
        if (!groups.has(key)) groups.set(key, {key,count:0,continuations:new Map(),last:null});
        const group = groups.get(key);
        group.count++;
        const cont = group.continuations.get(next.fijo) || {fijo:next.fijo,count:0,last:null};
        cont.count++;
        cont.last = next;
        group.continuations.set(next.fijo,cont);
        group.last = {date:seqRows[seqRows.length-1].date,time:seqRows[seqRows.length-1].time,next};
      }
      const repeated = [...groups.values()].filter(g=>g.count>=2)
        .sort((a,b)=>b.count-a.count || a.key.localeCompare(b.key));
      const totalWindows = Math.max(0,rows.length-length);
      const summary = $("sqSummary");
      summary.innerHTML = `
        <div class="fx-kpi"><small>Sorteos analizados</small><b>${rows.length.toLocaleString("es")}</b></div>
        <div class="fx-kpi"><small>Secuencias posibles</small><b>${totalWindows.toLocaleString("es")}</b></div>
        <div class="fx-kpi"><small>Secuencias repetidas</small><b>${repeated.length.toLocaleString("es")}</b></div>
        <div class="fx-kpi"><small>Longitud analizada</small><b>${length} fijos</b></div>`;
      if (rows.length <= length) {
        body.innerHTML='<div class="fx-card">No hay suficientes sorteos para formar una secuencia de esta longitud.</div>';
        return;
      }
      if (!repeated.length) {
        body.innerHTML='<div class="fx-card">No se encontraron secuencias repetidas (mínimo 2 apariciones) con estos filtros.</div>';
        return;
      }
      body.innerHTML = repeated.slice(0,30).map(g=>{
        const continuations=[...g.continuations.values()].sort((a,b)=>b.count-a.count || a.fijo.localeCompare(b.fijo));
        const top=continuations[0];
        return `<div class="fx-card">
          <h3>Secuencia: ${g.key}</h3>
          <div class="an-line"><span>Apariciones de la secuencia</span><b>${g.count}</b></div>
          <div class="an-line"><span>Continuación más frecuente</span><b>${top.fijo} · ${top.count} veces (${(top.count/g.count*100).toLocaleString("es",{minimumFractionDigits:1,maximumFractionDigits:1})}%)</b></div>
          <div class="an-line"><span>Última secuencia observada</span><b>${g.last.date} · ${g.last.time==="MEDIODIA"?"Mediodía":"Noche"}</b></div>
          <div class="fx-scroll"><table class="mx-table an-table"><thead><tr><th>Fijo siguiente</th><th>Espejo</th><th>Veces</th><th>% de continuaciones</th><th>Última vez</th></tr></thead><tbody>${continuations.map(c=>`<tr><td><b>${c.fijo}</b></td><td>${mirrorOf(c.fijo)}</td><td>${c.count}</td><td>${(c.count/g.count*100).toLocaleString("es",{minimumFractionDigits:1,maximumFractionDigits:1})}%</td><td>${c.last.date} · ${c.last.time==="MEDIODIA"?"Mediodía":"Noche"}</td></tr>`).join("")}</tbody></table></div>
        </div>`;
      }).join("") + `<div class="fx-card"><p class="fx-note">Se muestran hasta 30 secuencias con al menos 2 apariciones. Cada secuencia se cuenta en orden cronológico y su continuación es el sorteo inmediatamente posterior al último fijo del grupo. Los porcentajes describen únicamente el histórico; no representan probabilidades garantizadas ni predicciones.</p></div>`;
    } catch(err) {
      body.innerHTML=`<div class="fx-card an-warn"><b>No se pudo calcular las secuencias.</b><p class="fx-note">${escapeHtml(err.message)}</p></div>`;
    }
  }

  function setupAnnualTable() {
    try {
      const btn = [...document.querySelectorAll(".nav-item")].find(b => /patron|pattern/i.test((b.textContent || "") + " " + (b.dataset.view || "")));
      const view = btn ? $(btn.dataset.view) : null;
      if (!view) { console.warn("NUMERA IQ: no se encontró la sección Patrones."); return; }
      injectStatsStyles();
      injectAnnualStyles();
      const box = document.createElement("div");
      box.id = "annualBox";
      box.className = "fx-wrap";
      box.innerHTML = `
        <div class="fx-card">
          <h2>Tabla anual de Pick 3</h2>
          <p class="fx-sub">Elige la fecha y el sorteo que quieres analizar. NUMERA IQ busca automáticamente el sorteo histórico de referencia y lo conecta con las estadísticas, espejos, Haladera por Charada y patrones.</p>
          <div class="fx-controls">
            <label>Fecha que desea analizar
              <input id="anDate" type="date">
            </label>
            <label>Sorteo
              <select id="anTime">
                <option value="MEDIODIA">Mediodía</option>
                <option value="NOCHE">Noche</option>
              </select>
            </label>
            <label style="grid-column:1/-1">Base para espejos, Charada y pares
              <select id="anBase">
                <option value="TODOS">Todos los sorteos</option>
                <option value="MEDIODIA">Solo Mediodía</option>
                <option value="NOCHE">Solo Noche</option>
              </select>
            </label>
            <button id="anGo" class="primary" type="button" style="grid-column:1/-1">Consultar</button>
          </div>
        </div>
        <div id="anBody" class="fx-wrap" style="margin-top:0"></div>`;
      const head = view.querySelector(".section-head");
      if (head) head.after(box); else view.prepend(box);
      const d = new Date();
      $("anDate").value = isoOf(d.getFullYear(), d.getMonth() + 1, d.getDate());
      $("anGo").addEventListener("click", () => {
        annualLast = {date: $("anDate").value, time: $("anTime").value, base: $("anBase").value};
        renderAnnual();
      });
      $("anBody").addEventListener("click", e => {
        if (e.target.id !== "anManualGo" || !annualLast) return;
        const full = parseManualResult($("anManual").value);
        if (!full) { $("anManualMsg").textContent = "Escribe el resultado con 7 dígitos: 098*7456 o 0987456."; return; }
        annualLast.manualFull = full;
        renderAnnual();
      });
      annualReady = true;
    } catch (err) {
      console.warn("NUMERA IQ: error al preparar la Tabla anual", err);
      annualReady = false;
    }
  }

  async function renderAnnual() {
    const body = $("anBody");
    if (!body || !annualLast) return;
    try {
      const {date, time, base} = annualLast;
      let ref = await getReferenceDraw(date, time);
      let manual = false;
      if (ref.status === "MISSING" && annualLast.manualFull) {
        // Resultado introducido por el usuario: solo se usa en este análisis, NO se guarda.
        const mp = splitResult(annualLast.manualFull);
        ref = {...ref, status: "FOUND", found: null, parts: mp,
          record: {date: ref.reference.date, time: ref.reference.time, full: mp.full, pick3: mp.pick3, source: "manual-temporal"}};
        manual = true;
      }
      const at = x => x ? `${fmtDate(x.date)} · ${slotName(x.time)}` : "—";
      const intro = `
        <div class="fx-card">
          <span class="an-tag ${manual ? "an-t-exp" : "an-t-hist"}">${manual ? "RESULTADO INTRODUCIDO MANUALMENTE — NO VERIFICADO EN LA BASE HISTÓRICA" : "DATO HISTÓRICO COMPROBADO"}</span>
          <div class="an-line"><span>Sorteo solicitado</span><b>${ref.requested.date ? at(ref.requested) : "—"}</b></div>
          ${ref.reference ? `<div class="an-line"><span>Referencia calculada</span><b>${at(ref.reference)}</b></div>` : ""}
          ${ref.status === "FOUND" ? (manual
            ? `<div class="an-line"><span>Registro</span><b>Introducido manualmente</b></div>`
            : `<div class="an-line"><span>Registro encontrado</span><b>${at(ref.found)}</b></div>`) : ""}
          ${manual ? `<p class="fx-note">Este resultado no está guardado en el histórico y solo se usa en este análisis. Las estadísticas cuentan únicamente los sorteos guardados. Para conservarlo, regístralo en la sección Registro.</p>` : ""}
        </div>`;
      if (ref.status === "INVALID") {
        body.innerHTML = `<div class="fx-card an-warn"><b>No se pudo consultar.</b><p class="fx-note">${escapeHtml(ref.error)} Revisa la fecha y el horario.</p></div>`;
        return;
      }
      if (ref.status === "MISSING") {
        body.innerHTML = intro + `<div class="fx-card an-warn"><b>Sorteo de referencia no disponible.</b><p class="fx-note">No hay ningún registro guardado para ${at(ref.reference)}. No se sustituyó por otro día y no se ejecutó ningún análisis. Introduce ese resultado manualmente para continuar; solo se usará en este análisis y no se guardará en el histórico.</p>
          <label class="an-manual">Resultado de ${at(ref.reference)}
            <input id="anManual" type="text" inputmode="numeric" maxlength="8" placeholder="098*7456" autocomplete="off">
          </label>
          <button id="anManualGo" class="primary" type="button">Usar este resultado</button>
          <p id="anManualMsg" class="message error"></p></div>`;
        return;
      }
      if (ref.status === "CORRUPT") {
        body.innerHTML = intro + `<div class="fx-card an-warn"><b>El registro de referencia no tiene el formato 000*0000.</b><p class="fx-note">No se ejecutó ningún análisis.</p></div>`;
        return;
      }

      const rows = await getAll();
      const a = computeAnnualAnalysis(rows, ref.record, base);
      const p = a.parts;
      const baseLabel = {TODOS: "todos los sorteos", MEDIODIA: "solo Mediodía", NOCHE: "solo Noche"}[base];
      const tag = {
        hist: '<span class="an-tag an-t-hist">DATO HISTÓRICO COMPROBADO</span>',
        stat: '<span class="an-tag an-t-stat">ESTADÍSTICA CALCULADA</span>',
        rel: '<span class="an-tag an-t-rel">RELACIÓN ENCONTRADA</span>',
        exp: '<span class="an-tag an-t-exp">INDICADOR EXPERIMENTAL</span>'
      };
      const pctTxt = v => v === null ? "—" : fmtPct(v);
      const avgTxt = v => v === null ? "—" : fmtAvg(v);
      const sorteos = n => `${n} ${n === 1 ? "sorteo" : "sorteos"}`;

      // 1 + 2 · Resultado de referencia y su descomposición
      const cResult = `
        <div class="fx-card">
          ${tag.hist}
          <h3>Resultado de referencia</h3>
          <div class="an-big">${escapeHtml(p.full)}</div>
          <div class="fx-kpis">
            <div class="fx-kpi"><small>Pick 3</small><b>${escapeHtml(p.pick3)}</b></div>
            <div class="fx-kpi"><small>Centena</small><b>${escapeHtml(p.centena)}</b></div>
            <div class="fx-kpi"><small>Fijo</small><b>${escapeHtml(p.fijo)}</b></div>
            <div class="fx-kpi"><small>Corridos</small><b>${escapeHtml(p.corridos)}</b></div>
            <div class="fx-kpi"><small>Primer corrido</small><b>${escapeHtml(p.corrido1)}</b></div>
            <div class="fx-kpi"><small>Segundo corrido</small><b>${escapeHtml(p.corrido2)}</b></div>
          </div>
        </div>`;

      // 3 + 4 · Estadísticas y frecuencias del fijo de referencia
      const pr = a.profile;
      const freqRow = (label, x) => `<tr>
        <td><b>${label}</b></td>
        <td>${x.count}<small>${pctTxt(x.pct)}</small></td>
        <td>${x.rank}${x.tied > 1 ? "*" : ""}</td>
        <td>${x.last ? fmtShort(x.last.date) + "<small>" + slotName(x.last.time) + "</small>" : "—"}</td>
        <td>${avgTxt(x.avg)}${x.minGap !== null ? `<small>mín ${x.minGap} · máx ${x.maxGap}</small>` : ""}</td>
      </tr>`;
      const recent = pr.TODOS.recent.length
        ? `<ol class="an-ol">${pr.TODOS.recent.map(x => `<li>${at(x)}</li>`).join("")}</ol>`
        : "<p class=\"fx-note\">Sin apariciones.</p>";
      const cFreq = `
        <div class="fx-card">
          ${tag.stat}
          <h3>Fijo ${escapeHtml(a.fijo)} · frecuencias históricas</h3>
          <div class="fx-scroll">
            <table class="mx-table an-table">
              <thead><tr><th>Horario</th><th>Veces</th><th>Pos. de 100</th><th>Última</th><th>Interv.</th></tr></thead>
              <tbody>${freqRow("General", pr.TODOS)}${freqRow("Mediodía", pr.MEDIODIA)}${freqRow("Noche", pr.NOCHE)}</tbody>
            </table>
          </div>
          <p class="fx-note">Pos.: lugar del fijo entre los 100 según sus veces (1 = el más frecuente). * indica empate con otros fijos. Interv.: promedio y extremos de sorteos entre apariciones.</p>
          <h3 style="margin-top:12px">Últimas apariciones (general)</h3>
          ${recent}
        </div>`;

      // 5 · Espejos
      const mi = a.mirror;
      const pairList = (list, left, right) => list.length
        ? `<ol class="an-ol">${list.slice(-5).reverse().map(x => `<li>${at(x.f)} → ${at(x.m)} · ${sorteos(x.gap)}</li>`).join("")}</ol>`
        : "<p class=\"fx-note\">Todavía no hay coincidencias.</p>";
      const cMirror = `
        <div class="fx-card">
          ${tag.rel}
          <h3>Espejo · ${escapeHtml(mi.fijo)} → ${escapeHtml(mi.mirror)}</h3>
          <p class="fx-sub">Base: ${baseLabel}. Espejos: 0↔5 · 1↔6 · 2↔7 · 3↔8 · 4↔9.</p>
          <div class="fx-kpis">
            <div class="fx-kpi"><small>Veces del fijo</small><b>${mi.countF}</b></div>
            <div class="fx-kpi"><small>Veces del espejo</small><b>${mi.countM}</b></div>
            <div class="fx-kpi"><small>Coincidencias</small><b>${mi.matches}</b></div>
            <div class="fx-kpi"><small>Intervalo medio</small><b>${avgTxt(mi.avg)}</b></div>
            <div class="fx-kpi fx-wide"><small>Última vez</small><b>Fijo ${escapeHtml(mi.fijo)}: ${at(mi.lastF)}<br>Espejo ${escapeHtml(mi.mirror)}: ${at(mi.lastM)}</b></div>
          </div>
          <h3 style="margin-top:12px">Últimas coincidencias</h3>
          ${pairList(mi.pairs)}
        </div>`;

      // 6 · Haladera Directa por Charada
      const hl = a.hal;
      const cHal = `
        <div class="fx-card">
          ${tag.rel}
          <h3>Haladera por Charada · ${escapeHtml(hl.origin)} → ${escapeHtml(hl.target)}</h3>
          <p class="fx-sub">Base: ${baseLabel}. Usa la tabla de correspondencias ya cargada en la aplicación.</p>
          <div class="fx-kpis">
            <div class="fx-kpi"><small>Número de origen</small><b>${escapeHtml(hl.origin)}</b></div>
            <div class="fx-kpi"><small>Número asociado</small><b>${escapeHtml(hl.target)}</b></div>
            <div class="fx-kpi"><small>Veces del origen</small><b>${hl.countO}</b></div>
            <div class="fx-kpi"><small>Veces del asociado</small><b>${hl.countT}</b></div>
            <div class="fx-kpi"><small>Coincidencias</small><b>${hl.matches}</b></div>
            <div class="fx-kpi"><small>% · intervalo medio</small><b>${pctTxt(hl.pct)} · ${avgTxt(hl.avg)}</b></div>
            <div class="fx-kpi fx-wide"><small>Última vez</small><b>Origen ${escapeHtml(hl.origin)}: ${at(hl.lastO)}<br>Asociado ${escapeHtml(hl.target)}: ${at(hl.lastT)}</b></div>
          </div>
          <h3 style="margin-top:12px">Últimas coincidencias</h3>
          ${pairList(hl.pairs)}
        </div>`;

      // 7 · Hechos posteriores al sorteo de referencia (separados del histórico general)
      const ar = a.afterReference;
      const laterLine = (label, x) => `<tr><td><b>${label}</b></td><td>${x.count}</td><td>${pctTxt(x.pct)}</td><td>${x.first ? at(x.first) + `<small>a ${sorteos(x.first.gap)} posteriores</small>` : "No ha salido"}</td><td>${x.last ? at(x.last) : "—"}</td></tr>`;
      const assocLine = (label, x) => `<tr><td><b>${label}</b></td><td>${x.targetCount}</td><td>${x.matches}</td><td>${x.firstTarget ? at(x.firstTarget) : "No ha salido"}</td><td>${x.lastTarget ? at(x.lastTarget) : "—"}</td></tr>`;
      const cAfter = `
        <div class="fx-card">
          ${tag.stat}
          <h3>Después del sorteo de referencia</h3>
          <p class="fx-sub">Se examinan exclusivamente los ${ar.totalLater.toLocaleString("es")} sorteos posteriores a ${at(ref.record)} dentro de la base seleccionada (${baseLabel}). El propio sorteo de referencia y los anteriores quedan excluidos.</p>
          <div class="fx-scroll">
            <table class="mx-table an-table">
              <thead><tr><th>Componente</th><th>Apariciones</th><th>% de sorteos posteriores</th><th>Primera aparición</th><th>Última aparición</th></tr></thead>
              <tbody>
                ${laterLine("Fijo " + a.fijo, ar.fixed)}
                ${laterLine("Centena " + p.centena, ar.centena)}
                ${laterLine("Primer corrido " + p.corrido1, ar.corrido1)}
                ${laterLine("Segundo corrido " + p.corrido2, ar.corrido2)}
              </tbody>
            </table>
          </div>
          <h3 style="margin-top:14px">Relaciones posteriores · emparejamiento uno a uno</h3>
          <div class="fx-scroll">
            <table class="mx-table an-table">
              <thead><tr><th>Relación</th><th>Destino después</th><th>Pares</th><th>Primero</th><th>Último</th></tr></thead>
              <tbody>
                ${assocLine("Espejo " + a.fijo + " → " + ar.mirror.number, ar.mirror)}
                ${assocLine("Charada " + a.fijo + " → " + ar.charada.number, ar.charada)}
              </tbody>
            </table>
          </div>
          <p class="fx-note">El porcentaje de componentes usa como denominador los sorteos posteriores incluidos en la base seleccionada. En espejo y Charada, “Pares” aplica el emparejamiento cronológico uno a uno; cada aparición destino se utiliza como máximo una vez. Son descripciones del histórico, no predicciones.</p>
        </div>`;

      // 8 · Patrones: corridos como número de cuatro dígitos → tres pares y sus virajes
      const numRow = (label, np) => `<tr>
        <td><b>${label}</b></td>
        <td>${np.count}</td>
        <td>${np.last ? fmtShort(np.last.date) + "<small>" + slotName(np.last.time) + "</small>" : "—"}</td>
        <td>${avgTxt(np.avg)}</td>
        <td>${np.firstLater ? fmtShort(np.firstLater.date) + "<small>" + slotName(np.firstLater.time) + " · a " + sorteos(np.firstLater.gap) + "</small>" : "No ha salido"}${np.laterCount ? `<small>${np.laterCount} ${np.laterCount === 1 ? "vez" : "veces"} después</small>` : ""}</td>
      </tr>`;
      const pairRows = a.pairs.map(x =>
        numRow(`Par ${x.index} · ${escapeHtml(x.pair)}`, x.pairProfile) +
        numRow(`Viraje · ${escapeHtml(x.viraje)}${x.viraje === x.pair ? " (igual)" : ""}`, x.virajeProfile)
      ).join("");
      const cPatterns = `
        <div class="fx-card">
          ${tag.exp}
          <h3>Corridos ${escapeHtml(p.corridos)} · pares y virajes</h3>
          <p class="fx-sub">Los dos corridos se leen como un solo número de cuatro dígitos: sus tres pares contiguos y el viraje de cada uno (dígitos invertidos) se buscan como fijos en el histórico. Base: ${baseLabel}.</p>
          <div class="fx-scroll">
            <table class="mx-table an-table">
              <thead><tr><th>Número</th><th>Veces</th><th>Última</th><th>Interv.</th><th>Después de la referencia</th></tr></thead>
              <tbody>${pairRows}</tbody>
            </table>
          </div>
          <p class="fx-note">Indicador experimental: describe lo ocurrido en el histórico guardado. Después de la referencia: primera vez que ese número salió como fijo tras el sorteo de referencia y a cuántos sorteos.</p>
        </div>`;

      // 9 · Resumen de coincidencias históricas
      const nums = new Map();
      a.pairs.forEach(x => { nums.set(x.pair, x.pairProfile); nums.set(x.viraje, x.virajeProfile); });
      const seen = [...nums.values()].filter(x => x.firstLater);
      const cSummary = `
        <div class="fx-card">
          ${tag.stat}
          <h3>Resumen de coincidencias históricas</h3>
          <ul class="an-sum">
            <li>El fijo ${escapeHtml(a.fijo)} ha salido ${pr.TODOS.count} ${pr.TODOS.count === 1 ? "vez" : "veces"} en ${pr.TODOS.total.toLocaleString("es")} sorteos (${pctTxt(pr.TODOS.pct)}), puesto ${pr.TODOS.rank} de 100.</li>
            <li>Espejo ${escapeHtml(mi.mirror)}: ${mi.matches} ${mi.matches === 1 ? "coincidencia" : "coincidencias"} después de ${mi.countF} ${mi.countF === 1 ? "aparición" : "apariciones"} del ${escapeHtml(mi.fijo)}.</li>
            <li>Charada ${escapeHtml(hl.origin)} → ${escapeHtml(hl.target)}: ${hl.matches} ${hl.matches === 1 ? "coincidencia" : "coincidencias"} (${pctTxt(hl.pct)} de las apariciones del origen).</li>
            <li>Pares y virajes de ${escapeHtml(p.corridos)}: ${seen.length} de ${nums.size} números han salido como fijo después del sorteo de referencia${seen.length ? " (" + seen.map(x => escapeHtml(x.num)).join(", ") + ")" : ""}.</li>
          </ul>
          <div class="notice">Estos resultados describen únicamente lo ocurrido en el histórico guardado. Ninguna coincidencia garantiza ni predice un resultado futuro.</div>
        </div>`;

      body.innerHTML = intro + cResult + cFreq + cMirror + cHal + cAfter + cPatterns + cSummary;
    } catch (err) {
      body.innerHTML = `<div class="fx-card an-warn"><b>No se pudo completar la consulta.</b><p class="fx-note">${escapeHtml(err.message)}</p></div>`;
    }
  }


  // Módulos avanzados NUMERA IQ: ciclos, relaciones, motor combinado y backtesting.
  let advancedPatternsViewId = null, advancedPredictionsViewId = null;
  function orderedFixedRows(rows, mode="TODOS") {
    return rows.filter(r=>r && /^\d{4}-\d{2}-\d{2}$/.test(String(r.date)) && fijoOf(r)!==null)
      .filter(r=>mode==="TODOS" || r.time===mode)
      .sort((a,b)=>a.date.localeCompare(b.date) || ((SLOT_ORDER[a.time]??9)-(SLOT_ORDER[b.time]??9)))
      .map(r=>({fijo:fijoOf(r),date:r.date,time:r.time}));
  }
  function mean(a){return a.length?a.reduce((x,y)=>x+y,0)/a.length:null;}
  function setupAdvancedModules(){
    const pbtn=[...document.querySelectorAll('.nav-item')].find(b=>b.dataset.view==='patterns');
    const prbtn=[...document.querySelectorAll('.nav-item')].find(b=>b.dataset.view==='predictions');
    const pv=pbtn&&$(pbtn.dataset.view), qv=prbtn&&$(prbtn.dataset.view);
    if(pv){advancedPatternsViewId='patterns'; const box=document.createElement('div');box.id='advancedPatternsBox';box.className='fx-wrap';box.innerHTML=`
      <div class="fx-card"><h2>Ciclos y tiempos de retorno</h2><p class="fx-sub">Mide cuántos sorteos transcurren entre apariciones de cada fijo. Los intervalos son descriptivos, no relojes predictivos.</p>
      <div class="fx-controls"><label>Horario<select id="cyMode"><option value="TODOS">Todos</option><option value="MEDIODIA">Mediodía</option><option value="NOCHE">Noche</option></select></label><label>Mostrar<select id="cyLimit"><option>20</option><option>50</option><option>100</option></select></label></div><div id="cySummary" class="fx-kpis"></div><div id="cyTable"></div></div>
      <div class="fx-card"><h2>Relaciones entre fijos</h2><p class="fx-sub">Cuenta qué fijo aparece inmediatamente después de otro, con frecuencia y porcentaje por origen.</p><div class="fx-controls"><label>Fijo de origen<select id="rlOrigin"></select></label><label>Horario<select id="rlMode"><option value="TODOS">Todos</option><option value="MEDIODIA">Mediodía</option><option value="NOCHE">Noche</option></select></label></div><div id="rlSummary" class="fx-kpis"></div><div id="rlTable"></div></div>`;pv.appendChild(box);
      for(let i=0;i<100;i++){const o=document.createElement('option');o.value=String(i).padStart(2,'0');o.textContent=o.value;$('rlOrigin').appendChild(o);} $('cyMode').addEventListener('change',renderCycles);$('cyLimit').addEventListener('change',renderCycles);$('rlMode').addEventListener('change',renderRelations);$('rlOrigin').addEventListener('change',renderRelations);
    }
    if(qv){advancedPredictionsViewId='predictions';const box=document.createElement('div');box.id='advancedPredictionsBox';box.className='fx-wrap';box.innerHTML=`
      <div class="fx-card"><h2>Motor combinado</h2><p class="fx-sub">Combina frecuencia histórica, actividad reciente, transición desde el último fijo y relación espejo. Los componentes se muestran para que el puntaje sea auditable.</p><div class="fx-controls"><label>Horario<select id="mcMode"><option value="TODOS">Todos</option><option value="MEDIODIA">Mediodía</option><option value="NOCHE">Noche</option></select></label><label>Ventana reciente<select id="mcWindow"><option value="30">30 sorteos</option><option value="60" selected>60 sorteos</option><option value="100">100 sorteos</option><option value="200">200 sorteos</option></select></label></div><div id="mcSummary" class="fx-kpis"></div><div id="mcTable"></div></div>
      <div class="fx-card"><h2>Candidatos estadísticos</h2><p class="fx-sub">Orden relativo de los 100 fijos según los componentes históricos seleccionados. El puntaje no representa una probabilidad ni garantiza resultados.</p><div id="fcOutput"></div></div>
      <div class="fx-card"><h2>Pronóstico principal · 5 fijos y 5 palés</h2><p class="fx-sub">Cinco fijos priorizados por el motor combinado y cinco palés completos evaluados con coaparición histórica, actividad reciente y transformaciones documentadas. No son probabilidades garantizadas.</p><div id="forecastOutput"><p class="fx-note">Calculando con el histórico disponible…</p></div></div>
      <div class="fx-card"><h2>Backtesting · evaluación histórica</h2><p class="fx-sub">Simulación cronológica: en cada paso se usa únicamente el pasado disponible para ordenar candidatos y se comprueba si el fijo observado en ese paso estaba entre los primeros 5 o 10.</p><div class="fx-controls"><label>Horario<select id="btMode"><option value="TODOS">Todos</option><option value="MEDIODIA">Mediodía</option><option value="NOCHE">Noche</option></select></label><label>Pruebas máximas<select id="btCount"><option value="50">50</option><option value="100" selected>100</option><option value="250">250</option><option value="500">500</option></select></label></div><div id="btOutput"></div></div>`;qv.appendChild(box);$('mcMode').addEventListener('change',renderCombined);$('mcWindow').addEventListener('change',renderCombined);$('mcWindow').addEventListener('change',renderForecast);$('mcMode').addEventListener('change',renderForecast);$('btMode').addEventListener('change',renderBacktest);$('btCount').addEventListener('change',renderBacktest);}
  }
  function renderCycles(){const box=$('cyTable');if(!box)return;getAll().then(all=>{const rows=orderedFixedRows(all,$('cyMode').value),map=new Map();for(let n=0;n<100;n++)map.set(String(n).padStart(2,'0'),[]);rows.forEach((r,i)=>map.get(r.fijo).push(i));const data=[...map].map(([f,idx])=>{const gaps=idx.slice(1).map((x,i)=>x-idx[i]);return {f,count:idx.length,last:idx.length?rows[idx.at(-1)]:null,avg:mean(gaps),min:gaps.length?Math.min(...gaps):null,max:gaps.length?Math.max(...gaps):null,current:idx.length?rows.length-1-idx.at(-1):null};}).sort((a,b)=>(b.count-a.count)||a.f.localeCompare(b.f));$('cySummary').innerHTML=`<div class="fx-kpi"><small>Sorteos analizados</small><b>${rows.length}</b></div><div class="fx-kpi"><small>Fijos con 2+ apariciones</small><b>${data.filter(x=>x.count>1).length}</b></div><div class="fx-kpi"><small>Fijos sin aparición</small><b>${data.filter(x=>!x.count).length}</b></div>`;const limit=Number($('cyLimit').value);box.innerHTML=`<div class="fx-scroll"><table class="mx-table an-table"><thead><tr><th>Fijo</th><th>Veces</th><th>Intervalo medio</th><th>Mín–máx</th><th>Sorteos desde última</th><th>Última</th></tr></thead><tbody>${data.slice(0,limit).map(x=>`<tr><td><b>${x.f}</b></td><td>${x.count}</td><td>${x.avg===null?'—':x.avg.toFixed(1)}</td><td>${x.min===null?'—':x.min+'–'+x.max}</td><td>${x.current===null?'—':x.current}</td><td>${x.last?x.last.date+' · '+(x.last.time==='MEDIODIA'?'Mediodía':'Noche'):'—'}</td></tr>`).join('')}</tbody></table></div>`;});}
  function renderRelations(){const box=$('rlTable');if(!box)return;getAll().then(all=>{const mode=$('rlMode').value,origin=$('rlOrigin').value,rows=orderedFixedRows(all,mode),counts=new Map();let total=0;for(let i=0;i<rows.length-1;i++)if(rows[i].fijo===origin){total++;const n=rows[i+1].fijo;counts.set(n,(counts.get(n)||0)+1);}const list=[...counts].sort((a,b)=>b[1]-a[1]||a[0].localeCompare(b[0]));$('rlSummary').innerHTML=`<div class="fx-kpi"><small>Transiciones desde ${origin}</small><b>${total}</b></div><div class="fx-kpi"><small>Destinos distintos</small><b>${list.length}</b></div><div class="fx-kpi"><small>Espejo del origen</small><b>${mirrorOf(origin)}</b></div>`;box.innerHTML=total?`<div class="fx-scroll"><table class="mx-table an-table"><thead><tr><th>Destino</th><th>Espejo</th><th>Veces</th><th>%</th></tr></thead><tbody>${list.map(([n,c])=>`<tr><td><b>${n}</b></td><td>${mirrorOf(n)}</td><td>${c}</td><td>${(c/total*100).toFixed(1)}%</td></tr>`).join('')}</tbody></table></div>`:'<p class="fx-note">No hay transiciones suficientes para este origen.</p>';});}
  function combinedScores(rows,windowSize){const n=rows.length;if(!n)return[];const recent=rows.slice(-windowSize),last=rows[n-1].fijo,counts=Array(100).fill(0),recentCounts=Array(100).fill(0),trans=Array(100).fill(0);rows.forEach(r=>counts[Number(r.fijo)]++);recent.forEach(r=>recentCounts[Number(r.fijo)]++);for(let i=0;i<n-1;i++)if(rows[i].fijo===last)trans[Number(rows[i+1].fijo)]++;const maxC=Math.max(1,...counts),maxR=Math.max(1,...recentCounts),maxT=Math.max(1,...trans);return Array.from({length:100},(_,i)=>{const f=String(i).padStart(2,'0'),mirror=Number(mirrorOf(f)),freq=counts[i]/maxC,recentScore=recentCounts[i]/maxR,transition=trans[i]/maxT,mirrorScore=counts[mirror]/maxC,score=100*(.4*freq+.3*recentScore+.2*transition+.1*mirrorScore);return{f,count:counts[i],recent:recentCounts[i],after:trans[i],mirror:mirrorOf(f),score};}).sort((a,b)=>b.score-a.score||a.f.localeCompare(b.f));}
  function renderCombined(){const box=$('mcTable');if(!box)return;getAll().then(all=>{const rows=orderedFixedRows(all,$('mcMode').value),w=Number($('mcWindow').value),scores=combinedScores(rows,w);$('mcSummary').innerHTML=`<div class="fx-kpi"><small>Sorteos analizados</small><b>${rows.length}</b></div><div class="fx-kpi"><small>Último fijo observado</small><b>${rows.at(-1)?.fijo||'—'}</b></div><div class="fx-kpi"><small>Ventana reciente</small><b>${Math.min(w,rows.length)} sorteos</b></div>`;const table=`<div class="fx-scroll"><table class="mx-table an-table"><thead><tr><th>Pos.</th><th>Fijo</th><th>Puntaje</th><th>Histórico</th><th>Reciente</th><th>Tras último</th><th>Espejo</th></tr></thead><tbody>${scores.slice(0,20).map((x,i)=>`<tr><td>${i+1}</td><td><b>${x.f}</b></td><td>${x.score.toFixed(1)}</td><td>${x.count}</td><td>${x.recent}</td><td>${x.after}</td><td>${x.mirror}</td></tr>`).join('')}</tbody></table></div>`;box.innerHTML=table;$('fcOutput').innerHTML=rows.length>1?`<p><b>Candidatos principales:</b> ${scores.slice(0,10).map(x=>x.f).join(' · ')}</p><p class="fx-note">Puntaje relativo (0–100), no probabilidad. Ponderaciones: frecuencia 40%, ventana reciente 30%, transición desde el último fijo 20%, frecuencia del espejo 10%. Base: ${rows.length} sorteos. No se incorpora información futura.</p>`:'<p class="fx-note">Se necesitan al menos dos sorteos válidos.</p>';});}
  // Pronóstico auditable: exactamente cinco fijos y cinco palés.
  // El histórico se consulta en modo lectura; no se modifica IndexedDB.
  function pairKey(a,b){return [String(a),String(b)].sort().join(' × ');}
  function factorPairs(fijo,factor){
    const value=(Number(fijo)*factor).toFixed(4).replace(/^0\./,'');
    const digits=value.replace(/\D/g,'').padEnd(6,'0').slice(0,6);
    return [digits.slice(0,2),digits.slice(2,4),digits.slice(4,6)];
  }
  function buildPaleRanking(rawRows, fixedRank){
    const counts=new Map(), recent=new Map(), lastSeen=new Map(), n=rawRows.length;
    rawRows.forEach((r,i)=>{const p=splitResult(r.full);if(!p)return;const pairs=[[p.fijo,p.corrido1],[p.fijo,p.corrido2],[p.corrido1,p.corrido2]];pairs.forEach(([a,b])=>{const k=pairKey(a,b);counts.set(k,(counts.get(k)||0)+1);if(i>=Math.max(0,n-100))recent.set(k,(recent.get(k)||0)+1);lastSeen.set(k,i);});});
    const maxC=Math.max(1,...counts.values()),maxR=Math.max(1,...recent.values());
    const candidates=new Map();
    for(const [k,c] of counts){const r=recent.get(k)||0,score=100*(.65*c/maxC+.35*r/maxR);candidates.set(k,{key:k,count:c,recent:r,score,source:'Coaparición real en el histórico',last:lastSeen.get(k)});}
    const latest=rawRows.at(-1), lp=latest&&splitResult(latest.full);
    if(lp){
      // Multiplicaciones acordadas: se muestran como derivaciones matemáticas, no como observaciones históricas.
      [[.6852,'×0.6852'],[.4775,'×0.4775']].forEach(([factor,label])=>factorPairs(lp.fijo,factor).forEach(pair=>{
        const k=pairKey(lp.fijo,pair),prev=candidates.get(k);candidates.set(k,{key:k,count:prev?.count||0,recent:prev?.recent||0,score:Math.max(prev?.score||0,35),source:`Derivado del fijo ${lp.fijo} ${label} → ${pair}`,last:prev?.last??-1});
      }));
      // También se incluyen los pares completos del último resultado como candidatos con evidencia directa.
      [[lp.fijo,lp.corrido1],[lp.fijo,lp.corrido2],[lp.corrido1,lp.corrido2]].forEach(([a,b])=>{const k=pairKey(a,b),prev=candidates.get(k);if(prev)prev.score+=8;else candidates.set(k,{key:k,count:1,recent:1,score:25,source:'Pale del último resultado completo',last:n-1});});
    }
    return [...candidates.values()].sort((a,b)=>b.score-a.score||b.count-a.count||a.key.localeCompare(b.key));
  }
  async function renderForecast(){
    const box=$('forecastOutput');if(!box)return;
    try{
      const all=await getAll(), mode=$('mcMode')?.value||'TODOS', w=Number($('mcWindow')?.value||60);
      const rows=orderedFixedRows(all,mode), raw=all.filter(r=>r&&r.full&&/^\d{4}-\d{2}-\d{2}$/.test(String(r.date))).filter(r=>mode==='TODOS'||r.time===mode).sort((a,b)=>a.date.localeCompare(b.date)||((SLOT_ORDER[a.time]??9)-(SLOT_ORDER[b.time]??9)));
      if(rows.length<30||raw.length<30){box.innerHTML='<p class="fx-note">Se necesitan al menos 30 sorteos válidos para emitir un pronóstico estadístico.</p>';return;}
      const ranked=combinedScores(rows,w), top5=ranked.slice(0,5), pales=buildPaleRanking(raw,ranked).slice(0,5), last=raw.at(-1), lp=splitResult(last.full);
      box.innerHTML=`<div class="fx-kpis"><div class="fx-kpi"><small>Histórico utilizado</small><b>${raw.length.toLocaleString('es')} sorteos</b></div><div class="fx-kpi"><small>Último resultado</small><b>${escapeHtml(last.full)}</b></div><div class="fx-kpi"><small>Fecha y horario</small><b>${escapeHtml(last.date)} · ${last.time==='MEDIODIA'?'Mediodía':'Noche'}</b></div></div>
      <h3>Los 5 fijos</h3><div class="fx-scroll"><table class="mx-table an-table"><thead><tr><th>Rango</th><th>Fijo</th><th>Puntaje</th><th>Histórico</th><th>Últimos ${Math.min(w,rows.length)}</th><th>Espejo</th><th>Evidencia</th></tr></thead><tbody>${top5.map((x,i)=>`<tr><td>${i+1}</td><td><b>${x.f}</b></td><td>${x.score.toFixed(1)}/100</td><td>${x.count}</td><td>${x.recent}</td><td>${x.mirror}</td><td>Frecuencia 40%, actividad reciente 30%, transiciones 20%, espejo 10%.</td></tr>`).join('')}</tbody></table></div>
      <h3>Los 5 palés</h3><div class="fx-scroll"><table class="mx-table an-table"><thead><tr><th>Rango</th><th>Palé completo</th><th>Puntaje</th><th>Apariciones</th><th>Recientes</th><th>Procedencia</th></tr></thead><tbody>${pales.map((x,i)=>`<tr><td>${i+1}</td><td><b>${escapeHtml(x.key)}</b></td><td>${x.score.toFixed(1)}/100</td><td>${x.count}</td><td>${x.recent}</td><td>${escapeHtml(x.source)}</td></tr>`).join('')}</tbody></table></div>
      <p class="fx-note">Referencia de cálculo: último resultado completo ${escapeHtml(lp.full)}; fijo ${lp.fijo}; corridos ${lp.corrido1} y ${lp.corrido2}. Los palés históricos se cuentan como combinaciones no ordenadas entre fijo y ambos corridos, y entre los dos corridos. Los factores ×0.6852 y ×0.4775 generan candidatos derivados del fijo; se identifican como tales y no se confunden con apariciones históricas. Puntajes relativos, no probabilidades. La lotería es aleatoria.</p>`;
    }catch(err){box.innerHTML=`<p class="fx-note">No se pudo generar el pronóstico: ${escapeHtml(err.message)}</p>`;}
  }
  function renderBacktest(){const box=$('btOutput');if(!box)return;getAll().then(all=>{const rows=orderedFixedRows(all,$('btMode').value),max=Number($('btCount').value),start=Math.max(30,rows.length-max),tests=[];for(let i=start;i<rows.length;i++){const train=rows.slice(0,i),actual=rows[i].fijo,rank=combinedScores(train,60),top5=rank.slice(0,5).some(x=>x.f===actual),top10=rank.slice(0,10).some(x=>x.f===actual);tests.push({actual,top5,top10});}const hits5=tests.filter(x=>x.top5).length,hits10=tests.filter(x=>x.top10).length;box.innerHTML=tests.length?`<div class="fx-kpis"><div class="fx-kpi"><small>Pruebas realizadas</small><b>${tests.length}</b></div><div class="fx-kpi"><small>Acierto Top 5</small><b>${hits5} · ${(hits5/tests.length*100).toFixed(1)}%</b></div><div class="fx-kpi"><small>Acierto Top 10</small><b>${hits10} · ${(hits10/tests.length*100).toFixed(1)}%</b></div><div class="fx-kpi"><small>Sin acierto Top 10</small><b>${tests.length-hits10}</b></div></div><p class="fx-note">Cada prueba ordena los 100 fijos usando solo los sorteos anteriores al resultado evaluado. El puntaje y las ponderaciones son experimentales. El porcentaje observado no garantiza que el rendimiento futuro sea igual; compárese con una referencia aleatoria (5% Top 5 y 10% Top 10).</p>`:`<p class="fx-note">No hay suficientes sorteos para realizar una evaluación retrospectiva.</p>`;});}

  (async()=>{try{db=await openDB();setToday();setupFijosStats();setupMirrors();setupHaladera();setupAnnualTable();setupTransitions();setupSequences();setupAdvancedModules();await refresh();}catch(e){alert("No se pudo iniciar la base local: "+e.message);}})();
})();
