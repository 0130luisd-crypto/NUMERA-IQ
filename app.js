(() => {
  "use strict";
  const DB_NAME = "NUMERA_IQ_DB";
  const DB_VERSION = 1;
  let db;
  let pendingImport = [];
  let statsViewId = null;
  let patternsViewId = null;
  let haladeraViewId = null;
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

  (async()=>{try{db=await openDB();setToday();setupFijosStats();setupMirrors();setupHaladera();await refresh();}catch(e){alert("No se pudo iniciar la base local: "+e.message);}})();
})();
