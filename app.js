
/* Tool Launch Mobile Workbook - generated from uploaded workbook */
const S = window.WORKBOOK_SCHEMA;
const STORE_KEY = 'toolLaunchMobileData:' + S.version;
const STATUS = ['', 'OK', 'NOK', 'NA', 'NP'];
const SAMPLES = ['T1','T2','T3','T4'];
const stages = ['T1','T2','T3','T4','T5','T6','PPAP'];
// Easy KPI toggle: set this to false to remove the OK-vs-NOK KPI from the management/customer report.
const REPORT_INCLUDE_OK_NOK_KPI = true;
const sections = [
  {id:'info', title:'Launch Info', type:'info'},
  {id:'checklist', title:'Tool Checklist', type:'checklist'},
  {id:'material', title:'Material Record', type:'material'},
  {id:'machine', title:'Machine Calibration', type:'machine'},
  {id:'checkring', title:'Check Ring', type:'checkring'},
  {id:'hrloss', title:'HR Pressure Loss', type:'hrloss'},
  {id:'cavity', title:'Cavity Balance', type:'cavity'},
  {id:'pack', title:'Pack Pressure', type:'pack'},
  {id:'gate', title:'Gate Seal', type:'gate'},
  {id:'color', title:'Color Change', type:'color'},
  {id:'tolerance', title:'Tolerance Study', type:'tolerance'},
  {id:'barrel', title:'Barrel Capacity', type:'barrel'},
  {id:'weight', title:'Weight Study', type:'weight'},
  {id:'netgross', title:'Net/Gross Weight', type:'netgross'},
  {id:'attachments', title:'Images / Docs', type:'attachments'}
];

let current = 'info';
let deferredInstallPrompt = null;
let data = loadData();

function defaultData(){
  const checklist = {};
  S.checklist.forEach((cat, ci)=> cat.items.forEach((item, ii)=> { checklist[`${ci}_${ii}`] = {T1:'',T2:'',T3:'',T4:'',extra:'',notes:''}; }));
  return {
    info:{name:'',date:'',sp:'',tool:'',machine:'',resin:'',materialType:'',materialNumber:'',homeMachine:'',partDescription:'',processType:''},
    checklist,
    material:S.materialRows.map(r=>({process:r.process,material:r.material,mona:'',T1:'',T2:'',T3:'',T4:'',T5:'',T6:'',PPAP:''})),
    machine:{pressureSensors:Array.from({length:4},(_,i)=>({sensor:`Sensor #${i+1}`,T1:'',T2:'',T3:'',T4:''})),melt:{low:'',high:'',target:{T1:'',T2:'',T3:'',T4:''},actual:{T1:'',T2:'',T3:'',T4:''}},inj:{shotSize:'',transferPosition:'',rows:[1,2,3,4].map(n=>({sample:`T${n}`,fillSpeed:'',actualFillTime:'',avgMachineSpeed:'',expectedFillTime:'',pctDifference:''}))}},
    checkring:{dynamic:Array.from({length:10},(_,i)=>({shot:i+1,weight:''})),worn:Array.from({length:10},(_,i)=>({shot:i+1,weight:''})),notes:''},
    hrloss:{injectionSpeed:'',pressureLimit:'',hrInlet:'',nozzleTip:'',openNozzle:'',allDrops:'',drops:Array.from({length:12},(_,i)=>({drop:i+1,pressure:''})),notes:''},
    cavity:{fast:{speed:'',time:'',weights:['','','','']},medium:{speed:'',time:'',weights:['','','','']},slow:{speed:'',time:'',weights:['','','','']},naReason:''},
    pack:{packHoldTime:'',clampForce:'',pressureLimit:'',weightInput:'',lowestGood:'',highestGood:'',rows:Array.from({length:10},()=>({pressure:'',dial:'',fill:'',appearance:'',weight:''})),notes:''},
    gate:{packPressure:'',sealedAt:'',requiresSeal:'Yes',rows:Array.from({length:10},(_,i)=>({part:i+1,holdTime:'',w1:'',w2:'',w3:''})),notes:''},
    color:{nozzleTip:'',inletBushing:'',inletRadius:'',materialType:'',scrap:'',drops:Array.from({length:12},(_,i)=>({drop:i+1,lbs:''})),notes:'',photos:[]},
    tolerance:{matNumber:'',lotNumber:'',certViscosity:'',dataSheetViscosity:'',variables:['Cycle Time','Fill Speed (velocity) #1','Fill Speed (velocity) #2','Transfer Position','Pack Pressure'].map((name,i)=>({name,lowBase:'',lowTol:['-3','-5','-5','2','-0.1'][i],lowActual:'',highBase:'',highTol:['3','5','5','-2','0.1'][i],highActual:''})),visualLow:Array.from({length:5},(_,i)=>({part:i+1,result:''})),visualHigh:Array.from({length:5},(_,i)=>({part:i+1,result:''})),notes:''},
    barrel:{machineBarrelVolume:'',totalShotVolume:'',machineRef:'',notes:''},
    weight:{parts:Array.from({length:8},(_,i)=>({part:i+1,partNumber:'',weights:Array(30).fill(''),runnerWeight:'',calccardNet:'',crRequired:'',crNumber:''}))},
    netgross:{colorChange:'No',parts:Array.from({length:6},(_,i)=>({part:i+1,machineGroup:'',barrelVolume:'',partWeight:'',runnerWeight:'',batchSize:''}))},
    attachments:{endFillPhotos:[],setupPhotos:[],waterPhotos:[],thermalPhotos:[],thermalChecks:{partA:false,partB:false,toolA:false,toolB:false},notes:''}
  };
}
function loadData(){ try { return merge(defaultData(), JSON.parse(localStorage.getItem(STORE_KEY)||'{}')); } catch { return defaultData(); } }
function merge(base, incoming){
  if(Array.isArray(base)) return Array.isArray(incoming) ? incoming.map((v,i)=> merge(base[i] ?? {}, v)) : base;
  if(base && typeof base==='object'){
    const out={...base};
    Object.keys(incoming||{}).forEach(k=> out[k]=merge(base[k], incoming[k]));
    return out;
  }
  return incoming ?? base;
}
function save(){ localStorage.setItem(STORE_KEY, JSON.stringify(data)); updateStatus(); }
function pathGet(path){ return path.split('.').reduce((o,k)=> o?.[k], data); }
function pathSet(path, value){
  const keys=path.split('.'); let o=data;
  for(let i=0;i<keys.length-1;i++) o=o[keys[i]];
  o[keys.at(-1)]=value; save();
}
const app = document.getElementById('app');

function escapeHtml(x){ return String(x??'').replace(/[&<>"]/g, c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c])); }
function safeId(s){ return String(s).replace(/[^a-zA-Z0-9_]/g,'_'); }
function num(v){ const n=parseFloat(v); return Number.isFinite(n)?n:null; }
function fmt(v,d=3){ return (v===null || v===undefined || Number.isNaN(v)) ? '—' : Number(v).toFixed(d).replace(/\.0+$|(?<=\.\d*[1-9])0+$/,''); }
function pct(v){ return v==null ? '—' : (v*100).toFixed(2)+'%'; }
function pctSigned(v){ return v==null ? '—' : (v*100).toFixed(2)+'%'; }
function calcInjectionRow(row){
  const shot=num(data.machine?.inj?.shotSize), transfer=num(data.machine?.inj?.transferPosition);
  const travel=(shot!=null && transfer!=null) ? shot-transfer : null;
  const fillSpeed=num(row?.fillSpeed), actual=num(row?.actualFillTime);
  const avgMachineSpeed=(travel!=null && actual && actual!==0) ? travel/actual : null;
  const expectedFillTime=(travel!=null && fillSpeed && fillSpeed!==0) ? travel/fillSpeed : null;
  const pctDifference=(expectedFillTime && actual!=null) ? (actual-expectedFillTime)/expectedFillTime : null;
  return {travel,avgMachineSpeed,expectedFillTime,pctDifference};
}
function calcInjectionAveragePct(){
  const vals=(data.machine?.inj?.rows||[]).map(r=>calcInjectionRow(r).pctDifference).filter(v=>v!=null && Number.isFinite(v));
  return vals.length ? vals.reduce((a,b)=>a+b,0)/vals.length : null;
}
function checklistExtraMeta(item){
  const txt=String(item||'');
  if(/Ejectors pull.*reasonable pressure/i.test(txt)) return {label:'Pressure',unit:'bar'};
  if(/Inlet diameter/i.test(txt)) return {label:'Inlet diameter',unit:'mm'};
  return null;
}
function checklistDisplayText(item){
  return String(item||'')
    .replace(/Pressure\s*=\s*_+/gi,'Pressure')
    .replace(/Inlet diameter\s*=\s*_+/gi,'Inlet diameter')
    .replace(/hand fittings\/pad sanding/gi,'hand fitting/pad sanding');
}
function checklistExtraReportValue(item, value){
  const meta=checklistExtraMeta(item);
  if(!meta) return '<span class="dash">—</span>';
  const v=String(value??'').trim();
  return v ? `${escapeHtml(v)} ${escapeHtml(meta.unit)}` : '<span class="dash">—</span>';
}
function avg(arr){ const ns=arr.map(num).filter(n=>n!==null); return ns.length ? ns.reduce((a,b)=>a+b,0)/ns.length : null; }
function max(arr){ const ns=arr.map(num).filter(n=>n!==null); return ns.length ? Math.max(...ns) : null; }
function min(arr){ const ns=arr.map(num).filter(n=>n!==null); return ns.length ? Math.min(...ns) : null; }
function field(path,label,type='text',opts={}){
  const value = pathGet(path) ?? '';
  const unit = opts.unit ? `<span class="unit"> ${escapeHtml(opts.unit)}</span>` : '';
  if(opts.options){ return `<label class="field"><span>${escapeHtml(label)}${unit}</span><select data-path="${path}">${opts.options.map(o=>`<option ${String(value)===String(o)?'selected':''}>${escapeHtml(o)}</option>`).join('')}</select></label>`; }
  if(type==='textarea') return `<label class="field"><span>${escapeHtml(label)}${unit}</span><textarea data-path="${path}">${escapeHtml(value)}</textarea></label>`;
  return `<label class="field"><span>${escapeHtml(label)}${unit}</span><input data-path="${path}" type="${type}" value="${escapeHtml(value)}" ${opts.step?`step="${opts.step}"`:''}></label>`;
}
function tableInput(path,type='text'){ return `<input data-path="${path}" type="${type}" value="${escapeHtml(pathGet(path)??'')}">`; }
function tableSelect(path, opts){ const value=pathGet(path)||''; return `<select data-path="${path}">${opts.map(o=>`<option ${value===o?'selected':''}>${escapeHtml(o)}</option>`).join('')}</select>`; }
function getEntryFields(){
  return Array.from(app.querySelectorAll('input[data-path], select[data-path], textarea[data-path]'))
    .filter(el => !el.disabled && el.type !== 'hidden');
}
function nextEntryPath(el){
  const fields = getEntryFields();
  const i = fields.indexOf(el);
  return (i >= 0 && i < fields.length - 1) ? fields[i + 1].dataset.path : null;
}
function parseChecklistStatusPath(path){
  const m = String(path||'').match(/^checklist\.(\d+_\d+)\.(T[1-4])$/);
  return m ? {key:m[1], stage:m[2]} : null;
}
function nextChecklistTopicPath(el){
  const parsed = parseChecklistStatusPath(el?.dataset?.path);
  if(!parsed) return null;
  const cards = Array.from(app.querySelectorAll('.check-card'));
  const currentCard = el.closest('.check-card');
  const idx = cards.indexOf(currentCard);
  for(let i=idx+1; i<cards.length; i++){
    const next = cards[i].querySelector(`[data-path$=".${parsed.stage}"]`);
    if(next) return next.dataset.path;
  }
  const keys=[];
  S.checklist.forEach((cat,ci)=>cat.items.forEach((item,ii)=>keys.push(`${ci}_${ii}`)));
  const keyIndex = keys.indexOf(parsed.key);
  const nextKey = keyIndex >= 0 ? keys[keyIndex + 1] : null;
  return nextKey ? `checklist.${nextKey}.${parsed.stage}` : null;
}
function nextPathAfterDataEntry(el){
  const parsed = parseChecklistStatusPath(el?.dataset?.path);
  if(parsed){
    if(el.value === 'NOK') return `checklist.${parsed.key}.notes`;
    if(['OK','NA','NP'].includes(el.value)) return nextChecklistTopicPath(el) || nextEntryPath(el);
  }
  return nextEntryPath(el);
}
function capturePosition(target){
  const el = target || document.activeElement;
  return {
    scrollY: window.scrollY,
    path: el?.dataset?.path || '',
    id: el?.id || '',
    selectionStart: (typeof el?.selectionStart === 'number') ? el.selectionStart : null,
    selectionEnd: (typeof el?.selectionEnd === 'number') ? el.selectionEnd : null
  };
}
function focusEntryByPath(path, opts={}){
  if(!path) return false;
  requestAnimationFrame(()=>{
    const target = Array.from(app.querySelectorAll('[data-path]')).find(el => el.dataset.path === path);
    if(!target) return;
    try { target.focus({preventScroll:true}); } catch { try { target.focus(); } catch {} }
    if(typeof target.select === 'function' && target.tagName === 'INPUT'){
      try { target.select(); } catch {}
    }
    if(opts.center !== false){
      target.scrollIntoView({block:'center', behavior: opts.smooth === false ? 'auto' : 'smooth'});
    }
  });
  return true;
}
function restorePosition(pos){
  if(!pos) return;
  requestAnimationFrame(()=>{
    let target = null;
    if(pos.path){
      target = Array.from(app.querySelectorAll('[data-path]')).find(el => el.dataset.path === pos.path);
    }
    if(!target && pos.id) target = document.getElementById(pos.id);
    if(target){
      try { target.focus({preventScroll:true}); } catch { try { target.focus(); } catch {} }
      if(typeof target.setSelectionRange === 'function' && pos.selectionStart !== null){
        try { target.setSelectionRange(pos.selectionStart, pos.selectionEnd ?? pos.selectionStart); } catch {}
      }
    }
    window.scrollTo({top: pos.scrollY, behavior:'auto'});
  });
}
function render(options={}){
  document.body.classList.remove('report-preview-active');
  setReportModeButtons(false);
  const pos = options.preservePosition ? capturePosition(options.target) : null;
  renderNav();
  const sec=sections.find(s=>s.id===current);
  app.innerHTML = renderSection(sec);
  updateStatus();
  if(options.scrollTop) window.scrollTo({top:0,behavior:'smooth'});
  else if(options.focusPath) focusEntryByPath(options.focusPath, {center: options.centerFocus !== false, smooth: options.smoothFocus !== false});
  else if(pos) restorePosition(pos);
}
function renderNav(){
  document.getElementById('sectionNav').innerHTML = sections.map(s=>`<button class="nav-chip ${s.id===current?'active':''}" data-section="${s.id}">${s.title}</button>`).join('');
}
function renderSection(sec){
  switch(sec.type){
    case 'info': return renderInfo();
    case 'checklist': return renderChecklist();
    case 'material': return renderMaterial();
    case 'machine': return renderMachine();
    case 'checkring': return renderCheckRing();
    case 'hrloss': return renderHRLoss();
    case 'cavity': return renderCavity();
    case 'pack': return renderPack();
    case 'gate': return renderGate();
    case 'color': return renderColor();
    case 'tolerance': return renderTolerance();
    case 'barrel': return renderBarrel();
    case 'weight': return renderWeight();
    case 'netgross': return renderNetGross();
    case 'attachments': return renderAttachments();
  }
}
function headerCard(title, body=''){
  return `<div class="card"><h2>${escapeHtml(title)}</h2>${body}</div>`;
}
function renderInfo(){
  return headerCard('SP# / Program Information', `<p class="muted">These fields replace the workbook's auto-fill header. Complete once and the data appears in reports for every study.</p><div class="form-grid">
    ${field('info.name','Name')}${field('info.date','Date','date')}${field('info.sp','SP#')}${field('info.tool','Tool#')}${field('info.machine','Machine #')}${field('info.resin','Resin #')}${field('info.materialType','Material Type','text',{options:['',...S.materialTypes]})}${field('info.materialNumber','Material Number')}${field('info.homeMachine','Home Machine #')}${field('info.partDescription','Part Description')}${field('info.processType','Process Type','text',{options:['','1k molding','2k molding','Insert/GOR molding','Cloth molding','IMC molding','Other']})}
  </div><div class="note">Tip: export a JSON backup before switching phones or clearing browser data.</div>`);
}
function renderChecklist(){
  let html = `<div class="card"><h2>Tool Sampling Checklist</h2><p class="muted">Evaluation key: OK, NOK, NA, or NP. NOK items should be captured in the tool sample report or work order.</p><div class="search"><input id="checkSearch" placeholder="Search checklist items…" value="${escapeHtml(sessionStorage.getItem('checkSearch')||'')}"></div>`;
  const q=(sessionStorage.getItem('checkSearch')||'').toLowerCase();
  S.checklist.forEach((cat,ci)=>{
    const items = cat.items.map((item,ii)=>({item,ii})).filter(x=>!q || (cat.category+' '+x.item).toLowerCase().includes(q));
    if(!items.length) return;
    html += `<div class="section-title">${escapeHtml(cat.category)}</div>`;
    items.forEach(({item,ii})=>{
      const key=`${ci}_${ii}`;
      const extraMeta = checklistExtraMeta(item);
      html += `<div class="check-card"><div class="check-text">${escapeHtml(checklistDisplayText(item))}</div><div class="sample-row">`;
      SAMPLES.forEach(s=>{ html += `<label>${s}<select data-path="checklist.${key}.${s}">${STATUS.map(o=>`<option ${pathGet(`checklist.${key}.${s}`)===o?'selected':''}>${o}</option>`).join('')}</select></label>`; });
      html += `</div>${extraMeta ? `<div class="form-grid checklist-extra">${field(`checklist.${key}.extra`, extraMeta.label, 'number', {unit: extraMeta.unit})}</div>` : ''}${field(`checklist.${key}.notes`,'Notes','textarea')}</div>`;
    });
  });
  return html + `</div>`;
}
function renderMaterial(){
  let html=`<div class="card"><h2>Material Record</h2><p class="muted">Capture material lot numbers for each sample. Leave non-applicable rows blank.</p><div class="table-wrap"><table><thead><tr><th>Process</th><th>Material Type</th><th>MoNA Mat'l #</th>${stages.map(s=>`<th>${s}</th>`).join('')}</tr></thead><tbody>`;
  data.material.forEach((r,i)=>{ html += `<tr><td>${escapeHtml(r.process)}</td><td>${escapeHtml(r.material)}</td><td>${tableInput(`material.${i}.mona`)}</td>${stages.map(s=>`<td>${tableInput(`material.${i}.${s}`)}</td>`).join('')}</tr>`; });
  return html + `</tbody></table></div></div>`;
}
function renderMachine(){
  let html=`<div class="card"><h2>Machine Calibration Test</h2><h3>Cavity Pressure Sensor Test</h3><p class="muted">Kistler test kit target: 8.9 to 9.8 pC for 6157B sensors.</p><div class="table-wrap"><table><thead><tr><th>Sensor</th>${SAMPLES.map(s=>`<th>${s}</th>`).join('')}</tr></thead><tbody>`;
  data.machine.pressureSensors.forEach((r,i)=>{ html += `<tr><td>${r.sensor}</td>${SAMPLES.map(s=>`<td>${tableInput(`machine.pressureSensors.${i}.${s}`,'number')}</td>`).join('')}</tr>`; });
  html += `</tbody></table></div><h3>Melt Temperature Test</h3><div class="form-grid">${field('machine.melt.low','Manufacturer low end','number',{unit:'°C'})}${field('machine.melt.high','Manufacturer high end','number',{unit:'°C'})}</div><div class="table-wrap"><table><thead><tr><th>Measurement</th>${SAMPLES.map(s=>`<th>${s}</th>`).join('')}</tr></thead><tbody><tr><td>Target (°C)</td>${SAMPLES.map(s=>`<td>${tableInput(`machine.melt.target.${s}`,'number')}</td>`).join('')}</tr><tr><td>Actual (°C)</td>${SAMPLES.map(s=>`<td>${tableInput(`machine.melt.actual.${s}`,'number')}</td>`).join('')}</tr></tbody></table></div><h3>Injection Speed Validation</h3><p class="muted">Calculated fields match the workbook logic: travel = shot size − transfer position; average machine speed = travel ÷ actual fill time; expected fill time = travel ÷ fill speed set point; % difference = (actual − expected) ÷ expected.</p><div class="form-grid">${field('machine.inj.shotSize','Shot Size','number',{unit:'mm'})}${field('machine.inj.transferPosition','Transfer Position','number',{unit:'mm'})}</div><div class="metric-grid"><div class="metric"><span class="label">Shot travel</span><strong>${fmt((num(data.machine.inj.shotSize)!=null && num(data.machine.inj.transferPosition)!=null) ? num(data.machine.inj.shotSize)-num(data.machine.inj.transferPosition) : null)} mm</strong></div><div class="metric"><span class="label">Average % Difference</span><strong class="${calcInjectionAveragePct()!=null && Math.abs(calcInjectionAveragePct())<.10?'calc-ok':'calc-bad'}">${pctSigned(calcInjectionAveragePct())}</strong></div><div class="metric"><span class="label">Acceptable Range</span><strong>&lt; 10%</strong></div></div><div class="table-wrap"><table><thead><tr><th>Sample</th><th>Fill Speed Set Point</th><th>Actual Fill Time</th><th>Average Machine Speed</th><th>Expected Fill Time</th><th>% Difference</th></tr></thead><tbody>`;
  data.machine.inj.rows.forEach((r,i)=>{ const c=calcInjectionRow(r); html += `<tr><td>${r.sample}</td><td>${tableInput(`machine.inj.rows.${i}.fillSpeed`,'number')}</td><td>${tableInput(`machine.inj.rows.${i}.actualFillTime`,'number')}</td><td><span class="calc-cell">${fmt(c.avgMachineSpeed)}</span></td><td><span class="calc-cell">${fmt(c.expectedFillTime)}</span></td><td><span class="calc-cell ${c.pctDifference!=null && Math.abs(c.pctDifference)<.10?'calc-ok':'calc-bad'}">${pctSigned(c.pctDifference)}</span></td></tr>`; });
  return html + `</tbody></table></div></div>`;
}
function checkRingStats(arr){ const weights=arr.map(x=>x.weight); const hi=max(weights), lo=min(weights), av=avg(weights); return {hi,lo,av,pct:(hi!=null&&lo!=null&&av)?(hi-lo)/av:null}; }
function renderCheckRingTable(path,label){ const arr=pathGet(path); const st=checkRingStats(arr); return `<h3>${label}</h3><div class="metric-grid"><div class="metric"><span class="label">Heaviest</span><strong>${fmt(st.hi)}</strong></div><div class="metric"><span class="label">Lightest</span><strong>${fmt(st.lo)}</strong></div><div class="metric"><span class="label">% Change</span><strong class="${st.pct!=null&&st.pct<=.03?'calc-ok':'calc-bad'}">${pct(st.pct)}</strong></div></div><div class="table-wrap"><table><thead><tr><th>Shot #</th><th>Shot Weight</th></tr></thead><tbody>${arr.map((r,i)=>`<tr><td>${r.shot}</td><td>${tableInput(`${path}.${i}.weight`,'number')}</td></tr>`).join('')}</tbody></table></div>`; }
function renderCheckRing(){ return `<div class="card"><h2>Check Ring Test</h2><p class="muted">Dynamic repeatability target: percent change within 3%.</p>${renderCheckRingTable('checkring.dynamic','Dynamic Check Ring Repeatability')}${renderCheckRingTable('checkring.worn','Worn Barrel Check Test')}${field('checkring.notes','Notes','textarea')}</div>`; }
function renderHRLoss(){
  const drops=data.hrloss.drops.map(d=>num(d.pressure)).filter(v=>v!==null); const open=num(data.hrloss.openNozzle), all=num(data.hrloss.allDrops); const sys=(open!=null&&all!=null)?all-open:null; const range=drops.length?Math.max(...drops)-Math.min(...drops):null;
  let html=`<div class="card"><h2>Hot Runner Pressure Loss Study</h2><p class="muted">Compare open nozzle purge, all drops open, and each drop. Drop-to-drop pressures should generally be within 50 bar.</p><div class="form-grid">${field('hrloss.injectionSpeed','Injection Speed','number',{unit:'mm/s'})}${field('hrloss.pressureLimit','Injection Pressure Limit','number',{unit:'bar'})}${field('hrloss.hrInlet','Hot Runner Inlet Orifice','number',{unit:'mm'})}${field('hrloss.nozzleTip','Nozzle Tip Orifice','number',{unit:'mm'})}${field('hrloss.openNozzle','Open Nozzle Purge','number',{unit:'bar'})}${field('hrloss.allDrops','All Drops Open','number',{unit:'bar'})}</div><div class="metric-grid"><div class="metric"><span class="label">System pressure loss</span><strong>${fmt(sys)} bar</strong></div><div class="metric"><span class="label">Drop-to-drop range</span><strong class="${range!=null&&range<=50?'calc-ok':'calc-bad'}">${fmt(range)} bar</strong></div></div><div class="table-wrap"><table><thead><tr><th>Drop</th><th>Pressure (bar)</th></tr></thead><tbody>`;
  data.hrloss.drops.forEach((d,i)=> html += `<tr><td>Drop #${d.drop}</td><td>${tableInput(`hrloss.drops.${i}.pressure`,'number')}</td></tr>`);
  return html + `</tbody></table></div>${field('hrloss.notes','Notes','textarea')}</div>`;
}
function cavStats(weights){ const hi=max(weights), lo=min(weights), av=avg(weights); return {hi,lo,av,diff:(hi!=null&&lo!=null)?hi-lo:null,pct:(hi!=null&&lo!=null&&av)?(hi-lo)/av:null}; }
function renderCavity(){
  let html=`<div class="card"><h2>Dynamic Cavity Balance Study</h2><p class="muted">Use on multi-cavity tools with mirrored or copied geometry. Maximum imbalance target: 1%.</p>`;
  ['fast','medium','slow'].forEach(speed=>{ const label=speed[0].toUpperCase()+speed.slice(1); const st=cavStats(data.cavity[speed].weights); html += `<h3>${label} Speed</h3><div class="form-grid">${field(`cavity.${speed}.speed`,`${label} Speed`,'number',{unit:'mm/s'})}${field(`cavity.${speed}.time`,'Fill Time','number',{unit:'sec'})}</div><div class="metric-grid"><div class="metric"><span class="label">Max</span><strong>${fmt(st.hi)}</strong></div><div class="metric"><span class="label">Min</span><strong>${fmt(st.lo)}</strong></div><div class="metric"><span class="label">% Imbalance</span><strong class="${st.pct!=null&&st.pct<=.01?'calc-ok':'calc-bad'}">${pct(st.pct)}</strong></div></div><div class="inline-fields">${[0,1,2,3].map(i=>field(`cavity.${speed}.weights.${i}`,`Cavity #${i+1} weight`,'number',{unit:'g'})).join('')}</div>`; });
  return html + `${field('cavity.naReason','NA / comments','textarea')}</div>`;
}
function renderPack(){
  const low=num(data.pack.lowestGood), high=num(data.pack.highestGood), nominal=(low!=null&&high!=null)?(low+high)/2:null; const lowTol=(low!=null&&nominal)?(low-nominal)/nominal:null; const highTol=(high!=null&&nominal)?(high-nominal)/nominal:null;
  let html=`<div class="card"><h2>Pack Pressure & Weight Study</h2><p class="muted">Determine tonnage, pack pressure, and nominal part weight.</p><div class="form-grid">${field('pack.packHoldTime','Set Pack+Hold Time','number',{unit:'sec'})}${field('pack.clampForce','Clamp Force','number',{unit:'kN'})}${field('pack.pressureLimit','Injection Pressure Limit','number',{unit:'bar'})}${field('pack.weightInput','Part Weight Input','number',{unit:'g'})}${field('pack.lowestGood','Lowest Weight Good Part','number',{unit:'g'})}${field('pack.highestGood','Highest Weight Good Part','number',{unit:'g'})}</div><div class="metric-grid"><div class="metric"><span class="label">Calculated nominal</span><strong>${fmt(nominal)} g</strong></div><div class="metric"><span class="label">Low tolerance</span><strong>${pct(lowTol)}</strong></div><div class="metric"><span class="label">High tolerance</span><strong>${pct(highTol)}</strong></div></div><div class="table-wrap"><table><thead><tr><th>Pressure</th><th>Dial Indicator</th><th>Fill Evaluation</th><th>Appearance</th><th>Part Weight</th></tr></thead><tbody>`;
  data.pack.rows.forEach((r,i)=> html += `<tr><td>${tableInput(`pack.rows.${i}.pressure`,'number')}</td><td>${tableInput(`pack.rows.${i}.dial`,'number')}</td><td>${tableInput(`pack.rows.${i}.fill`)}</td><td>${tableInput(`pack.rows.${i}.appearance`)}</td><td>${tableInput(`pack.rows.${i}.weight`,'number')}</td></tr>`);
  return html + `</tbody></table></div>${field('pack.notes','Notes / action plan','textarea')}</div>`;
}
function renderGate(){
  let html=`<div class="card"><h2>Hold Time / Gate Seal Determination</h2><p class="muted">Target seal time is less than 0.25% change in weight.</p><div class="form-grid">${field('gate.packPressure','Record Pack Pressure Used','number',{unit:'bar'})}${field('gate.sealedAt','Gate seal occurred at','number',{unit:'sec'})}${field('gate.requiresSeal','Does product require gate seal','text',{options:['Yes','No','Unknown']})}</div><div class="table-wrap"><table><thead><tr><th>Part</th><th>Hold Time</th><th>Weight 1</th><th>Weight 2</th><th>Weight 3</th><th>Average</th><th>Difference</th><th>% Change</th></tr></thead><tbody>`;
  let prev=null;
  data.gate.rows.forEach((r,i)=>{ const av=avg([r.w1,r.w2,r.w3]); const diff=(prev!=null&&av!=null)?av-prev:null; const p=(prev!=null&&diff!=null)?diff/prev:null; if(av!=null) prev=av; html += `<tr><td>${r.part}</td><td>${tableInput(`gate.rows.${i}.holdTime`,'number')}</td><td>${tableInput(`gate.rows.${i}.w1`,'number')}</td><td>${tableInput(`gate.rows.${i}.w2`,'number')}</td><td>${tableInput(`gate.rows.${i}.w3`,'number')}</td><td>${fmt(av)}</td><td>${fmt(diff)}</td><td class="${p!=null&&Math.abs(p)<=.0025?'calc-ok':'calc-bad'}">${pct(p)}</td></tr>`; });
  return html + `</tbody></table></div>${field('gate.notes','Notes','textarea')}</div>`;
}
function renderColor(){
  let html=`<div class="card"><h2>Color Change Evaluation</h2><p class="muted">Conduct dark-to-light evaluation where applicable. Type NA if no color change is required.</p><div class="form-grid">${field('color.nozzleTip','Nozzle tip orifice','number',{unit:'mm'})}${field('color.inletBushing','Inlet bushing orifice','number',{unit:'mm'})}${field('color.inletRadius','Inlet bushing radii','number',{unit:'mm'})}${field('color.materialType','Material Type','text',{options:['',...S.materialTypes,'NA']})}${field('color.scrap','Scrap to complete color change','number',{unit:'lbs/pcs'})}</div><h3>Pounds of purge to clean each drop</h3><div class="inline-fields">`;
  data.color.drops.forEach((d,i)=> html += field(`color.drops.${i}.lbs`,`Drop #${d.drop}`,'number',{unit:'lbs'}));
  return html + `</div>${field('color.notes','Notes / observations','textarea')}${photoBlock('color.photos','Reference images')}</div>`;
}
function renderTolerance(){
  let html=`<div class="card"><h2>Process Tolerance Determination</h2><p class="muted">Evaluate light/heavy part windows by weight consistency and acceptable appearance.</p><div class="form-grid">${field('tolerance.matNumber','Material Number')}${field('tolerance.lotNumber','Lot Number')}${field('tolerance.certViscosity','Certificate tested viscosity')}${field('tolerance.dataSheetViscosity','Data sheet viscosity range')}</div><h3>Process Variables</h3><div class="table-wrap"><table><thead><tr><th>Variable</th><th>Low Base</th><th>Low Tolerance</th><th>Low Actual</th><th>High Base</th><th>High Tolerance</th><th>High Actual</th></tr></thead><tbody>`;
  data.tolerance.variables.forEach((v,i)=> html += `<tr><td>${escapeHtml(v.name)}</td><td>${tableInput(`tolerance.variables.${i}.lowBase`)}</td><td>${tableInput(`tolerance.variables.${i}.lowTol`)}</td><td>${tableInput(`tolerance.variables.${i}.lowActual`)}</td><td>${tableInput(`tolerance.variables.${i}.highBase`)}</td><td>${tableInput(`tolerance.variables.${i}.highTol`)}</td><td>${tableInput(`tolerance.variables.${i}.highActual`)}</td></tr>`);
  html += `</tbody></table></div><h3>Appearance Review</h3><div class="table-wrap"><table><thead><tr><th>Low Part #</th><th>Visual OK/NOK</th><th>High Part #</th><th>Visual OK/NOK</th></tr></thead><tbody>`;
  for(let i=0;i<5;i++) html += `<tr><td>${i+1}</td><td>${tableSelect(`tolerance.visualLow.${i}.result`,['','OK','NOK'])}</td><td>${i+1}</td><td>${tableSelect(`tolerance.visualHigh.${i}.result`,['','OK','NOK'])}</td></tr>`;
  return html + `</tbody></table></div>${field('tolerance.notes','Notes','textarea')}</div>`;
}
function renderBarrel(){
  const util=(num(data.barrel.machineBarrelVolume)&&num(data.barrel.totalShotVolume)!=null)? num(data.barrel.totalShotVolume)/num(data.barrel.machineBarrelVolume):null;
  let html=`<div class="card"><h2>Barrel Capacity Study</h2><p class="muted">Target barrel utilization: 25% to 70%.</p><div class="form-grid">${field('barrel.machineBarrelVolume','Machine Barrel Volume','number',{unit:'cm³'})}${field('barrel.totalShotVolume','Total Shot Volume','number',{unit:'cm³'})}${field('barrel.machineRef','Machine Reference Key')}</div><div class="metric-grid"><div class="metric"><span class="label">Utilization</span><strong class="${util!=null&&util>=.25&&util<=.70?'calc-ok':'calc-bad'}">${pct(util)}</strong></div></div>${field('barrel.notes','Notes','textarea')}<h3>Reference table</h3><div class="table-wrap"><table><thead><tr><th>Machine</th><th>Screw Size</th><th>Screw Volume</th></tr></thead><tbody>`;
  S.barrelRefs.forEach(r=> html += `<tr><td>${escapeHtml(r.machine)}</td><td>${escapeHtml(r.screw)}</td><td>${escapeHtml(r.volume)}</td></tr>`);
  return html + `</tbody></table></div></div>`;
}
function partStats(p){ const hi=max(p.weights), lo=min(p.weights), av=avg(p.weights); const diff=(av!=null&&num(p.calccardNet)!=null)?av-num(p.calccardNet):null; return {hi,lo,av,diff,cr:diff!=null&&Math.abs(diff)>3}; }
function renderWeight(){
  let html=`<div class="card"><h2>Weight Study</h2><p class="muted">30-piece capability study. Record parts separately as they would be recorded in AS400.</p>`;
  data.weight.parts.forEach((p,pi)=>{ const st=partStats(p); html += `<h3>Part #${p.part}</h3><div class="form-grid">${field(`weight.parts.${pi}.partNumber`,'Calccard Part Number')}${field(`weight.parts.${pi}.runnerWeight`,'Runner Weight','number',{unit:'g'})}${field(`weight.parts.${pi}.calccardNet`,'Calccard Net Weight','number',{unit:'g'})}${field(`weight.parts.${pi}.crNumber`,'CR # if required')}</div><div class="metric-grid"><div class="metric"><span class="label">Heaviest</span><strong>${fmt(st.hi)}</strong></div><div class="metric"><span class="label">Lightest</span><strong>${fmt(st.lo)}</strong></div><div class="metric"><span class="label">Average</span><strong>${fmt(st.av)}</strong></div><div class="metric"><span class="label">Actual vs Calccard</span><strong class="${st.cr?'calc-bad':'calc-ok'}">${fmt(st.diff)}</strong></div></div><details><summary>Enter 30 shot weights</summary><div class="inline-fields">${p.weights.map((_,i)=>field(`weight.parts.${pi}.weights.${i}`,`Shot ${i+1}`,'number',{unit:'g'})).join('')}</div></details>`; });
  return html + `</div>`;
}
function netGrossCalc(p,colorChange){ const bv=num(p.barrelVolume), pw=num(p.partWeight), rw=num(p.runnerWeight)||0, bs=num(p.batchSize); const shots=(bv&&pw+rw>0)?bv/(pw+rw):null; const net=pw??null; let purge=null; if(pw!=null&&bs&&shots){ const factor = colorChange==='Yes' ? 15 : (shots<4 ? 5 : (shots>10 ? 2 : 3)); purge = ((shots*(pw+rw))*factor)/bs; } const gross=(net!=null&&purge!=null)?net+purge+rw:null; return {shots,net,purge,gross}; }
function renderNetGross(){
  let html=`<div class="card"><h2>Net & Gross Weight Calculation</h2><p class="muted">Calculates purge and gross weights for Calccard CR update.</p><div class="form-grid">${field('netgross.colorChange','Color Change','text',{options:['No','Yes']})}</div>`;
  data.netgross.parts.forEach((p,i)=>{ const c=netGrossCalc(p,data.netgross.colorChange); html += `<h3>Part #${p.part}</h3><div class="form-grid">${field(`netgross.parts.${i}.machineGroup`,'Machine Group')}${field(`netgross.parts.${i}.barrelVolume`,'Barrel Volume','number',{unit:'cc'})}${field(`netgross.parts.${i}.partWeight`,'Part Weight','number',{unit:'g'})}${field(`netgross.parts.${i}.runnerWeight`,'Runner Weight','number',{unit:'g'})}${field(`netgross.parts.${i}.batchSize`,'Batch Size','number',{unit:'pc'})}</div><div class="metric-grid"><div class="metric"><span class="label">Shots in barrel</span><strong>${fmt(c.shots)}</strong></div><div class="metric"><span class="label">Net Weight</span><strong>${fmt(c.net)} g</strong></div><div class="metric"><span class="label">Purge Weight</span><strong>${fmt(c.purge)} g</strong></div><div class="metric"><span class="label">Gross Weight</span><strong>${fmt(c.gross)} g</strong></div></div>`; });
  return html + `</div>`;
}
function renderAttachments(){
  return `<div class="card"><h2>Images / Documentation</h2><p class="muted">Use the phone camera to capture end-of-fill/drop references, setup sheets, water diagrams, and thermal images.</p><div class="note warn">Photos are compressed before saving. Export a backup/report before clearing browser data.</div><h3>Thermal report minimums</h3><div class="form-grid">${checkField('attachments.thermalChecks.partA','Part A-half')}${checkField('attachments.thermalChecks.partB','Part B-half')}${checkField('attachments.thermalChecks.toolA','Tool A-half')}${checkField('attachments.thermalChecks.toolB','Tool B-half')}</div>${photoBlock('attachments.endFillPhotos','End of Fill & Drop Location Reference')}${photoBlock('attachments.setupPhotos','Setup Sheet Screen Captures')}${photoBlock('attachments.waterPhotos','Water Diagrams')}${photoBlock('attachments.thermalPhotos','Thermal Images / Reports')}${field('attachments.notes','Documentation notes','textarea')}</div>`;
}
function checkField(path,label){ return `<label class="field"><span>${escapeHtml(label)}</span><select data-path="${path}"><option value="false" ${!pathGet(path)?'selected':''}>Not complete</option><option value="true" ${pathGet(path)?'selected':''}>Complete</option></select></label>`; }
function photoBlock(path,label){ const photos=pathGet(path)||[]; return `<div class="attachments"><h3>${escapeHtml(label)}</h3><label class="file-import">Add photo<input type="file" accept="image/*" capture="environment" data-photo-path="${path}"></label><div class="photo-list">${photos.map((p,i)=>`<div class="photo"><img src="${p.data}" alt="${escapeHtml(p.name||'photo')}"><button data-delete-photo="${path}.${i}">Remove</button></div>`).join('')}</div></div>`; }

app.addEventListener('input', e=>{
  if(e.target.matches('[data-path]')) pathSet(e.target.dataset.path, e.target.value);
});
app.addEventListener('keydown', e=>{
  if(e.key === 'Enter' && e.target.matches('input[data-path], select[data-path]')){
    e.preventDefault();
    let val=e.target.value; if(val==='true') val=true; if(val==='false') val=false;
    pathSet(e.target.dataset.path, val);
    const nextPath = nextPathAfterDataEntry(e.target);
    if(nextPath) render({focusPath: nextPath});
    else render({preservePosition:true,target:e.target});
  }
});
app.addEventListener('change', e=>{
  if(e.target.matches('[data-path]')){
    const isSelect = e.target.tagName === 'SELECT';
    const nextPath = isSelect ? nextPathAfterDataEntry(e.target) : null;
    let val=e.target.value; if(val==='true') val=true; if(val==='false') val=false; pathSet(e.target.dataset.path, val);
    if(nextPath) render({focusPath: nextPath});
    else render({preservePosition:true,target:e.target});
  }
  if(e.target.id==='checkSearch'){
    sessionStorage.setItem('checkSearch', e.target.value);
    render({preservePosition:true,target:e.target});
  }
  if(e.target.matches('[data-photo-path]')) handlePhotos(e.target.files, e.target.dataset.photoPath).then(()=>render({preservePosition:true,target:e.target}));
});
app.addEventListener('click', e=>{ if(e.target.matches('[data-delete-photo]')){ const [path,i]=splitPhotoPath(e.target.dataset.deletePhoto); const arr=pathGet(path); arr.splice(i,1); save(); render({preservePosition:true,target:e.target}); } });
document.getElementById('sectionNav').addEventListener('click', e=>{ if(e.target.dataset.section){ current=e.target.dataset.section; render({scrollTop:true}); } });
document.getElementById('nextBtn').addEventListener('click', ()=>{ let i=sections.findIndex(s=>s.id===current); current=sections[Math.min(sections.length-1,i+1)].id; render({scrollTop:true}); });
document.getElementById('prevBtn').addEventListener('click', ()=>{ let i=sections.findIndex(s=>s.id===current); current=sections[Math.max(0,i-1)].id; render({scrollTop:true}); });

function splitPhotoPath(s){ const parts=s.split('.'); const i=parseInt(parts.pop(),10); return [parts.join('.'), i]; }
async function handlePhotos(files,path){
  const arr=pathGet(path); for(const file of files){ arr.push(await resizePhoto(file)); } save();
}
function resizePhoto(file){ return new Promise((resolve,reject)=>{ const reader=new FileReader(); reader.onload=()=>{ const img=new Image(); img.onload=()=>{ const max=1280; let {width,height}=img; const scale=Math.min(1,max/Math.max(width,height)); width=Math.round(width*scale); height=Math.round(height*scale); const canvas=document.createElement('canvas'); canvas.width=width; canvas.height=height; const ctx=canvas.getContext('2d'); ctx.drawImage(img,0,0,width,height); resolve({name:file.name,date:new Date().toISOString(),data:canvas.toDataURL('image/jpeg',.72)}); }; img.onerror=reject; img.src=reader.result; }; reader.onerror=reject; reader.readAsDataURL(file); }); }

function updateStatus(){
  document.getElementById('statusSp').textContent=data.info.sp||'—'; document.getElementById('statusTool').textContent=data.info.tool||'—';
  const comp=completion(); document.getElementById('statusCompletion').textContent=comp+'%'; document.getElementById('completionBar').style.width=comp+'%';
}
function completion(){
  let total=0, done=0;
  Object.values(data.info).forEach(v=>{ total++; if(String(v||'').trim()) done++; });
  Object.values(data.checklist).forEach(v=> SAMPLES.forEach(s=>{ total++; if(v[s]) done++; }));
  return Math.round(done/Math.max(total,1)*100);
}

function reportFileBase(){
  const spRaw = String(data.info.sp || 'SP_NOT_ENTERED').trim() || 'SP_NOT_ENTERED';
  const sp = spRaw.replace(/[^a-z0-9_-]/gi,'_');
  const d = (data.info.date || new Date().toISOString().slice(0,10));
  return `tool_launch_${sp}_${d}`;
}
function exportName(ext){ return `${reportFileBase()}.${ext}`; }
function download(filename, content, type){ const a=document.createElement('a'); a.href=URL.createObjectURL(new Blob([content],{type})); a.download=filename; a.click(); setTimeout(()=>URL.revokeObjectURL(a.href),1000); }
function flatten(obj,prefix='',rows=[]){
  if(Array.isArray(obj)) obj.forEach((v,i)=>flatten(v,`${prefix}[${i}]`,rows));
  else if(obj && typeof obj==='object' && !obj.data) Object.entries(obj).forEach(([k,v])=>flatten(v,prefix?`${prefix}.${k}`:k,rows));
  else rows.push([prefix, obj?.data ? '[photo]' : obj]);
  return rows;
}
function toCsv(rows){ return rows.map(r=>r.map(v=>`"${String(v??'').replace(/"/g,'""')}"`).join(',')).join('\n'); }
function labelize(k){
  const labels={name:'Name',date:'Date',sp:'SP#',tool:'Tool#',machine:'Machine #',resin:'Resin #',materialType:'Material Type',materialNumber:'Material Number',homeMachine:'Home Machine #',partDescription:'Part Description',processType:'Process Type'};
  return labels[k] || String(k).replace(/([A-Z])/g,' $1').replace(/^./,c=>c.toUpperCase());
}
function valueOrDash(v){ return String(v??'').trim() ? escapeHtml(v) : '<span class="dash">—</span>'; }
function reportCell(v){ return valueOrDash(v); }
function rawStatusCell(v){
  const st = String(v||'').trim();
  const cls = st==='OK' ? 'status-ok' : st==='NOK' ? 'status-nok' : st==='NA' ? 'status-na' : st==='NP' ? 'status-np' : 'status-blank';
  return `<span class="status-pill ${cls}">${escapeHtml(st || '—')}</span>`;
}
function reportTable(headers, bodyRows, emptyText='No data entered.'){ 
  const body = bodyRows || `<tr><td colspan="${headers.length}" class="muted">${escapeHtml(emptyText)}</td></tr>`;
  return `<div class="table-scroll"><table><thead><tr>${headers.map(h=>`<th>${escapeHtml(h)}</th>`).join('')}</tr></thead><tbody>${body}</tbody></table></div>`;
}
function keyValueRows(items){ return items.map(([k,v])=>`<tr><td>${escapeHtml(k)}</td><td>${reportCell(v)}</td></tr>`).join(''); }
function statusSummary(){
  const totals={OK:0,NOK:0,NA:0,NP:0,blank:0,total:0,notes:0};
  const byStage={}; SAMPLES.forEach(s=>byStage[s]={OK:0,NOK:0,NA:0,NP:0,blank:0,total:0});
  const byCategory=[];
  const nokItems=[];
  S.checklist.forEach((cat,ci)=>{
    const c={category:cat.category,OK:0,NOK:0,NA:0,NP:0,blank:0,total:0,notes:0};
    cat.items.forEach((item,ii)=>{
      const v=data.checklist[`${ci}_${ii}`] || {};
      if(String(v.notes||'').trim()){ c.notes++; totals.notes++; }
      const hasNok = SAMPLES.some(stage => v[stage] === 'NOK');
      if(hasNok || String(v.notes||'').trim()){
        nokItems.push({category:cat.category,item,values:SAMPLES.map(stage=>v[stage]||''),notes:v.notes||'',hasNok});
      }
      SAMPLES.forEach(stage=>{
        const st=v[stage] || 'blank';
        if(totals[st] === undefined) totals[st]=0;
        if(c[st] === undefined) c[st]=0;
        if(byStage[stage][st] === undefined) byStage[stage][st]=0;
        totals[st]++; c[st]++; byStage[stage][st]++;
        totals.total++; c.total++; byStage[stage].total++;
      });
    });
    byCategory.push(c);
  });
  totals.assessed = totals.OK + totals.NOK;
  totals.okNokRate = totals.assessed ? totals.OK / totals.assessed : null;
  totals.completion = totals.total ? (totals.total - totals.blank) / totals.total : null;
  Object.values(byStage).forEach(st=>{ st.assessed=st.OK+st.NOK; st.okNokRate=st.assessed ? st.OK/st.assessed : null; });
  byCategory.forEach(c=>{ c.assessed=c.OK+c.NOK; c.okNokRate=c.assessed ? c.OK/c.assessed : null; });
  return {totals,byStage,byCategory,nokItems};
}
function reportMetric(label,value,sub='',tone=''){
  return `<div class="r-metric ${tone}"><span>${escapeHtml(label)}</span><strong>${value}</strong>${sub?`<small>${escapeHtml(sub)}</small>`:''}</div>`;
}
function reportInfoGrid(){ return Object.entries(data.info).map(([k,v])=>`<div><span>${escapeHtml(labelize(k))}</span><strong>${valueOrDash(v)}</strong></div>`).join(''); }
function stageSummaryRows(summary){ return SAMPLES.map(stage=>{ const s=summary.byStage[stage]; return `<tr><td>${stage}</td><td>${s.OK}</td><td>${s.NOK}</td><td>${s.NA}</td><td>${s.NP}</td><td>${s.blank}</td><td>${s.okNokRate==null?'—':pct(s.okNokRate)}</td></tr>`; }).join(''); }
function categorySummaryRows(summary){ return summary.byCategory.filter(c=>c.NOK || c.notes || c.OK || c.NA || c.NP).map(c=>`<tr><td>${escapeHtml(c.category)}</td><td>${c.OK}</td><td class="bad-text">${c.NOK}</td><td>${c.NA}</td><td>${c.NP}</td><td>${c.notes}</td><td>${c.okNokRate==null?'—':pct(c.okNokRate)}</td></tr>`).join('') || '<tr><td colspan="7">No checklist statuses entered.</td></tr>'; }
function nokRows(summary){
  const rows=summary.nokItems.filter(x=>x.hasNok || String(x.notes||'').trim());
  if(!rows.length) return '<tr><td colspan="7">No NOK items or checklist notes recorded.</td></tr>';
  return rows.map(x=>`<tr class="${x.hasNok?'attention':''}"><td>${escapeHtml(x.category)}</td><td>${escapeHtml(x.item)}</td>${x.values.map(v=>`<td class="${v==='NOK'?'bad-text':v==='OK'?'good-text':''}">${escapeHtml(v||'')}</td>`).join('')}<td>${escapeHtml(x.notes)}</td></tr>`).join('');
}
function studySummaryRows(){
  const rows=[];
  const injAvg = calcInjectionAveragePct();
  if(injAvg!=null) rows.push(['Injection Speed Validation', `Average difference ${pctSigned(injAvg)}`, Math.abs(injAvg)<.10?'Within 10% target':'Review machine speed validation']);
  const dyn=checkRingStats(data.checkring.dynamic), worn=checkRingStats(data.checkring.worn);
  if(dyn.pct!=null) rows.push(['Check Ring - Dynamic Repeatability', pct(dyn.pct), dyn.pct<=.03?'Within 3% target':'Review required']);
  if(worn.pct!=null) rows.push(['Check Ring - Worn Barrel Check', pct(worn.pct), worn.pct<=.03?'Within 3% target':'Review required']);
  const drops=data.hrloss.drops.map(d=>num(d.pressure)).filter(v=>v!==null); const open=num(data.hrloss.openNozzle), all=num(data.hrloss.allDrops); const sys=(open!=null&&all!=null)?all-open:null; const range=drops.length?Math.max(...drops)-Math.min(...drops):null;
  if(sys!=null || range!=null) rows.push(['Hot Runner Pressure Loss', `System ${fmt(sys)} bar / Drop range ${fmt(range)} bar`, range==null?'Entered':(range<=50?'Within 50 bar drop range':'Review drop balance')]);
  ['fast','medium','slow'].forEach(speed=>{ const st=cavStats(data.cavity[speed].weights); if(st.pct!=null) rows.push([`Cavity Balance - ${speed[0].toUpperCase()+speed.slice(1)}`, pct(st.pct), st.pct<=.01?'Within 1% target':'Review imbalance']); });
  const low=num(data.pack.lowestGood), high=num(data.pack.highestGood), nominal=(low!=null&&high!=null)?(low+high)/2:null;
  if(nominal!=null) rows.push(['Pack Pressure / Weight Window', `${fmt(low)} g to ${fmt(high)} g`, `Calculated nominal ${fmt(nominal)} g`]);
  if(String(data.gate.sealedAt||'').trim()) rows.push(['Gate Seal', `${escapeHtml(data.gate.sealedAt)} sec`, `Requires gate seal: ${escapeHtml(data.gate.requiresSeal||'')}`]);
  const util=(num(data.barrel.machineBarrelVolume)&&num(data.barrel.totalShotVolume)!=null)? num(data.barrel.totalShotVolume)/num(data.barrel.machineBarrelVolume):null;
  if(util!=null) rows.push(['Barrel Capacity', pct(util), util>=.25&&util<=.70?'Within 25%-70% target':'Review barrel utilization']);
  data.weight.parts.forEach(p=>{ const st=partStats(p); if(st.av!=null || String(p.partNumber||'').trim()) rows.push([`Weight Study - Part ${escapeHtml(p.partNumber||p.part)}`, `${fmt(st.av)} g average`, st.diff==null?'Entered':`Actual vs calccard ${fmt(st.diff)} g${st.cr?' / CR review':''}`]); });
  return rows.length ? rows.map(r=>`<tr><td>${r[0]}</td><td>${r[1]}</td><td>${r[2]}</td></tr>`).join('') : '<tr><td colspan="3">No study calculations available yet.</td></tr>';
}
function noteSectionRows(){
  const notes=[];
  const add=(label,value)=>{ if(String(value||'').trim()) notes.push([label,value]); };
  add('Check Ring',data.checkring.notes); add('Hot Runner Pressure Loss',data.hrloss.notes); add('Cavity Balance',data.cavity.naReason); add('Pack Pressure',data.pack.notes); add('Gate Seal',data.gate.notes); add('Color Change',data.color.notes); add('Tolerance Study',data.tolerance.notes); add('Barrel Capacity',data.barrel.notes); add('Documentation',data.attachments.notes);
  return notes.length ? notes.map(n=>`<tr><td>${escapeHtml(n[0])}</td><td>${escapeHtml(n[1])}</td></tr>`).join('') : '<tr><td colspan="2">No general notes entered.</td></tr>';
}
function checklistDetailRows(){
  let rows='';
  S.checklist.forEach((cat,ci)=>cat.items.forEach((item,ii)=>{
    const key=`${ci}_${ii}`; const v=data.checklist[key] || {};
    rows += `<tr><td>${escapeHtml(cat.category)}</td><td>${escapeHtml(checklistDisplayText(item))}</td><td>${checklistExtraReportValue(item, v.extra)}</td>${SAMPLES.map(s=>`<td>${rawStatusCell(v[s])}</td>`).join('')}<td>${reportCell(v.notes)}</td></tr>`;
  }));
  return rows;
}
function materialDetailHtml(){
  const rows=data.material.map(r=>`<tr><td>${escapeHtml(r.process)}</td><td>${escapeHtml(r.material)}</td><td>${reportCell(r.mona)}</td>${stages.map(s=>`<td>${reportCell(r[s])}</td>`).join('')}</tr>`).join('');
  return `<h3>Material Record</h3>${reportTable(['Process','Material Type',"MoNA Mat'l #",...stages], rows)}`;
}
function machineDetailHtml(){
  let html='<h3>Machine Calibration - Cavity Pressure Sensors</h3>';
  html += reportTable(['Sensor',...SAMPLES], data.machine.pressureSensors.map(r=>`<tr><td>${escapeHtml(r.sensor)}</td>${SAMPLES.map(s=>`<td>${reportCell(r[s])}</td>`).join('')}</tr>`).join(''));
  html += '<h3>Machine Calibration - Melt Temperature</h3>';
  html += reportTable(['Measurement',...SAMPLES], `<tr><td>Target (°C)</td>${SAMPLES.map(s=>`<td>${reportCell(data.machine.melt.target[s])}</td>`).join('')}</tr><tr><td>Actual (°C)</td>${SAMPLES.map(s=>`<td>${reportCell(data.machine.melt.actual[s])}</td>`).join('')}</tr><tr><td>Manufacturer range</td><td colspan="4">${reportCell(data.machine.melt.low)} to ${reportCell(data.machine.melt.high)} °C</td></tr>`);
  html += '<h3>Machine Calibration - Injection Speed Validation</h3>';
  html += reportTable(['Sample','Fill Speed Set Point','Actual Fill Time','Average Machine Speed','Expected Fill Time','% Difference'], data.machine.inj.rows.map(r=>{ const c=calcInjectionRow(r); return `<tr><td>${escapeHtml(r.sample)}</td><td>${reportCell(r.fillSpeed)}</td><td>${reportCell(r.actualFillTime)}</td><td>${fmt(c.avgMachineSpeed)}</td><td>${fmt(c.expectedFillTime)}</td><td>${pctSigned(c.pctDifference)}</td></tr>`; }).join(''));
  html += reportTable(['Field','Value'], keyValueRows([['Shot Size',data.machine.inj.shotSize],['Transfer Position',data.machine.inj.transferPosition],['Shot Travel',(num(data.machine.inj.shotSize)!=null && num(data.machine.inj.transferPosition)!=null) ? `${fmt(num(data.machine.inj.shotSize)-num(data.machine.inj.transferPosition))} mm` : ''],['Average % Difference',calcInjectionAveragePct()==null?'':pctSigned(calcInjectionAveragePct())],['Acceptable Range','< 10%']]));
  return html;
}
function checkRingReportTable(arr,label){ const st=checkRingStats(arr); return `<h3>${escapeHtml(label)}</h3><p class="detail-note">Heaviest: <strong>${fmt(st.hi)}</strong> &nbsp; Lightest: <strong>${fmt(st.lo)}</strong> &nbsp; Average: <strong>${fmt(st.av)}</strong> &nbsp; % Change: <strong>${pct(st.pct)}</strong></p>${reportTable(['Shot #','Shot Weight'], arr.map(r=>`<tr><td>${r.shot}</td><td>${reportCell(r.weight)}</td></tr>`).join(''))}`; }
function checkRingDetailHtml(){ return checkRingReportTable(data.checkring.dynamic,'Dynamic Check Ring Repeatability') + checkRingReportTable(data.checkring.worn,'Worn Barrel Check Test') + `<h3>Notes</h3>${reportTable(['Section','Notes'], keyValueRows([['Check Ring Notes',data.checkring.notes]]))}`; }
function hrLossDetailHtml(){
  const drops=data.hrloss.drops.map(d=>num(d.pressure)).filter(v=>v!==null); const range=drops.length?Math.max(...drops)-Math.min(...drops):null;
  let html=reportTable(['Field','Value'], keyValueRows([['Injection Speed',data.hrloss.injectionSpeed],['Pressure Limit',data.hrloss.pressureLimit],['HR Inlet Orifice',data.hrloss.hrInlet],['Nozzle Tip Orifice',data.hrloss.nozzleTip],['Open Nozzle Purge',data.hrloss.openNozzle],['All Drops Open',data.hrloss.allDrops],['Drop-to-drop range',range==null?'':`${fmt(range)} bar`],['Notes',data.hrloss.notes]]));
  html += reportTable(['Drop','Pressure'], data.hrloss.drops.map(d=>`<tr><td>Drop #${d.drop}</td><td>${reportCell(d.pressure)}</td></tr>`).join(''));
  return html;
}
function cavityDetailHtml(){
  const rows=['fast','medium','slow'].map(speed=>{ const label=speed[0].toUpperCase()+speed.slice(1); const c=data.cavity[speed]; const st=cavStats(c.weights); return `<tr><td>${label}</td><td>${reportCell(c.speed)}</td><td>${reportCell(c.time)}</td>${c.weights.map(w=>`<td>${reportCell(w)}</td>`).join('')}<td>${fmt(st.hi)}</td><td>${fmt(st.lo)}</td><td>${pct(st.pct)}</td></tr>`; }).join('');
  return reportTable(['Speed','Set Speed','Fill Time','Cav 1','Cav 2','Cav 3','Cav 4','Max','Min','% Imbalance'], rows) + reportTable(['Field','Value'], keyValueRows([['NA / Comments',data.cavity.naReason]]));
}
function packDetailHtml(){
  const low=num(data.pack.lowestGood), high=num(data.pack.highestGood), nominal=(low!=null&&high!=null)?(low+high)/2:null;
  let html=reportTable(['Field','Value'], keyValueRows([['Set Pack+Hold Time',data.pack.packHoldTime],['Clamp Force',data.pack.clampForce],['Injection Pressure Limit',data.pack.pressureLimit],['Part Weight Input',data.pack.weightInput],['Lowest Weight Good Part',data.pack.lowestGood],['Highest Weight Good Part',data.pack.highestGood],['Calculated Nominal',nominal==null?'':`${fmt(nominal)} g`],['Notes / Action Plan',data.pack.notes]]));
  html += reportTable(['Pressure','Dial Indicator','Fill Evaluation','Appearance','Part Weight'], data.pack.rows.map(r=>`<tr><td>${reportCell(r.pressure)}</td><td>${reportCell(r.dial)}</td><td>${reportCell(r.fill)}</td><td>${reportCell(r.appearance)}</td><td>${reportCell(r.weight)}</td></tr>`).join(''));
  return html;
}
function gateDetailHtml(){
  let prev=null;
  const rows=data.gate.rows.map(r=>{ const av=avg([r.w1,r.w2,r.w3]); const diff=(prev!=null&&av!=null)?av-prev:null; const p=(prev!=null&&diff!=null)?diff/prev:null; if(av!=null) prev=av; return `<tr><td>${r.part}</td><td>${reportCell(r.holdTime)}</td><td>${reportCell(r.w1)}</td><td>${reportCell(r.w2)}</td><td>${reportCell(r.w3)}</td><td>${fmt(av)}</td><td>${fmt(diff)}</td><td>${pct(p)}</td></tr>`; }).join('');
  return reportTable(['Field','Value'], keyValueRows([['Pack Pressure Used',data.gate.packPressure],['Gate seal occurred at',data.gate.sealedAt],['Requires gate seal',data.gate.requiresSeal],['Notes',data.gate.notes]])) + reportTable(['Part','Hold Time','Weight 1','Weight 2','Weight 3','Average','Difference','% Change'], rows);
}
function colorDetailHtml(){ return reportTable(['Field','Value'], keyValueRows([['Nozzle tip orifice',data.color.nozzleTip],['Inlet bushing orifice',data.color.inletBushing],['Inlet bushing radii',data.color.inletRadius],['Material Type',data.color.materialType],['Scrap to complete color change',data.color.scrap],['Notes / Observations',data.color.notes]])) + reportTable(['Drop','Lbs / Pcs'], data.color.drops.map(d=>`<tr><td>Drop #${d.drop}</td><td>${reportCell(d.lbs)}</td></tr>`).join('')); }
function toleranceDetailHtml(){
  let html=reportTable(['Field','Value'], keyValueRows([['Material Number',data.tolerance.matNumber],['Lot Number',data.tolerance.lotNumber],['Certificate tested viscosity',data.tolerance.certViscosity],['Data sheet viscosity range',data.tolerance.dataSheetViscosity],['Notes',data.tolerance.notes]]));
  html += reportTable(['Variable','Low Base','Low Tolerance','Low Actual','High Base','High Tolerance','High Actual'], data.tolerance.variables.map(v=>`<tr><td>${escapeHtml(v.name)}</td><td>${reportCell(v.lowBase)}</td><td>${reportCell(v.lowTol)}</td><td>${reportCell(v.lowActual)}</td><td>${reportCell(v.highBase)}</td><td>${reportCell(v.highTol)}</td><td>${reportCell(v.highActual)}</td></tr>`).join(''));
  html += reportTable(['Low Part #','Visual Result','High Part #','Visual Result'], data.tolerance.visualLow.map((v,i)=>`<tr><td>${v.part}</td><td>${rawStatusCell(v.result)}</td><td>${data.tolerance.visualHigh[i].part}</td><td>${rawStatusCell(data.tolerance.visualHigh[i].result)}</td></tr>`).join(''));
  return html;
}
function barrelDetailHtml(){ const util=(num(data.barrel.machineBarrelVolume)&&num(data.barrel.totalShotVolume)!=null)? num(data.barrel.totalShotVolume)/num(data.barrel.machineBarrelVolume):null; return reportTable(['Field','Value'], keyValueRows([['Machine Barrel Volume',data.barrel.machineBarrelVolume],['Total Shot Volume',data.barrel.totalShotVolume],['Machine Reference Key',data.barrel.machineRef],['Utilization',util==null?'':pct(util)],['Notes',data.barrel.notes]])); }
function weightDetailHtml(){
  let html=reportTable(['Part','Part Number','Average','Min','Max','Range','Runner Weight','Calccard Net','Actual vs Calccard','CR Required','CR Number'], data.weight.parts.map(p=>{ const st=partStats(p); return `<tr><td>${p.part}</td><td>${reportCell(p.partNumber)}</td><td>${fmt(st.av)}</td><td>${fmt(st.lo)}</td><td>${fmt(st.hi)}</td><td>${fmt(st.range)}</td><td>${reportCell(p.runnerWeight)}</td><td>${reportCell(p.calccardNet)}</td><td>${fmt(st.diff)}</td><td>${reportCell(p.crRequired)}</td><td>${reportCell(p.crNumber)}</td></tr>`; }).join(''));
  data.weight.parts.forEach(p=>{ const hasWeights=p.weights.some(w=>String(w||'').trim()); if(!hasWeights) return; const rows=[]; for(let i=0;i<30;i+=10){ rows.push(`<tr>${p.weights.slice(i,i+10).map((w,j)=>`<td><span class="muted">#${i+j+1}</span><br>${reportCell(w)}</td>`).join('')}</tr>`); } html += `<h3>Weight Measurements - Part ${escapeHtml(p.partNumber || p.part)}</h3>${reportTable(['1','2','3','4','5','6','7','8','9','10'], rows.join(''))}`; });
  return html;
}
function netGrossDetailHtml(){ return reportTable(['Part','Machine Group','Barrel Volume','Part Weight','Runner Weight','Batch Size','Shots in Barrel','Net Weight','Purge Weight','Gross Weight'], data.netgross.parts.map(p=>{ const c=netGrossCalc(p,data.netgross.colorChange); return `<tr><td>${p.part}</td><td>${reportCell(p.machineGroup)}</td><td>${reportCell(p.barrelVolume)}</td><td>${reportCell(p.partWeight)}</td><td>${reportCell(p.runnerWeight)}</td><td>${reportCell(p.batchSize)}</td><td>${fmt(c.shots)}</td><td>${fmt(c.net)}</td><td>${fmt(c.purge)}</td><td>${fmt(c.gross)}</td></tr>`; }).join('')) + reportTable(['Field','Value'], keyValueRows([['Color Change',data.netgross.colorChange]])); }
function attachmentDetailHtml(){ return reportTable(['Documentation Item','Status / Count'], keyValueRows([['Part A-half thermal report',data.attachments.thermalChecks.partA?'Complete':'Not complete'],['Part B-half thermal report',data.attachments.thermalChecks.partB?'Complete':'Not complete'],['Tool A-half thermal report',data.attachments.thermalChecks.toolA?'Complete':'Not complete'],['Tool B-half thermal report',data.attachments.thermalChecks.toolB?'Complete':'Not complete'],['End-of-fill/drop photos',(data.attachments.endFillPhotos||[]).length],['Setup sheet photos',(data.attachments.setupPhotos||[]).length],['Water diagram photos',(data.attachments.waterPhotos||[]).length],['Thermal photos/reports',(data.attachments.thermalPhotos||[]).length],['Documentation notes',data.attachments.notes]])); }
function detailedWorkbookHtml(){
  return `<section class="page-break"><h2>Complete Tool Sampling Checklist Detail</h2><p class="muted">This section shows every checklist topic with T1 through T4 status and notes.</p>${reportTable(['Category','Checklist Topic','Measured Value','T1','T2','T3','T4','Notes / Action'], checklistDetailRows())}</section>
  <section class="page-break"><h2>Detailed Workbook Data</h2>${materialDetailHtml()}${machineDetailHtml()}<h3>Check Ring Test</h3>${checkRingDetailHtml()}<h3>Hot Runner Pressure Loss Study</h3>${hrLossDetailHtml()}<h3>Dynamic Cavity Balance Study</h3>${cavityDetailHtml()}<h3>Pack Pressure & Weight Study</h3>${packDetailHtml()}<h3>Gate Seal Determination</h3>${gateDetailHtml()}<h3>Color Change Evaluation</h3>${colorDetailHtml()}<h3>Process Tolerance Determination</h3>${toleranceDetailHtml()}<h3>Barrel Capacity Study</h3>${barrelDetailHtml()}<h3>Weight Study</h3>${weightDetailHtml()}<h3>Net & Gross Weight Calculation</h3>${netGrossDetailHtml()}<h3>Images / Documentation Checklist</h3>${attachmentDetailHtml()}</section>`;
}
function photoReportHtml(){
  const photoGroups=[['Color references',data.color.photos],['End of fill / drop locations',data.attachments.endFillPhotos],['Setup sheets',data.attachments.setupPhotos],['Water diagrams',data.attachments.waterPhotos],['Thermal images / reports',data.attachments.thermalPhotos]];
  let out='';
  photoGroups.forEach(([label,photos])=>{ if(photos?.length){ out += `<h3>${escapeHtml(label)}</h3><div class="photo-grid">`+photos.map((p,i)=>`<figure><img src="${p.data}" alt="${escapeHtml(p.name||'photo')}"><figcaption>${escapeHtml(p.name||`Photo ${i+1}`)}</figcaption></figure>`).join('')+'</div>'; }});
  return out || '<p class="muted">No photos attached to this report.</p>';
}
function reportHtml(){
  const summary = statusSummary();
  const exported = new Date().toLocaleString();
  const kpiHtml = REPORT_INCLUDE_OK_NOK_KPI ? reportMetric('OK vs. NOK KPI', summary.totals.okNokRate==null?'—':pct(summary.totals.okNokRate), 'OK / (OK + NOK). NA, NP, and blanks excluded.', summary.totals.NOK ? 'warn' : 'good') : '';
  const title = exportName('pdf').replace(/\.pdf$/,'');
  return `<!doctype html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>${escapeHtml(title)}</title><style>
    :root{--brand:#0f766e;--brand-dark:#115e59;--ink:#111827;--muted:#64748b;--line:#d8dee4;--soft:#f8fafc;--good:#166534;--bad:#991b1b;--warn:#92400e;}
    *{box-sizing:border-box} body{margin:0;background:#e5e7eb;color:var(--ink);font-family:Arial,Helvetica,sans-serif;line-height:1.45} .report{max-width:1120px;margin:0 auto;background:white;min-height:100vh;padding:32px} .cover{background:linear-gradient(135deg,var(--brand),var(--brand-dark));color:white;border-radius:20px;padding:30px;margin-bottom:24px;display:flex;justify-content:space-between;gap:24px;align-items:flex-start}.cover h1{font-size:34px;margin:0 0 8px}.cover p{margin:4px 0;color:#d1fae5}.brand-mark{width:74px;height:74px;border-radius:18px;background:rgba(255,255,255,.18);display:flex;align-items:center;justify-content:center;font-size:34px;font-weight:800;border:1px solid rgba(255,255,255,.25)}
    h2{margin:28px 0 10px;color:var(--brand-dark);font-size:22px;border-bottom:2px solid var(--line);padding-bottom:6px} h3{margin:20px 0 8px;color:#334155}.muted{color:var(--muted)}.dash{color:#94a3b8}.info-grid{display:grid;grid-template-columns:repeat(4,1fr);gap:10px;margin:14px 0 20px}.info-grid div{border:1px solid var(--line);border-radius:12px;padding:10px;background:var(--soft)}.info-grid span{display:block;font-size:11px;color:var(--muted);text-transform:uppercase;letter-spacing:.04em}.info-grid strong{display:block;margin-top:3px;font-size:14px}.metrics{display:grid;grid-template-columns:repeat(5,1fr);gap:12px;margin:16px 0}.r-metric{border:1px solid var(--line);border-radius:16px;padding:14px;background:var(--soft);min-height:102px}.r-metric span{display:block;color:var(--muted);font-size:12px;text-transform:uppercase;letter-spacing:.05em}.r-metric strong{display:block;font-size:28px;margin-top:7px}.r-metric small{display:block;color:var(--muted);font-size:11px;margin-top:6px}.r-metric.good{border-color:#bbf7d0;background:#f0fdf4}.r-metric.warn{border-color:#fed7aa;background:#fff7ed}.r-metric.bad{border-color:#fecaca;background:#fef2f2}.good-text{color:var(--good);font-weight:700}.bad-text{color:var(--bad);font-weight:700}.attention{background:#fff7ed}.table-scroll{overflow-x:auto;margin:10px 0 20px}table{border-collapse:collapse;width:100%;font-size:12px}th,td{border:1px solid var(--line);padding:7px 8px;text-align:left;vertical-align:top}th{background:#f1f5f9;color:#334155;font-size:11px;text-transform:uppercase;letter-spacing:.04em}.two-col{display:grid;grid-template-columns:1fr 1fr;gap:18px}.photo-grid{display:grid;grid-template-columns:repeat(3,1fr);gap:12px}.photo-grid figure{margin:0;border:1px solid var(--line);border-radius:12px;padding:8px;background:#fff}.photo-grid img{width:100%;max-height:240px;object-fit:contain;display:block}.photo-grid figcaption{font-size:11px;color:var(--muted);margin-top:6px}.footer{margin-top:30px;padding-top:12px;border-top:1px solid var(--line);font-size:11px;color:var(--muted)}.status-pill{display:inline-block;min-width:42px;text-align:center;border-radius:999px;padding:2px 8px;font-size:11px;font-weight:700;background:#e2e8f0;color:#334155}.status-ok{background:#dcfce7;color:#166534}.status-nok{background:#fee2e2;color:#991b1b}.status-na{background:#e0f2fe;color:#075985}.status-np{background:#fef9c3;color:#854d0e}.status-blank{background:#f1f5f9;color:#94a3b8}.detail-note{border-left:4px solid var(--brand);background:#f0fdfa;padding:8px 10px;border-radius:10px}.return-note{margin:0 0 14px;padding:10px 12px;border:1px solid var(--line);background:#f8fafc;border-radius:12px;color:var(--muted)}
    @media(max-width:760px){.report{padding:18px}.cover{border-radius:0;margin:-18px -18px 18px}.info-grid,.metrics,.two-col,.photo-grid{grid-template-columns:1fr}.brand-mark{display:none}table{font-size:11px}}
    @media print{body{background:white}.report{max-width:none;padding:24px}.cover{break-inside:avoid}.page-break{break-before:page}.photo-grid{grid-template-columns:repeat(2,1fr)}.return-note{display:none!important} }
  </style></head><body><main class="report">
    <p class="return-note">Report file name / PDF title: <strong>${escapeHtml(title)}</strong>. Use the app's report preview toolbar to return to the form.</p>
    <section class="cover"><div><h1>Tool Launch Report</h1><p><strong>${valueOrDash(data.info.partDescription)}</strong></p><p>SP#: ${valueOrDash(data.info.sp)} &nbsp; | &nbsp; Tool#: ${valueOrDash(data.info.tool)} &nbsp; | &nbsp; Machine: ${valueOrDash(data.info.machine)}</p><p>Exported ${escapeHtml(exported)}</p></div><div class="brand-mark">M</div></section>
    <section><h2>Program Information</h2><div class="info-grid">${reportInfoGrid()}</div></section>
    <section><h2>Executive Summary</h2><div class="metrics">${reportMetric('Completion', pct(summary.totals.completion), 'Checklist statuses entered vs. total checklist fields')}${kpiHtml}${reportMetric('OK Items', summary.totals.OK, 'Checklist status count', 'good')}${reportMetric('NOK Items', summary.totals.NOK, 'Checklist status count', summary.totals.NOK?'bad':'good')}${reportMetric('NA / NP', `${summary.totals.NA} / ${summary.totals.NP}`, 'Not applicable / not performed')}</div></section>
    <section class="two-col"><div><h2>Status by Sample</h2>${reportTable(['Sample','OK','NOK','NA','NP','Blank','OK/NOK'], stageSummaryRows(summary))}</div><div><h2>Category Summary</h2>${reportTable(['Category','OK','NOK','NA','NP','Notes','OK/NOK'], categorySummaryRows(summary))}</div></section>
    <section><h2>Open Items / Exceptions</h2>${reportTable(['Category','Item','T1','T2','T3','T4','Notes / Action'], nokRows(summary))}</section>
    <section><h2>Study Results Summary</h2>${reportTable(['Study','Result','Interpretation / Comment'], studySummaryRows())}</section>
    <section><h2>General Notes</h2>${reportTable(['Section','Notes'], noteSectionRows())}</section>
    ${detailedWorkbookHtml()}
    <section class="page-break"><h2>Images / Documentation</h2>${photoReportHtml()}</section>
    <section class="footer">Source workbook: ${escapeHtml(S.sourceWorkbook)}. Raw JSON and CSV exports remain available for detailed data analysis. KPI block controlled by REPORT_INCLUDE_OK_NOK_KPI in app.js.</section>
  </main></body></html>`;
}
let reportReturnSection = 'info';
function setReportModeButtons(isReport){
  const btn=document.getElementById('reportToggleBtn');
  if(btn) btn.textContent = isReport ? 'Form View' : 'Report View';
}
function showReportPreview(){
  reportReturnSection = current || reportReturnSection || 'info';
  if(typeof dlg !== 'undefined' && dlg.open) dlg.close();
  document.body.classList.add('report-preview-active');
  setReportModeButtons(true);
  document.getElementById('sectionNav').innerHTML='';
  app.innerHTML = `<div class="report-preview-card"><div class="report-preview-intro"><strong>Report / PDF view</strong><br>This is the customer-management report layout. Use Print / PDF to save it as a PDF, or Form View to return to data entry without closing the app.</div><div class="report-preview-toolbar"><button id="backToForm" class="secondary" type="button">Form View</button><button id="previewDownloadReport" class="primary" type="button">Download HTML Report</button><button id="previewPrintReport" class="secondary" type="button">Print / Save PDF</button></div><iframe class="report-frame" title="Tool Launch Report Preview" srcdoc="${escapeHtml(reportHtml())}"></iframe></div>`;
  window.scrollTo({top:0,behavior:'smooth'});
}
function returnToFormView(){
  current=reportReturnSection || current || 'info';
  setReportModeButtons(false);
  render({scrollTop:false});
}
function printReportWindow(){ const w=window.open('','_blank'); w.document.write(reportHtml()); w.document.close(); w.document.title = exportName('pdf').replace(/\.pdf$/,''); w.focus(); setTimeout(()=>w.print(),500); }
function clearDataFlow(){
  dlg.close();
  const exportFirst = confirm('Before clearing the form, would you like to export a backup, CSV, or report first?\n\nOK = return to Export options.\nCancel = continue to clear the form.');
  if(exportFirst){ dlg.showModal(); return; }
  if(!confirm('Are you sure you want to clear the entire form? This will remove all entries and photos saved on this phone.')) return;
  if(!confirm('Final confirmation: clear the form to blank now? This cannot be undone unless you exported a backup.')) return;
  localStorage.removeItem(STORE_KEY);
  sessionStorage.removeItem('checkSearch');
  data=defaultData();
  save();
  current='info';
  render({scrollTop:true});
}
const dlg=document.getElementById('exportDialog');
document.getElementById('exportBtn').addEventListener('click',()=>dlg.showModal());
document.getElementById('reportToggleBtn').addEventListener('click',()=>{ if(document.body.classList.contains('report-preview-active')) returnToFormView(); else showReportPreview(); });
document.getElementById('downloadJson').addEventListener('click',()=>download(exportName('json'), JSON.stringify(data,null,2),'application/json'));
document.getElementById('downloadCsv').addEventListener('click',()=>download(exportName('csv'), toCsv([['Path','Value'],...flatten(data)]),'text/csv'));
document.getElementById('downloadReport').addEventListener('click',()=>download(exportName('html'), reportHtml(),'text/html'));
document.getElementById('previewReport').addEventListener('click',()=>showReportPreview());
document.getElementById('printReport').addEventListener('click',()=>printReportWindow());
document.getElementById('importJson').addEventListener('change', e=>{ const f=e.target.files[0]; if(!f) return; const reader=new FileReader(); reader.onload=()=>{ try{ data=merge(defaultData(),JSON.parse(reader.result)); save(); dlg.close(); render({scrollTop:true}); }catch{ alert('Import failed. This does not look like a valid backup JSON file.'); } }; reader.readAsText(f); });
document.getElementById('clearData').addEventListener('click',()=>clearDataFlow());
app.addEventListener('click', e=>{
  if(e.target.id==='backToForm'){ returnToFormView(); return; }
  if(e.target.id==='previewDownloadReport'){ download(exportName('html'), reportHtml(),'text/html'); return; }
  if(e.target.id==='previewPrintReport'){ printReportWindow(); return; }
});
window.addEventListener('beforeinstallprompt', e=>{ e.preventDefault(); deferredInstallPrompt=e; document.getElementById('installBtn').classList.remove('hidden'); });
document.getElementById('installBtn').addEventListener('click', async()=>{ if(deferredInstallPrompt){ deferredInstallPrompt.prompt(); await deferredInstallPrompt.userChoice; deferredInstallPrompt=null; document.getElementById('installBtn').classList.add('hidden'); }});
if('serviceWorker' in navigator){ window.addEventListener('load',()=>navigator.serviceWorker.register('./service-worker.js').catch(()=>{})); }
render({scrollTop:true});
