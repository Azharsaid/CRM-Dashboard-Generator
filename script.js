/* DAD CRM Performance Report Generator — v2
   - Checkbox multi-select filters (cascading)
   - Logo-derived palette for charts
   - Chart labels on chart (ChartDataLabels)
   - PPTX export includes KPI tiles + charts + breakdown tables (paginated)

   Libraries used:
   - SheetJS (XLSX)
   - Chart.js + chartjs-plugin-datalabels
   - PptxGenJS
*/

(() => {
  'use strict';

  // -----------------------------
  // Theme palette (logo-inspired)
  // -----------------------------
  const THEME = {
    navy: '#0b2a4a',
    teal: '#0aa7a7',
    teal2: '#0cc2c2',
    muted: '#607186',
    bg: '#eaf3f4',
    palette: [
      '#0b2a4a', // navy
      '#0aa7a7', // teal
      '#114b7a',
      '#0cc2c2',
      '#1b6a9c',
      '#0c6f6f',
      '#2f7fb3',
      '#1b3d64',
      '#17b7b7',
      '#2aa3a3',
      '#4c88ad',
      '#2f5c7a',
    ],
  };

  // -----------------------------
  // State
  // -----------------------------
  const state = {
    rawRows: [],       // per-row parsed (not shown)
    aggRows: [],       // per customer per month aggregated
    detected: {
      sheetsParsed: 0,
      columns: [],
      warnings: [],
    },

    // Optional: Dashboard workbook (pre-calculated KPIs + coaching)
    summary: null,          // extracted from "CRM Dashboard" workbook
    summaryDataRows: [],    // parsed from Data sheet (for supervisor coaching + avg daily)

    // filters
    selected: {
      month: new Set(),
      country: new Set(),
      team: new Set(),
      rep: new Set(),
      specialty: new Set(),
    
      class: new Set(),
    },
    includePharmacy: false,
    cumulative: false,
    workDays: 20,
    activeBreakdown: 'country',

    charts: {
      specTarget: null,
      specActual: null,
      specCount: null,
      topBar: null,

      // Class & extra dashboards
      classContribution: null,
      classGauges: {},

      // Executive snapshot gauges
      snapTotalKpi: null,
      snapReportedDays: null,
      snapDailyVisitTarget: null,
      snapTargetVisits: null,
      snapCoverage: null,
      snapProperCoverage: null,
      snapCoaching: null,
      coachingAsIs: null,
      avgDailyFromDash: null,
      supervisorCoaching: null,
    },
    dropdowns: {}, // instances
  };

  // -----------------------------
  // Helpers
  // -----------------------------
  const $ = (sel) => document.querySelector(sel);
  const $$ = (sel) => Array.from(document.querySelectorAll(sel));

  // Build v11: global file reader + worker postMessage fix
  window.readFileAsArrayBuffer = async function(file){
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(reader.result);
      reader.onerror = () => reject(reader.error);
      reader.readAsArrayBuffer(file);
    });
  };


  const clamp = (n, a, b) => Math.max(a, Math.min(b, n));

  function fmtPct(x){
    if (!isFinite(x)) return '0.0%';
    return (x * 100).toFixed(1) + '%';
  }
  function fmtInt(n){
    if (!isFinite(n)) return '0';
    return Math.round(n).toLocaleString();
  }
  function fmt1(n){
    if (!isFinite(n)) return '0.0';
    return (Math.round(n * 10) / 10).toLocaleString(undefined, {minimumFractionDigits:1, maximumFractionDigits:1});
  }
  function normHeader(s){
    return String(s ?? '')
      .trim()
      .toLowerCase()
      .replace(/\s+/g,' ')
      .replace(/[^\w\s]/g,'')
      .replace(/\s/g,'');
  }

  function parseMonth(val){
    if (val == null || val === '') return 'Unknown';
    // Date object
    if (val instanceof Date && !isNaN(val.getTime())){
      const y = val.getFullYear();
      const m = String(val.getMonth() + 1).padStart(2,'0');
      return `${y}-${m}`;
    }
    const s = String(val).trim();
    // common YYYY-MM or YYYY/MM
    let m = s.match(/^(\d{4})[-\/](\d{1,2})/);
    if (m){
      const y = m[1];
      const mm = String(parseInt(m[2],10)).padStart(2,'0');
      return `${y}-${mm}`;
    }
    // Excel serial date numeric -> try interpret if big
    const num = Number(s);
    if (isFinite(num) && num > 30000 && window.XLSX?.SSF){
      try{
        const d = XLSX.SSF.parse_date_code(num);
        if (d && d.y && d.m){
          const y = String(d.y);
          const mm = String(d.m).padStart(2,'0');
          return `${y}-${mm}`;
        }
      }catch(_){}
    }
    // fallback: keep first 7 chars if it looks like YYYY-MM*
    if (/^\d{4}/.test(s) && s.length >= 7){
      return s.slice(0,7);
    }
    return s || 'Unknown';
  }

  function toNum(v){
    if (v == null || v === '') return 0;
    if (typeof v === 'number' && isFinite(v)) return v;
    const s = String(v).replace(/,/g,'').trim();
    const n = parseFloat(s);
    return isFinite(n) ? n : 0;
  }

  function uniq(arr){
    return Array.from(new Set(arr)).filter(v => v != null && v !== '');
  }

  function sortAlpha(arr){
    return arr.slice().sort((a,b)=> String(a).localeCompare(String(b), undefined, {numeric:true, sensitivity:'base'}));
  }

  function monthSort(arr){
    return arr.slice().sort((a,b)=> String(a).localeCompare(String(b)));
  }

  function normClass(v){
    const s = String(v ?? '').trim().toUpperCase();
    // Accept exact codes or strings containing the code (e.g., "HH - High/High")
    const m = s.match(/\b(HH|HM|MH|MM|ML|HL|LM|LL|LH)\b/);
    return m ? m[1] : (s || '');
  }
  function classGroupFromCode(code){
    const c = normClass(code);
    if (c === 'HH' || c === 'HM' || c === 'MH') return 'Maintain';
    if (c === 'MM' || c === 'ML') return 'Gain';
    if (c === 'HL') return 'Invest';
    if (c === 'LL' || c === 'LM' || c === 'LH') return 'Others';
    return 'Unclassified';
  }


  function isPharmacyRow({ specialty, customerType, class: cls }){
    const s = String(specialty ?? '').toLowerCase();
    const t = String(customerType ?? '').toLowerCase();
    const c = String(cls ?? '').toLowerCase();
    return s.includes('pharm') || t.includes('pharm') || c.includes('pharm');
  }

  function safeText(s, max=60){
    const x = String(s ?? '').trim();
    if (x.length <= max) return x;
    return x.slice(0, max-1) + '…';
  }

  function escapeHtml(str){
    return String(str ?? '').replace(/[&<>"']/g, (c)=>({
      '&':'&amp;',
      '<':'&lt;',
      '>':'&gt;',
      '"':'&quot;',
      "'":'&#39;'
    }[c]));
  }

  function renderLegend(chart, el){
    try{
      const host = (typeof el === 'string') ? document.getElementById(el) : el;
      if (!host || !chart || !chart.data || !chart.data.datasets || !chart.data.datasets.length) return;
      const labels = chart.data.labels || [];
      const ds = chart.data.datasets[0] || {};
      const colors = Array.isArray(ds.backgroundColor)
        ? ds.backgroundColor
        : labels.map(() => ds.backgroundColor || 'rgba(0,0,0,.2)');
      host.innerHTML = labels.map((lab, i) => {
        const c = colors[i] || 'rgba(0,0,0,.2)';
        return `<div class="leg-item" title="${escapeHtml(lab)}"><span class="sw" style="--c:${c}"></span><span class="t">${escapeHtml(lab)}</span></div>`;
      }).join('');
    }catch(_){/* noop */}
  }

  function escapeHtml(str){
    return String(str ?? '').replace(/[&<>"']/g, (c)=>({
      '&':'&amp;',
      '<':'&lt;',
      '>':'&gt;',
      '"':'&quot;',
      "'":'&#39;'
    }[c]));
  }

  function renderLegend(chart, el){
    try{
      const host = (typeof el === 'string') ? document.getElementById(el) : el;
      if (!host || !chart || !chart.data || !chart.data.datasets || !chart.data.datasets.length) return;
      const labels = chart.data.labels || [];
      const ds = chart.data.datasets[0] || {};
      const colors = (ds.backgroundColor || []).map(String);
      host.innerHTML = labels.map((l, i)=>{
        const c = colors[i] || '#cbd5e1';
        return `<div class="leg-item" title="${escapeHtml(l)}"><span class="sw" style="--c:${c}"></span><span class="t">${escapeHtml(l)}</span></div>`;
      }).join('');
    }catch(_){/* no-op */}
  }

  function closeAllDropdowns(exceptId){
    Object.entries(state.dropdowns).forEach(([id, dd]) => {
      if (id !== exceptId) dd.close();
    });
  }

  // -----------------------------
  // Custom checkbox multi-select dropdown
  // -----------------------------
  class MultiCheckDropdown{
    constructor(hostEl, {id, placeholder, getOptions, getSelected, setSelected, onChange}){
      this.hostEl = hostEl;
      this.id = id;
      this.placeholder = placeholder || 'Select';
      this.getOptions = getOptions;
      this.getSelected = getSelected;
      this.setSelected = setSelected;
      this.onChange = onChange;
      this.isOpen = false;
      this.search = '';
      this.render();
    }

    render(){
      this.hostEl.innerHTML = '';
      this.root = document.createElement('div');
      this.root.className = 'mdd';
      this.btn = document.createElement('button');
      this.btn.type = 'button';
      this.btn.className = 'mdd-btn';
      this.btn.innerHTML = `
        <span>
          <span class="mdd-title">${this.placeholder}</span>
          <span class="mdd-summary" id="sum_${this.id}"></span>
        </span>
        <span class="chev">▾</span>
      `;
      this.root.appendChild(this.btn);

      this.panel = document.createElement('div');
      this.panel.className = 'mdd-panel hidden';
      this.panel.innerHTML = `
        <div class="mdd-head">
          <input class="mdd-search" type="text" placeholder="Search…" />
          <div class="mdd-actions">
            <button type="button" class="mdd-small" data-act="all">All</button>
            <button type="button" class="mdd-small" data-act="clear">Clear</button>
          </div>
        </div>
        <div class="mdd-list"></div>
      `;
      this.root.appendChild(this.panel);
      this.hostEl.appendChild(this.root);

      this.sumEl = this.btn.querySelector(`#sum_${this.id}`);
      this.searchEl = this.panel.querySelector('.mdd-search');
      this.listEl = this.panel.querySelector('.mdd-list');

      this.btn.addEventListener('click', (e)=>{
        e.stopPropagation();
        this.toggle();
      });
      this.searchEl.addEventListener('input', ()=>{
        this.search = this.searchEl.value.trim().toLowerCase();
        this.paintList();
      });
      this.panel.addEventListener('click', (e)=>{
        const actBtn = e.target.closest('button[data-act]');
        if (actBtn){
          const act = actBtn.getAttribute('data-act');
          if (act === 'all'){
            const opts = this.getOptions();
            this.setSelected(new Set(opts));
            this.onChange?.();
            this.paint();
          }
          if (act === 'clear'){
            this.setSelected(new Set());
            this.onChange?.();
            this.paint();
          }
        }
      });

      this.paint();
    }

    paint(){
      const selected = this.getSelected();
      const opts = this.getOptions();
      // summary
      let sum = '';
      if (!selected.size) sum = 'All';
      else if (selected.size === 1) sum = safeText(Array.from(selected)[0], 26);
      else sum = `${selected.size} selected`;
      this.sumEl.textContent = sum;

      this.paintList();
    }

    paintList(){
      const selected = this.getSelected();
      const opts = this.getOptions();
      const filtered = opts.filter(v => !this.search || String(v).toLowerCase().includes(this.search));
      this.listEl.innerHTML = '';

      if (!opts.length){
        const empty = document.createElement('div');
        empty.className = 'muted tiny';
        empty.style.padding = '10px 6px';
        empty.textContent = 'No options available for this scope.';
        this.listEl.appendChild(empty);
        return;
      }

      filtered.forEach(v => {
        const row = document.createElement('label');
        row.className = 'opt';
        const checked = selected.has(v);
        row.innerHTML = `
          <input type="checkbox" ${checked ? 'checked':''} />
          <span>${safeText(v, 44)}</span>
        `;
        row.addEventListener('click', (e)=>{
          e.preventDefault();
          e.stopPropagation();
          const next = new Set(selected);
          if (next.has(v)) next.delete(v); else next.add(v);
          this.setSelected(next);
          this.onChange?.();
          this.paint(); // refresh (keeps search)
        });
        this.listEl.appendChild(row);
      });
    }

    open(){
      closeAllDropdowns(this.id);
      this.isOpen = true;
      this.panel.classList.remove('hidden');
      this.searchEl.value = this.search;
      setTimeout(()=> this.searchEl.focus(), 0);
    }
    close(){
      this.isOpen = false;
      this.panel.classList.add('hidden');
      this.search = '';
      if (this.searchEl) this.searchEl.value = '';
    }
    toggle(){
      if (this.isOpen) this.close(); else this.open();
    }
  }

  // -----------------------------
  // Parsing Excel (SheetJS)
  // -----------------------------
  function findHeaderRow(a2d){
    // Search first 10 rows for a header that includes key fields
    const max = Math.min(10, a2d.length);
    const must = ['country', 'team', 'frequency', 'visitfrequency'];
    for (let r=0; r<max; r++){
      const row = a2d[r] || [];
      const norm = row.map(normHeader);
      const score = must.reduce((acc, k) => acc + (norm.some(h => h.includes(k)) ? 1 : 0), 0);
      if (score >= 2) return r;
    }
    return 0;
  }

  function detectColumns(header){
    const map = new Map(); // canonical -> idx
    const hNorm = header.map(normHeader);

    function pick(canon, synonyms){
      for (const s of synonyms){
        const sn = normHeader(s);
        const idx = hNorm.findIndex(h => h === sn || h.includes(sn));
        if (idx !== -1){ map.set(canon, idx); return; }
      }
    }

    pick('month', ['month','period','yyyymm','monthyear','date']);
    pick('country', ['country','cntry']);
    pick('team', ['team','team name','teamname','team_name','line','sales team']);
    pick('rep', ['rep','rep name','employee','employee name','med rep','medical rep','medicalrep','medrep','mr','representative','sales rep']);
    pick('specialty', ['specialty','speciality','specialty name','speciality name','specialtyname','spec']);
    pick('customer', ['customer','customer name','hcp','hcp name','doctor','doctor name','account','account name','physician']);
    pick('customerId', ['customer id','customer code','account id','account code','hcp id','hcp code','doctor id','doctor code','sap code']);
    pick('customerType', ['customer type','account type','sub type','subtype','type','segment']);
    pick('class', ['class','customer class','classification','segment class','abc','abc class','potential class']);
    pick('target', ['frequency','target visits','target','planned frequency']);
    pick('actual', ['visit frequency','visitfrequency','actual visits','actual','visits']);

    return map;
  }

  function sheetToRows(ws){
    // get 2D array so we can locate header row
    const a2d = XLSX.utils.sheet_to_json(ws, {header:1, defval:''});
    const headerRowIdx = findHeaderRow(a2d);
    const header = a2d[headerRowIdx] || [];
    const colMap = detectColumns(header);

    // Build objects from remaining rows
    const out = [];
    const missingCritical = !colMap.has('country') || !colMap.has('target') || !colMap.has('actual');
    if (missingCritical) {
      return { rows: [], colMap, header, headerRowIdx, usable:false };
    }

    const start = headerRowIdx + 1;
    for (let r=start; r<a2d.length; r++){
      const row = a2d[r] || [];
      // skip empty-ish
      if (row.every(v => String(v ?? '').trim() === '')) continue;

      const obj = {
        month: colMap.has('month') ? parseMonth(row[colMap.get('month')]) : 'Unknown',
        country: colMap.has('country') ? String(row[colMap.get('country')] ?? '').trim() : '',
        team: colMap.has('team') ? String(row[colMap.get('team')] ?? '').trim() : '',
        rep: colMap.has('rep') ? String(row[colMap.get('rep')] ?? '').trim() : '',
        specialty: colMap.has('specialty') ? String(row[colMap.get('specialty')] ?? '').trim() : '',
        customer: colMap.has('customer') ? String(row[colMap.get('customer')] ?? '').trim() : '',
        customerId: colMap.has('customerId') ? String(row[colMap.get('customerId')] ?? '').trim() : '',
        customerType: colMap.has('customerType') ? String(row[colMap.get('customerType')] ?? '').trim() : '',
        class: (colMap.has('class')
          ? (normClass(row[colMap.get('class')]) || String(row[colMap.get('class')] ?? '').trim())
          : normClass(colMap.has('customerType') ? row[colMap.get('customerType')] : '')),
        target: toNum(row[colMap.get('target')]),
        actual: toNum(row[colMap.get('actual')]),
      };

      // skip if no meaningful dims
      if (!obj.country && !obj.team && !obj.rep && !obj.specialty && !obj.customer && !obj.customerId) continue;

      obj.isPharmacy = isPharmacyRow(obj);
      out.push(obj);
    }

    return { rows: out, colMap, header, headerRowIdx, usable:true };
  }

  function aggregateRows(rows){
    const m = new Map();
    for (const r of rows){
      const custIdRaw = (r.customerId ?? '').toString().trim();
      const custId = (custIdRaw && custIdRaw !== '0') ? custIdRaw : '';
      const custName = (r.customer ?? r.customerName ?? r.customerKey ?? '').toString().trim();
      const custKey = custId || custName || (r.customerKey ?? '').toString().trim() || 'Unknown';

      const classCode = normClass(r.classCode || r.class || r.customerType);
      const classGroup = classGroupFromCode(classCode);

      const key = [
        r.month || 'Unknown',
        r.country || 'Unknown',
        r.team || 'Unknown',
        r.rep || 'Unknown',
        r.specialty || 'Unknown',
        custKey || 'Unknown',
      ].join('||');

      if (!m.has(key)){
        m.set(key, {
          month: r.month || 'Unknown',
          country: r.country || 'Unknown',
          team: r.team || 'Unknown',
          rep: r.rep || 'Unknown',
          specialty: r.specialty || 'Unknown',
          customerKey: custKey || 'Unknown',
          customerName: custName || custKey || 'Unknown',
          customer: custName || '',
          customerId: custId || '',
          customerType: r.customerType || '',
          classCode: classCode || '',
          classGroup: classGroup || 'Unclassified',
          class: classGroup || 'Unclassified', // used for filter + breakdowns
          target: 0,
          actual: 0,
          isPharmacy: !!r.isPharmacy,
          rows: 0,
        });
      }

      const a = m.get(key);
      a.target += r.target || 0;
      a.actual += r.actual || 0;
      a.rows += 1;

      if (!a.classCode) a.classCode = classCode || '';
      if (!a.classGroup) a.classGroup = classGroup || 'Unclassified';
      if (!a.class) a.class = a.classGroup;

      // if any row marks pharmacy, keep it
      a.isPharmacy = a.isPharmacy || !!r.isPharmacy;
    }
    return Array.from(m.values());
  }

  // -----------------------------
  // Demo data
  // -----------------------------
  function loadDemo(){
    const months = ['2025-10','2025-11','2025-12'];
    const countries = ['Jordan','UAE','Oman','Qatar','Algeria'];
    const teams = ['Mixif Team','Ciprodar Team','IQR Azord Team'];
    const reps = ['Abdallah Musaffah','Aamid Ebrahim','Abdelaziz Dabbas','Abdelrahman Ahmad'];
    const specs = ['GP','Emergency','ENT','Cardiology','Dermatology','Gastroenterology','Gynaecology'];
    const rows = [];
    let id = 1000;
    for (const mo of months){
      for (const c of countries){
        for (let i=0;i<120;i++){
          const team = teams[(i + c.length) % teams.length];
          const rep = reps[(i + mo.length) % reps.length];
          const specialty = specs[(i*3) % specs.length];
          const target = 1 + (i % 4);
          const actual = Math.max(0, Math.round((target + (Math.random()*3 - 1)) * 10)/10);
          rows.push({
            month: mo,
            country: c,
            team,
            rep,
            specialty,
            customer: `HCP ${c}-${i+1}`,
            customerId: String(id++),
            customerType: 'Doctor',
            target,
            actual,
            isPharmacy: false,
          });
        }
      }
    }
    state.rawRows = rows;
    state.aggRows = aggregateRows(rows);
    state.detected = {sheetsParsed: 1, columns: ['month','country','team','rep','specialty','customer','customerId','target','actual'], warnings: []};
    goDashboard();
        btnGen.disabled = false;
        btnGen.classList.remove('is-busy');
  }

  // -----------------------------
  // Scoping / filtering
  // -----------------------------
  const DIM_KEYS = ['month','country','team','rep','specialty','class'];

  // Exclude Jordan Sales Team from ALL dashboards (as requested)
  function isExcludedTeam(teamVal){
    const t = normDimVal(teamVal);
    if (!t) return false;
    // Handles: "JOR_Sales_Team", "Jor Sales Team", "Jordan Sales Team", etc.
    return (
      t === 'jor sales team' ||
      t === 'jor sales' ||
      t.includes('jor sales') ||
      t.includes('jordan sales team')
    );
  }

  function isExcludedPivotCountry(countryVal){
    const c = normDimVal(countryVal);
    if (!c) return false;
    // Exclude "Jordan Sales" country section from the pivot workbook
    return c === 'jordan sales' || c.includes('jordan sales');
  }


  function getScopeRows(omitDim=null){
    let rows = state.aggRows.slice();

    if (!state.includePharmacy) rows = rows.filter(r => !r.isPharmacy);
    rows = rows.filter(r => !isExcludedTeam(r.team));

    // If cumulative enabled: we interpret "cumulative up to latest selected month"
    // If no month selected, cumulative behaves like "all months"
    let selectedMonths = Array.from(state.selected.month);
    if (state.cumulative && selectedMonths.length){
      const latest = selectedMonths.slice().sort().pop();
      rows = rows.filter(r => String(r.month) <= String(latest));
      // In cumulative mode, keep month filter selection for UI summary, but scope includes all months up to latest.
    } else {
      // normal month filter
      if (omitDim !== 'month' && state.selected.month.size){
        rows = rows.filter(r => state.selected.month.has(r.month));
      }
    }

    if (omitDim !== 'country' && state.selected.country.size){
      rows = rows.filter(r => state.selected.country.has(r.country));
    }
    if (omitDim !== 'team' && state.selected.team.size){
      rows = rows.filter(r => state.selected.team.has(r.team));
    }
    if (omitDim !== 'rep' && state.selected.rep.size){
      rows = rows.filter(r => state.selected.rep.has(r.rep));
    }
    if (omitDim !== 'specialty' && state.selected.specialty.size){
      rows = rows.filter(r => state.selected.specialty.has(r.specialty));
    }

    if (omitDim !== 'class' && state.selected.class.size){
      rows = rows.filter(r => state.selected.class.has(r.class));
    }

    return rows;
  }

  function getOptionsForDim(dim){
    const rows = getScopeRows(dim); // omit self to allow cross-filter
    const vals = uniq(rows.map(r => r[dim]));
    if (dim === 'month') return monthSort(vals);
    return sortAlpha(vals);
  }

  function getMonthsInScope(rows){
    // For avg daily visits, months = unique months actually in the scoped dataset
    const ms = uniq(rows.map(r => r.month));
    return ms.length || 1;
  }

  function groupCustomer(rows){
    // group by customer assignment within scope (month + rep) so targets remain consistent
    const m = new Map();
    for (const r of rows){
      const custIdRaw = (r.customerId ?? '').toString().trim();
      const custId = (custIdRaw && custIdRaw !== '0') ? custIdRaw : '';
      const custName = (r.customer ?? r.customerName ?? r.customerKey ?? '').toString().trim();
      const custKey = custId || custName || (r.customerKey ?? '').toString().trim() || 'Unknown';

      const key = [r.month || 'Unknown', r.country || 'Unknown', r.team || 'Unknown', r.rep || 'Unknown', custKey].join('||');

      if (!m.has(key)){
        const classCode = (r.classCode || '').toString().trim() || normClass(r.rawClass || '');
        const classGroup = (r.classGroup || r.class || '').toString().trim() || classGroupFromCode(classCode);
        m.set(key, {
          month: r.month || 'Unknown',
          country: r.country || 'Unknown',
          team: r.team || 'Unknown',
          rep: r.rep || 'Unknown',
          customerKey: custKey,
          customerName: custName || custKey,
          target: 0,
          actual: 0,
          specialty: r.specialty || 'Unknown',
          classCode: classCode || '',
          classGroup: classGroup || 'Unclassified',
        });
      }

      const a = m.get(key);
      a.target += r.target || 0;
      a.actual += r.actual || 0;

      if (!a.classCode){
        a.classCode = (r.classCode || '').toString().trim() || normClass(r.rawClass || r.customerType || '');
        a.classGroup = (r.classGroup || r.class || '').toString().trim() || classGroupFromCode(a.classCode);
      }
    }
    return Array.from(m.values());
  }

  function calcKPIs(rows){
    const customers = groupCustomer(rows);
    const totalCustomers = customers.length;

    const totalTarget = customers.reduce((s,c)=> s + (c.target||0), 0);
    const totalActual = customers.reduce((s,c)=> s + (c.actual||0), 0);
    const totalCapped = customers.reduce((s,c)=> s + Math.min(c.actual||0, c.target||0), 0);

    const visited = customers.filter(c => (c.actual||0) >= 1).length;
    const properTargetDelivered = customers.reduce((s,c)=> s + ((c.actual||0) >= (c.target||0) ? (c.target||0) : 0), 0);

    const below = customers.filter(c => (c.actual||0) < (c.target||0)).length;
    const above = customers.filter(c => (c.actual||0) > (c.target||0)).length;

    const coverage = totalCustomers ? visited / totalCustomers : 0;
    const achievementCapped = totalTarget ? totalCapped / totalTarget : 0;
    const properCoverage = totalTarget ? properTargetDelivered / totalTarget : 0;

    const monthsInScope = getMonthsInScope(rows);
    const denomDays = Math.max(1, state.workDays) * monthsInScope;
    const avgDaily = denomDays ? totalActual / denomDays : 0;

    return {
      totalCustomers,
      visited,
      coverage,
      totalTarget,
      totalActual,
      totalCapped,
      properTargetDelivered,
      properCoverage,
      achievementCapped,
      below,
      above,
      belowPct: totalCustomers ? below/totalCustomers : 0,
      abovePct: totalCustomers ? above/totalCustomers : 0,
      monthsInScope,
    };
  }

  
function calcBreakdown(dim){
    const rows = getScopeRows(null);

    // 1) RAW breakdown (kept for customers + below/above, and as fallback)
    const rawGroup = new Map();
    for (const r of rows){
      const k = r[dim] || 'Unknown';
      if (!rawGroup.has(k)) rawGroup.set(k, []);
      rawGroup.get(k).push(r);
    }

    const rawItems = new Map();
    for (const [k, arr] of rawGroup.entries()){
      const kpis = calcKPIs(arr);
      rawItems.set(k, {
        dim: k,
        customers: kpis.totalCustomers,
        coverage: kpis.coverage,
        proper: kpis.properCoverage,
        target: kpis.totalTarget,
        actual: kpis.totalActual,
        capped: kpis.totalCapped,
        ach: kpis.achievementCapped,
        below: kpis.belowPct,
        above: kpis.abovePct,
      });
    }

    // 2) PIVOT breakdown (used for core numbers to match CRM Dashboard workbook exactly)
    const pivotItems = getPivotBreakdown(dim); // Map(key -> {coverage, proper, target, actual, capped, ach, ...})
    const pivotByNorm = new Map();
    for (const [k, v] of pivotItems.entries()){
      pivotByNorm.set(normDimVal(k), v);
    }

    const keys = new Set();
    for (const k of rawItems.keys()) keys.add(k);
    for (const k of pivotItems.keys()) keys.add(k);

    const out = [];
    for (const k of keys){
      const raw = rawItems.get(k);
      const pv = pivotByNorm.get(normDimVal(k)) || null;

      const base = raw ? { ...raw } : {
        dim: k,
        customers: 0,
        coverage: 0,
        proper: 0,
        target: 0,
        actual: 0,
        capped: 0,
        ach: 0,
        below: 0,
        above: 0,
      };

      // Override core fields from pivot (so the table matches the KPI cards / Executive Snapshot)
      if (pv){
        base.coverage = pv.coverage;
        base.proper = pv.proper;
        base.target = pv.target;
        base.actual = pv.actual;
        base.capped = pv.capped;
        base.ach = pv.ach;
      }

      out.push(base);
    }

    // sort by achievement desc then target desc
    out.sort((a,b)=> (b.ach - a.ach) || (b.target - a.target) || String(a.dim).localeCompare(String(b.dim)));
    return out;
  }

  // -----------------------------
  // KPI Cards (infographic style)
  // -----------------------------
  function kpiRingClass(p){
    if (!isFinite(p)) return 'bad';
    if (p >= 0.85) return 'good';
    if (p >= 0.70) return 'warn';
    return 'bad';
  }

  function ringSvg(pct, displayPct=null){
    const r = 18;
    const c = 2 * Math.PI * r;
    const p = clamp(pct, 0, 1);
    const dash = c * p;
    const gap = c - dash;

    const shown = (()=> {
      const v = (displayPct == null ? pct : displayPct);
      if (!isFinite(v)) return 0;
      return Math.round(v * 100);
    })();

    const klass = kpiRingClass(p);

    return `
      <svg class="ring" viewBox="0 0 44 44" aria-hidden="true">
        <defs>
          <linearGradient id="ringGrad" x1="0" x2="1">
            <stop offset="0" stop-color="${THEME.navy}"></stop>
            <stop offset="1" stop-color="${THEME.teal}"></stop>
          </linearGradient>
        </defs>
        <circle class="bg" cx="22" cy="22" r="${r}" stroke-width="6" fill="none"></circle>
        <circle class="fg ${klass}" cx="22" cy="22" r="${r}" stroke-width="6" fill="none"
          stroke-linecap="round"
          stroke-dasharray="${dash} ${gap}"
          transform="rotate(-90 22 22)"></circle>
        <text x="22" y="25" text-anchor="middle">${shown}%</text>
      </svg>
    `;
  }

  function kpiIcon(name){
    // tiny inline SVG icons
    const icons = {
      coverage: '<path fill="currentColor" d="M12 2a10 10 0 1 0 10 10A10 10 0 0 0 12 2Zm-1 14-4-4 1.4-1.4L11 13.2l4.6-4.6L17 10Z"/>',
      proper: '<path fill="currentColor" d="M12 2a10 10 0 1 0 10 10A10 10 0 0 0 12 2Zm5 8h-2.2a3.8 3.8 0 0 1-3.8 3.8V16h2v2H9v-2h2v-2.2A3.8 3.8 0 0 1 7.2 10H5V8h2.2A3.8 3.8 0 0 1 11 4.2V2h2v2.2A3.8 3.8 0 0 1 16.8 8H19Z"/>',
      ach: '<path fill="currentColor" d="M12 3 2 9l10 6 10-6-10-6Zm0 8.2L5.6 9 12 5.8 18.4 9 12 11.2ZM4 12v7l8 4 8-4v-7l-8 4-8-4Z"/>',
      daily: '<path fill="currentColor" d="M7 2v2H5a2 2 0 0 0-2 2v2h18V6a2 2 0 0 0-2-2h-2V2h-2v2H9V2H7Zm14 8H3v10a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2V10Zm-4 4h2v2h-2v-2ZM7 14h2v2H7v-2Z"/>',
      below: '<path fill="currentColor" d="M12 2a10 10 0 1 0 10 10A10 10 0 0 0 12 2Zm1 5v6.6l2.3-2.3 1.4 1.4-4.7 4.7-4.7-4.7 1.4-1.4 2.3 2.3V7h2Z"/>',
      above: '<path fill="currentColor" d="M12 2a10 10 0 1 0 10 10A10 10 0 0 0 12 2Zm-1 15v-6.6l-2.3 2.3-1.4-1.4 4.7-4.7 4.7 4.7-1.4 1.4-2.3-2.3V17h-2Z"/>',

      // Reuse icons for dashboard-only KPIs
      reported: '<path fill="currentColor" d="M7 2v2H5a2 2 0 0 0-2 2v2h18V6a2 2 0 0 0-2-2h-2V2h-2v2H9V2H7Zm14 8H3v10a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2V10Zm-4 4h2v2h-2v-2ZM7 14h2v2H7v-2Z"/>',
      target: '<path fill="currentColor" d="M12 2a10 10 0 1 0 10 10A10 10 0 0 0 12 2Zm4.2 6.6-5.1 5.1-2.3-2.3 1.4-1.4.9.9 3.7-3.7 1.4 1.4Z"/>',
      coach: '<path fill="currentColor" d="M12 12a4 4 0 1 0-4-4 4 4 0 0 0 4 4Zm7 10v-1a5 5 0 0 0-5-5H10a5 5 0 0 0-5 5v1h2v-1a3 3 0 0 1 3-3h4a3 3 0 0 1 3 3v1Z"/>',
      total: '<path fill="currentColor" d="M12 2 9 8l-7 .6 5.3 4.5L5.6 20 12 16.8 18.4 20l-1.7-6.9L22 8.6 15 8l-3-6Z"/>'
    };
    return `<svg viewBox="0 0 24 24" width="22" height="22" aria-hidden="true">${icons[name] || ''}</svg>`;
  }

  
  function renderKPIs(kpis){
    const grid = $('#kpisGrid');
    if (!grid) return;

    const hasDash = !!kpis.pivotHeader;
    const dash = kpis.pivotHeader || null;

    const items = [
      {
        key: 'total',
        name: 'Total KPI %',
        value: hasDash ? fmtPct(dash.totalKpi) : fmtPct((kpis.coverage + kpis.properCoverage + kpis.achievementCapped) / 3),
        sub: hasDash ? 'Average of: Reported Days, Daily Target, Target Visits, Coverage, Proper, Coaching' : 'Fallback (raw CRM KPIs)',
        ring: hasDash ? ringSvg(dash.totalKpi, dash.totalKpi) : ringSvg((kpis.coverage + kpis.properCoverage + kpis.achievementCapped) / 3),
        icon: kpiIcon('total'),
        bar: hasDash ? clamp(dash.totalKpi,0,1) : clamp((kpis.coverage + kpis.properCoverage + kpis.achievementCapped) / 3,0,1),
        help: 'Excel-aligned total KPI (Dashboard Data sheet).',
      },
      {
        key: 'reported',
        name: 'Reported Days %',
        value: hasDash ? fmtPct(dash.reportedDays) : '—',
        sub: hasDash ? `Reported ${fmtInt(Math.max(0,(dash.targetWD||0)-(dash.nonReported||0)))} / ${fmtInt(dash.targetWD||0)}` : 'Requires Dashboard workbook',
        ring: hasDash ? ringSvg(dash.reportedDays, dash.reportedDays) : ringSvg(0),
        icon: kpiIcon('reported'),
        bar: hasDash ? dash.reportedDays : 0,
        help: '(Target WD − Non‑reported) ÷ Target WD.',
      },
      {
        key: 'avgdaily',
        name: 'Avg Daily Visits',
        value: hasDash ? fmt1(dash.avgDaily) : fmt1((kpis.totalActual / (Math.max(1,state.workDays) * Math.max(1,kpis.monthsInScope)))),
        sub: hasDash ? 'ΣGrand Total ÷ ΣVisit Days (Dashboard Data)' : 'Total actual ÷ (work days × months)',
        ring: hasDash ? ringSvg(dash.dailyVisitTargetAchv, dash.dailyVisitTargetAchv) : ringSvg(0),
        icon: kpiIcon('daily'),
        bar: hasDash ? clamp(dash.dailyVisitTargetAchv,0,1) : 0,
        help: 'Average daily visits number (not a %).',
      },
      {
        key: 'dailytarget',
        name: 'Daily Visits Target Achv',
        value: hasDash ? fmtPct(dash.dailyVisitTargetAchv) : '—',
        sub: hasDash ? `Avg(Avg Daily) ${fmt1(dash.avgDailyMean||0)} / Avg(Target) ${fmt1(dash.dailyTargetAvg||0)}` : 'Requires Dashboard workbook',
        ring: hasDash ? ringSvg(dash.dailyVisitTargetAchv, dash.dailyVisitTargetAchv) : ringSvg(0),
        icon: kpiIcon('target'),
        bar: hasDash ? dash.dailyVisitTargetAchv : 0,
        help: 'Ratio of averages: Avg(Avg Daily Visit Per Visit Days) ÷ Avg(Daily Visit Target).',
      },
      {
        key: 'targetvisits',
        name: 'Target Visits Achv',
        value: hasDash ? fmtPct(dash.targetVisitsAchv) : fmtPct(kpis.achievementCapped),
        sub: hasDash ? `Done ${fmtInt(dash.cappedVisits||0)} / Target ${fmtInt(dash.targetVisits||0)}` : `Capped ${fmtInt(kpis.totalCapped)} / Target ${fmtInt(kpis.totalTarget)}`,
        ring: hasDash ? ringSvg(dash.targetVisitsAchv, dash.targetVisitsAchv) : ringSvg(kpis.achievementCapped),
        icon: kpiIcon('ach'),
        bar: hasDash ? clamp(dash.targetVisitsAchv,0,1) : clamp(kpis.achievementCapped,0,1),
        help: 'Target visits done ÷ target visits (Dashboard Data).',
      },
      {
        key: 'coverage',
        name: 'Coverage %',
        value: hasDash ? fmtPct(dash.coverage) : fmtPct(kpis.coverage),
        sub: hasDash ? `Visited ${fmtInt(dash.visitedCustomers||0)} / ${fmtInt(dash.targetCustomers||0)}` : `Visited ${fmtInt(kpis.visited)} / ${fmtInt(kpis.totalCustomers)}`,
        ring: hasDash ? ringSvg(dash.coverage, dash.coverage) : ringSvg(kpis.coverage),
        icon: kpiIcon('coverage'),
        bar: hasDash ? dash.coverage : kpis.coverage,
        help: 'Customers visited at least once ÷ total customers.',
      },
      {
        key: 'proper',
        name: 'Proper Coverage %',
        value: hasDash ? fmtPct(dash.properCoverage) : fmtPct(kpis.properCoverage),
        sub: hasDash ? `Fully covered ${fmtInt(dash.fullyCoveredCustomers||0)} / ${fmtInt(dash.targetCustomers||0)}` : `Proper target delivered ${fmtInt(kpis.properTargetDelivered)} / ${fmtInt(kpis.totalTarget)}`,
        ring: hasDash ? ringSvg(dash.properCoverage, dash.properCoverage) : ringSvg(kpis.properCoverage),
        icon: kpiIcon('proper'),
        bar: hasDash ? dash.properCoverage : kpis.properCoverage,
        help: 'Fully covered customers ÷ target customers (Dashboard Data).',
      },
      {
        key: 'coach',
        name: 'Coaching Achv',
        value: hasDash ? fmtPct(dash.coachingAchv) : '—',
        sub: hasDash ? `Coached ${fmtInt(dash.coached||0)} / Target ${fmtInt(dash.targetCoached||0)}` : 'Requires Dashboard workbook',
        ring: hasDash ? ringSvg(dash.coachingAchv, dash.coachingAchv) : ringSvg(0),
        icon: kpiIcon('coach'),
        bar: hasDash ? clamp(dash.coachingAchv,0,1) : 0,
        help: 'Coached ÷ Target coached visits (Dashboard Data).',
      },
      {
        key: 'below',
        name: 'Below visits %',
        value: fmtPct(kpis.belowPct),
        sub: `Below ${fmtInt(kpis.below)} / ${fmtInt(kpis.totalCustomers)}`,
        ring: ringSvg(kpis.belowPct, kpis.belowPct),
        icon: kpiIcon('below'),
        bar: kpis.belowPct,
        help: 'Customers with Actual < Target ÷ total customers (CRM raw).',
      },
      {
        key: 'above',
        name: 'Above visits %',
        value: fmtPct(kpis.abovePct),
        sub: `Above ${fmtInt(kpis.above)} / ${fmtInt(kpis.totalCustomers)}`,
        ring: ringSvg(kpis.abovePct, kpis.abovePct),
        icon: kpiIcon('above'),
        bar: kpis.abovePct,
        help: 'Customers with Actual > Target ÷ total customers (CRM raw).',
      },
    ];

    grid.innerHTML = '';
    items.forEach(it => {
      const el = document.createElement('div');
      el.className = 'card kpi';
      const barW = Math.round(clamp(it.bar, 0, 1) * 100);
      el.innerHTML = `
        <div class="kpi-icon" aria-hidden="true">${it.icon}</div>
        <div class="kpi-main">
          <div class="kpi-title">${safeText(it.name)} <span class="hint" title="${safeText(it.help)}">?</span></div>
          <div class="kpi-value">${it.value}</div>
          <div class="kpi-bar" aria-hidden="true"><span style="width:${barW}%"></span></div>
          <div class="kpi-sub">${it.sub}</div>
        </div>
        <div class="kpi-right">${it.ring}</div>
      `;
      grid.appendChild(el);
    });
  }


// -----------------------------
  // Charts (Chart.js)
  // -----------------------------
  function destroyChart(ch){
    if (ch && typeof ch.destroy === 'function') ch.destroy();
  }


  // --------- Small helpers for gauges & center text ----------
  const CenterTextPlugin = {
    id: 'centerText',
    afterDraw(chart, args, pluginOptions){
      const text = pluginOptions?.text;
      if (!text) return;
      const { ctx, chartArea } = chart;
      if (!chartArea) return;
      const x = (chartArea.left + chartArea.right) / 2;
      const y = (chartArea.top + chartArea.bottom) / 2;
      ctx.save();
      ctx.fillStyle = pluginOptions?.color || THEME.navy;
      const fontSize = pluginOptions?.fontSize || 18;
      ctx.font = `900 ${fontSize}px Inter, system-ui, -apple-system, Segoe UI, Arial`;
      ctx.textAlign = 'center';
      ctx.textBaseline = 'middle';
      ctx.fillText(text, x, y);
      ctx.restore();
    }
  };

  function makeGaugeDoughnut(canvas, pct, color, centerText, subText){
    const p = clamp(pct, 0, 1);
    return new Chart(canvas, {
      type: 'doughnut',
      data: {
        labels: ['Achieved', 'Remaining'],
        datasets: [{
          data: [p, 1 - p],
          backgroundColor: [color || THEME.teal, 'rgba(11,42,74,.08)'],
          borderWidth: 0,
          hoverOffset: 2,
        }]
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        cutout: '72%',
        plugins: {
          legend: { display: false },
          tooltip: {
            callbacks: {
              label: (ctx)=> {
                const v = ctx.raw ?? 0;
                return ctx.dataIndex === 0 ? ` Achieved: ${(v*100).toFixed(1)}%` : ` Remaining: ${(v*100).toFixed(1)}%`;
              }
            }
          },
          datalabels: { display: false },
          centerText: { text: centerText || `${Math.round(p*100)}%`, fontSize: 18, color: THEME.navy }
        }
      },
      plugins: [CenterTextPlugin]
    });
  }

  function setText(id, text){
    const el = document.getElementById(id);
    if (el) el.textContent = text;
  }

  function monthLabelToYYYYMM(label){
    const s = String(label || '').trim();
    const m = s.match(/^([A-Za-z]{3,})\s*(\d{4})/);
    if (!m) return null;
    const mon = m[1].slice(0,3).toLowerCase();
    const y = parseInt(m[2], 10);
    const map = { jan:1,feb:2,mar:3,apr:4,may:5,jun:6,jul:7,aug:8,sep:9,oct:10,nov:11,dec:12 };
    const mm = map[mon];
    if (!mm || !y) return null;
    return `${y}-${String(mm).padStart(2,'0')}`;
  }

  function yyyymmToMonTab(yyyymm){
    const s = String(yyyymm || '').trim();
    const m = s.match(/^(\d{4})-(\d{2})/);
    if (!m) return null;
    const mm = parseInt(m[2],10);
    const names = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
    return names[mm-1] || null;
  }


  function commonDoughnutOptions(){
    return {
      responsive: true,
      maintainAspectRatio: false,
      plugins: {
        legend: { position: 'bottom', labels: { boxWidth: 10, boxHeight: 10, usePointStyle:true } },
        tooltip: {
          callbacks: {
            label: (ctx) => {
              const v = ctx.raw ?? 0;
              const total = ctx.chart.data.datasets[0].data.reduce((s,x)=>s+(+x||0),0) || 1;
              const pct = (v / total) * 100;
              return ` ${ctx.label}: ${fmtInt(v)} (${pct.toFixed(1)}%)`;
            }
          }
        },
        datalabels: {
          color: THEME.navy,
          font: { weight: '900', size: 10 },
          formatter: (v, ctx) => {
            const total = ctx.chart.data.datasets[0].data.reduce((s,x)=>s+(+x||0),0) || 1;
            const pct = (v / total) * 100;
            // show label only if >= 3%
            if (pct < 3) return '';
            return `${pct.toFixed(0)}%`;
          }
        }
      },
      cutout: '62%',
    };
  }

  function commonBarOptions(){
    return {
      responsive: true,
      maintainAspectRatio: false,
      scales: {
        x: { ticks: { color: THEME.muted, font:{weight:'700'} }, grid:{color:'rgba(11,42,74,.06)'} },
        y: { beginAtZero: true, max: 100, ticks: { callback: (v)=> v+'%', color: THEME.muted, font:{weight:'700'} }, grid:{color:'rgba(11,42,74,.06)'} },
      },
      plugins: {
        legend: { display:false },
        tooltip: { callbacks: { label: (ctx)=> ` ${ctx.label}: ${ctx.raw.toFixed(1)}%` } },
        datalabels: {
          anchor: 'end',
          align: 'end',
          color: THEME.navy,
          font: { weight:'900', size: 10 },
          formatter: (v)=> `${v.toFixed(0)}%`,
        }
      }
    };
  }

  // --------- Class Analysis ----------
  function calcClassGroupStats(scopeRows){
    const customers = groupCustomer(scopeRows);
    const totalCustomers = customers.length;

    const defs = [
      { key: 'maintain', name: 'Maintain', codes: ['HH','HM','MH'] },
      { key: 'gain', name: 'Gain', codes: ['MM','ML'] },
      { key: 'invest', name: 'Invest', codes: ['HL'] },
      { key: 'others', name: 'Others', codes: ['LL','LM','LH'] },
    ];

    const groups = defs.map(d => {
      const codeSet = new Set(d.codes);
      const inGroup = customers.filter(c => codeSet.has(normClass(c.classCode)));
      const count = inGroup.length;
      const target = inGroup.reduce((s,c)=> s + (c.target||0), 0);
      const capped = inGroup.reduce((s,c)=> s + Math.min(c.actual||0, c.target||0), 0);
      const contribution = totalCustomers ? (count / totalCustomers) : 0;
      const achievement = target ? (capped / target) : 0;
      return { ...d, count, target, capped, contribution, achievement };
    });

    const classified = groups.reduce((s,g)=> s + g.count, 0);
    const unclassified = Math.max(0, totalCustomers - classified);

    return { totalCustomers, groups, unclassified };
  }

  function renderClassPanel(scopeRows){
    const grid = document.getElementById('classGrid');
    const note = document.getElementById('classNote');
    if (!grid || !note) return;

    const s = calcClassGroupStats(scopeRows);
    grid.innerHTML = '';

    if (!s.totalCustomers){
      note.textContent = 'No customers in the current scope.';
      return;
    }

    for (const g of s.groups){
      const el = document.createElement('div');
      el.className = 'class-tile';
      el.innerHTML = `
        <div class="class-name">${safeText(g.name)}</div>
        <div class="class-codes">${safeText(g.codes.join(', '))}</div>
        <div class="class-metrics">
          <div class="class-metric">
            <div class="label">Contribution</div>
            <div class="value">${fmtPct(g.contribution)}</div>
          </div>
          <div class="class-metric">
            <div class="label">Target Ach. (Capped)</div>
            <div class="value">${fmtPct(g.achievement)}</div>
          </div>
        </div>
        <div class="class-sub">${fmtInt(g.count)} customers • ${fmtInt(g.capped)} capped visits / ${fmtInt(g.target)} target</div>
      `;
      grid.appendChild(el);
    }


    // Build pie + gauge visuals (v14)
    renderClassContributionAndGauges(s);

    if (s.unclassified){
      note.textContent = `${fmtInt(s.unclassified)} customers are outside these groups or have missing/unknown class.`;
    }else{
      note.textContent = '';
    }
  }



  function renderClassContributionAndGauges(stats){
    const canvas = document.getElementById('chartClassContribution');
    const gaugeHost = document.getElementById('classGaugeGrid');
    if (!canvas || !gaugeHost) return;

    const labels = stats.groups.map(g => g.name);
    const counts = stats.groups.map(g => g.count);
    const colors = labels.map((_,i)=> THEME.palette[i % THEME.palette.length]);

    destroyChart(state.charts.classContribution);
    state.charts.classContribution = new Chart(canvas, {
      type: 'doughnut',
      data: {
        labels,
        datasets: [{
          data: counts,
          backgroundColor: colors,
          borderWidth: 1,
          borderColor: 'rgba(255,255,255,.92)',
        }]
      },
      options: {
        ...commonDoughnutOptions(),
        plugins: {
          ...commonDoughnutOptions().plugins,
          tooltip: {
            callbacks: {
              label: (ctx)=>{
                const v = ctx.raw ?? 0;
                const total = counts.reduce((s,x)=>s+(+x||0),0) || 1;
                return ` ${ctx.label}: ${fmtInt(v)} customers (${((v/total)*100).toFixed(1)}%)`;
              }
            }
          }
        }
      },
      plugins: [ChartDataLabels],
    });

    // Gauges (achievement per group)
    try{
      Object.values(state.charts.classGauges || {}).forEach(ch => destroyChart(ch));
    }catch(_){}
    state.charts.classGauges = {};
    gaugeHost.innerHTML = '';

    stats.groups.forEach((g,i)=>{
      const card = document.createElement('div');
      card.className = 'gauge-card';
      card.innerHTML = `
        <div class="gauge-title">${safeText(g.name, 18)}</div>
        <div class="gauge-wrap"><canvas></canvas></div>
        <div class="gauge-sub">${fmtInt(g.count)} cust • ${fmtInt(g.capped)} capped / ${fmtInt(g.target)} target</div>
      `;
      gaugeHost.appendChild(card);
      const cv = card.querySelector('canvas');
      state.charts.classGauges[g.key] = makeGaugeDoughnut(cv, g.achievement, colors[i], `${Math.round(g.achievement*100)}%`);
    });
  }


  function buildSpecCharts(rows){
    const customers = groupCustomer(rows);
    const totalCustomers = customers.length || 1;

    // Target by specialty
    const bySpecTarget = new Map();
    const bySpecCapped = new Map();
    const bySpecCust = new Map();

    for (const r of rows){
      const spec = r.specialty || 'Unknown';
      bySpecTarget.set(spec, (bySpecTarget.get(spec)||0) + (r.target||0));
      bySpecCapped.set(spec, (bySpecCapped.get(spec)||0) + Math.min(r.actual||0, r.target||0));
      // customer count by specialty using scoped customer key
      const custIdRaw = (r.customerId ?? '').toString().trim();
      const custId = (custIdRaw && custIdRaw !== '0') ? custIdRaw : '';
      const custName = (r.customer ?? r.customerName ?? r.customerKey ?? '').toString().trim();
      const custKey = custId || custName || (r.customerKey ?? '').toString().trim() || 'Unknown';
      const ck = [spec, r.month || 'Unknown', r.country || 'Unknown', r.team || 'Unknown', r.rep || 'Unknown', custKey].join('||');
      bySpecCust.set(ck, spec); // unique pair
    }

    const specCustCounts = new Map();
    for (const spec of bySpecCust.values()){
      specCustCounts.set(spec, (specCustCounts.get(spec)||0) + 1);
    }

    const labels = sortAlpha(uniq(rows.map(r => r.specialty || 'Unknown')));
    const colors = labels.map((_,i)=> THEME.palette[i % THEME.palette.length]);

    // Chart 1
    destroyChart(state.charts.specTarget);
    state.charts.specTarget = new Chart($('#chartSpecTarget'), {
      type: 'doughnut',
      data: { labels, datasets: [{ data: labels.map(l => bySpecTarget.get(l) || 0), backgroundColor: colors, borderWidth: 1, borderColor: 'rgba(255,255,255,.9)' }] },
      options: commonDoughnutOptions(),
      plugins: [ChartDataLabels],
    });

    // Chart 2
    destroyChart(state.charts.specActual);
    state.charts.specActual = new Chart($('#chartSpecActualCapped'), {
      type: 'doughnut',
      data: { labels, datasets: [{ data: labels.map(l => bySpecCapped.get(l) || 0), backgroundColor: colors, borderWidth: 1, borderColor: 'rgba(255,255,255,.9)' }] },
      options: commonDoughnutOptions(),
      plugins: [ChartDataLabels],
    });

    // Chart 3
    destroyChart(state.charts.specCount);
    state.charts.specCount = new Chart($('#chartSpecCount'), {
      type: 'doughnut',
      data: { labels, datasets: [{ data: labels.map(l => specCustCounts.get(l) || 0), backgroundColor: colors, borderWidth: 1, borderColor: 'rgba(255,255,255,.9)' }] },
      options: {
        ...commonDoughnutOptions(),
        plugins: {
          ...commonDoughnutOptions().plugins,
          tooltip: {
            callbacks: {
              label: (ctx) => {
                const v = ctx.raw ?? 0;
                const pct = (v / totalCustomers) * 100;
                return ` ${ctx.label}: ${fmtInt(v)} customers (${pct.toFixed(1)}%)`;
              }
            }
          },
        },
      },
      plugins: [ChartDataLabels],
    });

    // Render legends (HTML)
    renderLegend(state.charts.specTarget, "legendSpecTarget");
    renderLegend(state.charts.specActual, "legendSpecCapped");
    renderLegend(state.charts.specCount, "legendSpecCount");

  }

  function buildTopBarChart(rows, dim){
    const items = calcBreakdown(dim);
    const top = items.slice(0, 8);
    const labels = top.map(x => safeText(x.dim, 16));
    const data = top.map(x => x.ach * 100);

    destroyChart(state.charts.topBar);
    state.charts.topBar = new Chart($('#chartTopBar'), {
      type: 'bar',
      data: {
        labels,
        datasets: [{
          data,
          backgroundColor: data.map((_,i)=> THEME.palette[(i+1) % THEME.palette.length]),
          borderRadius: 10,
        }]
      },
      options: commonBarOptions(),
      plugins: [ChartDataLabels],
    });
  }

  // -----------------------------
  // Breakdown Table
  // -----------------------------
  function renderBreakdownTable(dim){
    const table = $('#breakTable');
    const thead = table.querySelector('thead');
    const tbody = table.querySelector('tbody');
    const items = calcBreakdown(dim);

    const dimLabel = ({
      country: 'Country',
      team: 'Team',
      rep: 'Med Rep',
      specialty: 'Specialty'
    })[dim] || 'Item';

    thead.innerHTML = `
      <tr>
        <th>${dimLabel}</th>
        <th class="num">Customers</th>
        <th class="pct">Coverage %</th>
        <th class="pct">Proper Cov %</th>
        <th class="num">Target</th>
        <th class="num">Grand Total</th>
        <th class="num">Target Visits Done</th>
        <th class="pct">Achievement %</th>
        <th class="pct">Below %</th>
        <th class="pct">Above %</th>
      </tr>
    `;

    tbody.innerHTML = items.map(x => `
      <tr>
        <td class="dim">${safeText(x.dim, 38)}</td>
        <td class="num">${fmtInt(x.customers)}</td>
        <td class="pct">${fmtPct(x.coverage)}</td>
        <td class="pct">${fmtPct(x.proper)}</td>
        <td class="num">${fmtInt(x.target)}</td>
        <td class="num">${fmtInt(x.actual)}</td>
        <td class="num">${fmtInt(x.capped)}</td>
        <td class="pct"><b>${fmtPct(x.ach)}</b></td>
        <td class="pct">${fmtPct(x.below)}</td>
        <td class="pct">${fmtPct(x.above)}</td>
      </tr>
    `).join('');
  }

  function renderQualityPanel(scopeRows){
    $('#qRows').textContent = fmtInt(scopeRows.length);
    const kpis = calcKPIs(scopeRows);
    $('#qCustomers').textContent = fmtInt(kpis.totalCustomers);
    $('#qCols').textContent = state.detected.columns.length ? state.detected.columns.join(', ') : '—';
    $('#qWarn').textContent = state.detected.warnings.length ? state.detected.warnings.join(' • ') : 'No warnings.';
  }

  // -----------------------------
  // Scope line (subtitle)
  // -----------------------------
  function renderScopeLine(){
    const months = state.selected.month.size ? Array.from(state.selected.month).sort().join(', ') : 'All';
    const country = state.selected.country.size ? Array.from(state.selected.country).slice(0,3).join(', ') + (state.selected.country.size>3?'…':'') : 'All';
    const team = state.selected.team.size ? Array.from(state.selected.team).slice(0,2).join(', ') + (state.selected.team.size>2?'…':'') : 'All';
    const rep = state.selected.rep.size ? Array.from(state.selected.rep).slice(0,2).join(', ') + (state.selected.rep.size>2?'…':'') : 'All';
    const spec = state.selected.specialty.size ? Array.from(state.selected.specialty).slice(0,2).join(', ') + (state.selected.specialty.size>2?'…':'') : 'All';
    const pharm = state.includePharmacy ? 'Included' : 'Excluded';
    const cum = state.cumulative ? 'Cumulative' : 'Monthly';
    $('#scopeLine').textContent = `Months: ${months} • Country: ${country} • Team: ${team} • Rep: ${rep} • Specialty: ${spec} • Pharmacy: ${pharm} • ${cum} • WorkDays: ${state.workDays}`;
  }

  // -----------------------------
  // Re-render everything
  // -----------------------------
  function refreshAll(){
    const scopeRows = getScopeRows(null);
    const kpis = calcKPIs(scopeRows);
    renderScopeLine();
    renderKPIs(kpis);
    renderClassPanel(scopeRows);
    buildSpecCharts(scopeRows);

    updateInsights(k);


    // Breakdown area
    const dim = state.activeBreakdown;
    $('#breakSubtitle').textContent = `Top ${({country:'Countries', team:'Teams', rep:'Med Reps', specialty:'Specialties', class:'Classes'}[dim]||'items')} (Achievement % capped)`;
    buildTopBarChart(scopeRows, dim);
    renderBreakdownTable(dim);

    // Quality panel
    renderQualityPanel(scopeRows);

    // Dropdown options update (cascading)
    Object.values(state.dropdowns).forEach(dd => dd.paint());
  }

  // -----------------------------
  // View navigation
  // -----------------------------
  function goDashboard(){
    // Sync toggles
    state.includePharmacy = $('#toggleIncludePharmacyHome').checked;
    state.cumulative = $('#toggleCumulativeHome').checked;
    $('#toggleIncludePharmacyDash').checked = state.includePharmacy;
    $('#toggleCumulativeDash').checked = state.cumulative;

    // Default month selection: latest month if exists (but keep "All" if user prefers)
    const months = getOptionsForDim('month');
    if (months.length && !state.selected.month.size){
      state.selected.month = new Set([months[months.length-1]]);
    }

    // Build filter dropdowns (once)
    if (!state.dropdowns.month){
      state.dropdowns.month = new MultiCheckDropdown($('#filterMonths'), {
        id: 'month',
        placeholder: 'Select months',
        getOptions: () => getOptionsForDim('month'),
        getSelected: () => state.selected.month,
        setSelected: (s) => { state.selected.month = s; },
        onChange: () => refreshAll(),
      });
      state.dropdowns.country = new MultiCheckDropdown($('#filterCountry'), {
        id: 'country',
        placeholder: 'Select countries',
        getOptions: () => getOptionsForDim('country'),
        getSelected: () => state.selected.country,
        setSelected: (s) => { state.selected.country = s; },
        onChange: () => refreshAll(),
      });
      state.dropdowns.team = new MultiCheckDropdown($('#filterTeam'), {
        id: 'team',
        placeholder: 'Select teams',
        getOptions: () => getOptionsForDim('team'),
        getSelected: () => state.selected.team,
        setSelected: (s) => { state.selected.team = s; },
        onChange: () => refreshAll(),
      });
      state.dropdowns.rep = new MultiCheckDropdown($('#filterRep'), {
        id: 'rep',
        placeholder: 'Select reps',
        getOptions: () => getOptionsForDim('rep'),
        getSelected: () => state.selected.rep,
        setSelected: (s) => { state.selected.rep = s; },
        onChange: () => refreshAll(),
      });
      state.dropdowns.specialty = new MultiCheckDropdown($('#filterSpec'), {
        id: 'specialty',
        placeholder: 'Select specialties',
        getOptions: () => getOptionsForDim('specialty'),
        getSelected: () => state.selected.specialty,
        setSelected: (s) => { state.selected.specialty = s; },
        onChange: () => refreshAll(),
      });
    } else {
      // repaint options because new data
      Object.values(state.dropdowns).forEach(dd => dd.paint());
    }

    $('#homeView').classList.add('hidden');
    $('#dashboardView').classList.remove('hidden');

    refreshAll();
  }

  function goHome(){
    $('#dashboardView').classList.add('hidden');
    $('#homeView').classList.remove('hidden');
  }

  // -----------------------------
  // PPTX export
  // -----------------------------
  function canvasToDataUrl(canvas){
    try{
      return canvas.toDataURL('image/png', 1.0);
    }catch(_){
      return null;
    }
  }

  function buildTableSlides(pptx, title, header, rows, startY=1.2){
    // header: array of strings
    // rows: array of array strings
    const maxRowsPerSlide = 18;
    const pages = Math.max(1, Math.ceil(rows.length / maxRowsPerSlide));
    for (let p=0; p<pages; p++){
      const slide = pptx.addSlide();
      addBrandHeader(slide, title + (pages>1 ? ` (Page ${p+1}/${pages})` : ''));
      const chunk = rows.slice(p*maxRowsPerSlide, (p+1)*maxRowsPerSlide);
      slide.addTable([header, ...chunk], {
        x: 0.6, y: startY, w: 12.1, h: 5.5,
        fontFace: 'Inter',
        fontSize: 10,
        color: THEME.navy,
        border: { type: 'solid', color: 'D9E2EA', pt: 1 },
        fill: 'FFFFFF',
        rowH: 0.28,
        colW: header.map(()=> 12.1/header.length),
        autoFit: true,
        valign: 'middle',
        margin: 2,
        header: true,
        fillHeader: THEME.navy,
        colorHeader: 'FFFFFF',
      });
    }
  }

  function addBrandHeader(slide, title){
    // Top bar background
    slide.addShape(pptx.ShapeType.roundRect, {
      x: 0.4, y: 0.25, w: 12.5, h: 0.7,
      fill: { color: 'F4F8F9' },
      line: { color: 'D9E2EA' },
      radius: 0.18
    });
    slide.addText(title, { x: 0.55, y: 0.38, w: 10.5, h: 0.4, fontFace:'Inter', fontSize: 18, bold:true, color: THEME.navy.replace('#','') });

    // simple “logos” as text badges (keeps file self-contained)
    slide.addShape(pptx.ShapeType.ellipse, { x: 11.9, y: 0.33, w: 0.46, h: 0.46, fill: { color: THEME.teal }, line: { color: THEME.teal }});
    slide.addText('50', { x: 11.9, y: 0.35, w: 0.46, h: 0.46, fontFace:'Inter', fontSize: 12, bold:true, color: 'FFFFFF', align:'center', valign:'mid' });

    slide.addShape(pptx.ShapeType.ellipse, { x: 0.5, y: 0.33, w: 0.46, h: 0.46, fill: { color: THEME.navy.replace('#','') }, line: { color: THEME.navy.replace('#','') }});
    slide.addText('DAD', { x: 0.5, y: 0.35, w: 0.46, h: 0.46, fontFace:'Inter', fontSize: 12, bold:true, color: 'FFFFFF', align:'center', valign:'mid' });
  }

  async function exportPptxLegacy(){
  if (!state.aggRows.length){
    toast('No data yet — upload Excel files first.', 'warn');
    return;
  }

  const btn = $('#btnPptx');
  const oldText = btn ? btn.textContent : '';
  if (btn){ btn.disabled = true; btn.textContent = 'Preparing…'; }

  try{
    toast('Building PowerPoint…', 'info');

    const pptx = new PptxGenJS();
    pptx.layout = 'LAYOUT_WIDE';
    pptx.author = 'DAD CRM Performance Report Generator';

    // Theme-ish fonts
    pptx.theme = { headFontFace: 'Aptos Display', bodyFontFace: 'Aptos' };

    const scopeLine = $('#scopeLine')?.textContent?.trim() || '';

    // Helper: add title
    const addTitle = (slide, title, subtitle='') => {
      slide.addText(title, { x:0.6, y:0.35, w:12.1, h:0.6, fontFace:'Aptos Display', fontSize:30, bold:true, color:'0b1f35' });
      if (subtitle){
        slide.addText(subtitle, { x:0.6, y:0.92, w:12.1, h:0.3, fontFace:'Aptos', fontSize:12, color:'6b7a8b' });
      }
      if (scopeLine){
        slide.addText(scopeLine, { x:0.6, y:1.20, w:12.1, h:0.28, fontFace:'Aptos', fontSize:10, color:'7b8a9a' });
      }
    };

    // Cover
    {
      const slide = pptx.addSlide();
      slide.background = { color: 'ffffff' };
      addTitle(slide, 'DAD CRM Performance Report', 'Exported from the dashboard (filtered).');
      slide.addText('Prepared by Azhar Said', { x:0.6, y:6.75, w:12.1, h:0.3, fontFace:'Aptos', fontSize:12, color:'00a8a8', bold:true });
    }

    // KPIs (top cards)
    {
      const el = $('#kpiGrid');
      if (el){
        const canvas = await captureElementCanvas(el, 12.7, 6.3, 12);
        const slide = pptx.addSlide();
        addTitle(slide, 'KPIs');
        slide.addImage({ data: canvas.toDataURL('image/png'), x:0.6, y:1.55, w:12.1, h:5.4 });
      }
    }

    // Executive Snapshot (donuts + KPI gauge)
    {
      const el = $('#summaryPanel');
      if (el && !el.classList.contains('hidden')){
        const canvas = await captureElementCanvas(el, 12.7, 6.3, 12);
        const slide = pptx.addSlide();
        addTitle(slide, 'Executive Snapshot');
        slide.addImage({ data: canvas.toDataURL('image/png'), x:0.6, y:1.55, w:12.1, h:5.4 });
      }
    }

    // Coaching: charts + editable supervisor table
    {
      // Charts row
      const slide = pptx.addSlide();
      addTitle(slide, 'Coaching');

      const c1 = $('#chartCoachingAsIs');
      const c2 = $('#chartAvgDailyFromDash');
      const c3 = $('#chartSupervisorCoaching');

      if (c1){
        slide.addImage({ data: c1.toDataURL('image/png'), x:0.6, y:1.55, w:3.85, h:2.05 });
      }
      if (c2){
        slide.addImage({ data: c2.toDataURL('image/png'), x:4.55, y:1.55, w:3.85, h:2.05 });
      }
      if (c3){
        slide.addImage({ data: c3.toDataURL('image/png'), x:8.5, y:1.55, w:4.2, h:2.35 });
      }

      // Editable table
      const tId = 'tblSupervisor';
      const tbl = document.getElementById(tId);
      if (tbl){
        // Use existing helper that builds PowerPoint tables from HTML
        // Put it on a new slide if it doesn't fit nicely
        const scope = scopeLine;
        buildTableSlides(pptx, 'Coaching — Supervisor Table', tId, scope, {
          maxRowsPerSlide: 14,
          colWidths: [5.0, 2.0, 2.0, 2.0],
          x: 0.6,
          yStart: 1.55,
          w: 12.1,
        });
      }
    }

    // Class page
    {
      const el = $('#classPanel');
      if (el){
        const canvas = await captureElementCanvas(el, 12.7, 6.3, 12);
        const slide = pptx.addSlide();
        addTitle(slide, 'Class Analysis');
        slide.addImage({ data: canvas.toDataURL('image/png'), x:0.6, y:1.55, w:12.1, h:5.4 });
      }
    }

    // Specialty: one slide per donut canvas (no legend slicing)
    {
      const makeDonutSlide = (title, canvasId) => {
        const c = document.getElementById(canvasId);
        if (!c) return;
        const slide = pptx.addSlide();
        addTitle(slide, title);
        slide.addImage({ data: c.toDataURL('image/png'), x:1.25, y:1.7, w:10.2, h:4.9 });
      };
      makeDonutSlide('Specialty Time Allocated — Target', 'chartSpecTarget');
      makeDonutSlide('Specialty Time Allocated — Actual capped', 'chartSpecCapped');
      makeDonutSlide('Specialty Count Contribution', 'chartSpecCount');
    }

    // Breakdowns: editable tables (Country/Team/Med Rep/Specialty/Class/Data Quality)
    {
      const breakKeys = ['Country','Team','Med Rep','Specialty','Class','Data Quality'];
      for (const key of breakKeys){
        activateBreakTab(key);
        await new Promise(r => setTimeout(r, 40));
        buildTableSlides(pptx, `Breakdowns — ${key}`, 'breakTable', scopeLine, {
          maxRowsPerSlide: 16,
          x: 0.6,
          yStart: 1.55,
          w: 12.1,
        });
      }
    }

    // Details: editable table
    {
      const tbl = document.getElementById('detailsTable');
      if (tbl){
        buildTableSlides(pptx, 'Details', 'detailsTable', scopeLine, {
          maxRowsPerSlide: 16,
          x: 0.6,
          yStart: 1.55,
          w: 12.1,
        });
      }
    }

    // Footer note on last slide
    {
      const slide = pptx.addSlide();
      addTitle(slide, 'Notes');
      slide.addText('All calculations follow your KPI definitions (coverage, proper coverage, capped achievement, etc.).\nTables are exported as editable PowerPoint tables.', {
        x:0.6, y:1.7, w:12.1, h:2.5, fontFace:'Aptos', fontSize:16, color:'0b1f35'
      });
      slide.addText('Prepared by Azhar Said', { x:0.6, y:6.75, w:12.1, h:0.3, fontFace:'Aptos', fontSize:12, color:'00a8a8', bold:true });
    }

    await pptx.writeFile({ fileName: `DAD_CRM_Report_${new Date().toISOString().slice(0,10)}.pptx` });
    window.__lastPptxExportError = null;
  } catch (err){
    console.error(err);
    window.__lastPptxExportError = err;
    toast('Export failed: ' + (err && (err.message || err.toString()) ? (err.message || err.toString()) : 'Unknown error'), 'error');
  } finally {
    if (btn){ btn.disabled = false; btn.textContent = oldText || 'Export PPTX'; }
  }
}


  // -----------------------------
  // Events / UI wiring
  // -----------------------------
  function updateHomeFileList(files){
    const ul = $('#fileList');
    ul.innerHTML = '';
    if (!files || !files.length){
      ul.innerHTML = '<li class="muted">No files selected.</li>';
      return;
    }
    files.forEach(f => {
      const li = document.createElement('li');
      li.className = 'ok';
      li.textContent = `${f.name} (${Math.round(f.size/1024).toLocaleString()} KB)`;
      ul.appendChild(li);
    });
  }

  


  function bind(){
    const fileInput = $('#fileInput');
    const dropZone = $('#dropZone');
    const btnAddMore = $('#btnAddMore');
    const btnClearFiles = $('#btnClearFiles');
    const btnGenerate = $('#btnGenerate');
    const btnDemo = $('#btnDemo');

    let selectedFiles = [];

    function openPicker(){ fileInput.click(); }

    btnAddMore.addEventListener('click', openPicker);
    dropZone.addEventListener('click', openPicker);
    dropZone.addEventListener('keydown', (e)=>{
      if (e.key === 'Enter' || e.key === ' ') openPicker();
    });

    fileInput.addEventListener('change', ()=>{
      selectedFiles = Array.from(fileInput.files || []);
      updateHomeFileList(selectedFiles);
    });

    btnClearFiles.addEventListener('click', ()=>{
      selectedFiles = [];
      fileInput.value = '';
      updateHomeFileList(selectedFiles);
    });

    // Drag/drop
    ['dragenter','dragover'].forEach(evt => {
      dropZone.addEventListener(evt, (e)=>{
        e.preventDefault();
        dropZone.style.borderColor = 'rgba(10,167,167,.9)';
      });
    });
    ['dragleave','drop'].forEach(evt => {
      dropZone.addEventListener(evt, (e)=>{
        e.preventDefault();
        dropZone.style.borderColor = 'rgba(10,167,167,.45)';
      });
    });
    dropZone.addEventListener('drop', (e)=>{
      const dt = e.dataTransfer;
      if (!dt) return;
      const files = Array.from(dt.files || []).filter(f => (/\.(xlsx|xlsm|xls)$/i).test(f.name));
      selectedFiles = files;
      fileInput.value = '';
      updateHomeFileList(selectedFiles);
    });

    btnDemo.addEventListener('click', ()=>{
      loadDemo();
    });

    btnGenerate.addEventListener('click', async ()=>{
      if (!selectedFiles.length){
        alert('Please select at least one .xlsx file (or use Demo Data).');
        return;
      }
      try{
        await parseFiles(selectedFiles);
        goDashboard();
        btnGen.disabled = false;
        btnGen.classList.remove('is-busy');
      }catch(err){
        console.error(err);
        alert(err.message || 'Failed to parse files. Please check the sheet columns and try again.');
      }
    });

    // Dashboard events
    $('#btnBack').addEventListener('click', goHome);
    $('#btnPrint').addEventListener('click', ()=> window.print());
    (function(){
      const __b = $('#btnExportPptx');
      if (__b){
        __b.addEventListener('click', async ()=>{
          try{
            toast('Starting PowerPoint export…', 'info', 1200);
            await exportPptx();
          }catch(err){
            console.error(err);
            const msg = (err && (err.message||err.toString())) ? (err.message||err.toString()) : 'Unknown error';
            toast('Export failed: ' + msg, 'error', 4000);
            alert('Export to PowerPoint failed\n' + msg + '\n\nTip: Open DevTools Console for details.');
          }
        });
      }
    })();

    // toggle sync
    $('#toggleIncludePharmacyDash').addEventListener('change', ()=>{
      state.includePharmacy = $('#toggleIncludePharmacyDash').checked;
      $('#toggleIncludePharmacyHome').checked = state.includePharmacy;
      refreshAll();
    });
    $('#toggleCumulativeDash').addEventListener('change', ()=>{
      state.cumulative = $('#toggleCumulativeDash').checked;
      $('#toggleCumulativeHome').checked = state.cumulative;
      refreshAll();
    });
    $('#workDays').addEventListener('input', ()=>{
      const v = clamp(parseInt($('#workDays').value,10) || 20, 1, 31);
      state.workDays = v;
      $('#workDays').value = String(v);
      refreshAll();
    });

    // Tabs
    $('#breakTabs').addEventListener('click', (e)=>{
      const btn = e.target.closest('button.tab');
      if (!btn) return;
      const tab = btn.getAttribute('data-tab');
      $$('#breakTabs .tab').forEach(b => b.classList.toggle('active', b === btn));

      state.activeBreakdown = tab;

      // Table & chart visible; quality panel special
      if (tab === 'quality'){
        $('#qualityPanel').classList.remove('hidden');
        $('.break-grid').classList.add('hidden');
      } else {
        $('#qualityPanel').classList.add('hidden');
        $('.break-grid').classList.remove('hidden');
      }
      refreshAll();
    });

    // Close dropdowns on outside click
    document.addEventListener('click', ()=> closeAllDropdowns(null));
    window.addEventListener('scroll', ()=> closeAllDropdowns(null), {passive:true});
  }

  // -----------------------------
  // Init
  // -----------------------------
  function renderBreakdown(dim){
    const subtitle = $('#breakSubtitle');
    const table = $('#breakTable');
    const thead = table.querySelector('thead');
    const tbody = table.querySelector('tbody');

    const data = calcBreakdown(dim);
    subtitle.textContent = `Top items (Target Visits Achv %) — ${dim}`;

    // Table header
    const headers = [
      dim.toUpperCase(),
      'Customers',
      'Coverage %',
      'Proper %',
      'Target Visits',
      'Target Visits Done',
      'Ach %',
      'Below %',
      'Above %'
    ];
    thead.innerHTML = `<tr>${headers.map(h=>`<th>${h}</th>`).join('')}</tr>`;

    // Table body
    tbody.innerHTML = '';
    data.forEach(row => {
      const tr = document.createElement('tr');
      tr.innerHTML = `
        <td class="dim">${safeText(row.dim, 54)}</td>
        <td class="num">${fmtInt(row.customers)}</td>
        <td class="pct">${fmtPct(row.coverage)}</td>
        <td class="pct">${fmtPct(row.proper)}</td>
        <td class="num">${fmtInt(row.target)}</td>
        <td class="num">${fmtInt(row.capped)}</td>
        <td class="pct">${fmtPct(row.ach)}</td>
        <td class="pct">${fmtPct(row.below)}</td>
        <td class="pct">${fmtPct(row.above)}</td>
      `;
      tbody.appendChild(tr);
    });

    // Bar chart: top 12 by ach
    const top = data.slice(0, 12);
    const labels = top.map(x => safeText(x.dim, 20));
    const vals = top.map(x => +(x.ach*100).toFixed(2));
    const colors = top.map((_,i)=> THEME.palette[i % THEME.palette.length]);

    destroyChart(state.charts.topBar);
    state.charts.topBar = new Chart($('#chartTopBar'), {
      type:'bar',
      data: { labels, datasets: [{ label:'Target Visits Achv %', data: vals, backgroundColor: colors, borderRadius: 10 }] },
      options: commonBarOptions(),
      plugins: [ChartDataLabels],
    });

    return data;
  }

  function renderQuality(scopeRows){
    $('#qRows').textContent = fmtInt(scopeRows.length);
    const customers = groupCustomer(scopeRows);
    $('#qCustomers').textContent = fmtInt(customers.length);
    $('#qCols').textContent = (state.detected.columns || []).join(', ') || '—';
    const warn = state.detected.warnings || [];
    $('#qWarn').textContent = warn.length ? warn.slice(0,6).join(' | ') : 'No warnings';
  }

  function updateScopeLine(scopeRows){
    const months = state.selected.month.size ? Array.from(state.selected.month).sort().join(', ') : 'All';
    const countries = state.selected.country.size ? Array.from(state.selected.country).sort().join(', ') : 'All';
    const teams = state.selected.team.size ? Array.from(state.selected.team).sort().join(', ') : 'All';
    const reps = state.selected.rep.size ? Array.from(state.selected.rep).sort().join(', ') : 'All';
    const specs = state.selected.specialty.size ? Array.from(state.selected.specialty).sort().join(', ') : 'All';
    const classes = state.selected.class.size ? Array.from(state.selected.class).sort().join(', ') : 'All';

    $('#scopeLine').textContent =
      `Scope — Months: ${safeText(months, 52)} | Country: ${safeText(countries, 34)} | Team: ${safeText(teams, 34)} | Rep: ${safeText(reps, 34)} | Specialty: ${safeText(specs, 34)} | Class: ${safeText(classes, 34)}`
      + `${state.includePharmacy ? ' | Pharmacy: Included' : ''}`
      + `${state.cumulative ? ' | Cumulative: ON' : ''}`;
  }

  function pruneSelection(dim){
    const opts = new Set(getOptionsForDim(dim));
    const sel = state.selected[dim];
    if (!sel || !sel.size) return;
    let changed = false
    for (const v of Array.from(sel)){
      if (!opts.has(v)){
        sel.delete(v);
        changed = true
      }
    }
  }

  function renderAll(){
    // prune invalid selections due to cascading
    ['month','country','team','rep','specialty','class'].forEach(d => {
      const opts = new Set(getOptionsForDim(d));
      const sel = state.selected[d];
      if (sel && sel.size){
        for (const v of Array.from(sel)){
          if (!opts.has(v)) sel.delete(v);
        }
      }
    });

    // repaint dropdown summaries/lists
    Object.values(state.dropdowns).forEach(dd => dd.paint());

    const scopeRows = getScopeRows(null);
    updateScopeLine(scopeRows);

    const k = calcKPIs(scopeRows);

    // KPI tiles: if the CRM Dashboard workbook is uploaded, align the core KPIs to its pivot numbers
    const hdr = getHeaderKpiOverrideFromPivot();
    if (hdr){
      k.pivotHeader = hdr;

      // Override core KPIs to match workbook exactly
      k.coverage = hdr.coverage;
      k.properCoverage = hdr.properCoverage;
      k.achievementCapped = hdr.achievementCapped;

      k.totalTarget = hdr.targetVisits;
      k.totalCapped = hdr.cappedVisits;

      k.avgDailyOverride = hdr.avgDaily;
      k.dailyTargetAvg = hdr.dailyTargetAvg;
      k.dailyVisitTargetAchv = hdr.dailyVisitTargetAchv;
    } else {
      k.avgDailyOverride = calcAvgDailyFromDashboard(scopeRows);
    }

    renderKPIs(k);

    renderExecutiveSnapshot(scopeRows, k);

    renderClassPanel(scopeRows);

    buildSpecCharts(scopeRows);

    updateInsights(k);


    // Breakdown / Quality toggle
    const breakGrid = $('#breakGrid');
    const qualityPanel = $('#qualityPanel');

    if (state.activeBreakdown === 'quality'){
      breakGrid.classList.add('hidden');
      qualityPanel.classList.remove('hidden');
      renderQuality(scopeRows);
      return;
    }

    qualityPanel.classList.add('hidden');
    breakGrid.classList.remove('hidden');
    renderBreakdown(state.activeBreakdown);
  }

// --------- PPTX Export ----------
function canvasToDataUrl(id){
  const c = $(id);
  try{
    return c.toDataURL('image/png', 1.0);
  }catch(_){
    return null;
  }
}

function addTitle(slide, title, subtitle=''){
  slide.addText(title, { x:0.5, y:0.3, w:12.3, h:0.6, fontSize:28, bold:true, color: '0D335F' });
  if (subtitle){
    slide.addText(subtitle, { x:0.5, y:0.95, w:12.3, h:0.4, fontSize:12, color:'64748B' });
  }
}

const sleep = (ms) => new Promise(r => setTimeout(r, ms));

async function captureElementCanvas(el){
  if (!el || !window.html2canvas) return null;
  // Ensure the element is "settled" before capture
  await sleep(60);

  try{
    const canvas = await window.html2canvas(el, {
      backgroundColor: '#FFFFFF',
      scale: 2,
      useCORS: true,
      logging: false,
      scrollX: -window.scrollX,
      scrollY: -window.scrollY,
    });
    return canvas;
  }catch(err){
    console.warn('html2canvas failed for element', el, err);
    return null;
  }
}

function addCanvasPaged(pptx, canvas, title, subtitle){
  if (!canvas) return;

  // Slide "safe area"
  const X = 0.5;
  const Y = 1.25;
  const W = 12.33;
  const H = 5.95;

  // Scale-to-fit width
  const fullH = (canvas.height / canvas.width) * W;

  // Single slide case
  if (fullH <= H + 0.02){
    const s = pptx.addSlide();
    addTitle(s, title, subtitle);
    const data = canvas.toDataURL('image/png', 1.0);
    s.addImage({ data, x: X, y: Y, w: W, h: fullH });
    return;
  }

  // Multi-slide slicing (vertical)
  const slicePx = Math.max(200, Math.floor(canvas.width * (H / W)));
  let y = 0;
  let page = 1;

  while (y < canvas.height){
    const hPx = Math.min(slicePx, canvas.height - y);

    const tmp = document.createElement('canvas');
    tmp.width = canvas.width;
    tmp.height = hPx;
    const tctx = tmp.getContext('2d');

    // white background (prevents black/transparent artifacts)
    tctx.fillStyle = '#FFFFFF';
    tctx.fillRect(0, 0, tmp.width, tmp.height);

    tctx.drawImage(canvas, 0, y, canvas.width, hPx, 0, 0, canvas.width, hPx);

    const s = pptx.addSlide();
    addTitle(s, page === 1 ? title : `${title} (cont. ${page})`, subtitle);

    const data = tmp.toDataURL('image/png', 1.0);
    const outH = (hPx / canvas.width) * W;
    s.addImage({ data, x: X, y: Y, w: W, h: outH });

    y += hPx;
    page++;
  }
}

async function exportPptx(){
  if (!state.aggRows.length){
    toast('No data yet — upload Excel files first.', 'warn');
    return;
  }
  // PptxGenJS is vendored locally (./libs/pptxgen.bundle.js) to avoid CDN/network issues.
  if (!window.PptxGenJS){
    toast("PPTX library not loaded. Check ./libs/pptxgen.bundle.js and refresh (Ctrl+F5).", "error", 5000);
    alert("PPTX export library is not loaded.\n\nFix:\n1) Run via Live Server (localhost)\n2) Ensure libs/pptxgen.bundle.js exists\n3) Hard refresh (Ctrl+F5)");
    return;
  }

  const btn = $('#btnExportPptx');
  const oldHTML = btn ? btn.innerHTML : '';
  if (btn){ btn.disabled = true; btn.innerHTML = 'Exporting…'; }

  try{
    const pptx = new window.PptxGenJS();
    pptx.layout = 'LAYOUT_WIDE';
    pptx.author = 'DAD CRM Performance Report Generator';

    const scopeLine = ($('#scopeLine')?.textContent || '').trim();
    const now = new Date();
    const pad2 = (n)=> String(n).padStart(2,'0');
    const stamp = `${now.getFullYear()}-${pad2(now.getMonth()+1)}-${pad2(now.getDate())}`;

const __fname = `DAD_CRM_Report_${stamp}.pptx`;
let __saveHandle = null;

// Ask for save location early (keeps user gesture alive in Chrome).
// Works only in secure contexts (https/localhost). If not available, we fallback to normal download.
if (window.showSaveFilePicker){
  try{
    __saveHandle = await window.showSaveFilePicker({
      suggestedName: __fname,
      types: [{
        description: 'PowerPoint (.pptx)',
        accept: { 'application/vnd.openxmlformats-officedocument.presentationml.presentation': ['.pptx'] }
      }]
    });
  }catch(e){
    if (e && e.name === 'AbortError'){
      toast('Export cancelled.', 'warn', 2000);
      return;
    }
    __saveHandle = null;
  }
}

    const CT = pptx.ChartType || window.PptxGenJS.ChartType || {};
    const ST = pptx.ShapeType || window.PptxGenJS.ShapeType || {};
    const typePie = CT.doughnut || CT.pie || CT.PIE || CT.Pie;
    const typeBar = CT.bar || CT.col || CT.column || CT.BAR || CT.Bar;

    const addHeader = (slide, title, subtitle='') => {
      // Title
      slide.addText(title, { x:0.5, y:0.25, w:12.3, h:0.5, fontSize:26, bold:true, color: THEME.navy.replace('#','') });
      if (subtitle){
        slide.addText(subtitle, { x:0.5, y:0.78, w:12.3, h:0.3, fontSize:11, color:'64748B' });
      }
      if (scopeLine){
        slide.addText(scopeLine, { x:0.5, y:1.08, w:12.3, h:0.25, fontSize:9, color:'7B8A9A' });
      }
      // Accent line
      if (slide.addShape && ST.line){
        slide.addShape(ST.line, { x:0.5, y:1.35, w:12.3, h:0, line: { color: THEME.teal.replace('#',''), pt: 2 } });
      }
    };



// ---------- PPT safety helpers (avoid export failure) ----------
const hex6 = (c)=> (String(c||'').replace('#','').trim() || '000000').slice(0,6).toUpperCase();
const normCell = (v)=> (v==null ? '' : (typeof v === 'string' ? v : String(v)));
const normTableData = (data)=>{
  const rows = (Array.isArray(data) ? data : []).map(r => Array.isArray(r) ? r.map(normCell) : [normCell(r)]);
  const cols = Math.max(1, ...rows.map(r=>r.length));
  return rows.map(r => {
    const out = r.slice(0, cols);
    while(out.length < cols) out.push('');
    return out;
  });
};

const buildTableRows = (data, options={})=>{
  const rows = normTableData(data);
  const headerFill = hex6(options.fillHeader || (THEME?.navy || '0B2A4A'));
  const headerColor = hex6(options.colorHeader || 'FFFFFF');
  const bodyColor   = hex6(options.color || (THEME?.navy || '0B2A4A'));
  const bodyFill    = hex6(options.fill || 'FFFFFF');

  return rows.map((row, rIdx) => row.map((txt)=> {
    const isHeader = !!options.header && rIdx === 0;
    return {
      text: txt,
      options: isHeader ? {
        bold: true,
        color: headerColor,
        fill: headerFill,
        valign: 'mid',
        margin: 2
      } : {
        color: bodyColor,
        fill: bodyFill,
        valign: 'mid',
        margin: 2
      }
    };
  }));
};

const addTableFallbackGrid = (slide, data, options={})=>{
  const rows = normTableData(data);
  const x = options.x ?? 0.5;
  const y = options.y ?? 1.55;
  const w = options.w ?? 12.3;
  const rowH = options.rowH ?? 0.32;
  const nCols = Math.max(1, ...rows.map(r=>r.length));
  const colW = (Array.isArray(options.colW) && options.colW.length >= nCols)
    ? options.colW.slice(0, nCols)
    : Array.from({length:nCols}, ()=> w / nCols);

  const STrect = (ST.rect || ST.roundRect);
  const navy = hex6(THEME?.navy || '0B2A4A');
  const border = { color: hex6('D9E2EA'), pt: 1 };

  for (let r=0; r<rows.length; r++){
    const rowY = y + r*rowH;
    for (let c=0; c<nCols; c++){
      const cellX = x + colW.slice(0,c).reduce((a,b)=>a+b,0);
      const cellW = colW[c];
      const isHeader = (r === 0);
      if (slide.addShape && STrect){
        slide.addShape(STrect, {
          x: cellX, y: rowY, w: cellW, h: rowH,
          fill: { color: isHeader ? navy : 'FFFFFF' },
          line: border
        });
      }
      slide.addText(rows[r][c] ?? '', {
        x: cellX + 0.08, y: rowY + 0.02, w: cellW - 0.16, h: rowH - 0.04,
        fontFace: options.fontFace || 'Aptos',
        fontSize: options.fontSize || 10,
        bold: isHeader,
        color: isHeader ? 'FFFFFF' : hex6(options.color || '0B2A4A'),
        valign: 'mid'
      });
    }
  }
};

const addTableSafe = (slide, data, options={})=>{
  try{
    if (!slide.addTable) throw new Error('slide.addTable not available');
    const rows = buildTableRows(data, options);
    const tableOpts = {
      x: options.x ?? 0.5,
      y: options.y ?? 1.55,
      w: options.w ?? 12.3,
      h: options.h,
      colW: options.colW,
      rowH: options.rowH,
      fontFace: options.fontFace || 'Aptos',
      fontSize: options.fontSize || 10,
      border: options.border,
      autoFit: options.autoFit ?? true,
      margin: options.margin ?? 2,
      valign: options.valign || 'mid'
    };
    return slide.addTable(rows, tableOpts);
  }catch(e){
    console.warn('addTable failed, using fallback grid:', e);
    addTableFallbackGrid(slide, data, options);
  }
};

const addChartSafe = (slide, type, series, options={})=>{
  try{
    if (!type) return;
    if (!slide.addChart) throw new Error('slide.addChart not available');
    slide.addChart(type, series, options);
  }catch(e){
    console.warn('addChart failed:', e);
  }
};
    const addTableSlides = (title, header, rows, opts={}) => {
      const maxRows = opts.maxRowsPerSlide || 18;
      const x = opts.x ?? 0.5;
      const y = opts.y ?? 1.55;
      const w = opts.w ?? 12.3;
      const h = opts.h ?? 5.7;
      const colW = opts.colW;

      const pages = Math.max(1, Math.ceil(rows.length / maxRows));
      for (let p=0; p<pages; p++){
        const slide = pptx.addSlide();
        addHeader(slide, title + (pages>1 ? ` (Page ${p+1}/${pages})` : ''));
        const chunk = rows.slice(p*maxRows, (p+1)*maxRows);
        addTableSafe(slide, [header, ...chunk], {
          x, y, w, h,
          fontFace: 'Aptos',
          fontSize: 10,
          color: '0B2A4A',
          border: { type:'solid', color:'D9E2EA', pt:1 },
          fill: 'FFFFFF',
          rowH: 0.28,
          colW: colW || header.map(()=> w/header.length),
          autoFit: true,
          valign: 'middle',
          margin: 2,
          header: true,
          fillHeader: THEME.navy.replace('#',''),
          colorHeader: 'FFFFFF',
        });
      }
    };

    const safePct = (x)=> fmtPct(isFinite(x)? x : 0);

    // ---------- Cover ----------
    {
      const slide = pptx.addSlide();
      slide.background = { color: 'FFFFFF' };
      slide.addText('DAD CRM Performance Report', { x:0.7, y:2.4, w:12, h:0.8, fontSize:40, bold:true, color: THEME.navy.replace('#','') });
      slide.addText('Editable PowerPoint export (tables + charts)', { x:0.7, y:3.25, w:12, h:0.4, fontSize:14, color:'64748B' });
      if (scopeLine){
        slide.addText(scopeLine, { x:0.7, y:3.75, w:12, h:0.35, fontSize:11, color:'7B8A9A' });
      }
      if (slide.addShape && ST.roundRect){
        slide.addShape(ST.roundRect, { x:0.7, y:4.55, w:5.6, h:0.8, fill:{ color: THEME.teal.replace('#','') }, line:{ color: THEME.teal.replace('#','') }, radius:0.18 });
      }
      slide.addText('Prepared by Azhar Said', { x:0.85, y:4.73, w:5.3, h:0.4, fontSize:14, bold:true, color: (slide.addShape && ST.roundRect) ? 'FFFFFF' : THEME.teal.replace('#','') });
      slide.addText(`Generated: ${stamp}`, { x:0.7, y:6.9, w:12, h:0.25, fontSize:10, color:'7B8A9A' });
    }

    // ---------- KPI Summary (from Dashboard workbook if available) ----------
    {
      const slide = pptx.addSlide();
      addHeader(slide, 'Executive KPIs (Excel-aligned)', 'KPIs are read from the CRM Dashboard workbook “Data” sheet and aggregated by active filters.');

      const hdr = getHeaderKpiOverrideFromPivot();
      const scopeRows = getScopeRows(null);
      const raw = calcKPIs(scopeRows);

      const m = hdr ? {
        totalKpi: hdr.totalKpi,
        reportedDays: hdr.reportedDays,
        avgDaily: hdr.avgDaily,
        dailyTarget: hdr.dailyVisitTargetAchv,
        targetVisits: hdr.targetVisitsAchv,
        coverage: hdr.coverage,
        properCoverage: hdr.properCoverage,
        coaching: hdr.coachingAchv,
        denoms: {
          targetWD: hdr.targetWD,
          nonReported: hdr.nonReported,
          targetVisits: hdr.targetVisits,
          cappedVisits: hdr.cappedVisits,
          targetCustomers: hdr.targetCustomers,
          visitedCustomers: hdr.visitedCustomers,
          fullyCovered: hdr.fullyCoveredCustomers,
          coached: hdr.coached,
          targetCoached: hdr.targetCoached,
        }
      } : {
        totalKpi: (raw.coverage + raw.properCoverage + raw.achievementCapped) / 3,
        reportedDays: 0,
        avgDaily: raw.monthsInScope ? (raw.totalActual / (Math.max(1,state.workDays) * Math.max(1,raw.monthsInScope))) : 0,
        dailyTarget: 0,
        targetVisits: raw.achievementCapped,
        coverage: raw.coverage,
        properCoverage: raw.properCoverage,
        coaching: 0,
        denoms: null
      };

      const header = ['KPI', 'Value', 'Details'];
      const rows = [
        ['Total KPI\’s Achv.', safePct(m.totalKpi), 'Avg of 6 KPIs'],
        ['Reported Days', safePct(m.reportedDays), m.denoms ? `Reported ${fmtInt(Math.max(0,(m.denoms.targetWD||0)-(m.denoms.nonReported||0)))} / ${fmtInt(m.denoms.targetWD||0)}` : '—'],
        ['Avg Daily Visits', fmt1(m.avgDaily), m.denoms ? `Σ visits ${fmtInt((hdr?.cappedVisits!=null? hdr.cappedVisits : 0))} (capped shown elsewhere)` : 'Raw fallback'],
        ['Daily Visit Target Achv.', safePct(m.dailyTarget), hdr ? `AvgDaily mean ${fmt1(hdr.avgDailyMean)} ÷ Target mean ${fmt1(hdr.dailyTargetAvg)}` : '—'],
        ['Target Visits Achv.', safePct(m.targetVisits), m.denoms ? `Target Visits Done ${fmtInt(m.denoms.cappedVisits||0)} / ${fmtInt(m.denoms.targetVisits||0)}` : 'Capped / Target'],
        ['Coverage', safePct(m.coverage), m.denoms ? `Visited ${fmtInt(m.denoms.visitedCustomers||0)} / ${fmtInt(m.denoms.targetCustomers||0)}` : `Visited ${fmtInt(raw.visited)} / ${fmtInt(raw.totalCustomers)}`],
        ['Proper Coverage', safePct(m.properCoverage), m.denoms ? `Fully covered ${fmtInt(m.denoms.fullyCovered||0)} / ${fmtInt(m.denoms.targetCustomers||0)}` : `Proper delivered ${fmtInt(raw.properTargetDelivered)} / ${fmtInt(raw.totalTarget)}`],
        ['Coaching Achv.', safePct(m.coaching), m.denoms ? `Coached ${fmtInt(m.denoms.coached||0)} / ${fmtInt(m.denoms.targetCoached||0)}` : '—'],
      ];

      addTableSafe(slide, [header, ...rows], {
        x:0.5, y:1.55, w:12.3, h:4.0,
        fontFace:'Aptos',
        fontSize:12,
        border:{ type:'solid', color:'D9E2EA', pt:1 },
        fill:'FFFFFF',
        colW:[4.2,2.0,6.1],
        rowH:0.34,
        margin:2,
        header:true,
        fillHeader: THEME.navy.replace('#',''),
        colorHeader:'FFFFFF',
        color:'0B2A4A',
        autoFit:true,
      });

      // KPI chart (as chart, not image)
      if (slide.addChart && typeBar){
        const labels = ['Total KPI','Reported','Daily Target','Target Visits','Coverage','Proper','Coaching'];
        const values = [m.totalKpi,m.reportedDays,m.dailyTarget,m.targetVisits,m.coverage,m.properCoverage,m.coaching].map(v => isFinite(v)? v*100 : 0);
        addChartSafe(slide, typeBar, [{ name:'% Achv', labels, values }], {
          x:0.5, y:5.75, w:12.3, h:1.6,
          showLegend:false,
          dataLabelPosition:'outEnd',
          valAxisMaxVal: Math.max(100, Math.ceil(Math.max(...values)/10)*10),
        });
      } else {
        slide.addText('Chart not supported in this environment — KPIs are fully exported as an editable table above.', { x:0.5, y:5.85, w:12.3, h:0.4, fontSize:10, color:'7B8A9A' });
      }
    }

    // ---------- Specialty Analysis (from Coverage report / sheet 2) ----------
    {
      const slide = pptx.addSlide();
      addHeader(slide, 'Specialty Analysis', 'Calculated from CRM Coverage report (Sheet 2): target, capped actual, and customer contribution by specialty.');

      const rowsScope = getScopeRows(null);
      const byT = new Map();
      const byC = new Map();
      const byCustKey = new Map();

      for (const r of rowsScope){
        const spec = r.specialty || 'Unknown';
        byT.set(spec, (byT.get(spec)||0) + (r.target||0));
        byC.set(spec, (byC.get(spec)||0) + Math.min(r.actual||0, r.target||0));
        const ck = [spec, r.month || 'Unknown', r.country || 'Unknown', r.team || 'Unknown', r.rep || 'Unknown', r.customerKey || r.customerId || r.customer || 'Unknown'].join('||');
        byCustKey.set(ck, spec);
      }
      const byCount = new Map();
      for (const spec of byCustKey.values()) byCount.set(spec, (byCount.get(spec)||0)+1);

      const allSpecs = Array.from(new Set([...byT.keys(), ...byC.keys(), ...byCount.keys()]));
      // Top specs by target, rest grouped into Others for readability
      allSpecs.sort((a,b)=> (byT.get(b)||0) - (byT.get(a)||0) || String(a).localeCompare(String(b)));
      const topN = 10;
      const top = allSpecs.slice(0, topN);
      const rest = allSpecs.slice(topN);

      const mkSeries = (map) => {
        const labels = [...top];
        const values = top.map(s=> map.get(s)||0);
        if (rest.length){
          labels.push('Others');
          values.push(rest.reduce((acc,s)=> acc + (map.get(s)||0), 0));
        }
        return { labels, values };
      };

      const sTarget = mkSeries(byT);
      const sCapped = mkSeries(byC);
      const sCount = mkSeries(byCount);

      // Charts
      if (slide.addChart && typePie){
        addChartSafe(slide, typePie, [{ name:'Target', labels: sTarget.labels, values: sTarget.values }], { x:0.5, y:1.55, w:4.0, h:3.0, showLegend:true, legendPos:'r' });
        addChartSafe(slide, typePie, [{ name:'Capped', labels: sCapped.labels, values: sCapped.values }], { x:4.75, y:1.55, w:4.0, h:3.0, showLegend:false });
        addChartSafe(slide, typePie, [{ name:'Customers', labels: sCount.labels, values: sCount.values }], { x:9.0, y:1.55, w:3.8, h:3.0, showLegend:false });
      } else {
        slide.addText('Charts not supported here — specialty values are exported in the table below.', { x:0.5, y:1.55, w:12.3, h:0.3, fontSize:10, color:'7B8A9A' });
      }

      // Table (Top 15)
      const hdr = ['Specialty','Target Visits','Actual (Capped)','Customers'];
      const tblRows = allSpecs.slice(0, 15).map(s=>[
        safeText(s, 32),
        fmtInt(byT.get(s)||0),
        fmtInt(byC.get(s)||0),
        fmtInt(byCount.get(s)||0)
      ]);
      addTableSafe(slide, [hdr, ...tblRows], {
        x:0.5, y:4.75, w:12.3, h:2.55,
        fontFace:'Aptos', fontSize:10,
        border:{ type:'solid', color:'D9E2EA', pt:1 },
        fill:'FFFFFF',
        colW:[4.4,2.6,2.8,2.5],
        rowH:0.28,
        margin:2,
        header:true,
        fillHeader: THEME.navy.replace('#',''),
        colorHeader:'FFFFFF',
        color:'0B2A4A',
        autoFit:true,
      });
    }

    // ---------- Class Analysis (from Coverage report / sheet 2) ----------
    {
      const slide = pptx.addSlide();
      addHeader(slide, 'Class Analysis', 'Maintain (HH/HM/MH) • Gain (MM/ML) • Invest (HL) • Others (LL/LM/LH).');

      const rowsScope = getScopeRows(null);
      const stats = calcClassGroupStats(rowsScope);
      const groups = stats.groups || [];

      const hdr = ['Group','Codes','Customers','Contribution %','Target','Actual (Capped)','Ach%'];
      const tblRows = groups.map(g=>[
        g.name,
        g.codes.join(', '),
        fmtInt(g.count),
        safePct(g.contribution),
        fmtInt(g.target),
        fmtInt(g.capped),
        safePct(g.achievement)
      ]);

      addTableSafe(slide, [hdr, ...tblRows], {
        x:0.5, y:1.55, w:12.3, h:2.4,
        fontFace:'Aptos', fontSize:11,
        border:{ type:'solid', color:'D9E2EA', pt:1 },
        fill:'FFFFFF',
        colW:[2.0,3.1,1.5,1.7,1.3,1.7,1.0],
        rowH:0.30,
        margin:2,
        header:true,
        fillHeader: THEME.navy.replace('#',''),
        colorHeader:'FFFFFF',
        color:'0B2A4A',
        autoFit:true,
      });

      // Charts (customer contribution pie + achievement bar)
      if (slide.addChart && typePie){
        addChartSafe(slide, typePie, [{ name:'Customers', labels: groups.map(g=>g.name), values: groups.map(g=>g.count) }], {
          x:0.5, y:4.2, w:5.8, h:3.05,
          showLegend:true,
          legendPos:'r'
        });
      }
      if (slide.addChart && typeBar){
        addChartSafe(slide, typeBar, [{ name:'Ach%', labels: groups.map(g=>g.name), values: groups.map(g=> (isFinite(g.achievement)? g.achievement*100 : 0)) }], {
          x:6.55, y:4.2, w:6.25, h:3.05,
          showLegend:false,
          valAxisMaxVal: 120,
          dataLabelPosition:'outEnd'
        });
      }

      if (stats.unclassified){
        slide.addText(`Unclassified customers: ${fmtInt(stats.unclassified)}`, { x:0.5, y:3.98, w:12.3, h:0.25, fontSize:10, color:'7B8A9A' });
      }
    }

    // ---------- Coaching (Supervisor table + chart) ----------
    {
      const data = computeSupervisorCoachingFromPivot();
      const slide = pptx.addSlide();
      addHeader(slide, 'Coaching', 'Supervisor coaching achievement (Coached ÷ Target Coached Visits) from CRM Dashboard workbook Data sheet.');

      const top = data.slice(0, 10);
      if (slide.addChart && typeBar && top.length){
        addChartSafe(slide, typeBar, [{
          name:'Ach%',
          labels: top.map(x=> safeText(x.supervisor, 16)),
          values: top.map(x=> (isFinite(x.ach)? x.ach*100 : 0))
        }], { x:0.5, y:1.55, w:12.3, h:2.6, showLegend:false, valAxisMaxVal: 150, dataLabelPosition:'outEnd' });
      } else {
        slide.addText('Chart not available — see editable table below.', { x:0.5, y:1.55, w:12.3, h:0.25, fontSize:10, color:'7B8A9A' });
      }

      const hdr = ['Supervisor','Total Coached','Target Coached','Ach%'];
      const rows = data.slice(0, 20).map(x=>[
        safeText(x.supervisor, 38),
        fmtInt(x.total||0),
        fmtInt(x.target||0),
        safePct(x.ach||0)
      ]);

      addTableSafe(slide, [hdr, ...rows], {
        x:0.5, y:4.35, w:12.3, h:2.95,
        fontFace:'Aptos', fontSize:10,
        border:{ type:'solid', color:'D9E2EA', pt:1 },
        fill:'FFFFFF',
        colW:[6.3,2.0,2.0,2.0],
        rowH:0.28,
        margin:2,
        header:true,
        fillHeader: THEME.navy.replace('#',''),
        colorHeader:'FFFFFF',
        color:'0B2A4A',
        autoFit:true,
      });
    }

    // ---------- Breakdown tables (editable) ----------
    {
      const dims = [
        { key:'country', title:'Country Breakdown' },
        { key:'team', title:'Team Breakdown' },
        { key:'rep', title:'Med Rep Breakdown' },
        { key:'specialty', title:'Specialty Breakdown' },
        { key:'class', title:'Class Group Breakdown' },
      ];

      const header = ['Dimension','Customers','Coverage %','Proper %','Target Visits','Target Visits Done','Ach %','Below %','Above %'];

      for (const d of dims){
        const items = calcBreakdown(d.key);
        const rows = items.map(x=>[
          safeText(x.dim, 40),
          fmtInt(x.customers||0),
          safePct(x.coverage||0),
          safePct(x.proper||0),
          fmtInt(x.target||0),
          fmtInt(x.capped||0),
          safePct(x.ach||0),
          safePct(x.below||0),
          safePct(x.above||0),
        ]);

        addTableSlides(d.title, header, rows, { maxRowsPerSlide: 18, colW:[3.8,1.2,1.2,1.2,1.3,1.3,0.9,0.7,0.7] });
      }
    }

    // --- Save PPTX (robust across browsers) ---
    const mime = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';

    const makeBlob = async ()=>{
      // Prefer generating Blob ourselves (avoids FileSaver dependency)
      if (typeof pptx.write === 'function'){
        try{
          const b = await pptx.write('blob');
          if (b) return (b instanceof Blob) ? b : new Blob([b], { type: mime });
        }catch(_e1){ /* ignore */ }
        try{
          const ab = await pptx.write('arraybuffer');
          if (ab) return new Blob([ab], { type: mime });
        }catch(_e2){ /* ignore */ }
      }
      return null;
    };

    const triggerBlobDownload = (blob, fileName)=>{
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = fileName;
      a.rel = 'noopener';
      a.style.display = 'none';
      document.body.appendChild(a);
      a.click();
      // keep URL alive briefly; some browsers need a moment
      setTimeout(()=>{
        try{ URL.revokeObjectURL(url); }catch(_e){}
        try{ a.remove(); }catch(_e){}
      }, 8000);
      return url;
    };

    const offerManualDownload = (blob, fileName)=>{
      const url = URL.createObjectURL(blob);
      let wrap = document.getElementById('pptxDownloadOverlay');
      if (!wrap){
        wrap = document.createElement('div');
        wrap.id = 'pptxDownloadOverlay';
        wrap.style.cssText = [
          'position:fixed','inset:0','display:flex','align-items:center','justify-content:center',
          'background:rgba(2,6,23,.55)','z-index:9999','padding:16px'
        ].join(';');
        wrap.innerHTML = `
          <div style="max-width:520px;width:100%;background:#fff;border-radius:16px;padding:18px 18px 14px;box-shadow:0 20px 60px rgba(2,6,23,.25);font-family:system-ui,-apple-system,Segoe UI,Roboto,Arial,sans-serif;">
            <div style="font-size:16px;font-weight:800;color:#0b2a4a;margin-bottom:6px;">PowerPoint is ready</div>
            <div style="font-size:13px;color:#475569;margin-bottom:12px;line-height:1.35;">If your browser didn’t start the download automatically, click the button below.</div>
            <div style="display:flex;gap:10px;align-items:center;justify-content:flex-end;">
              <button id="pptxCloseBtn" style="border:1px solid #cbd5e1;background:#fff;border-radius:12px;padding:10px 12px;font-weight:700;color:#0b2a4a;cursor:pointer;">Close</button>
              <a id="pptxDownloadLink" href="#" download="" style="background:#18a4a6;color:#fff;text-decoration:none;border-radius:12px;padding:10px 14px;font-weight:800;">Download PPTX</a>
            </div>
            <div style="margin-top:10px;font-size:11px;color:#94a3b8;">Tip: run the dashboard via Live Server (localhost) for the smoothest export.</div>
          </div>
        `;
        document.body.appendChild(wrap);
        wrap.addEventListener('click', (e)=>{
          if (e.target === wrap) hide();
        });
        const hide = ()=>{
          wrap.style.display = 'none';
          // revoke after hiding to avoid memory leaks
          try{ URL.revokeObjectURL(url); }catch(_e){}
        };
        wrap.querySelector('#pptxCloseBtn').addEventListener('click', hide);
      }
      const link = wrap.querySelector('#pptxDownloadLink');
      link.href = url;
      link.download = fileName;
      wrap.style.display = 'flex';

      // Auto-hide after a minute
      setTimeout(()=>{
        try{ if (wrap && wrap.style.display !== 'none') wrap.style.display = 'none'; }catch(_e){}
        try{ URL.revokeObjectURL(url); }catch(_e){}
      }, 60000);

      return url;
    };

    const blob = await makeBlob();

    // If we managed to pick a save handle, write to it (best reliability)
    if (__saveHandle && __saveHandle.createWritable && blob){
      const writable = await __saveHandle.createWritable();
      await writable.write(blob);
      await writable.close();
      toast('PowerPoint saved.', 'ok');
    } else if (blob){
      // Try automatic download
      offerManualDownload(blob, __fname);
      try{ triggerBlobDownload(blob, __fname); }catch(_e){}
      toast('PowerPoint export prepared (editable).', 'ok');
    } else {
      // Last resort (may require FileSaver in some environments)
      await pptx.writeFile({ fileName: __fname });
      toast('PowerPoint exported (editable).', 'ok');
    }
  }catch(err){
    console.error(err);
    toast('PPTX export failed: ' + (err && err.message ? err.message : err), 'warn');
  }finally{
    if (btn){ btn.disabled = false; btn.innerHTML = oldHTML; }
  }
}


  // --------- App flow ----------
  function show(view){
    $('#view-upload').classList.toggle('hidden', view !== 'upload');
    $('#view-dashboard').classList.toggle('hidden', view !== 'dashboard');
    window.scrollTo({top:0, behavior:'smooth'});
  }

  function goDashboard(){
    // Default: select all months? we keep empty set = All.
    // Create dropdowns now that aggRows exists
    initDropdowns();
    show('dashboard');
    setPage(UI.page);
    renderAll();
  }

  function initDropdowns(){
    const make = (hostSel, dim, placeholder) => {
      const host = $(hostSel);
      const dd = new MultiCheckDropdown(host, {
        id: dim,
        placeholder,
        getOptions: () => getOptionsForDim(dim),
        getSelected: () => state.selected[dim],
        setSelected: (s) => { state.selected[dim] = s; },
        onChange: () => { renderAll(); },
      });
      state.dropdowns[dim] = dd;
    };

    make('#filterMonths', 'month', 'Months');
    make('#filterCountry', 'country', 'Countries');
    make('#filterTeam', 'team', 'Teams');
    make('#filterRep', 'rep', 'Reps');
    make('#filterSpec', 'specialty', 'Specialties');
    make('#filterClass', 'class', 'Class');
  }

  function setStatus(text){
    $('#homeStatusPill').textContent = text;
  }

  function updateFileList(files){
    const ul = $('#fileList');
    ul.innerHTML = '';
    if (!files || !files.length){
      ul.innerHTML = '<li class="muted">No files selected.</li>';
      return;
    }
    for (const f of files){
      const li = document.createElement('li');
      li.className = 'ok';
      li.textContent = `${f.name} (${(f.size/1024/1024).toFixed(2)} MB)`;
      ul.appendChild(li);
    }
  }

  async function readFileAsArrayBuffer(file){
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(reader.result);
      reader.onerror = () => reject(reader.error);
      reader.readAsArrayBuffer(file);
    });
  }

  


  // --------- Events ----------
  function bindGlobalClose(){
    document.addEventListener('click', () => closeAllDropdowns(null));
    window.addEventListener('keydown', (e)=>{ if (e.key === 'Escape') closeAllDropdowns(null); });
  }

  function bindTabs(){
    $('#breakTabs').addEventListener('click', (e)=>{
      const btn = e.target.closest('.tab');
      if (!btn) return;
      $$('#breakTabs .tab').forEach(t => t.classList.remove('active'));
      btn.classList.add('active');
      state.activeBreakdown = btn.getAttribute('data-tab');
      renderAll();
    });
  }

  
  
  // --------- Presentation UI (pages / theme / focus) ----------
  const UI = {
    theme: localStorage.getItem('dad_theme') || 'light',
    page: localStorage.getItem('dad_page') || 'overview',
    focus: localStorage.getItem('dad_focus') === '1',
  };

  function toast(msg, kind='info', ms=2400){
    const host = document.getElementById('toastHost');
    if (!host) return;
    const t = document.createElement('div');
    t.className = `toast toast-${kind}`;
    t.innerHTML = `<div class="toast-dot"></div><div class="toast-msg">${safeText(msg, 140)}</div>`;
    host.appendChild(t);
    requestAnimationFrame(()=> t.classList.add('show'));
    setTimeout(()=>{
      t.classList.remove('show');
      setTimeout(()=> t.remove(), 260);
    }, ms);
  }

  function applyTheme(){
    if (UI.theme === 'dark') document.body.setAttribute('data-theme', 'dark');
    else document.body.removeAttribute('data-theme');

    const icon = document.querySelector('#btnTheme .icon');
    if (icon) icon.textContent = (UI.theme === 'dark') ? '☀' : '☾';
  }

  function setFocus(on){
    UI.focus = !!on;
    localStorage.setItem('dad_focus', UI.focus ? '1' : '0');
    const shell = document.getElementById('dashShell');
    if (shell) shell.classList.toggle('is-focus', UI.focus);
  }

  function setPage(page){
    UI.page = page || 'overview';
    localStorage.setItem('dad_page', UI.page);

    const pages = document.querySelectorAll('#dashPages .dash-page');
    pages.forEach(p => p.classList.toggle('active', p.getAttribute('data-page') === UI.page));
    const links = document.querySelectorAll('#pageNav .side-link');
    links.forEach(b => b.classList.toggle('active', b.getAttribute('data-page') === UI.page));

    // keep the experience snappy and consistent
    window.scrollTo({ top: 0, behavior: 'smooth' });
  
  requestAnimationFrame(() => resizeAllCharts());
}

function resizeAllCharts(){
  const seen = new Set();
  const walk = (obj) => {
    if (!obj || seen.has(obj)) return;
    seen.add(obj);
    if (typeof obj.resize === 'function' && typeof obj.update === 'function'){
      try{ obj.resize(); }catch(e){}
      return;
    }
    if (Array.isArray(obj)) return obj.forEach(walk);
    if (typeof obj === 'object') Object.values(obj).forEach(walk);
  };
  walk(state.charts);
}


  function bindPresentationUI(){
    applyTheme();
    setFocus(UI.focus);

    const btnTheme = document.getElementById('btnTheme');
    if (btnTheme){
      btnTheme.addEventListener('click', ()=>{
        UI.theme = (UI.theme === 'dark') ? 'light' : 'dark';
        localStorage.setItem('dad_theme', UI.theme);
        applyTheme();
        toast(UI.theme === 'dark' ? 'Dark mode enabled' : 'Light mode enabled');
      });
    }

    const btnFocus = document.getElementById('btnFocus');
    if (btnFocus){
      btnFocus.addEventListener('click', ()=>{
        setFocus(!UI.focus);
        toast(UI.focus ? 'Focus mode on' : 'Focus mode off');
      });
    }

    const nav = document.getElementById('pageNav');
    if (nav){
      nav.addEventListener('click', (e)=>{
        const btn = e.target.closest('.side-link');
        if (!btn) return;
        setPage(btn.getAttribute('data-page'));
      });
    }
  }

  function updateInsights(kpis){
    const topEl = document.getElementById('insightTop');
    const lowEl = document.getElementById('insightLow');
    const focusEl = document.getElementById('insightFocus');
    if (!topEl || !lowEl || !focusEl) return;

    // Pick an "outer" dimension automatically
    let dim = 'country';
    if (state.selected.country && state.selected.country.size === 1) dim = 'team';
    if (state.selected.team && state.selected.team.size === 1) dim = 'rep';

    const items = calcBreakdown(dim) || [];
    if (!items.length){
      topEl.textContent = '—';
      lowEl.textContent = '—';
    }else{
      const top = items[0];
      const low = items[items.length - 1];
      topEl.textContent = `${top.dim} • Ach ${fmtPct(top.ach)} • Cust ${fmtInt(top.customers)}`;
      lowEl.textContent = `${low.dim} • Ach ${fmtPct(low.ach)} • Cust ${fmtInt(low.customers)}`;
    }

    // Focus KPI: nudge toward your thresholds
    let focus = 'All KPIs look healthy.';
    if (kpis.properCoverage < 0.85) focus = `Proper Coverage below 85% (${fmtPct(kpis.properCoverage)})`;
    else if (kpis.coverage < 0.90) focus = `Coverage below 90% (${fmtPct(kpis.coverage)})`;
    else if (kpis.achievementCapped < 1.0) focus = `Target Achievement under 100% (${fmtPct(kpis.achievementCapped)})`;
    focusEl.textContent = focus;
  }


// --------- Worker-based Excel parsing (v10: prevents UI freeze) ----------
  
function createParserWorker(){
    const code = `
      // Robust CRM parser worker (aggregates rows to avoid huge transfers)
      try{
        self.importScripts('https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js');
      }catch(e){
        // If CDN blocked, fail fast so main thread can show a helpful message.
        self.postMessage({ type:'error', message:'Failed to load XLSX library in worker (CDN blocked).' });
      }

      const SEP = '\\u001F';

      function normHeader(s){
        return String(s ?? '')
          .trim()
          .toLowerCase()
          .replace(/\\s+/g,' ')
          .replace(/[^\\w\\s]/g,'')
          .replace(/\\s/g,'');
      }
      function toNum(v){
        if (v == null || v === '') return 0;
        if (typeof v === 'number' && isFinite(v)) return v;
        const s = String(v).replace(/,/g,'').trim();
        const n = parseFloat(s);
        return isFinite(n) ? n : 0;
      }
      function parseMonth(v){
        if (v == null || v === '') return 'Unknown';
        if (v instanceof Date && !isNaN(v.getTime())){
          const y = v.getFullYear();
          const m = String(v.getMonth()+1).padStart(2,'0');
          return y + '-' + m;
        }
        if (typeof v === 'number' && isFinite(v) && self.XLSX?.SSF){
          try{
            const d = XLSX.SSF.parse_date_code(v);
            if (d && d.y && d.m){
              return d.y + '-' + String(d.m).padStart(2,'0');
            }
          }catch(_){}
        }
        const s = String(v).trim();
        let m = s.match(/^(\\d{4})[-\\/](\\d{1,2})/);
        if (m) return m[1] + '-' + String(parseInt(m[2],10)).padStart(2,'0');
        if (/^\\d{4}-\\d{2}/.test(s)) return s.slice(0,7);
        return s || 'Unknown';
      }

      function normClass(v){
        const s = String(v ?? '').trim().toUpperCase();
        const m = s.match(/\\b(HH|HM|MH|MM|ML|HL|LM|LL)\\b/);
        return m ? m[1] : (s || '');
      }

      function isPharmacyRow({ specialty, customerType, class: cls }){
        const s = String(specialty ?? '').toLowerCase();
        const t = String(customerType ?? '').toLowerCase();
        const c = String(cls ?? '').toLowerCase();
        return s.includes('pharm') || t.includes('pharm') || c.includes('pharm');
      }

      function getCell(ws, r, c){
        const addr = XLSX.utils.encode_cell({ r, c });
        const cell = ws[addr];
        return cell ? cell.v : '';
      }

      function findHeaderRow(ws, range){
        const must = ['country','frequency','visitfrequency'];
        const max = Math.min(range.e.r, range.s.r + 20);
        for (let r = range.s.r; r <= max; r++){
          const parts = [];
          for (let c = range.s.c; c <= range.e.c; c++){
            parts.push(normHeader(getCell(ws, r, c)));
          }
          const score = must.reduce((acc, k)=> acc + (parts.some(h => h.includes(k)) ? 1 : 0), 0);
          if (score >= 2) return r;
        }
        return range.s.r;
      }

      function detectColumns(header){
        const hNorm = header.map(normHeader);
        const map = new Map();

        function pick(canon, synonyms){
          for (const s of synonyms){
            const sn = normHeader(s);
            const idx = hNorm.findIndex(h => h === sn || h.includes(sn));
            if (idx !== -1){ map.set(canon, idx); return; }
          }
        }

        // Exact headers in your file + robust fallbacks
        pick('month', ['Period','period','month','date','yyyymm','monthyear']);
        pick('team', ['TeamName','teamname','team','line','sales team']);
        pick('rep', ['Employee','employee','rep','medical rep','med rep','representative','mr']);
        pick('country', ['Country','country','cntry']);
        pick('customer', ['Customer','customer','doctor','hcp','account','customer name','hcp name','account name']);
        pick('customerId', ['customer id','customer code','account id','account code','hcp id','hcp code','doctor id','doctor code','sap code']);
        pick('customerType', ['sub Type','sub type','subtype','customer type','account type','type','segment']);
        pick('class', ['class','customer class','classification','segment class','abc','abc class','potential class']);
        pick('specialty', ['Speciality','speciality','specialty','spec']);
        pick('target', ['Frequency','frequency','target visits','target','planned frequency']);
        pick('actual', ['Visit Frequency','visit frequency','visitfrequency','actual visits','actual','visits']);

        return map;
      }

      function sheetToAgg(ws, sheetName, globalMap, progress){
        const ref = ws['!ref'];
        if (!ref) return { usable:false, rowsAdded:0 };
        const range = XLSX.utils.decode_range(ref);

        const headerRow = findHeaderRow(ws, range);
        const header = [];
        for (let c = range.s.c; c <= range.e.c; c++){
          header.push(getCell(ws, headerRow, c));
        }
        const colMap = detectColumns(header);

        const ok = colMap.has('country') && colMap.has('target') && colMap.has('actual');
        if (!ok) return { usable:false, rowsAdded:0, colMapKeys:Array.from(colMap.keys()) };

        // Column indices (absolute within sheet)
        const cMonth = colMap.has('month') ? (range.s.c + colMap.get('month')) : null;
        const cCountry = range.s.c + colMap.get('country');
        const cTeam = colMap.has('team') ? (range.s.c + colMap.get('team')) : null;
        const cRep = colMap.has('rep') ? (range.s.c + colMap.get('rep')) : null;
        const cSpec = colMap.has('specialty') ? (range.s.c + colMap.get('specialty')) : null;
        const cCust = colMap.has('customer') ? (range.s.c + colMap.get('customer')) : null;
        const cCustId = colMap.has('customerId') ? (range.s.c + colMap.get('customerId')) : null;
        const cType = colMap.has('customerType') ? (range.s.c + colMap.get('customerType')) : null;
        const cClass = colMap.has('class') ? (range.s.c + colMap.get('class')) : null;
        const cTarget = range.s.c + colMap.get('target');
        const cActual = range.s.c + colMap.get('actual');

        let added = 0;
        let processed = 0;

        for (let r = headerRow + 1; r <= range.e.r; r++){
          const country = String(getCell(ws, r, cCountry) ?? '').trim();
          if (!country) { continue; }

          const month = cMonth == null ? 'Unknown' : parseMonth(getCell(ws, r, cMonth));
          const team = cTeam == null ? '' : String(getCell(ws, r, cTeam) ?? '').trim();
          const rep = cRep == null ? '' : String(getCell(ws, r, cRep) ?? '').trim();
          const specialty = cSpec == null ? '' : String(getCell(ws, r, cSpec) ?? '').trim();
          const customer = cCust == null ? '' : String(getCell(ws, r, cCust) ?? '').trim();
          const customerId = cCustId == null ? '' : String(getCell(ws, r, cCustId) ?? '').trim();
          const customerType = cType == null ? '' : String(getCell(ws, r, cType) ?? '').trim();
          const rawClass = cClass == null ? '' : String(getCell(ws, r, cClass) ?? '').trim();
          const cls = normClass(rawClass) || String(rawClass || '').trim() || normClass(customerType);

          const target = toNum(getCell(ws, r, cTarget));
          const actual = toNum(getCell(ws, r, cActual));

          // ignore empty metrics rows
          if (!customer && !team && !rep && !specialty && target === 0 && actual === 0) continue;

          const custName = customer || '(Unknown)';
          const custKey = (customerId && customerId !== '0') ? customerId : custName;
          const key = [month, country, team, rep, specialty, custKey].join(SEP);
          const prev = globalMap.get(key);
          if (prev){
            prev.target += target;
            prev.actual += actual;
          }else{
            const row = {
              month, country, team, rep, specialty,
              customer: custName,
              customerKey: custKey,
              customerName: custName,
              customerId: customerId || '',
              customerType,
              class: cls,
              classCode: cls,
              target, actual,
              isPharmacy: isPharmacyRow({ specialty, customerType, class: cls }),
              __sheet: sheetName
            };
            globalMap.set(key, row);
            added += 1;
          }

          processed += 1;
          if (processed % 5000 === 0){
            progress.rowsDone += 5000;
            self.postMessage({ type:'progress', sheetsDone: progress.sheetsDone, rowsDone: progress.rowsDone });
          }
        }

        return { usable:true, rowsAdded:added, colMapKeys:Array.from(colMap.keys()) };
      }

      self.onmessage = async (e) => {
        const files = e.data?.files || [];
        const globalMap = new Map();
        const detected = { sheetsParsed: 0, columns: [], warnings: [], rowsAggregated: 0 };

        const progress = { sheetsDone: 0, rowsDone: 0 };
        let anyUsable = false;
        const colKeySet = new Set();

        for (const f of files){
          try{
            const wb = XLSX.read(f.buf, { type:'array', cellDates:true });
            for (const sheetName of wb.SheetNames){
              const ws = wb.Sheets[sheetName];
              detected.sheetsParsed += 1;
              progress.sheetsDone = detected.sheetsParsed;

              const res = sheetToAgg(ws, sheetName, globalMap, progress);
              if (res.usable){
                anyUsable = true;
                (res.colMapKeys || []).forEach(k => colKeySet.add(k));
              }
              // emit a sheet progress ping
              self.postMessage({ type:'progress', sheetsDone: progress.sheetsDone, rowsDone: progress.rowsDone });
            }
          }catch(err){
            detected.warnings.push('Failed to read: ' + (f.name || 'file'));
          }
        }

        detected.columns = Array.from(colKeySet).sort();
        detected.rowsAggregated = globalMap.size;

        if (!anyUsable || globalMap.size === 0){
          detected.warnings.push('No usable CRM data detected (check headers: Country / Frequency / Visit Frequency).');
        }

        self.postMessage({ type:'result', rows: Array.from(globalMap.values()), detected });
      };
    `;
    const blob = new Blob([code], {type:'application/javascript'});
    return new Worker(URL.createObjectURL(blob));
  }



  // --------- Dashboard Workbook (CRM Dashboard) extraction (v15) ----------
// Goal:
// - Use month-tab pivot data (Jan/Feb/.../Dec) so Executive Snapshot responds to filters
// - Read coaching % "as-is" and supervisor coaching directly from pivot (no recalculation)
// - Align Avg Daily Visits to pivot: (Visits / Visit Days) ÷ (Visit Days)

function toNumLoose(v){
  if (v == null || v === '') return 0;
  if (typeof v === 'number' && isFinite(v)) return v;
  const s = String(v).replace(/,/g,'').trim();
  const n = parseFloat(s);
  return isFinite(n) ? n : 0;
}

function normalizePct(v){
  // Excel may store % as 0.65 or 65 or even "65%".
  const n = toNumLoose(v);
  if (!isFinite(n)) return 0;
  if (n > 1 && n <= 100) return n / 100;
  if (n > 100 && n <= 10000) return n / 10000; // extremely defensive
  return n;
}

function getCellV(ws, addr){
  try{ return ws?.[addr]?.v; }catch(_){ return undefined; }
}

function parseDataSheet(ws){
  // Read the Dashboard workbook "Data" sheet as the single source of truth for core KPIs.
  // This sheet is already calculated in Excel per Month/Country/Team/Rep, so we should
  // only FILTER + AGGREGATE it (NOT recompute from the CRM raw sheet).
  const out = [];
  if (!ws || !ws['!ref']) return out;

  const range = XLSX.utils.decode_range(ws['!ref']);

  // Header row is row 1 in this sheet
  const headers = [];
  for (let c = range.s.c; c <= range.e.c; c++){
    const addr = XLSX.utils.encode_cell({ r: range.s.r, c });
    headers.push(String(ws[addr]?.v ?? '').replace(/\u00A0/g,' ').trim());
  }
  const idx = new Map();
  headers.forEach((h,i)=> idx.set(h, i));

  function cell(r, i){
    const c = range.s.c + i;
    const addr = XLSX.utils.encode_cell({ r, c });
    return ws[addr]?.v;
  }

  // Required columns (names as seen in the provided workbook)
  const req = [
    'Month','Country','Supervisor','Med Rep','Team',
    'Grand Total','Visit Days',
    'Target Working Days','Non-reported Days',
    'Avg Daily Visit Per Visit Days','Daily Visit Target',
    'Target Visits','Target Visits Done',
    'Target Customers','Target Customers Visited',
    'Fully Covered','Coached','Target Coached Visits'
  ];
  const ok = req.every(k => idx.has(k));
  if (!ok) return out;

  for (let r = range.s.r + 1; r <= range.e.r; r++){
    const monthRaw = cell(r, idx.get('Month'));
    const monthLabel = String(monthRaw ?? '').replace(/\u00A0/g,' ').trim();
    const monthNorm = monthLabelToYYYYMM(monthLabel) || monthLabel;

    const country = String(cell(r, idx.get('Country')) ?? '').replace(/\u00A0/g,' ').trim();
    const supervisor = String(cell(r, idx.get('Supervisor')) ?? '').replace(/\u00A0/g,' ').trim();
    const rep = String(cell(r, idx.get('Med Rep')) ?? '').replace(/\u00A0/g,' ').trim();
    const team = String(cell(r, idx.get('Team')) ?? '').replace(/\u00A0/g,' ').trim();

    if (!country && !team && !rep && !supervisor) continue;

    out.push({
      monthLabel, monthNorm,
      country, supervisor, rep, team,

      // Activity
      grandTotal: toNumLoose(cell(r, idx.get('Grand Total'))),
      visitDays: toNumLoose(cell(r, idx.get('Visit Days'))),

      targetWD: toNumLoose(cell(r, idx.get('Target Working Days'))),
      nonReported: toNumLoose(cell(r, idx.get('Non-reported Days'))),

      avgDaily: toNumLoose(cell(r, idx.get('Avg Daily Visit Per Visit Days'))),
      dailyTarget: toNumLoose(cell(r, idx.get('Daily Visit Target'))),

      targetVisits: toNumLoose(cell(r, idx.get('Target Visits'))),
      targetVisitsDone: toNumLoose(cell(r, idx.get('Target Visits Done'))),

      targetCustomers: toNumLoose(cell(r, idx.get('Target Customers'))),
      visitedCustomers: toNumLoose(cell(r, idx.get('Target Customers Visited'))),
      fullyCovered: toNumLoose(cell(r, idx.get('Fully Covered'))),

      coached: toNumLoose(cell(r, idx.get('Coached'))),
      targetCoached: toNumLoose(cell(r, idx.get('Target Coached Visits')))
    });
  }

  return out;
}


function buildHeaderIndex(ws, headerRow1=2){
  // headerRow1: 1-based row number where headers exist
  // Returns a plain object keyed by normalized header (normHdr) -> column index (0-based)
  const out = {};
  if (!ws || !ws['!ref']) return out;
  const range = XLSX.utils.decode_range(ws['!ref']);
  const r = (headerRow1 - 1);
  for (let c = range.s.c; c <= range.e.c; c++){
    const addr = XLSX.utils.encode_cell({ r, c });
    const v = ws[addr]?.v;
    const h = String(v ?? '').replace(/\u00A0/g,' ').trim();
    if (!h) continue;

    const key = normHdr(h);
    if (!key) continue;

    // Prevent header collisions like:
    // "Fully Covered Customers" vs "Fully Covered Customers %"
    if (out[key] == null) out[key] = c;
    else {
      // rare duplicates: keep the first, but expose a fallback key
      let k2 = key + ' 2';
      let i = 2;
      while (out[k2] != null && i < 9){
        i++;
        k2 = key + ' ' + i;
      }
      out[k2] = c;
    }
  }
  return out;
}

function normHdr(s){
  const raw = String(s ?? '').replace(/\u00A0/g,' ').trim();
  const hasPct = /%|\bpct\b|\bpercentage\b/i.test(raw);
  let n = raw
    .toLowerCase()
    .replace(/[^a-z0-9]+/g,' ')
    .trim()
    .replace(/\s+/g,' ');
  if (hasPct && !/\bpct\b/.test(n)) n = n + ' pct';
  return n;
}


function colByHeader(hMap, ...names){
  for (const nm of names){
    if (!nm) continue;
    const target = normHdr(nm);
    if (target && hMap[target] != null) return hMap[target];

    const wantPct = /\bpct\b/.test(target);

    // Fuzzy pass 1: prefer matching same "pct-ness"
    for (const [k, idx] of Object.entries(hMap)){
      if (!k) continue;
      const isPct = /\bpct\b/.test(k);
      if (wantPct !== isPct) continue;
      if (k.includes(target) || target.includes(k)) return idx;
    }

    // Fuzzy pass 2: anything that resembles it
    for (const [k, idx] of Object.entries(hMap)){
      if (!k) continue;
      if (k.includes(target) || target.includes(k)) return idx;
    }
  }
  return null;
}


function cellAt(ws, row1, colIndex){
  // row1: 1-based
  const addr = XLSX.utils.encode_cell({ r: row1 - 1, c: colIndex });
  return ws?.[addr]?.v;
}

function monthTabToMM(tab){
  const t = String(tab||'').trim().slice(0,3).toLowerCase();
  const map = { jan:'01',feb:'02',mar:'03',apr:'04',may:'05',jun:'06',jul:'07',aug:'08',sep:'09',oct:'10',nov:'11',dec:'12' };
  return map[t] || null;
}

function detectPivotHeaderRow(ws){
  // Try to locate the header row (1-based). Most files use row 2, but be defensive.
  if (!ws || !ws['!ref']) return 2;
  const range = XLSX.utils.decode_range(ws['!ref']);
  const maxScan = Math.min(8, range.e.r + 1);
  let best = { row1: 2, score: -1 };

  const want = [
    'Row Labels',
    'Team',
    'Target Visits',
    'Target Customers',
    'Fully Covered Customers'
  ].map(normHdr);

  for (let row1 = 1; row1 <= maxScan; row1++){
    const h = buildHeaderIndex(ws, row1);
    let score = 0;
    for (const w of want){
      if (h[w] != null) score++;
    }
    if (score > best.score) best = { row1, score };
  }

  return best.score >= 2 ? best.row1 : 2;
}

function parsePivotMonthTab(ws, tabName, year, countryHints){
  const out = { tab: tabName, monthNorm: null, reps: [], sups: [], countries: new Set(), grandTotals: null, countryTotals: {} };
  if (!ws || !ws['!ref']) return out;

  const range = XLSX.utils.decode_range(ws['!ref']);
  function cellAt(r, c){
    const addr = XLSX.utils.encode_cell({ r, c });
    return ws[addr]?.v;
  }

  // Determine monthNorm from tabName + year
  const monthMap = { Jan:'01', Feb:'02', Mar:'03', Apr:'04', May:'05', Jun:'06', Jul:'07', Aug:'08', Sep:'09', Oct:'10', Nov:'11', Dec:'12' };
  if (monthMap[tabName]) out.monthNorm = `${year}-${monthMap[tabName]}`;

  // Detect header row + build index
  const headerRow1 = detectPivotHeaderRow(ws);
  const headerIndex = buildHeaderIndex(ws, headerRow1);

  // Key columns
  const cRowLabels = colByHeader(headerIndex, 'Row Labels', 'RowLabels') ?? range.s.c;
  const cTeam = colByHeader(headerIndex, 'Team');

  const cTargetWD = colByHeader(headerIndex, 'Target Working Days');
  const cVisitDays = colByHeader(headerIndex, 'Visit Days');
  const cNonReported = colByHeader(headerIndex, 'Non-reported Days', 'Non-reported days');

  const cVisits = colByHeader(headerIndex, 'Visits / Visit Days', 'Visits/Visit Days', 'Visits / Visit Days ');
  const cDailyTarget = colByHeader(headerIndex, 'Daily Visit Target');

  const cTargetVisits = colByHeader(headerIndex, 'Target Visits', 'Target visits', 'Target Vis', 'Planned Visits', 'Planned');
  const cCappedVisits = colByHeader(headerIndex, 'Target Visits Done Capped', 'Target Visits Done (Capped)', 'Actual Capped', 'Target Visits Capped', 'Capped Visits');

  const cTargetCustomers = colByHeader(headerIndex, 'Target Customers');
  const cVisitedCustomers = colByHeader(headerIndex, 'Target Customers Visited');
  const cFullyCovered = colByHeader(headerIndex, 'Fully Covered Customers'); // COUNT (NOT %)

  // Coaching columns
  const cCoached = colByHeader(headerIndex, 'Coached');
  const cSingle = colByHeader(headerIndex, 'Single Visit');
  const cTotalCoach = colByHeader(headerIndex, 'Total');
  const cTargetCoached = colByHeader(headerIndex, 'Target Coached Visits');
  const cCoachAch = colByHeader(headerIndex, 'Coaching Achiev. %', 'Coaching Achiev.%');

  function readCore(rr){
    const coached = cCoached!=null ? toNumLoose(cellAt(rr, cCoached)) : 0;
    const single = cSingle!=null ? toNumLoose(cellAt(rr, cSingle)) : 0;
    const totalCoach = cTotalCoach!=null ? toNumLoose(cellAt(rr, cTotalCoach)) : (coached + single);
    const targetCoached = cTargetCoached!=null ? toNumLoose(cellAt(rr, cTargetCoached)) : 0;

    return {
      targetWD: cTargetWD!=null ? toNumLoose(cellAt(rr, cTargetWD)) : 0,
      visitDays: cVisitDays!=null ? toNumLoose(cellAt(rr, cVisitDays)) : 0,
      nonReported: cNonReported!=null ? toNumLoose(cellAt(rr, cNonReported)) : 0,

      visits: cVisits!=null ? toNumLoose(cellAt(rr, cVisits)) : 0,
      dailyTarget: cDailyTarget!=null ? toNumLoose(cellAt(rr, cDailyTarget)) : 0,

      targetVisits: cTargetVisits!=null ? toNumLoose(cellAt(rr, cTargetVisits)) : 0,
      cappedVisits: cCappedVisits!=null ? toNumLoose(cellAt(rr, cCappedVisits)) : 0,

      targetCustomers: cTargetCustomers!=null ? toNumLoose(cellAt(rr, cTargetCustomers)) : 0,
      visitedCustomers: cVisitedCustomers!=null ? toNumLoose(cellAt(rr, cVisitedCustomers)) : 0,
      fullyCovered: cFullyCovered!=null ? toNumLoose(cellAt(rr, cFullyCovered)) : 0,

      coached,
      single,
      totalCoach,
      targetCoached,
      coachAch: cCoachAch!=null ? normalizePct(cellAt(rr, cCoachAch)) : (targetCoached ? (totalCoach/targetCoached) : 0)
    };
  }

  // Lookahead helper: find next non-empty row (label or team) to classify country vs supervisor rows
  function nextNonEmptyRow(rr){
    for (let r2 = rr + 1; r2 <= range.e.r; r2++){
      const l2 = String(cellAt(r2, cRowLabels) ?? '').replace(/\u00A0/g,' ').trim();
      const t2 = String((cTeam!=null ? cellAt(r2, cTeam) : '') ?? '').replace(/\u00A0/g,' ').trim();
      if (l2 || t2) return { label: l2, team: t2 };
    }
    return { label:'', team:'' };
  }

  let currentCountry = null;
  let currentSupervisor = null;

  // Data starts after header row
  const startR = (headerRow1); // 0-based index of first data row (headerRow1 is 1-based)
  for (let rr = startR; rr <= range.e.r; rr++){
    const labelRaw = cellAt(rr, cRowLabels);
    const label = String(labelRaw ?? '').replace(/\u00A0/g,' ').trim();
    const teamRaw = (cTeam!=null) ? cellAt(rr, cTeam) : null;
    const team = String(teamRaw ?? '').replace(/\u00A0/g,' ').trim();

    if (!label && !team) continue;

    // Grand Total row
    if (/^grand\s+total$/i.test(label)){
      out.grandTotals = readCore(rr);
      currentCountry = null;
      currentSupervisor = null;
      continue;
    }

    // Ignore "Total X" combined rows (they are not a real country slice and can corrupt matching)
    if (!team && /^total\s+/i.test(label)){
      continue;
    }

    // Country / Supervisor rows have empty team
    if (!team){
      const nxt = nextNonEmptyRow(rr);
      const isCountryRow = !String(nxt.team || '').trim(); // if next row has no team -> this row is a country boundary

      if (isCountryRow){
        const countryName = normalizeCountryLabel(label) || label || null;

        // Exclude Jordan Sales country section entirely
        if (isExcludedPivotCountry(countryName)){
          currentCountry = null;
          currentSupervisor = null;
          continue;
        }

        currentCountry = countryName;
        currentSupervisor = null;

        if (currentCountry){
          out.countries.add(currentCountry);
          out.countryTotals[currentCountry] = readCore(rr);
        }
        continue;
      }

      // Supervisor row
      if (currentCountry && !isExcludedPivotCountry(currentCountry)){
        currentSupervisor = label || null;
        out.sups.push({
          monthNorm: out.monthNorm,
          tab: tabName,
          country: currentCountry,
          supervisor: currentSupervisor || 'Unknown',
          ...readCore(rr)
        });
      }
      continue;
    }

    // Rep row
    if (currentCountry && currentSupervisor && !isExcludedPivotCountry(currentCountry) && !isExcludedTeam(team)){
      out.reps.push({
        monthNorm: out.monthNorm,
        tab: tabName,
        country: currentCountry,
        supervisor: currentSupervisor,
        rep: label,
        team,
        ...readCore(rr)
      });
    }
  }

  return out;
}

function parseDashboardWorkbook(buf, fileName){
  try{
    const wb = XLSX.read(buf, { type:'array' });
    const summary = {
      fileName,
      year: null,
      totals: {},
      monthTabs: {},
      availableMonths: [],
      dataRows: []
    };


// Read totals from "Total DAD" (and detect workbook month/year)
const totalSheetName = (wb.SheetNames || []).find(n => String(n ?? '').replace(/\u00A0/g,' ').trim().toLowerCase() === 'total dad') || 'Total DAD';
const totalWs = wb.Sheets[totalSheetName];

if (totalWs){
  const b2 = getCellV(totalWs,'B2');
  const yearMatch = String(b2 ?? '').match(/(20\d{2})/);
  summary.year = yearMatch ? parseInt(yearMatch[1],10) : (new Date()).getFullYear();

  // Month label like "Nov 2025" -> "2025-11"
  summary.monthNorm = monthLabelToYYYYMM(b2) || null;

  // Totals are already calculated in the workbook — take them "as-is"
  summary.totals = {
    totalKpi: normalizePct(getCellV(totalWs,'N3')),
    properCoverage: normalizePct(getCellV(totalWs,'N4')),
    reportedDays: normalizePct(getCellV(totalWs,'N5')),
    dailyVisitTarget: normalizePct(getCellV(totalWs,'N6')),
    targetVisits: normalizePct(getCellV(totalWs,'N7')),
    coverage: normalizePct(getCellV(totalWs,'N8')),
    coaching: normalizePct(getCellV(totalWs,'N9')),
  };
} else {
  summary.year = (new Date()).getFullYear();
  summary.monthNorm = null;
  summary.totals = {
    totalKpi: 0, properCoverage: 0, reportedDays: 0, dailyVisitTarget: 0, targetVisits: 0, coverage: 0, coaching: 0
  };
}

    // Parse Data sheet first to harvest stable Country names (helps detect "Total Jordan" patterns)
    const dataWs = wb.Sheets['Data'];
    if (dataWs){
      summary.dataRows = parseDataSheet(dataWs);
    }
    const countryHints = new Set((summary.dataRows || []).map(r => r.country).filter(Boolean));

    // Parse month tabs
    const tabs = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
    for (const tab of tabs){
      const ws = wb.Sheets[tab];
      if (!ws) continue;
      const parsed = parsePivotMonthTab(ws, tab, summary.year, countryHints);
      if (!parsed || !parsed.monthNorm) continue;

      summary.monthTabs[tab] = {
        monthNorm: parsed.monthNorm,
        reps: parsed.reps || [],
        sups: parsed.sups || [],
        countries: Array.from(parsed.countries || []),
        grandTotals: parsed.grandTotals || null,
        countryTotals: parsed.countryTotals || {}
      };
      summary.availableMonths.push(parsed.monthNorm);
    }

    summary.availableMonths = Array.from(new Set(summary.availableMonths)).sort();
    return summary;
  }catch(err){
    console.error('parseDashboardWorkbook failed', err);
    return null;
  }
}
function matchesSet(val, set){
  if (!set || !set.size) return true;
  return set.has(val);
}

// Normalized (loose) matching for Dashboard-workbook dimensions.
// Needed because the CRM raw file and the CRM Dashboard workbook sometimes differ
// by prefixes like "Total Jordan", case, extra spaces, or non‑breaking spaces.
function normDimVal(v){
  return String(v ?? '')
    .replace(/\u00A0/g, ' ')
    .replace(/[_\-]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
}

function normalizeCountryLabel(label){
  // Keep the raw label (do NOT strip "Total ..."). "Total X" rows are handled explicitly in pivot parsing.
  const s = String(label ?? '')
    .replace(/\u00A0/g, ' ')
    .replace(/[_\-]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  return s;
}

function resolveHintValue(hints, value){
  if (!hints || !hints.size) return value;
  const key = normDimVal(value);
  for (const h of hints){
    if (normDimVal(h) === key) return h;
  }
  return value;
}

function findKeyInObjectByNorm(obj, wanted){
  if (!obj) return null;
  const want = normDimVal(wanted);
  for (const k of Object.keys(obj)){
    if (normDimVal(k) === want) return k;
  }
  return null;
}
function getDashboardScopeMonths(){
  // Prefer user-selected months; else use workbook month; else use latest available month
  let months = state.selected.month.size ? Array.from(state.selected.month) : [];
  if (!months.length && state.summary?.monthNorm) months = [state.summary.monthNorm];
  if (!months.length && state.summary?.availableMonths?.length) months = [state.summary.availableMonths[state.summary.availableMonths.length - 1]];
  if (!months.length) return [];

  // Cumulative: include all months up to latest selected
  if (state.cumulative && state.summary?.availableMonths?.length){
    const maxM = months.slice().sort().pop();
    months = state.summary.availableMonths.filter(m => m <= maxM);
  }

  return months.slice().sort();
}

function getPivotForMonths(monthNorms){
  const reps = [];
  const sups = [];
  const tabs = [];
  if (!state.summary || !state.summary.monthTabs) return { reps, sups, tabs };

  for (const m of monthNorms){
    const tab = yyyymmToMonTab(m);
    if (!tab) continue;
    const t = state.summary.monthTabs[tab];
    if (!t) continue;
    tabs.push(tab);
    reps.push(...(t.reps || []));
    sups.push(...(t.sups || []));
  }
  return { reps, sups, tabs: Array.from(new Set(tabs)) };
}


function getPivotBreakdown(dim){
  // KPI breakdown for Country / Team / Med Rep based on Dashboard workbook Data sheet.
  // This ensures the table numbers match Excel exactly.
  if (!['country','team','rep'].includes(dim)) return new Map();
  if (!state.summaryDataRows || !state.summaryDataRows.length) return new Map();

  const monthNorms = getDashboardScopeMonths();
  if (!monthNorms.length) return new Map();
  const mset = new Set(monthNorms.map(String));

  const selCountry = new Set(Array.from(state.selected.country || []).map(normDimVal));
  const selTeam    = new Set(Array.from(state.selected.team || []).map(normDimVal));
  const selRep     = new Set(Array.from(state.selected.rep || []).map(normDimVal));

  function matchesLoose(val, normSet){
    if (!normSet || !normSet.size) return true;
    return normSet.has(normDimVal(val));
  }

  const sums = new Map();

  for (const r of state.summaryDataRows){
    if (!mset.has(String(r.monthNorm))) continue;

    // Apply active filters
    if (!matchesLoose(r.country, selCountry)) continue;
    if (!matchesLoose(r.team, selTeam)) continue;
    if (!matchesLoose(r.rep, selRep)) continue;

    const key =
      dim === 'country' ? ((r.country || 'Unknown').trim() || 'Unknown') :
      dim === 'team' ? ((r.team || 'Unknown').trim() || 'Unknown') :
      ((r.rep || 'Unknown').trim() || 'Unknown');

    if (!sums.has(key)){
      sums.set(key, {
        visitDays: 0,
        visits: 0,
        targetVisits: 0,
        cappedVisits: 0,
        targetCustomers: 0,
        visitedCustomers: 0,
        fullyCovered: 0
      });
    }

    const a = sums.get(key);
    a.visitDays += toNumLoose(r.visitDays);
    a.visits += toNumLoose(r.grandTotal);
    a.targetVisits += toNumLoose(r.targetVisits);
    a.cappedVisits += toNumLoose(r.targetVisitsDone);
    a.targetCustomers += toNumLoose(r.targetCustomers);
    a.visitedCustomers += toNumLoose(r.visitedCustomers);
    a.fullyCovered += toNumLoose(r.fullyCovered);
  }

  const out = new Map();
  for (const [k, a] of sums.entries()){
    const cov = a.targetCustomers ? (a.visitedCustomers / a.targetCustomers) : 0;
    const prop = a.targetCustomers ? (a.fullyCovered / a.targetCustomers) : 0;
    const ach = a.targetVisits ? (a.cappedVisits / a.targetVisits) : 0;

    out.set(k, {
      // NOTE: Do NOT clamp at 100% — Excel can legitimately exceed 100% for some KPIs.
      coverage: Math.max(0, cov),
      proper: Math.max(0, prop),
      target: a.targetVisits,
      actual: a.visits,
      capped: a.cappedVisits,
      ach: Math.max(0, ach),

      targetCustomers: a.targetCustomers,
      visitedCustomers: a.visitedCustomers,
      fullyCovered: a.fullyCovered
    });
  }

  return out;
}



function calcSnapshotFromPivot(){
  // NOTE: Despite the name, we now prefer the Dashboard workbook "Data" sheet (state.summaryDataRows)
  // because it is the true source of the KPI numbers (already calculated in Excel).
  const monthNorms = getDashboardScopeMonths();
  if (!monthNorms.length || !state.summaryDataRows || !state.summaryDataRows.length) return null;

  const mset = new Set(monthNorms.map(String));

  const selCountry = new Set(Array.from(state.selected.country || []).map(normDimVal));
  const selTeam    = new Set(Array.from(state.selected.team || []).map(normDimVal));
  const selRep     = new Set(Array.from(state.selected.rep || []).map(normDimVal));

  function matchesLoose(val, normSet){
    if (!normSet || !normSet.size) return true;
    return normSet.has(normDimVal(val));
  }

  const sums = {
    targetWD:0, nonReported:0,
    visits:0, visitDays:0,
    targetVisits:0, targetVisitsDone:0,
    targetCustomers:0, visitedCustomers:0, fullyCovered:0,
    coached:0, targetCoached:0
  };

  const arrAvgDaily = [];
  const arrDailyTarget = [];

  let rowCount = 0;

  for (const r of state.summaryDataRows){
    if (!mset.has(String(r.monthNorm))) continue;
    if (!matchesLoose(r.country, selCountry)) continue;
    if (!matchesLoose(r.team, selTeam)) continue;
    if (!matchesLoose(r.rep, selRep)) continue;

    rowCount++;

    sums.targetWD += toNumLoose(r.targetWD);
    sums.nonReported += toNumLoose(r.nonReported);

    sums.visits += toNumLoose(r.grandTotal);
    sums.visitDays += toNumLoose(r.visitDays);

    sums.targetVisits += toNumLoose(r.targetVisits);
    sums.targetVisitsDone += toNumLoose(r.targetVisitsDone);

    sums.targetCustomers += toNumLoose(r.targetCustomers);
    sums.visitedCustomers += toNumLoose(r.visitedCustomers);
    sums.fullyCovered += toNumLoose(r.fullyCovered);

    sums.coached += toNumLoose(r.coached);
    sums.targetCoached += toNumLoose(r.targetCoached);

    const ad = toNumLoose(r.avgDaily);
    const dt = toNumLoose(r.dailyTarget);
    if (isFinite(ad) && ad >= 0) arrAvgDaily.push(ad);
    if (isFinite(dt) && dt > 0) arrDailyTarget.push(dt);
  }

  if (!rowCount) return null;

  const reportedDays = sums.targetWD ? ((sums.targetWD - sums.nonReported) / sums.targetWD) : 0;
  const avgDailyWeighted = sums.visitDays ? (sums.visits / sums.visitDays) : 0;

  // IMPORTANT: Daily Visit Target Achievement MUST match the Excel KPI logic:
  // ratio of averages (Avg Daily Visit Per Visit Days ÷ Daily Visit Target), not weighted by visit days.
  const mean = (a)=> a.length ? (a.reduce((x,y)=>x+y,0)/a.length) : 0;
  const avgDailyMean = mean(arrAvgDaily);
  const dailyTargetMean = mean(arrDailyTarget);
  const dailyTarget = dailyTargetMean ? (avgDailyMean / dailyTargetMean) : 0;

  const targetVisits = sums.targetVisits ? (sums.targetVisitsDone / sums.targetVisits) : 0;
  const coverage = sums.targetCustomers ? (sums.visitedCustomers / sums.targetCustomers) : 0;
  const properCoverage = sums.targetCustomers ? (sums.fullyCovered / sums.targetCustomers) : 0;
  const coaching = sums.targetCoached ? (sums.coached / sums.targetCoached) : 0;

  const min0 = (x)=> (isFinite(x) ? Math.max(0, x) : 0);

  const totalKpi = (min0(reportedDays) + min0(dailyTarget) + min0(targetVisits) + min0(coverage) + min0(properCoverage) + min0(coaching)) / 6;

  return {
    metrics: {
      totalKpi,
      reportedDays,
      dailyVisitTarget: dailyTarget,
      dailyTarget,
      targetVisits,
      coverage,
      properCoverage,
      coaching,
      avgDaily: avgDailyWeighted
    },
    sums,
    monthNorms,
    rowCount,
    dailyTargetMean,
    avgDailyMean
  };
}



function getHeaderKpiOverrideFromPivot(){
  // Core KPI override: always read from the Dashboard workbook "Data" sheet
  // and aggregate only by the active filters (Month/Country/Team/Rep).
  if (!state.summaryDataRows || !state.summaryDataRows.length) return null;

  const snap = calcSnapshotFromPivot();
  if (!snap || !snap.sums || !snap.metrics) return null;

  const s = snap.sums;
  const m = snap.metrics;

  return {
    source: 'dashboard-data',

    // KPI metrics (raw ratios)
    totalKpi: m.totalKpi,
    reportedDays: m.reportedDays,
    dailyVisitTargetAchv: m.dailyTarget,
    targetVisitsAchv: m.targetVisits,
    coverage: m.coverage,
    properCoverage: m.properCoverage,
    coachingAchv: m.coaching,

    // Backward-compat field names used in older tiles
    achievementCapped: m.targetVisits,

    // Denominators (for UI subtitles)
    targetWD: s.targetWD || 0,
    nonReported: s.nonReported || 0,

    targetCustomers: s.targetCustomers || 0,
    visitedCustomers: s.visitedCustomers || 0,
    fullyCoveredCustomers: s.fullyCovered || 0,

    targetVisits: s.targetVisits || 0,
    cappedVisits: s.targetVisitsDone || 0, // in Dashboard sheet this is already "Target Visits Done"

    coached: s.coached || 0,
    targetCoached: s.targetCoached || 0,

    // Avg daily visits (Grand Total ÷ Visit Days)
    avgDaily: m.avgDaily,

    // Plain means (used for daily target KPI logic transparency)
    dailyTargetAvg: snap.dailyTargetMean || 0,
    avgDailyMean: snap.avgDailyMean || 0
  };
}


function calcAvgDailyFromDashboard(_scopeRows){
  const snap = calcSnapshotFromPivot();
  if (snap?.metrics && isFinite(snap.metrics.avgDaily)) return snap.metrics.avgDaily;
  return null;
}


function computeSupervisorCoachingFromPivot(){
  // Prefer Dashboard workbook Data sheet (supervisor coaching totals already aligned with KPI logic)
  const monthNorms = getDashboardScopeMonths();
  if (!monthNorms.length || !state.summaryDataRows || !state.summaryDataRows.length) return [];

  const mset = new Set(monthNorms.map(String));
  const selCountry = new Set(Array.from(state.selected.country || []).map(normDimVal));
  const selTeam    = new Set(Array.from(state.selected.team || []).map(normDimVal));
  const selRep     = new Set(Array.from(state.selected.rep || []).map(normDimVal));

  function matchesLoose(val, normSet){
    if (!normSet || !normSet.size) return true;
    return normSet.has(normDimVal(val));
  }

  const bySup = new Map();
  for (const r of state.summaryDataRows){
    if (!mset.has(String(r.monthNorm))) continue;
    if (!matchesLoose(r.country, selCountry)) continue;
    if (!matchesLoose(r.team, selTeam)) continue;
    if (!matchesLoose(r.rep, selRep)) continue;

    const key = (r.supervisor || 'Unknown').trim() || 'Unknown';
    if (!bySup.has(key)) bySup.set(key, { supervisor: key, total: 0, target: 0 });
    const a = bySup.get(key);
    a.total += toNumLoose(r.coached);
    a.target += toNumLoose(r.targetCoached);
  }

  const out = Array.from(bySup.values()).map(x => ({
    supervisor: x.supervisor,
    total: x.total,
    target: x.target,
    ach: x.target ? (x.total / x.target) : 0
  }));

  out.sort((a,b)=> (b.ach - a.ach) || (b.target - a.target) || a.supervisor.localeCompare(b.supervisor));
  return out;
}


function renderSupervisorCoaching(_scopeRows){
  const table = document.getElementById('supCoachTable');
  const canvas = document.getElementById('chartSupervisorCoaching');
  if (!table || !canvas) return;

  const data = computeSupervisorCoachingFromPivot();

  const thead = table.querySelector('thead');
  const tbody = table.querySelector('tbody');
  thead.innerHTML = '<tr><th>Supervisor</th><th class="num">Total</th><th class="num">Target</th><th class="pct">Ach%</th></tr>';
  tbody.innerHTML = '';
  data.slice(0, 20).forEach(d=>{
    const tr = document.createElement('tr');
    tr.innerHTML = `
      <td class="dim">${safeText(d.supervisor, 36)}</td>
      <td class="num">${fmtInt(d.total)}</td>
      <td class="num">${fmtInt(d.target)}</td>
      <td class="pct">${fmtPct(d.ach)}</td>
    `;
    tbody.appendChild(tr);
  });

  const top = data.slice(0, 12);
  const labels = top.map(d => safeText(d.supervisor, 18));
  const vals = top.map(d => +(d.ach*100).toFixed(2));

  destroyChart(state.charts.supervisorCoaching);
  state.charts.supervisorCoaching = new Chart(canvas, {
    type: 'bar',
    data: { labels, datasets: [{ label:'Coaching Ach %', data: vals, backgroundColor: labels.map((_,i)=>THEME.palette[i % THEME.palette.length]), borderRadius: 10 }]},
    options: commonBarOptions(),
    plugins: [ChartDataLabels],
  });
}

function renderExecutiveSnapshot(scopeRows, kpis){
  const panel = document.getElementById('summaryPanel');
  const coachPanel = document.getElementById('coachPanel');
  if (!panel) return;

  if (!state.summary){
    panel.classList.add('hidden');
    if (coachPanel) coachPanel.classList.add('hidden');
    return;
  }
  if (coachPanel) coachPanel.classList.remove('hidden');


const snap = calcSnapshotFromPivot();

// If pivot is not available, fall back to totals (static)
const metaMonths = (snap?.monthNorms?.length ? snap.monthNorms.join(', ') : (state.summary.monthNorm || '—'));
const meta = `${state.summary.fileName} • Months: ${safeText(metaMonths, 28)}`;
setText('summaryMeta', meta);

panel.classList.remove('hidden');

const t = snap?.metrics ? snap.metrics : (state.summary.totals || null);

  if (!t){
    panel.classList.add('hidden');
    return;
  }

  // Snapshot gauges
  destroyChart(state.charts.snapTotalKpi);
  state.charts.snapTotalKpi = makeGaugeDoughnut(document.getElementById('chartSnapTotalKpi'), t.totalKpi, THEME.teal, `${Math.round(t.totalKpi*100)}%`);
  setText('snapTotalKpiSub', snap ? 'From Dashboard Data (filtered)' : 'From Dashboard Data');

  destroyChart(state.charts.snapReportedDays);
  state.charts.snapReportedDays = makeGaugeDoughnut(document.getElementById('chartSnapReportedDays'), t.reportedDays, THEME.navy, `${Math.round(t.reportedDays*100)}%`);
  setText('snapReportedDaysSub', snap ? 'From Dashboard Data (filtered)' : 'From Dashboard Data');

  destroyChart(state.charts.snapDailyVisitTarget);
  state.charts.snapDailyVisitTarget = makeGaugeDoughnut(document.getElementById('chartSnapDailyVisitTarget'), (t.dailyVisitTarget ?? t.dailyTarget ?? 0), THEME.teal2, `${Math.round((t.dailyVisitTarget ?? t.dailyTarget ?? 0)*100)}%`);
  setText('snapDailyVisitTargetSub', snap ? 'From Dashboard Data (filtered)' : 'From Dashboard Data');

  const _targetVisits = (t.targetVisits > 0 ? t.targetVisits : (kpis?.achievementCapped || 0));
  const _targetVisitsSub = snap ? (t.targetVisits > 0 ? 'From Dashboard Data (filtered)' : 'Fallback (CRM calc)') : 'From Dashboard Data';

  destroyChart(state.charts.snapTargetVisits);
  state.charts.snapTargetVisits = makeGaugeDoughnut(document.getElementById('chartSnapTargetVisits'), _targetVisits, THEME.teal, `${Math.round(_targetVisits*100)}%`);
  setText('snapTargetVisitsSub', _targetVisitsSub);

  destroyChart(state.charts.snapCoverage);
  state.charts.snapCoverage = makeGaugeDoughnut(document.getElementById('chartSnapCoverage'), t.coverage, THEME.navy, `${Math.round(t.coverage*100)}%`);
  setText('snapCoverageSub', snap ? 'From Dashboard Data (filtered)' : 'From Dashboard Data');

  destroyChart(state.charts.snapProperCoverage);
  state.charts.snapProperCoverage = makeGaugeDoughnut(document.getElementById('chartSnapProperCoverage'), t.properCoverage, THEME.teal2, `${Math.round(t.properCoverage*100)}%`);
  setText('snapProperCoverageSub', snap ? 'From Dashboard Data (filtered)' : 'From Dashboard Data');

  destroyChart(state.charts.snapCoaching);
  state.charts.snapCoaching = makeGaugeDoughnut(document.getElementById('chartSnapCoaching'), t.coaching, THEME.teal, `${Math.round(t.coaching*100)}%`);
  setText('snapCoachingSub', snap ? 'From Dashboard Data (filtered)' : 'From Dashboard Data');

  // Coaching "as-is" card (linked)
  const coachPct = t.coaching;
  destroyChart(state.charts.coachingAsIs);
  state.charts.coachingAsIs = makeGaugeDoughnut(document.getElementById('chartCoachingAsIs'), coachPct, THEME.teal2, `${Math.round(coachPct*100)}%`);
  setText('coachAsIsSub', snap ? 'As-is (pivot linked to filters)' : 'Fallback');

  // Avg daily from pivot (center is value, ring is scaled)
  const avg = snap?.metrics ? snap.metrics.avgDaily : (kpis?.avgDailyOverride ?? null);
  const avgRatio = avg != null ? clamp(avg/20, 0, 1) : 0;
  destroyChart(state.charts.avgDailyFromDash);
  state.charts.avgDailyFromDash = makeGaugeDoughnut(document.getElementById('chartAvgDailyFromDash'), avgRatio, THEME.navy, avg != null ? `${avg.toFixed(1)}` : '—');
  setText('avgDailySub', snap ? 'From pivot: ΣVisits ÷ ΣVisit Days' : 'Fallback');

  // Supervisor coaching (pivot)
  renderSupervisorCoaching(scopeRows);
}

async function parseFiles(files){
    // Always return rows (array). Do NOT mutate state.rawRows here.
    const homePill = document.getElementById('homeStatusPill');
    const setPill = (t)=>{ if(homePill) homePill.textContent = t; };

    state.detected = { sheetsParsed: 0, columns: [], warnings: [] };
    state.summary = null;
    state.summaryDataRows = [];

    // Fallback (no Worker)
    if (!window.Worker){
      const allRows = [];
      const seenCols = new Set();
      let totalSheets = 0;
      for (const file of files){
        const buf = await window.readFileAsArrayBuffer(file);

        // Detect and extract "CRM Dashboard" workbook
        let isDash = false;
        try{
          const wbNames = XLSX.read(buf, { type:'array', bookSheets:true });
          const names = wbNames.SheetNames || [];
          isDash = names.some(n=>String(n??'').replace(/\u00A0/g,' ').trim().toLowerCase()==='total dad') && names.some(n=>String(n??'').replace(/\u00A0/g,' ').trim().toLowerCase()==='data');
        }catch(_){ isDash = false; }

        if (isDash && !state.summary){
          state.summary = parseDashboardWorkbook(buf, file.name);
          state.summaryDataRows = state.summary?.dataRows || [];
          continue;
        }

        const wb = XLSX.read(buf, { type:'array' });
        for (const sheetName of wb.SheetNames){
          totalSheets += 1;
          const ws = wb.Sheets[sheetName];
          const { rows, colMap, usable } = sheetToRows(ws);
          if (usable && rows.length){
            Array.from(colMap.keys()).forEach(k => seenCols.add(k));
            allRows.push(...rows);
          }
          if (totalSheets % 2 === 0) await new Promise(r => setTimeout(r, 0));
        }
      }
      state.detected.sheetsParsed = totalSheets;
      state.detected.columns = Array.from(seenCols).sort();
      if (!allRows.length) state.detected.warnings.push('No usable CRM data detected in the uploaded files.');
      return allRows;
    }

    // Worker path
    setPill('Processing…');
    const payload = [];
    const transfer = [];

    // Detect and extract "CRM Dashboard" workbook (it has sheets like Total DAD + Data)
    for (const file of files){
      const buf = await window.readFileAsArrayBuffer(file);

      let isDash = false;
      try{
        const wbNames = XLSX.read(buf, { type:'array', bookSheets:true });
        const names = wbNames.SheetNames || [];
        isDash = names.some(n=>String(n??'').replace(/\u00A0/g,' ').trim().toLowerCase()==='total dad') && names.some(n=>String(n??'').replace(/\u00A0/g,' ').trim().toLowerCase()==='data');
      }catch(_){ isDash = false; }

      if (isDash && !state.summary){
        state.summary = parseDashboardWorkbook(buf, file.name);
        state.summaryDataRows = state.summary?.dataRows || [];
        await new Promise(r => requestAnimationFrame(() => r()));
        continue;
      }

      payload.push({ name: file.name, buf });
      transfer.push(buf);
      await new Promise(r => requestAnimationFrame(() => r()));
    }

    const worker = createParserWorker();

    // Send payload to worker (CRITICAL)
    worker.postMessage({ files: payload }, transfer);


    const msg = await new Promise((resolve, reject) => {
      const timeout = setTimeout(() => {
        try{ worker.terminate(); }catch(_){}
        reject(new Error('Parsing timeout'));
      }, 10 * 60 * 1000);

      worker.onmessage = (ev) => {
        const data = ev.data || {};
        if (data.type === 'error'){
          clearTimeout(timeout);
          try{ worker.terminate(); }catch(_){ }
          reject(new Error(data.message || 'Worker error'));
        } else if (data.type === 'progress'){
          setPill(`Processing… (${data.sheetsDone} sheets)`);
        } else if (data.type === 'result'){
          clearTimeout(timeout);
          try{ worker.terminate(); }catch(_){}
          resolve(data);
        }
      };
      worker.onerror = (err) => {
        clearTimeout(timeout);
        try{ worker.terminate(); }catch(_){}
        reject(err);
      };
    });

    state.detected = msg.detected || state.detected;
    setPill('Ready');
    return msg.rows || [];
  }



function bindHome(){
    const fileInput = $('#fileInput');
    const dropZone = $('#dropZone');
    const btnAddMore = $('#btnAddMore');
    const btnClear = $('#btnClearFiles');
    const btnGen = $('#btnGenerate');
    const btnDemo = $('#btnDemo');

    let files = [];

    function pickFiles(newFiles){
      files = [...files, ...Array.from(newFiles || [])].filter(f => f && f.name && (/\.(xlsx|xlsm|xls)$/i).test(f.name));
      // de-dup by name+size
      const seen = new Set();
      files = files.filter(f => {
        const k = f.name + '|' + f.size;
        if (seen.has(k)) return false;
        seen.add(k);
        return true;
      });
      updateFileList(files);
      setStatus(files.length ? 'Files ready' : 'Ready');
    }

    dropZone.addEventListener('click', ()=> fileInput.click());
    btnAddMore.addEventListener('click', ()=> fileInput.click());

    fileInput.addEventListener('change', (e)=>{
      pickFiles(e.target.files);
      fileInput.value = '';
    });

    dropZone.addEventListener('dragover', (e)=>{ e.preventDefault(); dropZone.style.borderColor = 'rgba(1,166,142,.95)'; });
    dropZone.addEventListener('dragleave', ()=>{ dropZone.style.borderColor = ''; });
    dropZone.addEventListener('drop', (e)=>{
      e.preventDefault();
      dropZone.style.borderColor = '';
      pickFiles(e.dataTransfer.files);
    });

    btnClear.addEventListener('click', ()=>{
      files = [];
      updateFileList(files);
      setStatus('Ready');
    });

    $('#toggleIncludePharmacyHome').addEventListener('change', (e)=>{
      state.includePharmacy = !!e.target.checked;
      $('#toggleIncludePharmacyDash').checked = state.includePharmacy;
    });

    $('#toggleCumulativeHome').addEventListener('change', (e)=>{
      state.cumulative = !!e.target.checked;
      $('#toggleCumulativeDash').checked = state.cumulative;
    });

    btnDemo.addEventListener('click', ()=>{
      state.includePharmacy = $('#toggleIncludePharmacyHome').checked;
      state.cumulative = $('#toggleCumulativeHome').checked;
      loadDemo();
    });

    btnGen.addEventListener('click', async ()=>{
      try{
        btnGen.disabled = true;
        btnGen.classList.add('is-busy');

        setStatus('Processing…');
        state.includePharmacy = $('#toggleIncludePharmacyHome').checked;
        state.cumulative = $('#toggleCumulativeHome').checked;

        if (!files.length){
          setStatus('No files selected');
          btnGen.disabled = false;
          btnGen.classList.remove('is-busy');
          return;
        }
        const rows = await parseFiles(files);
        if (!rows.length){
          setStatus('No usable data');
          alert('No usable CRM data detected in the uploaded files. Please verify the sheet contains Country/Target/Actual columns.');
          btnGen.disabled = false;
          btnGen.classList.remove('is-busy');
          return;
        }
        state.rawRows = rows;
        state.aggRows = aggregateRows(rows);
        setStatus('Done');
        toast(`Parsed ${fmtInt(rows.length)} rows successfully`, 'ok');
        goDashboard();
        btnGen.disabled = false;
        btnGen.classList.remove('is-busy');
      }catch(err){
        console.error(err);
        setStatus('Error');
        btnGen.disabled = false;
        btnGen.classList.remove('is-busy');
        alert('Failed to process files. Please try again or use Demo Data.');
      }
    });

    // keyboard accessibility
    dropZone.addEventListener('keydown', (e)=>{
      if (e.key === 'Enter' || e.key === ' '){
        e.preventDefault();
        fileInput.click();
      }
    });
  }

  function bindDashboard(){
    $('#btnBack').addEventListener('click', ()=>{ show('upload'); });
    $('#btnPrint').addEventListener('click', ()=> window.print());

    // Export PPTX (editable)
    const btnPptx = $('#btnExportPptx');
    if (btnPptx && !btnPptx.dataset.bound){
      btnPptx.dataset.bound = '1';
      btnPptx.addEventListener('click', async ()=>{
        try{
          toast('Starting PowerPoint export…', 'info', 1200);
          await exportPptx();
        }catch(err){
          console.error(err);
          const msg = (err && (err.message || err.toString())) ? (err.message || err.toString()) : 'Unknown error';
          toast('Export failed: ' + msg, 'error', 4000);
          alert('Export to PowerPoint failed\n' + msg + '\n\nTip: Open DevTools Console for details.');
        }
      });
    }

    $('#workDays').addEventListener('input', (e)=>{
      state.workDays = Math.max(1, parseInt(e.target.value||'20',10));
      renderAll();
    });

    $('#toggleIncludePharmacyDash').addEventListener('change', (e)=>{
      state.includePharmacy = !!e.target.checked;
      $('#toggleIncludePharmacyHome').checked = state.includePharmacy;
      renderAll();
    });

    $('#toggleCumulativeDash').addEventListener('change', (e)=>{
      state.cumulative = !!e.target.checked;
      $('#toggleCumulativeHome').checked = state.cumulative;
      renderAll();
    });
  }


  function init(){
    // default settings
    state.includePharmacy = false;
    state.cumulative = false;
    state.workDays = parseInt($('#workDays')?.value || '20', 10) || 20;

    bindGlobalClose();
    bindHome();
    bindDashboard();
    bindTabs();
    bindPresentationUI();

    show('upload');
    setPage(UI.page);
  }

  // Boot
  console.log('DAD CRM build: v22');
  document.addEventListener('DOMContentLoaded', init);
  window.exportPptx = exportPptx;

})();

