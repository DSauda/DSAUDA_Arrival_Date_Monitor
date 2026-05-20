// ═══════════════════════════════════════════════
//  DATE HELPERS
// ═══════════════════════════════════════════════
const dateInput = document.getElementById('ref-date');

function todayStr() {
  const t = new Date();
  return `${t.getFullYear()}-${String(t.getMonth()+1).padStart(2,'0')}-${String(t.getDate()).padStart(2,'0')}`;
}
function getRefDate() {
  const v = dateInput.value;
  if (!v) { const t=new Date(); t.setHours(0,0,0,0); return t; }
  const [y,m,d] = v.split('-').map(Number);
  const dt = new Date(y,m-1,d); dt.setHours(0,0,0,0); return dt;
}
function fmtDateTime(dt) {
  const DAYS = ['Sun','Mon','Tue','Wed','Thu','Fri','Sat'];
  return `${DAYS[dt.getDay()]} ${String(dt.getDate()).padStart(2,'0')}.${String(dt.getMonth()+1).padStart(2,'0')} (${String(dt.getHours()).padStart(2,'0')}:${String(dt.getMinutes()).padStart(2,'0')})`;
}
function fmtDateLabel(dt) {
  const DAYS = ['Dom','Seg','Ter','Qua','Qui','Sex','Sáb'];
  return `${DAYS[dt.getDay()]} ${String(dt.getDate()).padStart(2,'0')}/${String(dt.getMonth()+1).padStart(2,'0')}/${dt.getFullYear()}`;
}

dateInput.value = todayStr();
document.getElementById('btn-today').addEventListener('click', () => { dateInput.value = todayStr(); });

// ═══════════════════════════════════════════════
//  TYPE TOGGLE
// ═══════════════════════════════════════════════
let checkType = 'eta';
let showEts = false; // extra ETS column alongside ETA/ETB

document.getElementById('btn-eta').addEventListener('click', () => setCheckType('eta'));
document.getElementById('btn-etb').addEventListener('click', () => setCheckType('etb'));
document.getElementById('btn-ets').addEventListener('click', () => setCheckType('ets'));

const etsChk = document.getElementById('ets-chk');
const etsWrap = document.getElementById('ets-toggle-wrap');
etsChk.addEventListener('change', () => {
  showEts = etsChk.checked;
  etsWrap.classList.toggle('active', showEts);
});

function setCheckType(t) {
  checkType = t;
  ['eta','etb','ets'].forEach(id => {
    const btn = document.getElementById('btn-' + id);
    btn.classList.remove('active','active-ets','active-etb');
  });
  if (t === 'ets') document.getElementById('btn-ets').classList.add('active-ets');
  else if (t === 'etb') document.getElementById('btn-etb').classList.add('active-etb');
  else document.getElementById('btn-' + t).classList.add('active');
  document.getElementById('btn-run').classList.toggle('mode-ets', t === 'ets');
  document.getElementById('btn-run').classList.toggle('mode-etb', t === 'etb');
  // Show +ETS toggle only for ETA or ETB modes
  etsWrap.style.display = (t === 'eta' || t === 'etb') ? 'flex' : 'none';
}

// ═══════════════════════════════════════════════
//  LABEL PATTERNS
// ═══════════════════════════════════════════════
const ETA_PAT     = [/live\s*eta/i, /eta\s*live/i, /arrival\s*eta/i, /^eta$/i];
const ETB_PAT     = [/live\s*etb/i, /etb\s*live/i, /^etb$/i, /berth/i];
const ETS_PAT     = [/live\s*ets/i, /ets\s*live/i, /^ets$/i, /departure/i, /sailing/i];
const CARGO_PAT   = [/cargo\s*(dl|deadline)/i, /dl\s*de\s*cargo/i, /deadline\s*de\s*cargo/i, /prazo\s*de\s*cargo/i, /^cargo\s*dl$/i, /^deadline$/i];
const DRAFT_PAT   = [/draft\s*(dl|deadline)/i, /dl\s*de\s*draft/i, /deadline\s*de\s*draft/i, /prazo\s*de\s*draft/i, /^draft\s*dl$/i];
const PRICING_PAT = [/pricing\s*calc/i, /pricing\s*calculation/i, /c[aá]lculo/i];

function matchPat(val, pats) {
  if (!val || typeof val !== 'string') return false;
  return pats.some(p => p.test(val.trim()));
}
function isVesselLabel(v) {
  if (!v) return false;
  return /^vessel$/i.test(String(v).trim());
}
function isVoyageLabel(v) {
  if (!v) return false;
  return /^voy/i.test(String(v).trim());
}

// ═══════════════════════════════════════════════
//  FILE LOADING
// ═══════════════════════════════════════════════
const workbooks = { am: null, eu: null, log: null, pos: null, ex: null };

function setupZone(inputId, zoneId, labelId, key) {
  const input = document.getElementById(inputId);
  const zone  = document.getElementById(zoneId);
  const label = document.getElementById(labelId);
  input.addEventListener('change', e => { if (e.target.files[0]) loadFile(e.target.files[0], key, zone, label); });
  zone.addEventListener('dragover',  e => { e.preventDefault(); zone.classList.add('drag-over'); });
  zone.addEventListener('dragleave', () => zone.classList.remove('drag-over'));
  zone.addEventListener('drop', e => {
    e.preventDefault(); zone.classList.remove('drag-over');
    if (e.dataTransfer.files[0]) loadFile(e.dataTransfer.files[0], key, zone, label);
  });
}
function loadFile(file, key, zone, label) {
  const r = new FileReader();
  r.onload = e => {
    try {
      workbooks[key] = XLSX.read(e.target.result, { type: 'array', cellDates: true });
      zone.classList.add('loaded');
      label.textContent = file.name;
      checkReady();
    } catch(err) { showError('Erro ao ler "' + file.name + '": ' + err.message); }
  };
  r.readAsArrayBuffer(file);
}
function checkReady() {
  document.getElementById('btn-run').disabled =
    !(workbooks.am || workbooks.eu || workbooks.log || workbooks.pos || workbooks.ex);
}
setupZone('file-am',  'zone-am',  'label-am',  'am');
setupZone('file-eu',  'zone-eu',  'label-eu',  'eu');
setupZone('file-log', 'zone-log', 'label-log', 'log');
setupZone('file-pos', 'zone-pos', 'label-pos', 'pos');
setupZone('file-ex',  'zone-ex',  'label-ex',  'ex');

// ═══════════════════════════════════════════════
//  DATE UTILS
// ═══════════════════════════════════════════════
const EXCEL_EPOCH = new Date(1899,11,30).getTime();
function excelNumToDate(n) { return new Date(EXCEL_EPOCH + n * 86400000); }
function isSameDay(val, ref) {
  if (!val) return false;
  let d = val instanceof Date ? new Date(val) : (typeof val==='number' ? excelNumToDate(val) : null);
  if (!d) return false;
  d.setHours(0,0,0,0);
  return d.getTime() === ref.getTime();
}
function toDateTime(val) {
  if (val instanceof Date) return new Date(val);
  if (typeof val === 'number') return excelNumToDate(val);
  return null;
}

// ═══════════════════════════════════════════════
//  BRAZILIAN PORTS (expanded)
// ═══════════════════════════════════════════════
const BR_PORTS = [
  'santos','paranagua','paranaguá','itapoa','itapoá','itapoã','suape',
  'rio grande','itaguai','itaguaí','imbituba','itajai','itajaí',
  'pecem','pecém','navegantes','manaus','vila do conde',
  'vitoria','vitória','salvador','rio de janeiro',
  'angra dos reis','sepetiba','niteroi','niterói','porto de santos','cais de santos',
  'porto alegre','sao francisco do sul','são francisco do sul',
  'antonina','sao luis','são luís','são luis',
  'fortaleza','natal','recife','maceio','maceió',
  'aracaju','aratu','mucuripe','cabedelo','ilheus','ilhéus','chibatao',
  'belem','belém','barcarena','santarém','santarem',
  'porto velho','itacoatiara',
  'multi-rio','multirio','btp','tcp','tecon',
  'tpf','tss','tnl','tiplam','termag','dc-1','clia','cpbs'
];
function normalizeStr(s) { return s.normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase(); }
const BR_PORTS_NORM = BR_PORTS.map(normalizeStr);
function isBrazilianPort(str) {
  if (!str || typeof str !== 'string') return false;
  const s = normalizeStr(str.trim());
  return BR_PORTS_NORM.some(p => {
    if (s === p) return true;
    if (p.length <= 4) return s === p;
    return s.includes(p);
  });
}

// ═══════════════════════════════════════════════
//  SHEET LAYOUT AUTO-DETECTION
// ═══════════════════════════════════════════════
function detectLayout(ws) {
  if (!ws['!ref']) return null;
  const range  = XLSX.utils.decode_range(ws['!ref']);
  const maxRow = range.e.r, maxCol = range.e.c;

  function cv(r,c) { const cel=ws[XLSX.utils.encode_cell({r,c})]; return cel?cel.v:null; }

  // Find all VESSEL rows
  const vesselRows = [];
  for (let r=0; r<=maxRow; r++) {
    for (let c=0; c<=Math.min(maxCol,5); c++) {
      const v = cv(r,c);
      if (v && isVesselLabel(v)) {
        vesselRows.push({ row: r, col: c });
        break;
      }
    }
  }
  if (vesselRows.length === 0) return null;

  // Use first VESSEL row to detect layout
  const firstVR = vesselRows[0];
  const vr = firstVR.row;
  const vc = firstVR.col; // column where "VESSEL" label is found

  // Find voyage row (the next non-empty row after vessel row with voyage-like content)
  let voyageRow = vr + 1;
  for (let r = vr+1; r <= Math.min(vr+3, maxRow); r++) {
    for (let c=0; c<=maxCol; c++) {
      const v = cv(r,c);
      if (v && (isVoyageLabel(v) || (typeof v==='string' && /voy/i.test(v)))) {
        voyageRow = r; break;
      }
    }
  }

  // Detect labelCol: scan a few rows below VESSEL row for a Live ETA / ETB / ETS label
  let labelCol = -1;
  for (let r=vr+1; r<=Math.min(vr+20, maxRow) && labelCol<0; r++) {
    for (let c=0; c<=maxCol; c++) {
      const v = cv(r,c);
      if (v && typeof v==='string') {
        const s = v.trim();
        if (matchPat(s,ETA_PAT) || matchPat(s,ETB_PAT) || matchPat(s,ETS_PAT) ||
            matchPat(s,CARGO_PAT) || matchPat(s,DRAFT_PAT)) {
          labelCol = c; break;
        }
      }
    }
  }
  if (labelCol < 0) return null;

  // POL column is typically labelCol - 1, but may be labelCol - 2 (if there's a merge/spacer)
  const polCol = labelCol > 0 ? labelCol - 1 : 0;

  // Find vessel columns: in the VESSEL row, scan cols > labelCol for non-empty strings
  const vesselCols = [];
  for (let c = labelCol+1; c <= maxCol; c++) {
    const v = cv(vr, c);
    if (v && typeof v==='string' && v.trim().length > 1 && !isVoyageLabel(v)) {
      vesselCols.push(c);
    }
  }

  // If no vessel cols found on the VESSEL row but vc > 0, it might be a single-vessel sheet
  let singleVessel = null;
  if (vesselCols.length === 0) {
    for (let c = vc+1; c <= maxCol; c++) {
      const v = cv(vr, c);
      if (v && typeof v==='string' && v.trim().length > 1) {
        singleVessel = { col: c, name: v.trim() };
        const voy = cv(voyageRow, c);
        singleVessel.voyage = voy ? String(voy).trim() : '';
        vesselCols.push(c);
        break;
      }
    }
  }

  return {
    vesselRows,
    voyageRow,
    labelCol,
    polCol,
    vesselCols,
    singleVessel,
    maxRow,
    maxCol
  };
}

// ═══════════════════════════════════════════════
//  CORE: processSheet (layout-aware)
// ═══════════════════════════════════════════════
function processSheet(ws, sheetName, refDate, targetType, fetchEts=false) {
  const results = [];
  if (!ws['!ref']) return results;
  const range  = XLSX.utils.decode_range(ws['!ref']);
  const maxRow = range.e.r, maxCol = range.e.c;

  function cv(r,c) { const cel=ws[XLSX.utils.encode_cell({r,c})]; return cel?cel.v:null; }
  function raw(r,c){ return ws[XLSX.utils.encode_cell({r,c})]||null; }

  const layout = detectLayout(ws);
  if (!layout) return results;

  const { vesselRows, labelCol, polCol } = layout;

  // Build sections from all VESSEL rows
  const sections = [];
  for (let si = 0; si < vesselRows.length; si++) {
    const vr  = vesselRows[si].row;
    let voyageRow = vr + 1;
    for (let r = vr+1; r <= Math.min(vr+3, maxRow); r++) {
      for (let c=0; c<=maxCol; c++) {
        const v = cv(r,c);
        if (v && typeof v==='string' && /voy/i.test(v)) { voyageRow = r; break; }
      }
    }
    const nextVR = si+1 < vesselRows.length ? vesselRows[si+1].row : maxRow+1;

    // Collect vessel columns for this section
    const vessels = {};
    for (let c = labelCol+1; c <= maxCol; c++) {
      const vn  = cv(vr, c);
      const voy = cv(voyageRow, c);
      if (vn && typeof vn==='string' && vn.trim().length > 1 && !isVoyageLabel(vn)) {
        vessels[c] = { vessel: vn.trim(), voyage: voy ? String(voy).trim() : '' };
      }
    }

    // If no vessels found to the right of labelCol (single-vessel sheets)
    if (Object.keys(vessels).length === 0) {
      const vesselLabelCol = vesselRows[si].col;
      for (let c = vesselLabelCol+1; c <= maxCol; c++) {
        const vn  = cv(vr, c);
        const voy = cv(voyageRow, c);
        if (vn && typeof vn==='string' && vn.trim().length > 1) {
          vessels[c] = { vessel: vn.trim(), voyage: voy ? String(voy).trim() : '' };
          break;
        }
      }
    }

    if (Object.keys(vessels).length > 0)
      sections.push({ vesselRow: vr, voyageRow, vesselCols: Object.keys(vessels).map(Number), vessels, nextVR });
  }

  if (sections.length === 0) return results;

  // Process each section
  for (const sec of sections) {
    const { vesselRow, nextVR, vessels } = sec;

    // Collect label rows in this section
    const etaRows=[], draftRows=[], cargoRows=[], etbRows=[], etsRows=[];
    for (let r = vesselRow+1; r < nextVR && r <= maxRow; r++) {
      const lbl = cv(r, labelCol);
      const lblStr = (lbl && typeof lbl==='string') ? lbl.trim() : '';
      if (matchPat(lblStr, ETA_PAT))   etaRows.push(r);
      if (matchPat(lblStr, DRAFT_PAT)) draftRows.push(r);
      if (matchPat(lblStr, CARGO_PAT)) cargoRows.push(r);
      if (matchPat(lblStr, ETB_PAT))   etbRows.push(r);
      if (matchPat(lblStr, ETS_PAT))   etsRows.push(r);
    }

    // Build target list
    const targets = [];
    if (targetType === 'eta') {
      for (const r of etaRows) targets.push({ targetRow: r, etaAnchorRow: r });
      if (etaRows.length === 0) {
        for (const r of draftRows) {
          if (r > vesselRow) targets.push({ targetRow: r-1, etaAnchorRow: r-1 });
        }
      }
    } else if (targetType === 'etb') {
      for (const r of etbRows) {
        let anchor = etaRows.filter(rr=>rr<r).pop() ?? -1;
        targets.push({ targetRow: r, etaAnchorRow: anchor });
      }
      if (etbRows.length === 0) {
        for (const r of cargoRows) {
          if (r+1 < nextVR && r+1 <= maxRow) {
            let anchor = etaRows.filter(rr=>rr<r).pop() ?? -1;
            targets.push({ targetRow: r+1, etaAnchorRow: anchor });
          }
        }
      }
    } else {
      for (const r of etsRows) {
        let anchor = etaRows.filter(rr=>rr<r).pop() ?? -1;
        targets.push({ targetRow: r, etaAnchorRow: anchor });
      }
      if (etsRows.length === 0) {
        for (const r of etbRows) {
          if (r+1 < nextVR && r+1 <= maxRow) {
            let anchor = etaRows.filter(rr=>rr<r).pop() ?? -1;
            targets.push({ targetRow: r+1, etaAnchorRow: anchor });
          }
        }
      }
    }

    // Process each target row
    for (const { targetRow, etaAnchorRow } of targets) {
      // PORT DETECTION
      let basePort = '';
      const vesselPortOverride = {};

      // Strategy A: polCol of the ETA anchor row
      if (etaAnchorRow >= 0) {
        const ca = cv(etaAnchorRow, polCol);
        if (ca && typeof ca==='string' && ca.trim().length > 1) basePort = ca.trim();
      }
      // Strategy A2: also try polCol-1 if polCol gives nothing
      if (!basePort && polCol > 0 && etaAnchorRow >= 0) {
        const ca = cv(etaAnchorRow, polCol - 1);
        if (ca && typeof ca==='string' && ca.trim().length > 1) basePort = ca.trim();
      }
      // Strategy B: walk back from target row for any polCol value
      if (!basePort) {
        for (let rr=targetRow; rr>=Math.max(vesselRow, targetRow-12); rr--) {
          for (const pc of [polCol, polCol > 0 ? polCol-1 : -1]) {
            if (pc < 0) continue;
            const ca = cv(rr, pc);
            if (ca && typeof ca==='string' && ca.trim().length > 1 &&
                !matchPat(ca.trim(), ETA_PAT) && !matchPat(ca.trim(), ETB_PAT) &&
                !matchPat(ca.trim(), ETS_PAT) && !matchPat(ca.trim(), CARGO_PAT) &&
                !matchPat(ca.trim(), DRAFT_PAT) && !isVesselLabel(ca)) {
              basePort = ca.trim(); break;
            }
          }
          if (basePort) break;
        }
      }

      // Strategy C: scan down for Pricing row → override basePort + per-vessel overrides
      let pricingRowFound = -1;
      for (let pr = targetRow+1; pr <= Math.min(targetRow+8, nextVR-1, maxRow); pr++) {
        const plbl = cv(pr, labelCol);
        const plblStr = (plbl && typeof plbl==='string') ? plbl.trim() : '';
        if (matchPat(plblStr, PRICING_PAT) || (!plblStr && etaAnchorRow>=0 && pr-etaAnchorRow===5)) {
          pricingRowFound = pr;
          const ca = cv(pr, polCol);
          if (ca && typeof ca==='string' && ca.trim().length > 1) basePort = ca.trim();
          for (const c of sec.vesselCols) {
            const pv = cv(pr, c);
            if (pv && typeof pv==='string' && pv.trim().length > 1 && isBrazilianPort(pv))
              vesselPortOverride[c] = pv.trim();
          }
          break;
        }
      }
      if (pricingRowFound >= 0) {
        for (let pr = pricingRowFound+1; pr <= Math.min(pricingRowFound+3, nextVR-1, maxRow); pr++) {
          for (const c of sec.vesselCols) {
            if (vesselPortOverride[c]) continue;
            const pv = cv(pr, c);
            if (pv && typeof pv==='string' && pv.trim().length > 1 && isBrazilianPort(pv))
              vesselPortOverride[c] = pv.trim();
          }
        }
      }

      // Check vessel columns
      for (const c of sec.vesselCols) {
        const vinfo = vessels[c];
        if (!vinfo) continue;
        const cel = raw(targetRow, c);
        if (!cel) continue;
        const val = cel.t==='d' ? cel.v : (cel.t==='n' ? cel.v : null);
        if (val === null) continue;
        if (isSameDay(val, refDate)) {
          const dt   = toDateTime(val);
          const port = vesselPortOverride[c] || basePort;

          // If requested, find corresponding Live ETS value for this vessel column
          let etsDt = null, etsTimeStr = '';
          if (fetchEts && etsRows.length > 0) {
            const etsRow = etsRows.find(r => r >= targetRow) ?? etsRows[etsRows.length - 1];
            const etsCel = raw(etsRow, c);
            if (etsCel) {
              const etsVal = etsCel.t==='d' ? etsCel.v : (etsCel.t==='n' ? etsCel.v : null);
              if (etsVal !== null) {
                etsDt = toDateTime(etsVal);
                etsTimeStr = etsDt ? fmtDateTime(etsDt) : '';
              }
            }
          }

          results.push({
            vessel: vinfo.vessel,
            voyage: vinfo.voyage,
            port,
            sheet: sheetName,
            dt,
            timeStr: dt ? fmtDateTime(dt) : '',
            etsDt,
            etsTimeStr
          });
        }
      }
    }
  }
  return results;
}

// ═══════════════════════════════════════════════
//  FILTER & RUN
// ═══════════════════════════════════════════════
function sheetMatchesFilter(name, terms) {
  if (!terms||terms.length===0) return true;
  const n = name.toLowerCase();
  return terms.some(t => n.includes(t.toLowerCase().trim()));
}

// Source tag labels per workbook key
const SOURCE_TAG = {
  am:  { label: 'AMERICAS',   cls: 'tag-am'  },
  eu:  { label: 'EUROPE',     cls: 'tag-eu'  },
  log: { label: 'SCHED LOG',  cls: 'tag-log' },
  pos: { label: 'DAILY POS',  cls: 'tag-pos' },
  ex:  { label: 'EXTRA',      cls: 'tag-ex'  }
};

document.getElementById('btn-run').addEventListener('click', () => {
  document.getElementById('error-area').innerHTML = '';
  const refDate     = getRefDate();
  const filterRaw   = document.getElementById('filter-string').value.trim();
  const filterTerms = filterRaw ? filterRaw.split(',').map(s=>s.trim()).filter(Boolean) : [];
  const allResults  = [];

  for (const [key, wb] of Object.entries(workbooks)) {
    if (!wb) continue;
    for (const sheetName of wb.SheetNames) {
      if (!sheetMatchesFilter(sheetName, filterTerms)) continue;
      try {
        const rows = processSheet(wb.Sheets[sheetName], sheetName, refDate, checkType, showEts && (checkType==='eta'||checkType==='etb'));
        rows.forEach(r => { r.sourceKey = key; });
        allResults.push(...rows);
      } catch(e) { console.warn('Erro na aba', sheetName, e); }
    }
  }

  allResults.sort((a,b) => (a.dt||0)-(b.dt||0));
  renderResults(allResults, refDate, filterTerms);
});

// ═══════════════════════════════════════════════
//  RENDER
// ═══════════════════════════════════════════════
function renderResults(results, refDate, filterTerms) {
  const body      = document.getElementById('results-body');
  const resultsEl = document.getElementById('results');
  const typeLabel = checkType==='eta' ? 'LIVE ETA'
                  : checkType==='etb' ? 'LIVE ETB'
                  : 'LIVE ETS';
  const withEts = showEts && (checkType==='eta' || checkType==='etb');

  const hlEl = document.getElementById('results-hl');
  hlEl.textContent = `${typeLabel} — ${fmtDateLabel(refDate)}`;
  if (withEts) {
    const badge = document.createElement('span');
    badge.className = 'ets-badge';
    badge.textContent = '+ ETS';
    hlEl.appendChild(badge);
  }

  document.getElementById('results-sub').textContent  = filterTerms.length
    ? `Filtro: "${filterTerms.join(', ')}"`
    : 'Todas as abas analisadas';

  const pill = document.getElementById('count-pill');
  pill.textContent = `${results.length} navio${results.length!==1?'s':''}`;
  pill.className   = 'count-pill' + (checkType==='ets' ? ' pill-ets' : checkType==='etb' ? ' pill-etb' : '');

  resultsEl.style.display = 'block';

  if (results.length === 0) {
    body.innerHTML = `<div class="no-results"><span>🔍</span>Nenhum navio com ${typeLabel} para esta data.</div>`;
    window._lastResults = []; return;
  }

  // Group by sheet
  const groups = {};
  for (const r of results) {
    const key = r.sheet + '__' + r.sourceKey;
    if (!groups[key]) groups[key] = { sheet: r.sheet, sourceKey: r.sourceKey, items: [] };
    groups[key].items.push(r);
  }

  body.innerHTML = '';
  let delay = 0;
  for (const { sheet, sourceKey, items } of Object.values(groups)) {
    const src  = SOURCE_TAG[sourceKey] || { label: sourceKey.toUpperCase(), cls: 'tag-ex' };
    const grp  = document.createElement('div');
    grp.className = 'service-group';
    grp.innerHTML = `<div class="service-header">
      <span class="service-name">${sheet}</span>
      <span class="source-tag ${src.cls}">${src.label}</span>
      <div class="service-hr"></div>
      <span class="service-count">${items.length} navio${items.length!==1?'s':''}</span>
    </div>`;

    for (const item of items) {
      const row = document.createElement('div');
      row.className = 'result-row';
      row.style.animationDelay = `${delay}ms`;
      delay += 45;
      const mainLabel = checkType==='etb' ? 'ETB' : 'ETA';
      const timeClass = checkType==='ets' ? 'result-time time-ets' : checkType==='etb' ? 'result-time time-etb' : 'result-time';

      let timesHtml = '';
      if (withEts) {
        timesHtml = `<div class="result-times">
          <div class="result-time-cell">
            <span class="time-label">${mainLabel}</span>
            <span class="${timeClass}">${item.timeStr}</span>
          </div>
          <div class="ets-divider"></div>
          <div class="result-time-cell">
            <span class="time-label">ETS</span>
            <span class="result-time time-ets">${item.etsTimeStr || '—'}</span>
          </div>
        </div>`;
      } else {
        timesHtml = `<div class="${timeClass}">${item.timeStr}</div>`;
      }

      row.innerHTML = `
        <div class="result-main">
          ${item.vessel}<span class="voyage"> ${item.voyage}</span><span class="port"> ${item.port||'—'}</span>
        </div>
        ${timesHtml}`;
      grp.appendChild(row);
    }
    body.appendChild(grp);
  }
  window._lastResults = results;
}

// ═══════════════════════════════════════════════
//  COPY
// ═══════════════════════════════════════════════
document.getElementById('copy-btn').addEventListener('click', () => {
  if (!window._lastResults||!window._lastResults.length) return;
  const withEts = showEts && (checkType==='eta' || checkType==='etb');
  const lines = window._lastResults.map(r => withEts && r.etsTimeStr ? `${r.vessel} ${r.voyage} ${r.port}\t${r.timeStr}\t${r.etsTimeStr}` : `${r.vessel} ${r.voyage} ${r.port}\t${r.timeStr}`);
  navigator.clipboard.writeText(lines.join('\n')).then(() => {
    const btn = document.getElementById('copy-btn');
    btn.textContent = '✓ Copiado!';
    setTimeout(() => { btn.textContent = '⎘ Copiar'; }, 2000);
  });
});

function showError(msg) {
  document.getElementById('error-area').innerHTML = `<div class="error-msg">⚠ ${msg}</div>`;
}
