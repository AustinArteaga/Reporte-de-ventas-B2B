const HOUR_BUCKETS = [
  {min:6,  max:7,  label:'06:00 - 07:00'},
  {min:7,  max:8,  label:'07:00 - 08:00'},
  {min:8,  max:9,  label:'08:00 - 09:00'},
  {min:9,  max:10, label:'09:00 - 10:00'},
  {min:10, max:11, label:'10:00 - 11:00'},
  {min:11, max:12, label:'11:00 - 12:00'},
  {min:12, max:13, label:'12:00 - 13:00 (1pm)'},
  {min:13, max:14, label:'13:00 - 14:00 (1-2pm)'},
  {min:14, max:15, label:'14:00 - 15:00 (2-3pm)'},
  {min:15, max:16, label:'15:00 - 16:00 (3-4pm)'},
  {min:16, max:17, label:'16:00 - 17:00 (4-5pm)'},
  {min:17, max:18, label:'17:00 - 18:00 (5-6pm)'},
];
function hourBucketLabel(h){
  const b = HOUR_BUCKETS.find(b => h >= b.min && h < b.max);
  return b ? b.label : 'Fuera de horario';
}

const MESES = ['Enero','Febrero','Marzo','Abril','Mayo','Junio','Julio','Agosto','Septiembre','Octubre','Noviembre','Diciembre'];

let RAW = [];   // full parsed rows
let COLMAP = {}; // resolved column names

const fileInput = document.getElementById('fileInput');
const fileName = document.getElementById('fileName');
const emptyState = document.getElementById('emptyState');
const dashboard = document.getElementById('dashboard');

fileInput.addEventListener('change', (e) => {
  const file = e.target.files[0];
  if (!file) return;
  fileName.textContent = file.name;
  const reader = new FileReader();
  reader.onload = (evt) => {
    const data = new Uint8Array(evt.target.result);
    const wb = XLSX.read(data, {type: 'array', cellDates: true});
    const sheet = wb.Sheets[wb.SheetNames[0]];
    const json = XLSX.utils.sheet_to_json(sheet, {defval: null});
    processData(json);
  };
  reader.readAsArrayBuffer(file);
});

function findCol(row, candidates){
  const keys = Object.keys(row);
  for (const c of candidates){
    const hit = keys.find(k => k.trim().toLowerCase() === c.toLowerCase());
    if (hit) return hit;
  }
  // fallback: partial match
  for (const c of candidates){
    const hit = keys.find(k => k.trim().toLowerCase().includes(c.toLowerCase()));
    if (hit) return hit;
  }
  return null;
}

function processData(json){
  if (!json.length){ alert('El archivo no tiene filas de datos.'); return; }
  const sample = json[0];
  COLMAP = {
    referencia: findCol(sample, ['Referencia del pedido']),
    fecha: findCol(sample, ['Fecha del Pedido']),
    cliente: findCol(sample, ['Cliente']),
    vendedor: findCol(sample, ['Vendedor']),
    division: findCol(sample, ['División Comercial', 'Division Comercial']),
    sitio: findCol(sample, ['Sitio web']),
    total: findCol(sample, ['Total']),
    facturacion: findCol(sample, ['Estado de facturación SAP', 'Estado de facturacion SAP']),
  };

  RAW = json.map(r => {
    let fecha = r[COLMAP.fecha];
    if (typeof fecha === 'string') fecha = new Date(fecha);
    if (typeof fecha === 'number') fecha = XLSX.SSF ? new Date(Math.round((fecha - 25569) * 86400 * 1000)) : null;
    const valid = fecha instanceof Date && !isNaN(fecha);
    return {
      referencia: r[COLMAP.referencia] ?? '',
      fecha: valid ? fecha : null,
      cliente: r[COLMAP.cliente] ?? '',
      vendedor: r[COLMAP.vendedor] ?? '',
      division: r[COLMAP.division] ?? '',
      sitio: r[COLMAP.sitio] ?? '',
      total: Number(r[COLMAP.total]) || 0,
      facturacion: r[COLMAP.facturacion] ?? '',
      hour: valid ? fecha.getHours() : null,
      day: valid ? fecha.getDate() : null,
      month: valid ? fecha.getMonth() : null,
      year: valid ? fecha.getFullYear() : null,
      hourLabel: valid ? hourBucketLabel(fecha.getHours()) : 'Sin hora',
    };
  });

  buildFilterOptions();
  attachFilterEvents();
  emptyState.style.display = 'none';
  dashboard.style.display = 'block';
  render();
}

let selectedHoras = new Set();
let selectedMeses = new Set();

function buildFilterOptions(){
  const vendedores = [...new Set(RAW.map(r => r.vendedor).filter(Boolean))].sort();
  const divisiones = [...new Set(RAW.map(r => r.division).filter(Boolean))].sort();
  const anios = [...new Set(RAW.map(r => r.year).filter(v => v !== null))].sort((a,b) => b-a);

  fillSelect('fVendedor', vendedores, 'Todos');
  fillSelect('fDivision', divisiones, 'Todas');
  fillSelect('fAnio', anios, 'Todos');

  selectedHoras = new Set();
  selectedMeses = new Set();
  buildMosaic('fHoraMosaic', HOUR_BUCKETS.map(b => b.label), selectedHoras, r => r.hourLabel);
  buildMosaic('fMesMosaic', MESES.map((m,i) => ({value: i, label: m})), selectedMeses, r => r.month, true);
}

function buildMosaic(containerId, values, selectedSet, counterFn, isObj){
  const wrap = document.getElementById(containerId);
  wrap.innerHTML = '';
  values.forEach(v => {
    const val = isObj ? v.value : v;
    const label = isObj ? v.label : v;
    const count = RAW.filter(r => counterFn(r) === val).length;
    const tile = document.createElement('div');
    tile.className = 'tile';
    tile.dataset.value = val;
    tile.innerHTML = `${label.replace(/\s*\(.*\)/,'')}<span class="tile-count">${count} pedidos</span>`;
    tile.addEventListener('click', () => {
      if (selectedSet.has(val)) selectedSet.delete(val);
      else selectedSet.add(val);
      tile.classList.toggle('active');
      render();
    });
    wrap.appendChild(tile);
  });
}

function fillSelect(id, values, allLabel, isObj){
  const sel = document.getElementById(id);
  sel.innerHTML = `<option value="">${allLabel}</option>`;
  values.forEach(v => {
    const opt = document.createElement('option');
    if (isObj){ opt.value = v.value; opt.textContent = v.label; }
    else { opt.value = v; opt.textContent = v; }
    sel.appendChild(opt);
  });
}

function attachFilterEvents(){
  ['fVendedor','fDivision','fDia','fAnio'].forEach(id => {
    document.getElementById(id).addEventListener('change', render);
  });
  document.getElementById('btnReset').addEventListener('click', () => {
    ['fVendedor','fDivision','fDia','fAnio'].forEach(id => document.getElementById(id).value = '');
    clearMosaic('fHoraMosaic', selectedHoras);
    clearMosaic('fMesMosaic', selectedMeses);
    render();
  });
  document.getElementById('clearHora').addEventListener('click', () => {
    clearMosaic('fHoraMosaic', selectedHoras);
    render();
  });
  document.getElementById('clearMes').addEventListener('click', () => {
    clearMosaic('fMesMosaic', selectedMeses);
    render();
  });
}

function clearMosaic(containerId, selectedSet){
  selectedSet.clear();
  document.querySelectorAll(`#${containerId} .tile`).forEach(t => t.classList.remove('active'));
}

function getFiltered(){
  const vendedor = document.getElementById('fVendedor').value;
  const division = document.getElementById('fDivision').value;
  const dia = document.getElementById('fDia').value; // yyyy-mm-dd
  const anio = document.getElementById('fAnio').value;

  let diaFilter = null;
  if (dia){
    const [y,m,d] = dia.split('-').map(Number);
    diaFilter = {y, m: m-1, d};
  }

  return RAW.filter(r => {
    if (vendedor && r.vendedor !== vendedor) return false;
    if (division && r.division !== division) return false;
    if (selectedHoras.size && !selectedHoras.has(r.hourLabel)) return false;
    if (selectedMeses.size && !selectedMeses.has(r.month)) return false;
    if (anio && r.year !== Number(anio)) return false;
    if (diaFilter && !(r.year === diaFilter.y && r.month === diaFilter.m && r.day === diaFilter.d)) return false;
    return true;
  });
}

function fmtMoney(n){
  return '$' + n.toLocaleString('es-EC', {minimumFractionDigits: 2, maximumFractionDigits: 2});
}
function fmtDate(d){
  if (!d) return '—';
  const pad = n => String(n).padStart(2,'0');
  return `${pad(d.getDate())}/${pad(d.getMonth()+1)}/${d.getFullYear()} ${pad(d.getHours())}:${pad(d.getMinutes())}`;
}

function render(){
  const filtered = getFiltered();
  const total = filtered.length;
  const sumTotal = filtered.reduce((a,r) => a + r.total, 0);
  const ticket = total ? sumTotal / total : 0;

  document.getElementById('kpiPedidos').textContent = total.toLocaleString('es-EC');
  document.getElementById('kpiPedidosSub').textContent = `de ${RAW.length.toLocaleString('es-EC')} totales`;
  document.getElementById('kpiTotal').textContent = fmtMoney(sumTotal);
  document.getElementById('kpiTicket').textContent = fmtMoney(ticket);

  renderHourBars(filtered);
  renderVendorBars(filtered);
  renderTable(filtered);
}

function renderHourBars(filtered){
  const counts = {};
  HOUR_BUCKETS.forEach(b => counts[b.label] = 0);
  filtered.forEach(r => {
    if (counts[r.hourLabel] === undefined) counts[r.hourLabel] = 0;
    counts[r.hourLabel]++;
  });
  const max = Math.max(1, ...Object.values(counts));
  const wrap = document.getElementById('horaBars');
  wrap.innerHTML = '';
  HOUR_BUCKETS.forEach(b => {
    const v = counts[b.label] || 0;
    const row = document.createElement('div');
    row.className = 'bar-row';
    row.innerHTML = `<span class="lbl">${b.label.replace(/\s*\(.*\)/,'')}</span>
      <span class="bar-track"><span class="bar-fill" style="width:${(v/max*100)}%"></span></span>
      <span class="val">${v}</span>`;
    wrap.appendChild(row);
  });
  document.getElementById('horaCount').textContent = filtered.length + ' pedidos';
}

function renderVendorBars(filtered){
  const counts = {};
  filtered.forEach(r => {
    const key = r.vendedor || 'Sin vendedor';
    counts[key] = (counts[key]||0) + 1;
  });
  const entries = Object.entries(counts).sort((a,b) => b[1]-a[1]).slice(0,8);
  const max = Math.max(1, ...entries.map(e => e[1]));
  const wrap = document.getElementById('vendBars');
  wrap.innerHTML = '';
  entries.forEach(([name, v]) => {
    const row = document.createElement('div');
    row.className = 'bar-row';
    row.innerHTML = `<span class="lbl" title="${name}">${name.length>16? name.slice(0,15)+'…': name}</span>
      <span class="bar-track"><span class="bar-fill" style="width:${(v/max*100)}%"></span></span>
      <span class="val">${v}</span>`;
    wrap.appendChild(row);
  });
  document.getElementById('vendCount').textContent = entries.length + ' vendedores';
}

function renderTable(filtered){
  const body = document.getElementById('tblBody');
  body.innerHTML = '';
  const rows = filtered.slice(0, 500);
  rows.forEach(r => {
    const tr = document.createElement('tr');
    tr.innerHTML = `
      <td>${r.referencia}</td>
      <td>${fmtDate(r.fecha)}</td>
      <td>${r.hourLabel}</td>
      <td>${r.cliente}</td>
      <td>${r.vendedor}</td>
      <td>${r.division}</td>
      <td>${r.sitio}</td>
      <td>${fmtMoney(r.total)}</td>
    `;
    body.appendChild(tr);
  });
  document.getElementById('tblCount').textContent = `${filtered.length} pedidos (mostrando ${rows.length})`;
}
