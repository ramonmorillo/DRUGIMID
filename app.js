'use strict';

const DB_NAME = 'DrugIMID_DB';
const STORE = 'episodes';
const PSEUDO_KEY_NAME = 'DrugIMID_pseudonymization_key';
const TEMPLATE_COLUMNS = [
  'Fecha registro', 'Código local paciente', 'Enfermedad inmunomediada', 'Tratamiento previo',
  'Fecha inicio tratamiento previo', 'Tratamiento nuevo', 'Fecha cambio/suspensión/fin',
  'Tipo evento', 'Motivo', 'Observaciones'
];
const DISEASES = ['Artritis reumatoide', 'Espondiloartritis', 'Artritis psoriásica', 'Psoriasis', 'Enfermedad inflamatoria intestinal', 'Dermatitis atópica', 'Hidradenitis supurativa', 'Otra'];
const EVENT_TYPES = ['Continúa tratamiento', 'Cambio a otro tratamiento', 'Suspensión definitiva', 'Pérdida de seguimiento', 'Fin de seguimiento administrativo'];
const REASONS = ['Falta de eficacia primaria', 'Pérdida de respuesta secundaria', 'Efecto adverso', 'Remisión/control clínico', 'Preferencia del paciente', 'Problema de adherencia', 'Interacción/contraindicación', 'Embarazo/planificación gestacional', 'Problema logístico/acceso', 'Decisión clínica/optimización', 'Otro'];
const EXPORT_FIELDS = ['id', 'patient_id', 'recordDate', 'year', 'month', 'quarter', 'disease', 'previousTreatment', 'previousStartDate', 'newTreatment', 'eventDate', 'eventType', 'reasonOriginal', 'reasonNormalized', 'transition', 'source', 'createdAt', 'durationDays', 'durationMonths', 'discontinuationEvent', 'censored', 'persistence3m', 'persistence6m', 'persistence12m', 'persistence24m', 'observations'];
const MS_PER_DAY = 86400000;
let db;
let cachedRecords = [];
let lastReportHtml = '';

function normalizeText(value) { return String(value || '').trim(); }
function isoDate(value) {
  if (!value) return '';
  if (value instanceof Date && !Number.isNaN(value.getTime())) return value.toISOString().slice(0, 10);
  if (typeof value === 'number' && window.XLSX) {
    const parsed = window.XLSX.SSF.parse_date_code(value);
    if (parsed) return `${parsed.y}-${String(parsed.m).padStart(2, '0')}-${String(parsed.d).padStart(2, '0')}`;
  }
  const date = new Date(value);
  return Number.isNaN(date.getTime()) ? '' : date.toISOString().slice(0, 10);
}
function daysBetween(start, end) { return Math.max(0, Math.round((new Date(end) - new Date(start)) / MS_PER_DAY)); }
function monthsFromDays(days) { return Math.round((days / 30.4375) * 10) / 10; }
function quarterOf(dateString) { return Math.floor((new Date(dateString).getUTCMonth()) / 3) + 1; }
function escapeHtml(value) { return String(value ?? '').replace(/[&<>'"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', "'": '&#39;', '"': '&quot;' }[c])); }
function setMessage(id, text, kind = 'ok') { const el = document.getElementById(id); el.textContent = text; el.className = `message ${kind}`; }

function openDb() {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open(DB_NAME, 1);
    request.onupgradeneeded = () => {
      const database = request.result;
      const store = database.createObjectStore(STORE, { keyPath: 'id' });
      store.createIndex('patient_id', 'patient_id');
      store.createIndex('eventDate', 'eventDate');
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
}
function tx(mode = 'readonly') { return db.transaction(STORE, mode).objectStore(STORE); }
function getAllRecords() {
  return new Promise((resolve, reject) => {
    const request = tx().getAll();
    request.onsuccess = () => resolve(request.result.sort((a, b) => (a.eventDate || '').localeCompare(b.eventDate || '')));
    request.onerror = () => reject(request.error);
  });
}
function saveRecords(records) {
  return new Promise((resolve, reject) => {
    const transaction = db.transaction(STORE, 'readwrite');
    records.forEach(record => transaction.objectStore(STORE).put(record));
    transaction.oncomplete = resolve;
    transaction.onerror = () => reject(transaction.error);
  });
}
function clearRecords() {
  return new Promise((resolve, reject) => {
    const request = tx('readwrite').clear();
    request.onsuccess = resolve;
    request.onerror = () => reject(request.error);
  });
}

function bytesToBase64(bytes) { return btoa(String.fromCharCode(...bytes)); }
async function getPseudoKey() {
  let raw = localStorage.getItem(PSEUDO_KEY_NAME);
  if (!raw) {
    const bytes = crypto.getRandomValues(new Uint8Array(32));
    raw = bytesToBase64(bytes);
    localStorage.setItem(PSEUDO_KEY_NAME, raw);
  }
  const keyBytes = Uint8Array.from(atob(raw), c => c.charCodeAt(0));
  return crypto.subtle.importKey('raw', keyBytes, { name: 'HMAC', hash: 'SHA-256' }, false, ['sign']);
}
async function pseudonymize(localCode) {
  const key = await getPseudoKey();
  const signature = await crypto.subtle.sign('HMAC', key, new TextEncoder().encode(normalizeText(localCode).toUpperCase()));
  const hex = Array.from(new Uint8Array(signature)).map(b => b.toString(16).padStart(2, '0')).join('');
  return `PID-${hex.slice(0, 16).toUpperCase()}`;
}

function deriveRecord(input, patientId, source = 'manual') {
  const recordDate = isoDate(input.recordDate || input['Fecha registro']);
  const startDate = isoDate(input.previousStartDate || input['Fecha inicio tratamiento previo']);
  const eventDate = isoDate(input.eventDate || input['Fecha cambio/suspensión/fin']);
  const eventType = normalizeText(input.eventType || input['Tipo evento']);
  const previousTreatment = normalizeText(input.previousTreatment || input['Tratamiento previo']);
  const newTreatment = normalizeText(input.newTreatment || input['Tratamiento nuevo']);
  const reasonOriginal = normalizeText(input.reason || input['Motivo']);
  const durationDays = startDate && eventDate ? daysBetween(startDate, eventDate) : null;
  const discontinuationEvent = ['Cambio a otro tratamiento', 'Suspensión definitiva'].includes(eventType);
  const censored = ['Continúa tratamiento', 'Fin de seguimiento administrativo', 'Pérdida de seguimiento'].includes(eventType) && !discontinuationEvent;
  const dateForCalendar = eventDate || recordDate || new Date().toISOString().slice(0, 10);
  const durationMonths = durationDays === null ? null : monthsFromDays(durationDays);
  return {
    id: input.id || crypto.randomUUID(), patient_id: patientId, recordDate, year: new Date(dateForCalendar).getUTCFullYear(),
    month: new Date(dateForCalendar).getUTCMonth() + 1, quarter: quarterOf(dateForCalendar), disease: normalizeText(input.disease || input['Enfermedad inmunomediada']),
    previousTreatment, previousStartDate: startDate, newTreatment, eventDate, eventType, reasonOriginal,
    reasonNormalized: REASONS.includes(reasonOriginal) ? reasonOriginal : 'Otro', transition: `${previousTreatment || 'Sin dato'} → ${newTreatment || 'Sin dato'}`,
    source, createdAt: input.createdAt || new Date().toISOString(), durationDays, durationMonths, discontinuationEvent, censored,
    persistence3m: durationDays === null ? null : durationDays >= 91, persistence6m: durationDays === null ? null : durationDays >= 183,
    persistence12m: durationDays === null ? null : durationDays >= 365, persistence24m: durationDays === null ? null : durationDays >= 730,
    observations: normalizeText(input.observations || input['Observaciones'])
  };
}
function validateInput(input) {
  const required = ['recordDate', 'localPatientCode', 'disease', 'previousTreatment', 'previousStartDate', 'newTreatment', 'eventDate', 'eventType', 'reason'];
  const missing = required.filter(field => !normalizeText(input[field]));
  if (missing.length) return `Faltan campos obligatorios: ${missing.join(', ')}`;
  if (!isoDate(input.previousStartDate) || !isoDate(input.eventDate) || !isoDate(input.recordDate)) return 'Revise las fechas: deben ser válidas.';
  if (new Date(input.eventDate) < new Date(input.previousStartDate)) return 'La fecha de fin/cambio no puede ser anterior al inicio del tratamiento previo.';
  return '';
}
function isDuplicate(record, existing) {
  return existing.some(item => item.patient_id === record.patient_id && item.previousTreatment === record.previousTreatment && item.previousStartDate === record.previousStartDate && item.eventDate === record.eventDate);
}

function countBy(records, field) {
  return records.reduce((acc, item) => { const key = item[field] || 'Sin dato'; acc[key] = (acc[key] || 0) + 1; return acc; }, {});
}
function topKey(counts) { return Object.entries(counts).sort((a, b) => b[1] - a[1])[0]?.[0] || 'Sin datos'; }
function median(values) {
  const nums = values.filter(v => Number.isFinite(v)).sort((a, b) => a - b);
  if (!nums.length) return null;
  const mid = Math.floor(nums.length / 2);
  return nums.length % 2 ? nums[mid] : Math.round(((nums[mid - 1] + nums[mid]) / 2) * 10) / 10;
}
function formatPercent(value) { return value === null ? 'Sin datos' : `${value}%`; }
function persistenceAt(records, days) {
  const eligible = records.filter(r => Number.isFinite(r.durationDays));
  if (!eligible.length) return null;
  const persistent = eligible.filter(r => r.durationDays >= days || (r.censored && r.durationDays < days)).length;
  return Math.round((persistent / eligible.length) * 1000) / 10;
}
function kmCurve(records) {
  const eligible = records.filter(r => Number.isFinite(r.durationDays)).sort((a, b) => a.durationDays - b.durationDays);
  let survival = 1;
  const points = [{ day: 0, survival: 1 }];
  [...new Set(eligible.map(r => r.durationDays))].forEach(day => {
    const atRisk = eligible.filter(r => r.durationDays >= day).length;
    const events = eligible.filter(r => r.durationDays === day && r.discontinuationEvent).length;
    if (atRisk > 0 && events > 0) {
      survival *= (1 - events / atRisk);
      points.push({ day, survival });
    }
  });
  return points;
}
function groupRecords(records, field) {
  return records.reduce((acc, record) => {
    const key = record[field] || 'Sin dato';
    if (!acc[key]) acc[key] = [];
    acc[key].push(record);
    return acc;
  }, {});
}
function groupedPersistence(records, field) {
  return Object.entries(groupRecords(records, field)).map(([name, group]) => ({ name, n: group.length, p12: persistenceAt(group, 365), median: median(group.map(r => r.durationDays)) })).sort((a, b) => b.n - a.n);
}

function table(headers, rows) {
  return `<div class="table-wrap"><table><thead><tr>${headers.map(h => `<th>${escapeHtml(h)}</th>`).join('')}</tr></thead><tbody>${rows.map(row => `<tr>${row.map(cell => `<td>${escapeHtml(cell)}</td>`).join('')}</tr>`).join('') || `<tr><td colspan="${headers.length}">Sin datos</td></tr>`}</tbody></table></div>`;
}
function bars(counts) {
  const entries = Object.entries(counts).sort((a, b) => b[1] - a[1]).slice(0, 10);
  const max = Math.max(1, ...entries.map(([, value]) => value));
  return entries.map(([label, value]) => `<div class="bar"><span>${escapeHtml(label)}</span><div class="bar-track"><div class="bar-fill" style="width:${(value / max) * 100}%"></div></div><strong>${value}</strong></div>`).join('') || '<p>Sin datos</p>';
}
function renderKm(records) {
  const canvas = document.getElementById('kmCanvas');
  const ctx = canvas.getContext('2d');
  ctx.clearRect(0, 0, canvas.width, canvas.height);
  ctx.strokeStyle = '#dbe3ef'; ctx.lineWidth = 1;
  for (let i = 0; i <= 4; i++) { const y = 25 + i * 65; ctx.beginPath(); ctx.moveTo(50, y); ctx.lineTo(690, y); ctx.stroke(); }
  const points = kmCurve(records);
  const maxDay = Math.max(730, ...points.map(p => p.day));
  ctx.strokeStyle = '#2563eb'; ctx.lineWidth = 3; ctx.beginPath();
  points.forEach((p, index) => { const x = 50 + (p.day / maxDay) * 640; const y = 285 - p.survival * 260; if (index === 0) ctx.moveTo(x, y); else ctx.lineTo(x, y); });
  ctx.stroke(); ctx.fillStyle = '#172033'; ctx.font = '14px sans-serif'; ctx.fillText('Persistencia', 50, 18); ctx.fillText('Días', 650, 310);
  [0, 0.25, 0.5, 0.75, 1].forEach(v => ctx.fillText(`${Math.round(v * 100)}%`, 8, 288 - v * 260));
}
async function refresh() {
  cachedRecords = await getAllRecords();
  renderDashboard(); renderRecordsTable();
}
function renderDashboard() {
  const patients = new Set(cachedRecords.map(r => r.patient_id));
  const changes = cachedRecords.filter(r => r.discontinuationEvent).length;
  const kpis = [
    ['Pacientes', patients.size], ['Episodios terapéuticos', cachedRecords.length], ['Cambios', changes],
    ['Tratamiento más frecuente', topKey(countBy(cachedRecords, 'previousTreatment'))], ['Patología más frecuente', topKey(countBy(cachedRecords, 'disease'))],
    ['Motivo discontinuación frecuente', topKey(countBy(cachedRecords.filter(r => r.discontinuationEvent), 'reasonNormalized'))],
    ['Mediana persistencia global', median(cachedRecords.map(r => r.durationDays)) === null ? 'Sin datos' : `${median(cachedRecords.map(r => r.durationDays))} días`],
    ['Persistencia 12 meses', formatPercent(persistenceAt(cachedRecords, 365))]
  ];
  document.getElementById('kpiGrid').innerHTML = kpis.map(([label, value]) => `<div class="kpi"><strong>${escapeHtml(value)}</strong><span>${escapeHtml(label)}</span></div>`).join('');
  document.getElementById('persistenceTable').innerHTML = table(['Intervalo', 'Persistencia global'], [['3 meses', formatPercent(persistenceAt(cachedRecords, 91))], ['6 meses', formatPercent(persistenceAt(cachedRecords, 183))], ['12 meses', formatPercent(persistenceAt(cachedRecords, 365))], ['24 meses', formatPercent(persistenceAt(cachedRecords, 730))]]);
  document.getElementById('treatmentPersistence').innerHTML = table(['Tratamiento', 'N', 'Persistencia 12m', 'Mediana días'], groupedPersistence(cachedRecords, 'previousTreatment').map(r => [r.name, r.n, formatPercent(r.p12), r.median ?? 'Sin datos']));
  document.getElementById('diseasePersistence').innerHTML = table(['Patología', 'N', 'Persistencia 12m', 'Mediana días'], groupedPersistence(cachedRecords, 'disease').map(r => [r.name, r.n, formatPercent(r.p12), r.median ?? 'Sin datos']));
  document.getElementById('reasonChart').innerHTML = bars(countBy(cachedRecords.filter(r => r.discontinuationEvent), 'reasonNormalized'));
  document.getElementById('transitionChart').innerHTML = bars(countBy(cachedRecords, 'transition'));
  document.getElementById('timeTrend').innerHTML = bars(countBy(cachedRecords.filter(r => r.discontinuationEvent), 'year'));
  renderKm(cachedRecords);
}
function renderRecordsTable() {
  const rows = cachedRecords.slice(-25).reverse().map(r => [r.patient_id, r.recordDate, r.disease, r.previousTreatment, r.newTreatment, r.eventType, r.durationDays ?? 'No analizable']);
  document.getElementById('recordsTable').innerHTML = table(['patient_id', 'Fecha', 'Patología', 'Tratamiento previo', 'Tratamiento nuevo', 'Evento', 'Duración días'], rows);
}

function exportRows() { return cachedRecords.map(record => Object.fromEntries(EXPORT_FIELDS.map(field => [field, record[field] ?? '']))); }
function download(filename, content, type) { const blob = new Blob([content], { type }); const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = filename; a.click(); URL.revokeObjectURL(a.href); }
function toCsv(rows) {
  const headers = Object.keys(rows[0] || Object.fromEntries(EXPORT_FIELDS.map(f => [f, ''])));
  return [headers.join(','), ...rows.map(row => headers.map(h => `"${String(row[h] ?? '').replace(/"/g, '""')}"`).join(','))].join('\n');
}
function exportXlsx(filename, rows) {
  if (!window.XLSX) { download(filename.replace(/\.xlsx$/, '.csv'), toCsv(rows), 'text/csv;charset=utf-8'); return; }
  const wb = XLSX.utils.book_new(); const ws = XLSX.utils.json_to_sheet(rows); XLSX.utils.book_append_sheet(wb, ws, 'DrugIMID'); XLSX.writeFile(wb, filename);
}
function parseCsv(text) {
  const [headerLine, ...lines] = text.trim().split(/\r?\n/); const headers = headerLine.split(',').map(h => h.replace(/^"|"$/g, ''));
  return lines.map(line => { const cells = line.match(/("([^"]|"")*"|[^,]+)/g) || []; return Object.fromEntries(headers.map((h, i) => [h, (cells[i] || '').replace(/^"|"$/g, '').replace(/""/g, '"')])) });
}
async function fileToRows(file) {
  if (file.name.endsWith('.json')) return JSON.parse(await file.text());
  if (file.name.endsWith('.csv')) return parseCsv(await file.text());
  if (!window.XLSX) throw new Error('La librería XLSX no está disponible para leer Excel. Use CSV o JSON.');
  const data = await file.arrayBuffer(); const wb = XLSX.read(data); return XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: '' });
}
async function importRows(rows) {
  const missingColumns = TEMPLATE_COLUMNS.filter(column => !(column in (rows[0] || {})));
  if (missingColumns.length) throw new Error(`Faltan columnas obligatorias: ${missingColumns.join(', ')}`);
  const existing = await getAllRecords(); const accepted = []; const rejected = [];
  for (const [index, row] of rows.entries()) {
    const startDate = isoDate(row['Fecha inicio tratamiento previo']); const eventDate = isoDate(row['Fecha cambio/suspensión/fin']);
    if (!row['Código local paciente'] || !startDate || !eventDate) { rejected.push(`Fila ${index + 2}: paciente o fechas inválidas`); continue; }
    const patientId = await pseudonymize(row['Código local paciente']);
    const record = deriveRecord(row, patientId, 'import');
    if (isDuplicate(record, [...existing, ...accepted])) { rejected.push(`Fila ${index + 2}: duplicado`); continue; }
    accepted.push(record);
  }
  await saveRecords(accepted); return { accepted: accepted.length, rejected };
}

function renderPatient(patientId) {
  const records = cachedRecords.filter(r => r.patient_id === patientId).sort((a, b) => (a.previousStartDate || '').localeCompare(b.previousStartDate || ''));
  if (!records.length) { document.getElementById('patientResult').innerHTML = '<p class="message error">No se encontraron episodios para ese patient_id.</p>'; return; }
  const current = records.at(-1).newTreatment;
  const timeline = `<div class="timeline">${records.map(r => `<div class="timeline-item"><strong>${escapeHtml(r.previousTreatment)}</strong><br>${escapeHtml(r.previousStartDate)} → ${escapeHtml(r.eventDate)}<br>${escapeHtml(r.durationDays ?? 'No analizable')} días</div>`).join('')}</div>`;
  const rows = records.map(r => [r.previousStartDate, r.eventDate, r.previousTreatment, r.newTreatment, r.eventType, r.reasonNormalized, r.durationDays ?? 'No analizable']);
  document.getElementById('patientResult').innerHTML = `<article class="card"><h3>${escapeHtml(patientId)}</h3><p><strong>Tratamiento actual:</strong> ${escapeHtml(current)}</p>${timeline}${table(['Inicio', 'Fin', 'Tratamiento', 'Nuevo/actual', 'Evento', 'Motivo', 'Duración'], rows)}</article>`;
}
function buildReport(records, title) {
  const patients = new Set(records.map(r => r.patient_id)).size;
  const changes = records.filter(r => r.discontinuationEvent).length;
  const p12 = persistenceAt(records, 365);
  const comment = records.length ? `La cohorte analizada incluye ${patients} pacientes y ${records.length} episodios. La persistencia global a 12 meses es ${formatPercent(p12)}, con ${changes} eventos de discontinuación.` : 'No hay registros suficientes para interpretar este periodo.';
  return `<article class="card"><h2>${escapeHtml(title)}</h2><p>${escapeHtml(comment)}</p><h3>Resumen</h3>${table(['Indicador','Valor'], [['Pacientes', patients], ['Episodios', records.length], ['Cambios', changes], ['Persistencia 12m', formatPercent(p12)]])}<h3>Persistencia por tratamiento</h3>${table(['Tratamiento','N','Persistencia 12m','Mediana días'], groupedPersistence(records, 'previousTreatment').map(r => [r.name, r.n, formatPercent(r.p12), r.median ?? 'Sin datos']))}<h3>Persistencia por patología</h3>${table(['Patología','N','Persistencia 12m','Mediana días'], groupedPersistence(records, 'disease').map(r => [r.name, r.n, formatPercent(r.p12), r.median ?? 'Sin datos']))}<h3>Motivos de discontinuación</h3>${bars(countBy(records.filter(r => r.discontinuationEvent), 'reasonNormalized'))}<h3>Principales transiciones</h3>${bars(countBy(records, 'transition'))}</article>`;
}

function bindUi() {
  document.querySelectorAll('.tab').forEach(button => button.addEventListener('click', () => { document.querySelectorAll('.tab,.panel').forEach(el => el.classList.remove('active')); button.classList.add('active'); document.getElementById(button.dataset.tab).classList.add('active'); if (button.dataset.tab === 'dashboard') renderDashboard(); }));
  document.querySelectorAll('select[name="disease"]').forEach(s => s.innerHTML = DISEASES.map(x => `<option>${x}</option>`).join(''));
  document.querySelector('select[name="eventType"]').innerHTML = EVENT_TYPES.map(x => `<option>${x}</option>`).join('');
  document.querySelector('select[name="reason"]').innerHTML = REASONS.map(x => `<option>${x}</option>`).join('');
  document.querySelector('input[name="recordDate"]').value = new Date().toISOString().slice(0, 10);
  document.getElementById('episodeForm').addEventListener('submit', async event => {
    event.preventDefault(); const data = Object.fromEntries(new FormData(event.target).entries()); const error = validateInput(data);
    if (error) { setMessage('formMessage', error, 'error'); return; }
    const patientId = await pseudonymize(data.localPatientCode); const record = deriveRecord(data, patientId, 'manual');
    if (isDuplicate(record, cachedRecords)) { setMessage('formMessage', 'Registro duplicado: patient_id + tratamiento + fecha inicio + fecha fin ya existe.', 'error'); return; }
    await saveRecords([record]); event.target.reset(); document.querySelector('input[name="recordDate"]').value = new Date().toISOString().slice(0, 10); setMessage('formMessage', `Registro guardado. patient_id: ${patientId}`); await refresh();
  });
  document.getElementById('downloadTemplate').addEventListener('click', () => exportXlsx('Plantilla_DrugIMID.xlsx', [Object.fromEntries(TEMPLATE_COLUMNS.map(c => [c, '']))]));
  document.getElementById('importButton').addEventListener('click', async () => { try { const file = document.getElementById('importFile').files[0]; if (!file) throw new Error('Seleccione un archivo.'); const result = await importRows(await fileToRows(file)); setMessage('importMessage', `Importados ${result.accepted} registros. ${result.rejected.length ? 'Rechazos: ' + result.rejected.join('; ') : ''}`); await refresh(); } catch (error) { setMessage('importMessage', error.message, 'error'); } });
  document.getElementById('exportJson').addEventListener('click', () => download('DrugIMID_export.json', JSON.stringify(exportRows(), null, 2), 'application/json'));
  document.getElementById('exportCsv').addEventListener('click', () => download('DrugIMID_export.csv', toCsv(exportRows()), 'text/csv;charset=utf-8'));
  document.getElementById('exportXlsx').addEventListener('click', () => exportXlsx('DrugIMID_export.xlsx', exportRows()));
  document.getElementById('clearAll').addEventListener('click', async () => { if (confirm('¿Borrar todos los registros locales de DrugIMID?')) { await clearRecords(); await refresh(); } });
  document.getElementById('searchPatient').addEventListener('click', () => renderPatient(normalizeText(document.getElementById('patientSearch').value)));
  document.getElementById('exportPatientReport').addEventListener('click', () => { const html = document.getElementById('patientResult').innerHTML; if (html) download('DrugIMID_informe_paciente.html', html, 'text/html;charset=utf-8'); });
  document.getElementById('generateReport').addEventListener('click', () => { const from = document.getElementById('reportFrom').value || '0000-01-01'; const to = document.getElementById('reportTo').value || '9999-12-31'; const type = document.getElementById('reportType').selectedOptions[0].textContent; const filtered = cachedRecords.filter(r => (r.eventDate || r.recordDate) >= from && (r.eventDate || r.recordDate) <= to); lastReportHtml = buildReport(filtered, `Informe ${type} DrugIMID (${from} a ${to})`); document.getElementById('reportOutput').innerHTML = lastReportHtml; });
  document.getElementById('exportReport').addEventListener('click', () => { if (lastReportHtml) download('DrugIMID_informe.html', lastReportHtml, 'text/html;charset=utf-8'); });
}

document.addEventListener('DOMContentLoaded', async () => { bindUi(); db = await openDb(); await refresh(); });
