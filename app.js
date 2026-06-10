'use strict';

const DB_NAME = 'DrugIMID_DB';
const STORE = 'episodes';
const PSEUDO_KEY_NAME = 'DrugIMID_pseudonymization_key';
const TEMPLATE_COLUMNS = [
  'Código local paciente', 'Enfermedad inmunomediada', 'Tratamiento', 'Principio activo',
  'Código nacional', 'Número registro CIMA', 'Fecha inicio tratamiento', 'Fecha fin tratamiento',
  'Fecha último seguimiento', 'Estado actual', 'Motivo discontinuación', 'Observaciones'
];
const LEGACY_TEMPLATE_COLUMNS = [
  'Fecha registro', 'Código local paciente', 'Enfermedad inmunomediada', 'Tratamiento previo',
  'Fecha inicio tratamiento previo', 'Tratamiento nuevo', 'Fecha cambio/suspensión/fin',
  'Tipo evento', 'Motivo', 'Observaciones'
];
const DISEASES = ['Artritis reumatoide', 'Espondiloartritis', 'Artritis psoriásica', 'Psoriasis', 'Enfermedad inflamatoria intestinal', 'Dermatitis atópica', 'Hidradenitis supurativa', 'Otra'];
const EVENT_TYPES = ['Continúa tratamiento', 'Cambio a otro tratamiento', 'Suspensión definitiva', 'Pérdida de seguimiento', 'Fin de seguimiento administrativo', 'Fallecimiento', 'Otro'];
const STATUS_TYPES = ['Tratamiento activo', 'Cambio a otro tratamiento', 'Suspensión definitiva', 'Pérdida de seguimiento', 'Fin administrativo del seguimiento', 'Fallecimiento', 'Otro'];
const REASONS = ['Falta de eficacia primaria', 'Pérdida de respuesta secundaria', 'Efecto adverso', 'Remisión/control clínico', 'Preferencia del paciente', 'Problema de adherencia', 'Interacción/contraindicación', 'Embarazo/planificación gestacional', 'Problema logístico/acceso', 'Decisión clínica/optimización', 'Otro'];
const EXPORT_FIELDS = ['id', 'recordKind', 'patient_id', 'recordDate', 'year', 'month', 'quarter', 'disease', 'treatment', 'activeIngredient', 'normalizedActiveIngredient', 'nationalCode', 'cimaRegistry', 'treatmentNormalized', 'therapeuticFamily', 'therapyLine', 'previousTreatment', 'previousStartDate', 'newTreatment', 'startDate', 'endDate', 'lastFollowUpDate', 'observedEndDate', 'eventDate', 'status', 'eventType', 'eventCategory', 'reasonOriginal', 'reasonNormalized', 'transition', 'source', 'createdAt', 'durationDays', 'durationMonths', 'discontinuationEvent', 'censored', 'incompletePersistence', 'persistence3m', 'persistence6m', 'persistence12m', 'persistence24m', 'observations'];
const MS_PER_DAY = 86400000;
const PERSISTENCE_INTERVALS = [{ label: '3 meses', days: 91, field: 'persistence3m' }, { label: '6 meses', days: 183, field: 'persistence6m' }, { label: '12 meses', days: 365, field: 'persistence12m' }, { label: '24 meses', days: 730, field: 'persistence24m' }];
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
function monthsFromDays(days) { return Math.round((days / 30.44) * 10) / 10; }
function quarterOf(dateString) { return Math.floor((new Date(dateString).getUTCMonth()) / 3) + 1; }
function escapeHtml(value) { return String(value ?? '').replace(/[&<>'"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', "'": '&#39;', '"': '&quot;' }[c])); }
function setMessage(id, text, kind = 'ok') { const el = document.getElementById(id); if (el) { el.textContent = text; el.className = `message ${kind}`; } }
function todayIso() { return new Date().toISOString().slice(0, 10); }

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
    request.onsuccess = () => resolve(request.result.sort((a, b) => (a.observedEndDate || a.eventDate || a.recordDate || '').localeCompare(b.observedEndDate || b.eventDate || b.recordDate || '')));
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

function classifyEpisode(status) {
  const eventType = status === 'Tratamiento activo' ? 'Continúa tratamiento' : status === 'Fin administrativo del seguimiento' ? 'Fin de seguimiento administrativo' : status;
  const discontinuationEvent = ['Cambio a otro tratamiento', 'Suspensión definitiva'].includes(eventType);
  const censored = ['Continúa tratamiento', 'Fin de seguimiento administrativo', 'Pérdida de seguimiento'].includes(eventType) || status === 'Fallecimiento';
  return { eventType, discontinuationEvent, censored: censored && !discontinuationEvent };
}
function persistenceFlag(record, days) {
  if (!Number.isFinite(record.durationDays)) return null;
  if (record.durationDays >= days) return true;
  if (record.censored && record.durationDays < days) return null;
  return false;
}
function decoratePersistence(record) {
  return {
    ...record,
    durationMonths: record.durationDays === null ? null : monthsFromDays(record.durationDays),
    persistence3m: persistenceFlag(record, 91),
    persistence6m: persistenceFlag(record, 183),
    persistence12m: persistenceFlag(record, 365),
    persistence24m: persistenceFlag(record, 730)
  };
}
function deriveRecord(input, patientId, source = 'manual') {
  const recordDate = isoDate(input.recordDate || input['Fecha registro']) || todayIso();
  const startDate = isoDate(input.previousStartDate || input['Fecha inicio tratamiento previo']);
  const eventDate = isoDate(input.eventDate || input['Fecha cambio/suspensión/fin']);
  const eventType = normalizeText(input.eventType || input['Tipo evento']);
  const previousTreatment = normalizeText(input.previousTreatment || input['Tratamiento previo']);
  const newTreatment = normalizeText(input.newTreatment || input['Tratamiento nuevo']);
  const reasonOriginal = normalizeText(input.reason || input['Motivo']);
  const durationDays = startDate && eventDate ? daysBetween(startDate, eventDate) : null;
  const discontinuationEvent = ['Cambio a otro tratamiento', 'Suspensión definitiva'].includes(eventType);
  const censored = ['Continúa tratamiento', 'Fin de seguimiento administrativo', 'Pérdida de seguimiento'].includes(eventType) && !discontinuationEvent;
  const dateForCalendar = eventDate || recordDate || todayIso();
  return decoratePersistence({
    id: input.id || crypto.randomUUID(), recordKind: 'registro de cambio', patient_id: patientId, recordDate,
    year: new Date(dateForCalendar).getUTCFullYear(), month: new Date(dateForCalendar).getUTCMonth() + 1, quarter: quarterOf(dateForCalendar),
    disease: normalizeText(input.disease || input['Enfermedad inmunomediada']), treatment: previousTreatment, activeIngredient: '', normalizedActiveIngredient: '',
    nationalCode: '', cimaRegistry: '', treatmentNormalized: false, therapeuticFamily: '', therapyLine: '', previousTreatment, previousStartDate: startDate,
    newTreatment, startDate, endDate: eventDate, lastFollowUpDate: '', observedEndDate: eventDate, eventDate, status: eventType, eventType,
    eventCategory: discontinuationEvent ? 'evento' : 'censura', reasonOriginal, reasonNormalized: REASONS.includes(reasonOriginal) ? reasonOriginal : 'Otro',
    transition: `${previousTreatment || 'Sin dato'} → ${newTreatment || 'Sin dato'}`, source, createdAt: input.createdAt || new Date().toISOString(),
    durationDays, discontinuationEvent, censored, incompletePersistence: durationDays === null, observations: normalizeText(input.observations || input['Observaciones'])
  });
}
function deriveTherapeuticEpisode(input, patientId, source = 'manual') {
  const startDate = isoDate(input.startDate || input['Fecha inicio tratamiento']);
  const endDate = isoDate(input.endDate || input['Fecha fin tratamiento']);
  const lastFollowUpDate = isoDate(input.lastFollowUpDate || input['Fecha último seguimiento']);
  const status = normalizeText(input.status || input['Estado actual']);
  const classification = classifyEpisode(status);
  const observedEndDate = endDate || lastFollowUpDate;
  const durationDays = startDate && observedEndDate ? daysBetween(startDate, observedEndDate) : null;
  const dateForCalendar = observedEndDate || startDate || todayIso();
  const treatment = normalizeText(input.treatment || input['Tratamiento']);
  const reasonOriginal = normalizeText(input.reason || input['Motivo discontinuación']);
  return decoratePersistence({
    id: input.id || crypto.randomUUID(), recordKind: 'episodio terapéutico', patient_id: patientId, recordDate: todayIso(),
    year: new Date(dateForCalendar).getUTCFullYear(), month: new Date(dateForCalendar).getUTCMonth() + 1, quarter: quarterOf(dateForCalendar),
    disease: normalizeText(input.disease || input['Enfermedad inmunomediada']), treatment,
    activeIngredient: normalizeText(input.activeIngredient || input['Principio activo']), normalizedActiveIngredient: normalizeText(input.activeIngredient || input['Principio activo']),
    nationalCode: normalizeText(input.nationalCode || input['Código nacional']), cimaRegistry: normalizeText(input.cimaRegistry || input['Número registro CIMA']),
    treatmentNormalized: Boolean(normalizeText(input.nationalCode || input['Código nacional'] || input.cimaRegistry || input['Número registro CIMA'])),
    therapeuticFamily: normalizeText(input.therapeuticFamily), therapyLine: normalizeText(input.therapyLine), previousTreatment: treatment, previousStartDate: startDate,
    newTreatment: status === 'Cambio a otro tratamiento' ? 'Cambio a otro tratamiento' : treatment, startDate, endDate, lastFollowUpDate, observedEndDate,
    eventDate: observedEndDate, status, eventType: classification.eventType, eventCategory: classification.discontinuationEvent ? 'evento' : 'censura',
    reasonOriginal, reasonNormalized: REASONS.includes(reasonOriginal) ? reasonOriginal : reasonOriginal ? 'Otro' : '', transition: `${treatment || 'Sin dato'} → ${status || 'Sin dato'}`,
    source, createdAt: input.createdAt || new Date().toISOString(), durationDays, discontinuationEvent: classification.discontinuationEvent,
    censored: classification.censored, incompletePersistence: durationDays === null, observations: normalizeText(input.observations || input['Observaciones'])
  });
}
function validateInput(input) {
  const required = ['recordDate', 'localPatientCode', 'disease', 'previousTreatment', 'previousStartDate', 'newTreatment', 'eventDate', 'eventType', 'reason'];
  const missing = required.filter(field => !normalizeText(input[field]));
  if (missing.length) return `Faltan campos obligatorios: ${missing.join(', ')}`;
  if (!isoDate(input.previousStartDate) || !isoDate(input.eventDate) || !isoDate(input.recordDate)) return 'Revise las fechas: deben ser válidas.';
  if (new Date(input.eventDate) < new Date(input.previousStartDate)) return 'La fecha de fin/cambio no puede ser anterior al inicio del tratamiento previo.';
  return '';
}
function validateTherapeuticInput(input) {
  const required = ['localPatientCode', 'disease', 'treatment', 'startDate', 'status'];
  const missing = required.filter(field => !normalizeText(input[field]));
  if (missing.length) return `Faltan campos obligatorios: ${missing.join(', ')}`;
  const startDate = isoDate(input.startDate); const endDate = isoDate(input.endDate); const lastFollowUpDate = isoDate(input.lastFollowUpDate);
  if (!startDate) return 'La fecha de inicio debe ser válida.';
  if (input.endDate && !endDate) return 'La fecha de fin no es válida.';
  if (input.lastFollowUpDate && !lastFollowUpDate) return 'La fecha de último seguimiento no es válida.';
  if (endDate && new Date(endDate) < new Date(startDate)) return 'La fecha de fin no puede ser anterior a la fecha de inicio.';
  if (lastFollowUpDate && new Date(lastFollowUpDate) < new Date(startDate)) return 'La fecha de último seguimiento no puede ser anterior a la fecha de inicio.';
  return '';
}
function isDuplicate(record, existing) {
  return existing.some(item => item.patient_id === record.patient_id && (item.treatment || item.previousTreatment) === (record.treatment || record.previousTreatment) && (item.startDate || item.previousStartDate) === (record.startDate || record.previousStartDate) && (item.observedEndDate || item.eventDate) === (record.observedEndDate || record.eventDate));
}

function countBy(records, field) { return records.reduce((acc, item) => { const key = item[field] || 'Sin dato'; acc[key] = (acc[key] || 0) + 1; return acc; }, {}); }
function topKey(counts) { return Object.entries(counts).sort((a, b) => b[1] - a[1])[0]?.[0] || 'Sin datos'; }
function median(values) {
  const nums = values.filter(v => Number.isFinite(v)).sort((a, b) => a - b);
  if (!nums.length) return null;
  const mid = Math.floor(nums.length / 2);
  return nums.length % 2 ? nums[mid] : Math.round(((nums[mid - 1] + nums[mid]) / 2) * 10) / 10;
}
function formatPercent(value) { return value === null ? 'Sin datos' : `${value}%`; }
function analysisRecords(records) { return records.filter(r => Number.isFinite(r.durationDays) && !r.incompletePersistence); }
function persistenceAt(records, days) {
  const eligible = analysisRecords(records).filter(r => r.durationDays >= days || r.discontinuationEvent);
  if (!eligible.length) return null;
  const persistent = eligible.filter(r => r.durationDays >= days || (r.censored && r.durationDays < days)).length;
  return Math.round((persistent / eligible.length) * 1000) / 10;
}
function kaplanMeierTable(records) {
  const eligible = analysisRecords(records).sort((a, b) => a.durationDays - b.durationDays);
  let survival = 1;
  const rows = [];
  [...new Set(eligible.map(r => r.durationDays))].forEach(day => {
    const atRisk = eligible.filter(r => r.durationDays >= day).length;
    const events = eligible.filter(r => r.durationDays === day && r.discontinuationEvent).length;
    const censures = eligible.filter(r => r.durationDays === day && r.censored).length;
    if (atRisk > 0 && events > 0) survival *= (1 - events / atRisk);
    rows.push({ day, atRisk, events, censures, survival: Math.round(survival * 1000) / 1000 });
  });
  return rows;
}
function kmCurve(records) { return [{ day: 0, survival: 1 }, ...kaplanMeierTable(records).filter(row => row.events > 0).map(row => ({ day: row.day, survival: row.survival }))]; }
function groupRecords(records, field) { return records.reduce((acc, record) => { const key = record[field] || 'Sin dato'; if (!acc[key]) acc[key] = []; acc[key].push(record); return acc; }, {}); }
function groupedPersistence(records, field) {
  return Object.entries(groupRecords(records, field)).map(([name, group]) => ({
    name, n: group.length, p3: persistenceAt(group, 91), p6: persistenceAt(group, 183), p12: persistenceAt(group, 365), p24: persistenceAt(group, 730),
    median: median(group.map(r => r.durationDays)), discontinuationRate: group.length ? Math.round((group.filter(r => r.discontinuationEvent).length / group.length) * 1000) / 10 : 0
  })).sort((a, b) => b.n - a.n);
}

function table(headers, rows) {
  return `<div class="table-wrap"><table><thead><tr>${headers.map(h => `<th>${escapeHtml(h)}</th>`).join('')}</tr></thead><tbody>${rows.map(row => `<tr>${row.map(cell => `<td>${escapeHtml(cell)}</td>`).join('')}</tr>`).join('') || `<tr><td colspan="${headers.length}">Sin datos</td></tr>`}</tbody></table></div>`;
}
function bars(counts) {
  const entries = Object.entries(counts).sort((a, b) => b[1] - a[1]).slice(0, 10);
  const max = Math.max(1, ...entries.map(([, value]) => value));
  return entries.map(([label, value]) => `<div class="bar"><span>${escapeHtml(label)}</span><div class="bar-track"><div class="bar-fill" style="width:${(value / max) * 100}%"></div></div><strong>${value}</strong></div>`).join('') || '<p>Sin datos</p>';
}
function drawKmCanvas(canvasId, records) {
  const canvas = document.getElementById(canvasId);
  if (!canvas) return;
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
function renderKm(records) { drawKmCanvas('kmCanvas', records); }

async function refresh() {
  cachedRecords = await getAllRecords();
  renderDashboard(); renderPersistenceModule(); renderRecordsTable(); refreshFilters();
}
function renderDashboard() {
  const patients = new Set(cachedRecords.map(r => r.patient_id));
  const changes = cachedRecords.filter(r => r.discontinuationEvent).length;
  const kpis = [
    ['Pacientes', patients.size], ['Episodios / registros', cachedRecords.length], ['Discontinuaciones', changes],
    ['Tratamiento más frecuente', topKey(countBy(cachedRecords, 'treatment'))], ['Patología más frecuente', topKey(countBy(cachedRecords, 'disease'))],
    ['Motivo discontinuación frecuente', topKey(countBy(cachedRecords.filter(r => r.discontinuationEvent), 'reasonNormalized'))],
    ['Mediana persistencia global', median(cachedRecords.map(r => r.durationDays)) === null ? 'Sin datos' : `${median(cachedRecords.map(r => r.durationDays))} días`],
    ['Persistencia 12 meses', formatPercent(persistenceAt(cachedRecords, 365))]
  ];
  document.getElementById('kpiGrid').innerHTML = kpis.map(([label, value]) => `<div class="kpi"><strong>${escapeHtml(value)}</strong><span>${escapeHtml(label)}</span></div>`).join('');
  document.getElementById('persistenceTable').innerHTML = table(['Intervalo', 'Persistencia global'], PERSISTENCE_INTERVALS.map(i => [i.label, formatPercent(persistenceAt(cachedRecords, i.days))]));
  document.getElementById('treatmentPersistence').innerHTML = table(['Tratamiento', 'N', 'Persistencia 12m', 'Mediana días'], groupedPersistence(cachedRecords, 'treatment').map(r => [r.name, r.n, formatPercent(r.p12), r.median ?? 'Sin datos']));
  document.getElementById('diseasePersistence').innerHTML = table(['Patología', 'N', 'Persistencia 12m', 'Mediana días'], groupedPersistence(cachedRecords, 'disease').map(r => [r.name, r.n, formatPercent(r.p12), r.median ?? 'Sin datos']));
  document.getElementById('reasonChart').innerHTML = bars(countBy(cachedRecords.filter(r => r.discontinuationEvent), 'reasonNormalized'));
  document.getElementById('transitionChart').innerHTML = bars(countBy(cachedRecords, 'transition'));
  document.getElementById('timeTrend').innerHTML = bars(countBy(cachedRecords.filter(r => r.discontinuationEvent), 'year'));
  renderKm(cachedRecords);
}
function selectedFilters() {
  return {
    disease: document.getElementById('filterDisease')?.value || '', treatment: document.getElementById('filterTreatment')?.value || '',
    activeIngredient: document.getElementById('filterActiveIngredient')?.value || '', reasonNormalized: document.getElementById('filterReason')?.value || '',
    year: document.getElementById('filterYear')?.value || '', source: document.getElementById('filterSource')?.value || ''
  };
}
function filteredPersistenceRecords() {
  const filters = selectedFilters();
  return cachedRecords.filter(r => Object.entries(filters).every(([field, value]) => !value || String(r[field] || '') === value));
}
function bestTreatmentByPersistence(records) { return groupedPersistence(records, 'treatment').filter(r => r.p12 !== null).sort((a, b) => b.p12 - a.p12 || b.n - a.n)[0]?.name || 'Sin datos'; }
function worstTreatmentByDiscontinuation(records) { return groupedPersistence(records, 'treatment').sort((a, b) => b.discontinuationRate - a.discontinuationRate || b.n - a.n)[0]?.name || 'Sin datos'; }
function qualityMetrics(records) {
  const byPatient = groupRecords(records, 'patient_id');
  const overlaps = Object.values(byPatient).flatMap(group => group.flatMap((a, i) => group.slice(i + 1).filter(b => a.startDate && b.startDate && a.observedEndDate && b.observedEndDate && new Date(a.startDate) <= new Date(b.observedEndDate) && new Date(b.startDate) <= new Date(a.observedEndDate)).map(() => true)));
  const duplicatePatients = Object.entries(byPatient).filter(([, group]) => group.length > 1).length;
  return [
    ['Episodios sin fecha de inicio', records.filter(r => !r.startDate && !r.previousStartDate).length],
    ['Episodios sin fecha de fin ni último seguimiento', records.filter(r => !(r.endDate || r.lastFollowUpDate || r.eventDate)).length],
    ['Tratamientos no normalizados', records.filter(r => !r.treatmentNormalized).length],
    ['Pacientes duplicados/repetidos', duplicatePatients],
    ['Episodios solapados del mismo paciente', overlaps.length],
    ['Episodios con fecha de fin anterior a fecha de inicio', records.filter(r => r.startDate && r.observedEndDate && new Date(r.observedEndDate) < new Date(r.startDate)).length],
    ['Tratamientos manuales no validados contra CIMA', records.filter(r => !r.treatmentNormalized).length],
    ['% registros aptos para análisis', records.length ? `${Math.round((analysisRecords(records).length / records.length) * 1000) / 10}%` : 'Sin datos']
  ];
}
function renderPersistenceModule() {
  const records = filteredPersistenceRecords();
  const patients = new Set(records.map(r => r.patient_id)).size;
  const kpis = [
    ['Pacientes', patients], ['Episodios terapéuticos', records.length], ['Tratamientos activos', records.filter(r => r.status === 'Tratamiento activo' || r.eventType === 'Continúa tratamiento').length],
    ['Discontinuaciones', records.filter(r => r.discontinuationEvent).length], ['Episodios censurados', records.filter(r => r.censored).length],
    ['Mediana duración', median(records.map(r => r.durationDays)) === null ? 'Sin datos' : `${median(records.map(r => r.durationDays))} días`],
    ['Persistencia 3 meses', formatPercent(persistenceAt(records, 91))], ['Persistencia 6 meses', formatPercent(persistenceAt(records, 183))],
    ['Persistencia 12 meses', formatPercent(persistenceAt(records, 365))], ['Persistencia 24 meses', formatPercent(persistenceAt(records, 730))],
    ['Mayor persistencia observada', bestTreatmentByPersistence(records)], ['Mayor tasa discontinuación', worstTreatmentByDiscontinuation(records)],
    ['Motivo discontinuación frecuente', topKey(countBy(records.filter(r => r.discontinuationEvent), 'reasonNormalized'))]
  ];
  document.getElementById('persistenceKpis').innerHTML = kpis.map(([label, value]) => `<div class="kpi"><strong>${escapeHtml(value)}</strong><span>${escapeHtml(label)}</span></div>`).join('');
  document.getElementById('persistenceByTreatment').innerHTML = table(['Tratamiento', 'N', 'P3m', 'P6m', 'P12m', 'P24m', 'Tasa discontinuación', 'Mediana días'], groupedPersistence(records, 'treatment').map(r => [r.name, r.n, formatPercent(r.p3), formatPercent(r.p6), formatPercent(r.p12), formatPercent(r.p24), `${r.discontinuationRate}%`, r.median ?? 'Sin datos']));
  document.getElementById('persistenceByDisease').innerHTML = table(['Patología', 'N', 'P12m', 'Mediana días'], groupedPersistence(records, 'disease').map(r => [r.name, r.n, formatPercent(r.p12), r.median ?? 'Sin datos']));
  document.getElementById('persistenceReasons').innerHTML = bars(countBy(records.filter(r => r.discontinuationEvent), 'reasonNormalized'));
  document.getElementById('qualityPanel').innerHTML = table(['Control', 'Resultado'], qualityMetrics(records));
  document.getElementById('kmTable').innerHTML = table(['Tiempo (días)', 'En riesgo', 'Eventos', 'Censuras', 'Persistencia acumulada'], kaplanMeierTable(records).map(r => [r.day, r.atRisk, r.events, r.censures, `${Math.round(r.survival * 1000) / 10}%`]));
  drawKmCanvas('persistenceKmCanvas', records);
}
function renderRecordsTable() {
  const rows = cachedRecords.slice(-25).reverse().map(r => [r.patient_id, r.recordKind || 'registro de cambio', r.recordDate, r.disease, r.treatment || r.previousTreatment, r.status || r.eventType, r.durationDays ?? 'No analizable']);
  document.getElementById('recordsTable').innerHTML = table(['patient_id', 'Tipo', 'Fecha', 'Patología', 'Tratamiento', 'Estado/evento', 'Duración días'], rows);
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
  const firstRow = rows[0] || {};
  const isLegacy = LEGACY_TEMPLATE_COLUMNS.every(column => column in firstRow);
  const requiredColumns = isLegacy ? LEGACY_TEMPLATE_COLUMNS : TEMPLATE_COLUMNS;
  const missingColumns = requiredColumns.filter(column => !(column in firstRow));
  if (missingColumns.length) throw new Error(`Faltan columnas obligatorias: ${missingColumns.join(', ')}`);
  const existing = await getAllRecords(); const accepted = []; const rejected = [];
  for (const [index, row] of rows.entries()) {
    try {
      if (!row['Código local paciente']) { rejected.push(`Fila ${index + 2}: falta código local`); continue; }
      const patientId = await pseudonymize(row['Código local paciente']);
      let record;
      if (isLegacy) {
        const startDate = isoDate(row['Fecha inicio tratamiento previo']); const eventDate = isoDate(row['Fecha cambio/suspensión/fin']);
        if (!startDate || !eventDate || new Date(eventDate) < new Date(startDate)) { rejected.push(`Fila ${index + 2}: fechas inválidas`); continue; }
        record = deriveRecord(row, patientId, 'import');
      } else {
        const startDate = isoDate(row['Fecha inicio tratamiento']); const endDate = isoDate(row['Fecha fin tratamiento']); const lastFollowUpDate = isoDate(row['Fecha último seguimiento']);
        if (!startDate || (endDate && new Date(endDate) < new Date(startDate)) || (lastFollowUpDate && new Date(lastFollowUpDate) < new Date(startDate))) { rejected.push(`Fila ${index + 2}: fechas inválidas`); continue; }
        record = deriveTherapeuticEpisode(row, patientId, 'importado');
      }
      if (isDuplicate(record, [...existing, ...accepted])) { rejected.push(`Fila ${index + 2}: duplicado`); continue; }
      accepted.push(record);
    } catch (error) { rejected.push(`Fila ${index + 2}: ${error.message}`); }
  }
  await saveRecords(accepted); return { accepted: accepted.length, rejected, quality: qualityMetrics(accepted) };
}

function renderPatient(patientId) {
  const records = cachedRecords.filter(r => r.patient_id === patientId).sort((a, b) => (a.startDate || a.previousStartDate || '').localeCompare(b.startDate || b.previousStartDate || ''));
  if (!records.length) { document.getElementById('patientResult').innerHTML = '<p class="message error">No se encontraron episodios para ese patient_id.</p>'; return; }
  const current = [...records].reverse().find(r => r.status === 'Tratamiento activo' || r.eventType === 'Continúa tratamiento')?.treatment || records.at(-1).newTreatment || records.at(-1).treatment;
  const totalDays = records.reduce((sum, r) => sum + (Number.isFinite(r.durationDays) ? r.durationDays : 0), 0);
  const timeline = `<div class="timeline">${records.map(r => `<div class="timeline-item"><strong>${escapeHtml(r.treatment || r.previousTreatment)}</strong><br>${escapeHtml(r.startDate || r.previousStartDate)} → ${escapeHtml(r.observedEndDate || r.eventDate || 'En seguimiento')}<br>${escapeHtml(r.durationDays ?? 'No analizable')} días<br>${escapeHtml(r.status || r.eventType)}</div>`).join('')}</div>`;
  const rows = records.map(r => [r.startDate || r.previousStartDate, r.observedEndDate || r.eventDate, r.treatment || r.previousTreatment, r.status || r.eventType, r.reasonNormalized, r.durationDays ?? 'No analizable', r.recordKind || 'registro de cambio']);
  document.getElementById('patientResult').innerHTML = `<article class="card"><h3>${escapeHtml(patientId)}</h3><p><strong>Tratamiento actual:</strong> ${escapeHtml(current)}</p><p><strong>Persistencia acumulada individual:</strong> ${totalDays} días (${monthsFromDays(totalDays)} meses)</p>${timeline}${table(['Inicio', 'Fin/seguimiento', 'Tratamiento', 'Estado', 'Motivo', 'Duración', 'Tipo'], rows)}</article>`;
}
function buildReport(records, title) {
  const patients = new Set(records.map(r => r.patient_id)).size;
  const changes = records.filter(r => r.discontinuationEvent).length;
  const p12 = persistenceAt(records, 365);
  const comment = records.length ? `La cohorte analizada incluye ${patients} pacientes y ${records.length} episodios. La persistencia global a 12 meses es ${formatPercent(p12)}, con ${changes} eventos de discontinuación.` : 'No hay registros suficientes para interpretar este periodo.';
  return `<article class="card"><h2>${escapeHtml(title)}</h2><p>${escapeHtml(comment)}</p><h3>Resumen</h3>${table(['Indicador','Valor'], [['Pacientes', patients], ['Episodios', records.length], ['Discontinuaciones', changes], ['Persistencia 12m', formatPercent(p12)]])}<h3>Persistencia por tratamiento</h3>${table(['Tratamiento','N','Persistencia 12m','Mediana días'], groupedPersistence(records, 'treatment').map(r => [r.name, r.n, formatPercent(r.p12), r.median ?? 'Sin datos']))}<h3>Persistencia por patología</h3>${table(['Patología','N','Persistencia 12m','Mediana días'], groupedPersistence(records, 'disease').map(r => [r.name, r.n, formatPercent(r.p12), r.median ?? 'Sin datos']))}<h3>Motivos de discontinuación</h3>${bars(countBy(records.filter(r => r.discontinuationEvent), 'reasonNormalized'))}<h3>Tabla Kaplan-Meier</h3>${table(['Tiempo','En riesgo','Eventos','Censuras','Persistencia'], kaplanMeierTable(records).map(r => [r.day, r.atRisk, r.events, r.censures, `${Math.round(r.survival * 1000) / 10}%`]))}</article>`;
}

function setSelectOptions(select, values, placeholder) {
  if (!select) return;
  const current = select.value;
  select.innerHTML = `<option value="">${placeholder}</option>` + [...new Set(values.filter(Boolean).map(String))].sort().map(value => `<option>${escapeHtml(value)}</option>`).join('');
  select.value = [...select.options].some(option => option.value === current) ? current : '';
}
function refreshFilters() {
  setSelectOptions(document.getElementById('filterDisease'), cachedRecords.map(r => r.disease), 'Todas');
  setSelectOptions(document.getElementById('filterTreatment'), cachedRecords.map(r => r.treatment || r.previousTreatment), 'Todos');
  setSelectOptions(document.getElementById('filterActiveIngredient'), cachedRecords.map(r => r.activeIngredient), 'Todos');
  setSelectOptions(document.getElementById('filterReason'), cachedRecords.map(r => r.reasonNormalized), 'Todos');
  setSelectOptions(document.getElementById('filterYear'), cachedRecords.map(r => r.year), 'Todos');
}
async function searchCima() {
  const treatment = normalizeText(document.getElementById('persistenceTreatment').value);
  const resultBox = document.getElementById('cimaResults');
  if (!treatment) { resultBox.innerHTML = '<p class="message error">Introduzca un tratamiento para buscar. No se envían datos del paciente.</p>'; return; }
  resultBox.innerHTML = '<p>Buscando en CIMA/AEMPS solo por texto de medicamento…</p>';
  try {
    const response = await fetch(`https://cima.aemps.es/cima/rest/medicamentos?nombre=${encodeURIComponent(treatment)}`);
    if (!response.ok) throw new Error('No se pudo consultar CIMA/AEMPS.');
    const data = await response.json();
    const meds = (data.resultados || []).slice(0, 5);
    resultBox.innerHTML = meds.map(med => `<button type="button" class="cima-option" data-name="${escapeHtml(med.nombre || '')}" data-active="${escapeHtml((med.principiosActivos || []).map(x => x.nombre).join('; '))}" data-cn="${escapeHtml(med.cn || '')}" data-reg="${escapeHtml(med.nregistro || '')}">${escapeHtml(med.nombre || 'Medicamento')}<span>${escapeHtml((med.principiosActivos || []).map(x => x.nombre).join('; ') || 'Sin principio activo')}</span></button>`).join('') || '<p>Sin resultados. Puede guardarse como manual/no normalizado.</p>';
  } catch (error) { resultBox.innerHTML = `<p class="message error">${escapeHtml(error.message)} Puede continuar como manual/no normalizado.</p>`; }
}
function bindLegalModal() {
  const modal = document.getElementById('legalModal');
  document.getElementById('openLegalModal').addEventListener('click', () => { modal.hidden = false; document.body.classList.add('modal-open'); modal.querySelector('.modal-close').focus(); });
  document.querySelectorAll('[data-close-legal]').forEach(button => button.addEventListener('click', () => { modal.hidden = true; document.body.classList.remove('modal-open'); }));
  document.addEventListener('keydown', event => { if (event.key === 'Escape' && !modal.hidden) { modal.hidden = true; document.body.classList.remove('modal-open'); } });
}
function bindUi() {
  document.querySelectorAll('.tab').forEach(button => button.addEventListener('click', () => { document.querySelectorAll('.tab,.panel').forEach(el => el.classList.remove('active')); button.classList.add('active'); document.getElementById(button.dataset.tab).classList.add('active'); if (button.dataset.tab === 'dashboard') renderDashboard(); if (button.dataset.tab === 'persistencia') renderPersistenceModule(); }));
  document.querySelectorAll('select[name="disease"]').forEach(s => s.innerHTML = DISEASES.map(x => `<option>${x}</option>`).join(''));
  document.querySelector('select[name="eventType"]').innerHTML = EVENT_TYPES.map(x => `<option>${x}</option>`).join('');
  document.querySelectorAll('select[name="reason"]').forEach(s => s.innerHTML = [''].concat(REASONS).map(x => `<option>${x}</option>`).join(''));
  document.querySelector('select[name="status"]').innerHTML = STATUS_TYPES.map(x => `<option>${x}</option>`).join('');
  document.querySelector('input[name="recordDate"]').value = todayIso();
  document.getElementById('episodeForm').addEventListener('submit', async event => {
    event.preventDefault(); const data = Object.fromEntries(new FormData(event.target).entries()); const error = validateInput(data);
    if (error) { setMessage('formMessage', error, 'error'); return; }
    const patientId = await pseudonymize(data.localPatientCode); const record = deriveRecord(data, patientId, 'manual');
    if (isDuplicate(record, cachedRecords)) { setMessage('formMessage', 'Registro duplicado: patient_id + tratamiento + fecha inicio + fecha fin ya existe.', 'error'); return; }
    await saveRecords([record]); event.target.reset(); document.querySelector('input[name="recordDate"]').value = todayIso(); setMessage('formMessage', `Registro guardado. patient_id: ${patientId}`); await refresh();
  });
  document.getElementById('persistenceForm').addEventListener('submit', async event => {
    event.preventDefault(); const data = Object.fromEntries(new FormData(event.target).entries()); const error = validateTherapeuticInput(data);
    if (error) { setMessage('persistenceMessage', error, 'error'); return; }
    const patientId = await pseudonymize(data.localPatientCode); const record = deriveTherapeuticEpisode(data, patientId, data.source || 'manual');
    if (isDuplicate(record, cachedRecords)) { setMessage('persistenceMessage', 'Episodio duplicado: patient_id + tratamiento + inicio + fin/seguimiento ya existe.', 'error'); return; }
    await saveRecords([record]); event.target.reset(); setMessage('persistenceMessage', `Episodio guardado. patient_id: ${patientId}. Clasificación: ${record.incompletePersistence ? 'incompleto/no analizable' : record.discontinuationEvent ? 'evento' : 'censura'}.`); await refresh();
  });
  document.getElementById('searchCima').addEventListener('click', searchCima);
  document.getElementById('cimaResults').addEventListener('click', event => {
    const button = event.target.closest('.cima-option'); if (!button) return;
    document.getElementById('persistenceTreatment').value = button.dataset.name;
    document.getElementById('activeIngredient').value = button.dataset.active;
    document.getElementById('nationalCode').value = button.dataset.cn;
    document.getElementById('cimaRegistry').value = button.dataset.reg;
  });
  document.querySelectorAll('#filterDisease,#filterTreatment,#filterActiveIngredient,#filterReason,#filterYear,#filterSource').forEach(el => el.addEventListener('change', renderPersistenceModule));
  document.getElementById('downloadTemplate').addEventListener('click', () => exportXlsx('Plantilla_DrugPersist_IMID_persistencia.xlsx', [Object.fromEntries(TEMPLATE_COLUMNS.map(c => [c, '']))]));
  document.getElementById('importButton').addEventListener('click', async () => { try { const file = document.getElementById('importFile').files[0]; if (!file) throw new Error('Seleccione un archivo.'); const result = await importRows(await fileToRows(file)); setMessage('importMessage', `Importados ${result.accepted} registros. ${result.rejected.length ? 'Rechazos: ' + result.rejected.join('; ') : ''}`); document.getElementById('importQualityReport').innerHTML = table(['Control de importación', 'Resultado'], result.quality || []); await refresh(); } catch (error) { setMessage('importMessage', error.message, 'error'); } });
  document.getElementById('exportJson').addEventListener('click', () => download('DrugPersist_IMID_export.json', JSON.stringify(exportRows(), null, 2), 'application/json'));
  document.getElementById('exportCsv').addEventListener('click', () => download('DrugPersist_IMID_export.csv', toCsv(exportRows()), 'text/csv;charset=utf-8'));
  document.getElementById('exportXlsx').addEventListener('click', () => exportXlsx('DrugPersist_IMID_export.xlsx', exportRows()));
  document.getElementById('exportStatsCsv').addEventListener('click', () => download('DrugPersist_IMID_persistencia_agregada.csv', toCsv(groupedPersistence(cachedRecords, 'treatment')), 'text/csv;charset=utf-8'));
  document.getElementById('exportKmCsv').addEventListener('click', () => download('DrugPersist_IMID_kaplan_meier.csv', toCsv(kaplanMeierTable(cachedRecords)), 'text/csv;charset=utf-8'));
  document.getElementById('clearAll').addEventListener('click', async () => { if (confirm('¿Borrar todos los registros locales de DrugPersist-IMID?')) { await clearRecords(); await refresh(); } });
  document.getElementById('searchPatient').addEventListener('click', () => renderPatient(normalizeText(document.getElementById('patientSearch').value)));
  document.getElementById('exportPatientReport').addEventListener('click', () => { const html = document.getElementById('patientResult').innerHTML; if (html) download('DrugPersist_IMID_informe_paciente.html', html, 'text/html;charset=utf-8'); });
  document.getElementById('generateReport').addEventListener('click', () => { const from = document.getElementById('reportFrom').value || '0000-01-01'; const to = document.getElementById('reportTo').value || '9999-12-31'; const type = document.getElementById('reportType').selectedOptions[0].textContent; const filtered = cachedRecords.filter(r => (r.observedEndDate || r.eventDate || r.recordDate) >= from && (r.observedEndDate || r.eventDate || r.recordDate) <= to); lastReportHtml = buildReport(filtered, `Informe ${type} DrugPersist-IMID (${from} a ${to})`); document.getElementById('reportOutput').innerHTML = lastReportHtml; });
  document.getElementById('exportReport').addEventListener('click', () => { if (lastReportHtml) download('DrugPersist_IMID_informe.html', lastReportHtml, 'text/html;charset=utf-8'); });
  bindLegalModal();
}

document.addEventListener('DOMContentLoaded', async () => { bindUi(); db = await openDb(); await refresh(); });
