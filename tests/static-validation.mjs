import { readFileSync } from 'node:fs';
import assert from 'node:assert/strict';

const app = readFileSync(new URL('../app.js', import.meta.url), 'utf8');
const html = readFileSync(new URL('../index.html', import.meta.url), 'utf8');

assert.match(app, /const PSEUDO_KEY_NAME = 'DrugIMID_pseudonymization_key'/, 'pseudonymization key name must be tool-specific');
assert.match(app, /const EXPORT_FIELDS = \[[\s\S]*patient_id[\s\S]*\]/, 'exports must include pseudonymized patient_id');
const exportFieldsLiteral = app.match(/const EXPORT_FIELDS = \[([\s\S]*?)\];/)?.[1] ?? '';
assert.ok(!exportFieldsLiteral.includes('localPatientCode'), 'exports must not include local patient code');
assert.ok(!exportFieldsLiteral.includes('Código local paciente'), 'exports must not include source local patient column');
assert.ok(!exportFieldsLiteral.includes('DrugIMID_pseudonymization_key'), 'exports must not include local pseudonymization key');
assert.match(app, /discontinuationEvent = \['Cambio a otro tratamiento', 'Suspensión definitiva'\]\.includes\(eventType\)/, 'only treatment change and definitive suspension are discontinuation events');
assert.match(app, /censored = \['Continúa tratamiento', 'Fin de seguimiento administrativo', 'Pérdida de seguimiento'\]/, 'continuation/admin end/lost follow-up must be censored');
assert.match(app, /daysBetween\(startDate, eventDate\)/, 'duration must be calculated from treatment start to event/end date');
assert.match(app, /durationDays === null \? null/, 'records without duration must be excluded from persistence flags');
assert.match(app, /kaplanMeierTable\(records\)/, 'Kaplan-Meier table calculation must exist');
assert.match(app, /cima\.aemps\.es\/cima\/rest\/medicamentos\?nombre=\$\{encodeURIComponent\(treatment\)\}/, 'CIMA lookup must only send medicine search text');
assert.match(app, /recordKind: 'registro de cambio'/, 'legacy changes must remain classified and visible');
assert.match(html, /data-tab="persistencia"/, 'main navigation must include persistence module');
assert.match(html, /id="legalFooter"/, 'legal footer must be present on all screens');
assert.match(html, /id="legalModal"/, 'legal modal must be present');
assert.match(html, /Ramón Morillo · Junio 2026/, 'footer must include author and date');
assert.match(html, /cdn\.jsdelivr\.net\/npm\/xlsx/, 'Excel import/export is browser-side via static CDN dependency');
assert.doesNotMatch(html, /<form[^>]+action=/i, 'app must not post data to a backend');
console.log('Static validation checks passed');
