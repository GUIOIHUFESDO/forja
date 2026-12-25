// Forja · todos los datos viven en esta hoja de cálculo (sin archivos aparte).
// La app lee la hoja al abrirse y la actualiza unos segundos después de cada cambio.
// El atajo de Salud del iPhone escribe directamente en la pestaña «Salud».
const PROPS = PropertiesService.getScriptProperties();
const TZ = Session.getScriptTimeZone();

function auth(tok, allowRegister) {
  let t = PROPS.getProperty('TOKEN');
  if (!t && allowRegister && tok && String(tok).length >= 24) { PROPS.setProperty('TOKEN', String(tok)); t = String(tok); }
  if (!!t && String(tok) === t) return true;
  // Código derivado del enlace del script (igual en todos los dispositivos)
  if (tok && String(tok) === derivedToken()) { PROPS.setProperty('TOKEN', String(tok)); return true; }
  return false;
}
function derivedToken() {
  try {
    const u = ScriptApp.getService().getUrl().replace(/\/dev$/, '/exec');
    const d = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'up:' + u, Utilities.Charset.UTF_8);
    return d.map(b => ((b + 256) % 256).toString(16).padStart(2, '0')).join('').slice(0, 40);
  } catch (e) { return ''; }
}

function doPost(e) {
  const b = JSON.parse(e.postData.contents);
  // app Health Auto Export: {data:{metrics:[{name, data:[...]}]}} — la app Up siempre manda también «meals»
  const hae = !!(b.data && !('meals' in b.data) && Array.isArray(b.data.metrics) && b.data.metrics.some(m => m && m.name && Array.isArray(m.data)));
  if (hae || !b.data) PROPS.setProperty('LAST_HEALTH', new Date().toISOString() + ' ' + String(e.postData.contents).replace(/"token"\s*:\s*"[^"]*"/, '"token":"…"').slice(0, 1500));
  if (!b.token && e.parameter && e.parameter.token) b.token = e.parameter.token;
  // Dispositivo nuevo: se registra, pero si la hoja ya tiene datos NO se sobrescribe; la app los carga primero.
  const migrating = !SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Perfil');
  if (!hae && (!PROPS.getProperty('TOKEN') || migrating) && b.data && b.token && String(b.token).length >= 24 && String(b.token) !== PROPS.getProperty('TOKEN')) {
    PROPS.setProperty('TOKEN', String(b.token));
    if (hasData()) return out({ ok: true, registered: true });
  }
  if (!auth(b.token, false)) return out({ ok: false, error: 'Código secreto incorrecto' });
  // Cambio de código (la app pasa a un código derivado del enlace, igual en todos los dispositivos)
  if (b.newToken) { if (String(b.newToken).length < 24) return out({ ok: false, error: 'Código nuevo no válido' }); PROPS.setProperty('TOKEN', String(b.newToken)); return out({ ok: true, rotated: true }); }
  const lock = LockService.getScriptLock(); lock.waitLock(25000);
  try {
    if (hae) upsertHealth(haeRows(b.data.metrics));
    else if (b.data) { writeAll(b.data); cleanupOld(); }
    else upsertHealth([b.health || b]);
    stamp();
    return out({ ok: true, updated: Number(PROPS.getProperty('UPDATED') || 0) });
  } finally { lock.releaseLock(); }
}

function doGet(e) {
  const p = e.parameter || {};
  if (!auth(p.token, false)) return out({ ok: false, error: 'Código secreto incorrecto' });
  const fresh = !!SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Perfil');
  if (p.debug) return out({ ok: true, lastHealth: PROPS.getProperty('LAST_HEALTH') });
  return out({ ok: true, updated: Number(PROPS.getProperty('UPDATED') || 0), data: fresh ? readAll() : legacy() });
}

/* ---------- escribir ---------- */
const H = {
  Entrenos: ['ID', 'Fecha', 'Lugar', 'Sesión', 'Tipo sesión', 'Ejercicio', 'Nombre EN', 'Músculos', 'Tipo', 'Objetivo', 'Serie', 'Reps/seg', 'Carga', 'RPE', 'Minutos', 'Notas'],
  Carreras: ['ID', 'Fecha', 'Lugar', 'Sesión', 'Km', 'Minutos', 'FC media', 'Completada', 'Intervalos', 'RPE', 'Minutos sesión', 'Notas'],
  Memoria: ['ID', 'Fecha', 'Dato'],
  Actividades: ['ID', 'Fecha', 'Actividad', 'Nombre', 'Minutos', 'Km', 'Resistencia/nivel', 'Pulso medio', 'RPE', 'Notas'],
  Comidas: ['ID', 'Fecha', 'Hora', 'Comida', 'kcal', 'Proteína g', 'Hidratos g', 'Grasa g', 'Alimentos'],
  Medidas: ['Fecha', 'Peso kg', 'Cintura cm', 'Pecho cm', 'Brazo cm', 'Muslo cm'],
  Salud: ['Fecha', 'Pasos', 'Sueño h', 'Pulso reposo', 'HRV ms', 'Kcal activas', 'Peso kg'],
  Perfil: ['Campo', 'Valor'],
  Piel: ['Fecha', 'Granos nuevos', 'Tipo', 'Duelen', 'Zonas', 'Factores', 'Notas', 'Actualizado'],
  Resumen: ['Tipo', 'Fecha', 'A', 'B']
};
const PERFIL = [['Edad', 'age'], ['Sexo', 'sex'], ['Altura cm', 'height'], ['Objetivo', 'goal'], ['Salud y limitaciones', 'health'], ['Nivel', 'level'],
  ['Material casa', 'eq.casa'], ['Material gym', 'eq.gym'], ['Material sin material', 'eq.nada'],
  ['Objetivo kcal', 't.kcal'], ['Objetivo proteína g', 't.p'], ['Objetivo hidratos g', 't.c'], ['Objetivo grasa g', 't.f'], ['Objetivo fuerza/semana', 't.wkS'], ['Objetivo carreras/semana', 't.wkR']];

// Fusiona con lo que ya hay en la hoja: un dispositivo desactualizado nunca borra lo que otro guardó.
function mergeData(d) {
  const del = JSON.parse(PROPS.getProperty('DELETED') || '{"workouts":[],"meals":[]}');
  const inc = d.deleted || {};
  ['workouts', 'meals', 'memory'].forEach(k => { del[k] = Array.from(new Set((del[k] || []).concat(inc[k] || []))).slice(-1000); });
  PROPS.setProperty('DELETED', JSON.stringify(del));
  let cur = null; try { cur = readAll(); } catch (e) { cur = null; }
  if (!cur) return d;
  const byId = (oldA, newA, gone) => { const m = {}, order = []; (oldA || []).concat(newA || []).forEach(x => { if (!x || !x.id) return; if (!(x.id in m)) order.push(x.id); m[x.id] = x; }); return order.filter(id => gone.indexOf(id) < 0).map(id => m[id]); };
  const out = Object.assign({}, d);
  out.workouts = byId(cur.workouts, d.workouts, del.workouts).sort((a, b) => String(a.date) < String(b.date) ? -1 : 1);
  out.meals = byId(cur.meals, d.meals, del.meals).sort((a, b) => (String(a.date) + (a.time || '')) < (String(b.date) + (b.time || '')) ? -1 : 1);
  const mt = {}; (cur.metrics || []).concat(d.metrics || []).forEach(x => { if (x && x.date) mt[x.date] = Object.assign({}, mt[x.date] || {}, x); });
  out.metrics = Object.keys(mt).sort().map(k => { const r = { date: k }; Object.keys(mt[k]).forEach(f => { const x = mt[k][f]; if (f !== 'date' && x !== '' && x != null && Number(x) !== 0) r[f] = x; }); return r; }).filter(r => Object.keys(r).length > 1);
  if (!Array.isArray(d.skin)) out.skin = cur.skin || [];
  else { const sk = {}; (cur.skin || []).forEach(x => { if (x && x.date) sk[x.date] = x; }); d.skin.forEach(x => { if (x && x.date && (!sk[x.date] || (Number(x.at) || 0) >= (Number(sk[x.date].at) || 0))) sk[x.date] = x; }); out.skin = Object.keys(sk).sort().map(k => sk[k]); }
  out.memory = Array.isArray(d.memory) ? byId(cur.memory, d.memory, del.memory) : (cur.memory || []);
  if (!d.profile) out.profile = cur.profile;
  if (!d.targets) out.targets = cur.targets;
  if (d.health == null) out.health = [];
  return out;
}
function writeAll(d) {
  d = mergeData(d);
  const ws = d.workouts || [], ent = [], car = [], act = [];
  ws.forEach(w => {
    const base = [w.id, w.date, w.location || '', w.title || ''];
    (w.exercises || []).forEach(e => (e.sets || []).forEach((s, i) =>
      ent.push(base.concat([w.type || '', e.name, e.en || '', (e.muscles || []).join(', '), e.type || 'reps', e.target || '', i + 1, s.reps, s.load || '', w.rpe || '', w.minutes || '', w.notes || '']))));
    if (w.act) { const a = w.act; act.push([w.id, w.date, a.kind || '', a.name || '', a.min || w.minutes || '', a.km || '', a.level == null ? '' : a.level, a.hr || '', w.rpe || '', w.notes || '']); }
    if (w.run) {
      const r = w.run;
      car.push(base.concat([r.km || '', r.min || '', r.hr || '', r.done ? 'sí' : 'no', (r.intervals || []).map(x => x.kind + ':' + x.sec).join(' '), w.rpe || '', w.minutes || '', w.notes || '']));
    }
  });
  put('Entrenos', ent);
  put('Carreras', car);
  put('Actividades', act);
  put('Comidas', (d.meals || []).map(m => [m.id, m.date, m.time, m.name, m.kcal, m.p, m.c, m.f, (m.items || []).map(it => it.name + ' ' + (it.g || 0) + 'g' + (it.kcal != null ? ' · ' + Math.round(it.kcal) + ' kcal P' + Math.round(it.p || 0) + ' C' + Math.round(it.c || 0) + ' G' + Math.round(it.f || 0) : '')).join('; ')]));
  put('Medidas', (d.metrics || []).map(m => [m.date, v(m.weight), v(m.waist), v(m.chest), v(m.arm), v(m.thigh)]));
  if (Array.isArray(d.memory)) put('Memoria', d.memory.map(x => [x.id, x.date || '', x.text || '']));
  if (Array.isArray(d.skin)) put('Piel', d.skin.map(x => [x.date, x.n, x.type || '', x.pain ? 'sí' : '', (x.zones || []).join(', '), (x.factors || []).join(', '), x.note || '', x.at || '']));
  upsertHealth(d.health || []);
  if (d.activeAt != null) writeActive(d.active, d.activeAt);
  if (d.chatAt != null) { const cc = readActive('Chat'); writeActive(mergeChat(cc.active, d.chat), Math.max(Number(d.chatAt) || 0, cc.activeAt + 1), 'Chat'); }
  if (d.templatesAt != null) writeActive(d.templates, d.templatesAt, 'Plantillas');
  const p = d.profile || {}, eq = p.equipment || {}, t = d.targets || {};
  const val = k => k.startsWith('eq.') ? eq[k.slice(3)] : k.startsWith('t.') ? t[k.slice(2)] : p[k];
  put('Perfil', PERFIL.map(([l, k]) => [l, v(val(k))]));
  writeSummary(d);
  const old = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Objetivos');
  if (old) SpreadsheetApp.getActiveSpreadsheet().deleteSheet(old);
}

// Resumen pequeño para el widget del iPhone: primera pestaña, se lee como CSV
function writeSummary(d) {
  const rows = [], kc = {}, day = ms => Utilities.formatDate(new Date(ms), TZ, 'yyyy-MM-dd'), now = Date.now();
  (d.meals || []).forEach(m => { const k = String(m.date).slice(0, 10); kc[k] = kc[k] || [0, 0]; kc[k][0] += Number(m.kcal) || 0; kc[k][1] += Number(m.p) || 0; });
  for (let i = 7; i >= -1; i--) { const k = day(now - i * 864e5), x = kc[k] || [0, 0]; rows.push(['dia', k, Math.round(x[0]), Math.round(x[1])]); }
  const t = d.targets || {};
  rows.push(['objetivo', '', Number(t.kcal) || 3000, Number(t.p) || 150]);
  rows.push(['semana', '', t.wkS === '' || t.wkS == null ? 4 : Number(t.wkS), t.wkR === '' || t.wkR == null ? 2 : Number(t.wkR)]);
  const from = day(now - 15 * 864e5);
  (d.workouts || []).forEach(w => { const k = String(w.date).slice(0, 10); if (k >= from) rows.push(['entreno', k, (w.exercises || []).length ? 1 : 0, (w.run && (w.run.done || w.run.km)) || w.act ? 1 : 0]); });
  const wt = (d.metrics || []).filter(m => Number(m.weight) > 0).sort((a, b) => a.date < b.date ? -1 : 1);
  if (wt.length) rows.push(['peso', wt[wt.length - 1].date, Number(wt[wt.length - 1].weight), wt.length > 1 ? Number(wt[0].weight) : '']);
  put('Resumen', rows);
  const ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName('Resumen');
  if (sh.getIndex() !== 1) { ss.setActiveSheet(sh); ss.moveActiveSheet(1); }
}

// Health Auto Export: {data:{metrics:[{name, units, data:[{date, qty}]}]}} → filas por día
function haeRows(metrics) {
  const map = { step_count: 'steps', active_energy: 'activeKcal', resting_heart_rate: 'restHR', heart_rate_variability: 'hrv', weight_body_mass: 'weight' };
  const days = {};
  (metrics || []).forEach(m => {
    const key = map[m.name]; if (!key) return;
    (m.data || []).forEach(d => {
      let q = d.qty != null ? d.qty : d.Avg; if (q == null || q === '') return; q = Number(q); if (!isFinite(q)) return;
      if (key === 'activeKcal' && /kj/i.test(m.units || '')) q = q / 4.184;
      if (key === 'weight' && /lb/i.test(m.units || '')) q = q * 0.4536;
      const date = String(d.date || '').slice(0, 10); if (!date) return;
      const r = days[date] = days[date] || { date: date };
      if (key === 'steps' || key === 'activeKcal') r[key] = (r[key] || 0) + q; else r[key] = q;
    });
  });
  return Object.keys(days).map(k => days[k]);
}
function upsertHealth(rows) {
  const sh = sheet('Salud'), cur = {};
  read('Salud').forEach(r => { cur[r['Fecha']] = r; });
  rows.forEach(x => {
    if (!x) return;
    const date = x.date ? day(x.date) : Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
    const r = cur[date] || { 'Fecha': date };
    const set = (col, val, fix) => { const n = num(val); if (n != null && n !== 0) r[col] = fix ? fix(n) : n; };
    const big = val => { if (val == null) return val; const m = String(val).match(/\d[\d.,]*/); return m ? m[0].replace(/[.,](?=\d{3}(\D|$))/g, '') : val; };
    set('Pasos', big(x.steps), Math.round); set('Sueño h', x.sleepH ?? x.sleep, sleepH); set('Pulso reposo', x.restHR, Math.round);
    set('HRV ms', x.hrv, Math.round); set('Kcal activas', big(x.activeKcal), Math.round); set('Peso kg', x.weight);
    ['Pasos', 'Pulso reposo', 'HRV ms', 'Kcal activas', 'Peso kg'].forEach(c => { if (r[c] === 0 || r[c] === '0') r[c] = ''; });
    cur[date] = r;
  });
  const out = Object.keys(cur).sort().filter(k => H.Salud.some(c => c !== 'Fecha' && cur[k][c] !== '' && cur[k][c] != null && Number(cur[k][c]) !== 0)).map(k => H.Salud.map(c => v(cur[k][c])));
  put('Salud', out);
}
function sleepH(n) { return n > 1440 ? +(n / 3600).toFixed(2) : n > 24 ? +(n / 60).toFixed(2) : +n.toFixed(2); }

/* ---------- leer ---------- */
function readAll() {
  const byId = {}, order = [];
  const wk = (r) => {
    if (!byId[r['ID']]) { byId[r['ID']] = { id: r['ID'], date: r['Fecha'], location: r['Lugar'], title: r['Sesión'], exercises: [] }; order.push(r['ID']); }
    return byId[r['ID']];
  };
  read('Entrenos').forEach(r => {
    const w = wk(r); w.type = r['Tipo sesión']; w.rpe = num(r['RPE']); w.minutes = num(r['Minutos']); w.notes = r['Notas'];
    let e = w.exercises[w.exercises.length - 1];
    if (!e || e.name !== r['Ejercicio'] || Number(r['Serie']) === 1) {
      e = { name: r['Ejercicio'], en: r['Nombre EN'], muscles: String(r['Músculos'] || '').split(',').map(s => s.trim()).filter(Boolean), type: r['Tipo'] || 'reps', target: r['Objetivo'], sets: [] };
      w.exercises.push(e);
    }
    e.sets.push({ reps: r['Reps/seg'] === '' ? '' : String(r['Reps/seg']), load: String(r['Carga'] || ''), done: true });
  });
  read('Carreras').forEach(r => {
    const w = wk(r), km = num(r['Km']);
    w.run = km ? { done: true, km: km, min: num(r['Minutos']), hr: num(r['FC media']) }
      : { done: String(r['Completada']).toLowerCase().startsWith('s'), title: 'Carrera', min: num(r['Minutos']), hr: num(r['FC media']), intervals: String(r['Intervalos'] || '').split(' ').filter(Boolean).map(s => { const q = s.split(':'); return { kind: q[0], sec: Number(q[1]) }; }) };
    if (km) { w.source = 'watch'; w.type = 'carrera'; } else if (!w.run.intervals.length) { w.type = 'carrera'; if (w.title === '' || w.title == null) w.title = 'Carrera'; }
    if (w.rpe == null) w.rpe = num(r['RPE']); if (w.minutes == null) w.minutes = num(r['Minutos sesión']); if (!w.notes) w.notes = r['Notas'];
  });
  read('Actividades').forEach(r => {
    const w = wk(r), lv = r['Resistencia/nivel'];
    const AN = { eliptica: 'Elíptica', bici: 'Bici', caminar: 'Caminar', remo: 'Remo', nadar: 'Natación', otra: 'Otra' };
    w.title = String(r['Nombre'] || '') || AN[r['Actividad']] || String(r['Actividad'] || 'Actividad'); w.location = '';
    w.type = 'cardio'; w.act = { kind: String(r['Actividad'] || 'otra'), name: String(r['Nombre'] || ''), min: num(r['Minutos']), km: num(r['Km']), level: lv === '' ? '' : (num(lv) == null ? String(lv) : num(lv)), hr: num(r['Pulso medio']) };
    w.minutes = num(r['Minutos']); w.rpe = num(r['RPE']); w.notes = r['Notas'] || ''; w.source = 'manual';
  });
  const meals = read('Comidas').map(r => ({ id: r['ID'] || ('m' + Math.random().toString(36).slice(2)), date: r['Fecha'], time: r['Hora'], name: r['Comida'], kcal: num(r['kcal']) || 0, p: num(r['Proteína g']) || 0, c: num(r['Hidratos g']) || 0, f: num(r['Grasa g']) || 0,
    items: String(r['Alimentos'] || '').split(';').map(s => s.trim()).filter(Boolean).map(s => { const m = s.match(/^(.*)\s(\d+(?:[.,]\d+)?)g(?: · (\d+) kcal P(\d+) C(\d+) G(\d+))?$/); if (!m) return { name: s, g: 0 }; const o = { name: m[1], g: num(m[2]) }; if (m[3] != null) { o.kcal = num(m[3]); o.p = num(m[4]); o.c = num(m[5]); o.f = num(m[6]); } return o; }) }));
  const metrics = read('Medidas').map(r => clean({ date: r['Fecha'], weight: num(r['Peso kg']), waist: num(r['Cintura cm']), chest: num(r['Pecho cm']), arm: num(r['Brazo cm']), thigh: num(r['Muslo cm']) }));
  const health = read('Salud').map(r => clean({ date: r['Fecha'], steps: num(r['Pasos']), sleepH: num(r['Sueño h']), restHR: num(r['Pulso reposo']), hrv: num(r['HRV ms']), activeKcal: num(r['Kcal activas']), weight: num(r['Peso kg']) }));
  const skin = read('Piel').map(r => ({ date: day(r['Fecha']), n: num(r['Granos nuevos']) || 0, type: String(r['Tipo'] || ''), pain: String(r['Duelen']).toLowerCase().startsWith('s'), zones: String(r['Zonas'] || '').split(',').map(x => x.trim()).filter(Boolean), factors: String(r['Factores'] || '').split(',').map(x => x.trim()).filter(Boolean), note: String(r['Notas'] || ''), at: num(r['Actualizado']) || 0 }));
  const pf = {}; read('Perfil').forEach(r => { pf[r['Campo']] = r['Valor']; });
  const profile = { equipment: {} }, targets = {};
  PERFIL.forEach(([l, k]) => { const x = pf[l]; if (x === undefined || x === '') return; if (k.startsWith('eq.')) profile.equipment[k.slice(3)] = String(x); else if (k.startsWith('t.')) targets[k.slice(2)] = num(x); else profile[k] = (k === 'age' || k === 'height') ? num(x) : String(x); });
  const act = readActive(), chat = readActive('Chat'), tpl = readActive('Plantillas');
  const deleted = JSON.parse(PROPS.getProperty('DELETED') || '{"workouts":[],"meals":[]}');
  const memory = read('Memoria').map(r => ({ id: String(r['ID'] || ''), date: day(r['Fecha']), text: String(r['Dato'] || '') })).filter(x => x.id && x.text);
  return { memory: memory, deleted: deleted, workouts: order.map(id => byId[id]), meals: meals, metrics: metrics, health: health, profile: profile, targets: targets, active: act.active, activeAt: act.activeAt, chat: chat.active, chatAt: chat.activeAt, templates: tpl.active || [], templatesAt: tpl.activeAt, skin: skin };
}

/* ---------- entreno en curso (para seguirlo en otro dispositivo) ---------- */
function writeActive(a, at, name) {
  at = Number(at) || 0; name = name || 'En curso';
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.hideSheet(); }
  const cur = Number(sh.getRange('B1').getValue()) || 0;
  if (at < cur) return;                       // ya hay un estado más reciente de otro dispositivo
  const json = a ? JSON.stringify(a) : '';
  if (json.length > 49000) return;
  sh.getRange('A1:B1').setNumberFormat('@').setValues([[json, String(at)]]);
}
// Chat: une los mensajes de todos los dispositivos (por id) en vez de quedarse con el último que escribió
function chatKey(x) { return x.id || ('h' + x.role + ':' + String(x.content || '').slice(0, 300)); }
function mergeChat(a, b) {
  const m = {}, order = [];
  (a || []).concat(b || []).forEach(x => { if (!x || !x.role) return; const k = chatKey(x); if (!m[k]) { m[k] = x; order.push(k); } });
  const all = order.map(k => m[k]).map((x, i) => ({ x, i })).sort((p, q) => ((p.x.ts || 0) - (q.x.ts || 0)) || (p.i - q.i)).map(p => p.x);
  const out = []; let n = 0;
  for (let i = all.length - 1; i >= 0 && out.length < 60; i--) { n += String(all[i].content || '').length + 80; if (n > 45000) break; out.unshift(all[i]); }
  return out;
}
function readActive(name) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name || 'En curso');
  if (!sh) return { active: null, activeAt: 0 };
  const row = sh.getRange('A1:B1').getValues()[0];
  try { return { active: row[0] ? JSON.parse(row[0]) : null, activeAt: Number(row[1]) || 0 }; } catch (e) { return { active: null, activeAt: 0 }; }
}

/* ---------- utilidades ---------- */
function sheet(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); }
  return sh;
}
function put(name, rows) {
  const sh = sheet(name), head = H[name];
  sh.clearContents();
  sh.getRange(1, 1, Math.max(1, rows.length + 1), head.length).setNumberFormat('@');
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
  if (rows.length) sh.getRange(2, 1, rows.length, head.length).setValues(rows.map(r => r.map(x => x == null ? '' : String(x))));
  sh.setFrozenRows(1);
}
function read(name) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return [];
  const vals = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues(), head = vals[0];
  return vals.slice(1).filter(r => r.some(x => x !== '')).map(r => { const o = {}; head.forEach((h, i) => { let x = r[i]; if (x instanceof Date) x = (h === 'Hora') ? Utilities.formatDate(x, TZ, 'HH:mm') : Utilities.formatDate(x, TZ, h === 'Fecha' && name.match(/Entrenos|Carreras|Actividades/) ? "yyyy-MM-dd'T'HH:mm:ss" : 'yyyy-MM-dd'); o[h] = x; }); return o; });
}
function day(x) { return x instanceof Date ? Utilities.formatDate(x, TZ, 'yyyy-MM-dd') : String(x).slice(0, 10); }
function num(x) { if (x === '' || x == null) return null; let t = String(x).trim(); if (/^\d{1,3}(\.\d{3})+$/.test(t)) t = t.replace(/\./g, ''); const n = parseFloat(t.replace(',', '.')); return isNaN(n) ? null : n; }
function v(x) { return x == null ? '' : x; }
function clean(o) { Object.keys(o).forEach(k => { if (o[k] == null) delete o[k]; }); return o; }
function stamp() { const n = Date.now(); PROPS.setProperty('UPDATED', String(n)); }
function legacy() {
  const it = DriveApp.getFilesByName('forja-backup.json');
  if (!it.hasNext()) return null;
  try { return JSON.parse(it.next().getBlob().getDataAsString()); } catch (e) { return null; }
}
function hasData() { return !!SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Perfil') || !!legacy(); }
function cleanupOld() {
  if (PROPS.getProperty('CLEANED')) return;
  const it = DriveApp.getFilesByName('forja-backup.json');
  while (it.hasNext()) it.next().setTrashed(true);
  PROPS.setProperty('CLEANED', '1');
}
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
