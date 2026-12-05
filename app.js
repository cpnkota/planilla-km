/* Planilla de Km - CCT Camioneros (homologado 22/01/2024 EX-2023-144708712-APN-ATR#MT)
   App local-first: los datos quedan en el dispositivo; se exporta un Excel para el estudio. */
'use strict';
{
const VER = 1;
const KEY = 'planillaKm.v1';
const APPV = '16 (05/12/2026)';
const isAndroid = () => /android/i.test(navigator.userAgent);
const CCT = 'CONVENCION COLECTIVA DE TRABAJO Convenio Homologado el 22 de Enero de 2024 - EX - 2023 - 144708712 - APN - ATR#MT';
const FER_DEF = ['2026-01-01','2026-02-16','2026-02-17','2026-03-24','2026-04-02','2026-04-03','2026-05-01','2026-05-25','2026-06-15','2026-06-20','2026-07-09','2026-08-17','2026-10-12','2026-11-09','2026-11-23','2026-12-08','2026-12-25'];
const DIA_ENTREGA = 2; // día del mes siguiente para enviar la planilla (coincide con el control del estudio)
const CLD = 'Conductor larga distancia';
const MESES = ['enero','febrero','marzo','abril','mayo','junio','julio','agosto','septiembre','octubre','noviembre','diciembre'];
const R_KM = 0.000084;     // 0,0084% del salario por km (arts. 32.2 y 32.3)
const P_VIAT = 0.054002;   // 32.5 a) viáticos por día de permanencia
const P_SP = 0.028306;     // 32.5 b) régimen especial (simple presencia), remunerativo
const P_CRU = 0.0373, P_CRU_TF = 0.0425; // 38.1 a) y b)

/* ---------- utilidades ---------- */
const $ = s => document.querySelector(s);
const esc = v => String(v ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const num = v => { const n = parseFloat(String(v ?? '').replace(',', '.')); return isFinite(n) ? n : 0; };
const blank = v => v === null || v === undefined || v === '';
const pad = n => String(n).padStart(2, '0');
const ymd = d => d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate());
const dmy = s => s ? s.slice(8, 10) + '/' + s.slice(5, 7) + '/' + s.slice(0, 4) : '';
const parse = (f, h) => f ? new Date(f + 'T' + (h || '00:00')) : null;
const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
const fmt = (n, d = 0) => Number(n || 0).toLocaleString('es-AR', {minimumFractionDigits: d, maximumFractionDigits: d});
const money = n => '$ ' + fmt(n, 2);
const perLabel = p => { const [y, m] = p.split('-'); return MESES[+m - 1] + ' ' + y; };
const perShift = (p, k) => { const [y, m] = p.split('-').map(Number); const d = new Date(y, m - 1 + k, 1); return d.getFullYear() + '-' + pad(d.getMonth() + 1); };
const norm = s => String(s || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^a-z0-9]/g, '');
const cuitOk = c => { const s = String(c || '').replace(/\D/g, ''); if (s.length !== 11) return false; const w = [5,4,3,2,7,6,5,4,3,2]; let t = 0; for (let i = 0; i < 10; i++) t += +s[i] * w[i]; let v = 11 - (t % 11); if (v === 11) v = 0; if (v === 10) v = 9; return v === +s[10]; };

function toast(msg) { const t = $('#toast'); t.textContent = msg; t.style.display = 'block'; clearTimeout(toast.h); toast.h = setTimeout(() => t.style.display = 'none', 2600); }

/* ---------- almacenamiento local ---------- */
let S;
function load() {
  try { S = JSON.parse(localStorage.getItem(KEY) || 'null'); } catch (e) { S = null; }
  if (!S) S = {v: VER, modo: null, empresa: null, choferes: [], planillas: {}, feriados: FER_DEF.slice(), estudio: {imports: {}, salarios: {}, divisor: 24}, ultimoBackup: null};
  S.estudio = S.estudio || {imports: {}, salarios: {}, divisor: 24};
  S.feriados = S.feriados || FER_DEF.slice();
  S.estudio.escalas = S.estudio.escalas || {}; S.estudio.codigos = S.estudio.codigos || {}; S.estudio.baseKm = S.estudio.baseKm || 'cld';
  Object.entries(S.estudio.salarios || {}).forEach(([p, v]) => { if (num(v) && !(S.estudio.escalas[p] && S.estudio.escalas[p][CLD])) (S.estudio.escalas[p] = S.estudio.escalas[p] || {})[CLD] = v; }); S.estudio.salarios = {};
  S.envios = S.envios || {}; S.historial = S.historial || {};
  if (S.empresa && !S.empresa.alta) S.empresa.alta = Date.now();
  const u = urlEstudio();
  if (u) { S.estudioEmail = u; if (S.empresa && !S.empresa.estudioEmail) S.empresa.estudioEmail = u; }
  try { const q = new URLSearchParams(location.search), eu = q.get('envio'), ec = q.get('clave'); if (eu && urlEnvioOk(eu) && ec) S.envio = {url: eu.trim(), clave: ec.trim()}; } catch (e) {}
}
// solo se aceptan scripts de Google (o el servidor local de pruebas): nadie puede desviar los datos a otro sitio con un link armado
const urlEnvioOk = u => /^https:\/\/script\.google\.com\/macros\/s\/[\w-]+\/exec$/.test(String(u || '').trim()) || (location.hostname === 'localhost' && /^http:\/\/localhost:\d+\//.test(u));
const envioAuto = () => S.envio && urlEnvioOk(S.envio.url) && S.envio.clave;
const b64 = blob => new Promise((ok, ko) => { const r = new FileReader(); r.onload = () => ok(String(r.result).split(',')[1]); r.onerror = ko; r.readAsDataURL(blob); });
const mailOk = m => /^[^\s@<>"']+@[^\s@<>"']+\.[^\s@<>"']+$/.test(String(m || ''));
function urlEstudio() { try { const m = new URLSearchParams(location.search).get('estudio'); return mailOk(m) ? m.trim() : ''; } catch (e) { return ''; } }
const mailEstudio = () => (S.empresa && S.empresa.estudioEmail) || S.estudioEmail || '';
function save() {
  try { localStorage.setItem(KEY, JSON.stringify(S)); }
  catch (e) { toast('No se pudo guardar en el dispositivo. Exportá una copia de seguridad.'); }
}
if (navigator.storage && navigator.storage.persist) navigator.storage.persist().catch(() => {});

/* ---------- cálculos del convenio ---------- */
function recWin(day, fer) { // ventana de recargo 100% de un día (art. 32.2)
  const k = ymd(day), dow = day.getDay();
  const d0 = new Date(day.getFullYear(), day.getMonth(), day.getDate());
  const d1 = new Date(day.getFullYear(), day.getMonth(), day.getDate() + 1);
  if (fer.has(k) || dow === 0) return [d0, d1];
  if (dow === 6) return [new Date(d0.getFullYear(), d0.getMonth(), d0.getDate(), 13), d1];
  return null;
}
function eachDay(s, l, fn) { // recorre los días entre s y l con el tramo de cada día
  let d = new Date(s.getFullYear(), s.getMonth(), s.getDate());
  while (d < l) {
    const n = new Date(d.getFullYear(), d.getMonth(), d.getDate() + 1);
    const a = s > d ? s : d, b = l < n ? l : n;
    if (b > a) fn(d, a, b);
    d = n;
  }
}
function calc(pl, chofer, fer) {
  fer = fer instanceof Set ? fer : new Set(fer || []);
  const base = norm(chofer && chofer.base);
  // sin hora se toma el mediodía para ordenar y medir esperas; el recargo y los km por día se reparten por fecha
  const v = (pl.viajes || []).map(x => ({...x, s: parse(x.sf, x.sh || '12:00'), l: parse(x.lf, x.lh || '12:00'), full: !!(x.sh && x.lh)}))
    .sort((a, b) => (a.s || 0) - (b.s || 0));
  const warns = [];
  const days = {};
  v.forEach((r, i) => {
    r.n = i + 1;
    r.kmN = num(r.km);
    const dur = r.s && r.l ? r.l - r.s : 0;
    const fechas = [];
    if (r.sf && r.lf) for (let d = parse(r.sf), e = parse(r.lf); d <= e && fechas.length < 62; d = new Date(d.getFullYear(), d.getMonth(), d.getDate() + 1)) fechas.push(d);
    if (!r.sf || !r.lf) warns.push(`Viaje ${r.n}: falta la fecha de salida o de llegada.`);
    if (r.s && r.l && dur < 0) warns.push(`Viaje ${r.n}: la llegada es anterior a la salida.`);
    if (!r.kmN) warns.push(`Viaje ${r.n}: sin km recorridos.`);
    if (r.s && pl.periodo && r.sf.slice(0, 7) !== pl.periodo) warns.push(`Viaje ${r.n}: la salida (${dmy(r.sf)}) no es del período.`);
    if (r.full && dur > 0 && r.kmN / (dur / 36e5) > 90) warns.push(`Viaje ${r.n}: promedio de ${fmt(r.kmN / (dur / 36e5))} km/h, revisar km u horarios.`);
    if (!blank(r.oi) && !blank(r.of)) { const od = num(r.of) - num(r.oi); if (od <= 0) warns.push(`Viaje ${r.n}: el odómetro de llegada no es mayor que el de salida.`); else if (Math.abs(od - r.kmN) > Math.max(5, r.kmN * .05)) warns.push(`Viaje ${r.n}: los km cargados (${fmt(r.kmN)}) no coinciden con el odómetro (${fmt(od)}).`); }
    (pl.licencias || []).forEach(L => { if (r.sf && r.lf && L.d && L.h && r.sf <= L.h && r.lf >= L.d) warns.push(`Viaje ${r.n}: coincide con ${String(L.tipo || 'licencia').toLowerCase()} del ${dmy(L.d)} al ${dmy(L.h)}.`); });
    const prev = v[i - 1];
    if (prev && prev.l && r.s && (r.full && prev.full ? r.s < prev.l : r.sf < prev.lf)) warns.push(`Viaje ${r.n}: empieza antes de que termine el viaje ${prev.n}.`);
    // km al 100%: proporción del tiempo de viaje en sábado desde las 13, domingo o feriado nacional
    let ov = 0; r.sabSinHora = false;
    if (r.full && dur > 0) { eachDay(r.s, r.l, (d, a, b) => { const w = recWin(d, fer); if (w) { const x = Math.max(a, w[0]), y = Math.min(b, w[1]); if (y > x) ov += y - x; } }); r.km100Auto = Math.round(r.kmN * ov / dur); }
    else if (r.full) r.km100Auto = r.s && recWin(r.s, fer) && r.s >= recWin(r.s, fer)[0] ? r.kmN : 0;
    else { // sin horas: domingos y feriados completos; el sábado no se puede dividir en antes/después de las 13
      let k = 0; fechas.forEach(d => { const ff = fer.has(ymd(d)) || d.getDay() === 0; if (ff) k++; else if (d.getDay() === 6) r.sabSinHora = true; });
      r.km100Auto = fechas.length ? Math.round(r.kmN * k / fechas.length) : 0;
    }
    r.km100C = blank(r.km100) ? r.km100Auto : num(r.km100);
    if (r.sabSinHora && blank(r.km100)) warns.push(`Viaje ${r.n}: incluye sábado y no tiene hora, así que no se calculó recargo del 100% por ese día. Si manejó después de las 13 h, cargalo en "Km al 100%".`);
    if (r.km100C > r.kmN) warns.push(`Viaje ${r.n}: km al 100% mayores que los km recorridos.`);
    // km por día trabajado (para la garantía de 350 km/día del art. 32.3)
    const add = (k, km) => { const o = days[k] = days[k] || {km: 0, cord: false, first: i}; o.km += km; if (r.cord) o.cord = true; };
    if (r.full && dur > 0) eachDay(r.s, r.l, (d, a, b) => add(ymd(d), r.kmN * (b - a) / dur));
    else if (fechas.length) fechas.forEach(d => add(ymd(d), r.kmN / fechas.length));
  });
  v.forEach(r => r.viat = r.kmN);
  let diasTrab = 0;
  Object.values(days).forEach(o => { diasTrab++; const min = o.cord ? 700 : 350; if (o.km < min) v[o.first].viat += min - o.km; });
  v.forEach(r => r.viat = Math.round(r.viat));
  // control de descarga: no más de uno por día (art. 35)
  const cdd = new Set();
  v.forEach(r => { r.cdC = 0; if (r.cd) { const k = r.lf || r.sf; if (cdd.has(k)) warns.push(`Viaje ${r.n}: ya hay un control de descarga el ${dmy(k)} (máximo uno por día).`); else { cdd.add(k); r.cdC = 1; } } });
  // permanencia fuera de residencia (art. 32.5): por 24 h o fracción mayor de 12 h, pasadas las primeras 12 h de inactividad
  v.forEach((r, i) => {
    let auto = 0; const nx = v[i + 1];
    r.enBase = !!base && norm(r.la) === base;
    if (r.l && nx && nx.s && !r.enBase) {
      const H = (nx.s - r.l) / 36e5;
      if (H > 12) { const rest = H - 12; auto = Math.floor(rest / 24) + ((rest % 24) > 12 ? 1 : 0); }
    }
    r.permAuto = auto;
    r.permC = blank(r.perm) ? auto : num(r.perm);
    r.cruC = Math.max(0, Math.round(num(r.cruces)));
    if (r.cruC > 2) warns.push(`Viaje ${r.n}: ${r.cruC} cruces de frontera en un solo viaje, revisar.`);
    if (r.cruTF && !r.cruC) warns.push(`Viaje ${r.n}: marcado como cruce por Chile/Tierra del Fuego pero sin cruces cargados.`);
  });
  const anio = pl.periodo && pl.periodo.slice(0, 4);
  if (v.length && anio && ![...fer].some(f => String(f).startsWith(anio))) warns.push(`No hay feriados nacionales de ${anio} cargados: el recargo del 100% solo se calculó por sábados y domingos. Cargalos en Menú › Feriados nacionales.`);
  if (!base && v.length) warns.push('El chofer no tiene cargada su residencia habitual: la permanencia fuera de residencia se calcula sin descontar los regresos a casa.');
  const T = {viajes: v.length, km: 0, km100: 0, viat: 0, cd: 0, perm: 0, cru: 0, diasTrab};
  v.forEach(r => { T.km += r.kmN; T.km100 += r.km100C; T.viat += r.viat; T.cd += r.cdC; T.perm += r.permC; T.cru += r.cruC; });
  return {rows: v, T, warns};
}
// conceptos a liquidar: [etiqueta, importe, carácter, clave, cantidad, unidad]
const CONC = [
  ['km', 'Adicional por km recorrido (32.2)', 'Remunerativo', 'km'],
  ['km100', 'Recargo 100% km sáb./dom./feriado (32.2)', 'Remunerativo', 'km'],
  ['viat', 'Viático por km, mín. 350 km/día (32.3)', 'No remunerativo (art. 39)', 'km'],
  ['cd', 'Control de descarga, 1 jornal (35)', 'Remunerativo', 'jornales'],
  ['permA', 'Permanencia f/residencia: viáticos (32.5 a)', 'No remunerativo (art. 39)', 'días'],
  ['permB', 'Simple presencia (32.5 b)', 'Remunerativo', 'días'],
  ['cru', 'Cruce de frontera (38.1)', 'No remunerativo (art. 39)', 'cruces']
];
function valuar(c, S0, div) {
  const J = S0 / (div || 24), T = c.T || {};
  let permA = 0, permB = 0, cru = 0;
  (c.rows || []).forEach(r => { const f = r.sur ? 1.2 : 1; permA += r.permC * P_VIAT * S0 * f; permB += r.permC * P_SP * S0 * f; cru += r.cruC * (r.cruTF ? P_CRU_TF : P_CRU) * S0; });
  const imp = {km: T.km * R_KM * S0, km100: T.km100 * R_KM * S0, viat: T.viat * R_KM * S0, cd: T.cd * J, permA, permB, cru};
  const cant = {km: T.km, km100: T.km100, viat: T.viat, cd: T.cd, permA: T.perm, permB: T.perm, cru: T.cru};
  return CONC.map(([k, lab, car, u]) => [lab, imp[k], car, k, cant[k], u]);
}
// escala salarial del estudio por período y categoría; si el mes no tiene valores, rige la última cargada
function escalaDe(p) {
  const E = S.estudio.escalas || {};
  const ps = Object.keys(E).filter(x => x <= p && Object.values(E[x] || {}).some(v => num(v) > 0)).sort();
  const desde = ps.pop();
  return {vals: desde ? E[desde] : {}, desde};
}
const catDe = c => (c && c.categoria) || CLD;
function salarioDe(c, p) {
  const v = escalaDe(p).vals, cld = num(v[CLD]);
  return S.estudio.baseKm === 'categoria' ? (num(v[catDe(c)]) || cld) : cld;
}

/* ---------- estado de navegación ---------- */
let per = (() => { const d = new Date(); return d.getFullYear() + '-' + pad(d.getMonth() + 1); })();
let view = {v: 'home'};
const fer = () => new Set(S.feriados);
const plKey = (p, cid) => p + '|' + cid;
const getPl = (p, cid, create) => { const k = plKey(p, cid); if (!S.planillas[k] && create) { const ch = S.choferes.find(c => c.id === cid); S.planillas[k] = {periodo: p, cid, numero: '', patente: ch ? ch.patente : '', viajes: [], estado: 'abierta'}; } return S.planillas[k]; };
const chof = id => S.choferes.find(c => c.id === id);

function go(v) { view = v; render(); window.scrollTo(0, 0); }

/* ---------- instalación (acceso directo en el celular) ---------- */
let bip = null;
window.addEventListener('beforeinstallprompt', e => { e.preventDefault(); bip = e; render(); });
window.addEventListener('appinstalled', () => { bip = null; S.instalada = true; save(); render(); toast('App instalada: buscá el ícono "Planilla Km" en tu celular'); });
const standalone = () => (window.matchMedia && matchMedia('(display-mode: standalone)').matches) || navigator.standalone === true;
const isIOS = () => /iphone|ipad|ipod/i.test(navigator.userAgent) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);
const isMobile = () => isIOS() || /android/i.test(navigator.userAgent);
function installBanner() {
  if (standalone() || (S.noInstalarHasta && Date.now() < S.noInstalarHasta)) return '';
  if (!bip && !isMobile()) return '';
  let pasos;
  if (bip) pasos = '<div class="btns"><button class="btn org" data-a="instalar">Instalar en mi celular</button><button class="btn" data-a="instalar-no">Ahora no</button></div>';
  else if (isIOS()) pasos = (/crios|fxios|edgios/i.test(navigator.userAgent) ? '<p>Abrí este link en <b>Safari</b> (en iPhone solo Safari permite crear el acceso directo).</p>' : '') +
    '<ol style="margin:6px 0 0;padding-left:20px"><li>Tocá el botón <b>Compartir</b> (cuadrado con flecha ↑) en la barra de Safari.</li><li>Elegí <b>Agregar a inicio</b>.</li><li>Tocá <b>Agregar</b>. Después abrí siempre la app desde ese ícono.</li></ol><div class="btns"><button class="btn" data-a="instalar-no">Ya lo hice / Ahora no</button></div>';
  else pasos = '<ol style="margin:6px 0 0;padding-left:20px"><li>Tocá los <b>tres puntos ⋮</b> arriba a la derecha de Chrome.</li><li>Elegí <b>Instalar aplicación</b> o <b>Agregar a pantalla principal</b>.</li></ol><div class="btns"><button class="btn" data-a="instalar-no">Ya lo hice / Ahora no</button></div>';
  return `<div class="card inst"><b>Poné la app en la pantalla de tu celular</b><div class="mut">Queda un ícono "Planilla Km" para abrirla directo, como cualquier aplicación.</div>${pasos}</div>`;
}

/* ---------- pantallas ---------- */
function topbar(title, sub, back, menu) {
  return `<div class="top">${back ? `<button class="ib" data-a="${back}" aria-label="Volver">‹</button>` : ''}<div class="grow"><h1>${esc(title)}</h1>${sub ? `<div class="sub">${esc(sub)}</div>` : ''}</div>${menu ? `<button class="ib" data-a="menu" aria-label="Menú">☰</button>` : ''}</div>`;
}
function perBar() { return `<div class="per"><button class="ib" data-a="per-1" aria-label="Mes anterior">‹</button><b>${esc(perLabel(per))}</b><button class="ib" data-a="per+1" aria-label="Mes siguiente">›</button></div>`; }

function render() {
  const A = $('#app');
  if (!S.modo) return A.innerHTML = vInicio();
  if (S.modo === 'empleador' && !S.empresa) return A.innerHTML = vEmpresa(true);
  const f = {mis: vMis, home: S.modo === 'estudio' ? vEstudio : vHome, planilla: vPlanilla, empresa: () => vEmpresa(false), chofer: vChofer, ajustes: vAjustes, ver: vVerImport}[view.v] || vHome;
  A.innerHTML = f();
}

function vInicio() {
  return topbar('Planilla de Km', 'CCT Camioneros - registro mensual de kilómetros') + `<main>
  ${installBanner()}
  <div class="card"><h2>¿Quién va a usar este celular?</h2>
  <p class="mut">La información queda guardada en este dispositivo. Al cerrar el mes se envía un archivo Excel al estudio.</p>
  <div class="btns"><button class="btn pri" data-a="modo-empleador">Soy el empleador</button><button class="btn" data-a="modo-estudio">Soy el estudio contable</button></div></div>
  <div class="card"><b>¿Ya tenías datos en otro celular?</b><p class="mut">Restaurá la copia de seguridad (.json) que exportaste.</p><button class="btn w" data-a="restore">Restaurar copia</button></div></main>`;
}

function vEmpresa(first) {
  const e = S.empresa || {};
  return topbar(first ? 'Datos del empleador' : 'Empleador', '', first ? '' : 'home') + `<main><form class="card" id="fEmp">
  <label for="eRaz">Nombre de la firma empleadora o empleador</label><input id="eRaz" name="razon" required value="${esc(e.razon)}" autocomplete="organization">
  <label for="eCuit">CUIT</label><input id="eCuit" name="cuit" inputmode="numeric" required value="${esc(e.cuit)}" placeholder="30-12345678-9">
  <label for="eDom">Domicilio (opcional)</label><input id="eDom" name="dom" value="${esc(e.dom)}">
  <label for="eEst">Email del estudio contable</label><input id="eEst" name="estudioEmail" type="text" inputmode="email" autocapitalize="off" autocorrect="off" spellcheck="false" autocomplete="email" value="${esc(e.estudioEmail || S.estudioEmail || '')}" placeholder="estudio@ejemplo.com">
  <div class="hint">A este correo se envía la planilla de cada mes.</div>
  <label for="eDia">Día del mes siguiente para enviar la planilla al estudio</label><input id="eDia" name="diaEntrega" inputmode="numeric" value="${esc(e.diaEntrega || DIA_ENTREGA)}">
  <div class="hint">Lo acuerda el estudio. Desde el día 1 la app te recuerda cerrar y enviar el mes anterior.</div>
  <label for="eMio">Mi email (opcional, para mandarme una copia)</label><input id="eMio" name="miEmail" type="text" inputmode="email" autocapitalize="off" autocorrect="off" spellcheck="false" autocomplete="email" value="${esc(e.miEmail || '')}">
  <div class="btns"><button class="btn pri" type="submit">Guardar</button></div></form>
  ${first ? '<p class="mut">Podés cambiar estos datos cuando quieras desde el menú.</p>' : ''}</main>`;
}

function vHome() {
  const e = S.empresa;
  const act = S.choferes.filter(c => c.activo !== false);
  const items = act.map(c => {
    const pl = getPl(per, c.id);
    const r = pl ? calc(pl, c, fer()) : null;
    const st = !pl || !pl.viajes.length ? '<span class="chip no">Sin cargar</span>' : pl.estado === 'cerrada' ? '<span class="chip ok">Cerrada</span>' : '<span class="chip wa">En carga</span>';
    return `<div class="card" data-a="open" data-id="${esc(c.id)}" role="button" tabindex="0"><div class="chof"><div><div class="n">${esc(c.nombre)}</div><div class="mut">Patente ${esc(c.patente || '-')} · ${r ? r.T.viajes : 0} viajes · ${fmt(r ? r.T.km : 0)} km</div><div class="go">${pl && pl.estado === 'cerrada' ? 'Ver planilla ›' : 'Cargar viajes ›'}</div>${r && r.warns.length ? `<div class="mut" style="color:var(--warn)">${r.warns.length} aviso${r.warns.length > 1 ? 's' : ''} para revisar</div>` : ''}</div>${st}</div></div>`;
  }).join('');
  const done = act.filter(c => { const p = getPl(per, c.id); return p && p.estado === 'cerrada'; }).length;
  const hoy = new Date(), cur = hoy.getFullYear() + '-' + pad(hoy.getMonth() + 1), prevP = perShift(cur, -1);
  // recordatorio de cierre: desde el día 1, el mes anterior hasta que se envíe
  const [cy, cm] = cur.split('-').map(Number), iniCur = new Date(cy, cm - 1, 1).getTime();
  const prevConViajes = act.some(c => { const p = getPl(prevP, c.id); return p && p.viajes.length; });
  const recPrev = act.length && !S.envios[prevP] && (prevConViajes || (e.alta && e.alta < iniCur)) ? vencEnvio(prevP) : null;
  const atras = estadoMeses().filter(m => m.pendiente && m.per < cur && !(recPrev && m.per === prevP));
  const sinViajes = per <= cur ? act.filter(c => { const p = getPl(per, c.id); return !p || !p.viajes.length; }) : [];
  const sinFirma = {}; Object.values(S.planillas).forEach(p => { const c = chof(p.cid); if (c && c.activo !== false && p.estado === 'cerrada' && p.viajes.length && S.envios[p.periodo] && !p.firmada) sinFirma[p.periodo] = (sinFirma[p.periodo] || 0) + 1; });
  const venc = vencEnvio(per), vencido = !S.envios[per] && Date.now() > venc;
  const old = !S.ultimoBackup || (Date.now() - S.ultimoBackup) > 30 * 864e5;
  return topbar(e.razon, 'CUIT ' + e.cuit, '', true) + perBar() + `<main>
  ${installBanner()}
  ${old ? `<div class="card warns"><b>Hacé una copia de seguridad.</b> <span class="mut">Los datos están solo en este celular.</span><div class="btns"><button class="btn" data-a="backup">Exportar copia</button></div></div>` : ''}
  ${recPrev ? `<div class="card warns" style="border-left-color:${Date.now() > recPrev ? 'var(--bad)' : 'var(--org)'}"><b>Cerrá y enviá ${esc(perLabel(prevP))} al estudio.</b> <span class="mut">${Date.now() > recPrev ? `<b style="color:var(--bad)">Venció el ${dmyD(recPrev)}.</b>` : `Fecha límite: ${dmyD(recPrev)}.`} El estudio la necesita para liquidar los sueldos.</span>${per !== prevP ? `<div class="btns"><button class="btn org" data-a="goper" data-p="${esc(prevP)}">Ir a ${esc(perLabel(prevP))}</button></div>` : ''}</div>` : ''}
  ${Object.keys(sinFirma).length ? `<div class="card warns"><b>Planillas enviadas que faltan firmar:</b> ${Object.keys(sinFirma).sort().map(p => `${esc(perLabel(p))} (${sinFirma[p]})`).join(', ')}. <span class="mut">Entrá a cada chofer, imprimí el PDF, firmen los dos y registralo en "Firma de la planilla".</span></div>` : ''}
  ${atras.length ? `<div class="card warns"><b>${atras.length === 1 ? 'Falta enviar ' + esc(perLabel(atras[0].per)) : 'Tenés ' + atras.length + ' meses sin enviar'} al estudio.</b><div class="btns"><button class="btn org" data-a="mis">Ver mis planillas</button></div></div>` : ''}
  <div class="btns" style="margin-top:0"><button class="btn" data-a="mis">Mis planillas y envíos</button></div>
  <h3>Choferes (${act.length})</h3>
  <div class="list">${items || '<div class="empty">Primer paso: cargá a tus choferes con el botón de abajo.<br>Después tocá el nombre del chofer para cargar sus viajes.</div>'}</div>
  <div class="btns"><button class="btn ${act.length ? '' : 'pri'}" data-a="new-chofer">+ Agregar chofer</button>${act.length ? '' : '<button class="btn" data-a="nom-imp">Importar nómina desde Excel</button>'}</div>
  <div class="card" style="margin-top:16px"><b>Enviar ${esc(perLabel(per))} al estudio</b><div class="mut" style="${vencido ? 'color:var(--bad);font-weight:600' : ''}">${S.envios[per] ? '' : (vencido ? 'Venció el ' : 'Fecha límite: ') + dmyD(venc) + '. '}${done} de ${act.length} planillas cerradas. Se arma un Excel con todas las planillas del mes${mailEstudio() ? ' para ' + esc(mailEstudio()) : ''}.</div>
  ${sinViajes.length && act.length ? `<div class="mut" style="margin-top:6px;color:var(--warn)">Sin viajes cargados: ${sinViajes.map(c => esc(c.nombre)).join(', ')}. Si no viajaron este mes, está bien; si viajaron, cargá sus viajes antes de enviar.</div>` : ''}
  ${S.envios[per] ? `<div class="mut" style="color:var(--ok)">✓ Enviado el ${esc(new Date(S.envios[per]).toLocaleString('es-AR'))}</div>` : ''}
  <div class="btns"><button class="btn org" data-a="export" ${act.length ? '' : 'disabled'}>${S.envios[per] ? 'Reenviar / enviar copia' : 'Enviar al estudio'}</button><button class="btn" data-a="print-all" ${act.length ? '' : 'disabled'}>PDF para imprimir</button></div></div></main>`;
}

function vencEnvio(p) { // fecha límite para enviar el período p al estudio
  const [y, m] = p.split('-').map(Number); return new Date(y, m, Math.round(num(S.empresa && S.empresa.diaEntrega)) || DIA_ENTREGA, 23, 59);
}
const dmyD = d => pad(d.getDate()) + '/' + pad(d.getMonth() + 1) + '/' + d.getFullYear();
function estadoMeses() {
  const act = S.choferes.filter(c => c.activo !== false), pers = new Set(Object.keys(S.envios || {}));
  Object.values(S.planillas).forEach(p => { if (p.viajes && p.viajes.length) pers.add(p.periodo); });
  const hoy = new Date(), cur = hoy.getFullYear() + '-' + pad(hoy.getMonth() + 1); pers.add(cur);
  return [...pers].sort().reverse().map(pp => {
    const pls = S.choferes.map(c => ({c, pl: getPl(pp, c.id)})).filter(x => x.pl && x.pl.viajes.length);
    const cerr = pls.filter(x => x.pl.estado === 'cerrada').length, env = S.envios[pp], hist = (S.historial[pp] || []).filter(h => h.tipo !== 'copia');
    const cambiado = env && pls.some(x => (x.pl.modTs || 0) > env);
    let est, cls;
    if (!pls.length) { est = 'Sin cargar'; cls = 'no'; }
    else if (env) { est = cambiado ? 'Enviado, con cambios posteriores' : 'Enviado'; cls = cambiado ? 'wa' : 'ok'; }
    else if (cerr === pls.length) { est = 'Cerrado, falta enviar'; cls = 'wa'; }
    else { est = `En carga (${cerr} de ${pls.length} cerradas)`; cls = 'wa'; }
    return {per: pp, n: pls.length, act: act.length, cerr, env, envios: hist.length, est, cls, pendiente: pls.length > 0 && (!env || cambiado)};
  });
}
function vMis() {
  const hoy = new Date(), cur = hoy.getFullYear() + '-' + pad(hoy.getMonth() + 1);
  const ms = estadoMeses();
  const card = m => `<div class="card" style="${m.pendiente && m.per < cur ? 'border:2px solid var(--org)' : ''}"><div class="chof"><div><div class="n" style="text-transform:capitalize">${esc(perLabel(m.per))}</div>
    <div class="mut">${m.n ? `${m.n} planilla${m.n > 1 ? 's' : ''} con viajes · ${m.cerr} cerrada${m.cerr === 1 ? '' : 's'}` : 'Sin viajes cargados'}</div>
    ${m.env ? `<div class="mut">Último envío: ${esc(fh(m.env))}${m.envios > 1 ? ` · ${m.envios} envíos` : ''}</div>` : ''}
    ${m.pendiente && m.per < cur ? '<div class="go" style="margin-top:4px">Pendiente de enviar</div>' : ''}</div>
    <span class="chip ${m.cls}">${esc(m.est)}</span></div>
    <div class="btns"><button class="btn" data-a="goper" data-p="${esc(m.per)}">Abrir</button>${m.n ? `<button class="btn ${m.pendiente ? 'org' : ''}" data-a="mis-env" data-p="${esc(m.per)}">${m.env ? 'Reenviar' : 'Enviar'}</button>` : ''}</div></div>`;
  const pend = ms.filter(m => m.pendiente && (m.per < cur || m.cerr === m.n));
  return topbar('Mis planillas', 'Estado de envíos al estudio', 'home') + `<main>
  ${pend.length ? `<div class="card warns"><b>${pend.length} mes${pend.length > 1 ? 'es' : ''} pendiente${pend.length > 1 ? 's' : ''} de enviar:</b> ${pend.map(m => esc(perLabel(m.per))).join(', ')}.</div>` : '<div class="card" style="border-color:var(--ok)"><b style="color:var(--ok)">Todo enviado.</b> <span class="mut">No hay meses pendientes.</span></div>'}
  ${ms.map(card).join('')}</main>`;
}
function vChofer() {
  const c = view.id ? chof(view.id) : {};
  return topbar(view.id ? 'Editar chofer' : 'Nuevo chofer', '', 'home') + `<main><form class="card" id="fCh">
  <label for="cNom">Nombre y apellido del conductor</label><input id="cNom" name="nombre" required value="${esc(c.nombre)}">
  <label for="cCuil">CUIL</label><input id="cCuil" name="cuil" inputmode="numeric" value="${esc(c.cuil)}">
  <label for="cPat">N° de patente del camión habitual</label><input id="cPat" name="patente" value="${esc(c.patente)}" style="text-transform:uppercase">
  <label for="cBase">Residencia habitual (localidad)</label><input id="cBase" name="base" value="${esc(c.base)}" list="dlLug">
  <div class="hint">Se usa para saber cuándo el chofer volvió a su casa y no corresponde permanencia fuera de residencia.</div>
  <label for="cCat">Categoría</label><input id="cCat" name="categoria" value="${esc(c.categoria || 'Conductor larga distancia')}">
  <div class="btns"><button class="btn pri" type="submit">Guardar</button>${view.id ? '<button class="btn del" type="button" data-a="baja">Dar de baja</button>' : ''}</div></form>${datalist()}</main>`;
}

function datalist() {
  const s = new Set();
  Object.values(S.planillas).forEach(p => (p.viajes || []).forEach(v => { if (v.sd) s.add(v.sd); if (v.la) s.add(v.la); }));
  S.choferes.forEach(c => c.base && s.add(c.base));
  return `<datalist id="dlLug">${[...s].sort().map(x => `<option value="${esc(x)}">`).join('')}</datalist>`;
}

function vPlanilla() {
  const c = chof(view.id); const pl = getPl(per, c.id, true);
  const r = calc(pl, c, fer());
  const closed = pl.estado === 'cerrada';
  const tabla = S.vistaTabla;
  const trips = r.rows.map(t => {
    const tags = [];
    if (t.km100C) tags.push(`<span class="chip">${fmt(t.km100C)} km al 100%</span>`);
    if (t.viat > t.kmN) tags.push(`<span class="chip">Viático ${fmt(t.viat)} km</span>`);
    if (t.cdC) tags.push('<span class="chip">Control de descarga</span>');
    if (t.permC) tags.push(`<span class="chip">${t.permC} día${t.permC > 1 ? 's' : ''} f/residencia</span>`);
    if (t.cruC) tags.push(`<span class="chip">${t.cruC} cruce${t.cruC > 1 ? 's' : ''} de frontera</span>`);
    if (t.cord) tags.push('<span class="chip">Zona cordillerana</span>');
    if (t.sur) tags.push('<span class="chip">Sur del Río Colorado</span>');
    return `<div class="card trip" data-a="${closed ? 'noop' : 'edit-trip'}" data-id="${esc(t.id)}" role="button" tabindex="0">
      <div class="row" style="align-items:flex-start"><div><div class="pt"><span class="when">${dmy(t.sf)} ${esc(t.sh)}</span> <span class="where">${esc(t.sd)}</span></div>
      <div class="pt b" style="margin-top:6px"><span class="when">${dmy(t.lf)} ${esc(t.lh)}</span> <span class="where">${esc(t.la)}</span></div></div>
      <div style="flex:none;text-align:right"><b class="cond" style="font-size:24px">${fmt(t.kmN)}</b><div class="mut">km</div></div></div>
      ${tags.length ? `<div class="tags">${tags.join('')}</div>` : ''}${t.obs ? `<div class="mut" style="margin-top:6px">${esc(t.obs)}</div>` : ''}${closed ? '' : '<div class="go">✎ Tocá para editar</div>'}</div>`;
  }).join('');
  const T = r.T;
  return topbar(c.nombre, 'Patente ' + (pl.patente || c.patente || '-') + (pl.numero ? ' · N° ' + pl.numero : ''), 'home') + perBar() + `<main>
  <div class="odo"><div><b>${fmt(T.km)}</b><span>Km recorridos</span></div><div><b>${fmt(T.km100)}</b><span>Km al 100%</span></div><div><b>${fmt(T.viat)}</b><span>Viático km</span></div>
  <div class="alt"><b>${T.cd}</b><span>Control descarga</span></div><div class="alt"><b>${T.perm}</b><span>Días f/residencia</span></div><div class="alt"><b>${T.cru}</b><span>Cruces frontera</span></div></div>
  ${closed ? `<div class="card" style="border-color:var(--ok)"><b style="color:var(--ok)">Planilla cerrada</b> <span class="mut">${pl.cerradaTs ? 'el ' + new Date(pl.cerradaTs).toLocaleString('es-AR') : ''}</span></div>` : ''}
  ${r.warns.length ? `<div class="card warns"><b>Avisos para revisar</b> <span class="mut">(no impiden cerrar)</span><ul style="margin:6px 0 0;padding-left:18px">${r.warns.map(w => `<li>${esc(w)}</li>`).join('')}</ul></div>` : ''}
  ${closed ? '' : '<button class="btn org w big" data-a="new-trip">+ Agregar viaje</button>'}
  ${r.rows.length ? `<div class="seg" role="tablist"><button class="${tabla ? '' : 'on'}" data-a="vista-tarjetas">Viajes</button><button class="${tabla ? 'on' : ''}" data-a="vista-tabla">Ver como planilla</button></div>` : ''}
  ${!r.rows.length ? `<div class="empty">Todavía no hay viajes en ${esc(perLabel(per))}.<br>Tocá el botón naranja <b>+ Agregar viaje</b>: se abre un formulario con la salida, la llegada y los km.</div>` : tabla ? tablaHtml(r, closed) : trips}
  <details class="card"><summary>Datos de la planilla</summary>
    <form id="fPl"><div class="g2"><div><label for="pNum">N° de planilla (rubricada)</label><input id="pNum" name="numero" value="${esc(pl.numero)}" ${closed ? 'disabled' : ''}></div>
    <div><label for="pPat">Patente del camión</label><input id="pPat" name="patente" value="${esc(pl.patente)}" style="text-transform:uppercase" ${closed ? 'disabled' : ''}></div></div>
    ${closed ? '' : '<div class="btns"><button class="btn" type="submit">Guardar datos</button><button class="btn" type="button" data-a="edit-chofer" data-id="' + esc(c.id) + '">Editar chofer</button></div>'}</form></details>
  ${licHtml(pl, closed)}
  ${closed ? firmaHtml(pl) : ''}
  <div class="btns">${closed ? '<button class="btn" data-a="reopen">Reabrir planilla</button>' : `<button class="btn pri" data-a="close" ${r.rows.length ? '' : 'disabled'}>Validar y cerrar el mes</button>`}<button class="btn" data-a="print-one" ${r.rows.length ? '' : 'disabled'}>PDF para firmar</button></div>
  </main>${closed ? '' : '<button class="btn org fab" data-a="new-trip" aria-label="Agregar viaje">+ Viaje</button>'}`;
}

const TIPOS_LIC = ['Vacaciones', 'Enfermedad', 'Accidente de trabajo', 'Otra licencia'];
function licHtml(pl, closed) {
  const L = pl.licencias || [];
  return `<details class="card"${L.length ? ' open' : ''}><summary>Licencias y vacaciones del mes (${L.length})</summary>
  <div class="mut">Cargá los días que el chofer no trabajó. La app avisa si hay un viaje en esas fechas y el estudio los ve para liquidar.</div>
  ${L.length ? `<ul style="margin:8px 0 0;padding-left:18px">${L.map((x, i) => `<li>${esc(x.tipo)}: del ${dmy(x.d)} al ${dmy(x.h)} (${diasLic(x, pl.periodo)} día${diasLic(x, pl.periodo) === 1 ? '' : 's'} en el mes)${closed ? '' : ` <button class="btn" style="min-height:32px;padding:0 10px" data-a="lic-del" data-i="${i}">Quitar</button>`}</li>`).join('')}</ul>` : ''}
  ${closed ? '' : `<form id="fLic"><div class="g2"><div><label for="lD">Desde</label><input type="date" id="lD" name="d" required></div><div><label for="lH">Hasta</label><input type="date" id="lH" name="h" required></div></div>
  <label for="lT">Tipo</label><select id="lT" name="tipo">${TIPOS_LIC.map(t => `<option>${t}</option>`).join('')}</select>
  <div class="btns"><button class="btn" type="submit">+ Agregar licencia</button></div></form>`}</details>`;
}
function diasLic(x, p) { // días de la licencia dentro del período
  if (!x.d || !x.h || !p) return 0;
  const [y, m] = p.split('-').map(Number), a = new Date(Math.max(parse(x.d), new Date(y, m - 1, 1))), b = new Date(Math.min(parse(x.h), new Date(y, m, 0)));
  return b >= a ? Math.round((b - a) / 864e5) + 1 : 0;
}
function firmaHtml(pl) {
  return `<div class="card" style="border-color:${pl.firmada ? 'var(--ok)' : 'var(--org)'}"><b>Firma de la planilla</b>
  <div class="mut">Imprimí el PDF por duplicado, que firmen empleador y chofer, y entregale una copia firmada al chofer (art. 37 del convenio).</div>
  <form id="fFirma"><label for="fFec">Fecha en que firmaron empleador y chofer</label><input type="date" id="fFec" name="firmada" value="${esc(pl.firmada)}">
  <div class="tog"><span>Le entregué al chofer su copia firmada</span><input type="checkbox" name="duplicado" ${pl.duplicado ? 'checked' : ''}></div>
  <div class="btns"><button class="btn pri" type="submit">Guardar firma</button><button class="btn org" type="button" data-a="firma-env">Enviar foto al estudio</button></div>
  <div class="hint">${pl.firmaEnv ? `✓ Hoja firmada enviada el ${esc(fh(pl.firmaEnv))}.` : 'Sacale una foto clara a cada hoja firmada (o escaneala) y mandala al estudio con el botón naranja.'}</div></form></div>`;
}
function tablaHtml(r, closed) {
  return `<div class="card scroll"><table class="t grid"><thead><tr><th>Sale</th><th>Sale de</th><th>Llega</th><th>Llega a</th><th>Km</th><th>Km 100%</th><th>Viát. km</th><th>C. desc.</th><th>S. pres.</th><th>Perm.</th><th>Cruce</th></tr></thead><tbody>
  ${r.rows.map(t => `<tr data-a="${closed ? 'noop' : 'edit-trip'}" data-id="${esc(t.id)}"><td>${dmy(t.sf).slice(0, 5)} ${esc(t.sh)}</td><td>${esc(t.sd)}</td><td>${dmy(t.lf).slice(0, 5)} ${esc(t.lh)}</td><td>${esc(t.la)}</td><td>${fmt(t.kmN)}</td><td>${fmt(t.km100C)}</td><td>${fmt(t.viat)}</td><td>${t.cdC}</td><td>${t.permC}</td><td>${t.permC}</td><td>${t.cruC}</td></tr>`).join('')}
  <tr><td colspan="4"><b>Totales</b></td><td><b>${fmt(r.T.km)}</b></td><td><b>${fmt(r.T.km100)}</b></td><td><b>${fmt(r.T.viat)}</b></td><td><b>${r.T.cd}</b></td><td><b>${r.T.perm}</b></td><td><b>${r.T.perm}</b></td><td><b>${r.T.cru}</b></td></tr></tbody></table>
  <div class="hint">${closed ? 'Planilla cerrada: reabrila para corregir.' : 'Deslizá de costado para ver todas las columnas. Tocá una fila para corregir ese viaje.'}</div></div>`;
}
function tripForm(t, isNew) {
  const pl = getPl(per, view.id, true); const c = chof(view.id);
  const r = calc(pl, c, fer()); const cur = r.rows.find(x => x.id === t.id);
  return `<form id="fTrip" novalidate><div class="row"><h2 style="margin:0">${isNew ? 'Nuevo viaje' : 'Editar viaje'}</h2><button type="button" class="ib" data-a="close-sheet" style="flex:none;color:var(--ink)" aria-label="Cerrar">✕</button></div>
  ${isNew && r.rows.length ? '<div class="btns"><button type="button" class="btn" data-a="vuelta">↩ Viaje de vuelta del último</button></div>' : ''}
  <h3>Sale</h3><div class="g2"><div><label for="tSf">Fecha</label><input type="date" id="tSf" name="sf" value="${esc(t.sf)}" required></div><div><label for="tSh">Hora (opcional)</label><input type="time" id="tSh" name="sh" value="${esc(t.sh)}"></div></div>
  <label for="tSd">Sale de</label><input id="tSd" name="sd" list="dlLug" value="${esc(t.sd)}" required>
  <h3>Llega</h3><div class="g2"><div><label for="tLf">Fecha</label><input type="date" id="tLf" name="lf" value="${esc(t.lf)}" required></div><div><label for="tLh">Hora (opcional)</label><input type="time" id="tLh" name="lh" value="${esc(t.lh)}"></div></div>
  <label for="tLa">Llega a</label><input id="tLa" name="la" list="dlLug" value="${esc(t.la)}" required>
  <h3>Kilómetros</h3><div class="g3"><div><label for="tOi">Odómetro sale</label><input id="tOi" name="oi" inputmode="numeric" value="${esc(t.oi)}"></div><div><label for="tOf">Odómetro llega</label><input id="tOf" name="of" inputmode="numeric" value="${esc(t.of)}"></div><div><label for="tKm">Km recorridos</label><input id="tKm" name="km" inputmode="decimal" value="${esc(t.km)}" required></div></div>
  <div class="hint">Si cargás el odómetro, los km se calculan solos.</div>
  <div class="tog"><span>Hizo control de descarga en destino o reparto</span><input type="checkbox" name="cd" ${t.cd ? 'checked' : ''}></div>
  <div class="tog"><span>Cruces de frontera</span><div class="step"><button type="button" data-a="cru-">−</button><output id="cruO">${num(t.cruces)}</output><button type="button" data-a="cru+">+</button></div></div>
  <div class="tog"><span>El cruce fue por Chile hacia o desde Tierra del Fuego</span><input type="checkbox" name="cruTF" ${t.cruTF ? 'checked' : ''}></div>
  <div class="tog"><span>Zona cordillerana (garantía 700 km/día)</span><input type="checkbox" name="cord" ${t.cord ? 'checked' : ''}></div>
  <div class="tog"><span>Permanencia al sur del Río Colorado (+20%)</span><input type="checkbox" name="sur" ${t.sur ? 'checked' : ''}></div>
  <details style="margin-top:8px"><summary>Ajustes manuales</summary>
  <div class="g2"><div><label for="tK100">Km al 100%</label><input id="tK100" name="km100" inputmode="decimal" value="${esc(t.km100)}" placeholder="Auto: ${cur ? fmt(cur.km100Auto) : 'se calcula'}"></div>
  <div><label for="tPerm">Días f/residencia</label><input id="tPerm" name="perm" inputmode="numeric" value="${esc(t.perm)}" placeholder="Auto: ${cur ? cur.permAuto : 'se calcula'}"></div></div>
  <div class="hint">Dejalos vacíos para que se calculen solos: km al 100% por el tiempo de viaje en sábado desde las 13 h, domingo o feriado; días fuera de residencia por la espera hasta el viaje siguiente (24 h o fracción mayor de 12 h, pasadas las primeras 12 h).</div></details>
  <label for="tObs">Observaciones</label><input id="tObs" name="obs" value="${esc(t.obs)}">
  <div class="btns"><button class="btn pri" type="submit">Guardar viaje</button>${isNew ? '' : '<button type="button" class="btn del" data-a="del-trip">Borrar</button>'}</div>
  <input type="hidden" name="tid" value="${esc(t.id)}">${datalist()}</form>`;
}

function openSheet(html) { $('#pane').innerHTML = html; $('#sheet').classList.add('on'); }
function closeSheet() { $('#sheet').classList.remove('on'); $('#pane').innerHTML = ''; }

function vAjustes() {
  return topbar('Feriados nacionales', 'Para el cálculo de km al 100%', 'home') + `<main><div class="card">
  <p class="mut">Feriados nacionales cargados (uno por línea, AAAA-MM-DD). Los días no laborables con fines turísticos no se incluyen: el art. 32.2 habla de feriados nacionales. Revisá la lista cada año.</p>
  <textarea id="ferTxt" rows="14">${esc(S.feriados.slice().sort().join('\n'))}</textarea>
  <div class="btns"><button class="btn pri" data-a="save-fer">Guardar feriados</button></div></div></main>`;
}

/* ---------- modo estudio ---------- */
const firmaChip = pl => pl.firmada ? `<span class="chip ok">Firmada ${esc(dmy(pl.firmada).slice(0, 5))}</span>` : pl.estado === 'cerrada' ? '<span class="chip no">Sin firma</span>' : '';
function vEstudio() {
  const imps = Object.values(S.estudio.imports).filter(x => x.periodo === per);
  const rows = [], sinV = [];
  imps.forEach(im => {
    im.choferes.forEach(c => { const pl = im.planillas[plKey(per, c.id)]; if (!pl || !pl.viajes.length) { if (c.activo !== false) sinV.push(c.nombre + ' (' + im.empresa.razon + ')'); return; } rows.push({im, c, pl, r: calc(pl, c, new Set(im.feriados || S.feriados))}); });
  });
  const tr = rows.map((x, i) => `<tr data-a="ver" data-i="${i}" style="cursor:pointer"><td><b>${esc(x.c.nombre)}</b><br><span class="mut">${esc(x.im.empresa.razon)} · ${esc(catDe(x.c))}</span></td><td>${x.r.T.viajes}</td><td>${fmt(x.r.T.km)}</td><td>${fmt(x.r.T.km100)}</td><td>${fmt(x.r.T.viat)}</td><td>${x.r.T.cd}</td><td>${x.r.T.perm}</td><td>${x.r.T.cru}</td><td>${x.pl.estado === 'cerrada' ? '<span class="chip ok">Cerrada</span>' : '<span class="chip wa">Abierta</span>'}${x.r.warns.length ? ` <span class="chip wa">${x.r.warns.length} avisos</span>` : ''} ${firmaChip(x.pl)}</td></tr>`).join('');
  view.rows = rows;
  const esc0 = escalaDe(per), own = S.estudio.escalas[per] || {};
  const cats = [...new Set([CLD].concat(rows.map(x => catDe(x.c)), Object.keys(own)))];
  const heredada = esc0.desde && esc0.desde !== per;
  const cods = S.estudio.codigos;
  return topbar('Estudio contable', 'Control de planillas de km', '', true) + perBar() + `<main>
  <div class="card"><b>Importar planillas de los empleadores</b><div class="mut">Elegí uno o varios archivos recibidos: Excel o PDF (Planilla_km_CUIT_AAAA-MM). El PDF que manda la app también trae los datos.</div>
  <div class="btns"><button class="btn pri" data-a="import">Importar Excel o PDF</button></div></div>
  <div class="card"><b>Escala salarial de ${esc(perLabel(per))}</b>
  <div class="mut">${heredada ? `Rige la escala cargada en ${esc(perLabel(esc0.desde))}. Si hubo acuerdo nuevo, cargá los valores de este mes.` : esc0.desde ? 'Valores cargados para este mes.' : 'Cargá el básico mensual de cada categoría. Los meses siguientes la toman sola hasta que cargues otra.'}</div>
  ${cats.map((ct, i) => `<label for="esc${i}">${esc(ct)}</label><input id="esc${i}" data-cat="${esc(ct)}" inputmode="decimal" value="${esc(own[ct] || '')}" placeholder="${esc0.vals[ct] ? esc(esc0.vals[ct]) + ' (de ' + esc(perLabel(esc0.desde)) + ')' : 'Básico mensual'}">`).join('')}
  <label for="baseKm">Básico para valorizar los adicionales</label><select id="baseKm"><option value="cld" ${S.estudio.baseKm === 'cld' ? 'selected' : ''}>El de Conductor larga distancia para todos</option><option value="categoria" ${S.estudio.baseKm === 'categoria' ? 'selected' : ''}>El de la categoría de cada chofer</option></select>
  <div class="hint">Jornal = básico / ${S.estudio.divisor} (art. 42). Confirmá en el convenio cuál básico corresponde y verificá la escala vigente.</div></div>
  <details class="card"><summary>Códigos de concepto de tu sistema de sueldos (opcional)</summary>
  <div class="mut">Si los cargás, salen en la hoja Novedades del resumen para importar o tipear directo.</div>
  ${CONC.map(([k, lab]) => `<label for="cod_${k}">${esc(lab)}</label><input id="cod_${k}" data-cod="${k}" value="${esc(cods[k] || '')}" placeholder="Código">`).join('')}
  <label for="cod_lic">Licencias y vacaciones (informativo)</label><input id="cod_lic" data-cod="lic" value="${esc(cods.lic || '')}" placeholder="Código"></details>
  <h3>Planillas recibidas de ${esc(perLabel(per))} (${rows.length})</h3>
  ${sinV.length ? `<div class="card warns"><b>Choferes sin viajes en el mes:</b> ${sinV.map(esc).join(', ')}. <span class="mut">Confirmar con el cliente que no viajaron.</span></div>` : ''}
  ${rows.length ? `<div class="card scroll"><table class="t"><thead><tr><th>Chofer</th><th>Viajes</th><th>Km</th><th>Km 100%</th><th>Viát. km</th><th>C. desc.</th><th>Días f/res.</th><th>Cruces</th><th>Estado</th></tr></thead><tbody>${tr}</tbody></table></div>
  <div class="btns"><button class="btn org" data-a="export-est">Descargar resumen y novedades para liquidar</button><button class="btn" data-a="print-est">PDF de todas</button></div>` : '<div class="empty">Todavía no importaste planillas de este mes.</div>'}
  </main>`;
}
function vVerImport() {
  const x = view.rows && view.rows[view.i]; if (!x) return vEstudio();
  const S0 = salarioDe(x.c, per);
  const val = S0 ? valuar(x.r, S0, S.estudio.divisor) : null;
  const tot = val ? val.reduce((a, b) => a + b[1], 0) : 0;
  return topbar(x.c.nombre, x.im.empresa.razon + ' · CUIL ' + (x.c.cuil || '-'), 'home') + `<main>
  <div class="odo"><div><b>${fmt(x.r.T.km)}</b><span>Km recorridos</span></div><div><b>${fmt(x.r.T.km100)}</b><span>Km al 100%</span></div><div><b>${fmt(x.r.T.viat)}</b><span>Viático km</span></div>
  <div class="alt"><b>${x.r.T.cd}</b><span>Control descarga</span></div><div class="alt"><b>${x.r.T.perm}</b><span>Días f/residencia</span></div><div class="alt"><b>${x.r.T.cru}</b><span>Cruces frontera</span></div></div>
  ${x.r.warns.length ? `<div class="card warns"><b>Avisos</b><ul style="margin:6px 0 0;padding-left:18px">${x.r.warns.map(w => `<li>${esc(w)}</li>`).join('')}</ul></div>` : ''}
  <div class="card scroll"><b>Valorización estimada</b>${val ? `<table class="t" style="margin-top:6px"><tbody>${val.map(v => `<tr><td>${esc(v[0])}<br><span class="mut">${esc(v[2])}</span></td><td>${money(v[1])}</td></tr>`).join('')}<tr><td><b>Total</b></td><td><b>${money(tot)}</b></td></tr></tbody></table><div class="hint">Antigüedad (32.4) no incluida: se calcula sobre los rubros remunerativos en la liquidación.</div>` : '<div class="mut">Cargá la escala salarial del período en la pantalla anterior.</div>'}</div>
  <div class="card"><b>Firma:</b> ${x.pl.firmada ? `firmada el ${esc(dmy(x.pl.firmada))}${x.pl.duplicado ? ', duplicado entregado al chofer' : ', sin informar entrega del duplicado'}${x.pl.firmaEnv ? '. El cliente informó el envío de la hoja firmada.' : '.'}` : 'el cliente todavía no informó la firma.'}
  ${(x.pl.licencias || []).length ? `<div style="margin-top:6px"><b>Licencias:</b> ${x.pl.licencias.map(L => `${esc(L.tipo)} del ${dmy(L.d)} al ${dmy(L.h)} (${diasLic(L, per)} días)`).join('; ')}</div>` : ''}</div>
  <div class="card scroll"><b>Viajes</b><table class="t" style="margin-top:6px"><thead><tr><th>Sale</th><th>Llega</th><th>Km</th><th>100%</th><th>Viát.</th><th>CD</th><th>Perm.</th><th>Cruce</th></tr></thead><tbody>
  ${x.r.rows.map(t => `<tr><td>${dmy(t.sf)} ${esc(t.sh)}<br><span class="mut">${esc(t.sd)}</span></td><td>${dmy(t.lf)} ${esc(t.lh)}<br><span class="mut">${esc(t.la)}</span></td><td>${fmt(t.kmN)}</td><td>${fmt(t.km100C)}</td><td>${fmt(t.viat)}</td><td>${t.cdC}</td><td>${t.permC}</td><td>${t.cruC}</td></tr>`).join('')}</tbody></table></div>
  <div class="btns"><button class="btn" data-a="print-ver">PDF para firmar</button></div></main>`;
}

/* ---------- Excel ---------- */
const HEAD = ['HORA', 'FECHA', 'SALE DE', 'HORA', 'FECHA', 'LLEGA A', 'KM. RECORR. 32.2', 'KM. AL 100% 32.2 (a)', 'VIATICO POR KM. 32.3', 'CONTROL DE DESCARG. 35', 'SIMPLE PRESENCIA 32.5 (b)', 'PERMANENCIA F/RESIDENCIA', 'CRUCE DE FRONTERA'];
function unpackJson(ws) { const a = XLSX.utils.sheet_to_json(ws, {header: 1}); if (!a.length || a[0][0] !== 'planillaKm') throw new Error('no'); return JSON.parse(a.slice(1).map(r => r[0]).join('')); }

async function shareOrDownload(blob, name) {
  const file = new File([blob], name, {type: blob.type});
  if (navigator.canShare && navigator.canShare({files: [file]})) {
    try { await navigator.share({files: [file], title: name, text: 'Planilla de km ' + perLabel(per)}); return; } catch (e) { if (e && e.name === 'AbortError') return; }
  }
  const u = URL.createObjectURL(blob); const a = document.createElement('a'); a.href = u; a.download = name; document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(u), 4000);
}
function needXlsx() { if (!window.XLSX) { toast('El generador de Excel todavía no cargó. Probá de nuevo en unos segundos.'); return false; } return true; }

/* ---------- documentos: Excel con formato (ExcelJS) y PDF (jsPDF) ---------- */
const libs = {};
function loadScript(src) { return libs[src] = libs[src] || new Promise((ok, ko) => { const s = document.createElement('script'); s.src = src; s.onload = ok; s.onerror = () => { delete libs[src]; ko(new Error('No se pudo cargar ' + src)); }; document.head.appendChild(s); }); }
async function needLibs(pdf) {
  await loadScript('vendor/exceljs.min.js');
  if (pdf) { await loadScript('vendor/jspdf.umd.min.js'); await loadScript('vendor/jspdf.plugin.autotable.min.js'); }
}
const XMIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const MINF = 16; // filas mínimas de la grilla, como el modelo
const NOTA = 'Viático por km: km efectivamente recorridos con garantía mínima de 350 km por día trabajado (700 km en zona cordillerana), art. 32.3. Simple presencia y permanencia fuera de residencia en días (art. 32.5, se abonan en conjunto). Control de descarga: máximo uno por día (art. 35).';
const filaDatos = t => [t.sh || '', dmy(t.sf), t.sd || '', t.lh || '', dmy(t.lf), t.la || '', t.kmN, t.km100C, t.viat, t.cdC, t.permC, t.permC, t.cruC];
const notaSab = r => r.rows.some(t => t.sabSinHora && blank(t.km100)) ? ' (*) Viaje con sábado sin hora registrada: recargo del 100% del sábado a revisar.' : '';
function xlName(n, used) { let b = String(n).replace(/[\\/?*[\]:]/g, ' ').slice(0, 28).trim() || 'Chofer'; let s = b, i = 2; while (used.has(s.toLowerCase())) s = b.slice(0, 26) + ' ' + i++; used.add(s.toLowerCase()); return s; }
function xlPlanilla(wb, name, empresa, c, pl, r) {
  const ws = wb.addWorksheet(name, {pageSetup: {paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0, horizontalCentered: true, margins: {left: .3, right: .3, top: .4, bottom: .4, header: .2, footer: .2}}});
  ws.columns = [7, 11, 24, 7, 11, 24, 10, 10, 10, 10, 11, 13, 10].map(width => ({width}));
  const thin = {style: 'thin', color: {argb: 'FF000000'}}, box = {top: thin, left: thin, bottom: thin, right: thin};
  const ctr = {horizontal: 'center', vertical: 'middle', wrapText: true};
  const put = (ref, v, o = {}) => { const cell = ws.getCell(ref); cell.value = v; Object.assign(cell, o); return cell; };
  ws.mergeCells('A1:M1'); put('A1', CCT, {font: {bold: true, size: 11}, alignment: {horizontal: 'left', vertical: 'middle'}}); ws.getRow(1).height = 20;
  const lab = {font: {size: 10}, alignment: {horizontal: 'left', vertical: 'middle'}}, val = {font: {bold: true, size: 10}, alignment: ctr, border: {bottom: thin}};
  ws.mergeCells('A2:C2'); put('A2', 'Nombre de la firma empleadora y/o empleador', lab);
  ws.mergeCells('D2:J2'); put('D2', `${empresa.razon} - CUIT ${empresa.cuit}`, val);
  put('K2', 'N°', {...lab, alignment: {horizontal: 'right', vertical: 'middle'}}); ws.mergeCells('L2:M2'); put('L2', pl.numero || '', val);
  ws.mergeCells('A3:B3'); put('A3', 'Nombre del conductor', lab);
  ws.mergeCells('C3:F3'); put('C3', c.nombre + (c.cuil ? ' - CUIL ' + c.cuil : ''), val);
  ws.mergeCells('G3:H3'); put('G3', 'N° de patente del camión', {...lab, alignment: {horizontal: 'right', vertical: 'middle'}}); ws.mergeCells('I3:J3'); put('I3', pl.patente || c.patente || '', val);
  put('K3', 'Período', {...lab, alignment: {horizontal: 'right', vertical: 'middle'}}); ws.mergeCells('L3:M3'); put('L3', perLabel(pl.periodo), val);
  ws.getRow(2).height = 18; ws.getRow(3).height = 18;
  const hr = ws.getRow(5); hr.values = HEAD; hr.height = 44;
  hr.eachCell(cell => { cell.font = {bold: true, size: 9}; cell.alignment = ctr; cell.border = box; cell.fill = {type: 'pattern', pattern: 'solid', fgColor: {argb: 'FFE3EEF8'}}; });
  const n = Math.max(r.rows.length, MINF);
  for (let i = 0; i < n; i++) {
    const t = r.rows[i]; const row = ws.getRow(6 + i); row.values = t ? filaDatos(t) : Array(13).fill(null); row.height = 16;
    for (let k = 1; k <= 13; k++) { const cell = row.getCell(k); cell.border = box; cell.alignment = ctr; cell.font = {size: 9}; if (k >= 7) cell.numFmt = '#,##0'; }
    if (t && t.sabSinHora && blank(t.km100)) row.getCell(8).note = 'Sábado sin hora: revisar recargo 100%';
  }
  const tr = 6 + n, tot = ws.getRow(tr); tot.height = 18;
  ws.mergeCells(`A${tr}:F${tr}`); tot.getCell(1).value = 'TOTALES';
  const T = r.T, tv = [T.km, T.km100, T.viat, T.cd, T.perm, T.perm, T.cru];
  for (let k = 7; k <= 13; k++) { const L = String.fromCharCode(64 + k); tot.getCell(k).value = {formula: `SUM(${L}6:${L}${tr - 1})`, result: tv[k - 7]}; tot.getCell(k).numFmt = '#,##0'; }
  for (let k = 1; k <= 13; k++) { const cell = tot.getCell(k); cell.border = {top: {style: 'medium'}, left: thin, bottom: {style: 'medium'}, right: thin}; cell.font = {bold: true, size: 10}; cell.alignment = ctr; cell.fill = {type: 'pattern', pattern: 'solid', fgColor: {argb: 'FFF2F2F2'}}; }
  const fr = tr + 3; ws.getRow(fr).height = 18;
  ws.mergeCells(`A${fr}:E${fr}`); put(`A${fr}`, 'Conformidad del empleador', {alignment: {horizontal: 'center'}, border: {top: thin}, font: {size: 10}});
  ws.mergeCells(`H${fr}:M${fr}`); put(`H${fr}`, 'Conformidad del chofer', {alignment: {horizontal: 'center'}, border: {top: thin}, font: {size: 10}});
  ws.mergeCells(`A${fr + 2}:M${fr + 2}`); put(`A${fr + 2}`, NOTA + notaSab(r), {font: {size: 8, italic: true}, alignment: {wrapText: true, vertical: 'top'}}); ws.getRow(fr + 2).height = 26;
  if (r.warns.length) { let k = fr + 4; put(`A${k}`, 'Avisos de control (no se imprimen en la planilla rubricada)', {font: {bold: true, size: 9}}); r.warns.forEach(w => { k++; ws.mergeCells(`A${k}:M${k}`); put(`A${k}`, w, {font: {size: 9, color: {argb: 'FF8A5A00'}}}); }); }
  ws.pageSetup.printArea = `A1:M${fr + 2}`;
  return tr; // fila de totales (1-indexada)
}
function xlTabla(ws, head, rows, widths) {
  const thin = {style: 'thin'}, box = {top: thin, left: thin, bottom: thin, right: thin};
  ws.columns = widths.map(width => ({width}));
  const start = ws.rowCount + 1; const h = ws.getRow(start); h.values = head; h.height = 32;
  h.eachCell(c => { c.font = {bold: true, color: {argb: 'FFFFFFFF'}}; c.fill = {type: 'pattern', pattern: 'solid', fgColor: {argb: 'FF0D4A7A'}}; c.alignment = {horizontal: 'center', vertical: 'middle', wrapText: true}; c.border = box; });
  rows.forEach((v, i) => { const row = ws.getRow(start + 1 + i); row.values = v; for (let k = 1; k <= head.length; k++) { const c = row.getCell(k); c.border = box; c.alignment = {horizontal: k <= 2 ? 'left' : 'center', vertical: 'middle', wrapText: true}; } });
  return start;
}
function xlDatos(wb, obj) { const ws = wb.addWorksheet('_datos', {state: 'hidden'}); const s = JSON.stringify(obj); ws.addRow(['planillaKm', VER]); for (let i = 0; i < s.length; i += 30000) ws.addRow([s.slice(i, i + 30000)]); }
async function xlBlob(wb) { return new Blob([await wb.xlsx.writeBuffer()], {type: XMIME}); }

async function excelEmpleador(items, extra) {
  await needLibs(false);
  const e = S.empresa, wb = new ExcelJS.Workbook(); wb.creator = 'Planilla de Km';
  const rs = wb.addWorksheet('Resumen', {pageSetup: {orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0}});
  rs.addRow(['Resumen de planillas de km - ' + perLabel(per)]).font = {bold: true, size: 13};
  rs.addRow(['Empleador: ' + e.razon + ' - CUIT ' + e.cuit]); rs.addRow([]);
  const used = new Set(['resumen', '_datos']);
  const names = items.map(x => xlName(x.c.nombre, used));
  const start = xlTabla(rs, ['Chofer', 'CUIL', 'Patente', 'Viajes', 'Km recorridos', 'Km al 100%', 'Viático km', 'Control descarga', 'Días f/residencia', 'Cruces frontera', 'Estado', 'Avisos'],
    items.map(x => [x.c.nombre, x.c.cuil || '', x.pl.patente || x.c.patente || '', x.r.T.viajes, 0, 0, 0, 0, 0, 0, x.pl.estado === 'cerrada' ? 'Cerrada' : 'Abierta', x.r.warns.length]), [30, 16, 11, 8, 12, 11, 11, 11, 12, 11, 10, 8]);
  items.forEach((x, i) => {
    const tr = xlPlanilla(wb, names[i], e, x.c, x.pl, x.r), sh = `'${names[i].replace(/'/g, "''")}'`, row = rs.getRow(start + 1 + i), T = x.r.T;
    [[5, 'G', T.km], [6, 'H', T.km100], [7, 'I', T.viat], [8, 'J', T.cd], [9, 'K', T.perm], [10, 'M', T.cru]].forEach(([k, L, v]) => { row.getCell(k).value = {formula: `${sh}!${L}${tr}`, result: v}; row.getCell(k).numFmt = '#,##0'; });
  });
  const sinV = S.choferes.filter(c => c.activo !== false && !items.some(x => x.c.id === c.id));
  if (sinV.length) { rs.addRow([]); rs.addRow(['Choferes sin viajes en el mes: ' + sinV.map(c => c.nombre).join(', ')]).font = {italic: true}; }
  const lic = items.filter(x => (x.pl.licencias || []).length);
  if (lic.length) { rs.addRow([]); rs.addRow(['Licencias y vacaciones informadas']).font = {bold: true}; lic.forEach(x => x.pl.licencias.forEach(L => rs.addRow([x.c.nombre, L.tipo, 'del ' + dmy(L.d) + ' al ' + dmy(L.h), diasLic(L, per) + ' días en el mes']))); }
  xlDatos(wb, extra);
  return xlBlob(wb);
}

function pdfDoc(items) {
  const {jsPDF} = window.jspdf; const doc = new jsPDF({orientation: 'landscape', unit: 'mm', format: 'a4'});
  const W = doc.internal.pageSize.getWidth();
  items.forEach((x, idx) => {
    if (idx) doc.addPage();
    const {empresa, c, pl, r} = x, M = 8;
    doc.setDrawColor(0); doc.setLineWidth(.4); doc.rect(M - 2, M - 2, W - 2 * M + 4, 194);
    doc.setFont('helvetica', 'bold'); doc.setFontSize(10); doc.text(CCT, M, M + 4);
    doc.setFont('helvetica', 'normal'); doc.setFontSize(9);
    const linea = (lbl, valor, x0, x1, y) => { doc.text(lbl, x0, y); const lx = x0 + doc.getTextWidth(lbl) + 2; doc.setFont('helvetica', 'bold'); doc.text(String(valor || ''), (lx + x1) / 2, y - .6, {align: 'center'}); doc.setFont('helvetica', 'normal'); doc.setLineWidth(.2); doc.line(lx, y + .8, x1, y + .8); };
    linea('Nombre de la firma empleadora y/o empleador', `${empresa.razon} - CUIT ${empresa.cuit}`, M, 225, M + 12);
    linea('N°', pl.numero || '', 230, W - M, M + 12);
    linea('Nombre del conductor', c.nombre + (c.cuil ? ' - CUIL ' + c.cuil : ''), M, 160, M + 19);
    linea('N° de patente del camión', pl.patente || c.patente || '', 165, 225, M + 19);
    linea('Período', perLabel(pl.periodo), 230, W - M, M + 19);
    const body = r.rows.map(t => filaDatos(t).map((v, k) => k >= 6 ? (v ? fmt(v) : (k === 6 || k === 8 ? '0' : '')) + (k === 7 && t.sabSinHora && blank(t.km100) ? ' *' : '') : v));
    while (body.length < MINF) body.push(Array(13).fill(''));
    const T = r.T;
    doc.autoTable({
      startY: M + 24, margin: {left: M, right: M}, theme: 'grid',
      head: [HEAD], body, foot: [[{content: 'TOTALES', colSpan: 6}, fmt(T.km), fmt(T.km100), fmt(T.viat), String(T.cd), String(T.perm), String(T.perm), String(T.cru)]],
      styles: {font: 'helvetica', fontSize: 8, halign: 'center', valign: 'middle', textColor: 0, lineColor: 0, lineWidth: .2, cellPadding: 1, minCellHeight: 6.2},
      headStyles: {fillColor: [255, 255, 255], fontStyle: 'bold', fontSize: 7.2},
      footStyles: {fillColor: [242, 242, 242], fontStyle: 'bold'},
      columnStyles: {0: {cellWidth: 13}, 1: {cellWidth: 19}, 2: {cellWidth: 38}, 3: {cellWidth: 13}, 4: {cellWidth: 19}, 5: {cellWidth: 38}},
      showFoot: 'lastPage'
    });
    let y = Math.min(doc.lastAutoTable.finalY + 16, 180);
    doc.setLineWidth(.2); doc.line(M + 10, y, 120, y); doc.line(165, y, W - M - 10, y);
    doc.setFontSize(9); doc.text('Conformidad del empleador', (M + 130) / 2, y + 4, {align: 'center'}); doc.text('Conformidad del chofer', (165 + W - M - 10) / 2, y + 4, {align: 'center'});
    doc.setFontSize(6.8); doc.setTextColor(60); doc.text(doc.splitTextToSize(NOTA + notaSab(r), W - 2 * M), M, y + 10); doc.setTextColor(0);
  });
  return doc;
}
async function pdfBlob(items, datos) { await needLibs(true); const d = pdfDoc(items); if (datos) d.setProperties({title: 'Planilla de km', keywords: 'PLKM1:' + btoa(unescape(encodeURIComponent(JSON.stringify(datos)))) + ':FIN'}); return d.output('blob'); }
function pdfDatos(buf) { const b = new Uint8Array(buf); let t = ''; for (let i = 0; i < b.length; i += 65536) t += String.fromCharCode.apply(null, b.subarray(i, i + 65536)); const m = t.match(/PLKM1:([A-Za-z0-9+\/=]+):FIN/); if (!m) throw new Error('sin datos'); return JSON.parse(decodeURIComponent(escape(atob(m[1])))); }
const itemsMes = () => S.choferes.filter(c => c.activo !== false).map(c => ({c, pl: getPl(per, c.id)})).filter(x => x.pl && x.pl.viajes.length).map(x => ({empresa: S.empresa, c: x.c, pl: x.pl, r: calc(x.pl, x.c, fer())}));
async function pdfDescargar(items, name) {
  if (!items.length) return toast('No hay viajes cargados.');
  toast('Generando PDF…');
  try { const b = await pdfBlob(items); await shareOrDownload(new Blob([b], {type: 'application/pdf'}), name); } catch (e) { toast('No se pudo generar el PDF. Probá de nuevo con conexión.'); }
}

async function exportEmpleador() {
  const items = itemsMes();
  if (!items.length) return toast('No hay viajes cargados en ' + perLabel(per) + '.');
  const abiertas = items.filter(x => x.pl.estado !== 'cerrada').length;
  const proceed = async () => {
    toast('Generando Excel y PDF…');
    try {
      const e = S.empresa, pls = {}; items.forEach(x => pls[plKey(per, x.c.id)] = x.pl);
      const act = S.choferes.filter(c => c.activo !== false);
      const datos = {v: VER, periodo: per, empresa: e, choferes: act, planillas: pls, feriados: S.feriados, generado: new Date().toISOString()};
      const xb = await excelEmpleador(items, datos);
      const pb = await pdfBlob(items, datos);
      const base = `Planilla_km_${String(e.cuit).replace(/\D/g, '')}_${per}`;
      pendiente = {per, files: [{blob: xb, name: base + '.xlsx'}, {blob: new Blob([pb], {type: 'application/pdf'}), name: base + '.pdf'}]};
      pendiente.name = base + '.xlsx y .pdf';
      pendiente.soloPdf = isAndroid();
      const fl = pendiente.files.filter(f => !pendiente.soloPdf || /\.pdf$/.test(f.name)).map(f => new File([f.blob], f.name, {type: f.blob.type}));
      const canFile = !!(navigator.canShare && navigator.canShare({files: fl}));
      openSheet(sendSheet(mailEstudio(), canFile));
    } catch (err) { console.error(err); toast('No se pudieron generar los archivos. Probá de nuevo con conexión.'); }
  };
  if (abiertas) confirmBox(`Hay ${abiertas} planilla${abiertas > 1 ? 's' : ''} sin cerrar. ¿Enviar igual como borrador?`, 'Enviar igual', proceed); else proceed();
}

let pendiente = null;
function asunto(tipo) { const e = S.empresa; const base = `Planilla de km - ${e.razon} - CUIT ${e.cuit} - ${perLabel(pendiente.per)}`; return tipo === 'copia' ? 'COPIA PARA REVISAR - ' + base : S.envios[pendiente.per] ? 'REENVÍO - ' + base : base; }
const fh = ts => new Date(ts).toLocaleString('es-AR', {day: '2-digit', month: '2-digit', year: 'numeric', hour: '2-digit', minute: '2-digit'});
function sendSheet(m, canFile) {
  const ya = S.envios[pendiente.per], hist = (S.historial[pendiente.per] || []).slice().reverse(), mio = S.empresa.miEmail || '';
  const auto = envioAuto();
  const prim = auto ? `<button class="btn org w big" style="margin:0" data-a="send-auto">${ya ? 'Reenviar' : 'Enviar'} al estudio</button>` : canFile ? `<button class="btn org w big" style="margin:0" data-a="send-share">${ya ? 'Reenviar' : 'Enviar'} ${pendiente.soloPdf ? 'PDF' : 'Excel y PDF'} por Gmail</button>` : `<button class="btn org w big" style="margin:0" data-a="send-save">Descargar Excel y PDF</button>`;
  return `<div class="row"><h2 style="margin:0">${ya ? 'Reenviar planilla' : 'Enviar al estudio'}</h2><button class="ib" data-a="close-sheet" style="flex:none;color:var(--ink)" aria-label="Cerrar">✕</button></div>
  <p class="mut" style="margin:4px 0 0">${esc(perLabel(pendiente.per))}: ${pendiente.files.map(f => esc(f.name)).join(' y ')}</p>
  ${ya ? `<div class="card warns" style="margin:8px 0 0">Ya se envió el ${esc(fh(ya))}. El asunto va a decir <b>REENVÍO</b>.</div>` : ''}
  <label for="sendMail">Email del estudio (queda guardado)</label>
  <div class="row"><input id="sendMail" type="text" inputmode="email" autocapitalize="off" autocorrect="off" spellcheck="false" value="${esc(m)}" placeholder="estudio@ejemplo.com"><button class="btn" style="flex:none" data-a="copy-mail">Copiar</button></div>
  <label>Asunto</label><div class="row"><input id="sendSubj" readonly value="${esc(asunto())}"><button class="btn" style="flex:none" data-a="copy-subj">Copiar</button></div>
  ${auto ? `<div class="card" style="margin:8px 0 0">Tocá el botón naranja y listo: el Excel y el PDF llegan directo al estudio, sin pasar por Gmail. La app te avisa cuando el estudio los recibió.</div>` : ''}
  ${auto ? '' : canFile ? `<div class="card" style="margin:8px 0 0"><b>Cómo se envía (4 pasos)</b><ol style="margin:6px 0 0;padding-left:20px">
  <li>Tocá el botón naranja de abajo y elegí <b>Gmail</b>. El ${pendiente.soloPdf ? 'PDF ya va adjunto' : 'Excel y el PDF ya van adjuntos'}.</li>
  <li>En Gmail, tocá el renglón <b>"Para"</b>, mantené el dedo apretado y elegí <b>Pegar</b>: el mail del estudio ya queda copiado al tocar el botón naranja.</li>
  <li>Tocá el <b>avión de papel ➤</b> arriba a la derecha de Gmail. Ese es el botón Enviar. Si "Para" está vacío, Gmail no envía.</li>
  <li>Volvé a esta app y tocá <b>"Sí, ya ${ya ? 'reenvié' : 'envié'}"</b>.</li></ol></div>` : '<div class="hint">Este equipo no permite compartir archivos: usá el Plan B de abajo.</div>'}
  ${pendiente.soloPdf && !auto ? '<div class="card" style="margin:8px 0 0">En Android, Gmail solo acepta el <b>PDF</b> desde la app. No hace falta más: el PDF lleva todos los datos y el estudio arma el Excel desde ahí. <button class="btn w" style="margin-top:8px" data-a="send-xlsx">Si igual querés el Excel: descargarlo</button></div>' : ''}
  <div id="sendMsg" class="card warns" style="display:none;margin-top:8px"></div>
  <details class="card" style="margin-top:10px"><summary>Mandarme una copia para revisar</summary>
  <label for="myMail">Mi email</label><div class="row"><input id="myMail" type="text" inputmode="email" autocapitalize="off" autocorrect="off" spellcheck="false" value="${esc(mio)}" placeholder="tu@correo.com"><button class="btn" style="flex:none" data-a="copy-my">Copiar</button></div>
  <div style="margin-top:10px">${canFile ? '<button class="btn w" data-a="send-copia">Enviarme una copia</button>' : '<button class="btn w" data-a="send-save">Descargar Excel y PDF</button>'}</div>
  <div class="hint">La copia no cuenta como envío al estudio. Si encontrás un error, corregilo en la app y volvé a enviar: lo que cambies en el Excel no vuelve a la app.</div></details>
  <details class="card" ${canFile ? '' : 'open'}><summary><b>${auto ? 'Plan B: mandarlo por Gmail' : 'Plan B: si con el botón naranja no te sale'}</b></summary><ol style="margin:6px 0 0;padding-left:20px">
  <li><button class="btn w" data-a="send-save">Descargar Excel y PDF</button></li>
  <li style="margin-top:8px"><button class="btn w" data-a="send-mail">Abrir Gmail con el estudio y el asunto ya puestos</button></li>
  <li style="margin-top:8px">En Gmail tocá el <b>clip 📎</b> (arriba) → <b>Adjuntar archivo</b> → <b>Descargas</b> y elegí los dos archivos <b>Planilla_km_…</b></li>
  <li>Tocá el <b>avión de papel ➤</b> arriba a la derecha.</li>
  <li>Volvé acá y tocá <b>"Sí, ya ${ya ? 'reenvié' : 'envié'}"</b>.${auto ? `<button class="btn pri w" style="margin-top:6px" data-a="send-ok">Sí, ya ${ya ? 'reenvié' : 'envié'} por Gmail</button>` : ''}</li></ol></details>
  ${hist.length ? `<details class="card"><summary>Historial de envíos (${hist.length})</summary><ul style="margin:0;padding-left:18px">${hist.map(h => `<li>${esc(fh(h.ts))}: ${h.tipo === 'copia' ? 'copia a mi correo' : h.tipo === 'reenvio' ? 'reenvío al estudio' : 'envío al estudio'}</li>`).join('')}</ul></details>` : ''}
  <div class="sbar">${auto ? '' : `<div class="mut" style="font-size:13px;margin-bottom:6px">1) ${ya ? 'Reenviá' : 'Enviá'} los archivos · 2) Confirmá</div>`}${prim}
  ${auto ? '' : `<button class="btn pri w" style="margin-top:8px" data-a="send-ok">2) Sí, ya ${ya ? 'reenvié' : 'envié'} el archivo</button>`}</div>`;
}
function sendMsg(t, fallo, sinOk) { const d = $('#sendMsg'); if (d) { d.innerHTML = esc(t) + (fallo && !pendiente.soloPdf ? `<button class="btn org w" style="margin-top:10px" data-a="send-pdf">Enviar solo el PDF por Gmail</button>` : '') + (sinOk ? '' : `<button class="btn pri w" style="margin-top:8px" data-a="send-ok">Sí, ya ${S.envios[pendiente.per] ? 'reenvié' : 'envié'} el archivo</button>`); d.style.display = 'block'; d.scrollIntoView({block: 'center', behavior: 'smooth'}); } if (!fallo) toast(t); }
async function copiar(txt) { try { await navigator.clipboard.writeText(txt); toast('Copiado'); } catch (e) { toast('No se pudo copiar: mantené apretado el texto para copiarlo.'); } }
function bajar(blob, name) { const u = URL.createObjectURL(blob); const a = document.createElement('a'); a.href = u; a.download = name; document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(u), 4000); }
function enviarFirma() {
  const c = chof(view.id), pl = getPl(per, view.id), e = S.empresa;
  pickFile('image/*,application/pdf', true, async files => {
    if (!files.length) return;
    const titulo = `Planilla FIRMADA - ${e.razon} - CUIT ${e.cuit} - ${perLabel(per)} - ${c.nombre}`;
    if (navigator.canShare && navigator.canShare({files})) {
      try { await navigator.share({files, title: titulo, text: titulo + (mailEstudio() ? '. Para: ' + mailEstudio() : '')}); }
      catch (err) { if (err && err.name === 'AbortError') return; toast('No se pudo compartir. Mandá la foto por mail al estudio.'); return; }
      confirmBox('¿Pudiste enviar la hoja firmada al estudio?', 'Sí, la envié', () => { pl.firmaEnv = Date.now(); if (!pl.firmada) pl.firmada = ymd(new Date()); save(); render(); toast('Envío de la hoja firmada registrado'); });
    } else { copiar(titulo); toast('Este equipo no permite compartir archivos: mandá la foto por mail al estudio con este asunto (ya copiado).'); }
  });
}
async function enviar(modo) {
  if (!pendiente) return;
  const fl = solo => pendiente.files.filter(f => !solo || /\.pdf$/.test(f.name)).map(f => new File([f.blob], f.name, {type: f.blob.type})), bajarTodo = () => pendiente.files.forEach((f, i) => setTimeout(() => bajar(f.blob, f.name), i * 400)), name = pendiente.name, e = S.empresa, inp = $('#sendMail'), m = (inp && inp.value.trim()) || mailEstudio();
  if (mailOk(m) && e.estudioEmail !== m) { e.estudioEmail = m; save(); }
  const reg = tipo => { (S.historial[pendiente.per] = S.historial[pendiente.per] || []).push({ts: Date.now(), tipo}); save(); };
  if (modo === 'auto') {
    const btn = $('#pane [data-a=send-auto]'); if (btn) { if (btn.disabled) return; btn.disabled = true; btn.textContent = 'Enviando…'; }
    const tipo = S.envios[pendiente.per] ? 'reenvio' : 'estudio';
    try {
      const files = await Promise.all(pendiente.files.map(async f => ({name: f.name, b64: await b64(f.blob)})));
      const ctl = new AbortController(), to = setTimeout(() => ctl.abort(), 90000);
      const r = await fetch(S.envio.url, {method: 'POST', body: JSON.stringify({clave: S.envio.clave, cuit: e.cuit, razon: e.razon, periodo: pendiente.per, tipo, asunto: asunto(), files}), signal: ctl.signal});
      clearTimeout(to);
      const j = await r.json();
      if (!j.ok) throw new Error(j.error || 'error');
      reg(tipo); S.envios[pendiente.per] = Date.now(); save(); closeSheet(); render();
      openSheet(`<h2 style="margin-top:0">✓ ${tipo === 'reenvio' ? 'Reenviado' : 'Enviado'} al estudio</h2><p>El estudio recibió la planilla de ${esc(perLabel(pendiente.per))} (Excel y PDF).</p><div class="btns"><button class="btn pri w" data-a="close-sheet">Listo</button></div>`);
    } catch (err) {
      if (btn) { btn.disabled = false; btn.textContent = 'Probar de nuevo'; }
      const motivo = !navigator.onLine ? 'no hay conexión a internet' : err && err.message === 'clave' ? 'el link de envío no es válido (pedile al estudio el link nuevo)' : 'no se pudo conectar con el estudio';
      sendMsg('No se envió: ' + motivo + '. Probá de nuevo en un rato, o mandalo por Gmail con el Plan B de abajo.', false, true);
    }
    return;
  }
  if (modo === 'ok') { reg(S.envios[pendiente.per] ? 'reenvio' : 'estudio'); S.envios[pendiente.per] = Date.now(); save(); closeSheet(); render(); toast('Envío registrado'); return; }
  if (modo === 'copia') {
    const mi = ($('#myMail') && $('#myMail').value.trim()) || '';
    if (mi && mailOk(mi) && e.miEmail !== mi) { e.miEmail = mi; save(); }
    try { await navigator.share({files: fl(pendiente.soloPdf), title: asunto('copia'), text: 'Copia para revisar antes de enviar al estudio.'}); reg('copia'); toast('Copia compartida. No cuenta como envío al estudio.'); }
    catch (err) { if (!err || err.name !== 'AbortError') { bajarTodo(); toast('Se descargó el archivo para que lo revises.'); } }
    return;
  }
  if (modo === 'share' || modo === 'share-pdf') {
    if (modo === 'share-pdf') pendiente.soloPdf = true;
    if (mailOk(m) && navigator.clipboard) navigator.clipboard.writeText(m).catch(() => {});
    try { await navigator.share({files: fl(pendiente.soloPdf), title: asunto(), text: `Para: ${m}\nPlanilla de km de ${perLabel(pendiente.per)} - ${e.razon} (CUIT ${e.cuit}).`}); sendMsg('Acordate: en Gmail pegá el mail del estudio en "Para" y tocá el avión ➤. Cuando termines, tocá "Sí, ya ' + (S.envios[pendiente.per] ? 'reenvié' : 'envié') + '" abajo.'); }
    catch (err) { if (!err || err.name !== 'AbortError') { const sp = pendiente.soloPdf; sendMsg('El celular no dejó compartir (' + ((err && err.name) || 'error') + '). ' + (sp ? '' : 'Probá con el botón "Enviar solo el PDF". ') + 'Igual se descargaron los archivos: podés abrir Gmail y adjuntarlos con el clip desde Descargas. Después confirmá acá.', !sp); bajarTodo(); } }
  } else if (modo === 'mail') {
    if (!mailOk(m)) { toast('Escribí el email del estudio para abrir el mail.'); if (inp) inp.focus(); return; }
    const body = `[ANTES DE ENVIAR: tocá el clip, adjuntá ${name} desde Descargas y borrá este renglón]\n\nAdjunto la planilla de km de ${perLabel(pendiente.per)} de ${e.razon} (CUIT ${e.cuit}).`;
    setTimeout(() => { location.href = 'mailto:' + encodeURIComponent(m).replace('%40', '@') + '?subject=' + encodeURIComponent(asunto()) + '&body=' + encodeURIComponent(body); }, 100);
    toast('Acordate de adjuntar ' + name);
  } else { bajarTodo(); toast('Archivo guardado en Descargas'); }
}
async function importEstudio(files) {
  if (!needXlsx()) return;
  let ok = 0, bad = 0;
  for (const f of files) {
    try { const buf = await f.arrayBuffer(); const d = /\.pdf$/i.test(f.name) ? pdfDatos(buf) : unpackJson(XLSX.read(buf, {type: 'array'}).Sheets['_datos']);
      S.estudio.imports[String(d.empresa.cuit).replace(/\D/g, '') + '|' + d.periodo] = d; ok++; per = d.periodo; }
    catch (e) { bad++; }
  }
  save(); go({v: 'home'});
  toast(`${ok} archivo${ok === 1 ? '' : 's'} importado${ok === 1 ? '' : 's'}` + (bad ? `, ${bad} no reconocido${bad > 1 ? 's' : ''}` : ''));
}
async function exportEstudio() {
  const rows = view.rows || []; if (!rows.length) return;
  try {
    await needLibs(false);
    const r2 = n => Math.round(n * 100) / 100, div = S.estudio.divisor, cods = S.estudio.codigos, E = escalaDe(per);
    const wb = new ExcelJS.Workbook(), rs = wb.addWorksheet('Resumen', {pageSetup: {orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0}});
    rs.addRow(['Resumen planillas de km - ' + perLabel(per)]).font = {bold: true, size: 13};
    rs.addRow([E.desde ? `Escala de ${perLabel(E.desde)} · básico usado: ${S.estudio.baseKm === 'categoria' ? 'el de la categoría de cada chofer' : CLD + ' para todos'} · jornal = básico / ${div}` : 'Sin escala cargada: no se valoriza']); rs.addRow([]);
    const vh = CONC.map(c => c[1] + ' $');
    xlTabla(rs, ['Empleador', 'CUIT', 'Chofer', 'CUIL', 'Categoría', 'Patente', 'Estado', 'Firmada', 'Duplicado entregado', 'Viajes', 'Km recorridos', 'Km al 100%', 'Viático km', 'Control descarga', 'Días f/residencia', 'Cruces frontera', 'Avisos', 'Básico usado $'].concat(vh, ['Total $']),
      rows.map(x => { const T = x.r.T, S0 = salarioDe(x.c, per), row = [x.im.empresa.razon, x.im.empresa.cuit, x.c.nombre, x.c.cuil || '', catDe(x.c), x.pl.patente || x.c.patente || '', x.pl.estado === 'cerrada' ? 'Cerrada' : 'Abierta', x.pl.firmada ? dmy(x.pl.firmada) : 'No', x.pl.duplicado ? 'Sí' : 'No', T.viajes, T.km, T.km100, T.viat, T.cd, T.perm, T.cru, x.r.warns.join(' | '), S0 || ''];
        const v = S0 ? valuar(x.r, S0, div).map(z => r2(z[1])) : CONC.map(() => ''); row.push(...v, S0 ? r2(v.reduce((p, q) => p + q, 0)) : ''); return row; }),
      [24, 14, 24, 14, 18, 9, 9, 10, 10, 7, 10, 10, 10, 10, 10, 9, 30, 13].concat(vh.map(() => 14), [14]));
    // novedades: una fila por chofer y concepto, lista para cargar en el sistema de sueldos
    const nv = wb.addWorksheet('Novedades', {pageSetup: {orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0}});
    nv.addRow(['Novedades para liquidar - ' + perLabel(per) + ' (una fila por chofer y concepto; solo conceptos con cantidad)']).font = {bold: true, size: 12}; nv.addRow([]);
    const nrows = [];
    rows.forEach(x => {
      const S0 = salarioDe(x.c, per), base = [x.im.empresa.razon, x.im.empresa.cuit, x.c.nombre, x.c.cuil || '', catDe(x.c)];
      valuar(x.r, S0 || 0, div).forEach(([lab, imp, car, k, cant, u]) => { if (cant) nrows.push(base.concat([cods[k] || '', lab, r2(cant), u, S0 || '', S0 ? r2(imp) : '', car.startsWith('No') ? 'NR' : 'R'])); });
      (x.pl.licencias || []).forEach(L => nrows.push(base.concat([cods.lic || '', `${L.tipo} del ${dmy(L.d)} al ${dmy(L.h)}`, diasLic(L, per), 'días', '', '', ''])));
    });
    xlTabla(nv, ['Empleador', 'CUIT', 'Chofer', 'CUIL', 'Categoría', 'Código', 'Concepto', 'Cantidad', 'Unidad', 'Básico $', 'Importe $', 'R / NR'], nrows, [24, 14, 24, 14, 18, 10, 40, 10, 9, 13, 13, 7]);
    nv.addRow([]); nv.addRow(['R = remunerativo, NR = no remunerativo según el convenio (art. 39). Tratamiento ante ARCA y códigos LSD: confirmar por cliente. Antigüedad (32.4) no incluida.']).font = {italic: true, size: 9};
    nv.autoFilter = {from: {row: 3, column: 1}, to: {row: 3, column: 12}};
    const used = new Set(['resumen', 'novedades']);
    rows.forEach(x => xlPlanilla(wb, xlName(x.c.nombre + ' ' + (x.im.empresa.razon || ''), used), x.im.empresa, x.c, x.pl, x.r));
    shareOrDownload(await xlBlob(wb), `Resumen_km_${per}.xlsx`);
  } catch (e) { console.error(e); toast('No se pudo generar el Excel.'); }
}

/* ---------- importar nómina ---------- */
let nomPrev = null;
const normCuil = c => String(c ?? '').replace(/\D/g, '');
const fmtCuil = c => c.length === 11 ? c.slice(0, 2) + '-' + c.slice(2, 10) + '-' + c.slice(10) : c;
function leerNomina(wb) {
  const shName = wb.SheetNames.find(n => norm(n) === 'choferes') || wb.SheetNames.find(n => norm(n) !== 'instrucciones' && norm(n) !== 'empleador') || wb.SheetNames[0];
  const a = XLSX.utils.sheet_to_json(wb.Sheets[shName], {header: 1, defval: '', raw: false});
  const hi = a.findIndex(r => r.some(x => /cuil/i.test(x)) && r.some(x => /nombre/i.test(x)));
  if (hi < 0) throw new Error('No encontré la fila de títulos con "Apellido y nombre" y "CUIL".');
  const H = a[hi].map(x => norm(x)); const col = re => H.findIndex(h => re.test(h));
  const ci = {nombre: col(/nombre/), cuil: col(/cuil/), patente: col(/patente/), base: col(/residencia|localidad/), categoria: col(/categoria/), activo: col(/activo/)};
  const filas = [], errores = [], vistos = new Map();
  a.slice(hi + 1).forEach((r, k) => {
    const fila = hi + k + 2, g = key => ci[key] >= 0 ? String(r[ci[key]] ?? '').trim() : '';
    const nombre = g('nombre'); if (!nombre && !g('cuil')) return;
    if (/^ejemplo/i.test(nombre)) return;
    const cuil = normCuil(g('cuil'));
    if (!nombre) return errores.push(`Fila ${fila}: falta el nombre.`);
    if (cuil.length !== 11) return errores.push(`Fila ${fila} (${nombre}): el CUIL debe tener 11 números.`);
    if (!cuitOk(cuil)) return errores.push(`Fila ${fila} (${nombre}): el CUIL ${fmtCuil(cuil)} no es válido (dígito verificador).`);
    if (vistos.has(cuil)) return errores.push(`Fila ${fila} (${nombre}): CUIL repetido con la fila ${vistos.get(cuil)}.`);
    vistos.set(cuil, fila);
    filas.push({nombre, cuil: fmtCuil(cuil), patente: g('patente').toUpperCase().replace(/\s/g, ''), base: g('base'), categoria: g('categoria') || 'Conductor larga distancia', activo: !/^no$/i.test(g('activo'))});
  });
  let emp = null; const es = wb.SheetNames.find(n => norm(n) === 'empleador');
  if (es) { const b = XLSX.utils.sheet_to_json(wb.Sheets[es], {header: 1, defval: '', raw: false}); const row = b.slice(1).find(r => r.some(x => x) && !/^ejemplo/i.test(r[0])); if (row) emp = {razon: String(row[0]).trim(), cuit: String(row[1]).trim(), dom: String(row[2] || '').trim(), estudioEmail: String(row[3] || '').trim(), miEmail: String(row[4] || '').trim()}; }
  return {filas, errores, emp};
}
async function importarNomina(f) {
  if (!needXlsx() || !f) return;
  let d; try { d = leerNomina(XLSX.read(await f.arrayBuffer(), {type: 'array'})); } catch (e) { toast(e.message && e.message.length < 120 ? e.message : 'No se pudo leer el Excel.'); return; }
  const byCuil = c => S.choferes.find(x => normCuil(x.cuil) === normCuil(c));
  const nuevos = [], cambios = [], iguales = [];
  d.filas.forEach(r => { const ex = byCuil(r.cuil); if (!ex) return nuevos.push(r);
    const dif = ['nombre', 'patente', 'base', 'categoria'].filter(k => r[k] && String(ex[k] || '') !== r[k]).concat(ex.activo === false && r.activo ? ['activo'] : []);
    (dif.length ? cambios : iguales).push({r, ex, dif}); });
  let avisoEmp = '';
  if (d.emp && d.emp.cuit && normCuil(d.emp.cuit) !== normCuil(S.empresa.cuit)) avisoEmp = `El CUIT de la hoja Empleador (${esc(d.emp.cuit)}) no coincide con el de esta app (${esc(S.empresa.cuit)}). Revisá que sea la nómina correcta.`;
  nomPrev = {nuevos, cambios, emp: d.emp};
  const li = (arr, f) => arr.map(x => `<li>${f(x)}</li>`).join('');
  openSheet(`<div class="row"><h2 style="margin:0">Vista previa de la nómina</h2><button class="ib" data-a="close-sheet" style="flex:none;color:var(--ink)" aria-label="Cerrar">✕</button></div>
  ${avisoEmp ? `<div class="card warns">${avisoEmp}</div>` : ''}
  <h3 style="color:var(--ok)">Choferes nuevos (${nuevos.length})</h3>${nuevos.length ? `<ul>${li(nuevos, r => `<b>${esc(r.nombre)}</b> · CUIL ${esc(r.cuil)}${r.patente ? ' · ' + esc(r.patente) : ''}${r.base ? ' · ' + esc(r.base) : ''}`)}</ul>` : '<p class="mut">Ninguno.</p>'}
  <h3>Ya cargados con datos distintos (${cambios.length})</h3>${cambios.length ? `<ul>${li(cambios, x => `<b>${esc(x.ex.nombre)}</b>: ${x.dif.map(k => k === 'activo' ? 'reactivar' : `${({nombre: 'nombre', patente: 'patente', base: 'residencia', categoria: 'categoría'})[k]} "${esc(x.ex[k] || '-')}" → "${esc(x.r[k])}"`).join(', ')}`)}</ul>
  <div class="tog"><span>Actualizar estos choferes con los datos del Excel</span><input type="checkbox" id="nomUpd"></div>` : '<p class="mut">Ninguno.</p>'}
  ${iguales.length ? `<p class="mut">${iguales.length} chofer${iguales.length > 1 ? 'es' : ''} ya cargado${iguales.length > 1 ? 's' : ''} sin cambios.</p>` : ''}
  ${d.errores.length ? `<div class="card warns"><b>Filas con errores (no se importan)</b><ul style="margin:6px 0 0;padding-left:18px">${li(d.errores, esc)}</ul><div class="hint">Corregilas en el Excel y volvé a importar.</div></div>` : ''}
  <div class="btns"><button class="btn pri" data-a="nom-ok" ${nuevos.length || cambios.length ? '' : 'disabled'}>Importar</button><button class="btn" data-a="close-sheet">Cancelar</button></div>`);
}
function confirmarNomina() {
  if (!nomPrev) return;
  const upd = $('#nomUpd') && $('#nomUpd').checked;
  nomPrev.nuevos.forEach(r => S.choferes.push({id: uid(), ...r}));
  if (upd) nomPrev.cambios.forEach(({r, ex}) => { ['nombre', 'patente', 'base', 'categoria'].forEach(k => { if (r[k]) ex[k] = r[k]; }); if (r.activo) ex.activo = true; });
  const e = nomPrev.emp;
  if (e && S.empresa) { if (!S.empresa.estudioEmail && mailOk(e.estudioEmail)) S.empresa.estudioEmail = e.estudioEmail; if (!S.empresa.miEmail && mailOk(e.miEmail)) S.empresa.miEmail = e.miEmail; if (!S.empresa.dom && e.dom) S.empresa.dom = e.dom; }
  const n = nomPrev.nuevos.length, u = upd ? nomPrev.cambios.length : 0; nomPrev = null;
  save(); closeSheet(); go({v: 'home'}); toast(`${n} chofer${n === 1 ? '' : 'es'} nuevo${n === 1 ? '' : 's'}` + (u ? `, ${u} actualizado${u === 1 ? '' : 's'}` : ''));
}

/* ---------- copia de seguridad ---------- */
function backup() { S.ultimoBackup = Date.now(); save(); shareOrDownload(new Blob([JSON.stringify(S)], {type: 'application/json'}), `copia_planilla_km_${ymd(new Date())}.json`); render(); }
function pickFile(accept, multiple, cb) { const i = document.createElement('input'); i.type = 'file'; i.accept = accept; i.multiple = multiple; i.onchange = () => cb([...i.files]); i.click(); }
function restore() { pickFile('.json,application/json', false, async ([f]) => { if (!f) return; try { const d = JSON.parse(await f.text()); if (!d || !d.planillas) throw 0; confirmBox('Esto reemplaza los datos de este celular por los de la copia. ¿Continuar?', 'Restaurar', () => { S = d; save(); go({v: 'home'}); toast('Copia restaurada'); }); } catch (e) { toast('El archivo no es una copia válida.'); } }); }

function confirmBox(msg, ok, fn) {
  openSheet(`<p style="font-size:18px">${esc(msg)}</p><div class="btns"><button class="btn pri" data-a="cb-ok">${esc(ok)}</button><button class="btn" data-a="close-sheet">Cancelar</button></div>`);
  confirmBox.fn = fn;
}
function menu() {
  const est = S.modo === 'estudio';
  openSheet(`<div class="row"><h2 style="margin:0">Menú</h2><button class="ib" data-a="close-sheet" style="flex:none;color:var(--ink)" aria-label="Cerrar">✕</button></div><div class="btns" style="flex-direction:column">
  ${est ? '' : '<button class="btn w" data-a="mis">Mis planillas y envíos</button><button class="btn w" data-a="m-emp">Datos del empleador</button><button class="btn w" data-a="nom-imp">Importar nómina desde Excel</button><button class="btn w" data-a="nom-tpl">Descargar plantilla de nómina</button>'}
  ${standalone() ? '' : '<button class="btn w" data-a="m-inst">Poner la app en la pantalla del celular</button>'}
  <button class="btn w" data-a="m-fer">Feriados nacionales</button>
  <button class="btn w" data-a="backup">Exportar copia de seguridad</button>
  <button class="btn w" data-a="restore">Restaurar copia de seguridad</button>
  ${est ? '' : '<button class="btn w" data-a="m-bajas">Ver choferes dados de baja</button>'}
  <button class="btn w" data-a="m-modo">Cambiar a modo ${est ? 'empleador' : 'estudio'}</button></div>
  <p class="mut" style="margin-top:14px">Los datos se guardan solo en este dispositivo. Exportá una copia de seguridad al menos una vez por mes.</p><p class="mut" style="font-size:12px">Versión de la app: ${APPV}</p>`);
}

/* ---------- eventos ---------- */
function formObj(f) { const o = {}; new FormData(f).forEach((v, k) => o[k] = typeof v === 'string' ? v.trim() : v); return o; }

document.addEventListener('click', ev => {
  const b = ev.target.closest('[data-a]'); if (!b) return;
  const a = b.dataset.a, id = b.dataset.id;
  const cruBtn = d => { const o = $('#cruO'); o.textContent = Math.max(0, num(o.textContent) + d); };
  switch (a) {
    case 'modo-empleador': S.modo = 'empleador'; save(); go({v: 'home'}); break;
    case 'modo-estudio': S.modo = 'estudio'; save(); go({v: 'home'}); break;
    case 'menu': menu(); break;
    case 'close-sheet': closeSheet(); break;
    case 'cb-ok': closeSheet(); confirmBox.fn && confirmBox.fn(); break;
    case 'home': if (view.v === 'planilla' || view.v === 'ver' || view.v === 'chofer' && !view.from) go({v: 'home'}); else if (view.from) go({v: 'planilla', id: view.from}); else go({v: 'home'}); break;
    case 'per-1': case 'per+1': per = perShift(per, a === 'per-1' ? -1 : 1); render(); break;
    case 'open': go({v: 'planilla', id}); break;
    case 'vista-tabla': S.vistaTabla = true; save(); render(); break;
    case 'vista-tarjetas': S.vistaTabla = false; save(); render(); break;
    case 'new-chofer': go({v: 'chofer'}); break;
    case 'edit-chofer': go({v: 'chofer', id, from: id}); break;
    case 'baja': confirmBox('¿Dar de baja a este chofer? Sus planillas anteriores se conservan.', 'Dar de baja', () => { chof(view.id).activo = false; save(); go({v: 'home'}); }); break;
    case 'new-trip': {
      const pl = getPl(per, view.id, true); const last = calc(pl, chof(view.id), fer()).rows.slice(-1)[0];
      const d = last ? last.lf : per + '-01';
      openSheet(tripForm({id: '', sf: d, lf: d, sd: last ? last.la : '', cruces: 0}, true)); break; }
    case 'vuelta': {
      const pl = getPl(per, view.id, true); const l = calc(pl, chof(view.id), fer()).rows.slice(-1)[0]; const f = $('#fTrip');
      f.sd.value = l.la; f.la.value = l.sd; f.km.value = l.km; f.sf.value = l.lf; f.lf.value = l.lf; f.sh.focus(); break; }
    case 'edit-trip': { const t = getPl(per, view.id).viajes.find(x => x.id === id); if (t) openSheet(tripForm(t, false)); break; }
    case 'del-trip': { const pl = getPl(per, view.id); const tid = $("#fTrip").tid.value; confirmBox('¿Borrar este viaje?', 'Borrar', () => { pl.viajes = pl.viajes.filter(x => x.id !== tid); pl.modTs = Date.now(); save(); render(); }); break; }
    case 'cru-': cruBtn(-1); break;
    case 'cru+': cruBtn(1); break;
    case 'close': {
      const c = chof(view.id), pl = getPl(per, view.id), r = calc(pl, c, fer());
      const doIt = () => { pl.estado = 'cerrada'; pl.cerradaTs = Date.now(); save(); render(); toast('Planilla cerrada'); };
      confirmBox(r.warns.length ? `¿Cerrar la planilla de ${perLabel(per)}? ${r.warns.length > 1 ? `Los ${r.warns.length} avisos no impiden` : 'El aviso no impide'} cerrar: van en el Excel para que el estudio los revise.` : `¿Cerrar la planilla de ${perLabel(per)}? Después podés reabrirla si hace falta.`, 'Cerrar', doIt);
      break; }
    case 'lic-del': { const pl = getPl(per, view.id); pl.licencias.splice(+b.dataset.i, 1); pl.modTs = Date.now(); save(); render(); break; }
    case 'firma-env': enviarFirma(); break;
    case 'reopen': { const pl = getPl(per, view.id); pl.estado = 'abierta'; delete pl.cerradaTs; save(); render(); break; }
    case 'print-one': { const c = chof(view.id), pl = getPl(per, view.id); pdfDescargar([{empresa: S.empresa, c, pl, r: calc(pl, c, fer())}], `Planilla_km_${per}_${c.nombre.replace(/[^\wÁÉÍÓÚáéíóúÑñ]+/g, '_')}.pdf`); break; }
    case 'print-all': pdfDescargar(itemsMes(), `Planillas_km_${String(S.empresa.cuit).replace(/\D/g, '')}_${per}.pdf`); break;
    case 'export': exportEmpleador(); break;
    case 'instalar': if (bip) { const e = bip; bip = null; e.prompt(); e.userChoice.then(c => { if (c.outcome !== 'accepted') render(); }).catch(() => {}); } break;
    case 'instalar-no': S.noInstalarHasta = Date.now() + 7 * 864e5; save(); render(); break;
    case 'goper': per = b.dataset.p; go({v: 'home'}); break;
    case 'mis': closeSheet(); go({v: 'mis'}); break;
    case 'mis-env': per = b.dataset.p; exportEmpleador(); break;
    case 'send-share': enviar('share'); break;
    case 'send-pdf': enviar('share-pdf'); break;
    case 'send-xlsx': { const f = pendiente && pendiente.files.find(x => /\.xlsx$/.test(x.name)); if (f) { bajar(f.blob, f.name); toast('Excel guardado en Descargas'); } break; }
    case 'send-mail': enviar('mail'); break;
    case 'send-save': enviar('save'); break;
    case 'send-ok': enviar('ok'); break;
    case 'send-auto': enviar('auto'); break;
    case 'nom-imp': closeSheet(); pickFile('.xlsx,.xls,.csv', false, ([f]) => importarNomina(f)); break;
    case 'nom-ok': confirmarNomina(); break;
    case 'nom-tpl': closeSheet(); fetch('plantilla_nomina.xlsx').then(r => r.blob()).then(b => bajar(b, 'Plantilla_nomina_choferes.xlsx')).catch(() => toast('No se pudo descargar la plantilla. Probá con conexión.')); break;
    case 'send-copia': enviar('copia'); break;
    case 'copy-my': { const v = $('#myMail').value.trim(); if (!mailOk(v)) toast('Escribí primero tu email.'); else { S.empresa.miEmail = v; save(); copiar(v); } break; }
    case 'copy-mail': { const v = $('#sendMail').value.trim(); if (!mailOk(v)) toast('Escribí primero el email del estudio.'); else copiar(v); break; }
    case 'copy-subj': copiar($('#sendSubj').value); break;
    case 'backup': closeSheet(); backup(); break;
    case 'restore': closeSheet(); restore(); break;
    case 'm-emp': closeSheet(); go({v: 'empresa'}); break;
    case 'm-inst': closeSheet(); S.noInstalarHasta = 0; save(); if (bip) document.querySelector('[data-a=instalar]')?.click(); render(); window.scrollTo(0, 0); break;
    case 'm-fer': closeSheet(); go({v: 'ajustes'}); break;
    case 'm-modo': closeSheet(); S.modo = S.modo === 'estudio' ? 'empleador' : 'estudio'; save(); go({v: 'home'}); break;
    case 'm-bajas': { const bj = S.choferes.filter(c => c.activo === false);
      openSheet(`<h2>Choferes dados de baja</h2>${bj.length ? bj.map(c => `<div class="card row"><span>${esc(c.nombre)}</span><button class="btn" style="flex:none" data-a="alta" data-id="${esc(c.id)}">Reactivar</button></div>`).join('') : '<p class="mut">No hay.</p>'}<button class="btn w" data-a="close-sheet">Cerrar</button>`); break; }
    case 'alta': chof(id).activo = true; save(); closeSheet(); render(); break;
    case 'save-fer': { const l = $('#ferTxt').value.split(/\s+/).filter(x => /^\d{4}-\d{2}-\d{2}$/.test(x)); S.feriados = [...new Set(l)].sort(); save(); toast(S.feriados.length + ' feriados guardados'); break; }
    case 'import': pickFile('.xlsx,.pdf,application/pdf', true, importEstudio); break;
    case 'export-est': exportEstudio(); break;
    case 'ver': go({v: 'ver', i: +b.dataset.i, rows: view.rows}); break;
    case 'print-ver': { const x = view.rows[view.i]; pdfDescargar([{empresa: x.im.empresa, c: x.c, pl: x.pl, r: x.r}], `Planilla_km_${per}.pdf`); break; }
    case 'print-est': pdfDescargar((view.rows || []).map(x => ({empresa: x.im.empresa, c: x.c, pl: x.pl, r: x.r})), `Planillas_km_${per}.pdf`); break;
  }
});
document.addEventListener('keydown', e => { if ((e.key === 'Enter' || e.key === ' ') && e.target.matches('[role=button]')) { e.preventDefault(); e.target.click(); } });
$('#sheet').addEventListener('click', e => { if (e.target.id === 'sheet') closeSheet(); });

document.addEventListener('input', e => {
  const f = e.target.form;
  if (f && f.id === 'fTrip' && (e.target.name === 'oi' || e.target.name === 'of')) { const d = num(f.of.value) - num(f.oi.value); if (f.oi.value && f.of.value && d > 0) f.km.value = d; }
  if (f && f.id === 'fTrip' && e.target.name === 'sf' && (!f.lf.value || f.lf.value < f.sf.value)) f.lf.value = f.sf.value;
  if (e.target.id === 'myMail') { const v = e.target.value.trim(); if (mailOk(v) && S.empresa) { S.empresa.miEmail = v; save(); } }
  if (e.target.id === 'sendMail') { const v = e.target.value.trim(); if (mailOk(v) && S.empresa) { S.empresa.estudioEmail = v; save(); } }
  if (e.target.dataset && e.target.dataset.cat) { const v = e.target.value.replace(/[^\d.,]/g, ''), E = S.estudio.escalas[per] = S.estudio.escalas[per] || {}; if (v) E[e.target.dataset.cat] = v; else delete E[e.target.dataset.cat]; save(); }
  if (e.target.dataset && e.target.dataset.cod) { S.estudio.codigos[e.target.dataset.cod] = e.target.value.trim(); save(); }
});
document.addEventListener('change', e => {
  if (e.target.dataset && e.target.dataset.cat) render();
  if (e.target.id === 'baseKm') { S.estudio.baseKm = e.target.value; save(); render(); }
});

document.addEventListener('submit', e => {
  e.preventDefault(); const f = e.target, o = formObj(f);
  if (f.id === 'fEmp') {
    if (!cuitOk(o.cuit)) { toast('El CUIT no es válido (revisá el dígito verificador).'); return; }
    if (o.estudioEmail && !mailOk(o.estudioEmail)) { toast('El email del estudio no es válido.'); return; }
    if (o.miEmail && !mailOk(o.miEmail)) { toast('Tu email no es válido.'); return; }
    const dia = Math.round(num(o.diaEntrega)); if (o.diaEntrega && !(dia >= 1 && dia <= 28)) { toast('El día para enviar tiene que estar entre 1 y 28.'); return; }
    S.empresa = {razon: o.razon, cuit: o.cuit.replace(/\D/g, '').replace(/^(\d{2})(\d{8})(\d)$/, '$1-$2-$3'), dom: o.dom, estudioEmail: o.estudioEmail, miEmail: o.miEmail, diaEntrega: dia || DIA_ENTREGA, alta: (S.empresa && S.empresa.alta) || Date.now()}; save(); go({v: 'home'});
  } else if (f.id === 'fCh') {
    if (o.cuil && !cuitOk(o.cuil)) { toast('El CUIL no es válido.'); return; }
    o.patente = (o.patente || '').toUpperCase().replace(/\s/g, '');
    if (normCuil(o.cuil).length === 11) o.cuil = fmtCuil(normCuil(o.cuil));
    if (view.id) { Object.assign(chof(view.id), o); save(); view.from ? go({v: 'planilla', id: view.from}) : go({v: 'home'}); }
    else { const nid = uid(); S.choferes.push({id: nid, activo: true, ...o}); save(); go({v: 'planilla', id: nid}); toast('Chofer guardado. Ahora cargá sus viajes.'); }
  } else if (f.id === 'fLic') {
    if (!o.d || !o.h) { toast('Completá desde y hasta.'); return; }
    if (o.h < o.d) { toast('La fecha "hasta" no puede ser anterior a "desde".'); return; }
    const pl = getPl(per, view.id, true); (pl.licencias = pl.licencias || []).push({d: o.d, h: o.h, tipo: o.tipo}); pl.licencias.sort((a, b) => a.d < b.d ? -1 : 1); pl.modTs = Date.now(); save(); render(); toast('Licencia agregada');
  } else if (f.id === 'fFirma') {
    const pl = getPl(per, view.id); pl.firmada = o.firmada || ''; pl.duplicado = !!f.duplicado.checked; save(); render(); toast(pl.firmada ? 'Firma registrada' : 'Datos de firma guardados');
  } else if (f.id === 'fPl') {
    const pl = getPl(per, view.id, true); pl.numero = o.numero; pl.patente = (o.patente || '').toUpperCase().replace(/\s/g, ''); save(); render(); toast('Datos guardados');
  } else if (f.id === 'fTrip') {
    const pl = getPl(per, view.id, true);
    const falta = [['sf', 'la fecha de salida'], ['sd', 'el lugar de salida'], ['lf', 'la fecha de llegada'], ['la', 'el lugar de llegada'], ['km', 'los km recorridos']].find(([k]) => !f[k].value);
    if (falta) { toast('Falta completar ' + falta[1] + '.'); f[falta[0]].focus(); f[falta[0]].scrollIntoView({block: 'center'}); return; }
    if (o.sf.slice(0, 7) !== per) { toast('La fecha de salida tiene que ser de ' + perLabel(per) + '.'); return; }
    if (o.lf < o.sf || (o.lf === o.sf && o.sh && o.lh && o.lh < o.sh)) { toast('La llegada no puede ser anterior a la salida.'); return; }
    if (!(num(o.km) > 0)) { toast('Cargá los km recorridos.'); return; }
    const t = {id: o.tid || uid(), sf: o.sf, sh: o.sh, sd: o.sd, lf: o.lf, lh: o.lh, la: o.la, oi: o.oi, of: o.of, km: num(o.km), km100: blank(o.km100) ? '' : num(o.km100), perm: blank(o.perm) ? '' : num(o.perm),
      cd: !!f.cd.checked, cruces: num($('#cruO').textContent), cruTF: !!f.cruTF.checked, cord: !!f.cord.checked, sur: !!f.sur.checked, obs: o.obs};
    const i = pl.viajes.findIndex(x => x.id === t.id); if (i >= 0) pl.viajes[i] = t; else pl.viajes.push(t); pl.modTs = Date.now();
    save(); closeSheet(); render(); toast('Viaje guardado');
  }
});

load(); render();
if ('serviceWorker' in navigator && location.protocol === 'https:') {
  const habia = !!navigator.serviceWorker.controller;
  navigator.serviceWorker.register('sw.js').then(reg => document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible') reg.update().catch(() => {}); })).catch(() => {});
  navigator.serviceWorker.addEventListener('controllerchange', () => { if (!habia || $('#upd')) return; const d = document.createElement('button'); d.id = 'upd'; d.className = 'btn org'; d.style.cssText = 'position:fixed;top:10px;left:50%;transform:translateX(-50%);z-index:40;box-shadow:0 4px 12px rgba(0,0,0,.25)'; d.textContent = 'Hay una versión nueva: tocá para actualizar'; d.onclick = () => location.reload(); document.body.appendChild(d); });
}
window.__calc = calc; // para pruebas
}
