/* Incidentes DVEN · seguimiento de investigaciones y medidas correctivas
   Página estática (GitHub Pages) + Supabase. Las tablas son privadas: todo pasa por funciones
   que validan la cuenta de quien está conectado (ver supabase.sql). */
'use strict';
const VERSION = '202612311715';   /* debe coincidir con version.txt y con ?v= en index.html */
const SUPABASE_URL = 'https://tsobrsncdktekjjfdnaf.supabase.co';
const SUPABASE_KEY = 'sb_publishable_S7CUosrgZrqYTfnLZqHYPg_dUhNKkeK';

/* ---------------- listas (mismas del Excel) ---------------- */
const DIRS = ['SUPERINTENDENCIA DE OPERACIONES', 'SUPERINTENDENCIA DE MANTENIMIENTO Y PROYECTOS', 'DIRECCIÓN DE SERVICIOS Y LOGÍSTICA', 'DIRECCIÓN DE ABASTECIMIENTO',
  'CALIDAD Y BALANCE METALÚRGICO', 'DIRECCIÓN DE SEGURIDAD Y SALUD OCUPACIONAL', 'DIRECCIÓN DE GESTIÓN PERSONAS', 'DIRECCIÓN GESTIÓN COMUNITARIA',
  'DIRECCIÓN DE COMUNICACIONES', 'DIRECCIÓN DE AMBIENTE Y TERRITORIO'];
const ASESORES = ['JUDITH OLMOS FERRADA', 'VALERIA SOTO CONTRERAS', 'IAN VEGA MENDOZA', 'JAVIERA SÁEZ AHUMADA', 'PAULO LEMUS VILLALOBOS', 'SEBASTIÁN VILCHES VERGARA',
  'DIEGO VILLARROEL NAVARRO', 'ANDRÉS GUERRA CISTERNAS', 'FELIPE RUBILAR VERDEJO'];
/* Procedimiento 2.2.2: tipo → días hábiles para el informe */
const TIPOS = [['ACCIDENTE FATAL O GRAVE', 20], ['EVENTO SIGNIFICATIVO CON LESIÓN', 15], ['EVENTO SIGNIFICATIVO SIN LESIÓN', 10],
  ['REPORTE PREVENTIVO (RELEVANTE Y/O REPETITIVO)', 10], ['REPORTE PREVENTIVO', 3], ['ACCIDENTE CTP Y STP, SIN POTENCIAL DE FATALIDAD', 10],
  ['INCIDENTE OPERACIONAL / DAÑO MATERIAL', 3]];
const CLASIF = ['CTP', 'STP', 'INCIDENTE OPERACIONAL'];
const CALIFS = ['EVENTO NO SIGNIFICATIVO', 'EVENTO SIGNIFICATIVO SIN LESIÓN', 'EVENTO SIGNIFICATIVO CON LESIÓN', 'SIN CALIFICACIÓN'];
const METS = ['ICAM', 'ICAM ABREVIADO', 'DEFINICIÓN Y CIERRE DE ACCIONES', 'REPORTE PREVENTIVO', 'REPORTE DE PELIGRO', 'SIN INVESTIGACIÓN'];
const L_NOTA = ['ENVIADA', 'PENDIENTE', 'NO APLICA'], L_ARBOL = ['ENTREGADO', 'PENDIENTE', 'NO APLICA'],
  L_INF = ['ENTREGADO', 'PENDIENTE', 'NO APLICA'], L_CAL = ['REALIZADO', 'PENDIENTE', 'NO APLICA'];
const L_MED = ['Realizada', 'En proceso', 'Sin evidencia'];
const OKV = ['ENVIADA', 'ENTREGADO', 'REALIZADO'];
/* Feriados Chile (días hábiles del plazo del informe) */
const FERIADOS = new Set(['2026-01-01', '2026-04-03', '2026-04-04', '2026-05-01', '2026-05-21', '2026-06-21', '2026-06-29', '2026-07-16', '2026-08-15',
  '2026-09-18', '2026-09-19', '2026-10-12', '2026-10-31', '2026-11-01', '2026-12-08', '2026-12-25',
  '2027-01-01', '2027-03-26', '2027-03-27', '2027-05-01', '2027-05-21', '2027-06-21', '2027-06-28', '2027-07-16', '2027-08-15', '2027-09-17',
  '2027-09-18', '2027-09-19', '2027-10-11', '2027-10-31', '2027-11-01', '2027-12-08', '2027-12-25']);
const MESES = ['Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio', 'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre'];
const C = { te: '#0098AA', ye: '#F4AA00', or: '#E55302', gr: '#8A99A3', ok: '#1E9A4A', no: '#D32F2F', ink: '#1C2B33' };

/* ---------------- utilidades ---------------- */
const $ = (s, r = document) => r.querySelector(s), $$ = (s, r = document) => [...r.querySelectorAll(s)];
const esc = v => String(v ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const pad = n => String(n).padStart(2, '0');
const hoyISO = () => { const d = new Date(); return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`; };
const fmt = iso => iso ? `${iso.slice(8, 10)}-${iso.slice(5, 7)}-${iso.slice(0, 4)}` : '';
const dias = (a, b) => Math.round((Date.parse(b + 'T00:00:00Z') - Date.parse(a + 'T00:00:00Z')) / 864e5);
const pct = (a, b) => b ? a / b : null;
const pctTxt = p => p == null ? '—' : Math.round(p * 100) + '%';
const pcCol = p => p == null ? C.gr : p >= .9 ? C.ok : p >= .7 ? C.ye : C.or;
function workday(iso, n) {
  if (!iso || !n) return '';
  const d = new Date(iso + 'T00:00:00Z');
  while (n > 0) { d.setUTCDate(d.getUTCDate() + 1); const w = d.getUTCDay(), s = d.toISOString().slice(0, 10); if (w !== 0 && w !== 6 && !FERIADOS.has(s)) n--; }
  return d.toISOString().slice(0, 10);
}
const plazoInforme = ev => { const t = TIPOS.find(x => x[0] === (ev.tipo || '').toUpperCase()); return t && ev.fecha ? workday(ev.fecha, t[1]) : ''; };
const calidadDef = met => !met ? '' : (met === 'ICAM' || met === 'ICAM ABREVIADO') ? 'PENDIENTE' : 'NO APLICA';
const clasifDef = t => !t ? '' : (t === 'INCIDENTE OPERACIONAL / DAÑO MATERIAL' || t === 'EVENTO SIGNIFICATIVO SIN LESIÓN' || t.startsWith('REPORTE')) ? 'INCIDENTE OPERACIONAL' : '';
const stClass = v => !v ? '' : OKV.includes(v) ? 'okp' : v === 'PENDIENTE' ? 'nop' : 'grp';
const clClass = v => v === 'CTP' ? 'ctp' : v === 'STP' ? 'stp' : v === 'INCIDENTE OPERACIONAL' ? 'io' : '';
const clTxt = v => v === 'INCIDENTE OPERACIONAL' ? 'Operacional' : v;
const cap1 = v => v ? v.charAt(0).toUpperCase() + v.slice(1).toLowerCase() : '';
const clChip = v => v ? `<span class="st ${clClass(v)}">${esc(clTxt(v))}</span>` : '<span class="st ln">Sin clasificar</span>';
const ICON = {
  arrow: '<svg class="i" viewBox="0 0 24 24"><path d="M5 12h14M13 6l6 6-6 6"/></svg>',
  back: '<svg class="i" viewBox="0 0 24 24"><path d="M19 12H5M11 18l-6-6 6-6"/></svg>',
  plus: '<svg class="i" viewBox="0 0 24 24"><path d="M12 5v14M5 12h14"/></svg>',
  save: '<svg class="i" viewBox="0 0 24 24"><path d="M19 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11l5 5v11a2 2 0 0 1-2 2z"/><path d="M17 21v-8H7v8M7 3v5h8"/></svg>',
  trash: '<svg class="i" viewBox="0 0 24 24"><path d="M3 6h18M8 6V4h8v2M19 6l-1 14H6L5 6"/></svg>',
  dl: '<svg class="i" viewBox="0 0 24 24"><path d="M12 3v12M7 10l5 5 5-5"/><path d="M5 21h14"/></svg>',
  edit: '<svg class="i" viewBox="0 0 24 24"><path d="M12 20h9"/><path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L7 19l-4 1 1-4z"/></svg>',
  open: '<svg class="i" viewBox="0 0 24 24" style="width:13px;height:13px"><path d="M14 3h7v7M10 14 21 3M21 14v5a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h5"/></svg>'
};
/* N° Flash: los de 2026 usan el número tal cual (57). Desde 2027 el número parte en 001 cada año y llega del Informe Flash
   como año*1000 + número, para no repetir la llave: 2027001 se muestra 001-2027. */
const anioF = id => id > 99999 ? Math.floor(id / 1000) : 2026;
const nF = id => id > 99999 ? `${String(id % 1000).padStart(3, '0')}-${anioF(id)}` : String(id);
const yF = id => id > 99999 ? ' y' : '';
function toast(msg, err) { const t = $('#toast'); t.textContent = msg; t.classList.toggle('err', !!err); t.classList.add('on'); clearTimeout(toast.t); toast.t = setTimeout(() => t.classList.remove('on'), err || msg.length > 80 ? 8000 : 3000); }
function modal(title, text, buttons) {
  return new Promise(res => {
    const m = $('#modal');
    m.innerHTML = `<div class="modal"><div class="cd" role="dialog" aria-modal="true"><h3>${esc(title)}</h3><p>${text}</p><div class="ctas">${buttons.map((b, i) => `<button type="button" class="cta sm ${b.cls || ''}" data-i="${i}">${esc(b.t)}</button>`).join('')}</div></div></div>`;
    m.querySelectorAll('[data-i]').forEach(b => b.onclick = () => { m.innerHTML = ''; res(buttons[+b.dataset.i].v); });
    m.querySelector('[data-i]').focus();
  });
}

/* ---------------- datos ---------------- */
/* Sesión: la misma cuenta del MUP y del Reporte de Incidentes, que comparten 'mup_sesion' por estar en el mismo sitio.
   La base decide quién puede entrar (tabla sso_acceso) y anota el nombre de la cuenta en cada cambio. */
const TK = 'mup_sesion';
const leerSesion = () => { try { return localStorage.getItem(TK) || ''; } catch (e) { return ''; } };
const guardarSesion = t => { try { t ? localStorage.setItem(TK, t) : localStorage.removeItem(TK); } catch (e) { } };
try { ['inc_clave', 'inc_nombre'].forEach(k => localStorage.removeItem(k)); } catch (e) { }   // contraseña compartida que se usaba antes
let TOKEN = leerSesion(), QUIEN = '';
const sb = window.supabase.createClient(SUPABASE_URL, SUPABASE_KEY, { auth: { persistSession: false }, global: { fetch: (d, o = {}) => { const h = new Headers(o.headers); if (TOKEN) h.set('x-mup-sesion', TOKEN); return fetch(d, { ...o, headers: h }); } } });
let EV = [], MED = {}, LOADED = false;
async function llamar(fn, args) { const { data, error } = await sb.rpc(fn, args); if (error) throw error; return data; }
async function rpc(fn, args) {
  try { return await llamar(fn, args); }
  catch (e) {
    if (e.code === '28000') salir('Tu sesión venció. Vuelve a ingresar.', true);
    else if (e.code === '42501') salir('Tu cuenta ya no tiene acceso a esta sección.');
    throw e;
  }
}
async function cargar() {
  const d = await rpc('inc_datos', {});
  EV = d.eventos || []; MED = {};
  (d.medidas || []).forEach(m => (MED[m.evento_id] = MED[m.evento_id] || []).push(m));
  EV.forEach(e => { MED[e.id] = (MED[e.id] || []).sort((a, b) => a.orden - b.orden); });
  LOADED = true; setLive(true);
}
function setLive(ok) { const l = $('#live'); l.className = 'live ' + (ok ? 'ok' : 'err'); l.textContent = ok ? 'En vivo' : 'Sin conexión'; }

/* ---------------- cálculos por evento (equivalentes al Excel) ---------------- */
const REQ = [['fecha', 'Fecha'], ['empresa', 'Empresa'], ['direccion', 'Dirección'], ['tipo', 'Tipo de incidente'], ['clasificacion', 'CTP / STP / Incidente operacional'],
  ['asesor', 'Asesor'], ['responsable_inv', 'Responsable investigación'], ['descripcion', 'Descripción'], ['nota_estado', 'Nota interna / correo'],
  ['arbol', 'Árbol de decisión'], ['calificacion', 'Calificación'], ['metodologia', 'Metodología'], ['informe_final', 'Informe final'], ['calidad', 'Verificación de adherencia']];
const medVacia = m => !['medida', 'responsable', 'plazo', 'plazo_txt', 'obs'].some(k => (m[k] || '').toString().trim());
const medIncompleta = m => !medVacia(m) && (!m.medida || !m.responsable || !m.estado || (!m.plazo && !m.plazo_txt));
function situacion(m, hoy = hoyISO()) {
  if (!m.medida) return null;
  if (m.estado === 'Realizada') return { t: 'Cerrada', c: 'ok' };
  if (!m.plazo && (m.plazo_txt || '').toUpperCase() === 'POR DEFINIR') return { t: 'Plazo por definir', c: 'hoy' };
  if (m.plazo) { const d = dias(hoy, m.plazo); return d < 0 ? { t: `Vencida hace ${-d} día${d === -1 ? '' : 's'}`, c: 'ven', v: 1 } : d === 0 ? { t: 'Vence hoy', c: 'hoy' } : { t: `Vence en ${d} día${d === 1 ? '' : 's'}`, c: 'pr' }; }
  return { t: 'Sin fecha de plazo', c: 'pr' };
}
function calc(e, meds) {
  meds = (meds || []).filter(m => !medVacia(m));
  const n = meds.length, r = meds.filter(m => m.estado === 'Realizada').length, p = meds.filter(m => m.estado === 'En proceso').length,
    s = n - r - p, hoy = hoyISO(), venc = meds.filter(m => m.estado !== 'Realizada' && m.plazo && m.plazo < hoy).length;
  const falta = REQ.filter(([k]) => !(e[k] || '').toString().trim()).map(x => x[1]);
  if (!n) falta.push('Medidas correctivas');
  const inc = meds.filter(medIncompleta).length; if (inc) falta.push(`${inc} medida${inc > 1 ? 's' : ''} incompleta${inc > 1 ? 's' : ''}`);
  return { n, r, p, s, venc, cum: pct(r, n), estado: !n ? 'Sin medidas definidas' : r === n ? 'Cerrado' : 'Con pendientes', falta, completa: !falta.length };
}
const estChip = s => `<span class="st ${s === 'Cerrado' ? 'ok' : s === 'Con pendientes' ? 'ye' : 'gr'}">${esc(s)}</span>`;
const infChip = v => v ? `<span class="st ${v === 'ENTREGADO' ? 'ok' : v === 'PENDIENTE' ? 'no' : 'grp'}">${esc(cap1(v))}</span>` : '<span class="st ln">—</span>';
const fichaChip = c => `<span class="st ${c ? 'ok' : 'no'}">${c ? 'Completa' : 'Incompleta'}</span>`;
const barra = p => `<div class="bar"><div class="sb"><i style="width:${p == null ? 0 : Math.round(p * 100)}%;background:${pcCol(p)}"></i></div><b style="color:${pcCol(p)}">${pctTxt(p)}</b></div>`;
const all = () => EV.map(e => ({ e, k: calc(e, MED[e.id]) }));

/* ---------------- navegación ---------------- */
let V = 'inicio', FORM = null;
function ruta() {
  const h = location.hash.replace(/^#\/?/, '');
  if (/^flash\/\d+$/.test(h)) return { v: 'ficha', id: +h.split('/')[1] };
  if (h === 'nuevo') return { v: 'ficha', id: null };
  return { v: ['eventos', 'panel', 'adherencia', 'inicio'].includes(h) ? h : 'inicio' };
}
const ir = h => { if (location.hash !== '#/' + h) location.hash = '#/' + h; else render(); };
let SKIP = false, PREV = location.hash;
window.addEventListener('hashchange', async () => {
  if (SKIP) { SKIP = false; PREV = location.hash; return; }
  if (FORM && FORM.dirty) {
    const dest = location.hash; SKIP = true; location.hash = PREV;
    const r = await modal('Tienes cambios sin guardar', 'Si sales ahora, los cambios de esta ficha se pierden.', [{ t: 'Guardar y salir', v: 'g' }, { t: 'Salir sin guardar', v: 'd', cls: 'danger' }, { t: 'Seguir editando', v: 'c', cls: 'ghost2' }]);
    if (r === 'g') { if (await guardar()) { FORM.dirty = false; location.hash = dest; } return; }
    if (r === 'd') { FORM.dirty = false; location.hash = dest; }
    return;
  }
  PREV = location.hash; render();
});
window.addEventListener('beforeunload', e => { if (FORM && FORM.dirty) { e.preventDefault(); e.returnValue = ''; } });

function render() {
  if (!LOADED) return;
  const r = ruta(); V = r.v;
  $$('.rail [data-go]').forEach(b => { const on = b.dataset.go === V || (V === 'ficha' && b.dataset.go === (r.id ? 'eventos' : 'nuevo')); b.classList.toggle('on', on); on ? b.setAttribute('aria-current', 'page') : b.removeAttribute('aria-current'); });
  kpis();
  if (V !== 'ficha') FORM = null;
  ({ inicio: vInicio, eventos: vEventos, panel: vPanel, adherencia: vAdherencia, ficha: () => vFicha(r.id) })[V]();
  window.scrollTo({ top: 0 });
}
/* mantiene la cabecera en una sola fila en cualquier navegador, tamaño de letra o zoom */
function ajustarCabecera() {
  const t = $('.top'); if (!t) return;
  const cabe = () => t.scrollWidth <= t.clientWidth + 1 && [...t.children].every(e => e.getBoundingClientRect().right <= t.getBoundingClientRect().right + 1);
  let n = 0; t.classList.remove('c1', 'c2', 'c3', 'c4', 'c5', 'c6');
  while (!cabe() && n < 6) { n++; for (let i = 1; i <= n; i++) t.classList.add('c' + i); }
}
window.addEventListener('resize', ajustarCabecera);
if (document.fonts) document.fonts.ready.then(ajustarCabecera);
function kpis() {
  const A = all(), n = A.reduce((t, x) => t + x.k.n, 0), r = A.reduce((t, x) => t + x.k.r, 0), v = A.reduce((t, x) => t + x.k.venc, 0);
  const chip = (go, b, l, c) => `<button type="button" data-go="${go}" class="${c}" title="${l.replace('<br>', ' ')}"><span class="kn"><b>${b}</b></span><span class="kt">${l}</span></button>`;
  requestAnimationFrame(ajustarCabecera);
  $('#kp').innerHTML = chip('eventos', EV.length, 'Eventos<br>registrados', 'te') + chip('panel', n, 'Medidas<br>correctivas', '') + chip('panel', pctTxt(pct(r, n)), 'Cumplimiento<br>de medidas', 'or') + chip('panel', v, 'Medidas<br>vencidas', 'rd');
}
const head = (small, title, act = '') => { $('#rt').innerHTML = `<small>${esc(small)}</small>${esc(title)}`; $('#hact').innerHTML = act; };

/* ---------------- dial (mismo del MUP) ---------------- */
function dial(p, col) {
  let t = ''; const N = 34;
  for (let i = 0; i < N; i++) {
    const a = (120 + 300 * i / (N - 1)) * Math.PI / 180, on = p != null && (i + .5) / N <= p,
      x1 = 50 + 36 * Math.cos(a), y1 = 50 + 36 * Math.sin(a), x2 = 50 + 46 * Math.cos(a), y2 = 50 + 46 * Math.sin(a);
    t += `<line x1="${x1.toFixed(1)}" y1="${y1.toFixed(1)}" x2="${x2.toFixed(1)}" y2="${y2.toFixed(1)}" stroke="${on ? col : '#E3E8EB'}" stroke-width="3.4" stroke-linecap="round"/>`;
  }
  return `<svg viewBox="0 0 100 100" aria-hidden="true">${t}</svg>`;
}
const norm = s => String(s ?? '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toUpperCase();
const raiz = p => p.length > 5 && p.endsWith('ES') ? p.slice(0, -2) : p.length > 3 && p.endsWith('S') ? p.slice(0, -1) : p;
function coincidencias(e, palabras) {
  if (!palabras.length) return '';
  const hay = t => palabras.some(p => norm(t).includes(p)), donde = [];
  if (hay(e.empresa)) donde.push('Empresa');
  if (hay(e.descripcion)) donde.push('Descripción');
  const meds = (MED[e.id] || []).map((m, i) => [i + 1, m.medida || '']).filter(([, t]) => hay(t));
  if (meds.length) donde.push(`${meds.length} medida${meds.length > 1 ? 's' : ''} correctiva${meds.length > 1 ? 's' : ''}`);
  if (!donde.length) return '';
  const trozo = t => { const n = norm(t), i = Math.min(...palabras.map(p => n.indexOf(p)).filter(x => x >= 0)), a = Math.max(0, i - 45); return (a ? '…' : '') + [...t].slice(a, a + 140).join('') + (t.length > a + 140 ? '…' : ''); };
  return `<tr class="hit" data-flash="${e.id}"><td colspan="10"><div class="hitb"><b>Coincide en: ${donde.join(' · ')}</b>${meds.map(([n, t]) => `<span class="hm"><i>Medida ${n}:</i> ${marcar(trozo(t), palabras)}</span>`).join('')}</div></td></tr>`;
}
function marcar(txt, palabras) {
  if (!palabras.length) return esc(txt);
  const chars = [...txt], n = chars.map(c => norm(c) || ' ').join(''), on = new Array(chars.length).fill(false);
  palabras.forEach(p => { let i = n.indexOf(p); while (i >= 0) { for (let j = i; j < i + p.length; j++) on[j] = true; i = n.indexOf(p, i + 1); } });
  let out = '', open = false;
  chars.forEach((c, i) => { if (on[i] && !open) { out += '<mark>'; open = true; } if (!on[i] && open) { out += '</mark>'; open = false; } out += esc(c); });
  return out + (open ? '</mark>' : '');
}
const capit = s => s.toLowerCase().replace(/(^|\s)(\S)/g, (m, a, b) => a + b.toUpperCase()).replace(/\b(De|Y|Del|La|O)\b/g, w => w.toLowerCase());

/* ---------------- INICIO ---------------- */
function vInicio() {
  const h = new Date().getHours(), sal = h < 12 ? 'Buenos días' : h < 20 ? 'Buenas tardes' : 'Buenas noches',
    fe = new Date().toLocaleDateString('es-CL', { weekday: 'long', day: 'numeric', month: 'long', year: 'numeric' });
  head(fe.charAt(0).toUpperCase() + fe.slice(1), sal + (QUIEN ? ', ' + capit(QUIEN.split(' ')[0]) : ''));
  const A = all(), rec = [...A].sort((a, b) => (b.e.fecha || '').localeCompare(a.e.fecha || '') || b.e.id - a.e.id).slice(0, 7);
  const ult = rec.map(({ e, k }) => `<button type="button" data-flash="${e.id}"><span class="av${yF(e.id)}">${nF(e.id)}</span><span class="nt"><b>${esc(e.empresa || 'Sin empresa')}</b><small>${fmt(e.fecha)} · ${esc(capit(e.direccion || ''))} · ${k.n ? `${k.r}/${k.n} medidas realizadas` : 'sin medidas'}</small></span>${clChip(e.clasificacion)}</button>`).join('');
  const porDir = DIRS.map(d => { const x = A.filter(a => a.e.direccion === d), n = x.reduce((t, a) => t + a.k.n, 0), r = x.reduce((t, a) => t + a.k.r, 0); return { d, ev: x.length, n, r, p: pct(r, n) }; }).filter(x => x.ev);
  const dials = porDir.map(x => `<button type="button" class="mini" data-dir="${esc(x.d)}" style="--ag:${pcCol(x.p)}"><span class="dw">${dial(x.p, pcCol(x.p))}<span class="v">${pctTxt(x.p)}</span></span><span class="n">${esc(capit(x.d))}</span><span class="p">${x.r}/${x.n} medidas · ${x.ev} evento${x.ev > 1 ? 's' : ''}</span></button>`).join('');
  const venc = A.filter(a => a.k.venc).sort((a, b) => b.k.venc - a.k.venc), inc = A.filter(a => !a.k.completa).sort((a, b) => b.e.id - a.e.id),
    adh = A.filter(a => a.e.calidad === 'PENDIENTE').sort((a, b) => b.e.id - a.e.id), totV = venc.reduce((t, a) => t + a.k.venc, 0);
  const lista = (arr, f) => arr.length ? `<ul class="pl">${arr.slice(0, 6).map(a => `<li><button type="button" data-flash="${a.e.id}"><span class="fn">${nF(a.e.id)}</span><span class="em">${esc(a.e.empresa || '')}</span>${f(a)}</button></li>`).join('')}</ul>${arr.length > 6 ? `<p class="bigs">y ${arr.length - 6} más</p>` : ''}` : '<div class="empty">Nada pendiente</div>';
  $('#view').innerHTML = `
  <div class="hg">
   <section class="cd dk"><div class="ch"><div><h3>Últimos eventos</h3><p>Los más recientes por fecha · clic para abrir la ficha</p></div><span class="tag">${EV.length} eventos registrados</span></div>
    <div class="nx">${ult}</div>
    <div class="ctas"><button type="button" class="cta" data-go="eventos">Ver lista de eventos ${ICON.arrow}</button><button type="button" class="cta ghost" data-go="nuevo">${ICON.plus} Agregar nuevo evento</button></div></section>
   <section class="cd"><div class="ch"><div><h3>Cumplimiento de medidas por Superintendencia/Dirección</h3><p>Medidas realizadas sobre el total definido · clic en un dial para ver sus eventos</p></div><span class="tag">${pctTxt(pct(A.reduce((t, a) => t + a.k.r, 0), A.reduce((t, a) => t + a.k.n, 0)))} global</span></div>
    <div class="minis">${dials}</div>
    <div class="ctas"><button type="button" class="cta lt" data-go="panel">Ver panel de indicadores ${ICON.arrow}</button></div></section>
  </div>
  <div class="hg3">
   <section class="cd"><div class="ch"><div><h3>Medidas vencidas</h3><p>Plazo cumplido sin cierre</p></div></div><div class="big" style="color:${C.no}">${totV}</div><div class="bigs">en ${venc.length} evento${venc.length === 1 ? '' : 's'}</div>${lista(venc, a => `<span class="st nop">${a.k.venc} vencida${a.k.venc > 1 ? 's' : ''}</span>`)}</section>
   <section class="cd"><div class="ch"><div><h3>Fichas con información faltante</h3><p>Campos obligatorios o medidas sin completar</p></div></div><div class="big" style="color:${C.or}">${inc.length}</div><div class="bigs">de ${EV.length} fichas</div>${lista(inc, a => `<span class="st nop" title="${esc(a.k.falta.join(' · '))}">${a.k.falta.length} pendiente${a.k.falta.length > 1 ? 's' : ''}</span>`)}</section>
   <section class="cd"><div class="ch"><div><h3>Verificación de adherencia pendiente</h3><p>Investigaciones ICAM o ICAM abreviado</p></div></div><div class="big" style="color:${C.ye}">${adh.length}</div><div class="bigs">de ${A.filter(a => ['PENDIENTE', 'REALIZADO'].includes(a.e.calidad)).length} que aplican</div>${lista(adh, a => `<span class="st grp">${esc(a.e.metodologia || '')}</span>`)}</section>
  </div>`;
}

/* ---------------- LISTA DE EVENTOS ---------------- */
const LF = { q: '', dir: '', clas: '', ficha: '', inf: '', est: '', sort: 'id', dirn: -1 };
function vEventos() {
  head('Investigación de incidentes · División Ventanas', 'Lista de eventos',
    `<button type="button" class="cta ghost2 sm" data-xls>${ICON.dl} Descargar Excel</button><button type="button" class="cta sm" data-go="nuevo">${ICON.plus} Agregar nuevo evento</button>`);
  const sel = (k, lbl, opts) => `<label>${lbl}<select data-lf="${k}" class="${LF[k] ? 'on' : ''}"><option value="">Todos</option>${opts.map(o => `<option ${LF[k] === o ? 'selected' : ''}>${esc(o)}</option>`).join('')}</select></label>`;
  $('#view').innerHTML = `<div class="fb">
    <label>Buscar<input type="search" data-lf="q" value="${esc(LF.q)}" placeholder="Empresa, descripción o medida (ej.: andamio)" class="${LF.q ? 'on' : ''}"></label>
    ${sel('dir', 'Dirección / Superintendencia', DIRS)}${sel('clas', 'Tipo de incidente', CLASIF)}${sel('ficha', 'Ficha', ['Completa', 'Incompleta'])}
    ${sel('inf', 'Informe final', L_INF)}${sel('est', 'Estado medidas correctivas', ['Cerrado', 'Con pendientes', 'Sin medidas definidas'])}
    <button type="button" class="lnk" data-lfx>Limpiar filtros</button><span class="cnt" id="cnt"></span></div>
    <div class="vtw"><table class="vt"><thead><tr id="vth"></tr></thead><tbody id="vtb"></tbody></table></div>`;
  tablaEventos();
  $$('[data-lf]').forEach(el => el.addEventListener(el.tagName === 'INPUT' ? 'input' : 'change', () => { LF[el.dataset.lf] = el.value.trim(); el.classList.toggle('on', !!el.value); tablaEventos(); }));
  $('[data-lfx]').onclick = () => { Object.assign(LF, { q: '', dir: '', clas: '', ficha: '', inf: '', est: '' }); vEventos(); };
}
function tablaEventos() {
  /* Busca en empresa, descripción y medidas correctivas; cada palabra por separado, sin tildes ni mayúsculas, y tolera plurales */
  const palabras = norm(LF.q).split(/\s+/).filter(Boolean).map(raiz);
  const enMed = e => (MED[e.id] || []).map(m => m.medida || '').join(' ');
  const soloCodelco = palabras.join(' ') === 'CODELCO';   /* «codelco» busca solo la empresa CODELCO */
  const coincide = e => { if (soloCodelco) return norm(e.empresa).trim() === 'CODELCO'; const t = norm([e.empresa, e.descripcion, enMed(e)].join(' ')); return palabras.every(p => t.includes(p)); };
  let A = all().filter(({ e, k }) => (!LF.dir || e.direccion === LF.dir) && (!LF.clas || e.clasificacion === LF.clas) && (!LF.inf || e.informe_final === LF.inf) && (!LF.est || k.estado === LF.est)
    && (!LF.ficha || (LF.ficha === 'Completa') === k.completa) && (!palabras.length || coincide(e)));
  const key = { id: x => x.e.id, fecha: x => x.e.fecha || '', empresa: x => (x.e.empresa || '').toUpperCase(), dir: x => x.e.direccion || '', clas: x => x.e.clasificacion || '',
    ficha: x => x.k.completa ? 1 : 0, inf: x => x.e.informe_final || '', cum: x => x.k.cum ?? -1 }[LF.sort] || (x => x.e.id);
  A.sort((a, b) => { const x = key(a), y = key(b); return (x > y ? 1 : x < y ? -1 : b.e.id - a.e.id) * LF.dirn; });
  const cols = [['id', 'N° Flash'], ['fecha', 'Fecha'], ['empresa', 'Empresa'], ['dir', 'Dirección / Superintendencia'], ['clas', 'Tipo de incidente'], [null, 'Descripción'],
    ['ficha', 'Ficha'], ['inf', 'Informe final / RP / Zyght'], ['cum', 'Medidas correctivas'], [null, 'Abrir']];
  $('#vth').innerHTML = cols.map(([k, t]) => `<th ${k ? `data-sort="${k}"` : ''}>${esc(t)}${k === LF.sort ? `<span class="ar">${LF.dirn > 0 ? '▲' : '▼'}</span>` : ''}</th>`).join('');
  $$('#vth [data-sort]').forEach(th => th.onclick = () => { const k = th.dataset.sort; LF.dirn = LF.sort === k ? -LF.dirn : (k === 'id' || k === 'fecha' ? -1 : 1); LF.sort = k; tablaEventos(); });
  $('#vtb').innerHTML = A.map(({ e, k }) => `<tr data-flash="${e.id}"><td class="n${yF(e.id)}">${nF(e.id)}</td><td class="nw">${fmt(e.fecha)}</td><td>${marcar((e.empresa || '').toUpperCase(), palabras)}</td><td>${esc(capit(e.direccion || ''))}</td>
    <td class="c">${clChip(e.clasificacion)}</td><td class="ds"><div>${marcar(e.descripcion || '', soloCodelco ? [] : palabras)}</div></td><td class="c">${fichaChip(k.completa)}</td><td class="c">${infChip(e.informe_final)}</td>
    <td class="mc">${k.n ? `<div class="m1"><b>${k.n}</b> medida${k.n > 1 ? 's' : ''} · ${k.r} realizada${k.r === 1 ? '' : 's'}</div>${barra(k.cum)}<div class="m3">${k.venc ? `<span class="st nop">${k.venc} vencida${k.venc > 1 ? 's' : ''}</span>` : '<span class="sv">Sin vencidas</span>'}</div>` : '<span class="sv">Sin medidas</span>'}</td><td><button type="button" class="open" data-flash="${e.id}" title="Abrir / editar ficha" aria-label="Abrir ficha Flash ${nF(e.id)}">${ICON.open}</button></td></tr>${soloCodelco ? '' : coincidencias(e, palabras)}`).join('')
    || `<tr><td colspan="10"><div class="empty">No hay eventos con esos filtros</div></td></tr>`;
  $('#cnt').textContent = `${A.length} de ${EV.length} eventos`;
}

/* ---------------- FICHA ---------------- */
function nuevoForm() { return { ev: { id: null, fecha: hoyISO() }, meds: [{}], version: null, dirty: false, nuevo: true }; }
function vFicha(id) {
  if (id != null) {
    const e = EV.find(x => x.id === id);
    if (!e) { head('Ficha', `Flash N° ${nF(id)}`); $('#view').innerHTML = `<div class="cd"><div class="empty">El Flash N° ${nF(id)} no existe o fue eliminado.</div><div class="ctas"><button class="cta lt" data-go="eventos">Volver a la lista</button></div></div>`; return; }
    if (!FORM || FORM.ev.id !== id || !FORM.dirty) FORM = { ev: { ...e }, meds: (MED[id] || []).map(m => ({ ...m })), version: e.actualizado, dirty: false, nuevo: false };
  } else if (!FORM || !FORM.nuevo) FORM = nuevoForm();
  if (!FORM.meds.length) FORM.meds.push({});
  const e = FORM.ev, nuevo = FORM.nuevo;
  head(nuevo ? 'Se asigna el siguiente N° Flash al guardar' : 'Ficha del evento', nuevo ? 'Nuevo evento' : `Flash N° ${nF(e.id)}`,
    `<button type="button" class="cta ghost2 sm" data-go="eventos">${ICON.back} Volver a la lista de eventos</button>${nuevo ? '' : `<button type="button" class="cta danger sm" data-del>${ICON.trash} Eliminar evento</button>`}`);
  const opt = (list, v, ph = 'Elegir…') => `<option value="">${ph}</option>` + list.map(o => `<option ${o === v ? 'selected' : ''}>${esc(o)}</option>`).join('') + (v && !list.includes(v) ? `<option selected>${esc(v)}</option>` : '');
  const f = (k, lbl, inner, req = true, cls = '') => `<label class="fld ${cls}" data-fk="${k}"><span>${esc(lbl)}${req ? ' <em>*</em>' : ''}</span>${inner}</label>`;
  const sl = (k, list, cls = '') => `<select data-k="${k}" class="${cls}">${opt(list, e[k])}</select>`;
  const tx = (k, cls = '', ph = '') => `<input type="text" data-k="${k}" class="${cls}" value="${esc(e[k] || '')}" placeholder="${esc(ph)}">`;
  const dt = k => `<input type="date" data-k="${k}" value="${esc(e[k] || '')}">`;
  const empresas = [...new Set(EV.map(x => (x.empresa || '').toUpperCase()).filter(Boolean))].sort();
  $('#view').innerHTML = `
  <section class="cd sec">
   <div class="fh" style="margin-bottom:14px"><span class="fnum${nuevo ? '' : yF(e.id)}">${nuevo ? '+' : nF(e.id)}</span><div style="flex:1"><div style="font:800 16px Montserrat" id="ftit"></div><div class="meta" id="fmeta"></div></div><div id="fchips" style="display:flex;gap:14px;flex-wrap:wrap;align-items:flex-end"></div></div>
   <div class="sbar">Identificación del evento</div>
   <div class="gr3" style="margin-bottom:12px">${f('fecha', 'Fecha del evento', dt('fecha'))}${f('empresa', 'Empresa', `<input type="text" data-k="empresa" class="up" list="dl-emp" value="${esc((e.empresa || '').toUpperCase())}" placeholder="Escribe o elige">`)}${f('direccion', 'Dirección / Superintendencia', sl('direccion', DIRS))}</div>
   <div class="gr4" style="margin-bottom:12px">${f('tipo', 'Tipo de incidente', sl('tipo', TIPOS.map(t => t[0])))}${f('clasificacion', 'CTP / STP / Incidente operacional', sl('clasificacion', CLASIF, 'sv'))}${f('asesor', 'Asesor del área', sl('asesor', ASESORES))}${f('responsable_inv', 'Responsable de la investigación', tx('responsable_inv', 'up'))}</div>
   ${f('descripcion', 'Descripción del evento', `<textarea data-k="descripcion" class="up" rows="4">${esc(e.descripcion || '')}</textarea>`)}
   <datalist id="dl-emp">${empresas.map(x => `<option value="${esc(x)}">`).join('')}</datalist>
  </section>
  <section class="cd sec">
   <div class="sbar">Antecedentes del proceso</div>
   <div class="ant">
    <div class="al"><div class="it"><b>1</b>Correo formal / Nota interna</div>${f('nota_estado', 'Estado', sl('nota_estado', L_NOTA, 'sv'))}<div class="ex one">${f('nota_num', 'N° de nota interna (cuando aplique)', tx('nota_num', 'up', 'Ej.: NI DSSO-010/2026'), false)}</div></div>
    <div class="al"><div class="it"><b>2</b>Árbol de decisión</div>${f('arbol', 'Estado', sl('arbol', L_ARBOL, 'sv'))}<div class="ex one">${f('calificacion', 'Calificación del evento', sl('calificacion', CALIFS))}</div></div>
    <div class="al"><div class="it"><b>3</b>Investigación · Metodología aplicada</div>${f('metodologia', 'Metodología aplicada', sl('metodologia', METS))}<div class="ex one"><label class="fld"><span>Plazo máx. informe (automático, días hábiles según procedimiento 2.2.2)</span><div class="ro" id="plazo"></div></label></div></div>
    <div class="al"><div class="it"><b>4</b>Informe final, Reporte Preventivo o Reporte Zyght</div>${f('informe_final', 'Estado', sl('informe_final', L_INF, 'sv'))}<div class="ex one">${f('entrega_informe', 'Fecha de entrega informe final o medidas correctivas', dt('entrega_informe'), false)}</div></div>
    <div class="al"><div class="it"><b>5</b>Verificación de adherencia y calidad</div>${f('calidad', 'Estado', sl('calidad', L_CAL, 'sv'))}<div class="ex one"><div class="meta" style="align-self:center">Se propone PENDIENTE cuando la metodología es ICAM o ICAM abreviado; en otro caso, NO APLICA.</div></div></div>
   </div>
  </section>
  <section class="cd sec">
   <div class="sbar">Medidas correctivas<small>Una medida por fila · el estado se elige de la lista y la situación del plazo se calcula sola</small></div>
   <div class="msum" id="msum"></div>
   <div style="overflow-x:auto"><table class="mt"><thead><tr><th style="width:36px">N°</th><th>Medida correctiva *</th><th style="width:15%">Responsable *</th><th style="width:150px">Plazo *</th><th style="width:142px">Estado *</th><th style="width:158px">Situación del plazo</th><th style="width:20%">Observaciones / evidencia</th><th style="width:48px"></th></tr></thead><tbody id="mtb"></tbody></table></div>
   <button type="button" class="addm" data-addm>${ICON.plus} Agregar medida correctiva</button>
  </section>
  <div class="pie" id="pie"></div>
  <div class="savebar"><div class="msg" id="smsg"></div><button type="button" class="cta ghost sm" data-desc>Descartar cambios</button><button type="button" class="cta sm" data-save>${ICON.save} Guardar cambios</button></div>`;
  filasMedidas();
  refrescarFicha();
  requestAnimationFrame(autosizeAll);
}
const autosize = el => { el.style.height = 'auto'; el.style.height = (el.scrollHeight + 2) + 'px'; };
const autosizeAll = () => $$('#view textarea').forEach(autosize);
window.addEventListener('resize', () => { if (V === 'ficha') autosizeAll(); });
/* Plazo de la medida: un solo cuadro que muestra la fecha o «Por definir» */
function pzOpciones(m) {
  const pd = !m.plazo && (m.plazo_txt || '').toUpperCase() === 'POR DEFINIR', otro = !m.plazo && m.plazo_txt && !pd;
  return `<select data-pz title="Elige una fecha en el calendario o «Por definir»" class="${m.plazo || m.plazo_txt ? '' : 'vacio'}">
    <option value="" ${!m.plazo && !m.plazo_txt ? 'selected' : ''}>Elegir plazo…</option>
    ${m.plazo ? `<option value="d" selected>${fmt(m.plazo)}</option>` : ''}
    <option value="cal">📅 ${m.plazo ? 'Cambiar fecha…' : 'Elegir fecha…'}</option>
    <option value="t:Por definir" ${pd ? 'selected' : ''}>Por definir</option>
    ${otro ? `<option value="t:${esc(m.plazo_txt)}" selected>${esc(m.plazo_txt)}</option>` : ''}</select>`;
}
function filasMedidas() {
  $('#mtb').innerHTML = FORM.meds.map((m, i) => `<tr data-i="${i}"><td>${i + 1}</td>
    <td><textarea data-m="medida" rows="2">${esc(m.medida || '')}</textarea></td>
    <td><textarea data-m="responsable" rows="2">${esc(m.responsable || '')}</textarea></td>
    <td><div class="pz">${pzOpciones(m)}<input type="date" class="pzd" data-pzd value="${esc(m.plazo || '')}" tabindex="-1" aria-hidden="true"></div></td>
    <td><select data-m="estado" class="me"><option value="">Elegir…</option>${L_MED.map(o => `<option ${m.estado === o ? 'selected' : ''}>${o}</option>`).join('')}</select></td>
    <td><span class="sit" data-sit></span></td>
    <td><textarea data-m="obs" rows="2">${esc(m.obs || '')}</textarea></td>
    <td><button type="button" class="del" data-delm="${i}" title="Quitar esta medida" aria-label="Quitar medida ${i + 1}">${ICON.trash}</button></td></tr>`).join('');
}
function onInput(ev) {
  const el = ev.target; if (!FORM || V !== 'ficha') return;
  if (el.classList.contains('up') && ev.type === 'input') { const p = el.selectionStart, v = el.value.toUpperCase(); if (v !== el.value) { el.value = v; el.setSelectionRange(p, p); } }
  if (el.dataset.k) {
    const k = el.dataset.k, v = el.value;
    if (FORM.ev[k] === v) return;
    FORM.ev[k] = v;
    if (k === 'metodologia' && (!FORM.ev.calidad || FORM.autoCal)) { FORM.ev.calidad = calidadDef(v); FORM.autoCal = true; $('[data-k=calidad]').value = FORM.ev.calidad; }
    if (k === 'calidad') FORM.autoCal = false;
    if (k === 'tipo' && (!FORM.ev.clasificacion || FORM.autoCla)) { const c = clasifDef(v); FORM.ev.clasificacion = c; FORM.autoCla = !!c; $('[data-k=clasificacion]').value = c; }
    if (k === 'clasificacion') FORM.autoCla = false;
  } else if ('pz' in el.dataset || 'pzd' in el.dataset) {
    if (!el.isConnected) return;
    const tr = el.closest('tr'), m = FORM.meds[+tr.dataset.i], sel = tr.querySelector('[data-pz]'), d = tr.querySelector('[data-pzd]');
    if ('pzd' in el.dataset) { if (!el.value || el.value === m.plazo) return; m.plazo = el.value; m.plazo_txt = ''; d.classList.remove('show'); }
    else {
      const v = el.value;
      if (v === 'cal') { sel.outerHTML = pzOpciones(m); try { d.showPicker(); } catch (x) { d.classList.add('show'); d.focus(); } return; }
      if (v.startsWith('t:')) { if (m.plazo_txt === v.slice(2) && !m.plazo) return; m.plazo = ''; m.plazo_txt = v.slice(2); d.value = ''; }
      else if (v === '') { if (!m.plazo && !m.plazo_txt) return; m.plazo = ''; m.plazo_txt = ''; d.value = ''; }
      else return;
    }
    tr.querySelector('[data-pz]').outerHTML = pzOpciones(m);
  } else if (el.dataset.m) {
    const tr = el.closest('tr'), i = +tr.dataset.i; FORM.meds[i][el.dataset.m] = el.value;
  } else return;
  if (el.tagName === 'TEXTAREA') autosize(el);
  FORM.dirty = true; refrescarFicha();
}
function refrescarFicha() {
  const e = FORM.ev, k = calc(e, FORM.meds), hoy = hoyISO();
  $('#ftit').textContent = [e.empresa, fmt(e.fecha)].filter(Boolean).join(' · ') || 'Completa los datos del evento';
  $('#fmeta').textContent = FORM.nuevo ? 'Evento nuevo, aún sin guardar' : `Última modificación: ${new Date(e.actualizado).toLocaleString('es-CL', { dateStyle: 'medium', timeStyle: 'short' })}${e.actualizado_por ? ' · ' + e.actualizado_por : ''}`;
  $('#fchips').innerHTML = `<div class="chl"><small>Clasificación</small>${clChip(e.clasificacion)}</div><div class="chl"><small>Estado medidas correctivas</small>${estChip(k.estado)}</div><div class="chl"><small>Ficha</small>${fichaChip(k.completa)}</div>`;
  $$('#view select.sv').forEach(s => { s.classList.remove('okp', 'nop', 'grp', 'ctp', 'stp', 'io'); const c = s.dataset.k === 'clasificacion' ? clClass(s.value) : stClass(s.value); if (c) s.classList.add(c); });
  const pl = plazoInforme(e); $('#plazo').innerHTML = pl ? `${fmt(pl)}${e.entrega_informe ? '' : dias(hoy, pl) < 0 ? ` <span class="st nop">vencido hace ${-dias(hoy, pl)} días</span>` : ''}` : 'Se calcula con la fecha y el tipo de incidente';
  $$('[data-fk]').forEach(l => { const r = REQ.find(x => x[0] === l.dataset.fk); l.classList.toggle('miss', !!r && !(e[r[0]] || '').toString().trim()); });
  $$('#mtb tr').forEach(tr => {
    const m = FORM.meds[+tr.dataset.i], s = situacion(m, hoy), sel = tr.querySelector('select.me');
    sel.className = 'me ' + ({ 'Realizada': 'Realizada', 'En proceso': 'EnProceso', 'Sin evidencia': 'SinEvidencia' }[m.estado] || '');
    tr.querySelector('[data-sit]').outerHTML = `<span class="sit ${s ? s.c : ''}" data-sit>${s ? esc(s.t) : ''}</span>`;
    tr.classList.toggle('miss', medIncompleta(m));
  });
  $('#msum').innerHTML = k.n ? `Resumen: <span class="st ln">${k.n} medida${k.n > 1 ? 's' : ''}</span><span class="st okp">${k.r} realizada${k.r === 1 ? '' : 's'}</span><span class="st yep">${k.p} en proceso</span><span class="st nop">${k.s} sin evidencia</span>${k.venc ? `<span class="st no">${k.venc} vencida${k.venc > 1 ? 's' : ''}</span>` : ''}<span style="margin-left:6px">Cumplimiento</span>${barra(k.cum)}` : 'Aún no hay medidas correctivas definidas.';
  $('#pie').className = 'pie ' + (k.completa ? 'ok' : 'no');
  $('#pie').innerHTML = k.completa ? '✓ Ficha completa' : `Falta completar: ${k.falta.map(esc).join(' · ')}`;
  $('#smsg').innerHTML = FORM.dirty ? '<b>●</b> Hay cambios sin guardar' : FORM.nuevo ? 'Completa la ficha y presiona Guardar' : 'Sin cambios pendientes';
  $('[data-save]').disabled = !FORM.dirty; $('[data-desc]').disabled = !FORM.dirty;
}
async function guardar(forzar) {
  if (!FORM) return false;
  const e = FORM.ev, btn = $('[data-save]');
  if (!e.fecha || !e.empresa) { toast('Para guardar, indica al menos la fecha y la empresa del evento', true); return false; }
  const ev = {}; ['id', 'fecha', 'empresa', 'direccion', 'tipo', 'clasificacion', 'asesor', 'responsable_inv', 'descripcion', 'nota_estado', 'nota_num', 'arbol', 'calificacion', 'metodologia', 'informe_final', 'entrega_informe', 'calidad']
    .forEach(k => { let v = e[k]; if (typeof v === 'string') { v = v.trim(); if (['empresa', 'responsable_inv', 'descripcion', 'nota_num'].includes(k)) v = v.toUpperCase(); } ev[k] = v ?? null; });
  const meds = FORM.meds.filter(m => !medVacia(m)).map(m => ({ medida: (m.medida || '').trim(), responsable: (m.responsable || '').trim(), plazo: m.plazo || null, plazo_txt: (m.plazo_txt || '').trim(), estado: m.estado || '', obs: (m.obs || '').trim() }));
  if (btn) { btn.disabled = true; btn.textContent = 'Guardando…'; }
  try {
    const r = await rpc('inc_guardar', { p_evento: ev, p_medidas: meds, p_version: forzar ? null : FORM.version });
    if (r.conflicto) {
      const quien = r.por ? esc(r.por) : 'otra persona', cuando = new Date(r.cuando).toLocaleTimeString('es-CL', { hour: '2-digit', minute: '2-digit' });
      const op = await modal('Este evento cambió mientras lo editabas', `${quien} guardó cambios en este Flash a las ${cuando}. Si guardas ahora, reemplazas lo que esa persona guardó.`,
        [{ t: 'Guardar igual', v: 'f' }, { t: 'Ver la versión actual (pierdo mis cambios)', v: 'r', cls: 'ghost2' }, { t: 'Cancelar', v: 'c', cls: 'ghost2' }]);
      if (op === 'f') return guardar(true);
      if (op === 'r') { FORM.dirty = false; await cargar(); FORM = null; render(); }
      return false;
    }
    await cargar();
    const nuevo = FORM.nuevo; FORM.dirty = false; FORM = null;
    toast(nuevo ? `Evento guardado como Flash N° ${nF(r.id)}` : `Flash N° ${nF(r.id)} guardado`);
    if (nuevo) { SKIP = true; location.hash = '#/flash/' + r.id; PREV = location.hash; }
    render(); return true;
  } catch (err) { console.error(err); toast('No se pudo guardar: ' + (err.message || err), true); setLive(false); return false; }
  finally { const b = $('[data-save]'); if (b) { b.innerHTML = `${ICON.save} Guardar cambios`; b.disabled = !(FORM && FORM.dirty); } }
}

/* ---------------- PANEL ---------------- */
const PF = { dir: '', emp: '', tipo: '', cal: '', clas: '', mes: '', est: '' };
const mesDe = e => e.fecha ? MESES[+e.fecha.slice(5, 7) - 1] + ' ' + e.fecha.slice(0, 4) : '';
function filtroPanel() { return all().filter(({ e, k }) => (!PF.dir || e.direccion === PF.dir) && (!PF.emp || e.empresa === PF.emp) && (!PF.tipo || e.tipo === PF.tipo) && (!PF.cal || e.calificacion === PF.cal) && (!PF.clas || e.clasificacion === PF.clas) && (!PF.mes || mesDe(e) === PF.mes) && (!PF.est || k.estado === PF.est)); }
function filtrosPanel() {
  const meses = [...new Set([...EV].sort((a, b) => (a.fecha || '').localeCompare(b.fecha || '')).map(mesDe).filter(Boolean))];
  const sel = (k, lbl, opts) => `<label>${lbl}<select data-pf="${k}" class="${PF[k] ? 'on' : ''}"><option value="">Todos</option>${opts.map(o => `<option ${PF[k] === o ? 'selected' : ''}>${esc(o)}</option>`).join('')}</select></label>`;
  return `<div class="fb">${sel('dir', 'Dirección / Superintendencia', DIRS)}${sel('emp', 'Empresa', [...new Set(EV.map(e => e.empresa).filter(Boolean))].sort())}${sel('tipo', 'Tipo de incidente', TIPOS.map(t => t[0]))}
    ${sel('clas', 'CTP / STP / Inc. operacional', CLASIF)}${sel('cal', 'Calificación', CALIFS)}${sel('mes', 'Mes', meses)}${sel('est', 'Estado medidas correctivas', ['Cerrado', 'Con pendientes', 'Sin medidas definidas'])}<button type="button" class="lnk" data-pfx>Limpiar filtros</button></div>`;
}
function bindPanel(fn) { $$('[data-pf]').forEach(s => s.onchange = () => { PF[s.dataset.pf] = s.value; fn(); }); $('[data-pfx]').onclick = () => { Object.keys(PF).forEach(k => PF[k] = ''); fn(); }; }
function donut(parts) {
  const tot = parts.reduce((t, p) => t + p.v, 0); let a = -Math.PI / 2, s = '';
  if (!tot) return `<svg viewBox="0 0 200 200"><circle cx="100" cy="100" r="70" fill="none" stroke="#EEF1F2" stroke-width="34"/></svg>`;
  parts.forEach(p => {
    if (!p.v) return; const b = a + 2 * Math.PI * p.v / tot, l = b - a > Math.PI ? 1 : 0;
    if (p.v === tot) s += `<circle cx="100" cy="100" r="70" fill="none" stroke="${p.c}" stroke-width="34"/>`;
    else s += `<path d="M${100 + 70 * Math.cos(a)} ${100 + 70 * Math.sin(a)} A70 70 0 ${l} 1 ${100 + 70 * Math.cos(b)} ${100 + 70 * Math.sin(b)}" fill="none" stroke="${p.c}" stroke-width="34"/>`;
    const m = (a + b) / 2; if (p.v / tot >= .05) s += `<text x="${100 + 70 * Math.cos(m)}" y="${100 + 70 * Math.sin(m) + 4}" text-anchor="middle" font-family="Montserrat" font-weight="800" font-size="11" fill="#fff">${Math.round(p.v / tot * 100)}%</text>`;
    a = b;
  });
  return `<svg viewBox="0 0 200 200">${s}<text x="100" y="98" text-anchor="middle" font-family="Montserrat" font-weight="800" font-size="26" fill="${C.ink}">${tot}</text><text x="100" y="116" text-anchor="middle" font-family="Montserrat" font-weight="600" font-size="10" fill="#5F6B73">medidas</text></svg>`;
}
function barrasMes(A) {
  const ms = [...new Set(A.map(a => a.e.fecha && a.e.fecha.slice(0, 7)).filter(Boolean))].sort();
  if (!ms.length) return '<div class="empty">Sin eventos</div>';
  const all12 = []; let [y, m] = ms[0].split('-').map(Number); const [y2, m2] = ms[ms.length - 1].split('-').map(Number);
  while (y < y2 || (y === y2 && m <= m2)) { all12.push(`${y}-${pad(m)}`); m++; if (m > 12) { m = 1; y++; } }
  const ser = [['Cerrado', C.te], ['Con pendientes', C.ye], ['Sin medidas definidas', C.gr]];
  const data = all12.map(k => ser.map(([s]) => A.filter(a => (a.e.fecha || '').startsWith(k) && a.k.estado === s).length));
  const max = Math.max(1, ...data.map(d => d.reduce((t, v) => t + v, 0))), W = 720, H = 240, L = 26, B = 28, bw = (W - L) / all12.length;
  let s = ''; for (let g = 0; g <= max; g += Math.max(1, Math.ceil(max / 5))) { const yy = H - B - (H - B - 10) * g / max; s += `<line x1="${L}" x2="${W}" y1="${yy}" y2="${yy}" stroke="#EEF1F2"/><text x="${L - 6}" y="${yy + 3}" text-anchor="end" font-size="9" fill="#8A99A3">${g}</text>`; }
  data.forEach((d, i) => {
    let y0 = H - B; const x = L + i * bw + bw * .18, w = bw * .64;
    d.forEach((v, j) => { if (!v) return; const h = (H - B - 10) * v / max; y0 -= h; s += `<rect x="${x}" y="${y0}" width="${w}" height="${h}" fill="${ser[j][1]}" rx="2"/>${h >= 13 ? `<text x="${x + w / 2}" y="${y0 + h / 2 + 4}" text-anchor="middle" font-size="10" font-weight="800" fill="${j === 1 ? C.ink : '#fff'}">${v}</text>` : ''}`; });
    const [yy, mm] = all12[i].split('-'); s += `<text x="${x + w / 2}" y="${H - B + 14}" text-anchor="middle" font-size="9.5" font-weight="600" fill="#5F6B73">${MESES[+mm - 1].slice(0, 3)}${all12.length > 12 || ms[0].slice(0, 4) !== ms[ms.length - 1].slice(0, 4) ? ' ' + yy.slice(2) : ''}</text>`;
  });
  return `<svg viewBox="0 0 ${W} ${H}" font-family="Montserrat">${s}</svg><div class="lg2">${ser.map(([t, c]) => `<span><i class="d" style="background:${c}"></i>${t}</span>`).join('')}</div>`;
}
function tablaGrupo(A, key, titulo, lbl) {
  const g = {}; A.forEach(a => { const k = key(a.e) || '(sin dato)'; (g[k] = g[k] || { ev: 0, n: 0, r: 0, v: 0 }); g[k].ev++; g[k].n += a.k.n; g[k].r += a.k.r; g[k].v += a.k.venc; });
  const rows = Object.entries(g).sort((a, b) => b[1].n - a[1].n || a[0].localeCompare(b[0]));
  return `<section class="cd"><div class="ch"><div><h3>${esc(titulo)}</h3><p>Medidas realizadas sobre el total definido</p></div></div><div style="overflow-x:auto"><table class="ct"><thead><tr><th>${esc(lbl)}</th><th class="r">Eventos</th><th class="r">Medidas</th><th class="r">Realizadas</th><th class="r">Vencidas</th><th style="width:34%">Cumplimiento</th></tr></thead><tbody>
   ${rows.map(([k, x]) => `<tr><td>${esc(key === dirKey ? capit(k) : k)}</td><td class="r">${x.ev}</td><td class="r">${x.n}</td><td class="r">${x.r}</td><td class="r" style="color:${x.v ? C.no : 'inherit'}">${x.v}</td><td>${barra(pct(x.r, x.n))}</td></tr>`).join('')}</tbody></table></div></section>`;
}
const dirKey = e => e.direccion;
function vPanel() {
  head('Investigación de incidentes · División Ventanas', 'Panel de indicadores', `<button type="button" class="cta ghost2 sm" data-xls>${ICON.dl} Descargar Excel</button><button type="button" class="cta lt sm" data-go="adherencia">Verificación de adherencia ${ICON.arrow}</button>`);
  const draw = () => {
    const A = filtroPanel(), n = A.reduce((t, a) => t + a.k.n, 0), r = A.reduce((t, a) => t + a.k.r, 0), p = A.reduce((t, a) => t + a.k.p, 0), s = A.reduce((t, a) => t + a.k.s, 0),
      v = A.reduce((t, a) => t + a.k.venc, 0), cer = A.filter(a => a.k.estado === 'Cerrado').length, sp = A.filter(a => !a.k.n).length, fi = A.filter(a => !a.k.completa).length;
    const kt = (l, b, sub, c) => `<div class="kt2" style="--c:${c}"><small>${l}</small><b>${b}</b><span>${sub}</span></div>`;
    const cl = CLASIF.map(c => [c, A.filter(a => a.e.clasificacion === c).length]);
    $('#view').innerHTML = filtrosPanel() + `
     <div class="kpis">${kt('Eventos', A.length, `Cerrados ${cer} · fichas con información faltante ${fi}`, C.ink)}${kt('Medidas', n, 'definidas en total', C.te)}${kt('Cumplimiento', pctTxt(pct(r, n)), `${r} de ${n} realizadas`, pcCol(pct(r, n)))}
      ${kt('Realizadas', r, n ? pctTxt(r / n) + ' del total' : '', C.te)}${kt('En proceso', p, n ? pctTxt(p / n) + ' del total' : '', C.ye)}${kt('Sin evidencia', s, n ? pctTxt(s / n) + ' del total' : '', C.or)}
      ${kt('Vencidas', v, 'plazo cumplido sin cierre', C.no)}${kt('Sin plan', sp, 'eventos sin medidas', C.gr)}</div>
     <div class="pg2"><section class="cd"><div class="ch"><div><h3>Estado de las medidas correctivas</h3><p>Todas las medidas de los eventos filtrados</p></div></div>
       <div class="donut">${donut([{ v: r, c: C.te }, { v: p, c: C.ye }, { v: s, c: C.or }])}<div class="lg"><span><i class="d" style="background:${C.te}"></i>Realizada <b>${r}</b></span><span><i class="d" style="background:${C.ye}"></i>En proceso <b>${p}</b></span><span><i class="d" style="background:${C.or}"></i>Sin evidencia <b>${s}</b></span></div></div>
       <div class="ch" style="margin:18px 0 8px"><div><h3>CTP / STP / Incidente operacional</h3><p>Eventos por clasificación</p></div></div>
       <div style="display:flex;gap:8px;flex-wrap:wrap">${cl.map(([c, x]) => `<span class="st ${clClass(c)}" style="font-size:12px;padding:7px 12px">${esc(clTxt(c))} · ${x}</span>`).join('')}</div></section>
      <section class="cd bars"><div class="ch"><div><h3>Eventos por mes</h3><p>Según el estado de sus medidas correctivas</p></div></div>${barrasMes(A)}</section></div>
     <div class="pg2b">${tablaGrupo(A, dirKey, 'Cumplimiento por Superintendencia/Dirección', 'Superintendencia/Dirección')}${tablaGrupo(A, e => e.empresa, 'Cumplimiento por empresa', 'Empresa')}</div>`;
    bindPanel(draw);
  };
  draw();
}

/* ---------------- ADHERENCIA ---------------- */
function vAdherencia() {
  head('Investigación de incidentes · División Ventanas', 'Verificación de adherencia y calidad', `<button type="button" class="cta ghost2 sm" data-go="panel">${ICON.back} Volver al panel de indicadores</button>`);
  const draw = () => {
    const A = filtroPanel(), pen = A.filter(a => a.e.calidad === 'PENDIENTE'), ok = A.filter(a => a.e.calidad === 'REALIZADO'), ap = pen.length + ok.length, p = pct(ok.length, ap);
    const kt = (l, b, sub, c) => `<div class="kt2" style="--c:${c}"><small>${l}</small><b>${b}</b><span>${sub}</span></div>`;
    const tabla = arr => arr.length ? `<div style="overflow-x:auto"><table class="ct"><thead><tr><th>N° Flash</th><th>Fecha</th><th>Empresa</th><th>Metodología</th><th>Asesor del área</th></tr></thead><tbody>${arr.sort((a, b) => b.e.id - a.e.id).map(({ e }) => `<tr data-flash="${e.id}" style="cursor:pointer"><td class="nw" style="font:800 14px Montserrat;color:${C.te}">${nF(e.id)}</td><td class="nw">${fmt(e.fecha)}</td><td>${esc(e.empresa || '')}</td><td>${esc(e.metodologia || '')}</td><td>${esc(e.asesor || '')}</td></tr>`).join('')}</tbody></table></div>` : '<div class="empty">Ninguno</div>';
    $('#view').innerHTML = filtrosPanel() + `<p class="meta" style="margin:-4px 0 14px">Aplica a los eventos investigados con ICAM o ICAM abreviado (o donde se marcó la verificación). Clic en un evento para abrir su ficha y registrar la verificación.</p>
     <div class="adh">${kt('Aplica', ap, 'eventos que requieren verificación', C.ink)}${kt('Realizadas (OK)', ok.length, ap ? pctTxt(ok.length / ap) + ' de las que aplican' : '', C.ok)}${kt('Pendientes', pen.length, ap ? pctTxt(pen.length / ap) + ' de las que aplican' : '', C.or)}${kt('Cumplimiento', pctTxt(p), !ap ? 'Sin eventos que apliquen' : pen.length ? `Faltan ${pen.length} por verificar` : 'Todas realizadas', pcCol(p))}</div>
     <div class="al2"><section class="cd"><div class="lh no">PENDIENTES DE VERIFICACIÓN · ${pen.length}</div>${tabla(pen)}</section><section class="cd"><div class="lh ok">VERIFICACIÓN REALIZADA (OK) · ${ok.length}</div>${tabla(ok)}</section></div>`;
    bindPanel(draw);
  };
  draw();
}

/* ---------------- HISTORIAL ---------------- */
const LBL = { fecha: 'Fecha', empresa: 'Empresa', direccion: 'Dirección', tipo: 'Tipo de incidente', clasificacion: 'CTP/STP/Inc. operacional', asesor: 'Asesor', responsable_inv: 'Responsable investigación',
  descripcion: 'Descripción', nota_estado: 'Nota interna', nota_num: 'N° nota interna', arbol: 'Árbol de decisión', calificacion: 'Calificación', metodologia: 'Metodología', informe_final: 'Informe final',
  entrega_informe: 'Fecha entrega informe', calidad: 'Verificación de adherencia' };
const corto = v => { v = v == null || v === '' ? '(vacío)' : String(v); return v.length > 60 ? v.slice(0, 57) + '…' : v; };
async function historial() {
  $('#lgs').hidden = false; $('#lgd').hidden = false; $('#lgb').innerHTML = '<div class="loading">Cargando…</div>';
  try {
    const H = await rpc('inc_historial_lista', { p_limite: 300 }); let dia = '', out = '';
    H.forEach(h => {
      const d = new Date(h.creado), dd = d.toLocaleDateString('es-CL', { weekday: 'long', day: 'numeric', month: 'long', year: 'numeric' });
      if (dd !== dia) { dia = dd; out += `<div class="lgday">${esc(dd)}</div>`; }
      const a = h.detalle?.antes || {}, b = h.detalle?.despues || {};
      let det = '';
      if (h.accion === 'editar') {
        const ch = Object.keys(LBL).filter(k => (a[k] ?? '') !== (b[k] ?? '') && !(a[k] == null && b[k] === '')).map(k => `${LBL[k]}: <s>${esc(corto(a[k]))}</s> → ${esc(corto(b[k]))}`);
        const ma = JSON.stringify((a.medidas || []).map(m => [m.medida, m.responsable, m.plazo, m.plazo_txt, m.estado, m.obs].map(x => x || ''))),
          mb = JSON.stringify((b.medidas || []).filter(m => !medVacia(m)).map(m => [m.medida, m.responsable, m.plazo, m.plazo_txt, m.estado, m.obs].map(x => x || '')));
        if (ma !== mb) { const ea = (a.medidas || []).filter(m => m.estado === 'Realizada').length, eb = (b.medidas || []).filter(m => m.estado === 'Realizada').length; ch.push(`Medidas correctivas: ${(a.medidas || []).length} → ${(b.medidas || []).filter(m => !medVacia(m)).length} (realizadas ${ea} → ${eb})`); }
        det = ch.length ? ch.join('<br>') : 'Guardado sin cambios';
      } else if (h.accion === 'crear') det = `Nuevo evento: ${esc(b.empresa || '')} · ${fmt(b.fecha)}`;
      else if (h.accion === 'eliminar') det = `Se eliminó: ${esc(a.empresa || '')} · ${fmt(a.fecha)} · ${(a.medidas || []).length} medidas`;
      else det = `Carga inicial: ${h.detalle?.eventos || ''} eventos y ${h.detalle?.medidas || ''} medidas desde el Excel`;
      const ic = { crear: ICON.plus, editar: ICON.edit, eliminar: ICON.trash, carga: ICON.dl }[h.accion] || ICON.edit;
      const tit = h.accion === 'carga' ? 'Carga inicial' : `${{ crear: 'Creó', editar: 'Editó', eliminar: 'Eliminó' }[h.accion]} Flash N° ${nF(h.evento_id)}`;
      out += `<div class="lgi"><span class="lgic ${h.accion}">${ic}</span><div><div class="lgti">${esc(tit)}<time>${d.toLocaleTimeString('es-CL', { hour: '2-digit', minute: '2-digit' })}</time></div><div class="lgd1">${h.quien ? `<b>${esc(h.quien)}</b> · ` : ''}${det}${h.accion !== 'eliminar' && h.evento_id ? ` · <a data-flash="${h.evento_id}">abrir</a>` : ''}</div></div></div>`;
    });
    $('#lgb').innerHTML = out || '<div class="empty">Sin cambios registrados</div>';
  } catch (e) { $('#lgb').innerHTML = `<div class="empty">No se pudo cargar el historial: ${esc(e.message)}</div>`; }
}
const cerrarHist = () => { $('#lgs').hidden = true; $('#lgd').hidden = true; };

/* ---------------- EXCEL ----------------
   Se descarga el mismo libro del equipo (plantilla_incidentes.xlsx: Eventos, Panel, fichas Flash, gráficos y fórmulas)
   con los datos de la página escritos en cada ficha. Excel recalcula todo al abrirlo.
   Un libro por año, porque el N° Flash parte en 001 cada año. La plantilla es la de 2026; adaptarAnio la pasa al año pedido. */
const XCELLS = { fecha: ['B8', 'd'], empresa: ['D8'], direccion: ['G8'], tipo: ['B10'], clasificacion: ['D10'], asesor: ['E10'], responsable_inv: ['H10'],
  descripcion: ['B12'], nota_estado: ['D15'], nota_num: ['E15'], arbol: ['D17'], calificacion: ['E17'], metodologia: ['D19'], informe_final: ['D21'],
  entrega_informe: ['E21', 'd'], calidad: ['D23'] };
const XMED = [['medida', 'C'], ['responsable', 'D'], ['plazo', 'E', 'd'], ['plazo_txt', 'F'], ['estado', 'G'], ['obs', 'I']];
const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const serial = iso => (Date.UTC(+iso.slice(0, 4), +iso.slice(5, 7) - 1, +iso.slice(8, 10)) - Date.UTC(1899, 11, 30)) / 864e5;
const colNum = ref => [...ref.match(/^[A-Z]+/)[0]].reduce((t, ch) => t * 26 + ch.charCodeAt(0) - 64, 0);
function setCell(doc, ref, val, isDate) {
  const rn = +ref.match(/\d+/)[0], sd = doc.getElementsByTagNameNS(NS, 'sheetData')[0];
  let row = [...sd.getElementsByTagNameNS(NS, 'row')].find(r => +r.getAttribute('r') === rn);
  if (!row) { row = doc.createElementNS(NS, 'row'); row.setAttribute('r', rn); const nx = [...sd.children].find(r => +r.getAttribute('r') > rn); sd.insertBefore(row, nx || null); }
  let c = [...row.getElementsByTagNameNS(NS, 'c')].find(x => x.getAttribute('r') === ref);
  if (!c) { c = doc.createElementNS(NS, 'c'); c.setAttribute('r', ref); const nx = [...row.children].find(x => colNum(x.getAttribute('r')) > colNum(ref)); row.insertBefore(c, nx || null); }
  while (c.firstChild) c.removeChild(c.firstChild);
  c.removeAttribute('t');
  if (isDate === 'n') { const v = doc.createElementNS(NS, 'v'); v.textContent = String(val); c.appendChild(v); }
  else if (isDate && /^\d{4}-\d{2}-\d{2}$/.test(val)) { const v = doc.createElementNS(NS, 'v'); v.textContent = serial(val); c.appendChild(v); }
  else { c.setAttribute('t', 'inlineStr'); const is = doc.createElementNS(NS, 'is'), t = doc.createElementNS(NS, 't'); t.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve'); t.textContent = String(val); is.appendChild(t); c.appendChild(is); }
}
const cargarScript = src => new Promise((ok, ko) => { const s = document.createElement('script'); s.src = src; s.onload = ok; s.onerror = () => ko(new Error('no se pudo cargar ' + src)); document.head.appendChild(s); });
async function adaptarAnio(zip, hoja, Y) {
  const abrir = async p => new DOMParser().parseFromString(await zip.file(p).async('string'), 'application/xml'),
    cerrar = (p, doc) => zip.file(p, '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + new XMLSerializer().serializeToString(doc).replace(/^<\?xml[^>]*>\s*/, ''));
  for (const [n, p] of Object.entries(hoja)) {
    let x = (await zip.file(p).async('string')).replace(/(©|&#169;) 2026 /g, `$1 ${Y} `).replace('INCIDENTES DVEN 2026', `INCIDENTES DVEN ${Y}`);
    if (/^Flash \d+$/.test(n)) x = x.replace(/(FLASH N(?:°|&#176;) )(\d+)/g, (m, a, k) => `${a}${k.padStart(3, '0')}-${Y}`);
    if (n === 'Eventos') x = x.replace('<col width="8" customWidth="1"', '<col width="11.5" customWidth="1"');   // para que quepa 001-2027
    zip.file(p, x);
  }
  const calc = await abrir(hoja.Calc); for (let i = 1; i <= 100; i++) setCell(calc, 'C' + (i + 1), nF(Y * 1000 + i)); cerrar(hoja.Calc, calc);
  const li = await abrir(hoja.Listas); setCell(li, 'L2', Y, 'n');
  [...FERIADOS].filter(f => f.startsWith(Y + '-')).forEach((f, i) => setCell(li, 'S' + (18 + i), f, true)); cerrar(hoja.Listas, li);
}
async function excel() {
  const anios = [...new Set(EV.map(e => anioF(e.id)))].sort((a, b) => b - a); let Y = anios[0] || 2026;
  if (anios.length > 1) Y = await modal('¿De qué año quieres el Excel?', 'Cada año tiene su propio libro, porque el N° Flash parte en 001 cada año.', [...anios.map(a => ({ t: `Flash ${a}`, v: a })), { t: 'Cancelar', v: 0, cls: 'ghost2' }]);
  if (!Y) return;
  toast('Preparando el Excel…');
  if (!window.JSZip) await cargarScript('https://cdn.jsdelivr.net/npm/jszip@3.10.1/dist/jszip.min.js');
  const res = await fetch('plantilla_incidentes.xlsx', { cache: 'no-cache' });
  if (!res.ok) throw new Error('no se encontró la plantilla del Excel');
  const zip = await JSZip.loadAsync(await res.arrayBuffer());
  const wbx = new DOMParser().parseFromString(await zip.file('xl/workbook.xml').async('string'), 'application/xml');
  const rels = new DOMParser().parseFromString(await zip.file('xl/_rels/workbook.xml.rels').async('string'), 'application/xml');
  const target = {}; [...rels.getElementsByTagName('Relationship')].forEach(r => { target[r.getAttribute('Id')] = 'xl/' + r.getAttribute('Target').replace(/^\/?(xl\/)?/, ''); });
  const hoja = {}; [...wbx.getElementsByTagNameNS(NS, 'sheet')].forEach(s => { hoja[s.getAttribute('name')] = target[s.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id')]; });
  /* la plantilla quedó guardada con un filtro puesto en la lista y filas ocultas: se quitan para que se vea todo */
  for (const [n, p] of Object.entries(hoja)) if (n === 'Eventos' || n.startsWith('Flash ')) {
    const x = await zip.file(p).async('string'), y = x.replace(/<filterColumn\b[\s\S]*?<\/filterColumn>/g, '').replace(/(<row\b[^>]*?) hidden="1"/g, '$1');
    if (y !== x) zip.file(p, y);
  }
  if (Y !== 2026) await adaptarAnio(zip, hoja, Y);   // antes de escribir los eventos, para no tocar sus textos
  const fuera = [], recortadas = [];
  for (const e of EV.filter(x => anioF(x.id) === Y).sort((a, b) => a.id - b.id)) {
    const path = hoja['Flash ' + (e.id > 99999 ? e.id % 1000 : e.id)]; if (!path) { fuera.push(nF(e.id)); continue; }
    const doc = new DOMParser().parseFromString(await zip.file(path).async('string'), 'application/xml');
    Object.entries(XCELLS).forEach(([k, [ref, d]]) => { const v = e[k]; if (v != null && String(v).trim() !== '') setCell(doc, ref, v, d); });
    const ms = (MED[e.id] || []).filter(m => !medVacia(m));
    if (ms.length > 15) recortadas.push(nF(e.id));
    ms.slice(0, 15).forEach((m, i) => XMED.forEach(([k, col, d]) => { const v = m[k]; if (v != null && String(v).trim() !== '') setCell(doc, col + (28 + i), v, d); }));
    zip.file(path, '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + new XMLSerializer().serializeToString(doc).replace(/^<\?xml[^>]*>\s*/, ''));
  }
  const blob = await zip.generateAsync({ type: 'blob', compression: 'DEFLATE', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = `Incidentes_DVEN_${anios.length > 1 ? Y + '_al_' : ''}${hoyISO()}.xlsx`; document.body.appendChild(a); a.click();
  setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 2000);
  let msg = 'Excel descargado. Al abrirlo, si Excel lo pide, presiona «Habilitar edición» para que se calcule.';
  if (fuera.length) msg += ` No caben en el Excel (más de 100 fichas): Flash ${fuera.join(', ')}.`;
  if (recortadas.length) msg += ` Solo se incluyen 15 medidas por ficha en: Flash ${recortadas.join(', ')}.`;
  toast(msg, fuera.length || recortadas.length);
}

/* ---------------- eventos globales ---------------- */
document.addEventListener('click', async ev => {
  const t = ev.target.closest('[data-go],[data-flash],[data-dir],[data-hist],[data-histx],[data-xls],[data-save],[data-desc],[data-del],[data-addm],[data-delm]');
  if (!t) { if (ev.target.id === 'lgs') cerrarHist(); return; }
  if (t.dataset.go) { if (t.dataset.go === 'nuevo' && FORM && FORM.nuevo && !FORM.dirty) FORM = null; ir(t.dataset.go); }
  else if (t.dataset.flash) { cerrarHist(); ir('flash/' + t.dataset.flash); }
  else if (t.dataset.dir) { Object.keys(PF).forEach(k => PF[k] = ''); PF.dir = t.dataset.dir; ir('panel'); }
  else if ('hist' in t.dataset) historial();
  else if ('histx' in t.dataset) cerrarHist();
  else if ('xls' in t.dataset) excel().catch(e => toast('No se pudo generar el Excel: ' + e, true));
  else if ('save' in t.dataset) guardar();
  else if ('desc' in t.dataset) { if (await modal('¿Descartar los cambios?', 'La ficha vuelve a como estaba guardada.', [{ t: 'Descartar', v: 1, cls: 'danger' }, { t: 'Seguir editando', v: 0, cls: 'ghost2' }])) { FORM = null; render(); } }
  else if ('del' in t.dataset) {
    const id = FORM.ev.id;
    if (!(await modal(`¿Eliminar el Flash N° ${nF(id)}?`, 'Se borra la ficha con todas sus medidas correctivas. Queda registrado en Últimas modificaciones.', [{ t: 'Eliminar', v: 1, cls: 'danger' }, { t: 'Cancelar', v: 0, cls: 'ghost2' }]))) return;
    try { await rpc('inc_eliminar', { p_id: id }); FORM = null; await cargar(); toast(`Flash N° ${nF(id)} eliminado`); ir('eventos'); } catch (e) { toast('No se pudo eliminar: ' + e.message, true); }
  }
  else if ('addm' in t.dataset) { FORM.meds.push({}); filasMedidas(); refrescarFicha(); $$('#mtb tr').pop().querySelector('textarea').focus(); }
  else if ('delm' in t.dataset) {
    const i = +t.dataset.delm, m = FORM.meds[i];
    if (!medVacia(m) && !(await modal(`¿Quitar la medida ${i + 1}?`, esc(corto(m.medida)) + '<br>El cambio se aplica al guardar la ficha.', [{ t: 'Quitar', v: 1, cls: 'danger' }, { t: 'Cancelar', v: 0, cls: 'ghost2' }]))) return;
    FORM.meds.splice(i, 1); if (!FORM.meds.length) FORM.meds.push({}); FORM.dirty = true; filasMedidas(); refrescarFicha();
  }
});
$('#view').addEventListener('input', onInput); $('#view').addEventListener('change', onInput);
document.addEventListener('keydown', e => { if (e.key === 'Escape') cerrarHist(); if ((e.ctrlKey || e.metaKey) && e.key === 's' && FORM) { e.preventDefault(); if (FORM.dirty) guardar(); } });

/* ---------------- sonidos ----------------
   Uno al pasar sobre los menús y botones, otro al hacer clic. 
   Los navegadores solo permiten sonido después del primer clic o tecla en la página. */
const SND = { on: true, ctx: null, buf: {}, ult: null, t: 0 };
localStorage.removeItem('inc_sonido');
window.SND = SND;
async function sonidoIniciar() {
  if (SND.ctx) { if (SND.ctx.state === 'suspended') SND.ctx.resume(); return; }
  try {
    SND.ctx = new (window.AudioContext || window.webkitAudioContext)();
    await Promise.all([['clic', 'sonidos/clic.mp3'], ['pasar', 'sonidos/pasar.mp3']].map(async ([k, u]) => { SND.buf[k] = await SND.ctx.decodeAudioData(await (await fetch(u)).arrayBuffer()); }));
  } catch (e) { console.warn('sonido no disponible', e); }
}
function sonar(k, vol) {
  if (!SND.on || !SND.ctx || !SND.buf[k] || SND.ctx.state !== 'running') return;
  const s = SND.ctx.createBufferSource(), g = SND.ctx.createGain(); g.gain.value = vol; s.buffer = SND.buf[k]; s.connect(g).connect(SND.ctx.destination); s.start();
}
['pointerdown', 'keydown'].forEach(t => document.addEventListener(t, sonidoIniciar, { capture: true, passive: true }));
const HOVER = '.rail .rb, .kp button, .cta, .open, .mini, .nx button, .pl li button, .lnk, .addm, .del';
document.addEventListener('mouseover', e => {
  const el = e.target.closest(HOVER);
  if (el === SND.ult) return; SND.ult = el;
  if (!el || el.disabled) return;
  const now = performance.now(); if (now - SND.t < 70) return; SND.t = now;
  sonar('pasar', .45);
});
document.addEventListener('click', e => {
  const el = e.target.closest('button, a, [data-flash], [data-go], [data-dir], th[data-sort], select, input[type=checkbox], input[type=date]');
  if (el && !el.disabled) sonar('clic', .55);
}, true);

/* ---------------- acceso ---------------- */
const RED = 'No se pudo conectar. Revisa tu conexión a internet y vuelve a intentarlo.';
let OCUPADO = false, PEND = '';
function verLogin(msg, ok, espera) {
  $('#login').hidden = false; $('#lgk').hidden = !!espera; $('#lgw').hidden = !espera;
  $('#lgerr').textContent = msg || ''; $('#lgerr').classList.toggle('ok', !!ok);
  if (!espera) $($('#lgus').value ? '#lgpw' : '#lgus').focus();
}
/* conservar: si la sesión venció con cambios sin guardar, la ficha queda abierta detrás y sigue ahí al volver a ingresar */
function salir(msg, conservar, ok) {
  const queda = conservar && FORM && FORM.dirty;
  if (queda) PEND = QUIEN || PEND; else { PEND = ''; if (FORM) FORM.dirty = false; FORM = null; EV = []; MED = {}; $('#view').innerHTML = ''; $('#kp').innerHTML = ''; }
  if (TOKEN && leerSesion() === TOKEN) guardarSesion('');
  TOKEN = ''; QUIEN = ''; LOADED = false; $('#usr').hidden = true; cerrarMenu(); cerrarHist();
  verLogin(queda ? 'Tu sesión venció. Vuelve a ingresar: tus cambios sin guardar siguen aquí.' : msg, ok);
}
/* nueva: la sesión se acaba de abrir en esta página (si la cuenta no tiene acceso, se cierra) */
async function iniciar(nueva) {
  verLogin('', false, true);
  let y;
  try { y = await llamar('sso_sesion', {}); } catch (e) { console.error(e); return verLogin(RED); }
  if (!y) return salir('Tu sesión venció. Vuelve a ingresar.', !!PEND);
  if (!y.acceso) {
    if (nueva) await llamar('mup_salir', {}).catch(() => { });
    TOKEN = ''; $('#lgus').value = '';
    return verLogin(`La cuenta ${y.correo} no tiene acceso a esta sección. Puedes ingresar con otra cuenta o regresar al Portal.`);
  }
  QUIEN = y.nombre; guardarSesion(TOKEN);
  const p = QUIEN.split(/\s+/), b = $('#usr'), nom = QUIEN.toLowerCase();
  b.textContent = p[0][0] + ((p.length > 2 ? p[p.length - 2] : p[1]) || ' ')[0]; b.title = QUIEN; b.setAttribute('aria-label', 'Cuenta de ' + nom); b.hidden = false;
  $('#usm').innerHTML = `<b>${esc(nom)}</b><p>${esc(y.correo)}</p><button type="button">Cerrar sesión</button>`; $('#usm button').onclick = cerrarSesion;
  const queda = PEND === QUIEN && FORM && FORM.dirty; PEND = ''; $('#login').hidden = true;
  if (!queda && FORM) { FORM.dirty = false; FORM = null; }
  try { await cargar(); if (queda) kpis(); else render(); }
  catch (e) { if (!TOKEN) return; setLive(false); if (queda) toast('No se pudieron cargar los datos: ' + e.message, true); else $('#view').innerHTML = `<div class="cd"><div class="empty">No se pudieron cargar los datos: ${esc(e.message)}</div></div>`; }
}
const correoLg = () => { const v = $('#lgus').value.trim().toLowerCase(); return v && !v.includes('@') ? v + '@codelco.cl' : v; };
$('#lgf').addEventListener('submit', async ev => {
  ev.preventDefault(); if (OCUPADO) return;
  const us = correoLg(), k = $('#lgpw').value.trim(), b = $('#lgbtn'); $('#lgsm').textContent = '';
  if (!us) { verLogin('Escribe tu usuario: es tu correo.'); return; }
  if (!k) { verLogin('Escribe tu clave. Si aún no tienes una, pulsa «Solicitar clave».'); return; }
  OCUPADO = true; b.disabled = true; b.textContent = 'Ingresando…'; $('#lgerr').textContent = '';
  try {
    const r = await llamar('mup_entrar', { p_correo: us, p_clave: k });
    if (!r.ok) { verLogin(r.error); return; }
    TOKEN = r.sesion; $('#lgpw').value = ''; await iniciar(true);
  } catch (e) { console.error(e); verLogin(RED); }
  finally { OCUPADO = false; b.disabled = false; b.textContent = 'Ingresar'; }
});
$('#lgsc').addEventListener('click', async () => {
  if (OCUPADO) return; const us = correoLg(), b = $('#lgsc'), m = $('#lgsm'); m.textContent = '';
  if (!us) { verLogin('Primero escribe tu usuario: es tu correo.'); return; }
  OCUPADO = true; b.disabled = true; b.textContent = 'Enviando…'; $('#lgerr').textContent = '';
  let r; try { r = await llamar('mup_solicitar', { p_correo: us }); } catch (e) { console.error(e); r = { error: RED }; }
  OCUPADO = false; b.disabled = false; b.textContent = 'Solicitar clave'; m.classList.toggle('no', !r.ok);
  m.innerHTML = r.ok ? `${r.reciente ? 'Hace un momento enviamos' : 'Enviamos'} un correo a <b>${esc(r.correo)}</b> con el enlace para crear tu clave de ingreso a las aplicaciones del Portal SSO. Vence en 24 horas. Cuando la crees, vuelve a esta página. Si no llega en unos minutos, revisa el correo no deseado.` : esc(r.error || RED);
  m.scrollIntoView({ block: 'nearest' });
});
/* si mientras tanto ingresa en el MUP o crea su clave en otra pestaña, entra aquí sin escribirla de nuevo */
window.addEventListener('storage', e => { if (e.key === TK && e.newValue && !TOKEN && !OCUPADO) { TOKEN = e.newValue; iniciar(); } });
/* menú de la cuenta */
function cerrarMenu() { $('#usm').hidden = true; $('#usr').setAttribute('aria-expanded', 'false'); }
$('#usr').addEventListener('click', () => {
  const m = $('#usm'); if (!m.hidden) return cerrarMenu();
  m.hidden = false; const r = $('#usr').getBoundingClientRect(); m.style.top = r.bottom + 8 + 'px'; m.style.left = Math.max(12, Math.min(r.right - m.offsetWidth, innerWidth - m.offsetWidth - 12)) + 'px';
  $('#usr').setAttribute('aria-expanded', 'true'); $('#usm button').focus();
});
document.addEventListener('pointerdown', e => { if (!$('#usm').hidden && !e.target.closest('#usm,#usr')) cerrarMenu(); });
document.addEventListener('keydown', e => { if (e.key === 'Escape' && !$('#usm').hidden) { cerrarMenu(); $('#usr').focus(); } });
async function cerrarSesion() {
  cerrarMenu();
  if (FORM && FORM.dirty && !(await modal('Tienes cambios sin guardar', 'Si cierras la sesión ahora, se pierden.', [{ t: 'Cerrar sesión igual', v: 1, cls: 'danger' }, { t: 'Seguir editando', v: 0, cls: 'ghost2' }]))) return;
  await llamar('mup_salir', {}).catch(() => { });
  salir('Cerraste tu sesión, también en el MUP y en el Informe Flash.', false, true);
}
/* si se publicó una versión nueva de la página, recargarla sola (cuando no hay cambios sin guardar) */
async function revisarVersion() {
  try { const v = (await (await fetch('version.txt?t=' + Date.now(), { cache: 'no-store' })).text()).trim(); if (v && v !== VERSION && !(FORM && FORM.dirty)) location.reload(); } catch (e) { }
}
revisarVersion(); setInterval(revisarVersion, 120000);
/* actualización automática cada minuto (si no hay una ficha con cambios sin guardar) */
setInterval(async () => {
  if (!TOKEN || !LOADED || document.hidden || (FORM && FORM.dirty) || $('.modal')) return;
  try {
    const before = JSON.stringify(EV.map(e => [e.id, e.actualizado])); await cargar();
    if (JSON.stringify(EV.map(e => [e.id, e.actualizado])) !== before && !(document.activeElement && document.activeElement.closest('#view .fb'))) { if (FORM) FORM = null; render(); } else kpis();
  } catch (e) { if (TOKEN) setLive(false); }
}, 60000);
if (TOKEN) iniciar(); else verLogin();
