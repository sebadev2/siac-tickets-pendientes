// Tabla de tickets abiertos de DIMAAO con filtros combinables, conteos por opción, copia de números y exportación a Excel.
// Datos: /data/tickets.json
//   tramites: { idTramite: [nombre, conCobro 0|1, depto] }
//   rows: [id, plazo v|n, días (atraso o para vencer), etapa A|B|C, acción z|v|e|'', días desde ingreso,
//          trámite, pago, monto (-1 sin cobro), orden emitida 0|1, rebaja 0|1, cubicado 1|0|null]

const DN = { aseo: 'Aseo', ornato: 'Ornato', higiene: 'Higiene' };
const ETAPA = { A: 'Nadie lo tomó', B: 'Detenido a mitad de camino', C: 'Hecho, falta cerrar' };
const ACCL = { z: 'Cero movimiento', v: 'Vecino cumplió, nadie revisó', e: 'Editado sin avanzar' };
const PAGOL = {
  pagado: 'Pagado (confirmado por caja)', grat: 'Gratuidad (cobro $0)', hecho: 'Servicio hecho, falta cerrar',
  pendiente: 'Orden emitida, sin pago', sinorden: 'Monto sin orden de ingreso', fallida: 'Orden con error',
  sincub: 'Sin monto: no se ha cubicado', sinmonto: 'Sin monto registrado', sininfo: 'Sin información de pago',
  nocobro: 'Trámite sin cobro',
};
const PAGOC = {
  pagado: 'var(--slate)', grat: 'var(--mute)', hecho: 'var(--ok)', pendiente: 'var(--ochre)',
  sinorden: 'var(--red)', fallida: 'var(--red)', sincub: 'var(--red)', sinmonto: 'var(--red)',
};
const CONPAGO = ['pagado', 'grat', 'hecho'];
const SINPAGO = ['pendiente', 'sinorden', 'fallida', 'sincub', 'sinmonto', 'sininfo'];
const BASE_DEF = 'https://siacapp.cerronavia.cl';

const FACETS = [
  { k: 'dep', l: 'Departamento', o: [['aseo', 'Aseo', (x) => x.dep === 'aseo'], ['ornato', 'Ornato', (x) => x.dep === 'ornato'], ['higiene', 'Higiene', (x) => x.dep === 'higiene']] },
  { k: 'tid', l: 'Trámite', o: [] },
  { k: 'vc', l: 'Plazo', o: [['v', 'Vencidos', (x) => x.vc === 'v'], ['n', 'En plazo', (x) => x.vc === 'n']] },
  { k: 'dias', l: 'Días de atraso', o: [
    ['plazo', 'En plazo (0)', (x) => x.vc === 'n'],
    ['d30', '1 a 30 días', (x) => x.vc === 'v' && x.d <= 30],
    ['d90', '31 a 90 días', (x) => x.vc === 'v' && x.d > 30 && x.d <= 90],
    ['d180', '91 a 180 días', (x) => x.vc === 'v' && x.d > 90 && x.d <= 180],
    ['dmas', 'Más de 180 días', (x) => x.vc === 'v' && x.d > 180],
  ] },
  { k: 'etapa', l: 'Dónde está detenido', o: Object.entries(ETAPA).map(([v, l]) => [v, l, (x) => x.etapa === v]) },
  { k: 'acc', l: '¿Hubo alguna acción?', o: [...Object.entries(ACCL).map(([v, l]) => [v, l, (x) => x.acc === v]), ['alguna', 'Sí, alguna tarea avanzó', (x) => x.etapa !== 'A']] },
  { k: 'pago', l: 'Situación de pago', o: [
    ['g_con', 'Pagó o tiene gratuidad (todos)', (x) => CONPAGO.includes(x.pago)],
    ['g_sin', 'Con cobro y sin pago (todos)', (x) => SINPAGO.includes(x.pago)],
    ...Object.keys(PAGOL).map((v) => [v, PAGOL[v], (x) => x.pago === v]),
  ] },
  { k: 'cub', l: 'Cubicación (escombros)', o: [['si', 'Cubicado', (x) => x.cub === 1], ['no', 'Sin cubicar', (x) => x.cub === 0]] },
];
const PRESETS = [
  ['Vencidos sin ninguna acción', { vc: 'v', acc: 'z' }],
  ['Cubicados y sin pago', { cub: 'si', pago: 'g_sin' }],
  ['Pagaron y esperan el servicio', { pago: 'pagado' }],
  ['Gratuidad esperando el servicio', { pago: 'grat' }],
  ['Pagaron, pero figuran como “nadie lo tomó”', { pago: 'g_con', etapa: 'A' }],
  ['Orden emitida sin pago', { pago: 'pendiente' }],
  ['Trabajo hecho, falta cerrar', { etapa: 'C' }],
  ['Más de 180 días de atraso', { dias: 'dmas' }],
];
const MF0 = { q: '', dep: 'all', tid: 'all', vc: 'all', dias: 'all', etapa: 'all', acc: 'all', pago: 'all', cub: 'all' };
const COLS = [
  ['id', 'Ticket', (x) => x.id], ['dep', 'Depto', (x) => DN[x.dep]], ['tram', 'Trámite', (x) => x.tram],
  ['dias', 'Plazo', (x) => (x.vc === 'v' ? x.d : -x.d)], ['edad', 'Días desde ingreso', (x) => x.edad],
  ['etapa', 'Dónde está', (x) => x.etapa], ['acc', 'Acción', (x) => x.acc], ['pago', 'Situación de pago', (x) => PAGOL[x.pago]],
  ['cub', 'Cubicación', (x) => x.cub ?? -1], ['monto', 'Monto', (x) => x.monto], ['orden', 'Orden emitida', (x) => x.orden], ['rebaja', 'Rebaja', (x) => x.rebaja],
];

let datos = [];
let corte = '';
let filtros = { ...MF0 };
let orden = { k: 'dias', dir: -1 };
let mostrar = 50;
let lista = [];
let base = BASE_DEF;

const $ = (id) => document.getElementById(id);
const fmt = (n) => n.toLocaleString('es-CL');
const esc = (s) => String(s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const tkUrl = (id) => base.replace(/\/+$/, '') + '/tickets/' + id;
const plazoTxt = (x) => (x.vc === 'v' ? `Vencido hace ${fmt(x.d)} d` : `Vence en ${fmt(x.d)} d`);
const predicado = (f, v) => f.o.find((o) => o[0] === v)?.[2] ?? (() => true);
const pasa = (x, omitir) => {
  if (filtros.q && !String(x.id).includes(filtros.q)) return false;
  return FACETS.every((f) => f.k === omitir || filtros[f.k] === 'all' || predicado(f, filtros[f.k])(x));
};

const cargar = async () => {
  const r = await fetch('/data/tickets.json');
  if (!r.ok) throw new Error('HTTP ' + r.status);
  const j = await r.json();
  corte = j.corte;
  datos = j.rows.map(([id, vc, d, etapa, acc, edad, tid, pago, monto, ord, rebaja, cub]) => {
    const [tram, rp, dep] = j.tramites[tid];
    return { id, vc, d, etapa, acc, edad, tid: String(tid), tram, rp, dep, pago, monto, orden: ord, rebaja, cub };
  });
  const vistos = new Map();
  datos.forEach((x) => { if (!vistos.has(x.tid)) vistos.set(x.tid, x); });
  FACETS.find((f) => f.k === 'tid').o = [...vistos.values()]
    .sort((a, b) => a.dep.localeCompare(b.dep) || a.tram.localeCompare(b.tram))
    .map((x) => [x.tid, DN[x.dep] + ' · ' + x.tram, (y) => y.tid === x.tid]);
};

const dibujarResumen = () => {
  const venc = datos.filter((x) => x.vc === 'v');
  $('corte').textContent = `Datos de la base de producción del SIAC al ${corte}.`;
  $('kpi').innerHTML = [
    [datos.length, 'tickets abiertos'],
    [venc.length, 'vencidos'],
    [venc.filter((x) => x.acc === 'z').length, 'vencidos sin ninguna acción'],
    [datos.filter((x) => CONPAGO.includes(x.pago) && x.etapa === 'A').length, 'pagaron, pero figuran como “nadie lo tomó”'],
  ].map(([n, l]) => `<div class="kpi"><b>${fmt(n)}</b><span>${l}</span></div>`).join('');
};

const dibujarFiltros = () => {
  $('mf').innerHTML = `<label class="mfi${filtros.q ? ' act' : ''}"><span>Buscar ticket</span><input id="mf-q" type="search" inputmode="numeric" placeholder="Ej: 814" value="${esc(filtros.q)}"></label>` +
    FACETS.map((f) => {
      const base = datos.filter((x) => pasa(x, f.k));
      const opciones = f.o.map(([v, l, pr]) => {
        const n = base.filter(pr).length;
        return `<option value="${esc(v)}"${filtros[f.k] === v ? ' selected' : ''}${n ? '' : ' disabled'}>${esc(l)} (${fmt(n)})</option>`;
      }).join('');
      return `<label class="mfi${filtros[f.k] !== 'all' ? ' act' : ''}"><span>${f.l}</span><select data-k="${f.k}"><option value="all">Todos (${fmt(base.length)})</option>${opciones}</select></label>`;
    }).join('');
  document.querySelectorAll('#mf select').forEach((s) => s.addEventListener('change', () => { filtros[s.dataset.k] = s.value; mostrar = 50; dibujar(); }));
  const q = $('mf-q');
  q.addEventListener('change', () => { filtros.q = q.value.replace(/\D/g, ''); mostrar = 50; dibujar(); });
};

const dibujarPresets = () => {
  $('mf-presets').innerHTML = PRESETS.map(([l, f], i) => {
    const on = Object.entries({ ...MF0, ...f }).every(([k, v]) => filtros[k] === v);
    return `<button type="button" class="chip${on ? ' on' : ''}" data-i="${i}">${esc(l)}</button>`;
  }).join('');
  document.querySelectorAll('#mf-presets .chip').forEach((b) => b.addEventListener('click', () => {
    filtros = { ...MF0, ...PRESETS[+b.dataset.i][1] };
    mostrar = 50;
    dibujar();
  }));
};

const dibujarAcciones = () => {
  const activos = FACETS.filter((f) => filtros[f.k] !== 'all')
    .map((f) => f.l + ': ' + (f.o.find((o) => o[0] === filtros[f.k])?.[1] ?? '?'))
    .concat(filtros.q ? ['Ticket contiene ' + filtros.q] : []);
  $('mf-act').innerHTML = `<b style="font-size:20px">${fmt(lista.length)} tickets</b>` +
    (activos.length ? `<span class="muted">${activos.map(esc).join(' · ')}</span><button type="button" class="chip" id="mf-clear">Limpiar filtros</button>` : '') +
    (lista.length ? `<button type="button" class="cp" id="mf-copy">Copiar los ${fmt(lista.length)} números</button><button type="button" class="xl" id="mf-xl">Exportar a Excel (${fmt(lista.length)})</button>` : '');
  $('mf-clear')?.addEventListener('click', () => { filtros = { ...MF0 }; mostrar = 50; dibujar(); });
  $('mf-copy')?.addEventListener('click', async (e) => {
    try {
      await navigator.clipboard.writeText(lista.map((x) => x.id).join(', '));
      e.target.textContent = 'Números copiados';
    } catch {
      e.target.textContent = 'No se pudo copiar';
    }
  });
  $('mf-xl')?.addEventListener('click', (e) => exportar(e.target));
};

const dibujarTabla = () => {
  if (!lista.length) {
    $('mf-out').innerHTML = '<p class="muted">Ningún ticket cumple todos los filtros. Prueba quitando alguno.</p>';
    return;
  }
  const vis = lista.slice(0, mostrar);
  const filas = vis.map((x) => `<tr>
    <td data-l="Ticket"><a href="${esc(tkUrl(x.id))}" target="_blank" rel="noopener">#${x.id}</a></td>
    <td data-l="Depto">${DN[x.dep]}</td>
    <td data-l="Trámite">${esc(x.tram)}</td>
    <td data-l="Plazo" class="${x.vc === 'v' ? 'warn' : ''}" style="white-space:nowrap">${plazoTxt(x)}</td>
    <td class="n" data-l="Días desde ingreso">${fmt(x.edad)}</td>
    <td data-l="Dónde está">${ETAPA[x.etapa]}</td>
    <td data-l="Acción">${ACCL[x.acc] ?? '—'}</td>
    <td data-l="Situación de pago"><span class="pg" style="border-color:${PAGOC[x.pago] ?? 'var(--rule)'}">${PAGOL[x.pago]}</span></td>
    <td data-l="Cubicación">${x.cub === 1 ? 'Sí' : x.cub === 0 ? 'No' : '—'}</td>
    <td class="n" data-l="Monto">${x.monto < 0 ? '—' : x.monto === 0 ? '$0' : '$' + fmt(x.monto)}</td>
    <td data-l="Orden emitida">${x.rp ? (x.orden ? 'Sí' : 'No') : '—'}</td>
    <td data-l="Rebaja">${x.rp ? (x.rebaja ? 'Sí' : 'No') : '—'}</td>
  </tr>`).join('');
  const cab = COLS.map(([k, l]) => `<th><button type="button" class="sortb" data-k="${k}">${l}${orden.k === k ? (orden.dir > 0 ? ' ▲' : ' ▼') : ''}</button></th>`).join('');
  const mas = lista.length > mostrar
    ? `<div class="ptools" style="margin-top:10px"><span class="muted">Mostrando ${fmt(vis.length)} de ${fmt(lista.length)}</span><button type="button" class="chip" id="mf-more">Mostrar 100 más</button><button type="button" class="chip" id="mf-all">Mostrar todos</button></div>`
    : '';
  $('mf-out').innerHTML = `<div class="ptab-wrap"><table class="ptab stack"><thead><tr>${cab}</tr></thead><tbody>${filas}</tbody></table></div>${mas}`;
  document.querySelectorAll('#mf-out .sortb').forEach((b) => b.addEventListener('click', () => {
    const k = b.dataset.k;
    orden = orden.k === k ? { k, dir: -orden.dir } : { k, dir: ['id', 'tram', 'dep'].includes(k) ? 1 : -1 };
    dibujar();
  }));
  $('mf-more')?.addEventListener('click', () => { mostrar += 100; dibujar(); });
  $('mf-all')?.addEventListener('click', () => { mostrar = lista.length; dibujar(); });
};

const dibujar = () => {
  const col = COLS.find((c) => c[0] === orden.k);
  lista = datos.filter((x) => pasa(x, null)).sort((a, b) => {
    const va = col[2](a), vb = col[2](b);
    return (va > vb ? 1 : va < vb ? -1 : 0) * orden.dir || b.id - a.id;
  });
  dibujarPresets();
  dibujarFiltros();
  dibujarAcciones();
  dibujarTabla();
};

const exportar = async (boton) => {
  const texto = boton.textContent;
  boton.textContent = 'Generando Excel…';
  try {
    const XLSX = await import('xlsx');
    const head = ['Ticket', 'Enlace', 'Departamento', 'Trámite', 'Plazo', 'Días de atraso', 'Días para vencer', 'Días desde ingreso', 'Dónde está', 'Acción', 'Situación de pago', 'Cubicación', 'Monto', 'Orden emitida', 'Rebaja'];
    const filas = lista.map((x) => [
      x.id, tkUrl(x.id), DN[x.dep], x.tram, x.vc === 'v' ? 'Vencido' : 'En plazo', x.vc === 'v' ? x.d : '', x.vc === 'n' ? x.d : '',
      x.edad, ETAPA[x.etapa], ACCL[x.acc] ?? '', PAGOL[x.pago], x.cub === 1 ? 'Sí' : x.cub === 0 ? 'No' : '',
      x.monto < 0 ? '' : x.monto, x.rp ? (x.orden ? 'Sí' : 'No') : '', x.rp ? (x.rebaja ? 'Sí' : 'No') : '',
    ]);
    const ws = XLSX.utils.aoa_to_sheet([head, ...filas]);
    filas.forEach((f, i) => {
      const c = ws[XLSX.utils.encode_cell({ r: i + 1, c: 1 })];
      if (c) c.l = { Target: f[1] };
    });
    ws['!cols'] = [9, 40, 13, 36, 10, 10, 10, 10, 26, 26, 30, 11, 11, 10, 8].map((wch) => ({ wch }));
    ws['!autofilter'] = { ref: ws['!ref'] };
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Tickets');
    XLSX.writeFile(wb, `tickets_dimaao_filtrados_corte-${corte}.xlsx`);
    boton.textContent = texto;
  } catch (e) {
    console.error(e);
    boton.textContent = 'No se pudo generar el Excel';
  }
};

export const iniciar = async () => {
  try { base = localStorage.getItem('siacappBase') || BASE_DEF; } catch { base = BASE_DEF; }
  const inp = $('baseUrl');
  inp.value = base;
  inp.addEventListener('change', () => {
    base = inp.value.trim() || BASE_DEF;
    try { localStorage.setItem('siacappBase', base); } catch { /* sin almacenamiento local */ }
    dibujar();
  });
  try {
    await cargar();
  } catch (e) {
    console.error(e);
    $('corte').textContent = 'No se pudieron cargar los datos de tickets. Recarga la página.';
    return;
  }
  dibujarResumen();
  dibujar();
};
