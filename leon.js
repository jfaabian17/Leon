// ============================================================================
// 1. CREDENCIALES DE SUPABASE
// ============================================================================
const SUPABASE_URL = 'https://kadvedtfwiguzrbqmfdn.supabase.co';
const SUPABASE_ANON_KEY = 'sb_publishable_YUXJM3EaCWDRVrVRXMdadQ_h8ef_aJO';

// ============================================================================
// 2. CALIBRACIÓN DEL EXCEL DE RECIBOS (4 recibos exactos = 1 hoja)
// ============================================================================
const EXCEL_LAYOUT = {
  colWidths: [16.5, 21.5, 2.0, 2.5, 18.5, 41.5],
  rowHeightsCarta: [6, 15, 15, 14, 18, 18, 18, 17, 17, 18, 18, 10],
  rowHeightsA4: [7, 16, 16, 15, 19, 19, 19, 18, 18, 19, 19, 11],
};

const MESES = ['Ene', 'Feb', 'Mar', 'Abr', 'May', 'Jun', 'Jul', 'Ago', 'Sep', 'Oct', 'Nov', 'Dic'];
const ORDEN_HOJAS = [
  [0, 3, 6, 9],   // Hoja 1: Ene, Abr, Jul, Oct
  [1, 4, 7, 10],  // Hoja 2: Feb, May, Ago, Nov
  [2, 5, 8, 11],  // Hoja 3: Mar, Jun, Sep, Dic
];

// ============================================================================
// 3. ESTADO GLOBAL Y REFERENCIAS DOM
// ============================================================================
let db = null;

const state = {
  config: {
    entidad_l1: 'CORPORACIÓN DE SERVICIO ACUEDUCTO Y',
    entidad_l2: 'ALCANTARILLADO AGUALEÓN',
    nit: 'NIT. 900.133.674-1',
    valor_texto: 'Cinco Mil Pesos',
    valor_numero: '$ 5.000',
    pagado_a: 'Maximino Parra Silva',
    digitos: 5,
    anio_base: 2026,
  },
  todosParticipantes: [],     // Activos + inactivos ordenados por orden (1..24)
  participantesActivos: [],   // Solo activos ordenados
  historialCompleto: [],      // Filas de asignaciones_anuales
  asignacionesAnioActual: [], // Plan calculado o cargado para el año en Recibos
  contableAnio: 2026,
  contableMapa: new Map(),    // key: `${participante_id}-${mes}` -> boolean (año abierto en Contable)
  contableHistorial: [],      // Todas las entregas (entregado = true) de todos los años
};

const dom = {
  dbStatus: document.getElementById('dbStatus'),
  yearStateBadge: document.getElementById('yearStateBadge'),
  inputAnio: document.getElementById('inputAnio'),
  selectPapel: document.getElementById('selectPapel'),
  statParticipantes: document.getElementById('statParticipantes'),
  statRango: document.getElementById('statRango'),
  statHojas: document.getElementById('statHojas'),
  btnGuardarYExportar: document.getElementById('btnGuardarYExportar'),
  btnSoloGuardar: document.getElementById('btnSoloGuardar'),
  btnSoloExportar: document.getElementById('btnSoloExportar'),
  selectPreviewPersona: document.getElementById('selectPreviewPersona'),
  btnExportarPreview: document.getElementById('btnExportarPreview'),
  previewContainer: document.getElementById('previewContainer'),

  contableTitulo: document.getElementById('contableTitulo'),
  inputAnioContable: document.getElementById('inputAnioContable'),
  statEntregados: document.getElementById('statEntregados'),
  statPendientes: document.getElementById('statPendientes'),
  statRecaudo: document.getElementById('statRecaudo'),
  btnExcelContableBlanco: document.getElementById('btnExcelContableBlanco'),
  btnExcelContableMarcas: document.getElementById('btnExcelContableMarcas'),
  tbodyContable: document.getElementById('tbodyContable'),
  tfootContable: document.getElementById('tfootContable'),

  filtroAnioListado: document.getElementById('filtroAnioListado'),
  btnExportarAnioListado: document.getElementById('btnExportarAnioListado'),
  btnExportarContableHistorial: document.getElementById('btnExportarContableHistorial'),
  btnRecargarListado: document.getElementById('btnRecargarListado'),
  histStatEntregados: document.getElementById('histStatEntregados'),
  histStatPendientes: document.getElementById('histStatPendientes'),
  histStatRecaudo: document.getElementById('histStatRecaudo'),
  tbodyHistorial: document.getElementById('tbodyHistorial'),

  countParticipantes: document.getElementById('countParticipantes'),
  formAgregarParticipante: document.getElementById('formAgregarParticipante'),
  inputNuevoNombre: document.getElementById('inputNuevoNombre'),
  inputBuscarParticipante: document.getElementById('inputBuscarParticipante'),
  chkMostrarInactivos: document.getElementById('chkMostrarInactivos'),
  thAnioActual: document.getElementById('thAnioActual'),
  tbodyParticipantes: document.getElementById('tbodyParticipantes'),

  cfgEntidad1: document.getElementById('cfgEntidad1'),
  cfgEntidad2: document.getElementById('cfgEntidad2'),
  cfgNit: document.getElementById('cfgNit'),
  cfgDigitos: document.getElementById('cfgDigitos'),
  cfgValorTexto: document.getElementById('cfgValorTexto'),
  cfgValorNumero: document.getElementById('cfgValorNumero'),
  cfgPagadoA: document.getElementById('cfgPagadoA'),
  btnGuardarConfig: document.getElementById('btnGuardarConfig'),

  toast: document.getElementById('toast'),
};

// ============================================================================
// 4. UTILIDADES
// ============================================================================
function padNumber(num, digitos = state.config.digitos) {
  return String(num).padStart(digitos, '0');
}

function escapeHtml(text) {
  return String(text ?? '')
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;');
}

function sanitizeFileName(text) {
  return String(text || 'Recibos')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[^a-zA-Z0-9_-]+/g, '_')
    .replace(/^_+|_+$/g, '');
}

function parseValorNumerico(texto) {
  const digits = String(texto || '').replace(/[^\d]/g, '');
  return digits ? parseInt(digits, 10) : 0;
}

function formatCOP(valor) {
  return '$ ' + Number(valor || 0).toLocaleString('es-CO');
}

let toastTimer = null;
function showToast(msg, type = 'info') {
  dom.toast.textContent = msg;
  dom.toast.className = `toast ${type}`;
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => dom.toast.classList.add('hidden'), 3500);
}

// ============================================================================
// 5. NAVEGACIÓN ENTRE PESTAÑAS
// ============================================================================
function activarVista(viewId) {
  document.querySelectorAll('.view').forEach((v) => v.classList.remove('active'));
  document.querySelectorAll('.nav-pill, .top-btn').forEach((b) => {
    b.classList.toggle('active', b.dataset.view === viewId);
  });
  const target = document.getElementById(viewId);
  if (target) target.classList.add('active');
}

document.querySelectorAll('.nav-pill, .top-btn').forEach((btn) => {
  btn.addEventListener('click', () => activarVista(btn.dataset.view));
});

// ============================================================================
// 6. SUPABASE: CARGA GENERAL
// ============================================================================
async function cargarTodoDesdeSupabase() {
  if (!db) return;

  try {
    dom.dbStatus.textContent = 'Cargando...';
    dom.dbStatus.className = 'status-pill status-warn';

    const [resConfig, resPart, resHist, resContAll] = await Promise.all([
      db.from('configuracion').select('*').eq('id', 1).maybeSingle(),
      db
        .from('participantes')
        .select('*')
        .order('orden', { ascending: true, nullsFirst: false })
        .order('id', { ascending: true }),
      db
        .from('asignaciones_anuales')
        .select('id, participante_id, anio, numero_inicio, numero_fin, creado_en, participantes(nombre)')
        .order('anio', { ascending: false })
        .order('numero_inicio', { ascending: true }),
      db
        .from('registro_contable')
        .select('participante_id, anio, mes, entregado')
        .eq('entregado', true),
    ]);

    if (resConfig.error) throw resConfig.error;
    if (resPart.error) throw resPart.error;
    if (resHist.error) throw resHist.error;

    if (resConfig.data) {
      state.config = { ...state.config, ...resConfig.data };
    }

    state.todosParticipantes = (resPart.data || []).sort(
      (a, b) => (a.orden ?? 9999) - (b.orden ?? 9999) || a.id - b.id
    );
    state.participantesActivos = state.todosParticipantes.filter((p) => p.activo);

    state.historialCompleto = (resHist.data || []).map((row) => ({
      id: row.id,
      participante_id: row.participante_id,
      nombre: row.participantes?.nombre || '(Sin nombre)',
      anio: row.anio,
      numero_inicio: row.numero_inicio,
      numero_fin: row.numero_fin,
    }));

    state.contableHistorial = resContAll.error ? [] : (resContAll.data || []);

    dom.dbStatus.textContent = 'Supabase conectado';
    dom.dbStatus.className = 'status-pill status-ok';

    rellenarFormularioConfig();
    recalcularAnioSeleccionado();
    sincronizarMapaContable(parseInt(dom.inputAnioContable.value, 10) || 2026);
    renderFiltroAnios();
    renderTablaHistorial();
  } catch (err) {
    console.error(err);
    dom.dbStatus.textContent = 'Error Supabase';
    dom.dbStatus.className = 'status-pill status-error';
    showToast(`Error Supabase: ${err.message}`, 'error');
  }
}

// ============================================================================
// 7. CÁLCULO DE NUMERACIÓN ANUAL (CONTINUACIÓN AUTOMÁTICA ENTRE AÑOS)
// ============================================================================
function recalcularAnioSeleccionado() {
  const anio = parseInt(dom.inputAnio.value, 10) || 2026;
  dom.thAnioActual.textContent = anio;

  const guardadosAnio = state.historialCompleto.filter((h) => h.anio === anio);
  const mapaGuardados = new Map(guardadosAnio.map((h) => [h.participante_id, h]));

  const participantes = state.participantesActivos;
  const cantidad = participantes.length;

  let siguienteLibre = 1;
  if (guardadosAnio.length > 0) {
    siguienteLibre = Math.max(...guardadosAnio.map((g) => g.numero_fin)) + 1;
  } else if (anio === state.config.anio_base) {
    siguienteLibre = 1;
  } else {
    const anteriores = state.historialCompleto.filter((h) => h.anio < anio);
    if (anteriores.length > 0) {
      siguienteLibre = Math.max(...anteriores.map((g) => g.numero_fin)) + 1;
    } else {
      const diff = Math.max(0, anio - state.config.anio_base);
      siguienteLibre = diff * (cantidad * 12) + 1;
    }
  }

  let todosGuardados = cantidad > 0;
  const resultado = [];

  for (const p of participantes) {
    if (mapaGuardados.has(p.id)) {
      const reg = mapaGuardados.get(p.id);
      resultado.push({
        participante_id: p.id,
        nombre: p.nombre,
        anio,
        numero_inicio: reg.numero_inicio,
        numero_fin: reg.numero_fin,
        guardado: true,
      });
    } else {
      todosGuardados = false;
      const inicio = siguienteLibre;
      const fin = inicio + 11;
      siguienteLibre = fin + 1;
      resultado.push({
        participante_id: p.id,
        nombre: p.nombre,
        anio,
        numero_inicio: inicio,
        numero_fin: fin,
        guardado: false,
      });
    }
  }

  state.asignacionesAnioActual = resultado;

  dom.statParticipantes.textContent = cantidad;
  dom.countParticipantes.textContent = `${cantidad} activos`;
  dom.statHojas.textContent = `${cantidad * 3} hojas`;

  if (resultado.length > 0) {
    const minNum = Math.min(...resultado.map((r) => r.numero_inicio));
    const maxNum = Math.max(...resultado.map((r) => r.numero_fin));
    dom.statRango.textContent = `${padNumber(minNum)} – ${padNumber(maxNum)}`;
  } else {
    dom.statRango.textContent = '-----';
  }

  if (todosGuardados) {
    dom.yearStateBadge.textContent = `Año ${anio} guardado`;
    dom.yearStateBadge.className = 'status-pill status-ok';
  } else if (guardadosAnio.length > 0) {
    dom.yearStateBadge.textContent = `Año ${anio} parcial`;
    dom.yearStateBadge.className = 'status-pill status-warn';
  } else {
    dom.yearStateBadge.textContent = `Año ${anio} pendiente`;
    dom.yearStateBadge.className = 'status-pill status-neutral';
  }

  renderTablaParticipantes();
  renderSelectorPreview();
  renderVistaPrevia();
}

// ============================================================================
// 8. REGISTRO CONTABLE (CONTADOR DE RECIBOS ENTREGADOS)
// ============================================================================
function obtenerParticipantesContable(anio) {
  const guardados = state.historialCompleto
    .filter((h) => h.anio === anio)
    .sort((a, b) => a.numero_inicio - b.numero_inicio);

  if (guardados.length > 0) {
    return guardados.map((g, idx) => ({
      orden: idx + 1,
      id: g.participante_id,
      nombre: g.nombre,
    }));
  }

  return state.participantesActivos.map((p, idx) => ({
    orden: p.orden ?? idx + 1,
    id: p.id,
    nombre: p.nombre,
  }));
}

function sincronizarMapaContable(anio) {
  state.contableAnio = anio;
  dom.contableTitulo.textContent = `Registro Contable de Agualeón ${anio}`;
  state.contableMapa = new Map();

  state.contableHistorial.forEach((row) => {
    if (row.anio === anio && row.entregado) {
      state.contableMapa.set(`${row.participante_id}-${row.mes}`, true);
    }
  });

  renderTablaContable();
}

function renderTablaContable() {
  const anio = state.contableAnio;
  const lista = obtenerParticipantesContable(anio);
  const totalesMes = new Array(12).fill(0);
  let totalEntregados = 0;

  if (lista.length === 0) {
    dom.tbodyContable.innerHTML =
      '<tr><td colspan="15" style="color:#94a3b8;padding:18px;">No hay participantes cargados.</td></tr>';
    dom.tfootContable.innerHTML = '';
    return;
  }

  dom.tbodyContable.innerHTML = lista
    .map((p, idx) => {
      let totalPersona = 0;
      const celdasMeses = MESES.map((_, mIdx) => {
        const mesNum = mIdx + 1;
        const checked = state.contableMapa.get(`${p.id}-${mesNum}`) === true;
        if (checked) {
          totalPersona++;
          totalesMes[mIdx]++;
          totalEntregados++;
        }
        return `<td class="cell-check ${checked ? 'checked' : ''}" data-pid="${p.id}" data-mes="${mesNum}">${checked ? '✓' : ''}</td>`;
      }).join('');

      return `
        <tr>
          <td class="col-num">${idx + 1}</td>
          <td class="col-name">${escapeHtml(p.nombre)}</td>
          ${celdasMeses}
          <td class="col-total">${totalPersona}/12</td>
        </tr>
      `;
    })
    .join('');

  dom.tfootContable.innerHTML = `
    <tr>
      <td class="col-num"></td>
      <td class="col-name">Todos</td>
      ${totalesMes.map((t) => `<td>${t}</td>`).join('')}
      <td>${totalEntregados}</td>
    </tr>
  `;

  const totalPosibles = lista.length * 12;
  const valorUnitario = parseValorNumerico(state.config.valor_numero);
  dom.statEntregados.textContent = `${totalEntregados} / ${totalPosibles}`;
  dom.statPendientes.textContent = `${totalPosibles - totalEntregados}`;
  dom.statRecaudo.textContent = formatCOP(totalEntregados * valorUnitario);
}

dom.tbodyContable.addEventListener('click', async (e) => {
  const cell = e.target.closest('.cell-check');
  if (!cell || !db) return;

  const pid = Number(cell.dataset.pid);
  const mes = Number(cell.dataset.mes);
  const anio = state.contableAnio;
  const key = `${pid}-${mes}`;
  const nuevoValor = !(state.contableMapa.get(key) === true);

  // Actualización optimista inmediata en Contable e Historial Anual
  if (nuevoValor) {
    state.contableMapa.set(key, true);
    state.contableHistorial.push({ participante_id: pid, anio, mes, entregado: true });
  } else {
    state.contableMapa.delete(key);
    state.contableHistorial = state.contableHistorial.filter(
      (c) => !(c.participante_id === pid && c.anio === anio && c.mes === mes)
    );
  }
  renderTablaContable();
  renderFiltroAnios();
  renderTablaHistorial();

  const { error } = await db
    .from('registro_contable')
    .upsert(
      {
        participante_id: pid,
        anio,
        mes,
        entregado: nuevoValor,
        actualizado_en: new Date().toISOString(),
      },
      { onConflict: 'participante_id,anio,mes' }
    );

  if (error) {
    if (nuevoValor) {
      state.contableMapa.delete(key);
      state.contableHistorial = state.contableHistorial.filter(
        (c) => !(c.participante_id === pid && c.anio === anio && c.mes === mes)
      );
    } else {
      state.contableMapa.set(key, true);
      state.contableHistorial.push({ participante_id: pid, anio, mes, entregado: true });
    }
    renderTablaContable();
    renderFiltroAnios();
    renderTablaHistorial();
    showToast(`Error al guardar marca: ${error.message}`, 'error');
  }
});

// ============================================================================
// 9. CRUD PARTICIPANTES, HISTORIAL Y CONFIGURACIÓN
// ============================================================================
async function guardarAsignacionesAnioActual() {
  if (!db) return false;
  if (state.asignacionesAnioActual.length === 0) {
    showToast('No hay participantes activos.', 'error');
    return false;
  }

  const filas = state.asignacionesAnioActual.map((item) => ({
    participante_id: item.participante_id,
    anio: item.anio,
    numero_inicio: item.numero_inicio,
    numero_fin: item.numero_fin,
  }));

  const { error } = await db
    .from('asignaciones_anuales')
    .upsert(filas, { onConflict: 'participante_id,anio' });

  if (error) {
    showToast(`Error al guardar año: ${error.message}`, 'error');
    return false;
  }

  showToast(`Año ${dom.inputAnio.value} guardado en Supabase.`, 'success');
  await cargarTodoDesdeSupabase();
  return true;
}

async function agregarParticipante(nombre) {
  if (!db) return;
  const limpio = nombre.trim();
  if (!limpio) return;

  const maxOrden = state.todosParticipantes.reduce((m, p) => Math.max(m, p.orden || 0), 0);

  const { error } = await db
    .from('participantes')
    .upsert({ nombre: limpio, activo: true, orden: maxOrden + 1 }, { onConflict: 'nombre' });

  if (error) {
    showToast(`Error al agregar: ${error.message}`, 'error');
    return;
  }

  dom.inputNuevoNombre.value = '';
  showToast(`"${limpio}" agregado.`, 'success');
  await cargarTodoDesdeSupabase();
}

window.cambiarEstadoParticipante = async function (id, nombre, activar) {
  if (!db) return;
  const msg = activar
    ? `¿Reactivar a "${nombre}" para los próximos años?`
    : `¿Desactivar a "${nombre}"? Su historial guardado se conservará.`;
  if (!confirm(msg)) return;

  const { error } = await db
    .from('participantes')
    .update({ activo: activar })
    .eq('id', id);

  if (error) {
    showToast(`Error: ${error.message}`, 'error');
    return;
  }

  showToast(`"${nombre}" ${activar ? 'reactivado' : 'desactivado'}.`, 'success');
  await cargarTodoDesdeSupabase();
};

async function guardarConfiguracion() {
  if (!db) return;
  const nueva = {
    id: 1,
    entidad_l1: dom.cfgEntidad1.value.trim() || state.config.entidad_l1,
    entidad_l2: dom.cfgEntidad2.value.trim() || state.config.entidad_l2,
    nit: dom.cfgNit.value.trim() || state.config.nit,
    valor_texto: dom.cfgValorTexto.value.trim() || state.config.valor_texto,
    valor_numero: dom.cfgValorNumero.value.trim() || state.config.valor_numero,
    pagado_a: dom.cfgPagadoA.value.trim() || state.config.pagado_a,
    digitos: Math.max(3, Math.min(8, parseInt(dom.cfgDigitos.value, 10) || 5)),
  };

  const { error } = await db.from('configuracion').upsert(nueva);
  if (error) {
    showToast(`Error al guardar configuración: ${error.message}`, 'error');
    return;
  }

  state.config = { ...state.config, ...nueva };
  showToast('Configuración guardada en Supabase.', 'success');
  recalcularAnioSeleccionado();
  renderTablaHistorial();
  renderTablaContable();
}

// ============================================================================
// 10. RENDER DE TABLAS Y VISTA PREVIA
// ============================================================================
function rellenarFormularioConfig() {
  dom.cfgEntidad1.value = state.config.entidad_l1;
  dom.cfgEntidad2.value = state.config.entidad_l2;
  dom.cfgNit.value = state.config.nit;
  dom.cfgDigitos.value = state.config.digitos;
  dom.cfgValorTexto.value = state.config.valor_texto;
  dom.cfgValorNumero.value = state.config.valor_numero;
  dom.cfgPagadoA.value = state.config.pagado_a;
}

function renderTablaParticipantes() {
  const filtro = dom.inputBuscarParticipante.value.trim().toLowerCase();
  const mostrarInactivos = dom.chkMostrarInactivos.checked;
  const mapaRangos = new Map(state.asignacionesAnioActual.map((a) => [a.participante_id, a]));

  const lista = state.todosParticipantes.filter((p) => {
    if (!mostrarInactivos && !p.activo) return false;
    return p.nombre.toLowerCase().includes(filtro);
  });

  if (lista.length === 0) {
    dom.tbodyParticipantes.innerHTML =
      '<tr><td colspan="5" style="text-align:center;color:#94a3b8;">Sin resultados</td></tr>';
    return;
  }

  dom.tbodyParticipantes.innerHTML = lista
    .map((p, idx) => {
      const asig = mapaRangos.get(p.id);
      const rango = asig
        ? `${padNumber(asig.numero_inicio)}–${padNumber(asig.numero_fin)}`
        : '—';
      const estadoBadge = p.activo
        ? '<span class="status-pill status-ok">Activo</span>'
        : '<span class="status-pill status-neutral">Inactivo</span>';
      const safeName = escapeHtml(p.nombre).replaceAll("'", "\\'");

      return `
        <tr>
          <td>${p.orden ?? idx + 1}</td>
          <td><strong>${escapeHtml(p.nombre)}</strong></td>
          <td>${estadoBadge}</td>
          <td class="mono">${rango}</td>
          <td class="text-right">
            ${
              asig
                ? `<button class="btn btn-dark btn-sm" onclick="exportarIndividualPorId(${p.id})">Excel</button>`
                : ''
            }
            ${
              p.activo
                ? `<button class="btn btn-danger-ghost" onclick="cambiarEstadoParticipante(${p.id}, '${safeName}', false)">Quitar</button>`
                : `<button class="btn btn-green btn-sm" onclick="cambiarEstadoParticipante(${p.id}, '${safeName}', true)">Reactivar</button>`
            }
          </td>
        </tr>
      `;
    })
    .join('');
}

function obtenerFilasHistorialCombinado() {
  const mapaOrden = new Map(state.todosParticipantes.map((p) => [p.id, p]));
  const filas = state.historialCompleto.map((h) => ({
    ...h,
    orden: mapaOrden.get(h.participante_id)?.orden ?? 9999,
    tieneAsignacion: true,
  }));

  const existentes = new Set(filas.map((f) => `${f.anio}-${f.participante_id}`));

  // Incluir años que ya tienen marcas en Registro Contable aunque no se hayan guardado recibos aún
  const aniosSoloContable = [
    ...new Set(state.contableHistorial.map((c) => c.anio)),
  ].filter((anio) => !state.historialCompleto.some((h) => h.anio === anio));

  for (const anio of aniosSoloContable) {
    for (const p of state.participantesActivos) {
      const key = `${anio}-${p.id}`;
      if (!existentes.has(key)) {
        existentes.add(key);
        filas.push({
          id: null,
          participante_id: p.id,
          nombre: p.nombre,
          anio,
          numero_inicio: null,
          numero_fin: null,
          orden: p.orden ?? 9999,
          tieneAsignacion: false,
        });
      }
    }
  }

  return filas.sort((a, b) => {
    if (b.anio !== a.anio) return b.anio - a.anio;
    if (a.numero_inicio !== null && b.numero_inicio !== null) {
      return a.numero_inicio - b.numero_inicio;
    }
    return a.orden - b.orden;
  });
}

function renderFiltroAnios() {
  const actual = dom.filtroAnioListado.value || 'ALL';
  const anios = [
    ...new Set([
      ...state.historialCompleto.map((h) => h.anio),
      ...state.contableHistorial.map((c) => c.anio),
    ]),
  ].sort((a, b) => b - a);

  dom.filtroAnioListado.innerHTML =
    '<option value="ALL">Todos los años</option>' +
    anios.map((a) => `<option value="${a}">Año ${a}</option>`).join('');

  if (anios.includes(Number(actual))) {
    dom.filtroAnioListado.value = actual;
  }
}

function renderTablaHistorial() {
  const filtro = dom.filtroAnioListado.value;
  const todas = obtenerFilasHistorialCombinado();
  const lista =
    filtro === 'ALL'
      ? todas
      : todas.filter((h) => String(h.anio) === String(filtro));

  // Contar entregas por (anio-participante_id)
  const conteoEntregas = new Map();
  for (const c of state.contableHistorial) {
    if (!c.entregado) continue;
    const key = `${c.anio}-${c.participante_id}`;
    conteoEntregas.set(key, (conteoEntregas.get(key) || 0) + 1);
  }

  const valorUnitario = parseValorNumerico(state.config.valor_numero);
  let sumEntregados = 0;
  let sumPosibles = 0;

  if (lista.length === 0) {
    dom.tbodyHistorial.innerHTML =
      '<tr><td colspan="8" style="text-align:center;color:#94a3b8;padding:18px;">Aún no hay registros guardados en Supabase.</td></tr>';
    if (dom.histStatEntregados) dom.histStatEntregados.textContent = '0 / 0';
    if (dom.histStatPendientes) dom.histStatPendientes.textContent = '0';
    if (dom.histStatRecaudo) dom.histStatRecaudo.textContent = '$ 0';
    return;
  }

  dom.tbodyHistorial.innerHTML = lista
    .map((item) => {
      const total = item.tieneAsignacion ? item.numero_fin - item.numero_inicio + 1 : 12;
      const entregados = conteoEntregas.get(`${item.anio}-${item.participante_id}`) || 0;
      const recaudo = entregados * valorUnitario;
      sumEntregados += entregados;
      sumPosibles += total;

      const badgeClass =
        entregados >= total
          ? 'status-ok'
          : entregados > 0
          ? 'status-warn'
          : 'status-neutral';

      return `
        <tr>
          <td><strong>${item.anio}</strong></td>
          <td>${escapeHtml(item.nombre)}</td>
          <td class="mono">${item.tieneAsignacion ? padNumber(item.numero_inicio) : '—'}</td>
          <td class="mono">${item.tieneAsignacion ? padNumber(item.numero_fin) : '—'}</td>
          <td>${total}</td>
          <td><span class="status-pill ${badgeClass}">${entregados}/${total}</span></td>
          <td class="mono ${entregados > 0 ? 'text-green' : 'muted'}">${formatCOP(recaudo)}</td>
          <td class="text-right">
            ${
              item.tieneAsignacion
                ? `<button class="btn btn-dark btn-sm" onclick="exportarDesdeHistorial(${item.id})">Excel</button>`
                : '<span class="muted">Sin asignar</span>'
            }
          </td>
        </tr>
      `;
    })
    .join('');

  if (dom.histStatEntregados) {
    dom.histStatEntregados.textContent = `${sumEntregados} / ${sumPosibles}`;
  }
  if (dom.histStatPendientes) {
    dom.histStatPendientes.textContent = `${Math.max(0, sumPosibles - sumEntregados)}`;
  }
  if (dom.histStatRecaudo) {
    dom.histStatRecaudo.textContent = formatCOP(sumEntregados * valorUnitario);
  }
}

function renderSelectorPreview() {
  const prev = dom.selectPreviewPersona.value;
  dom.selectPreviewPersona.innerHTML = state.asignacionesAnioActual
    .map((i) => `<option value="${i.participante_id}">${escapeHtml(i.nombre)}</option>`)
    .join('');

  if (prev && state.asignacionesAnioActual.some((i) => String(i.participante_id) === String(prev))) {
    dom.selectPreviewPersona.value = prev;
  }
}

function renderVistaPrevia() {
  const idSel = Number(dom.selectPreviewPersona.value);
  const item =
    state.asignacionesAnioActual.find((i) => i.participante_id === idSel) ||
    state.asignacionesAnioActual[0];

  if (!item) {
    dom.previewContainer.innerHTML = '<p class="muted">No hay participantes activos para previsualizar.</p>';
    return;
  }

  const cfg = state.config;
  const valorCombinado = `${cfg.valor_texto} - ${cfg.valor_numero}`;

  dom.previewContainer.innerHTML = ORDEN_HOJAS.map((mesesHoja, idxHoja) => {
    const recibosHtml = mesesHoja
      .map((mesIdx) => {
        const num = padNumber(item.numero_inicio + mesIdx);
        const concepto = `Mes de ${MESES[mesIdx]} de ${item.anio}`;
        return `
          <div class="receipt-card">
            <div class="receipt-stub">
              <div class="r-title">${escapeHtml(cfg.entidad_l1)}<br>${escapeHtml(cfg.entidad_l2)}</div>
              <div class="r-nit">${escapeHtml(cfg.nit)}</div>
              <div class="r-row"><span>Número de Recibo</span><span class="r-val">${num}</span></div>
              <div class="r-row"><span>Fecha:</span><span class="r-val"></span></div>
              <div class="r-row"><span>Usuario</span><span class="r-val">${escapeHtml(item.nombre)}</span></div>
              <div class="r-row"><span>Valor:</span><span class="r-val">${escapeHtml(cfg.valor_texto)}</span></div>
              <div class="r-row"><span></span><span class="r-val">${escapeHtml(cfg.valor_numero)}</span></div>
              <div class="r-row"><span>Concepto:</span><span class="r-val">${escapeHtml(concepto)}</span></div>
              <div class="r-row"><span>Pagado a:</span><span class="r-val">${escapeHtml(cfg.pagado_a)}</span></div>
            </div>
            <div class="receipt-main">
              <div class="r-title">${escapeHtml(cfg.entidad_l1)}<br>${escapeHtml(cfg.entidad_l2)}</div>
              <div class="r-nit">${escapeHtml(cfg.nit)}</div>
              <div class="r-row"><span>Número de Recibo</span><span class="r-val">${num}</span></div>
              <div class="r-row"><span>Fecha:</span><span class="r-val"></span></div>
              <div class="r-row"><span>Usuario</span><span class="r-val">${escapeHtml(item.nombre)}</span></div>
              <div class="r-row"><span>Valor:</span><span class="r-val">${escapeHtml(valorCombinado)}</span></div>
              <div class="r-row"><span>Concepto:</span><span class="r-val">${escapeHtml(concepto)}</span></div>
              <div class="r-row"><span>Pagado a:</span><span class="r-val">${escapeHtml(cfg.pagado_a)}</span></div>
            </div>
          </div>
        `;
      })
      .join('');

    const nombresMeses = mesesHoja.map((m) => MESES[m]).join(', ');
    return `
      <div class="preview-page">
        <div class="preview-page-title">Hoja ${idxHoja + 1} de 3 — ${escapeHtml(item.nombre)} (${nombresMeses} ${item.anio})</div>
        ${recibosHtml}
      </div>
    `;
  }).join('');
}

// ============================================================================
// 11. EXPORTAR EXCEL 1: RECIBOS (4 EXACTOS POR HOJA + FUENTES GRANDES)
// ============================================================================
async function descargarWorkbook(workbook, nombreArchivo) {
  const buffer = await workbook.xlsx.writeBuffer();
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `${nombreArchivo}.xlsx`;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
  showToast(`Descargado: ${nombreArchivo}.xlsx`, 'success');
}

async function exportarExcelRecibos(asignaciones, nombreArchivo) {
  if (!asignaciones || asignaciones.length === 0) {
    showToast('No hay recibos para exportar.', 'error');
    return;
  }

  const cfg = state.config;
  const esA4 = dom.selectPapel.value === 'a4';
  const rowHeights = esA4 ? EXCEL_LAYOUT.rowHeightsA4 : EXCEL_LAYOUT.rowHeightsCarta;
  const fontName = 'Times New Roman';
  const black = { argb: 'FF000000' };
  const thinBottom = { bottom: { style: 'thin', color: black } };
  const dottedRight = { right: { style: 'dotted', color: black } };
  const dottedBottom = { bottom: { style: 'dotted', color: black } };
  const valorCombinado = `${cfg.valor_texto} - ${cfg.valor_numero}`;

  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'Corporación Agualeón';
  workbook.created = new Date();

  const ws = workbook.addWorksheet('Hoja 1', {
    views: [{ showGridLines: false }],
    pageSetup: {
      paperSize: esA4 ? 9 : 1,
      orientation: 'portrait',
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
      horizontalCentered: true,
      verticalCentered: false,
      margins: { left: 0.2, right: 0.2, top: 0.2, bottom: 0.2, header: 0, footer: 0 },
    },
  });

  EXCEL_LAYOUT.colWidths.forEach((width, i) => {
    ws.getColumn(i + 1).width = width;
  });

  const recibos = [];
  for (const item of asignaciones) {
    for (const mesesHoja of ORDEN_HOJAS) {
      for (const mesIdx of mesesHoja) {
        recibos.push({
          usuario: item.nombre,
          numero: padNumber(item.numero_inicio + mesIdx),
          concepto: `Mes de ${MESES[mesIdx]} de ${item.anio}`,
        });
      }
    }
  }

  let currentRow = 1;

  recibos.forEach((rec, index) => {
    const baseRow = currentRow;

    for (let i = 0; i < 12; i++) {
      const r = baseRow + i;
      ws.getRow(r).height = rowHeights[i];
      ws.getCell(r, 3).border = { ...dottedRight };
    }

   // Encabezado izquierdo (A:C)
    ws.mergeCells(baseRow + 1, 1, baseRow + 1, 3);
    const lTit1 = ws.getCell(baseRow + 1, 1);
    lTit1.value = cfg.entidad_l1;
    lTit1.font = { name: fontName, size: 10, bold: true, color: black };
    lTit1.alignment = { horizontal: 'center', vertical: 'middle', shrinkToFit: true };
    lTit1.border = { ...dottedRight };

    ws.mergeCells(baseRow + 2, 1, baseRow + 2, 3);
    const lTit2 = ws.getCell(baseRow + 2, 1);
    lTit2.value = cfg.entidad_l2;
    lTit2.font = { name: fontName, size: 10, bold: true, color: black };
    lTit2.alignment = { horizontal: 'center', vertical: 'middle', shrinkToFit: true };
    lTit2.border = { ...dottedRight };

    ws.mergeCells(baseRow + 3, 1, baseRow + 3, 3);
    const lNit = ws.getCell(baseRow + 3, 1);
    lNit.value = cfg.nit;
    lNit.font = { name: fontName, size: 10, color: black };
    lNit.alignment = { horizontal: 'center', vertical: 'middle', shrinkToFit: true };
    lNit.border = { ...dottedRight };

    // Campos izquierdo (A y B)
    const setLeft = (offset, label, value) => {
      const r = baseRow + offset;
      const lbl = ws.getCell(r, 1);
      lbl.value = label;
      lbl.font = { name: fontName, size: 11.5, color: black };
      lbl.alignment = { horizontal: 'left', vertical: 'bottom', shrinkToFit: true };

      const val = ws.getCell(r, 2);
      val.value = value;
      val.font = { name: fontName, size: 11.5, color: black };
      val.alignment = { horizontal: 'left', vertical: 'bottom', shrinkToFit: true };
      val.border = { ...thinBottom };
    };

    setLeft(4, 'Número de Recibo', rec.numero);
    setLeft(5, 'Fecha:', '');
    setLeft(6, 'Usuario', rec.usuario);

    ws.mergeCells(baseRow + 7, 1, baseRow + 8, 1);
    const lValorLbl = ws.getCell(baseRow + 7, 1);
    lValorLbl.value = 'Valor:';
    lValorLbl.font = { name: fontName, size: 11.5, color: black };
    lValorLbl.alignment = { horizontal: 'left', vertical: 'middle' };

    const lVal1 = ws.getCell(baseRow + 7, 2);
    lVal1.value = cfg.valor_texto;
    lVal1.font = { name: fontName, size: 11.5, color: black };
    lVal1.alignment = { horizontal: 'left', vertical: 'bottom', shrinkToFit: true };
    lVal1.border = { ...thinBottom };

    const lVal2 = ws.getCell(baseRow + 8, 2);
    lVal2.value = cfg.valor_numero;
    lVal2.font = { name: fontName, size: 11.5, color: black };
    lVal2.alignment = { horizontal: 'left', vertical: 'bottom', shrinkToFit: true };
    lVal2.border = { ...thinBottom };

    setLeft(9, 'Concepto:', rec.concepto);
    setLeft(10, 'Pagado a:', cfg.pagado_a);

    // Encabezado derecho (D:F)
    ws.mergeCells(baseRow + 1, 4, baseRow + 1, 6);
    const rTit1 = ws.getCell(baseRow + 1, 4);
    rTit1.value = cfg.entidad_l1;
    rTit1.font = { name: fontName, size: 12.5, bold: true, color: black };
    rTit1.alignment = { horizontal: 'center', vertical: 'middle', shrinkToFit: true };

    ws.mergeCells(baseRow + 2, 4, baseRow + 2, 6);
    const rTit2 = ws.getCell(baseRow + 2, 4);
    rTit2.value = cfg.entidad_l2;
    rTit2.font = { name: fontName, size: 12.5, bold: true, color: black };
    rTit2.alignment = { horizontal: 'center', vertical: 'middle', shrinkToFit: true };

    ws.mergeCells(baseRow + 3, 4, baseRow + 3, 6);
    const rNit = ws.getCell(baseRow + 3, 4);
    rNit.value = cfg.nit;
    rNit.font = { name: fontName, size: 11.5, color: black };
    rNit.alignment = { horizontal: 'center', vertical: 'middle', shrinkToFit: true };

    // Campos derecho (E y F)
    const setRight = (offset, label, value) => {
      const r = baseRow + offset;
      const lbl = ws.getCell(r, 5);
      lbl.value = label;
      lbl.font = { name: fontName, size: 13, color: black };
      lbl.alignment = { horizontal: 'left', vertical: 'bottom', shrinkToFit: true };

      const val = ws.getCell(r, 6);
      val.value = value;
      val.font = { name: fontName, size: 13, color: black };
      val.alignment = { horizontal: 'left', vertical: 'bottom', shrinkToFit: true };
      val.border = { ...thinBottom };
    };

    setRight(4, 'Número de Recibo', rec.numero);
    setRight(5, 'Fecha:', '');
    setRight(6, 'Usuario', rec.usuario);

    ws.mergeCells(baseRow + 7, 5, baseRow + 8, 5);
    const rValorLbl = ws.getCell(baseRow + 7, 5);
    rValorLbl.value = 'Valor:';
    rValorLbl.font = { name: fontName, size: 13, color: black };
    rValorLbl.alignment = { horizontal: 'left', vertical: 'bottom' };

    ws.mergeCells(baseRow + 7, 6, baseRow + 8, 6);
    const rValorVal = ws.getCell(baseRow + 7, 6);
    rValorVal.value = valorCombinado;
    rValorVal.font = { name: fontName, size: 13, color: black };
    rValorVal.alignment = { horizontal: 'left', vertical: 'bottom', shrinkToFit: true };
    ws.getCell(baseRow + 8, 6).border = { ...thinBottom };

    setRight(9, 'Concepto:', rec.concepto);
    setRight(10, 'Pagado a:', cfg.pagado_a);

    // Corte horizontal inferior
    const cutRow = baseRow + 11;
    for (let col = 1; col <= 6; col++) {
      ws.getCell(cutRow, col).border =
        col === 3 ? { ...dottedRight, ...dottedBottom } : { ...dottedBottom };
    }

    // Salto de página exacto cada 4 recibos
    if ((index + 1) % 4 === 0 && index < recibos.length - 1) {
      ws.getRow(cutRow).addPageBreak();
    }

    currentRow += 12;
  });

  ws.pageSetup.printArea = `A1:F${currentRow - 1}`;
  await descargarWorkbook(workbook, nombreArchivo);
}

// ============================================================================
// 12. EXPORTAR EXCEL 2: PLANILLA REGISTRO CONTABLE (HORIZONTAL, 1 HOJA)
// ============================================================================
async function exportarExcelContable(conMarcas, anioObjetivo = null) {
  const anio = anioObjetivo || state.contableAnio;
  const lista = obtenerParticipantesContable(anio);
  if (lista.length === 0) {
    showToast('No hay participantes para la planilla.', 'error');
    return;
  }

  const marcasAnio = new Set(
    state.contableHistorial
      .filter((c) => c.anio === anio && c.entregado)
      .map((c) => `${c.participante_id}-${c.mes}`)
  );

  const fontName = 'Times New Roman';
  const black = { argb: 'FF000000' };
  const allThin = {
    top: { style: 'thin', color: black },
    bottom: { style: 'thin', color: black },
    left: { style: 'thin', color: black },
    right: { style: 'thin', color: black },
  };

  const workbook = new ExcelJS.Workbook();
  const ws = workbook.addWorksheet(`Registro ${anio}`, {
    views: [{ showGridLines: false }],
    pageSetup: {
      paperSize: dom.selectPapel.value === 'a4' ? 9 : 1,
      orientation: 'landscape',
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 1,
      horizontalCentered: true,
      verticalCentered: true,
      margins: { left: 0.25, right: 0.25, top: 0.25, bottom: 0.25, header: 0, footer: 0 },
    },
  });

  const widths = [5, 28, 7.5, 7.5, 7.5, 7.5, 7.5, 7.5, 7.5, 7.5, 7.5, 7.5, 7.5, 7.5];
  widths.forEach((w, i) => (ws.getColumn(i + 1).width = w));

  // Título superior
  ws.mergeCells(1, 1, 1, 14);
  ws.getRow(1).height = 36;
  const titleCell = ws.getCell(1, 1);
  titleCell.value = `REGISTRO CONTABLE DE AGUALEON ${anio}`;
  titleCell.font = { name: fontName, size: 22, bold: true, color: black };
  titleCell.alignment = { horizontal: 'center', vertical: 'middle' };
  for (let c = 1; c <= 14; c++) ws.getCell(1, c).border = allThin;

  // Encabezado de columnas
  ws.getRow(2).height = 24;
  ws.mergeCells(2, 1, 2, 2);
  const hdrName = ws.getCell(2, 1);
  hdrName.value = 'Nombre';
  hdrName.font = { name: fontName, size: 13, bold: true, color: black };
  hdrName.alignment = { horizontal: 'center', vertical: 'middle' };
  ws.getCell(2, 1).border = allThin;
  ws.getCell(2, 2).border = allThin;

  MESES.forEach((mes, i) => {
    const cell = ws.getCell(2, 3 + i);
    cell.value = mes;
    cell.font = { name: fontName, size: 12, bold: true, color: black };
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.border = allThin;
  });

  // Filas de participantes
  const totalesMes = new Array(12).fill(0);
  lista.forEach((p, idx) => {
    const r = 3 + idx;
    ws.getRow(r).height = 20;

    const cNum = ws.getCell(r, 1);
    cNum.value = idx + 1;
    cNum.font = { name: fontName, size: 11.5, color: black };
    cNum.alignment = { horizontal: 'center', vertical: 'middle' };
    cNum.border = allThin;

    const cNom = ws.getCell(r, 2);
    cNom.value = p.nombre;
    cNom.font = { name: fontName, size: 12, color: black };
    cNom.alignment = { horizontal: 'left', vertical: 'middle' };
    cNom.border = allThin;

    for (let m = 0; m < 12; m++) {
      const cMes = ws.getCell(r, 3 + m);
      const marcado = conMarcas && marcasAnio.has(`${p.id}-${m + 1}`);
      if (marcado) totalesMes[m]++;
      cMes.value = marcado ? '✓' : '';
      cMes.font = { name: fontName, size: 12, bold: true, color: black };
      cMes.alignment = { horizontal: 'center', vertical: 'middle' };
      cMes.border = allThin;
    }
  });

  // Fila final: Todos
  const lastRow = 3 + lista.length;
  ws.getRow(lastRow).height = 22;
  ws.mergeCells(lastRow, 1, lastRow, 2);
  const cTodos = ws.getCell(lastRow, 1);
  cTodos.value = 'Todos';
  cTodos.font = { name: fontName, size: 12, bold: true, color: black };
  cTodos.alignment = { horizontal: 'center', vertical: 'middle' };
  ws.getCell(lastRow, 1).border = allThin;
  ws.getCell(lastRow, 2).border = allThin;

  for (let m = 0; m < 12; m++) {
    const cell = ws.getCell(lastRow, 3 + m);
    cell.value = conMarcas ? totalesMes[m] : '';
    cell.font = { name: fontName, size: 11.5, bold: true, color: black };
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.border = allThin;
  }

  ws.pageSetup.printArea = `A1:N${lastRow}`;
  const sufijo = conMarcas ? 'Con_Marcas' : 'En_Blanco';
  await descargarWorkbook(workbook, `Registro_Contable_Agualeon_${anio}_${sufijo}`);
}

// Funciones globales para botones en tablas
window.exportarIndividualPorId = async function (participanteId) {
  const item = state.asignacionesAnioActual.find((i) => i.participante_id === participanteId);
  if (!item) return;
  const nombre = `Recibos_${sanitizeFileName(item.nombre)}_${item.anio}_${padNumber(item.numero_inicio)}-${padNumber(item.numero_fin)}`;
  await exportarExcelRecibos([item], nombre);
};

window.exportarDesdeHistorial = async function (historialId) {
  const item = state.historialCompleto.find((h) => h.id === historialId);
  if (!item) return;
  const nombre = `Recibos_${sanitizeFileName(item.nombre)}_${item.anio}_${padNumber(item.numero_inicio)}-${padNumber(item.numero_fin)}`;
  await exportarExcelRecibos([item], nombre);
};

// ============================================================================
// 13. EVENTOS E INICIALIZACIÓN
// ============================================================================
dom.inputAnio.addEventListener('change', recalcularAnioSeleccionado);
dom.selectPreviewPersona.addEventListener('change', renderVistaPrevia);
dom.inputBuscarParticipante.addEventListener('input', renderTablaParticipantes);
dom.chkMostrarInactivos.addEventListener('change', renderTablaParticipantes);
dom.filtroAnioListado.addEventListener('change', renderTablaHistorial);
dom.btnRecargarListado.addEventListener('click', cargarTodoDesdeSupabase);
dom.btnGuardarConfig.addEventListener('click', guardarConfiguracion);

dom.inputAnioContable.addEventListener('change', () => {
  const anio = parseInt(dom.inputAnioContable.value, 10) || 2026;
  sincronizarMapaContable(anio);
});

dom.btnExcelContableBlanco.addEventListener('click', () => exportarExcelContable(false));
dom.btnExcelContableMarcas.addEventListener('click', () => exportarExcelContable(true));

dom.formAgregarParticipante.addEventListener('submit', async (e) => {
  e.preventDefault();
  await agregarParticipante(dom.inputNuevoNombre.value);
});

dom.btnSoloGuardar.addEventListener('click', async () => {
  await guardarAsignacionesAnioActual();
});

dom.btnSoloExportar.addEventListener('click', async () => {
  const anio = dom.inputAnio.value;
  if (state.asignacionesAnioActual.length === 0) return;
  const minNum = padNumber(Math.min(...state.asignacionesAnioActual.map((r) => r.numero_inicio)));
  const maxNum = padNumber(Math.max(...state.asignacionesAnioActual.map((r) => r.numero_fin)));
  await exportarExcelRecibos(state.asignacionesAnioActual, `Recibos_Agualeon_${anio}_${minNum}-${maxNum}`);
});

dom.btnGuardarYExportar.addEventListener('click', async () => {
  const ok = await guardarAsignacionesAnioActual();
  if (!ok) return;
  const anio = dom.inputAnio.value;
  const minNum = padNumber(Math.min(...state.asignacionesAnioActual.map((r) => r.numero_inicio)));
  const maxNum = padNumber(Math.max(...state.asignacionesAnioActual.map((r) => r.numero_fin)));
  await exportarExcelRecibos(state.asignacionesAnioActual, `Recibos_Agualeon_${anio}_${minNum}-${maxNum}`);
});

dom.btnExportarPreview.addEventListener('click', () => {
  const idSel = Number(dom.selectPreviewPersona.value);
  if (idSel) window.exportarIndividualPorId(idSel);
});

dom.btnExportarAnioListado.addEventListener('click', async () => {
  const filtro = dom.filtroAnioListado.value;
  if (filtro === 'ALL') {
    showToast('Selecciona un año específico en el filtro para exportar.', 'error');
    return;
  }
  const listaAnio = state.historialCompleto
    .filter((h) => String(h.anio) === String(filtro))
    .sort((a, b) => a.numero_inicio - b.numero_inicio);

  if (listaAnio.length === 0) {
    showToast(`El año ${filtro} aún no tiene recibos guardados.`, 'error');
    return;
  }
  const minNum = padNumber(listaAnio[0].numero_inicio);
  const maxNum = padNumber(listaAnio[listaAnio.length - 1].numero_fin);
  await exportarExcelRecibos(listaAnio, `Recibos_Agualeon_${filtro}_${minNum}-${maxNum}`);
});

dom.btnExportarContableHistorial?.addEventListener('click', async () => {
  const filtro = dom.filtroAnioListado.value;
  if (filtro === 'ALL') {
    showToast('Selecciona un año específico en el filtro para descargar su planilla contable.', 'error');
    return;
  }
  await exportarExcelContable(true, Number(filtro));
});

// Arranque
try {
  db = window.supabase.createClient(SUPABASE_URL, SUPABASE_ANON_KEY);
  cargarTodoDesdeSupabase();
} catch (err) {
  console.error(err);
  dom.dbStatus.textContent = 'Error al iniciar';
  dom.dbStatus.className = 'status-pill status-error';
}