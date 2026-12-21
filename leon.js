// ============================================================================
// 1. CREDENCIALES DE SUPABASE (Pega las tuyas desde Project Settings -> API)
// ============================================================================
const SUPABASE_URL = 'https://kadvedtfwiguzrbqmfdn.supabase.co';
const SUPABASE_ANON_KEY = 'sb_publishable_YUXJM3EaCWDRVrVRXMdadQ_h8ef_aJO';

// ============================================================================
// 2. CALIBRACIÓN DEL EXCEL (4 recibos exactos = 1 hoja)
// ============================================================================
const EXCEL_LAYOUT = {
  // 6 columnas: A(Etiq izq), B(Val izq), C(Corte izq), D(Corte der), E(Etiq der), F(Val der)
  // Suma total = 102.5 -> ocupa todo el ancho de la hoja sin partirse
  colWidths: [16.5, 21.5, 2.0, 2.5, 18.5, 41.5],

  // 12 filas por recibo (48 filas = 1 hoja de 4 recibos)
  // Carta: 184 pt x 4 = 736 pt (cabe en 756 pt útiles de Carta con margen 0.2")
  rowHeightsCarta: [6, 15, 15, 14, 18, 18, 18, 17, 17, 18, 18, 10],

  // A4: 196 pt x 4 = 784 pt (cabe en 806 pt útiles de A4 con margen 0.2")
  rowHeightsA4: [7, 16, 16, 15, 19, 19, 19, 18, 18, 19, 19, 11],
};

// Orden intercalado por hoja para facilitar el corte en bloque
const MESES = ['Ene', 'Feb', 'Mar', 'Abr', 'May', 'Jun', 'Jul', 'Ago', 'Sep', 'Oct', 'Nov', 'Dic'];
const ORDEN_HOJAS = [
  [0, 3, 6, 9],   // Hoja 1: Ene, Abr, Jul, Oct
  [1, 4, 7, 10],  // Hoja 2: Feb, May, Ago, Nov
  [2, 5, 8, 11],  // Hoja 3: Mar, Jun, Sep, Dic
];

// ============================================================================
// 3. ESTADO GLOBAL Y REFERENCIAS DEL DOM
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
  participantes: [],          // Todos los participantes activos (orden A-Z)
  historialCompleto: [],      // Todos los registros de asignaciones_anuales
  asignacionesAnioActual: [], // Plan calculado o cargado para el año seleccionado
  anioActualGuardado: false,
};

const dom = {
  dbStatus: document.getElementById('dbStatus'),
  configAlert: document.getElementById('configAlert'),
  yearStateBadge: document.getElementById('yearStateBadge'),
  inputAnio: document.getElementById('inputAnio'),
  selectPapel: document.getElementById('selectPapel'),
  statParticipantes: document.getElementById('statParticipantes'),
  statRango: document.getElementById('statRango'),
  statHojas: document.getElementById('statHojas'),
  btnGuardarYExportar: document.getElementById('btnGuardarYExportar'),
  btnSoloGuardar: document.getElementById('btnSoloGuardar'),
  btnSoloExportar: document.getElementById('btnSoloExportar'),

  cfgEntidad1: document.getElementById('cfgEntidad1'),
  cfgEntidad2: document.getElementById('cfgEntidad2'),
  cfgNit: document.getElementById('cfgNit'),
  cfgDigitos: document.getElementById('cfgDigitos'),
  cfgValorTexto: document.getElementById('cfgValorTexto'),
  cfgValorNumero: document.getElementById('cfgValorNumero'),
  cfgPagadoA: document.getElementById('cfgPagadoA'),
  btnGuardarConfig: document.getElementById('btnGuardarConfig'),

  countParticipantes: document.getElementById('countParticipantes'),
  formAgregarParticipante: document.getElementById('formAgregarParticipante'),
  inputNuevoNombre: document.getElementById('inputNuevoNombre'),
  inputBuscarParticipante: document.getElementById('inputBuscarParticipante'),
  thAnioActual: document.getElementById('thAnioActual'),
  tbodyParticipantes: document.getElementById('tbodyParticipantes'),

  filtroAnioListado: document.getElementById('filtroAnioListado'),
  btnRecargarListado: document.getElementById('btnRecargarListado'),
  tbodyHistorial: document.getElementById('tbodyHistorial'),

  selectPreviewPersona: document.getElementById('selectPreviewPersona'),
  btnExportarPreview: document.getElementById('btnExportarPreview'),
  previewContainer: document.getElementById('previewContainer'),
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

let toastTimer = null;
function showToast(msg, type = 'info') {
  dom.toast.textContent = msg;
  dom.toast.className = `toast ${type}`;
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => {
    dom.toast.classList.add('hidden');
  }, 3500);
}

// ============================================================================
// 5. CONEXIÓN Y CARGA DESDE SUPABASE
// ============================================================================
function initSupabase() {
  if (
    !SUPABASE_URL ||
    SUPABASE_URL.includes('TU-PROYECTO') ||
    !SUPABASE_ANON_KEY ||
    SUPABASE_ANON_KEY.includes('TU-ANON-KEY')
  ) {
    dom.dbStatus.textContent = 'Sin credenciales';
    dom.dbStatus.className = 'badge badge-error';
    dom.configAlert.classList.remove('hidden');
    return false;
  }

  db = window.supabase.createClient(SUPABASE_URL, SUPABASE_ANON_KEY);
  return true;
}

async function cargarTodoDesdeSupabase() {
  if (!db) return;

  try {
    dom.dbStatus.textContent = 'Cargando...';
    dom.dbStatus.className = 'badge badge-warn';

    const [resConfig, resPart, resHist] = await Promise.all([
      db.from('configuracion').select('*').eq('id', 1).maybeSingle(),
      db.from('participantes').select('*').eq('activo', true).order('nombre', { ascending: true }),
      db
        .from('participantes')
        .select('*')
        .eq('activo', true)
        .order('orden', { ascending: true, nullsFirst: false })
        .order('id', { ascending: true }),
    ]);

    if (resConfig.error) throw resConfig.error;
    if (resPart.error) throw resPart.error;
    if (resHist.error) throw resHist.error;

    if (resConfig.data) {
      state.config = { ...state.config, ...resConfig.data };
    }

    // Respetar el orden numérico definido en Supabase (1 al 24)
    state.participantes = (resPart.data || []).sort(
      (a, b) => (a.orden ?? 9999) - (b.orden ?? 9999) || a.id - b.id
    );

    dom.dbStatus.textContent = 'Supabase conectado';
    dom.dbStatus.className = 'badge badge-ok';

    rellenarFormularioConfig();
    recalcularAnioSeleccionado();
    renderFiltroAnios();
    renderTablaHistorial();
  } catch (err) {
    console.error(err);
    dom.dbStatus.textContent = 'Error de conexión';
    dom.dbStatus.className = 'badge badge-error';
    showToast(`Error Supabase: ${err.message}`, 'error');
  }
}

// ============================================================================
// 6. CÁLCULO DE NUMERACIÓN POR AÑO
// ============================================================================
function recalcularAnioSeleccionado() {
  const anio = parseInt(dom.inputAnio.value, 10) || 2027;
  dom.thAnioActual.textContent = anio;

  const guardadosAnio = state.historialCompleto.filter((h) => h.anio === anio);
  const mapaGuardados = new Map(guardadosAnio.map((h) => [h.participante_id, h]));

  const participantes = state.participantes;
  const cantidad = participantes.length;

  // Determinar número inicial si el año aún no está guardado
  let siguienteLibre = 1;
  if (guardadosAnio.length > 0) {
    siguienteLibre = Math.max(...guardadosAnio.map((g) => g.numero_fin)) + 1;
  } else if (anio === state.config.anio_base) {
    siguienteLibre = 1;
  } else {
    // Si existe el año anterior guardado en Supabase, continuar justo en el siguiente número
    const anioAnterior = state.historialCompleto.filter((h) => h.anio === anio - 1);
    if (anioAnterior.length > 0) {
      siguienteLibre = Math.max(...anioAnterior.map((g) => g.numero_fin)) + 1;
    } else {
      // Fórmula directa: (anio - 2026) * (12 * cantidad) + 1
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
  state.anioActualGuardado = todosGuardados;

  // Actualizar resumen visual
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
    dom.yearStateBadge.className = 'badge badge-ok';
  } else if (guardadosAnio.length > 0) {
    dom.yearStateBadge.textContent = `Año ${anio} parcial`;
    dom.yearStateBadge.className = 'badge badge-warn';
  } else {
    dom.yearStateBadge.textContent = `Año ${anio} pendiente`;
    dom.yearStateBadge.className = 'badge badge-neutral';
  }

  renderTablaParticipantes();
  renderSelectorPreview();
  renderVistaPrevia();
}

// ============================================================================
// 7. ACCIONES CRUD CON SUPABASE
// ============================================================================
async function guardarAsignacionesAnioActual() {
  if (!db) {
    showToast('Configura Supabase en leon.js primero.', 'error');
    return false;
  }

  if (state.asignacionesAnioActual.length === 0) {
    showToast('No hay participantes activos para guardar.', 'error');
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
    console.error(error);
    showToast(`Error al guardar: ${error.message}`, 'error');
    return false;
  }

  showToast(`Asignaciones del año ${dom.inputAnio.value} guardadas en Supabase.`, 'success');
  await cargarTodoDesdeSupabase();
  return true;
}

async function agregarParticipante(nombre) {
  if (!db) return;
  const limpio = nombre.trim();
  if (!limpio) return;

  const { error } = await db
    .from('participantes')
    .upsert({ nombre: limpio, activo: true }, { onConflict: 'nombre' });

  if (error) {
    showToast(`No se pudo agregar: ${error.message}`, 'error');
    return;
  }

  dom.inputNuevoNombre.value = '';
  showToast(`Participante "${limpio}" agregado.`, 'success');
  await cargarTodoDesdeSupabase();
}

async function desactivarParticipante(id, nombre) {
  if (!db) return;
  if (!confirm(`¿Desactivar a "${nombre}" de futuros años? Su historial guardado se conservará.`)) {
    return;
  }

  const { error } = await db
    .from('participantes')
    .update({ activo: false })
    .eq('id', id);

  if (error) {
    showToast(`Error al desactivar: ${error.message}`, 'error');
    return;
  }

  showToast(`"${nombre}" desactivado.`, 'success');
  await cargarTodoDesdeSupabase();
}

async function guardarConfiguracion() {
  if (!db) return;

  const nuevaConfig = {
    id: 1,
    entidad_l1: dom.cfgEntidad1.value.trim() || state.config.entidad_l1,
    entidad_l2: dom.cfgEntidad2.value.trim() || state.config.entidad_l2,
    nit: dom.cfgNit.value.trim() || state.config.nit,
    valor_texto: dom.cfgValorTexto.value.trim() || state.config.valor_texto,
    valor_numero: dom.cfgValorNumero.value.trim() || state.config.valor_numero,
    pagado_a: dom.cfgPagadoA.value.trim() || state.config.pagado_a,
    digitos: Math.max(3, Math.min(8, parseInt(dom.cfgDigitos.value, 10) || 5)),
  };

  const { error } = await db.from('configuracion').upsert(nuevaConfig);
  if (error) {
    showToast(`Error al guardar configuración: ${error.message}`, 'error');
    return;
  }

  state.config = { ...state.config, ...nuevaConfig };
  showToast('Configuración guardada en Supabase.', 'success');
  recalcularAnioSeleccionado();
  renderTablaHistorial();
}

// ============================================================================
// 8. RENDERIZADO DE LA INTERFAZ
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
  const filas = state.asignacionesAnioActual.filter((item) =>
    item.nombre.toLowerCase().includes(filtro)
  );

  if (filas.length === 0) {
    dom.tbodyParticipantes.innerHTML =
      '<tr><td colspan="4" style="text-align:center;color:#64748b;">Sin resultados</td></tr>';
    return;
  }

  dom.tbodyParticipantes.innerHTML = filas
    .map((item, idx) => {
      const rango = `${padNumber(item.numero_inicio)}–${padNumber(item.numero_fin)}`;
      return `
        <tr>
          <td>${idx + 1}</td>
          <td><strong>${escapeHtml(item.nombre)}</strong></td>
          <td class="mono">${rango}</td>
          <td class="text-right">
            <button class="btn btn-outline btn-sm" onclick="exportarIndividualPorId(${item.participante_id})">Excel</button>
            <button class="btn btn-danger-ghost" onclick="desactivarParticipante(${item.participante_id}, '${escapeHtml(item.nombre).replaceAll("'", "\\'")}')">Quitar</button>
          </td>
        </tr>
      `;
    })
    .join('');
}

function renderFiltroAnios() {
  const actual = dom.filtroAnioListado.value || 'ALL';
  const anios = [...new Set(state.historialCompleto.map((h) => h.anio))].sort((a, b) => b - a);

  dom.filtroAnioListado.innerHTML =
    '<option value="ALL">Todos los años</option>' +
    anios.map((a) => `<option value="${a}">Año ${a}</option>`).join('');

  if (anios.includes(Number(actual))) {
    dom.filtroAnioListado.value = actual;
  }
}

function renderTablaHistorial() {
  const filtro = dom.filtroAnioListado.value;
  const lista =
    filtro === 'ALL'
      ? state.historialCompleto
      : state.historialCompleto.filter((h) => String(h.anio) === String(filtro));

  if (lista.length === 0) {
    dom.tbodyHistorial.innerHTML =
      '<tr><td colspan="6" style="text-align:center;color:#64748b;">Todavía no hay asignaciones guardadas en Supabase.</td></tr>';
    return;
  }

  dom.tbodyHistorial.innerHTML = lista
    .map((item) => {
      const total = item.numero_fin - item.numero_inicio + 1;
      return `
        <tr>
          <td><strong>${item.anio}</strong></td>
          <td>${escapeHtml(item.nombre)}</td>
          <td class="mono">${padNumber(item.numero_inicio)}</td>
          <td class="mono">${padNumber(item.numero_fin)}</td>
          <td>${total}</td>
          <td class="text-right">
            <button class="btn btn-outline btn-sm" onclick="exportarDesdeHistorial(${item.id})">Excel</button>
          </td>
        </tr>
      `;
    })
    .join('');
}

function renderSelectorPreview() {
  const seleccionadoPrevio = dom.selectPreviewPersona.value;
  dom.selectPreviewPersona.innerHTML = state.asignacionesAnioActual
    .map((item) => `<option value="${item.participante_id}">${escapeHtml(item.nombre)}</option>`)
    .join('');

  if (
    seleccionadoPrevio &&
    state.asignacionesAnioActual.some((i) => String(i.participante_id) === String(seleccionadoPrevio))
  ) {
    dom.selectPreviewPersona.value = seleccionadoPrevio;
  }
}

function renderVistaPrevia() {
  const idSel = Number(dom.selectPreviewPersona.value);
  const item =
    state.asignacionesAnioActual.find((i) => i.participante_id === idSel) ||
    state.asignacionesAnioActual[0];

  if (!item) {
    dom.previewContainer.innerHTML = '<p style="color:#475569;">No hay datos para previsualizar.</p>';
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
// 9. EXPORTACIÓN A EXCEL (.xlsx) — 4 RECIBOS EXACTOS POR HOJA
// ============================================================================
async function exportarExcel(asignaciones, nombreArchivo) {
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
      paperSize: esA4 ? 9 : 1, // 1 = Carta, 9 = A4
      orientation: 'portrait',
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0, // 0 = automático vertical, respeta cada salto manual
      horizontalCentered: true,
      verticalCentered: false,
      margins: {
        left: 0.2,
        right: 0.2,
        top: 0.2,
        bottom: 0.2,
        header: 0,
        footer: 0,
      },
    },
  });

  // Anchos exactos de las 6 columnas (A..F)
  EXCEL_LAYOUT.colWidths.forEach((width, i) => {
    ws.getColumn(i + 1).width = width;
  });

  // Aplanar todos los recibos en orden de impresión: persona -> hoja 1,2,3 -> 4 meses
  const recibos = [];
  for (const item of asignaciones) {
    for (const mesesHoja of ORDEN_HOJAS) {
      for (const mesIdx of mesesHoja) {
        recibos.push({
          usuario: item.nombre,
          anio: item.anio,
          numero: padNumber(item.numero_inicio + mesIdx),
          concepto: `Mes de ${MESES[mesIdx]} de ${item.anio}`,
        });
      }
    }
  }

  let currentRow = 1;

  recibos.forEach((rec, index) => {
    const baseRow = currentRow;

    // 1. Alturas de las 12 filas y línea punteada vertical en Col C (col 3)
    for (let i = 0; i < 12; i++) {
      const r = baseRow + i;
      ws.getRow(r).height = rowHeights[i];
      ws.getCell(r, 3).border = { ...dottedRight };
    }

    // 2. ENCABEZADO TALONARIO IZQUIERDO (A:C)
    ws.mergeCells(baseRow + 1, 1, baseRow + 1, 3);
    const lTit1 = ws.getCell(baseRow + 1, 1);
    lTit1.value = cfg.entidad_l1;
    lTit1.font = { name: fontName, size: 10, bold: true, color: black };
    lTit1.alignment = { horizontal: 'center', vertical: 'middle', shrinkToFit: true };

    ws.mergeCells(baseRow + 2, 1, baseRow + 2, 3);
    const lTit2 = ws.getCell(baseRow + 2, 1);
    lTit2.value = cfg.entidad_l2;
    lTit2.font = { name: fontName, size: 10, bold: true, color: black };
    lTit2.alignment = { horizontal: 'center', vertical: 'middle', shrinkToFit: true };

    ws.mergeCells(baseRow + 3, 1, baseRow + 3, 3);
    const lNit = ws.getCell(baseRow + 3, 1);
    lNit.value = cfg.nit;
    lNit.font = { name: fontName, size: 10, color: black };
    lNit.alignment = { horizontal: 'center', vertical: 'middle', shrinkToFit: true };

    // 3. CAMPOS TALONARIO IZQUIERDO (A y B)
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

    // Valor izquierdo en dos líneas (filas +7 y +8)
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

    // 4. ENCABEZADO RECIBO PRINCIPAL DERECHO (D:F)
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

    // 5. CAMPOS RECIBO PRINCIPAL DERECHO (E y F)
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

    // Valor derecho combinado verticalmente (E+7:E+8 y F+7:F+8)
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
    // 4. ENCABEZADO RECIBO PRINCIPAL DERECHO (D:F)
    ws.mergeCells(baseRow + 1, 4, baseRow + 1, 6);
    const rTit1 = ws.getCell(baseRow + 1, 4);
    rTit1.value = cfg.entidad_l1;
    rTit1.font = { name: fontName, size: 11.5, bold: true, color: black };
    rTit1.alignment = { horizontal: 'center', vertical: 'middle', shrinkToFit: true };

    ws.mergeCells(baseRow + 2, 4, baseRow + 2, 6);
    const rTit2 = ws.getCell(baseRow + 2, 4);
    rTit2.value = cfg.entidad_l2;
    rTit2.font = { name: fontName, size: 11.5, bold: true, color: black };
    rTit2.alignment = { horizontal: 'center', vertical: 'middle', shrinkToFit: true };

    ws.mergeCells(baseRow + 3, 4, baseRow + 3, 6);
    const rNit = ws.getCell(baseRow + 3, 4);
    rNit.value = cfg.nit;
    rNit.font = { name: fontName, size: 10.5, color: black };
    rNit.alignment = { horizontal: 'center', vertical: 'middle', shrinkToFit: true };

    // 5. CAMPOS RECIBO PRINCIPAL DERECHO (E y F)
    const setRight = (offset, label, value) => {
      const r = baseRow + offset;
      const lbl = ws.getCell(r, 5);
      lbl.value = label;
      lbl.font = { name: fontName, size: 11, color: black };
      lbl.alignment = { horizontal: 'left', vertical: 'bottom' };

      const val = ws.getCell(r, 6);
      val.value = value;
      val.font = { name: fontName, size: 11, color: black };
      val.alignment = { horizontal: 'left', vertical: 'bottom', shrinkToFit: true };
      val.border = { ...thinBottom };
    };

    setRight(4, 'Número de Recibo', rec.numero);
    setRight(5, 'Fecha:', '');
    setRight(6, 'Usuario', rec.usuario);

    // Valor derecho combinado verticalmente (E+7:E+8 y F+7:F+8)
    ws.mergeCells(baseRow + 7, 5, baseRow + 8, 5);
    const rValorLbl = ws.getCell(baseRow + 7, 5);
    rValorLbl.value = 'Valor:';
    rValorLbl.font = { name: fontName, size: 11, color: black };
    rValorLbl.alignment = { horizontal: 'left', vertical: 'bottom' };

    ws.mergeCells(baseRow + 7, 6, baseRow + 8, 6);
    const rValorVal = ws.getCell(baseRow + 7, 6);
    rValorVal.value = valorCombinado;
    rValorVal.font = { name: fontName, size: 11, color: black };
    rValorVal.alignment = { horizontal: 'left', vertical: 'bottom', shrinkToFit: true };
    ws.getCell(baseRow + 8, 6).border = { ...thinBottom };

    setRight(9, 'Concepto:', rec.concepto);
    setRight(10, 'Pagado a:', cfg.pagado_a);

    // 6. LÍNEA HORIZONTAL PUNTEADA DE CORTE (Fila +11, cols A:F)
    const cutRow = baseRow + 11;
    for (let col = 1; col <= 6; col++) {
      ws.getCell(cutRow, col).border =
        col === 3 ? { ...dottedRight, ...dottedBottom } : { ...dottedBottom };
    }

    // 7. SALTO DE PÁGINA MANUAL EXACTO CADA 4 RECIBOS
    const esFinDeHoja = (index + 1) % 4 === 0;
    const esUltimoRecibo = index === recibos.length - 1;
    if (esFinDeHoja && !esUltimoRecibo) {
      ws.getRow(cutRow).addPageBreak();
    }

    currentRow += 12;
  });

  ws.pageSetup.printArea = `A1:F${currentRow - 1}`;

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

  showToast(`Excel descargado: ${nombreArchivo}.xlsx`, 'success');
}

// Funciones globales para botones dentro de tablas
window.exportarIndividualPorId = async function (participanteId) {
  const item = state.asignacionesAnioActual.find((i) => i.participante_id === participanteId);
  if (!item) return;
  const nombre = `Recibos_${sanitizeFileName(item.nombre)}_${item.anio}_${padNumber(item.numero_inicio)}-${padNumber(item.numero_fin)}`;
  await exportarExcel([item], nombre);
};

window.exportarDesdeHistorial = async function (historialId) {
  const item = state.historialCompleto.find((h) => h.id === historialId);
  if (!item) return;
  const nombre = `Recibos_${sanitizeFileName(item.nombre)}_${item.anio}_${padNumber(item.numero_inicio)}-${padNumber(item.numero_fin)}`;
  await exportarExcel([item], nombre);
};

window.desactivarParticipante = desactivarParticipante;

// ============================================================================
// 10. EVENTOS E INICIALIZACIÓN
// ============================================================================
dom.inputAnio.addEventListener('change', recalcularAnioSeleccionado);
dom.inputBuscarParticipante.addEventListener('input', renderTablaParticipantes);
dom.filtroAnioListado.addEventListener('change', renderTablaHistorial);
dom.selectPreviewPersona.addEventListener('change', renderVistaPrevia);
dom.btnRecargarListado.addEventListener('click', cargarTodoDesdeSupabase);
dom.btnGuardarConfig.addEventListener('click', guardarConfiguracion);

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
  await exportarExcel(state.asignacionesAnioActual, `Recibos_Agualeon_${anio}_${minNum}-${maxNum}`);
});

dom.btnGuardarYExportar.addEventListener('click', async () => {
  const ok = await guardarAsignacionesAnioActual();
  if (!ok) return;
  const anio = dom.inputAnio.value;
  const minNum = padNumber(Math.min(...state.asignacionesAnioActual.map((r) => r.numero_inicio)));
  const maxNum = padNumber(Math.max(...state.asignacionesAnioActual.map((r) => r.numero_fin)));
  await exportarExcel(state.asignacionesAnioActual, `Recibos_Agualeon_${anio}_${minNum}-${maxNum}`);
});

dom.btnExportarPreview.addEventListener('click', () => {
  const idSel = Number(dom.selectPreviewPersona.value);
  if (idSel) window.exportarIndividualPorId(idSel);
});

// Cambio de pestañas
document.querySelectorAll('.tab-btn').forEach((btn) => {
  btn.addEventListener('click', () => {
    document.querySelectorAll('.tab-btn').forEach((b) => b.classList.remove('active'));
    document.querySelectorAll('.tab-panel').forEach((p) => p.classList.remove('active'));
    btn.classList.add('active');
    document.getElementById(btn.dataset.tab).classList.add('active');
  });
});

// Arranque
if (initSupabase()) {
  cargarTodoDesdeSupabase();
}

document.getElementById('btnExportarAnioListado')?.addEventListener('click', async () => {
  const filtro = dom.filtroAnioListado.value;
  if (filtro === 'ALL') {
    showToast('Selecciona un año en el filtro para descargar su Excel completo.', 'error');
    return;
  }
  const listaAnio = state.historialCompleto
    .filter((h) => String(h.anio) === String(filtro))
    .sort((a, b) => a.numero_inicio - b.numero_inicio);

  if (listaAnio.length === 0) return;
  const minNum = padNumber(listaAnio[0].numero_inicio);
  const maxNum = padNumber(listaAnio[listaAnio.length - 1].numero_fin);
  await exportarExcel(listaAnio, `Recibos_Agualeon_${filtro}_${minNum}-${maxNum}`);
});