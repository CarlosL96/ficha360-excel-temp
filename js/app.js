/* ==========================================================================
   APP.JS — ORQUESTADOR PRINCIPAL (FASE 1: FRONTEND + MODO VISTA PREVIA)
   Detecta si corre en Excel (Office.onReady) o en navegador normal (mock).
   En Fase 2 se conectará js/excel-service.js para lectura y CRUD reales.
   ========================================================================== */

import {
  PAGE_SIZE,
  debounce,
  getProcessedRows,
  renderColumnsPopover,
  renderTableView
} from './ui-table.js';
import {
  openConfirmDeleteModal,
  openDetailModal,
  openFormModal,
  openSaveViewModal
} from './ui-form.js';
import {
  addTableRow,
  deleteTableRow,
  listTables,
  loadTableData,
  saveExecutiveView,
  updateTableRow
} from './excel-service.js';

const THEMES = ['intef', 'light', 'dark'];
const THEME_LABELS = { intef: 'INTEF', light: 'Claro', dark: 'Oscuro' };
const THEME_STORAGE_KEY = 'intef_ficha360_theme';

/* ==========================================================================
   DATOS DE DEMOSTRACIÓN (FIELES A 01_Plantilla_Prueba.xlsx)
   Permiten validar paginación (65 filas), cascada Categoria -> Producto,
   porcentajes, fechas, fórmulas protegidas y Ficha 360° en navegador.
   ========================================================================== */
function createMockWorkbook() {
  const cascadeMap = {
    Software: ['Licencia Office 365', 'Power BI Pro', 'Antivirus Corp', 'ERP Cloud', 'CRM Anual'],
    Hardware: ['Laptop Pro 14', 'Monitor 27 4K', 'Dock USB-C', 'Teclado Mecánico', 'Mouse Ergonómico'],
    Consultoria: ['Auditoría Excel', 'Automatización VBA/JS', 'Dashboard BI', 'Migración Cloud'],
    Capacitacion: ['Taller Office.js', 'Curso Power Query', 'Excel Financiero', 'IA para Finanzas']
  };
  const priceMap = {
    'Licencia Office 365': 2800, 'Power BI Pro': 3200, 'Antivirus Corp': 1450, 'ERP Cloud': 12500, 'CRM Anual': 8900,
    'Laptop Pro 14': 24500, 'Monitor 27 4K': 8900, 'Dock USB-C': 3400, 'Teclado Mecánico': 2100, 'Mouse Ergonómico': 1350,
    'Auditoría Excel': 15000, 'Automatización VBA/JS': 22000, 'Dashboard BI': 18500, 'Migración Cloud': 28000,
    'Taller Office.js': 6500, 'Curso Power Query': 5400, 'Excel Financiero': 4800, 'IA para Finanzas': 7200
  };
  const clients = [
    ['Grupo Alfa', 'compras@grupoalfa.mx'],
    ['Consultores Sur', 'proyectos@consultoressur.com'],
    ['Constructora Norte', 'adquisiciones@cnorte.mx'],
    ['Retail Pacífico', 'operaciones@retailpacifico.com'],
    ['TechSoluciones', 'finanzas@techsoluciones.com'],
    ['Logística Express', 'contacto@logexpress.mx']
  ];
  const categories = Object.keys(cascadeMap);
  const statuses = ['Pendiente', 'En Proceso', 'Entregado', 'Cancelado'];

  const pedidosRows = Array.from({ length: 200 }, (_, i) => {
    const id = `PED-${String(i + 1).padStart(4, '0')}`;
    const [client, email] = clients[i % clients.length];
    const cat = categories[i % categories.length];
    const prods = cascadeMap[cat];
    const prod = prods[i % prods.length];
    const qty = (i % 20) + 1;
    const price = priceMap[prod];
    const subtotal = qty * price;
    const totalIva = Math.round(subtotal * 1.16 * 100) / 100;
    const month = String((i % 11) + 1).padStart(2, '0');
    const day = String((i % 27) + 1).padStart(2, '0');
    const date = `2026-${month}-${day}`;
    const status = statuses[i % statuses.length];
    return {
      rowIndex: i,
      idValue: id,
      values: [id, date, client, email, cat, prod, qty, price, subtotal, totalIva, status]
    };
  });

  const crmCompanies = ['Energía Solar', 'Finanzas Ágiles', 'Apex Industrial', 'Servicios Nova', 'BioSalud MX', 'Logística Urbana', 'Manufactura Delta'];
  const crmContacts = ['Miguel Ángel', 'Sofía Herrera', 'Ana Torres', 'Carlos Méndez', 'Lucía Vega', 'Roberto Díaz'];
  const crmStages = ['Prospección', 'Calificado', 'Propuesta', 'Negociación', 'Ganado', 'Perdido'];
  const crmProbs = [0.2, 0.4, 0.6, 0.8, 1.0];

  const crmRows = Array.from({ length: 35 }, (_, i) => {
    const id = `CLI-${String(i + 1).padStart(3, '0')}`;
    const company = `${crmCompanies[i % crmCompanies.length]} ${i + 1}`;
    const contact = crmContacts[i % crmContacts.length];
    const email = `${contact.toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/\s+/g, '.')}@empresa${i + 1}.com`;
    const stage = crmStages[i % crmStages.length];
    const est = 15000 + ((i * 19500) % 145000);
    const prob = crmProbs[i % crmProbs.length];
    const weighted = Math.round(est * prob * 100) / 100;
    const month = String((i % 6) + 6).padStart(2, '0');
    const day = String((i % 27) + 1).padStart(2, '0');
    const followUp = `2026-${month}-${day}`;
    return { rowIndex: i, idValue: id, values: [id, company, contact, email, stage, est, prob, weighted, followUp] };
  });

  const invProducts = ['Switch 8 Puertos', 'Webcam HD', 'Router WiFi 6', 'SSD 1TB NVMe', 'Memoria RAM 16GB', 'Cable HDMI 2m', 'Diadema USB', 'UPS 1000VA'];
  const warehouses = ['Querétaro', 'Guadalajara', 'CDMX Norte', 'Monterrey'];

  const invRows = Array.from({ length: 40 }, (_, i) => {
    const sku = `SKU-${101 + i}`;
    const prod = `${invProducts[i % invProducts.length]} v${(i % 4) + 1}`;
    const wh = warehouses[i % warehouses.length];
    const stock = ((i * 13) % 58) + 2;
    const minStock = ((i * 5) % 13) + 8;
    const cost = 350 + ((i * 733) % 4100);
    const stockVal = stock * cost;
    const stateLabel = stock <= minStock ? 'Reordenar' : 'Óptimo';
    return { rowIndex: i, idValue: sku, values: [sku, prod, wh, stock, minStock, cost, stockVal, stateLabel] };
  });

  const projAreas = ['Finanzas', 'Operaciones', 'Comercial', 'TI & Datos', 'Recursos Humanos'];
  const projLeads = ['Elena Ruiz', 'Diego Morales', 'Valeria Castro', 'Fernando Ortiz', 'Patricia Luna'];
  const projStatuses = ['En Proceso', 'Pendiente', 'Completado', 'Crítico'];
  const projRows = Array.from({ length: 24 }, (_, i) => {
    const id = `PRJ-${String(i + 1).padStart(3, '0')}`;
    const area = projAreas[i % projAreas.length];
    const lead = projLeads[i % projLeads.length];
    const email = `${lead.toLowerCase().replace(/\s+/g, '.')}@inteficiente.com`;
    const budget = 45000 + ((i * 18000) % 210000);
    const progress = ((i % 5) + 1) * 0.2;
    const executed = Math.round(budget * progress * 100) / 100;
    const status = projStatuses[i % projStatuses.length];
    const due = `2026-${String((i % 10) + 2).padStart(2, '0')}-${String((i % 25) + 3).padStart(2, '0')}`;
    return { rowIndex: i, idValue: id, values: [id, `Iniciativa ${area} #${i + 1}`, area, lead, email, budget, progress, executed, due, status] };
  });

  const provCategories = ['Logística', 'Cloud & SaaS', 'Hardware', 'Consultoría', 'Mantenimiento'];
  const provStatuses = ['Activo', 'Pendiente', 'Rechazado'];
  const provRows = Array.from({ length: 18 }, (_, i) => {
    const id = `PRV-${String(i + 1).padStart(3, '0')}`;
    const cat = provCategories[i % provCategories.length];
    const name = `Proveedor ${cat} ${i + 1} S.A.`;
    const email = `facturacion@prov${i + 1}.mx`;
    const creditDays = [15, 30, 45, 60][i % 4];
    const annualSpend = 28000 + ((i * 23500) % 180000);
    const status = provStatuses[i % provStatuses.length];
    return { rowIndex: i, idValue: id, values: [id, name, cat, email, creditDays, annualSpend, status] };
  });

  return {
    Pedidos_Ventas: {
      name: 'Pedidos_Ventas',
      worksheetName: 'Pedidos_Ventas',
      columns: [
        { index: 0, name: 'ID_Pedido', isId: true, isFormula: false, type: 'text' },
        { index: 1, name: 'Fecha', isId: false, isFormula: false, type: 'date' },
        { index: 2, name: 'Cliente', isId: false, isFormula: false, type: 'text' },
        { index: 3, name: 'Email_Cliente', isId: false, isFormula: false, type: 'email' },
        { index: 4, name: 'Categoria', isId: false, isFormula: false, type: 'text', validation: { type: 'list', options: categories } },
        { index: 5, name: 'Producto', isId: false, isFormula: false, type: 'text', validation: { type: 'cascade', parentColumn: 'Categoria', map: cascadeMap } },
        { index: 6, name: 'Cantidad', isId: false, isFormula: false, type: 'number' },
        { index: 7, name: 'Precio_Unitario', isId: false, isFormula: false, type: 'currency' },
        { index: 8, name: 'Subtotal', isId: false, isFormula: true, type: 'currency' },
        { index: 9, name: 'Total_IVA', isId: false, isFormula: true, type: 'currency' },
        { index: 10, name: 'Estatus', isId: false, isFormula: false, type: 'text', validation: { type: 'list', options: statuses } }
      ],
      rows: pedidosRows
    },
    CRM_Clientes: {
      name: 'CRM_Clientes',
      worksheetName: 'CRM_Clientes',
      columns: [
        { index: 0, name: 'ID_Cliente', isId: true, isFormula: false, type: 'text' },
        { index: 1, name: 'Empresa', isId: false, isFormula: false, type: 'text' },
        { index: 2, name: 'Contacto_Principal', isId: false, isFormula: false, type: 'text' },
        { index: 3, name: 'Email', isId: false, isFormula: false, type: 'email' },
        { index: 4, name: 'Etapa_Comercial', isId: false, isFormula: false, type: 'text', validation: { type: 'list', options: ['Prospección', 'Calificado', 'Propuesta', 'Negociación', 'Ganado', 'Perdido'] } },
        { index: 5, name: 'Valor_Estimado', isId: false, isFormula: false, type: 'currency' },
        { index: 6, name: 'Probabilidad', isId: false, isFormula: false, type: 'percent' },
        { index: 7, name: 'Valor_Ponderado', isId: false, isFormula: true, type: 'currency' },
        { index: 8, name: 'Fecha_Seguimiento', isId: false, isFormula: false, type: 'date' }
      ],
      rows: crmRows
    },
    Inventario: {
      name: 'Inventario',
      worksheetName: 'Inventario',
      columns: [
        { index: 0, name: 'SKU', isId: true, isFormula: false, type: 'text' },
        { index: 1, name: 'Producto', isId: false, isFormula: false, type: 'text' },
        { index: 2, name: 'Almacen', isId: false, isFormula: false, type: 'text', validation: { type: 'list', options: ['Querétaro', 'Guadalajara', 'CDMX Norte', 'Monterrey'] } },
        { index: 3, name: 'Stock_Actual', isId: false, isFormula: false, type: 'number' },
        { index: 4, name: 'Stock_Minimo', isId: false, isFormula: false, type: 'number' },
        { index: 5, name: 'Costo_Unitario', isId: false, isFormula: false, type: 'currency' },
        { index: 6, name: 'Valor_Stock', isId: false, isFormula: true, type: 'currency' },
        { index: 7, name: 'Estado_Stock', isId: false, isFormula: true, type: 'text' }
      ],
      rows: invRows
    },
    Proyectos_TI: {
      name: 'Proyectos_TI',
      worksheetName: 'Proyectos_TI',
      columns: [
        { index: 0, name: 'ID_Proyecto', isId: true, isFormula: false, type: 'text' },
        { index: 1, name: 'Proyecto', isId: false, isFormula: false, type: 'text' },
        { index: 2, name: 'Area', isId: false, isFormula: false, type: 'text', validation: { type: 'list', options: projAreas } },
        { index: 3, name: 'Responsable', isId: false, isFormula: false, type: 'text' },
        { index: 4, name: 'Email_Lider', isId: false, isFormula: false, type: 'email' },
        { index: 5, name: 'Presupuesto', isId: false, isFormula: false, type: 'currency' },
        { index: 6, name: 'Avance', isId: false, isFormula: false, type: 'percent' },
        { index: 7, name: 'Monto_Ejecutado', isId: false, isFormula: true, type: 'currency' },
        { index: 8, name: 'Fecha_Entrega', isId: false, isFormula: false, type: 'date' },
        { index: 9, name: 'Estatus', isId: false, isFormula: false, type: 'text', validation: { type: 'list', options: projStatuses } }
      ],
      rows: projRows
    },
    Directorio_Proveedores: {
      name: 'Directorio_Proveedores',
      worksheetName: 'Directorio_Proveedores',
      columns: [
        { index: 0, name: 'ID_Proveedor', isId: true, isFormula: false, type: 'text' },
        { index: 1, name: 'Razon_Social', isId: false, isFormula: false, type: 'text' },
        { index: 2, name: 'Giro', isId: false, isFormula: false, type: 'text', validation: { type: 'list', options: provCategories } },
        { index: 3, name: 'Email_Facturacion', isId: false, isFormula: false, type: 'email' },
        { index: 4, name: 'Dias_Credito', isId: false, isFormula: false, type: 'number' },
        { index: 5, name: 'Compra_Anual', isId: false, isFormula: false, type: 'currency' },
        { index: 6, name: 'Estado', isId: false, isFormula: false, type: 'text', validation: { type: 'list', options: provStatuses } }
      ],
      rows: provRows
    }
  };
}

/* ==========================================================================
   ESTADO GLOBAL DE LA APLICACIÓN
   ========================================================================== */
const state = {
  isExcelHost: false,
  mockWorkbook: createMockWorkbook(),
  tableNames: [],
  activeTableName: null,
  activeTableData: null,
  visibleColIndices: new Set(),
  searchQuery: '',
  sortColIndex: null,
  sortDir: 'asc',
  visibleLimit: PAGE_SIZE
};

const dom = {
  themeToggleBtn: document.getElementById('themeToggleBtn'),
  themeLabel: document.getElementById('themeLabel'),
  refreshBtn: document.getElementById('refreshBtn'),
  previewBanner: document.getElementById('previewBanner'),
  tableSelector: document.getElementById('tableSelector'),
  newRecordBtn: document.getElementById('newRecordBtn'),
  globalSearchInput: document.getElementById('globalSearchInput'),
  clearSearchBtn: document.getElementById('clearSearchBtn'),
  recordCountLabel: document.getElementById('recordCountLabel'),
  activeTableBadge: document.getElementById('activeTableBadge'),
  saveViewBtn: document.getElementById('saveViewBtn'),
  columnsPopoverBtn: document.getElementById('columnsPopoverBtn'),
  columnsPopover: document.getElementById('columnsPopover'),
  columnsList: document.getElementById('columnsList'),
  resetColumnsBtn: document.getElementById('resetColumnsBtn'),
  tableHead: document.getElementById('tableHead'),
  tableBody: document.getElementById('tableBody'),
  emptyState: document.getElementById('emptyState'),
  emptyStateTitle: document.getElementById('emptyStateTitle'),
  emptyStateDesc: document.getElementById('emptyStateDesc'),
  paginationBar: document.getElementById('paginationBar'),
  loadMoreBtn: document.getElementById('loadMoreBtn'),
  modalRoot: document.getElementById('modalRoot'),
  toastContainer: document.getElementById('toastContainer')
};

/* ==========================================================================
   NOTIFICACIONES Y TEMAS
   ========================================================================== */
function showToast(message, type = 'info') {
  const toast = document.createElement('div');
  toast.className = `toast ${type}`;
  toast.textContent = message;
  dom.toastContainer.appendChild(toast);
  setTimeout(() => toast.remove(), 3000);
}

function applyTheme(theme) {
  const valid = THEMES.includes(theme) ? theme : 'intef';
  document.documentElement.setAttribute('data-theme', valid);
  dom.themeLabel.textContent = THEME_LABELS[valid];
  localStorage.setItem(THEME_STORAGE_KEY, valid);
}

function cycleTheme() {
  const current = document.documentElement.getAttribute('data-theme') || 'intef';
  const next = THEMES[(THEMES.indexOf(current) + 1) % THEMES.length];
  applyTheme(next);
}

/* ==========================================================================
   RENDERIZADO Y RE-CÁLCULO DE FÓRMULAS SIMULADAS (MODO VISTA PREVIA)
   ========================================================================== */
function recalculateMockFormulas(tableName, values) {
  if (tableName === 'Pedidos_Ventas') {
    const qty = Number(values[6]) || 0;
    const price = Number(values[7]) || 0;
    values[8] = qty * price;
    values[9] = Math.round(values[8] * 1.16 * 100) / 100;
  } else if (tableName === 'CRM_Clientes') {
    const val = Number(values[5]) || 0;
    const prob = Number(values[6]) || 0;
    values[7] = Math.round(val * prob * 100) / 100;
  } else if (tableName === 'Inventario') {
    const stock = Number(values[3]) || 0;
    const min = Number(values[4]) || 0;
    const cost = Number(values[5]) || 0;
    values[6] = stock * cost;
    values[7] = stock <= min ? 'Reordenar' : 'Óptimo';
  } else if (tableName === 'Proyectos_TI') {
    const budget = Number(values[5]) || 0;
    const progress = Number(values[6]) || 0;
    values[7] = Math.round(budget * progress * 100) / 100;
  }
}

function renderCurrentTable() {
  const processedRows = getProcessedRows(state.activeTableData, {
    searchQuery: state.searchQuery,
    sortColIndex: state.sortColIndex,
    sortDir: state.sortDir
  });

  renderTableView({
    ...dom,
    tableData: state.activeTableData,
    processedRows,
    visibleColIndices: state.visibleColIndices,
    visibleLimit: state.visibleLimit,
    sortColIndex: state.sortColIndex,
    sortDir: state.sortDir,
    searchQuery: state.searchQuery
  });
}

async function loadTable(tableName) {
  let data = null;

  if (state.isExcelHost) {
    try {
      data = await loadTableData(tableName);
    } catch (err) {
      showToast(`Error al leer la tabla "${tableName}": ${err.message || err}`, 'error');
      return;
    }
  } else {
    data = state.mockWorkbook[tableName] || null;
  }

  state.activeTableName = tableName;
  state.activeTableData = data;
  state.sortColIndex = null;
  state.sortDir = 'asc';
  state.visibleLimit = PAGE_SIZE;

  if (data) {
    state.visibleColIndices = new Set(data.columns.map((c) => c.index));
    renderColumnsPopover(dom.columnsList, data.columns, state.visibleColIndices);
  }
  renderCurrentTable();
}

async function populateTableSelector() {
  if (state.isExcelHost) {
    try {
      state.tableNames = await listTables();
    } catch (err) {
      showToast(`No se pudieron listar las tablas de Excel: ${err.message || err}`, 'error');
      state.tableNames = [];
    }
  } else {
    state.tableNames = Object.keys(state.mockWorkbook);
  }

  dom.tableSelector.innerHTML = state.tableNames
    .map((name) => `<option value="${name}">${name}</option>`)
    .join('');

  if (state.tableNames.length > 0) {
    const target = state.tableNames.includes(state.activeTableName)
      ? state.activeTableName
      : state.tableNames[0];
    dom.tableSelector.value = target;
    await loadTable(target);
  } else {
    state.activeTableName = null;
    state.activeTableData = null;
    renderCurrentTable();
  }
}

/* ==========================================================================
   ACCIONES CRUD Y VISTAS
   Hito 2.3: CRUD real en Excel con verificación de ID y fórmulas protegidas.
   ========================================================================== */
async function handleFormSubmit({ mode, row, payload }) {
  const table = state.activeTableData;
  if (!table) return;

  if (state.isExcelHost) {
    try {
      if (mode === 'create') {
        await addTableRow(table.name, table.columns, payload);
        showToast(`Registro ${payload[0] || ''} creado en Excel.`, 'success');
      } else if (mode === 'edit' && row) {
        await updateTableRow(table.name, row.rowIndex, row.idValue, table.columns, payload);
        showToast(`Registro ${row.idValue} actualizado en Excel.`, 'success');
      }
      await loadTable(table.name);
    } catch (err) {
      showToast(`No se pudo guardar en Excel: ${err.message || err}`, 'error');
    }
    return;
  }

  if (mode === 'create') {
    const values = table.columns.map((col) => (col.isFormula ? '' : (payload[col.index] ?? '')));
    recalculateMockFormulas(table.name, values);
    const newRow = {
      rowIndex: table.rows.length,
      idValue: String(values[0] ?? ''),
      values
    };
    table.rows.push(newRow);
    showToast(`Registro ${newRow.idValue} creado correctamente.`, 'success');
  } else if (mode === 'edit' && row) {
    Object.entries(payload).forEach(([idx, val]) => {
      row.values[Number(idx)] = val;
    });
    recalculateMockFormulas(table.name, row.values);
    showToast(`Registro ${row.idValue} actualizado.`, 'success');
  }

  renderCurrentTable();
}

async function handleDeleteRow(row) {
  const table = state.activeTableData;
  if (!table) return;

  if (state.isExcelHost) {
    try {
      await deleteTableRow(table.name, row.rowIndex, row.idValue);
      showToast(`Registro ${row.idValue} eliminado de Excel.`, 'info');
      await loadTable(table.name);
    } catch (err) {
      showToast(`No se pudo eliminar en Excel: ${err.message || err}`, 'error');
    }
    return;
  }

  table.rows = table.rows
    .filter((r) => r.rowIndex !== row.rowIndex)
    .map((r, idx) => ({ ...r, rowIndex: idx }));
  showToast(`Registro ${row.idValue} eliminado.`, 'info');
  renderCurrentTable();
}

/* ==========================================================================
   EVENTOS DE INTERFAZ
   ========================================================================== */
function bindEvents() {
  dom.themeToggleBtn.addEventListener('click', cycleTheme);

  dom.refreshBtn.addEventListener('click', async () => {
    await populateTableSelector();
    showToast('Tablas actualizadas.', 'info');
  });

  dom.tableSelector.addEventListener('change', async (e) => {
    state.searchQuery = '';
    dom.globalSearchInput.value = '';
    dom.clearSearchBtn.hidden = true;
    await loadTable(e.target.value);
  });

  // Buscador global con debounce de 180 ms
  const handleSearch = debounce((value) => {
    state.searchQuery = value;
    state.visibleLimit = PAGE_SIZE;
    renderCurrentTable();
  }, 180);

  dom.globalSearchInput.addEventListener('input', (e) => {
    const val = e.target.value;
    dom.clearSearchBtn.hidden = val.length === 0;
    handleSearch(val);
  });

  dom.clearSearchBtn.addEventListener('click', () => {
    dom.globalSearchInput.value = '';
    dom.clearSearchBtn.hidden = true;
    state.searchQuery = '';
    state.visibleLimit = PAGE_SIZE;
    renderCurrentTable();
    dom.globalSearchInput.focus();
  });

  // Paginación ligera (bloques de 50)
  dom.loadMoreBtn.addEventListener('click', () => {
    state.visibleLimit += PAGE_SIZE;
    renderCurrentTable();
  });

  // Popover de columnas visibles
  dom.columnsPopoverBtn.addEventListener('click', (e) => {
    e.stopPropagation();
    const isHidden = dom.columnsPopover.hidden;
    dom.columnsPopover.hidden = !isHidden;
    dom.columnsPopoverBtn.setAttribute('aria-expanded', String(isHidden));
  });

  dom.columnsList.addEventListener('change', (e) => {
    const checkbox = e.target.closest('input[type="checkbox"]');
    if (!checkbox) return;
    const idx = Number(checkbox.dataset.colIndex);
    if (checkbox.checked) state.visibleColIndices.add(idx);
    else state.visibleColIndices.delete(idx);
    renderCurrentTable();
  });

  dom.resetColumnsBtn.addEventListener('click', () => {
    if (!state.activeTableData) return;
    state.visibleColIndices = new Set(state.activeTableData.columns.map((c) => c.index));
    renderColumnsPopover(dom.columnsList, state.activeTableData.columns, state.visibleColIndices);
    renderCurrentTable();
  });

  document.addEventListener('click', (e) => {
    if (!dom.columnsPopover.hidden && !e.target.closest('.summary-actions')) {
      dom.columnsPopover.hidden = true;
      dom.columnsPopoverBtn.setAttribute('aria-expanded', 'false');
    }
  });

  // Ordenamiento por delegación en thead
  dom.tableHead.addEventListener('click', (e) => {
    const th = e.target.closest('th[data-sort-col]');
    if (!th) return;
    const idx = Number(th.dataset.sortCol);
    if (state.sortColIndex === idx) {
      state.sortDir = state.sortDir === 'asc' ? 'desc' : 'asc';
    } else {
      state.sortColIndex = idx;
      state.sortDir = 'asc';
    }
    renderCurrentTable();
  });

  // Acciones por fila con delegación en tbody
  dom.tableBody.addEventListener('click', (e) => {
    const btn = e.target.closest('button[data-action]');
    if (!btn || !state.activeTableData) return;
    const rowIndex = Number(btn.dataset.rowIndex);
    const row = state.activeTableData.rows.find((r) => r.rowIndex === rowIndex);
    if (!row) return;

    const action = btn.dataset.action;
    if (action === 'view') {
      openDetailModal(dom.modalRoot, {
        tableData: state.activeTableData,
        row,
        onEdit: (targetRow) =>
          openFormModal(dom.modalRoot, {
            tableData: state.activeTableData,
            mode: 'edit',
            row: targetRow,
            onSubmit: handleFormSubmit
          }),
        onToast: showToast
      });
    } else if (action === 'edit') {
      openFormModal(dom.modalRoot, {
        tableData: state.activeTableData,
        mode: 'edit',
        row,
        onSubmit: handleFormSubmit
      });
    } else if (action === 'delete') {
      openConfirmDeleteModal(dom.modalRoot, {
        tableData: state.activeTableData,
        row,
        onConfirm: handleDeleteRow
      });
    }
  });

  // Botón + Nuevo
  dom.newRecordBtn.addEventListener('click', () => {
    if (!state.activeTableData) return;
    openFormModal(dom.modalRoot, {
      tableData: state.activeTableData,
      mode: 'create',
      onSubmit: handleFormSubmit
    });
  });

  // Botón Guardar vista
  dom.saveViewBtn.addEventListener('click', () => {
    if (!state.activeTableData) return;
    const processed = getProcessedRows(state.activeTableData, {
      searchQuery: state.searchQuery,
      sortColIndex: state.sortColIndex,
      sortDir: state.sortDir
    });
    const visibleColumns = state.activeTableData.columns.filter((c) =>
      state.visibleColIndices.has(c.index)
    );

    openSaveViewModal(dom.modalRoot, {
      tableData: state.activeTableData,
      filteredCount: processed.length,
      visibleColumnsCount: visibleColumns.length,
      onConfirm: async (viewName) => {
        if (!state.isExcelHost) {
          showToast(`Vista "${viewName}" simulada en navegador (${processed.length} filas).`, 'info');
          return;
        }
        try {
          const result = await saveExecutiveView({
            viewName,
            visibleColumns,
            rows: processed
          });
          showToast(
            `Vista "${result.tableName}" creada en Excel (${result.rowCount} registros).`,
            'success'
          );
          await populateTableSelector();
        } catch (err) {
          showToast(`No se pudo guardar la vista: ${err.message || err}`, 'error');
        }
      }
    });
  });
}

/* ==========================================================================
   ARRANQUE CON OFFICE.ONREADY Y FALLBACK AMIGABLE PARA NAVEGADOR
   ========================================================================== */
function bootstrap({ isExcel }) {
  state.isExcelHost = isExcel;
  dom.previewBanner.hidden = isExcel;
  applyTheme(localStorage.getItem(THEME_STORAGE_KEY) || 'intef');
  bindEvents();
  populateTableSelector();
}

let booted = false;
const safeBoot = (isExcel) => {
  if (booted) return;
  booted = true;
  bootstrap({ isExcel });
};

if (typeof window.Office !== 'undefined' && typeof window.Office.onReady === 'function') {
  window.Office.onReady((info) => {
    safeBoot(info?.host === window.Office.HostType.Excel);
  });
  // Fallback por si Office.js no resuelve fuera de Excel
  setTimeout(() => safeBoot(false), 1200);
} else {
  safeBoot(false);
}
