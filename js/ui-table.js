/* ==========================================================================
   UI-TABLE.JS — TABLA RÁPIDA STICKY, BUSCADOR, ORDENAMIENTO Y PAGINACIÓN
   Renderiza la tabla en bloques de 50 registros con delegación de eventos.
   ========================================================================== */

export const PAGE_SIZE = 50;

/**
 * Escapa caracteres HTML peligrosos antes de interpolar datos en el DOM.
 */
export function escapeHtml(value) {
  if (value === null || value === undefined) return '';
  return String(value)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

/**
 * Utilidad debounce para evitar renderizados excesivos al escribir en el buscador.
 */
export function debounce(fn, delay = 180) {
  let timer = null;
  return (...args) => {
    clearTimeout(timer);
    timer = setTimeout(() => fn(...args), delay);
  };
}

/**
 * Convierte un valor de celda a texto legible según el tipo de columna.
 */
export function formatCellValue(value, col) {
  if (value === null || value === undefined || value === '') return '—';

  if (col.type === 'currency' && typeof value === 'number' && Number.isFinite(value)) {
    return new Intl.NumberFormat('es-MX', {
      style: 'currency',
      currency: 'MXN',
      minimumFractionDigits: 2,
      maximumFractionDigits: 2
    }).format(value);
  }

  if (col.type === 'percent' && typeof value === 'number' && Number.isFinite(value)) {
    const pct = Math.abs(value) <= 1 ? value * 100 : value;
    return `${Math.round(pct)}%`;
  }

  if (col.type === 'number' && typeof value === 'number' && Number.isFinite(value)) {
    return new Intl.NumberFormat('es-MX').format(value);
  }

  if (col.type === 'date') {
    if (typeof value === 'number' && value > 20000) {
      // Número serial de fecha de Excel
      const utcDays = Math.floor(value - 25569);
      const date = new Date(utcDays * 86400 * 1000);
      if (!Number.isNaN(date.getTime())) {
        return date.toLocaleDateString('es-MX', { timeZone: 'UTC' });
      }
    }
    if (typeof value === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(value)) {
      const [y, m, d] = value.split('-');
      return `${d}/${m}/${y}`;
    }
  }

  return String(value);
}

/**
 * Resalta coincidencias de búsqueda de forma segura (escapando cada segmento).
 */
function highlightMatchHtml(text, searchQuery) {
  const safeStr = String(text ?? '');
  const q = (searchQuery || '').trim();
  if (!q) return escapeHtml(safeStr);

  const escapedQuery = q.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const regex = new RegExp(`(${escapedQuery})`, 'gi');
  return safeStr
    .split(regex)
    .map((part, idx) =>
      idx % 2 === 1
        ? `<mark class="search-highlight">${escapeHtml(part)}</mark>`
        : escapeHtml(part)
    )
    .join('');
}

/**
 * Detecta si un texto representa un estado para mostrarlo como pill semántico.
 */
function renderStatusPillIfApplicable(formattedText, col, searchQuery) {
  const lowerCol = col.name.toLowerCase();
  const isStatusCol =
    lowerCol.includes('estatus') ||
    lowerCol.includes('estado') ||
    lowerCol.includes('etapa');

  const highlighted = highlightMatchHtml(formattedText, searchQuery);

  if (!isStatusCol || formattedText === '—') {
    return highlighted;
  }

  const normalized = formattedText.toLowerCase();
  let badgeClass = 'badge-neutral';
  if (/(entregado|ganado|óptimo|optimo|completado|activo)/.test(normalized)) {
    badgeClass = 'badge-success';
  } else if (/(proceso|pendiente|negociación|negociacion|propuesta|calificado|prospección|prospeccion)/.test(normalized)) {
    badgeClass = 'badge-warn';
  } else if (/(cancelado|perdido|reordenar|crítico|critico|rechazado)/.test(normalized)) {
    badgeClass = 'badge-danger';
  }

  return `<span class="badge ${badgeClass}">${highlighted}</span>`;
}

/**
 * Filtra y ordena las filas de la tabla activa sin mutar los datos originales.
 */
export function getProcessedRows(tableData, { searchQuery, sortColIndex, sortDir }) {
  if (!tableData || !Array.isArray(tableData.rows)) return [];

  const q = (searchQuery || '').trim().toLowerCase();
  let result = tableData.rows;

  if (q) {
    result = result.filter((row) =>
      tableData.columns.some((col, idx) => {
        const raw = row.values[idx];
        const formatted = formatCellValue(raw, col);
        return (
          String(raw ?? '').toLowerCase().includes(q) ||
          formatted.toLowerCase().includes(q)
        );
      })
    );
  }

  if (sortColIndex !== null && sortColIndex >= 0) {
    const dir = sortDir === 'desc' ? -1 : 1;
    result = [...result].sort((a, b) => {
      const va = a.values[sortColIndex];
      const vb = b.values[sortColIndex];
      if (va === vb) return 0;
      if (va === null || va === undefined || va === '') return 1;
      if (vb === null || vb === undefined || vb === '') return -1;
      if (typeof va === 'number' && typeof vb === 'number') {
        return (va - vb) * dir;
      }
      return String(va).localeCompare(String(vb), 'es', { numeric: true, sensitivity: 'base' }) * dir;
    });
  }

  return result;
}

/**
 * Renderiza el popover de columnas visibles manteniendo bloqueada la columna ID.
 */
export function renderColumnsPopover(containerEl, columns, visibleColIndices) {
  containerEl.innerHTML = columns
    .map((col) => {
      const checked = visibleColIndices.has(col.index) ? 'checked' : '';
      const locked = col.isId ? 'disabled' : '';
      const lockBadge = col.isId ? ' <span class="badge badge-id">🔒 ID</span>' : '';
      const formulaBadge = col.isFormula ? ' <span class="badge badge-formula">⚡</span>' : '';

      return `
        <label class="column-check-item ${col.isId ? 'locked' : ''}">
          <input type="checkbox" data-col-index="${col.index}" ${checked} ${locked}>
          <span>${escapeHtml(col.name)}${lockBadge}${formulaBadge}</span>
        </label>
      `;
    })
    .join('');
}

/**
 * Renderiza cabecera sticky, filas visibles (en bloques de 50) y barra de paginación.
 */
export function renderTableView({
  tableHead,
  tableBody,
  emptyState,
  emptyStateTitle,
  emptyStateDesc,
  paginationBar,
  loadMoreBtn,
  recordCountLabel,
  activeTableBadge,
  tableData,
  processedRows,
  visibleColIndices,
  visibleLimit,
  sortColIndex,
  sortDir,
  searchQuery
}) {
  if (!tableData) {
    tableHead.innerHTML = '';
    tableBody.innerHTML = '';
    recordCountLabel.textContent = '0 registros';
    activeTableBadge.textContent = 'Sin tabla';
    emptyStateTitle.textContent = 'No se encontraron tablas en el libro';
    emptyStateDesc.textContent = 'Convierte tus datos en Tabla de Excel (Ctrl+T) y pulsa refrescar.';
    emptyState.hidden = false;
    paginationBar.hidden = true;
    return;
  }

  const totalRows = tableData.rows.length;
  const filteredTotal = processedRows.length;
  const visibleColumns = tableData.columns.filter((c) => visibleColIndices.has(c.index));

  // Resumen superior
  activeTableBadge.textContent = tableData.name;
  activeTableBadge.title = tableData.name;
  recordCountLabel.textContent =
    filteredTotal === totalRows
      ? `${totalRows} registro${totalRows === 1 ? '' : 's'}`
      : `${filteredTotal} de ${totalRows} registros`;

  // Cabecera sticky
  const headerCells = visibleColumns
    .map((col) => {
      const isSorted = sortColIndex === col.index;
      const arrow = isSorted ? (sortDir === 'asc' ? '▲' : '▼') : '⇅';
      return `
        <th class="sortable" data-sort-col="${col.index}" title="Ordenar por ${escapeHtml(col.name)}">
          ${escapeHtml(col.name)}<span class="sort-indicator">${arrow}</span>
        </th>
      `;
    })
    .join('');

  tableHead.innerHTML = `<tr>${headerCells}<th class="col-actions">Acciones</th></tr>`;

  // Estado vacío
  if (filteredTotal === 0) {
    tableBody.innerHTML = '';
    emptyState.hidden = false;
    paginationBar.hidden = true;
    if (searchQuery && searchQuery.trim()) {
      emptyStateTitle.textContent = 'Sin coincidencias';
      emptyStateDesc.textContent = `No se encontraron filas para "${searchQuery.trim()}".`;
    } else {
      emptyStateTitle.textContent = 'Tabla sin registros';
      emptyStateDesc.textContent = 'Usa el botón "+ Nuevo" para agregar el primer registro.';
    }
    return;
  }

  emptyState.hidden = true;

  // Renderizado en bloques de 50 filas
  const slice = processedRows.slice(0, visibleLimit);
  tableBody.innerHTML = slice
    .map((row) => {
      const cellsHtml = visibleColumns
        .map((col) => {
          const formatted = formatCellValue(row.values[col.index], col);
          const classes = [];
          if (col.isId) classes.push('cell-id');
          if (col.type === 'number' || col.type === 'currency' || col.type === 'percent') {
            classes.push('cell-num');
          }
          const inner = renderStatusPillIfApplicable(formatted, col, searchQuery);
          return `<td class="${classes.join(' ')}" title="${escapeHtml(formatted)}">${inner}</td>`;
        })
        .join('');

      return `
        <tr data-row-index="${row.rowIndex}">
          ${cellsHtml}
          <td class="col-actions">
            <div class="row-actions">
              <button type="button" class="action-btn view" data-action="view" data-row-index="${row.rowIndex}" title="Ver Ficha 360°" aria-label="Ver Ficha 360°">👁</button>
              <button type="button" class="action-btn edit" data-action="edit" data-row-index="${row.rowIndex}" title="Editar registro" aria-label="Editar registro">✏️</button>
              <button type="button" class="action-btn delete" data-action="delete" data-row-index="${row.rowIndex}" title="Eliminar registro" aria-label="Eliminar registro">🗑</button>
            </div>
          </td>
        </tr>
      `;
    })
    .join('');

  // Botón Mostrar más
  const remaining = filteredTotal - slice.length;
  if (remaining > 0) {
    paginationBar.hidden = false;
    loadMoreBtn.textContent = `Mostrar más (${remaining} pendiente${remaining === 1 ? '' : 's'})`;
  } else {
    paginationBar.hidden = true;
  }
}
