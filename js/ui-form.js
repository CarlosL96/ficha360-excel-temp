/* ==========================================================================
   UI-FORM.JS — MODALES ACCESIBLES, FORMULARIOS INTELIGENTES Y FICHA 360°
   Soporta listas simples, listas en cascada reactivas y campos con fórmulas.
   ========================================================================== */

import { escapeHtml, formatCellValue } from './ui-table.js';

const TABLE_NAME_REGEX = /^[A-Za-z_][A-Za-z0-9_.]*$/;

let activeEscapeHandler = null;

/**
 * Cierra el modal activo y limpia el listener de teclado.
 */
export function closeActiveModal(modalRoot) {
  if (activeEscapeHandler) {
    document.removeEventListener('keydown', activeEscapeHandler);
    activeEscapeHandler = null;
  }
  modalRoot.innerHTML = '';
}

/**
 * Monta un modal accesible con cierre por Escape y clic en el fondo.
 */
function mountModal(modalRoot, { title, bodyHtml, footerHtml, onMount }) {
  closeActiveModal(modalRoot);

  modalRoot.innerHTML = `
    <div class="modal-backdrop" data-modal-backdrop="true">
      <div class="modal-card" role="dialog" aria-modal="true" aria-labelledby="activeModalTitle">
        <div class="modal-header">
          <h2 id="activeModalTitle" class="modal-title">${escapeHtml(title)}</h2>
          <button type="button" class="modal-close-btn" data-modal-close="true" aria-label="Cerrar ventana">✕</button>
        </div>
        <div class="modal-body">${bodyHtml}</div>
        <div class="modal-footer">${footerHtml}</div>
      </div>
    </div>
  `;

  const backdrop = modalRoot.querySelector('.modal-backdrop');
  const close = () => closeActiveModal(modalRoot);

  backdrop.addEventListener('click', (e) => {
    if (e.target === backdrop || e.target.closest('[data-modal-close="true"]')) {
      close();
    }
  });

  activeEscapeHandler = (e) => {
    if (e.key === 'Escape') close();
  };
  document.addEventListener('keydown', activeEscapeHandler);

  if (typeof onMount === 'function') {
    onMount({ backdrop, close });
  }
}

/**
 * Abre la Ficha 360° de un registro con tarjeta destacada, badges, mailto: y copia rápida.
 */
export function openDetailModal(modalRoot, { tableData, row, onEdit, onToast }) {
  const idCol = tableData.columns[0];
  const mainCol = tableData.columns[1] || tableData.columns[0];
  const idDisplay = formatCellValue(row.values[idCol.index], idCol);
  const mainDisplay = formatCellValue(row.values[mainCol.index], mainCol);

  const fieldsHtml = tableData.columns
    .map((col) => {
      const raw = row.values[col.index];
      const formatted = formatCellValue(raw, col);
      const badges = [];
      if (col.isId) badges.push('<span class="badge badge-id">🔒 ID</span>');
      if (col.isFormula) badges.push('<span class="badge badge-formula">⚡ Fórmula</span>');

      const isEmail =
        typeof raw === 'string' && /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(raw.trim());

      const valueHtml = isEmail
        ? `<a href="mailto:${escapeHtml(raw.trim())}">${escapeHtml(raw.trim())}</a>`
        : escapeHtml(formatted);

      return `
        <div class="ficha-field">
          <div class="ficha-field-main">
            <div class="ficha-field-label">
              <span>${escapeHtml(col.name)}</span>
              ${badges.join(' ')}
            </div>
            <div class="ficha-field-value ${col.isId ? 'mono' : ''} tabular">${valueHtml}</div>
          </div>
          <button type="button" class="copy-field-btn" data-copy-value="${escapeHtml(formatted)}" title="Copiar valor">Copiar</button>
        </div>
      `;
    })
    .join('');

  const bodyHtml = `
    <div class="ficha-hero">
      <div class="ficha-hero-top">
        <span class="ficha-id">${escapeHtml(idDisplay)}</span>
        <span class="badge badge-id">${escapeHtml(tableData.name)}</span>
      </div>
      <div class="ficha-main-title">${escapeHtml(mainDisplay)}</div>
    </div>
    <div class="ficha-grid">${fieldsHtml}</div>
  `;

  const footerHtml = `
    <button type="button" class="btn btn-ghost" data-modal-close="true">Cerrar</button>
    <button type="button" class="btn btn-primary" id="fichaEditBtn">✏️ Editar registro</button>
  `;

  mountModal(modalRoot, {
    title: 'Ficha 360° del Registro',
    bodyHtml,
    footerHtml,
    onMount: ({ backdrop, close }) => {
      backdrop.addEventListener('click', async (e) => {
        const copyBtn = e.target.closest('.copy-field-btn');
        if (copyBtn) {
          const text = copyBtn.getAttribute('data-copy-value') || '';
          try {
            await navigator.clipboard.writeText(text);
            copyBtn.textContent = '✓ Copiado';
            setTimeout(() => { copyBtn.textContent = 'Copiar'; }, 1200);
          } catch {
            onToast?.('No se pudo copiar al portapapeles.', 'error');
          }
        }
      });

      const editBtn = backdrop.querySelector('#fichaEditBtn');
      editBtn?.addEventListener('click', () => {
        close();
        onEdit(row);
      });
    }
  });
}

/**
 * Convierte un valor de celda a formato adecuado para <input type="date">.
 */
function toDateInputValue(val) {
  if (!val) return '';
  if (typeof val === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(val)) return val;
  if (typeof val === 'number' && val > 20000) {
    const utcDays = Math.floor(val - 25569);
    const d = new Date(utcDays * 86400 * 1000);
    if (!Number.isNaN(d.getTime())) return d.toISOString().slice(0, 10);
  }
  const parsed = new Date(val);
  if (!Number.isNaN(parsed.getTime())) return parsed.toISOString().slice(0, 10);
  return '';
}

/**
 * Abre el formulario modal para crear o editar un registro.
 * Respeta fórmulas bloqueadas y listas desplegables (simples o en cascada).
 */
export function openFormModal(modalRoot, { tableData, mode, row = null, onSubmit }) {
  const isEdit = mode === 'edit' && row !== null;

  const fieldsHtml = tableData.columns
    .map((col) => {
      const currentVal = isEdit ? row.values[col.index] : '';
      const fieldId = `field_col_${col.index}`;
      const badges = [];
      if (col.isId) badges.push('<span class="badge badge-id">🔒 ID</span>');
      if (col.isFormula) badges.push('<span class="badge badge-formula">⚡ Fórmula</span>');

      let controlHtml = '';
      let hintHtml = '';

      if (col.isFormula) {
        const displayVal = isEdit ? formatCellValue(currentVal, col) : 'Se calculará automáticamente';
        controlHtml = `<input id="${fieldId}" name="col_${col.index}" type="text" class="form-input" value="${escapeHtml(displayVal)}" disabled>`;
        hintHtml = '<span class="form-hint">Campo calculado protegido: Excel mantendrá la fórmula intacta.</span>';
      } else if (col.validation?.type === 'list') {
        const opts = col.validation.options || [];
        const optionsHtml = [
          '<option value="">— Selecciona una opción —</option>',
          ...opts.map((opt) => {
            const selected = String(currentVal) === String(opt) ? 'selected' : '';
            return `<option value="${escapeHtml(opt)}" ${selected}>${escapeHtml(opt)}</option>`;
          })
        ].join('');
        controlHtml = `<select id="${fieldId}" name="col_${col.index}" class="form-select" data-col-name="${escapeHtml(col.name)}" required>${optionsHtml}</select>`;
      } else if (col.validation?.type === 'cascade') {
        const parentCol = tableData.columns.find((c) => c.name === col.validation.parentColumn);
        const parentVal = parentCol && isEdit ? String(row.values[parentCol.index] ?? '') : '';
        const childOpts = parentVal ? (col.validation.map?.[parentVal] || []) : [];
        const optionsHtml = [
          `<option value="">${parentVal ? '— Selecciona una opción —' : `— Primero elige ${escapeHtml(col.validation.parentColumn)} —`}</option>`,
          ...childOpts.map((opt) => {
            const selected = String(currentVal) === String(opt) ? 'selected' : '';
            return `<option value="${escapeHtml(opt)}" ${selected}>${escapeHtml(opt)}</option>`;
          })
        ].join('');
        controlHtml = `<select id="${fieldId}" name="col_${col.index}" class="form-select" data-cascade-parent="${escapeHtml(col.validation.parentColumn)}" data-col-index="${col.index}" required>${optionsHtml}</select>`;
        hintHtml = `<span class="form-hint">Lista en cascada dependiente de <strong>${escapeHtml(col.validation.parentColumn)}</strong>.</span>`;
      } else {
        let inputType = 'text';
        let stepAttr = '';
        let valAttr = currentVal ?? '';

        if (col.type === 'date') {
          inputType = 'date';
          valAttr = toDateInputValue(currentVal);
        } else if (col.type === 'email') {
          inputType = 'email';
        } else if (col.type === 'currency' || col.type === 'number') {
          inputType = 'number';
          stepAttr = col.type === 'currency' ? 'step="0.01"' : 'step="any"';
        } else if (col.type === 'percent') {
          inputType = 'number';
          stepAttr = 'step="1" min="0" max="100"';
          if (typeof currentVal === 'number' && Math.abs(currentVal) <= 1) {
            valAttr = Math.round(currentVal * 100);
          }
          hintHtml = '<span class="form-hint">Ingresa el porcentaje de 0 a 100 (ej. 80 para 80%).</span>';
        }

        const readonlyId = col.isId && isEdit ? 'disabled' : '';
        if (col.isId && isEdit) {
          hintHtml = '<span class="form-hint">El ID se verifica contra Excel antes de guardar cambios.</span>';
        }
        controlHtml = `<input id="${fieldId}" name="col_${col.index}" type="${inputType}" ${stepAttr} class="form-input ${col.isId ? 'mono' : ''}" data-col-name="${escapeHtml(col.name)}" value="${escapeHtml(valAttr)}" ${readonlyId} ${col.isId && !isEdit ? 'required' : ''}>`;
      }

      return `
        <div class="form-group">
          <label class="form-label" for="${fieldId}">
            <span>${escapeHtml(col.name)}</span>
            <span>${badges.join(' ')}</span>
          </label>
          ${controlHtml}
          ${hintHtml}
        </div>
      `;
    })
    .join('');

  const bodyHtml = `<form id="recordForm" novalidate>${fieldsHtml}</form>`;
  const footerHtml = `
    <button type="button" class="btn btn-ghost" data-modal-close="true">Cancelar</button>
    <button type="submit" form="recordForm" class="btn btn-primary">${isEdit ? 'Guardar cambios' : 'Crear registro'}</button>
  `;

  mountModal(modalRoot, {
    title: isEdit ? `Editar registro (${row.idValue})` : `Nuevo registro en ${tableData.name}`,
    bodyHtml,
    footerHtml,
    onMount: ({ backdrop, close }) => {
      const form = backdrop.querySelector('#recordForm');

      // Conexión reactiva de listas en cascada (INDIRECTO / INDIRECT)
      const cascadeSelects = form.querySelectorAll('[data-cascade-parent]');
      cascadeSelects.forEach((childSelect) => {
        const parentName = childSelect.getAttribute('data-cascade-parent');
        const childColIndex = Number(childSelect.getAttribute('data-col-index'));
        const childCol = tableData.columns[childColIndex];
        const parentSelect = form.querySelector(`[data-col-name="${CSS.escape(parentName)}"]`);

        if (!parentSelect || !childCol?.validation?.map) return;

        parentSelect.addEventListener('change', () => {
          const parentVal = parentSelect.value;
          const opts = childCol.validation.map[parentVal] || [];
          childSelect.innerHTML = [
            `<option value="">${parentVal ? '— Selecciona una opción —' : `— Primero elige ${escapeHtml(parentName)} —`}</option>`,
            ...opts.map((opt) => `<option value="${escapeHtml(opt)}">${escapeHtml(opt)}</option>`)
          ].join('');
        });
      });

      form.addEventListener('submit', async (e) => {
        e.preventDefault();
        if (!form.reportValidity()) return;

        const payload = {};
        tableData.columns.forEach((col) => {
          if (col.isFormula) return; // Nunca sobrescribir columnas con fórmulas
          if (col.isId && isEdit) return;

          const input = form.querySelector(`[name="col_${col.index}"]`);
          if (!input) return;

          let val = input.value;
          if (col.type === 'currency' || col.type === 'number') {
            val = val === '' ? '' : Number(val);
          } else if (col.type === 'percent') {
            val = val === '' ? '' : Number(val) / 100;
          }
          payload[col.index] = val;
        });

        await onSubmit({ mode, row, payload });
        close();
      });
    }
  });
}

/**
 * Abre modal de confirmación para eliminar un registro verificando su ID.
 */
export function openConfirmDeleteModal(modalRoot, { tableData, row, onConfirm }) {
  const bodyHtml = `
    <p>¿Seguro que deseas eliminar el registro <strong class="mono">${escapeHtml(row.idValue)}</strong> de la tabla <strong>${escapeHtml(tableData.name)}</strong>?</p>
    <p class="form-hint">Antes de borrar en Excel, el complemento verificará que el ID de la fila siga coincidiendo.</p>
  `;
  const footerHtml = `
    <button type="button" class="btn btn-ghost" data-modal-close="true">Cancelar</button>
    <button type="button" class="btn btn-danger" id="confirmDeleteBtn">Eliminar registro</button>
  `;

  mountModal(modalRoot, {
    title: 'Confirmar eliminación',
    bodyHtml,
    footerHtml,
    onMount: ({ backdrop, close }) => {
      backdrop.querySelector('#confirmDeleteBtn')?.addEventListener('click', async () => {
        await onConfirm(row);
        close();
      });
    }
  });
}

/**
 * Abre modal para «Guardar vista» validando el nombre de tabla para Excel.
 */
export function openSaveViewModal(modalRoot, { tableData, filteredCount, visibleColumnsCount, onConfirm }) {
  const suggested = `Vista_${tableData.name.replace(/[^A-Za-z0-9_]/g, '_')}`;

  const bodyHtml = `
    <p>Se creará una nueva hoja ejecutiva con <strong>${filteredCount}</strong> registro${filteredCount === 1 ? '' : 's'} y <strong>${visibleColumnsCount}</strong> columna${visibleColumnsCount === 1 ? '' : 's'} visibles.</p>
    <form id="saveViewForm">
      <div class="form-group">
        <label class="form-label" for="viewNameInput">Nombre de la nueva tabla / hoja</label>
        <input id="viewNameInput" type="text" class="form-input mono" value="${escapeHtml(suggested)}" maxlength="31" required>
        <span id="viewNameHint" class="form-hint">Debe iniciar con letra o guion bajo y usar solo letras, números, punto o _.</span>
      </div>
    </form>
  `;
  const footerHtml = `
    <button type="button" class="btn btn-ghost" data-modal-close="true">Cancelar</button>
    <button type="submit" form="saveViewForm" class="btn btn-primary">Guardar vista</button>
  `;

  mountModal(modalRoot, {
    title: 'Guardar vista ejecutiva',
    bodyHtml,
    footerHtml,
    onMount: ({ backdrop, close }) => {
      const form = backdrop.querySelector('#saveViewForm');
      const input = backdrop.querySelector('#viewNameInput');
      const hint = backdrop.querySelector('#viewNameHint');

      form.addEventListener('submit', async (e) => {
        e.preventDefault();
        const name = input.value.trim();
        if (!TABLE_NAME_REGEX.test(name)) {
          hint.textContent = 'Nombre inválido: usa solo letras, números, "_" o "." y comienza con letra o "_".';
          hint.style.color = 'var(--danger)';
          input.focus();
          return;
        }
        await onConfirm(name);
        close();
      });
    }
  });
}
