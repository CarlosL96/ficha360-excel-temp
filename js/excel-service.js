/* ==========================================================================
   EXCEL-SERVICE.JS — CAPA PURA DE OFFICE.JS (PROHIBIDO TOCAR EL DOM)
   Hito 2.1: Listado de tablas y lectura optimizada (Sync #1 y Sync #2).
   Hito 2.2: Resolución en Sync #3 único de validaciones de lista simples,
             rangos nombrados, DESREF/OFFSET e INDIRECTO/INDIRECT en cascada.
   ========================================================================== */

/**
 * Convierte letras de columna de Excel (A, B, ..., Z, AA) a índice 0-based.
 */
function colLettersToIndex(letters) {
  let idx = 0;
  const upper = String(letters || '').toUpperCase();
  for (let i = 0; i < upper.length; i++) {
    idx = idx * 26 + (upper.charCodeAt(i) - 64);
  }
  return idx - 1;
}

/**
 * Normaliza una matriz 2D de valores de Excel en una lista única sin vacíos.
 */
function flattenUniqueValues(matrix) {
  const seen = new Set();
  const result = [];
  if (!Array.isArray(matrix)) return result;

  for (const row of matrix) {
    if (!Array.isArray(row)) continue;
    for (const cell of row) {
      if (cell === null || cell === undefined) continue;
      const text = String(cell).trim();
      if (text && !seen.has(text)) {
        seen.add(text);
        result.push(text);
      }
    }
  }
  return result;
}

/**
 * Extrae una referencia de hoja y celda ancla (ej. Catalogos!$C$6 o 'Mi Hoja'!B5).
 */
function parseSheetCellRef(expr, defaultSheetName) {
  const cleaned = String(expr || '').trim();
  const match = cleaned.match(/^(?:'([^']+)'|([A-Za-z0-9_.\- ]+))!\$?([A-Za-z]+)\$?(\d+)$/);
  if (match) {
    return {
      sheetName: (match[1] || match[2]).trim(),
      colIndex: colLettersToIndex(match[3]),
      rowIndex: Number(match[4]) - 1
    };
  }
  const localMatch = cleaned.match(/^\$?([A-Za-z]+)\$?(\d+)$/);
  if (localMatch) {
    return {
      sheetName: defaultSheetName,
      colIndex: colLettersToIndex(localMatch[1]),
      rowIndex: Number(localMatch[2]) - 1
    };
  }
  return null;
}

/**
 * Parsea una fórmula OFFSET(...) / DESREF(...) y extrae su celda ancla.
 */
function parseOffsetFormula(formula, defaultSheetName) {
  const match = String(formula || '')
    .trim()
    .match(/^=?(?:OFFSET|DESREF)\s*\(\s*([^,;]+)/i);
  if (!match) return null;
  return parseSheetCellRef(match[1], defaultSheetName);
}

/**
 * Parsea una fórmula INDIRECT(...) / INDIRECTO(...) en cascada.
 * Soporta patrones como: INDIRECT("Cat_"&F7), INDIRECT(F7), INDIRECT("Cat_"&SUBSTITUTE(F7," ","_")).
 */
function parseIndirectFormula(formula) {
  const innerMatch = String(formula || '')
    .trim()
    .match(/^=?(?:INDIRECT|INDIRECTO)\s*\(([\s\S]+)\)$/i);
  if (!innerMatch) return null;

  const inner = innerMatch[1].trim();
  const prefixMatch = inner.match(/^"([^"]*)"\s*&/);
  const prefix = prefixMatch ? prefixMatch[1] : '';

  // Buscar primera referencia de celda fuera de comillas (ej. F7 o $F7)
  const withoutStrings = inner.replace(/"[^"]*"/g, '');
  const cellMatch = withoutStrings.match(/\$?([A-Za-z]+)\$?(\d+)/);
  if (!cellMatch) return null;

  return {
    prefix,
    parentSheetColIndex: colLettersToIndex(cellMatch[1])
  };
}

/**
 * Extrae los valores únicos no vacíos de una columna desde el usedRange cacheado
 * a partir de una celda ancla (para fórmulas OFFSET / DESREF).
 */
function extractOffsetColumnValues(usedRange, anchorColIndex, anchorRowIndex) {
  if (!usedRange || usedRange.isNullObject || !Array.isArray(usedRange.values)) {
    return [];
  }
  const relCol = anchorColIndex - usedRange.columnIndex;
  const startRelRow = Math.max(0, anchorRowIndex - usedRange.rowIndex);
  if (relCol < 0) return [];

  const seen = new Set();
  const options = [];
  for (let r = startRelRow; r < usedRange.values.length; r++) {
    const val = usedRange.values[r]?.[relCol];
    if (val === null || val === undefined || String(val).trim() === '') {
      // Si ya empezamos a leer valores contiguos y aparece un blanco, detenemos el bloque
      if (options.length > 0) break;
      continue;
    }
    const text = String(val).trim();
    if (!seen.has(text)) {
      seen.add(text);
      options.push(text);
    }
  }
  return options;
}

/**
 * Infiere el tipo semántico de una columna usando su encabezado, formato de número
 * y una muestra de valor de la primera fila.
 */
function inferColumnType(headerName, sampleValue, numberFormat) {
  const lowerHeader = String(headerName || '').toLowerCase();
  const fmt = String(numberFormat || '').toLowerCase();

  if (
    lowerHeader.includes('email') ||
    lowerHeader.includes('correo') ||
    (typeof sampleValue === 'string' && /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(sampleValue.trim()))
  ) {
    return 'email';
  }

  if (fmt.includes('$') || fmt.includes('€') || fmt.includes('mxn') || fmt.includes('usd')) {
    return 'currency';
  }

  if (fmt.includes('%')) {
    return 'percent';
  }

  if (
    (fmt.includes('yy') || fmt.includes('dd') || (fmt.includes('m') && fmt.includes('d'))) &&
    !fmt.includes('0.00')
  ) {
    return 'date';
  }

  if (typeof sampleValue === 'number') {
    return 'number';
  }

  return 'text';
}

/**
 * Obtiene la lista de nombres de todas las Tablas de Excel en el libro activo.
 * Usa exactamente 1 context.sync().
 */
export async function listTables() {
  return Excel.run(async (context) => {
    const tables = context.workbook.tables;
    tables.load(['items/name']);
    await context.sync();
    return tables.items.map((t) => t.name);
  });
}

/**
 * Carga la estructura, registros y validaciones dinámicas de una tabla de Excel.
 * Regla de Oro: máximo 3 context.sync() fijos, sin importar filas o columnas:
 *  - Sync #1: encabezados, conteo de filas, hoja, nombres definidos y tablas.
 *  - Sync #2: valores, fórmulas, formatos numéricos y reglas de dataValidation.
 *  - Sync #3: resolución única en lote de catálogos, rangos nombrados, OFFSET e INDIRECT.
 */
export async function loadTableData(tableName) {
  return Excel.run(async (context) => {
    const table = context.workbook.tables.getItem(tableName);
    const headerRange = table.getHeaderRowRange();

    // Sync #1: metadatos de tabla y conteo seguro de filas
    headerRange.load(['values', 'columnIndex', 'rowIndex']);
    table.rows.load(['count']);
    table.worksheet.load(['name']);
    context.workbook.names.load(['items/name', 'items/formula', 'items/type']);
    context.workbook.tables.load(['items/name']);
    await context.sync();

    const headers = (headerRange.values[0] || []).map((h, i) => String(h || `Columna_${i + 1}`));
    const rowCount = table.rows.count;
    const sheetName = table.worksheet.name;
    const headerColIndex = headerRange.columnIndex;

    if (rowCount === 0) {
      return {
        name: tableName,
        worksheetName: sheetName,
        headerRowIndex: headerRange.rowIndex,
        headerColIndex,
        columns: headers.map((name, index) => ({
          index,
          name,
          isId: index === 0,
          isFormula: false,
          type: 'text',
          numberFormat: 'General',
          validation: null
        })),
        rows: []
      };
    }

    // Sync #2: valores, fórmulas, formatos numéricos y regla de validación de la primera fila por columna
    const bodyRange = table.getDataBodyRange();
    bodyRange.load(['values', 'formulas', 'numberFormat']);

    const dvProxies = headers.map((_, colIdx) => {
      const dv = bodyRange.getCell(0, colIdx).dataValidation;
      dv.load(['rule']);
      return dv;
    });

    await context.sync();

    const valuesMatrix = bodyRange.values || [];
    const formulasMatrix = bodyRange.formulas || [];
    const formatsMatrix = bodyRange.numberFormat || [];

    const firstRowValues = valuesMatrix[0] || [];
    const firstRowFormulas = formulasMatrix[0] || [];
    const firstRowFormats = formatsMatrix[0] || [];

    const columns = headers.map((name, index) => {
      const rawFormula = firstRowFormulas[index];
      const isFormula = typeof rawFormula === 'string' && rawFormula.startsWith('=');
      const numberFormat = firstRowFormats[index] || 'General';
      const type = inferColumnType(name, firstRowValues[index], numberFormat);

      return {
        index,
        name,
        isId: index === 0,
        isFormula,
        type,
        numberFormat,
        validation: null
      };
    });

    // Mapa de nombres definidos del libro (case-insensitive)
    const namedItemsByKey = new Map();
    for (const item of context.workbook.names.items) {
      namedItemsByKey.set(item.name.toLowerCase(), item);
    }

    // Estructuras de encolado para ejecutar un único Sync #3 fuera de bucles
    const sheetUsedRangeCache = new Map();
    const namedRangeProxies = new Map();
    const directRangeProxies = new Map();
    const pendingResolutions = [];

    const queueSheetUsedRange = (targetSheetName) => {
      const key = targetSheetName.toLowerCase();
      if (!sheetUsedRangeCache.has(key)) {
        const ws = context.workbook.worksheets.getItemOrNullObject(targetSheetName);
        const usedRange = ws.getUsedRangeOrNullObject(true);
        usedRange.load(['values', 'rowIndex', 'columnIndex']);
        sheetUsedRangeCache.set(key, usedRange);
      }
      return key;
    };

    const queueNamedItem = (namedItem) => {
      const key = namedItem.name.toLowerCase();
      const offsetAnchor = parseOffsetFormula(namedItem.formula, sheetName);
      if (offsetAnchor) {
        const sheetKey = queueSheetUsedRange(offsetAnchor.sheetName);
        return { kind: 'offset', sheetKey, anchor: offsetAnchor };
      }
      if (!namedRangeProxies.has(key)) {
        const rng = namedItem.getRangeOrNullObject();
        rng.load(['values']);
        namedRangeProxies.set(key, rng);
      }
      return { kind: 'namedRange', key };
    };

    // Analizar las reglas de validación de cada columna (sin llamar a context.sync)
    for (let colIdx = 0; colIdx < columns.length; colIdx++) {
      const rule = dvProxies[colIdx]?.rule;
      const listSource = rule?.list?.source;
      if (!listSource || typeof listSource !== 'string') continue;

      const trimmed = listSource.trim();
      const withoutEq = trimmed.startsWith('=') ? trimmed.slice(1).trim() : trimmed;

      // Caso 1: Lista literal ("Op1,Op2,Op3" o Op1,Op2,Op3)
      const isLiteralList =
        (withoutEq.startsWith('"') && withoutEq.endsWith('"')) ||
        (!trimmed.startsWith('=') &&
          !withoutEq.includes('!') &&
          !withoutEq.includes('(') &&
          !namedItemsByKey.has(withoutEq.toLowerCase()));

      if (isLiteralList) {
        const unquoted = withoutEq.replace(/^"|"$/g, '');
        const options = unquoted
          .split(/[,;]/)
          .map((s) => s.trim())
          .filter(Boolean);
        if (options.length > 0) {
          columns[colIdx].validation = { type: 'list', options };
        }
        continue;
      }

      // Caso 2: Validación en cascada INDIRECT / INDIRECTO
      const indirectInfo = parseIndirectFormula(trimmed);
      if (indirectInfo) {
        const parentTableColIdx = indirectInfo.parentSheetColIndex - headerColIndex;
        if (parentTableColIdx >= 0 && parentTableColIdx < columns.length) {
          const parentValues = new Set();

          // Valores presentes en la columna padre
          for (const row of valuesMatrix) {
            const v = row[parentTableColIdx];
            if (v !== null && v !== undefined && String(v).trim()) {
              parentValues.add(String(v).trim());
            }
          }

          // También incluir claves derivadas de nombres definidos con el mismo prefijo (ej. Cat_Software)
          if (indirectInfo.prefix) {
            const lowerPrefix = indirectInfo.prefix.toLowerCase();
            for (const item of context.workbook.names.items) {
              if (item.name.toLowerCase().startsWith(lowerPrefix)) {
                const suffix = item.name.slice(indirectInfo.prefix.length);
                if (suffix) parentValues.add(suffix);
              }
            }
          }

          const parentRefs = new Map();
          for (const pVal of parentValues) {
            const candidate1 = `${indirectInfo.prefix}${pVal}`.toLowerCase();
            const candidate2 = `${indirectInfo.prefix}${pVal.replace(/\s+/g, '_')}`.toLowerCase();
            const namedItem = namedItemsByKey.get(candidate1) || namedItemsByKey.get(candidate2);
            if (namedItem) {
              parentRefs.set(pVal, queueNamedItem(namedItem));
            }
          }

          if (parentRefs.size > 0) {
            pendingResolutions.push({
              colIdx,
              kind: 'cascade',
              parentTableColIdx,
              parentRefs
            });
          }
        }
        continue;
      }

      // Caso 3: Fórmula directa OFFSET / DESREF
      const directOffset = parseOffsetFormula(trimmed, sheetName);
      if (directOffset) {
        const sheetKey = queueSheetUsedRange(directOffset.sheetName);
        pendingResolutions.push({
          colIdx,
          kind: 'list',
          sourceRef: { kind: 'offset', sheetKey, anchor: directOffset }
        });
        continue;
      }

      // Caso 4: Nombre definido (ej. Lista_Estatus)
      const namedItem = namedItemsByKey.get(withoutEq.toLowerCase());
      if (namedItem) {
        pendingResolutions.push({
          colIdx,
          kind: 'list',
          sourceRef: queueNamedItem(namedItem)
        });
        continue;
      }

      // Caso 5: Referencia directa de rango (ej. Catalogos!$B$6:$B$9)
      const rangeMatch = withoutEq.match(/^(?:(?:'([^']+)'|([A-Za-z0-9_.\- ]+))!)?(\$?[A-Za-z]+\$?\d+:\$?[A-Za-z]+\$?\d+)$/);
      if (rangeMatch) {
        const targetSheet = (rangeMatch[1] || rangeMatch[2] || sheetName).trim();
        const addr = rangeMatch[3];
        const cacheKey = `${targetSheet}!${addr}`.toLowerCase();
        if (!directRangeProxies.has(cacheKey)) {
          const ws = context.workbook.worksheets.getItemOrNullObject(targetSheet);
          const rng = ws.getRange(addr);
          rng.load(['values']);
          directRangeProxies.set(cacheKey, rng);
        }
        pendingResolutions.push({
          colIdx,
          kind: 'list',
          sourceRef: { kind: 'directRange', key: cacheKey }
        });
      }
    }

    // Sync #3: único sync fuera de bucles para resolver todos los catálogos referenciados
    const needsSync3 =
      sheetUsedRangeCache.size > 0 ||
      namedRangeProxies.size > 0 ||
      directRangeProxies.size > 0;

    if (needsSync3) {
      try {
        await context.sync();
      } catch {
        // Si algún catálogo externo falla, la tabla sigue cargando sin interrumpirse
      }
    }

    const resolveSourceRef = (ref) => {
      if (!ref) return [];
      if (ref.kind === 'offset') {
        const usedRange = sheetUsedRangeCache.get(ref.sheetKey);
        return extractOffsetColumnValues(usedRange, ref.anchor.colIndex, ref.anchor.rowIndex);
      }
      if (ref.kind === 'namedRange') {
        const rng = namedRangeProxies.get(ref.key);
        return rng && !rng.isNullObject ? flattenUniqueValues(rng.values) : [];
      }
      if (ref.kind === 'directRange') {
        const rng = directRangeProxies.get(ref.key);
        return rng ? flattenUniqueValues(rng.values) : [];
      }
      return [];
    };

    // Ensamblar las validaciones resueltas en cada columna
    for (const item of pendingResolutions) {
      if (item.kind === 'list') {
        const options = resolveSourceRef(item.sourceRef);
        if (options.length > 0) {
          columns[item.colIdx].validation = { type: 'list', options };
        }
      } else if (item.kind === 'cascade') {
        const map = {};
        for (const [parentVal, ref] of item.parentRefs.entries()) {
          const opts = resolveSourceRef(ref);
          if (opts.length > 0) map[parentVal] = opts;
        }
        const parentCol = columns[item.parentTableColIdx];
        const parentKeys = Object.keys(map);
        if (parentKeys.length > 0 && parentCol) {
          columns[item.colIdx].validation = {
            type: 'cascade',
            parentColumn: parentCol.name,
            map
          };
          // Si la columna padre no tiene lista propia, habilitamos sus claves como selector
          if (!parentCol.validation) {
            parentCol.validation = { type: 'list', options: parentKeys };
          }
        }
      }
    }

    const rows = valuesMatrix.map((rowVals, rowIndex) => ({
      rowIndex,
      idValue: String(rowVals[0] ?? ''),
      values: rowVals,
      formulas: formulasMatrix[rowIndex] || []
    }));

    return {
      name: tableName,
      worksheetName: sheetName,
      headerRowIndex: headerRange.rowIndex,
      headerColIndex,
      columns,
      rows
    };
  });
}

/**
 * Convierte un valor del formulario a formato nativo de Excel
 * (por ejemplo, fechas ISO YYYY-MM-DD a número serial de Excel independiente del idioma).
 */
function toExcelCellValue(value, col) {
  if (value === null || value === undefined || value === '') return '';

  if (col?.type === 'date' && typeof value === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(value)) {
    const [y, m, d] = value.split('-').map(Number);
    return Math.floor(Date.UTC(y, m - 1, d) / 86400000) + 25569;
  }

  return value;
}

/**
 * Hito 2.3 — Inserta una nueva fila en la tabla de Excel y copia automáticamente
 * las fórmulas de la fila anterior en las columnas calculadas.
 */
export async function addTableRow(tableName, columns, payload) {
  return Excel.run(async (context) => {
    const table = context.workbook.tables.getItem(tableName);
    table.rows.load(['count']);
    await context.sync();

    const prevCount = table.rows.count;
    let prevRowRange = null;
    if (prevCount > 0) {
      prevRowRange = table.rows.getItemAt(prevCount - 1).getRange();
      prevRowRange.load(['formulas']);
      await context.sync();
    }

    const prevFormulas = prevRowRange ? prevRowRange.formulas[0] || [] : [];
    const formulaColIndices = [];

    const insertValues = columns.map((col, idx) => {
      const hasLiveFormula =
        col.isFormula ||
        (typeof prevFormulas[idx] === 'string' && prevFormulas[idx].startsWith('='));
      if (hasLiveFormula) {
        formulaColIndices.push(idx);
        return '';
      }
      return toExcelCellValue(payload[idx], col);
    });

    const addedRow = table.rows.add(null, [insertValues]);

    // Copiar fórmulas desde la fila anterior (Excel ajusta referencias relativas automáticamente)
    if (prevRowRange && formulaColIndices.length > 0) {
      const addedRange = addedRow.getRange();
      for (const colIdx of formulaColIndices) {
        addedRange
          .getCell(0, colIdx)
          .copyFrom(prevRowRange.getCell(0, colIdx), Excel.RangeCopyType.formulas);
      }
    }

    await context.sync();
  });
}

/**
 * Hito 2.3 — Actualiza una fila existente verificando primero que el ID coincida
 * en Excel y omitiendo estrictamente todas las columnas con fórmulas.
 */
export async function updateTableRow(tableName, rowIndex, expectedId, columns, payload) {
  return Excel.run(async (context) => {
    const table = context.workbook.tables.getItem(tableName);
    const rowRange = table.rows.getItemAt(rowIndex).getRange();
    rowRange.load(['values', 'formulas']);
    await context.sync();

    const actualId = String(rowRange.values[0]?.[0] ?? '');
    if (actualId !== String(expectedId ?? '')) {
      throw new Error(
        `El ID de la fila cambió en Excel (esperado: "${expectedId}", actual: "${actualId}"). Refresca la tabla antes de editar.`
      );
    }

    const liveFormulas = rowRange.formulas[0] || [];
    for (const [idxStr, rawVal] of Object.entries(payload)) {
      const colIdx = Number(idxStr);
      const col = columns[colIdx];
      if (!col || col.isId || col.isFormula) continue;
      if (typeof liveFormulas[colIdx] === 'string' && liveFormulas[colIdx].startsWith('=')) {
        continue; // Protección adicional contra sobrescritura de fórmulas
      }
      rowRange.getCell(0, colIdx).values = [[toExcelCellValue(rawVal, col)]];
    }

    await context.sync();
  });
}

/**
 * Hito 2.3 — Elimina una fila de Excel verificando previamente que su ID coincida.
 */
export async function deleteTableRow(tableName, rowIndex, expectedId) {
  return Excel.run(async (context) => {
    const table = context.workbook.tables.getItem(tableName);
    const targetRow = table.rows.getItemAt(rowIndex);
    const idCell = targetRow.getRange().getCell(0, 0);
    idCell.load(['values']);
    await context.sync();

    const actualId = String(idCell.values[0]?.[0] ?? '');
    if (actualId !== String(expectedId ?? '')) {
      throw new Error(
        `El ID de la fila cambió en Excel (esperado: "${expectedId}", actual: "${actualId}"). Refresca la tabla antes de eliminar.`
      );
    }

    targetRow.delete();
    await context.sync();
  });
}

const VALID_TABLE_NAME_REGEX = /^[A-Za-z_][A-Za-z0-9_.]*$/;

/**
 * Genera un nombre único y válido (<= 31 caracteres) para hoja y tabla de Excel.
 */
function buildUniqueExcelName(baseName, existingLowerSet) {
  const clean = String(baseName || '').trim().slice(0, 31);
  if (!VALID_TABLE_NAME_REGEX.test(clean)) {
    throw new Error(
      'Nombre inválido para tabla de Excel. Usa solo letras, números, "_" o "." iniciando con letra o "_".'
    );
  }
  if (!existingLowerSet.has(clean.toLowerCase())) {
    return clean;
  }
  for (let n = 2; n < 100; n++) {
    const suffix = `_${n}`;
    const candidate = `${clean.slice(0, 31 - suffix.length)}${suffix}`;
    if (!existingLowerSet.has(candidate.toLowerCase())) {
      return candidate;
    }
  }
  throw new Error('No se pudo generar un nombre único para la nueva vista.');
}

/**
 * Hito 2.4 — Crea una nueva hoja y tabla ejecutiva en Excel con los registros
 * filtrados y columnas visibles actuales (2 context.sync() fijos).
 */
export async function saveExecutiveView({ viewName, visibleColumns, rows }) {
  if (!Array.isArray(visibleColumns) || visibleColumns.length === 0) {
    throw new Error('Debe haber al menos una columna visible para guardar la vista.');
  }

  return Excel.run(async (context) => {
    // Sync #1: verificar nombres existentes de hojas y tablas para evitar colisiones
    context.workbook.worksheets.load(['items/name']);
    context.workbook.tables.load(['items/name']);
    await context.sync();

    const existingNames = new Set([
      ...context.workbook.worksheets.items.map((w) => w.name.toLowerCase()),
      ...context.workbook.tables.items.map((t) => t.name.toLowerCase())
    ]);

    const finalName = buildUniqueExcelName(viewName, existingNames);
    const sheet = context.workbook.worksheets.add(finalName);

    const headerRow = visibleColumns.map((col) => col.name);
    const dataRows = rows.map((row) =>
      visibleColumns.map((col) => {
        const val = row.values[col.index];
        return val === null || val === undefined ? '' : val;
      })
    );

    const matrix = [headerRow, ...dataRows];
    const totalRows = matrix.length;
    const totalCols = visibleColumns.length;

    const fullRange = sheet.getRangeByIndexes(0, 0, totalRows, totalCols);
    fullRange.values = matrix;

    // Conservar formatos numéricos originales (moneda, porcentaje, fecha)
    if (dataRows.length > 0) {
      const formatRow = visibleColumns.map((col) => col.numberFormat || 'General');
      const formatsMatrix = Array.from({ length: dataRows.length }, () => formatRow);
      const bodyRange = sheet.getRangeByIndexes(1, 0, dataRows.length, totalCols);
      bodyRange.numberFormat = formatsMatrix;
    }

    // Convertir a Tabla nativa de Excel con estilo corporativo INTEF
    const newTable = sheet.tables.add(fullRange, true);
    newTable.name = finalName;
    newTable.style = 'TableStyleMedium2';

    const headerRange = sheet.getRangeByIndexes(0, 0, 1, totalCols);
    headerRange.format.fill.color = '#0C2340';
    headerRange.format.font.color = '#FFFFFF';
    headerRange.format.font.bold = true;

    fullRange.format.autofitColumns();
    sheet.activate();

    // Sync #2: aplicar creación y formato en un único lote
    await context.sync();

    return {
      sheetName: finalName,
      tableName: finalName,
      rowCount: dataRows.length
    };
  });
}
