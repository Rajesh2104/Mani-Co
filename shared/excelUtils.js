/**
 * Shared Excel cell reference, formula evaluation, and version diff utilities
 * used identically on both the Node.js backend and React frontend.
 */

export function colIndexToLetter(index) {
  let col = '';
  let n = index;
  while (n >= 0) {
    col = String.fromCharCode((n % 26) + 65) + col;
    n = Math.floor(n / 26) - 1;
  }
  return col;
}

export function letterToColIndex(letters) {
  const upper = String(letters).toUpperCase();
  let result = 0;
  for (let i = 0; i < upper.length; i++) {
    result = result * 26 + (upper.charCodeAt(i) - 64);
  }
  return result - 1;
}

export function formatCellRef(colIdx, rowIdx) {
  return `${colIndexToLetter(colIdx)}${rowIdx + 1}`;
}

export function parseCellRef(ref) {
  const match = /^([A-Za-z]+)(\d+)$/.exec(String(ref).trim());
  if (!match) return null;
  const colLetter = match[1].toUpperCase();
  const rowNum = Number.parseInt(match[2], 10);
  if (rowNum < 1) return null;
  return {
    colLetter,
    rowNum,
    colIdx: letterToColIndex(colLetter),
    rowIdx: rowNum - 1,
    ref: `${colLetter}${rowNum}`,
  };
}

export function normalizeRawInput(input) {
  if (input === null || input === undefined) return '';
  if (typeof input === 'number') {
    return Number.isFinite(input) ? input : '';
  }
  if (typeof input === 'boolean') return input;
  const str = String(input);
  if (str === '') return '';
  if (str.startsWith('=')) return str;
  // Convert clean numbers (excluding leading zeros like "007" or huge integers)
  if (/^-?(0|[1-9]\d*)(\.\d+)?$/.test(str) && str.length <= 15) {
    const num = Number(str);
    if (Number.isFinite(num)) return num;
  }
  return str;
}

export function cellValuesEqual(a, b) {
  const va = a === null || a === undefined ? '' : a;
  const vb = b === null || b === undefined ? '' : b;
  return String(va) === String(vb);
}

/**
 * Expands an Excel range like "A1:C3" into cell refs.
 */
export function expandRange(startRef, endRef, maxCells = 5000) {
  const start = parseCellRef(startRef);
  const end = parseCellRef(endRef);
  if (!start || !end) return [];
  const r1 = Math.min(start.rowIdx, end.rowIdx);
  const r2 = Math.max(start.rowIdx, end.rowIdx);
  const c1 = Math.min(start.colIdx, end.colIdx);
  const c2 = Math.max(start.colIdx, end.colIdx);
  const refs = [];
  for (let r = r1; r <= r2; r++) {
    for (let c = c1; c <= c2; c++) {
      refs.push(formatCellRef(c, r));
      if (refs.length >= maxCells) return refs;
    }
  }
  return refs;
}

/**
 * Safe lightweight formula evaluator supporting SUM, AVERAGE, AVG, MIN, MAX, COUNT, COUNTA,
 * IF, ROUND, ABS, CONCAT and basic arithmetic expressions (+, -, *, /, parentheses)
 * with cell and range references.
 */
export function evaluateCellDisplay(sheet, ref, visited = new Set()) {
  const cell = sheet?.cells?.[ref];
  if (!cell || cell.v === null || cell.v === undefined || cell.v === '') return '';
  const raw = cell.v;
  if (typeof raw !== 'string' || !raw.startsWith('=')) return raw;
  if (visited.has(ref)) return '#CYCLE!';

  const nextVisited = new Set(visited);
  nextVisited.add(ref);

  const getNumericVal = (targetRef) => {
    const val = evaluateCellDisplay(sheet, targetRef.toUpperCase(), nextVisited);
    if (val === '' || val === null || val === undefined) return null;
    const n = Number(val);
    return Number.isFinite(n) ? n : null;
  };

  const getRawVal = (targetRef) => {
    return evaluateCellDisplay(sheet, targetRef.toUpperCase(), nextVisited);
  };

  try {
    let expr = raw.slice(1).trim();
    if (!expr) return '';

    // Resolve function calls recursively from innermost out
    const fnRegex = /\b(SUM|AVERAGE|AVG|MIN|MAX|COUNT|COUNTA|ROUND|ABS|CONCAT|IF)\s*\(([^()]*)\)/gi;
    let guard = 0;
    while (fnRegex.test(expr) && guard < 25) {
      guard++;
      expr = expr.replace(fnRegex, (_, fnName, argStr) => {
        const fn = fnName.toUpperCase();
        const args = argStr.split(',').map((s) => s.trim()).filter((s) => s.length > 0);

        if (fn === 'IF') {
          if (args.length < 2) return '0';
          const cond = evaluateArithmetic(args[0], getNumericVal, getRawVal);
          const truthy = Boolean(cond) && cond !== '0' && cond !== 'false';
          return truthy ? (args[1] ?? '0') : (args[2] ?? '0');
        }

        if (fn === 'CONCAT') {
          const joined = args
            .map((a) => {
              if (/^".*"$/.test(a) || /^'.*'$/.test(a)) return a.slice(1, -1);
              if (/^[A-Za-z]+\d+$/.test(a)) return String(getRawVal(a));
              return a;
            })
            .join('');
          return JSON.stringify(joined);
        }

        if (fn === 'ABS') {
          const val = evaluateArithmetic(args[0] || '0', getNumericVal, getRawVal);
          return String(Math.abs(Number(val) || 0));
        }

        if (fn === 'ROUND') {
          const val = Number(evaluateArithmetic(args[0] || '0', getNumericVal, getRawVal)) || 0;
          const digits = Number(evaluateArithmetic(args[1] || '0', getNumericVal, getRawVal)) || 0;
          const factor = 10 ** Math.max(0, Math.min(10, Math.trunc(digits)));
          return String(Math.round(val * factor) / factor);
        }

        // Aggregate functions over numbers/ranges
        const nums = [];
        const nonEmpty = [];
        for (const arg of args) {
          const rangeMatch = /^([A-Za-z]+\d+)\s*:\s*([A-Za-z]+\d+)$/.exec(arg);
          if (rangeMatch) {
            const refs = expandRange(rangeMatch[1], rangeMatch[2]);
            for (const r of refs) {
              const rawCellVal = getRawVal(r);
              if (rawCellVal !== '' && rawCellVal !== null && rawCellVal !== undefined) {
                nonEmpty.push(rawCellVal);
                const n = Number(rawCellVal);
                if (Number.isFinite(n)) nums.push(n);
              }
            }
          } else if (/^[A-Za-z]+\d+$/.test(arg)) {
            const rawCellVal = getRawVal(arg);
            if (rawCellVal !== '' && rawCellVal !== null && rawCellVal !== undefined) {
              nonEmpty.push(rawCellVal);
              const n = Number(rawCellVal);
              if (Number.isFinite(n)) nums.push(n);
            }
          } else {
            const val = evaluateArithmetic(arg, getNumericVal, getRawVal);
            const n = Number(val);
            if (Number.isFinite(n)) nums.push(n);
          }
        }

        if (fn === 'COUNT') return String(nums.length);
        if (fn === 'COUNTA') return String(nonEmpty.length);
        if (fn === 'SUM') return String(nums.reduce((a, b) => a + b, 0));
        if (fn === 'AVERAGE' || fn === 'AVG') {
          return nums.length ? String(nums.reduce((a, b) => a + b, 0) / nums.length) : '0';
        }
        if (fn === 'MIN') return nums.length ? String(Math.min(...nums)) : '0';
        if (fn === 'MAX') return nums.length ? String(Math.max(...nums)) : '0';
        return '0';
      });
    }

    const result = evaluateArithmetic(expr, getNumericVal, getRawVal);
    if (typeof result === 'number' && !Number.isFinite(result)) return '#DIV/0!';
    return result;
  } catch {
    return '#ERROR!';
  }
}

function evaluateArithmetic(expr, getNumericVal, getRawVal) {
  const trimmed = String(expr).trim();
  if (/^".*"$/.test(trimmed)) return JSON.parse(trimmed);

  // Replace standalone cell refs with values
  const substituted = trimmed.replace(/\b([A-Za-z]+\d+)\b/g, (m) => {
    const raw = getRawVal(m);
    if (raw === '' || raw === null || raw === undefined) return '0';
    const n = Number(raw);
    if (Number.isFinite(n)) return String(n);
    return JSON.stringify(String(raw));
  });

  // Allow safe arithmetic / comparison tokens only (no arbitrary JS identifiers)
  const strippedStrings = substituted.replace(/"([^"\\]|\\.)*"/g, '0');
  if (!/^[\d\s+\-*/().,<>=!&|]+$/.test(strippedStrings)) {
    return trimmed;
  }

  // Convert single '=' comparison (not <=, >=, !=, ==) into '==='
  const jsExpr = substituted.replace(/(?<![<>!=])=(?!=)/g, '===');
  // eslint-disable-next-line no-new-func
  const val = Function(`"use strict"; return (${jsExpr});`)();
  if (typeof val === 'number') {
    return Math.round(val * 1e10) / 1e10;
  }
  return val;
}

/**
 * Computes all cell-level differences between baseSnapshot and targetSnapshot.
 */
export function computeWorkbookDiff(baseSnapshot, targetSnapshot, fallbackMeta = {}) {
  const baseSheets = baseSnapshot?.sheets || [];
  const targetSheets = targetSnapshot?.sheets || [];

  const bySheet = {};
  const changes = [];
  const stats = { added: 0, modified: 0, deleted: 0, totalChanged: 0 };

  const matchedBaseIds = new Set();

  for (const tSheet of targetSheets) {
    let bSheet = baseSheets.find((s) => s.id && tSheet.id && s.id === tSheet.id);
    if (!bSheet) {
      bSheet = baseSheets.find((s) => !matchedBaseIds.has(s.id || s.name) && s.name === tSheet.name);
    }
    if (bSheet) {
      matchedBaseIds.add(bSheet.id || bSheet.name);
    }

    const bCells = bSheet?.cells || {};
    const tCells = tSheet?.cells || {};
    const allRefs = new Set([...Object.keys(bCells), ...Object.keys(tCells)]);
    const sheetDiff = {};

    for (const ref of allRefs) {
      const bCell = bCells[ref];
      const tCell = tCells[ref];
      const oldVal = bCell?.v ?? '';
      const newVal = tCell?.v ?? '';

      if (cellValuesEqual(oldVal, newVal)) continue;

      let changeType = 'modified';
      if (oldVal === '' && newVal !== '') changeType = 'added';
      else if (oldVal !== '' && newVal === '') changeType = 'deleted';

      stats[changeType]++;
      stats.totalChanged++;

      const parsed = parseCellRef(ref) || { colIdx: 0, rowIdx: 0 };
      const entry = {
        sheetId: tSheet.id,
        sheetName: tSheet.name,
        cellRef: ref,
        rowIdx: parsed.rowIdx,
        colIdx: parsed.colIdx,
        changeType,
        oldValue: oldVal === '' ? null : oldVal,
        newValue: newVal === '' ? null : newVal,
        editedBy: tCell?.editedBy || fallbackMeta.editedBy || 'unknown',
        editedByName: tCell?.editedByName || fallbackMeta.editedByName || 'Unknown',
        editedAt: tCell?.editedAt || fallbackMeta.editedAt || new Date().toISOString(),
      };

      sheetDiff[ref] = entry;
      changes.push(entry);
    }

    bySheet[tSheet.name] = sheetDiff;
  }

  // Handle sheets removed in targetSnapshot
  for (const bSheet of baseSheets) {
    if (matchedBaseIds.has(bSheet.id || bSheet.name)) continue;
    const bCells = bSheet?.cells || {};
    const sheetDiff = {};
    for (const [ref, bCell] of Object.entries(bCells)) {
      if (bCell?.v === '' || bCell?.v === null || bCell?.v === undefined) continue;
      stats.deleted++;
      stats.totalChanged++;
      const parsed = parseCellRef(ref) || { colIdx: 0, rowIdx: 0 };
      const entry = {
        sheetId: bSheet.id,
        sheetName: `${bSheet.name} (Removed)`,
        cellRef: ref,
        rowIdx: parsed.rowIdx,
        colIdx: parsed.colIdx,
        changeType: 'deleted',
        oldValue: bCell.v,
        newValue: null,
        editedBy: fallbackMeta.editedBy || 'unknown',
        editedByName: fallbackMeta.editedByName || 'Unknown',
        editedAt: fallbackMeta.editedAt || new Date().toISOString(),
      };
      sheetDiff[ref] = entry;
      changes.push(entry);
    }
    if (Object.keys(sheetDiff).length > 0) {
      bySheet[`${bSheet.name} (Removed)`] = sheetDiff;
    }
  }

  // Sort changes cleanly by sheet, row, col
  changes.sort((a, b) => {
    if (a.sheetName !== b.sheetName) return a.sheetName.localeCompare(b.sheetName);
    if (a.rowIdx !== b.rowIdx) return a.rowIdx - b.rowIdx;
    return a.colIdx - b.colIdx;
  });

  return { bySheet, changes, stats };
}
