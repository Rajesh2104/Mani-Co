import ExcelJS from 'exceljs';
import {
  formatCellRef,
  parseCellRef,
  normalizeRawInput,
  evaluateCellDisplay,
} from '../shared/excelUtils.js';

function sanitizeSheetName(name, existingNames) {
  let clean = String(name || 'Sheet')
    .replace(/[\\/*?:\[\]]/g, '_')
    .trim()
    .slice(0, 31);
  if (!clean) clean = 'Sheet';
  let candidate = clean;
  let counter = 2;
  while (existingNames.has(candidate.toLowerCase())) {
    const suffix = `_${counter++}`;
    candidate = `${clean.slice(0, 31 - suffix.length)}${suffix}`;
  }
  existingNames.add(candidate.toLowerCase());
  return candidate;
}

function extractExcelCellValue(cell) {
  const val = cell.value;
  if (val === null || val === undefined) return '';

  if (val instanceof Date) {
    const hasTime =
      val.getUTCHours() !== 0 ||
      val.getUTCMinutes() !== 0 ||
      val.getUTCSeconds() !== 0;
    return hasTime ? val.toISOString() : val.toISOString().slice(0, 10);
  }

  if (typeof val === 'object') {
    if ('formula' in val && val.formula) {
      return `=${val.formula}`;
    }
    if ('sharedFormula' in val) {
      if (cell.formula) return `=${cell.formula}`;
      if (val.result !== undefined && val.result !== null) return val.result;
      return '';
    }
    if ('richText' in val && Array.isArray(val.richText)) {
      return val.richText.map((part) => part.text || '').join('');
    }
    if ('text' in val) {
      return String(val.text ?? '');
    }
    if ('hyperlink' in val) {
      return String(val.text || val.hyperlink || '');
    }
    if ('error' in val) {
      return String(val.error || '#ERROR!');
    }
    if ('result' in val && val.result !== undefined) {
      return val.result;
    }
    return String(cell.text ?? '');
  }

  return val;
}

function parseCsvText(csvText) {
  const text = String(csvText || '').replace(/^\uFEFF/, '');
  const rows = [];
  let row = [];
  let field = '';
  let inQuotes = false;

  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (inQuotes) {
      if (ch === '"') {
        if (text[i + 1] === '"') {
          field += '"';
          i++;
        } else {
          inQuotes = false;
        }
      } else {
        field += ch;
      }
    } else if (ch === '"') {
      inQuotes = true;
    } else if (ch === ',') {
      row.push(field);
      field = '';
    } else if (ch === '\r' || ch === '\n') {
      if (ch === '\r' && text[i + 1] === '\n') i++;
      row.push(field);
      rows.push(row);
      row = [];
      field = '';
    } else {
      field += ch;
    }
  }
  if (field.length > 0 || row.length > 0) {
    row.push(field);
    rows.push(row);
  }
  return rows;
}

export async function parseUploadedSpreadsheet(buffer, filename, authorMeta) {
  const ext = String(filename || '').toLowerCase().split('.').pop();
  const timestamp = authorMeta.editedAt || new Date().toISOString();

  if (ext === 'csv') {
    const rows = parseCsvText(buffer.toString('utf8'));
    const cells = {};
    rows.forEach((cols, rIdx) => {
      cols.forEach((raw, cIdx) => {
        const val = normalizeRawInput(raw);
        if (val !== '') {
          const ref = formatCellRef(cIdx, rIdx);
          cells[ref] = {
            v: val,
            editedBy: authorMeta.userId,
            editedByName: authorMeta.displayName,
            editedAt: timestamp,
            versionNum: 1,
          };
        }
      });
    });

    return {
      sheets: [
        {
          id: 'sheet-1',
          name: 'Sheet1',
          colWidths: {},
          cells,
        },
      ],
    };
  }

  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(buffer);

  if (!workbook.worksheets || workbook.worksheets.length === 0) {
    return {
      sheets: [{ id: 'sheet-1', name: 'Sheet1', colWidths: {}, cells: {} }],
    };
  }

  const sheets = workbook.worksheets.map((ws, idx) => {
    const colWidths = {};
    if (ws.columns) {
      ws.columns.forEach((col, cIdx) => {
        if (col && col.width) {
          colWidths[cIdx] = Math.max(85, Math.min(360, Math.round(col.width * 8.2)));
        }
      });
    }

    const cells = {};
    ws.eachRow({ includeEmpty: false }, (row, rowNumber) => {
      row.eachCell({ includeEmpty: false }, (cell, colNumber) => {
        const extracted = extractExcelCellValue(cell);
        const normalized = normalizeRawInput(extracted);
        if (normalized !== '') {
          const ref = formatCellRef(colNumber - 1, rowNumber - 1);
          cells[ref] = {
            v: normalized,
            editedBy: authorMeta.userId,
            editedByName: authorMeta.displayName,
            editedAt: timestamp,
            versionNum: 1,
          };
        }
      });
    });

    return {
      id: `sheet-${idx + 1}`,
      name: ws.name || `Sheet${idx + 1}`,
      colWidths,
      cells,
    };
  });

  return { sheets };
}

export async function exportSnapshotToXlsx(snapshot, options = {}) {
  const { includeHighlights = false, diffBySheet = {} } = options;
  const wb = new ExcelJS.Workbook();
  wb.creator = 'SheetVault Excel Manager';
  wb.created = new Date();

  const usedNames = new Set();
  const sheets = snapshot?.sheets?.length
    ? snapshot.sheets
    : [{ id: 'sheet-1', name: 'Sheet1', colWidths: {}, cells: {} }];

  for (const sheet of sheets) {
    const wsName = sanitizeSheetName(sheet.name, usedNames);
    const ws = wb.addWorksheet(wsName);

    const sheetDiff = diffBySheet[sheet.name] || {};
    const allRefs = new Set([
      ...Object.keys(sheet.cells || {}),
      ...(includeHighlights ? Object.keys(sheetDiff) : []),
    ]);

    let maxCol = 0;
    for (const ref of allRefs) {
      const parsed = parseCellRef(ref);
      if (parsed && parsed.colIdx > maxCol) maxCol = parsed.colIdx;
    }

    for (let c = 0; c <= maxCol; c++) {
      const px = sheet.colWidths?.[c];
      if (px) {
        ws.getColumn(c + 1).width = Math.max(10, Math.round(px / 8.2));
      } else {
        ws.getColumn(c + 1).width = 16;
      }
    }

    for (const ref of allRefs) {
      const parsed = parseCellRef(ref);
      if (!parsed) continue;

      const cellObj = sheet.cells?.[ref];
      const xlCell = ws.getCell(parsed.rowNum, parsed.colIdx + 1);
      const raw = cellObj?.v;

      if (raw !== undefined && raw !== null && raw !== '') {
        if (typeof raw === 'string' && raw.startsWith('=')) {
          const computed = evaluateCellDisplay(sheet, ref);
          xlCell.value = {
            formula: raw.slice(1),
            result: typeof computed === 'number' || typeof computed === 'string' ? computed : undefined,
          };
        } else {
          xlCell.value = raw;
        }
      } else {
        xlCell.value = null;
      }

      const diffEntry = includeHighlights ? sheetDiff[ref] : null;
      if (diffEntry) {
        const styleMap = {
          modified: { fill: 'FFFEF3C7', border: 'FFD97706' },
          added: { fill: 'FFD1FAE5', border: 'FF059669' },
          deleted: { fill: 'FFFFE4E6', border: 'FFE11D48' },
        };
        const colors = styleMap[diffEntry.changeType] || styleMap.modified;
        xlCell.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: colors.fill },
        };
        xlCell.border = {
          top: { style: 'thin', color: { argb: colors.border } },
          left: { style: 'medium', color: { argb: colors.border } },
          bottom: { style: 'thin', color: { argb: colors.border } },
          right: { style: 'thin', color: { argb: colors.border } },
        };
        xlCell.note = {
          texts: [
            {
              font: { bold: true, size: 10 },
              text: `[${diffEntry.changeType.toUpperCase()}] ${ref}\n`,
            },
            {
              font: { size: 9 },
              text: `Old: ${diffEntry.oldValue ?? '(empty)'}\nNew: ${diffEntry.newValue ?? '(empty)'}\nEdited by: ${diffEntry.editedBy} (${diffEntry.editedByName})\nTime: ${diffEntry.editedAt}`,
            },
          ],
        };
      }
    }
  }

  return wb.xlsx.writeBuffer();
}
