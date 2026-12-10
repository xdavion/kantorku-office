import XLSX from 'xlsx-js-style';
import { CellData, CellStyle, SheetData, WorkbookModel } from '../types/office';
import { base64ToUint8Array, parseCellKey, toCellKey, uid } from '../utils/fileHelpers';
import { evaluateCellValue, formatCellDisplay } from './excelFormula';

const MIN_ROWS = 40;
const MIN_COLS = 14;

function normalizeHex(rgb?: string): string | undefined {
  if (!rgb) return undefined;
  const clean = rgb.replace(/^#/, '').trim();
  if (clean.length === 8) return `#${clean.slice(2)}`;
  if (clean.length === 6) return `#${clean}`;
  return undefined;
}

function detectFormat(numFmt?: string): CellStyle['format'] {
  if (!numFmt) return 'general';
  if (numFmt.includes('%')) return 'percent';
  if (numFmt.includes('Rp') || numFmt.includes('$') || numFmt.includes('IDR')) return 'currency';
  if (numFmt.includes('#,##0')) return 'number';
  return 'general';
}

export function importExcelFromBase64(base64: string, filename: string): WorkbookModel {
  const bytes = base64ToUint8Array(base64);
  const lower = filename.toLowerCase();

  let wb: XLSX.WorkBook;
  if (lower.endsWith('.csv')) {
    const text = new TextDecoder('utf-8').decode(bytes);
    wb = XLSX.read(text, { type: 'string' });
  } else {
    wb = XLSX.read(bytes, { type: 'array', cellStyles: true, cellFormula: true });
  }

  const sheets: SheetData[] = wb.SheetNames.map((sheetName) => {
    const ws = wb.Sheets[sheetName];
    const cells: Record<string, CellData> = {};
    const colWidths: Record<number, number> = {};
    let maxRow = MIN_ROWS;
    let maxCol = MIN_COLS;

    if (ws && ws['!ref']) {
      const range = XLSX.utils.decode_range(ws['!ref']);
      maxRow = Math.max(MIN_ROWS, range.e.r + 12);
      maxCol = Math.max(MIN_COLS, range.e.c + 5);
    }

    if (ws && Array.isArray(ws['!cols'])) {
      ws['!cols'].forEach((colInfo: { wch?: number; wpx?: number } | undefined, idx: number) => {
        if (colInfo?.wpx) colWidths[idx] = Math.min(280, Math.max(64, colInfo.wpx));
        else if (colInfo?.wch) colWidths[idx] = Math.min(280, Math.max(64, Math.round(colInfo.wch * 8.5)));
      });
    }

    if (ws) {
      for (const key of Object.keys(ws)) {
        if (key.startsWith('!')) continue;
        const parsed = parseCellKey(key);
        if (!parsed) continue;
        const rawCell = ws[key] as {
          v?: unknown;
          f?: string;
          z?: string;
          s?: {
            font?: { bold?: boolean; italic?: boolean; underline?: boolean; color?: { rgb?: string } };
            fill?: { fgColor?: { rgb?: string }; bgColor?: { rgb?: string } };
            alignment?: { horizontal?: string };
          };
        };

        const rawValue = rawCell.f
          ? `=${rawCell.f}`
          : rawCell.v !== undefined && rawCell.v !== null
            ? String(rawCell.v)
            : '';

        const style: CellStyle = {};
        if (rawCell.s?.font?.bold) style.bold = true;
        if (rawCell.s?.font?.italic) style.italic = true;
        if (rawCell.s?.font?.underline) style.underline = true;
        const fontColor = normalizeHex(rawCell.s?.font?.color?.rgb);
        if (fontColor) style.color = fontColor;
        const fillBg = normalizeHex(rawCell.s?.fill?.fgColor?.rgb);
        if (fillBg && fillBg.toUpperCase() !== '#FFFFFF' && fillBg.toUpperCase() !== '#000000') {
          style.bg = fillBg;
        }
        const hAlign = rawCell.s?.alignment?.horizontal;
        if (hAlign === 'left' || hAlign === 'center' || hAlign === 'right') {
          style.align = hAlign;
        }
        const fmt = detectFormat(rawCell.z);
        if (fmt && fmt !== 'general') style.format = fmt;

        if (rawValue !== '' || Object.keys(style).length > 0) {
          cells[key.toUpperCase()] = {
            raw: rawValue,
            style: Object.keys(style).length > 0 ? style : undefined,
          };
        }
      }
    }

    return {
      id: uid('sheet'),
      name: sheetName,
      cells,
      colWidths,
      rowCount: maxRow,
      colCount: maxCol,
    };
  });

  if (sheets.length === 0) {
    sheets.push({
      id: uid('sheet'),
      name: 'Sheet1',
      cells: {},
      colWidths: {},
      rowCount: MIN_ROWS,
      colCount: MIN_COLS,
    });
  }

  return { sheets, activeSheetIndex: 0 };
}

export function exportExcelToBase64(workbook: WorkbookModel): string {
  const wb = XLSX.utils.book_new();

  workbook.sheets.forEach((sheet, sheetIdx) => {
    const ws: XLSX.WorkSheet = {};
    let maxR = 0;
    let maxC = 0;

    for (const [key, cell] of Object.entries(sheet.cells)) {
      const parsed = parseCellKey(key);
      if (!parsed) continue;
      const raw = cell.raw ?? '';
      const hasStyle = Boolean(cell.style && Object.keys(cell.style).length > 0);
      if (raw === '' && !hasStyle) continue;

      maxR = Math.max(maxR, parsed.row);
      maxC = Math.max(maxC, parsed.col);

      const evaluated = evaluateCellValue(workbook, sheetIdx, key);
      const outCell: Record<string, unknown> = {};

      if (raw.startsWith('=')) {
        outCell.f = raw.slice(1);
        if (typeof evaluated === 'number') {
          outCell.t = 'n';
          outCell.v = evaluated;
        } else if (typeof evaluated === 'boolean') {
          outCell.t = 'b';
          outCell.v = evaluated;
        } else {
          outCell.t = 's';
          outCell.v = String(evaluated);
        }
      } else if (typeof evaluated === 'number') {
        outCell.t = 'n';
        outCell.v = evaluated;
      } else if (typeof evaluated === 'boolean') {
        outCell.t = 'b';
        outCell.v = evaluated;
      } else {
        outCell.t = 's';
        outCell.v = raw;
      }

      if (cell.style) {
        const s: Record<string, unknown> = {};
        const font: Record<string, unknown> = { name: 'Calibri', sz: 11 };
        if (cell.style.bold) font.bold = true;
        if (cell.style.italic) font.italic = true;
        if (cell.style.underline) font.underline = true;
        if (cell.style.color) font.color = { rgb: cell.style.color.replace('#', '').toUpperCase() };
        s.font = font;

        if (cell.style.bg) {
          s.fill = {
            patternType: 'solid',
            fgColor: { rgb: cell.style.bg.replace('#', '').toUpperCase() },
          };
        }
        if (cell.style.align) {
          s.alignment = { horizontal: cell.style.align, vertical: 'center' };
        }
        if (cell.style.format === 'currency') {
          outCell.z = '"Rp" #,##0';
          s.numFmt = '"Rp" #,##0';
        } else if (cell.style.format === 'percent') {
          outCell.z = '0.0%';
          s.numFmt = '0.0%';
        } else if (cell.style.format === 'number') {
          outCell.z = '#,##0.00';
          s.numFmt = '#,##0.00';
        }
        outCell.s = s;
      }

      ws[key] = outCell;
    }

    ws['!ref'] = XLSX.utils.encode_range({
      s: { r: 0, c: 0 },
      e: { r: Math.max(maxR, 1), c: Math.max(maxC, 1) },
    });

    const cols: { wpx: number }[] = [];
    for (let c = 0; c <= Math.max(maxC, 6); c++) {
      cols.push({ wpx: sheet.colWidths[c] || 105 });
    }
    ws['!cols'] = cols;

    XLSX.utils.book_append_sheet(wb, ws, sheet.name.slice(0, 31) || `Sheet${sheetIdx + 1}`);
  });

  return XLSX.write(wb, { type: 'base64', bookType: 'xlsx' }) as string;
}

export function exportSheetToCsv(workbook: WorkbookModel, sheetIndex: number): string {
  const sheet = workbook.sheets[sheetIndex];
  if (!sheet) return '';
  let maxR = 0;
  let maxC = 0;
  for (const key of Object.keys(sheet.cells)) {
    const p = parseCellKey(key);
    if (p) {
      maxR = Math.max(maxR, p.row);
      maxC = Math.max(maxC, p.col);
    }
  }
  const lines: string[] = [];
  for (let r = 0; r <= maxR; r++) {
    const rowVals: string[] = [];
    for (let c = 0; c <= maxC; c++) {
      const k = toCellKey(c, r);
      const val = evaluateCellValue(workbook, sheetIndex, k);
      const text = formatCellDisplay(val, sheet.cells[k]?.style);
      const escaped = /[",\n]/.test(text) ? `"${text.replace(/"/g, '""')}"` : text;
      rowVals.push(escaped);
    }
    lines.push(rowVals.join(','));
  }
  return lines.join('\r\n');
}
