import { ExcelCellData, ExcelSheetData, MergeRange } from '../../types/office';

export const DEFAULT_COL_WIDTH = 104;
export const DEFAULT_ROW_HEIGHT = 25;

export function cellKey(r: number, c: number): string {
  return `${r},${c}`;
}

export function colToLetter(col: number): string {
  let n = col + 1;
  let s = '';
  while (n > 0) {
    const mod = (n - 1) % 26;
    s = String.fromCharCode(65 + mod) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

export function letterToCol(letters: string): number {
  let col = 0;
  const upper = letters.toUpperCase();
  for (let i = 0; i < upper.length; i++) {
    col = col * 26 + (upper.charCodeAt(i) - 64);
  }
  return col - 1;
}

export function coordToA1(r: number, c: number): string {
  return `${colToLetter(c)}${r + 1}`;
}

export function a1ToCoord(ref: string): { r: number; c: number } | null {
  const m = ref.trim().toUpperCase().match(/^\$?([A-Z]+)\$?(\d+)$/);
  if (!m) return null;
  return { r: parseInt(m[2], 10) - 1, c: letterToCol(m[1]) };
}

export function parseA1Range(rangeStr: string): MergeRange | null {
  const parts = rangeStr.trim().split(':');
  const start = a1ToCoord(parts[0]);
  if (!start) return null;
  const end = parts[1] ? a1ToCoord(parts[1]) : start;
  if (!end) return null;
  return {
    sr: Math.min(start.r, end.r),
    sc: Math.min(start.c, end.c),
    er: Math.max(start.r, end.r),
    ec: Math.max(start.c, end.c),
  };
}

export function formatRangeA1(range: MergeRange): string {
  if (range.sr === range.er && range.sc === range.ec) {
    return coordToA1(range.sr, range.sc);
  }
  return `${coordToA1(range.sr, range.sc)}:${coordToA1(range.er, range.ec)}`;
}

export function createBlankSheet(id: string, name: string, rows = 50, cols = 20): ExcelSheetData {
  return {
    id,
    name,
    rowCount: rows,
    colCount: cols,
    cells: {},
    colWidths: {},
    rowHeights: {},
    merges: [],
    frozenRows: 0,
    frozenCols: 0,
    charts: [],
    conditionalRules: [],
  };
}

export function formatExcelValue(
  val: string | number | boolean | null | undefined,
  numFmt?: string
): string {
  if (val === null || val === undefined || val === '') return '';
  if (typeof val === 'boolean') return val ? 'TRUE' : 'FALSE';
  if (typeof val === 'string') return val;
  if (typeof val === 'number') {
    if (!Number.isFinite(val)) return String(val);
    if (!numFmt || numFmt === 'General' || numFmt === '@') {
      // Clean floating precision artifacts like 0.30000000000000004
      const rounded = Math.round(val * 1e10) / 1e10;
      return String(rounded);
    }
    if (numFmt.includes('%')) {
      const decMatch = numFmt.match(/\.([0#]+)/);
      const decimals = decMatch ? decMatch[1].length : 0;
      return `${(val * 100).toFixed(decimals)}%`;
    }
    if (numFmt.includes('NT$') || numFmt.includes('$') || numFmt.includes('¥')) {
      const symbol = numFmt.includes('NT$')
        ? 'NT$'
        : numFmt.includes('¥')
          ? '¥'
          : '$';
      const decMatch = numFmt.match(/\.([0#]+)/);
      const decimals = decMatch ? decMatch[1].length : 0;
      const absFormatted = Math.abs(val).toLocaleString('en-US', {
        minimumFractionDigits: decimals,
        maximumFractionDigits: decimals,
      });
      return val < 0 ? `-${symbol}${absFormatted}` : `${symbol}${absFormatted}`;
    }
    if (numFmt.includes('#,##0')) {
      const decMatch = numFmt.match(/\.([0#]+)/);
      const decimals = decMatch ? decMatch[1].length : 0;
      return val.toLocaleString('en-US', {
        minimumFractionDigits: decimals,
        maximumFractionDigits: decimals,
      });
    }
    if (numFmt.includes('0.0')) {
      const decMatch = numFmt.match(/\.([0#]+)/);
      const decimals = decMatch ? decMatch[1].length : 2;
      return val.toFixed(decimals);
    }
    return String(Math.round(val * 1e10) / 1e10);
  }
  return String(val);
}

export function getMergeInfoForCell(
  merges: MergeRange[],
  r: number,
  c: number
): { role: 'none' | 'anchor' | 'covered'; rowSpan: number; colSpan: number } {
  for (const m of merges) {
    if (r >= m.sr && r <= m.er && c >= m.sc && c <= m.ec) {
      if (r === m.sr && c === m.sc) {
        return {
          role: 'anchor',
          rowSpan: m.er - m.sr + 1,
          colSpan: m.ec - m.sc + 1,
        };
      }
      return { role: 'covered', rowSpan: 1, colSpan: 1 };
    }
  }
  return { role: 'none', rowSpan: 1, colSpan: 1 };
}

export function cloneCell(cell?: ExcelCellData): ExcelCellData {
  if (!cell) return { raw: '' };
  return {
    raw: cell.raw,
    style: cell.style
      ? {
          ...cell.style,
          borders: cell.style.borders ? { ...cell.style.borders } : undefined,
        }
      : undefined,
  };
}
