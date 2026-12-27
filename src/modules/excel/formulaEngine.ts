import { HyperFormula, DetailedCellError } from 'hyperformula';
import { ExcelWorkbookData } from '../../types/office';
import { cellKey, formatExcelValue } from './excelModel';

export interface EvaluatedCell {
  value: string | number | boolean | null;
  display: string;
  isError: boolean;
}

export type EvaluatedWorkbookMap = Record<string, Record<string, EvaluatedCell>>;

function normalizeSheetReferences(formula: string): string {
  // HyperFormula requires single quotes around sheet names containing non-ASCII / spaces (e.g., =月度預算表!C10 -> ='月度預算表'!C10)
  return formula.replace(
    /(^|[=+\-*/,(:\s])([^\s'=+\-*/,():!]*[^\x00-\x7F][^\s'=+\-*/,():!]*)!/g,
    "$1'$2'!"
  );
}

function parseRawForEngine(raw: string): string | number | boolean | null {
  if (raw === '' || raw === null || raw === undefined) return null;
  if (raw.startsWith('=')) return normalizeSheetReferences(raw);
  const upper = raw.trim().toUpperCase();
  if (upper === 'TRUE') return true;
  if (upper === 'FALSE') return false;
  // Numeric check (strip commas if clean number)
  const cleaned = raw.trim().replace(/,/g, '');
  if (/^-?\d+(\.\d+)?$/.test(cleaned)) {
    const n = Number(cleaned);
    if (Number.isFinite(n)) return n;
  }
  // Percentage input like "12.5%"
  if (/^-?\d+(\.\d+)?%$/.test(cleaned)) {
    const n = parseFloat(cleaned) / 100;
    if (Number.isFinite(n)) return n;
  }
  return raw;
}

/**
 * Evaluates all formulas across all sheets in the workbook using HyperFormula (380+ Excel functions).
 */
export function evaluateWorkbook(workbook: ExcelWorkbookData): EvaluatedWorkbookMap {
  const sheetsInput: Record<string, (string | number | boolean | null)[][]> = {};

  for (const sheet of workbook.sheets) {
    // Determine active bounding box so HyperFormula runs blazing fast
    let maxR = 1;
    let maxC = 1;
    for (const k of Object.keys(sheet.cells)) {
      const [rStr, cStr] = k.split(',');
      const r = parseInt(rStr, 10);
      const c = parseInt(cStr, 10);
      if (r + 1 > maxR) maxR = r + 1;
      if (c + 1 > maxC) maxC = c + 1;
    }

    const matrix: (string | number | boolean | null)[][] = Array.from({ length: maxR }, () =>
      Array.from({ length: maxC }, () => null)
    );

    for (const [k, cell] of Object.entries(sheet.cells)) {
      const [rStr, cStr] = k.split(',');
      const r = parseInt(rStr, 10);
      const c = parseInt(cStr, 10);
      if (r >= 0 && r < maxR && c >= 0 && c < maxC) {
        matrix[r][c] = parseRawForEngine(cell.raw);
      }
    }

    sheetsInput[sheet.name] = matrix;
  }

  let hf: HyperFormula | null = null;
  const result: EvaluatedWorkbookMap = {};

  try {
    hf = HyperFormula.buildFromSheets(sheetsInput, {
      licenseKey: 'gpl-v3',
      precisionRounding: 10,
    });

    for (const sheet of workbook.sheets) {
      const sheetId = hf.getSheetId(sheet.name);
      const sheetMap: Record<string, EvaluatedCell> = {};

      for (const [k, cell] of Object.entries(sheet.cells)) {
        const [rStr, cStr] = k.split(',');
        const r = parseInt(rStr, 10);
        const c = parseInt(cStr, 10);

        if (sheetId === undefined) {
          sheetMap[k] = {
            value: cell.raw,
            display: cell.raw,
            isError: false,
          };
          continue;
        }

        const val = hf.getCellValue({ sheet: sheetId, row: r, col: c });
        if (val instanceof DetailedCellError) {
          sheetMap[k] = {
            value: val.value,
            display: val.value || '#ERROR!',
            isError: true,
          };
        } else {
          const scalar =
            val === null || val === undefined
              ? null
              : typeof val === 'number' || typeof val === 'boolean' || typeof val === 'string'
                ? val
                : String(val);
          sheetMap[k] = {
            value: scalar,
            display: formatExcelValue(scalar, cell.style?.numFmt),
            isError: false,
          };
        }
      }

      result[sheet.id] = sheetMap;
    }
  } catch {
    // Graceful fallback if sheet names collide or malformed
    for (const sheet of workbook.sheets) {
      const sheetMap: Record<string, EvaluatedCell> = {};
      for (const [k, cell] of Object.entries(sheet.cells)) {
        const parsed = parseRawForEngine(cell.raw);
        sheetMap[k] = {
          value: parsed,
          display: formatExcelValue(parsed, cell.style?.numFmt),
          isError: false,
        };
      }
      result[sheet.id] = sheetMap;
    }
  } finally {
    if (hf) {
      try {
        hf.destroy();
      } catch {
        // ignore
      }
    }
  }

  return result;
}

export function getEvaluatedCell(
  evaluated: EvaluatedWorkbookMap,
  sheetId: string,
  r: number,
  c: number
): EvaluatedCell | undefined {
  return evaluated[sheetId]?.[cellKey(r, c)];
}
