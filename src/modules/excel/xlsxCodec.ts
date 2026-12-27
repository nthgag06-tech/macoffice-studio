import ExcelJS from 'exceljs';
import {
  BorderEdge,
  BorderStyleKind,
  CellBorders,
  CellStyle,
  ExcelSheetData,
  ExcelWorkbookData,
  MergeRange,
} from '../../types/office';
import { cellKey, createBlankSheet, parseA1Range } from './excelModel';
import { evaluateWorkbook } from './formulaEngine';

function argbToHex(argb?: string): string | undefined {
  if (!argb) return undefined;
  const clean = argb.replace(/^#/, '');
  if (clean.length === 8) return `#${clean.slice(2).toLowerCase()}`;
  if (clean.length === 6) return `#${clean.toLowerCase()}`;
  return undefined;
}

function hexToArgb(hex?: string): string | undefined {
  if (!hex) return undefined;
  const clean = hex.replace(/^#/, '').toUpperCase();
  if (clean.length === 6) return `FF${clean}`;
  if (clean.length === 8) return clean;
  return undefined;
}

function mapExcelBorderStyle(style?: string): BorderStyleKind | undefined {
  if (!style) return undefined;
  if (style === 'medium' || style === 'mediumDashed') return 'medium';
  if (style === 'thick') return 'thick';
  if (style === 'dashed' || style === 'dotted') return 'dashed';
  if (style === 'double') return 'double';
  return 'thin';
}

function parseExcelBorderEdge(edge?: Partial<ExcelJS.Border>): BorderEdge | undefined {
  if (!edge || !edge.style) return undefined;
  const style = mapExcelBorderStyle(edge.style);
  if (!style) return undefined;
  const color = argbToHex(edge.color?.argb) || '#333333';
  return { style, color };
}

/**
 * High-Fidelity OOXML .xlsx Importer via ExcelJS
 * Preserves all sheets, formulas, cached values, fonts, fills, borders, alignments,
 * number formats, merged cells, column widths, row heights, and frozen panes.
 */
export async function importXlsxBuffer(buffer: Uint8Array): Promise<ExcelWorkbookData> {
  const wb = new ExcelJS.Workbook();
  // ExcelJS expects ArrayBuffer or Node Buffer
  const arrayBuffer = buffer.buffer.slice(buffer.byteOffset, buffer.byteOffset + buffer.byteLength);
  await wb.xlsx.load(arrayBuffer as ArrayBuffer);

  const sheets: ExcelSheetData[] = [];

  wb.eachSheet((ws, idx) => {
    const sheetId = `sheet-${idx}-${Date.now()}`;
    const rowCount = Math.max(50, ws.rowCount + 15);
    const colCount = Math.max(20, ws.columnCount + 8);
    const sheet = createBlankSheet(sheetId, ws.name || `工作表${idx}`, rowCount, colCount);

    // Column widths (Excel char width -> CSS px ~ 7.6px per char + padding)
    ws.columns?.forEach((col, cIdx) => {
      if (col && typeof col.width === 'number' && col.width > 0) {
        sheet.colWidths[cIdx] = Math.max(40, Math.min(480, Math.round(col.width * 7.8 + 10)));
      }
    });

    // Frozen panes
    const firstView = ws.views?.[0] as { state?: string; ySplit?: number; xSplit?: number } | undefined;
    if (firstView?.state === 'frozen') {
      sheet.frozenRows = firstView.ySplit || 0;
      sheet.frozenCols = firstView.xSplit || 0;
    }

    // Merged cells
    const modelMerges = (ws.model as { merges?: string[] })?.merges || [];
    for (const mStr of modelMerges) {
      const parsed = parseA1Range(mStr);
      if (parsed) sheet.merges.push(parsed);
    }

    // Rows & cells
    ws.eachRow({ includeEmpty: false }, (row, rowNumber) => {
      const r = rowNumber - 1;
      if (typeof row.height === 'number' && row.height > 0) {
        sheet.rowHeights[r] = Math.max(20, Math.min(240, Math.round(row.height * 1.333)));
      }

      row.eachCell({ includeEmpty: true }, (cell, colNumber) => {
        const c = colNumber - 1;
        let raw = '';

        const v = cell.value;
        if (v !== null && v !== undefined) {
          if (typeof v === 'object') {
            if ('formula' in v && v.formula) {
              raw = v.formula.startsWith('=') ? v.formula : `=${v.formula}`;
            } else if ('sharedFormula' in v && v.sharedFormula) {
              raw = cell.formula ? `=${cell.formula}` : String((v as { result?: unknown }).result ?? '');
            } else if ('richText' in v && Array.isArray(v.richText)) {
              raw = v.richText.map((rt) => rt.text).join('');
            } else if ('text' in v && typeof v.text === 'string') {
              raw = v.text;
            } else if (v instanceof Date) {
              const yyyy = v.getFullYear();
              const mm = String(v.getMonth() + 1).padStart(2, '0');
              const dd = String(v.getDate()).padStart(2, '0');
              raw = `${yyyy}/${mm}/${dd}`;
            } else if ('result' in v && v.result !== undefined) {
              raw = String(v.result);
            }
          } else {
            raw = String(v);
          }
        }

        const style: CellStyle = {};
        if (cell.font) {
          if (cell.font.name) style.fontFamily = cell.font.name;
          if (cell.font.size) style.fontSize = cell.font.size;
          if (cell.font.bold) style.bold = true;
          if (cell.font.italic) style.italic = true;
          if (cell.font.underline) style.underline = true;
          if (cell.font.strike) style.strike = true;
          const color = argbToHex(cell.font.color?.argb);
          if (color) style.color = color;
        }

        if (cell.fill && cell.fill.type === 'pattern' && cell.fill.pattern === 'solid') {
          const bg = argbToHex(cell.fill.fgColor?.argb);
          if (bg && bg !== '#000000') style.bgColor = bg;
        }

        if (cell.alignment) {
          if (
            cell.alignment.horizontal === 'left' ||
            cell.alignment.horizontal === 'center' ||
            cell.alignment.horizontal === 'right'
          ) {
            style.align = cell.alignment.horizontal;
          }
          if (
            cell.alignment.vertical === 'top' ||
            cell.alignment.vertical === 'middle' ||
            cell.alignment.vertical === 'bottom'
          ) {
            style.valign = cell.alignment.vertical;
          }
          if (cell.alignment.wrapText) style.wrapText = true;
        }

        if (cell.numFmt && cell.numFmt !== 'General') {
          style.numFmt = cell.numFmt;
        }

        if (cell.border) {
          const borders: CellBorders = {};
          const top = parseExcelBorderEdge(cell.border.top);
          const right = parseExcelBorderEdge(cell.border.right);
          const bottom = parseExcelBorderEdge(cell.border.bottom);
          const left = parseExcelBorderEdge(cell.border.left);
          if (top) borders.top = top;
          if (right) borders.right = right;
          if (bottom) borders.bottom = bottom;
          if (left) borders.left = left;
          if (Object.keys(borders).length > 0) style.borders = borders;
        }

        if (raw !== '' || Object.keys(style).length > 0) {
          sheet.cells[cellKey(r, c)] = {
            raw,
            style: Object.keys(style).length > 0 ? style : undefined,
          };
        }
      });
    });

    sheets.push(sheet);
  });

  if (sheets.length === 0) {
    sheets.push(createBlankSheet('sheet-1', '工作表1'));
  }

  return {
    sheets,
    activeSheetId: sheets[0].id,
  };
}

/**
 * High-Fidelity OOXML .xlsx Exporter via ExcelJS
 * Exports live formulas WITH pre-computed cached results, exact styling, merges,
 * borders, number formats, column widths, row heights, and frozen panes.
 */
export async function exportExcelToXlsx(workbook: ExcelWorkbookData): Promise<Uint8Array> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'MacOffice Studio';
  wb.created = new Date();
  wb.modified = new Date();

  const evaluated = evaluateWorkbook(workbook);

  for (const sheet of workbook.sheets) {
    const ws = wb.addWorksheet(sheet.name, {
      views:
        sheet.frozenRows > 0 || sheet.frozenCols > 0
          ? [
              {
                state: 'frozen',
                ySplit: sheet.frozenRows,
                xSplit: sheet.frozenCols,
              },
            ]
          : undefined,
    });

    // Apply column widths
    for (const [colIdxStr, widthPx] of Object.entries(sheet.colWidths)) {
      const colNum = parseInt(colIdxStr, 10) + 1;
      if (colNum >= 1) {
        ws.getColumn(colNum).width = Math.max(6, Math.round(((widthPx - 10) / 7.8) * 10) / 10);
      }
    }

    // Apply row heights
    for (const [rowIdxStr, heightPx] of Object.entries(sheet.rowHeights)) {
      const rowNum = parseInt(rowIdxStr, 10) + 1;
      if (rowNum >= 1) {
        ws.getRow(rowNum).height = Math.round((heightPx / 1.333) * 10) / 10;
      }
    }

    // Write cells
    for (const [k, cellData] of Object.entries(sheet.cells)) {
      const [rStr, cStr] = k.split(',');
      const r = parseInt(rStr, 10);
      const c = parseInt(cStr, 10);
      const xCell = ws.getCell(r + 1, c + 1);

      const raw = cellData.raw;
      if (raw.startsWith('=')) {
        const evalCell = evaluated[sheet.id]?.[k];
        xCell.value = {
          formula: raw.slice(1),
          result:
            evalCell && !evalCell.isError && evalCell.value !== null
              ? evalCell.value
              : undefined,
        };
      } else if (raw !== '') {
        const cleaned = raw.trim().replace(/,/g, '');
        if (/^-?\d+(\.\d+)?$/.test(cleaned)) {
          xCell.value = Number(cleaned);
        } else {
          xCell.value = raw;
        }
      }

      const st = cellData.style;
      if (st) {
        xCell.font = {
          name: st.fontFamily || 'PingFang TC',
          size: st.fontSize || 11,
          bold: Boolean(st.bold),
          italic: Boolean(st.italic),
          underline: Boolean(st.underline),
          strike: Boolean(st.strike),
          color: st.color ? { argb: hexToArgb(st.color) } : undefined,
        };

        if (st.bgColor) {
          const argb = hexToArgb(st.bgColor);
          if (argb) {
            xCell.fill = {
              type: 'pattern',
              pattern: 'solid',
              fgColor: { argb },
            };
          }
        }

        if (st.align || st.valign || st.wrapText) {
          xCell.alignment = {
            horizontal: st.align,
            vertical: st.valign || 'middle',
            wrapText: Boolean(st.wrapText),
          };
        }

        if (st.numFmt) {
          xCell.numFmt = st.numFmt;
        }

        if (st.borders) {
          const b: Partial<ExcelJS.Borders> = {};
          (['top', 'right', 'bottom', 'left'] as const).forEach((side) => {
            const edge = st.borders?.[side];
            if (edge) {
              b[side] = {
                style: edge.style as ExcelJS.BorderStyle,
                color: { argb: hexToArgb(edge.color) || 'FF333333' },
              };
            }
          });
          xCell.border = b;
        }
      }
    }

    // Apply merged cells
    for (const m of sheet.merges as MergeRange[]) {
      try {
        ws.mergeCells(m.sr + 1, m.sc + 1, m.er + 1, m.ec + 1);
      } catch {
        // ignore overlapping merges
      }
    }
  }

  const outBuf = await wb.xlsx.writeBuffer();
  return new Uint8Array(outBuf as ArrayBuffer);
}
