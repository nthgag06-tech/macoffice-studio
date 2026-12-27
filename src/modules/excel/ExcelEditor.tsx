import React, { useMemo, useState, useRef, useEffect } from 'react';
import {
  Bold,
  Italic,
  Underline,
  Strikethrough,
  AlignLeft,
  AlignCenter,
  AlignRight,
  WrapText,
  PaintBucket,
  Palette,
  Grid,
  Combine,
  BarChart3,
  LineChart,
  PieChart,
  ArrowDownAZ,
  ArrowUpZA,
  Snowflake,
  Sigma,
  Plus,
  Trash2,
  Undo2,
  Redo2,
  Percent,
  Hash,
  DollarSign,
} from 'lucide-react';
import {
  BorderEdge,
  CellBorders,
  CellStyle,
  ExcelSheetData,
  ExcelWorkbookData,
  MergeRange,
} from '../../types/office';
import {
  DEFAULT_COL_WIDTH,
  DEFAULT_ROW_HEIGHT,
  cellKey,
  cloneCell,
  colToLetter,
  coordToA1,
  createBlankSheet,
  formatRangeA1,
  getMergeInfoForCell,
  parseA1Range,
} from './excelModel';
import { evaluateWorkbook } from './formulaEngine';
import { ExcelChart } from './ExcelChart';
import { ColorPicker } from '../../components/Shell/ColorPicker';

interface ExcelEditorProps {
  docId: string;
  value: ExcelWorkbookData;
  onChange: (next: ExcelWorkbookData) => void;
  onNotify: (msg: string) => void;
}

const EXCEL_FONTS = ['PingFang TC', 'Microsoft JhengHei', 'Calibri', 'Arial', 'Helvetica Neue', 'SF Mono'];
const EXCEL_SIZES = [9, 10, 11, 12, 14, 16, 18, 20, 24];

const NUM_FORMATS = [
  { label: '通用', value: 'General' },
  { label: '數值 (1,234.56)', value: '#,##0.00' },
  { label: '千分位整數 (1,234)', value: '#,##0' },
  { label: '新台幣 (NT$1,234)', value: 'NT$#,##0' },
  { label: '美元 ($1,234.00)', value: '$#,##0.00' },
  { label: '百分比 (12.5%)', value: '0.0%' },
  { label: '百分比整數 (13%)', value: '0%' },
];

function borderEdgeToCss(edge?: BorderEdge): string | undefined {
  if (!edge) return undefined;
  if (edge.style === 'thick') return `2.5px solid ${edge.color}`;
  if (edge.style === 'medium') return `2px solid ${edge.color}`;
  if (edge.style === 'double') return `3px double ${edge.color}`;
  if (edge.style === 'dashed') return `1px dashed ${edge.color}`;
  return `1px solid ${edge.color}`;
}

export const ExcelEditor: React.FC<ExcelEditorProps> = ({
  docId,
  value,
  onChange,
  onNotify,
}) => {
  const [ribbonTab, setRibbonTab] = useState<'home' | 'insert' | 'formulas' | 'data' | 'view'>('home');
  const [activeCell, setActiveCell] = useState<{ r: number; c: number }>({ r: 0, c: 0 });
  const [selEnd, setSelEnd] = useState<{ r: number; c: number }>({ r: 0, c: 0 });
  const [isSelecting, setIsSelecting] = useState(false);
  const [editingCell, setEditingCell] = useState<{ r: number; c: number } | null>(null);
  const [editDraft, setEditDraft] = useState('');
  const [showGridlines, setShowGridlines] = useState(true);
  const [showFormulaBar, setShowFormulaBar] = useState(true);
  const [zoom, setZoom] = useState(100);
  const [borderMenuOpen, setBorderMenuOpen] = useState(false);
  const [history, setHistory] = useState<ExcelWorkbookData[]>([]);
  const [future, setFuture] = useState<ExcelWorkbookData[]>([]);

  const gridRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    setActiveCell({ r: 0, c: 0 });
    setSelEnd({ r: 0, c: 0 });
    setEditingCell(null);
    setHistory([]);
    setFuture([]);
  }, [docId]);

  const activeSheet = useMemo(
    () => value.sheets.find((s) => s.id === value.activeSheetId) || value.sheets[0],
    [value]
  );

  const evaluated = useMemo(() => evaluateWorkbook(value), [value]);

  const selectionRange: MergeRange = useMemo(
    () => ({
      sr: Math.min(activeCell.r, selEnd.r),
      sc: Math.min(activeCell.c, selEnd.c),
      er: Math.max(activeCell.r, selEnd.r),
      ec: Math.max(activeCell.c, selEnd.c),
    }),
    [activeCell, selEnd]
  );

  const pushChange = (nextWb: ExcelWorkbookData) => {
    setHistory((h) => [...h.slice(-29), value]);
    setFuture([]);
    onChange(nextWb);
  };

  const updateActiveSheet = (updater: (sheet: ExcelSheetData) => ExcelSheetData) => {
    const nextSheets = value.sheets.map((s) => (s.id === activeSheet.id ? updater(s) : s));
    pushChange({ ...value, sheets: nextSheets });
  };

  const handleUndo = () => {
    if (history.length === 0) return;
    const prev = history[history.length - 1];
    setHistory((h) => h.slice(0, -1));
    setFuture((f) => [value, ...f.slice(0, 29)]);
    onChange(prev);
  };

  const handleRedo = () => {
    if (future.length === 0) return;
    const next = future[0];
    setFuture((f) => f.slice(1));
    setHistory((h) => [...h, value]);
    onChange(next);
  };

  const commitEdit = (r: number, c: number, nextRaw: string) => {
    updateActiveSheet((sheet) => {
      const k = cellKey(r, c);
      const existing = cloneCell(sheet.cells[k]);
      existing.raw = nextRaw;
      const nextCells = { ...sheet.cells };
      if (existing.raw === '' && !existing.style) {
        delete nextCells[k];
      } else {
        nextCells[k] = existing;
      }
      return { ...sheet, cells: nextCells };
    });
    setEditingCell(null);
  };

  const startEdit = (r: number, c: number, initialChar?: string) => {
    const k = cellKey(r, c);
    const existingRaw = activeSheet.cells[k]?.raw ?? '';
    setEditingCell({ r, c });
    setEditDraft(initialChar !== undefined ? initialChar : existingRaw);
  };

  const applyStyleToSelection = (patch: Partial<CellStyle>) => {
    updateActiveSheet((sheet) => {
      const nextCells = { ...sheet.cells };
      for (let r = selectionRange.sr; r <= selectionRange.er; r++) {
        for (let c = selectionRange.sc; c <= selectionRange.ec; c++) {
          const k = cellKey(r, c);
          const cell = cloneCell(nextCells[k]);
          cell.style = { ...(cell.style || {}), ...patch };
          nextCells[k] = cell;
        }
      }
      return { ...sheet, cells: nextCells };
    });
  };

  const applyBorders = (mode: 'all' | 'outer' | 'bottomThick' | 'none') => {
    updateActiveSheet((sheet) => {
      const nextCells = { ...sheet.cells };
      const thin: BorderEdge = { style: 'thin', color: '#475569' };
      const thick: BorderEdge = { style: 'thick', color: '#1e293b' };
      for (let r = selectionRange.sr; r <= selectionRange.er; r++) {
        for (let c = selectionRange.sc; c <= selectionRange.ec; c++) {
          const k = cellKey(r, c);
          const cell = cloneCell(nextCells[k]);
          const nextBorders: CellBorders = mode === 'none' ? {} : { ...(cell.style?.borders || {}) };
          if (mode === 'all') {
            nextBorders.top = thin;
            nextBorders.right = thin;
            nextBorders.bottom = thin;
            nextBorders.left = thin;
          } else if (mode === 'outer') {
            if (r === selectionRange.sr) nextBorders.top = thin;
            if (r === selectionRange.er) nextBorders.bottom = thin;
            if (c === selectionRange.sc) nextBorders.left = thin;
            if (c === selectionRange.ec) nextBorders.right = thin;
          } else if (mode === 'bottomThick') {
            if (r === selectionRange.er) nextBorders.bottom = thick;
          }
          cell.style = {
            ...(cell.style || {}),
            borders: Object.keys(nextBorders).length > 0 ? nextBorders : undefined,
          };
          nextCells[k] = cell;
        }
      }
      return { ...sheet, cells: nextCells };
    });
    setBorderMenuOpen(false);
  };

  const handleToggleMerge = () => {
    const { sr, sc, er, ec } = selectionRange;
    if (sr === er && sc === ec) {
      // Unmerge if active cell is an anchor
      const exists = activeSheet.merges.some((m) => m.sr === sr && m.sc === sc);
      if (exists) {
        updateActiveSheet((sheet) => ({
          ...sheet,
          merges: sheet.merges.filter((m) => !(m.sr === sr && m.sc === sc)),
        }));
        onNotify('已取消合併儲存格');
      }
      return;
    }

    updateActiveSheet((sheet) => {
      const overlapping = sheet.merges.some(
        (m) => !(m.er < sr || m.sr > er || m.ec < sc || m.sc > ec)
      );
      if (overlapping) {
        return {
          ...sheet,
          merges: sheet.merges.filter((m) => m.er < sr || m.sr > er || m.ec < sc || m.sc > ec),
        };
      }
      const nextCells = { ...sheet.cells };
      const anchorKey = cellKey(sr, sc);
      const anchorCell = cloneCell(nextCells[anchorKey]);
      anchorCell.style = { ...(anchorCell.style || {}), align: 'center', valign: 'middle' };
      nextCells[anchorKey] = anchorCell;
      return {
        ...sheet,
        cells: nextCells,
        merges: [...sheet.merges, { sr, sc, er, ec }],
      };
    });
  };

  const handleInsertFormula = (fnName: string) => {
    const { sr, sc, er, ec } = selectionRange;
    if (sr === er && sc === ec) {
      // Smart AutoSum: look upward for contiguous numbers
      let topR = sr - 1;
      while (topR >= 0) {
        const ev = evaluated[activeSheet.id]?.[cellKey(topR, sc)];
        if (typeof ev?.value === 'number') topR--;
        else break;
      }
      const startR = topR + 1;
      const formula =
        startR <= sr - 1
          ? `=${fnName}(${coordToA1(startR, sc)}:${coordToA1(sr - 1, sc)})`
          : `=${fnName}(A1:A5)`;
      commitEdit(sr, sc, formula);
      onNotify(`已套用公式 ${formula}`);
    } else {
      // Put formula in cell below selection
      const targetR = Math.min(activeSheet.rowCount - 1, er + 1);
      const formula = `=${fnName}(${formatRangeA1(selectionRange)})`;
      commitEdit(targetR, sc, formula);
      setActiveCell({ r: targetR, c: sc });
      setSelEnd({ r: targetR, c: sc });
      onNotify(`已在 ${coordToA1(targetR, sc)} 插入 ${formula}`);
    }
  };

  const handleSort = (asc: boolean) => {
    const { sr, sc, er, ec } = selectionRange;
    if (er <= sr) {
      onNotify('請先選取至少 2 列資料範圍再進行排序');
      return;
    }
    updateActiveSheet((sheet) => {
      const rowData: { r: number; sortVal: string | number; cells: (typeof sheet.cells[string] | undefined)[] }[] = [];
      for (let r = sr; r <= er; r++) {
        const ev = evaluated[sheet.id]?.[cellKey(r, sc)];
        const rowCells = [];
        for (let c = sc; c <= ec; c++) {
          rowCells.push(sheet.cells[cellKey(r, c)] ? cloneCell(sheet.cells[cellKey(r, c)]) : undefined);
        }
        rowData.push({
          r,
          sortVal: typeof ev?.value === 'number' ? ev.value : String(ev?.display || ''),
          cells: rowCells,
        });
      }
      rowData.sort((a, b) => {
        if (typeof a.sortVal === 'number' && typeof b.sortVal === 'number') {
          return asc ? a.sortVal - b.sortVal : b.sortVal - a.sortVal;
        }
        return asc
          ? String(a.sortVal).localeCompare(String(b.sortVal), 'zh-Hant')
          : String(b.sortVal).localeCompare(String(a.sortVal), 'zh-Hant');
      });

      const nextCells = { ...sheet.cells };
      rowData.forEach((rd, idx) => {
        const targetR = sr + idx;
        rd.cells.forEach((cellObj, cIdx) => {
          const k = cellKey(targetR, sc + cIdx);
          if (cellObj) nextCells[k] = cellObj;
          else delete nextCells[k];
        });
      });
      return { ...sheet, cells: nextCells };
    });
    onNotify(asc ? '已完成遞增排序 (A→Z)' : '已完成遞減排序 (Z→A)');
  };

  const handleInsertChart = (type: 'bar' | 'line' | 'pie') => {
    const rangeStr =
      selectionRange.sr === selectionRange.er && selectionRange.sc === selectionRange.ec
        ? 'A1:B6'
        : formatRangeA1(selectionRange);
    updateActiveSheet((sheet) => ({
      ...sheet,
      charts: [
        ...sheet.charts,
        {
          id: `chart-${Date.now()}`,
          type,
          title: type === 'bar' ? '直條圖分析' : type === 'line' ? '趨勢折線圖' : '佔比圓餅圖',
          range: rangeStr,
          x: 80 + sheet.charts.length * 24,
          y: 120 + sheet.charts.length * 24,
          width: 460,
          height: 250,
        },
      ],
    }));
    onNotify(`已依據範圍 ${rangeStr} 插入連動圖表`);
  };

  const handleAddRow = () => {
    updateActiveSheet((sheet) => ({ ...sheet, rowCount: sheet.rowCount + 10 }));
    onNotify('已擴充 10 列');
  };

  const handleAddCol = () => {
    updateActiveSheet((sheet) => ({ ...sheet, colCount: sheet.colCount + 5 }));
    onNotify('已擴充 5 欄');
  };

  const handleAddSheet = () => {
    const newIndex = value.sheets.length + 1;
    const ns = createBlankSheet(`sheet-${Date.now()}`, `工作表${newIndex}`, 50, 20);
    pushChange({
      sheets: [...value.sheets, ns],
      activeSheetId: ns.id,
    });
  };

  const handleRenameSheet = (sheetId: string, currentName: string) => {
    const nextName = window.prompt('重新命名工作表：', currentName);
    if (!nextName || !nextName.trim()) return;
    pushChange({
      ...value,
      sheets: value.sheets.map((s) => (s.id === sheetId ? { ...s, name: nextName.trim() } : s)),
    });
  };

  const handleDeleteSheet = (sheetId: string) => {
    if (value.sheets.length <= 1) {
      onNotify('活頁簿至少需保留一個工作表');
      return;
    }
    const remaining = value.sheets.filter((s) => s.id !== sheetId);
    pushChange({
      sheets: remaining,
      activeSheetId: remaining[0].id,
    });
  };

  // Column & Row drag resizing
  const startColResize = (c: number, startX: number) => {
    const initW = activeSheet.colWidths[c] || DEFAULT_COL_WIDTH;
    const onMove = (ev: MouseEvent) => {
      const nextW = Math.max(40, Math.min(480, initW + (ev.clientX - startX)));
      onChange({
        ...value,
        sheets: value.sheets.map((s) =>
          s.id === activeSheet.id ? { ...s, colWidths: { ...s.colWidths, [c]: nextW } } : s
        ),
      });
    };
    const onUp = () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
    };
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
  };

  const startRowResize = (r: number, startY: number) => {
    const initH = activeSheet.rowHeights[r] || DEFAULT_ROW_HEIGHT;
    const onMove = (ev: MouseEvent) => {
      const nextH = Math.max(18, Math.min(220, initH + (ev.clientY - startY)));
      onChange({
        ...value,
        sheets: value.sheets.map((s) =>
          s.id === activeSheet.id ? { ...s, rowHeights: { ...s.rowHeights, [r]: nextH } } : s
        ),
      });
    };
    const onUp = () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
    };
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
  };

  // Keyboard navigation + Clipboard TSV Copy/Paste
  const handleGridKeyDown = (e: React.KeyboardEvent) => {
    if (editingCell) return;
    const meta = e.metaKey || e.ctrlKey;

    if (meta && e.key.toLowerCase() === 'z') {
      e.preventDefault();
      if (e.shiftKey) handleRedo();
      else handleUndo();
      return;
    }

    if (meta && e.key.toLowerCase() === 'c') {
      e.preventDefault();
      const lines: string[] = [];
      for (let r = selectionRange.sr; r <= selectionRange.er; r++) {
        const cols: string[] = [];
        for (let c = selectionRange.sc; c <= selectionRange.ec; c++) {
          cols.push(activeSheet.cells[cellKey(r, c)]?.raw ?? '');
        }
        lines.push(cols.join('\t'));
      }
      navigator.clipboard?.writeText(lines.join('\n')).catch(() => {});
      onNotify('已複製選取區儲存格');
      return;
    }

    if (meta && e.key.toLowerCase() === 'v') {
      e.preventDefault();
      navigator.clipboard
        ?.readText()
        .then((text) => {
          if (!text) return;
          const rows = text.replace(/\r/g, '').split('\n');
          updateActiveSheet((sheet) => {
            const nextCells = { ...sheet.cells };
            rows.forEach((line, rOff) => {
              line.split('\t').forEach((val, cOff) => {
                const tr = activeCell.r + rOff;
                const tc = activeCell.c + cOff;
                if (tr < sheet.rowCount && tc < sheet.colCount) {
                  const k = cellKey(tr, tc);
                  const existing = cloneCell(nextCells[k]);
                  existing.raw = val;
                  nextCells[k] = existing;
                }
              });
            });
            return { ...sheet, cells: nextCells };
          });
        })
        .catch(() => {});
      return;
    }

    if (e.key === 'ArrowDown' || e.key === 'ArrowUp' || e.key === 'ArrowLeft' || e.key === 'ArrowRight') {
      e.preventDefault();
      const dr = e.key === 'ArrowDown' ? 1 : e.key === 'ArrowUp' ? -1 : 0;
      const dc = e.key === 'ArrowRight' ? 1 : e.key === 'ArrowLeft' ? -1 : 0;
      if (e.shiftKey) {
        setSelEnd((prev) => ({
          r: Math.max(0, Math.min(activeSheet.rowCount - 1, prev.r + dr)),
          c: Math.max(0, Math.min(activeSheet.colCount - 1, prev.c + dc)),
        }));
      } else {
        const next = {
          r: Math.max(0, Math.min(activeSheet.rowCount - 1, activeCell.r + dr)),
          c: Math.max(0, Math.min(activeSheet.colCount - 1, activeCell.c + dc)),
        };
        setActiveCell(next);
        setSelEnd(next);
      }
      return;
    }

    if (e.key === 'Tab') {
      e.preventDefault();
      const nextC = Math.max(0, Math.min(activeSheet.colCount - 1, activeCell.c + (e.shiftKey ? -1 : 1)));
      setActiveCell({ r: activeCell.r, c: nextC });
      setSelEnd({ r: activeCell.r, c: nextC });
      return;
    }

    if (e.key === 'Enter' || e.key === 'F2') {
      e.preventDefault();
      startEdit(activeCell.r, activeCell.c);
      return;
    }

    if (e.key === 'Delete' || e.key === 'Backspace') {
      e.preventDefault();
      updateActiveSheet((sheet) => {
        const nextCells = { ...sheet.cells };
        for (let r = selectionRange.sr; r <= selectionRange.er; r++) {
          for (let c = selectionRange.sc; c <= selectionRange.ec; c++) {
            const k = cellKey(r, c);
            if (nextCells[k]) {
              const cell = cloneCell(nextCells[k]);
              cell.raw = '';
              nextCells[k] = cell;
            }
          }
        }
        return { ...sheet, cells: nextCells };
      });
      return;
    }

    // Start typing directly into active cell
    if (!meta && !e.altKey && e.key.length === 1) {
      e.preventDefault();
      startEdit(activeCell.r, activeCell.c, e.key);
    }
  };

  // Status bar live numeric metrics (just like real Microsoft Excel!)
  const selectionStats = useMemo(() => {
    let count = 0;
    let numCount = 0;
    let sum = 0;
    for (let r = selectionRange.sr; r <= selectionRange.er; r++) {
      for (let c = selectionRange.sc; c <= selectionRange.ec; c++) {
        const ev = evaluated[activeSheet.id]?.[cellKey(r, c)];
        if (ev && ev.display !== '') {
          count++;
          if (typeof ev.value === 'number' && Number.isFinite(ev.value)) {
            numCount++;
            sum += ev.value;
          }
        }
      }
    }
    return {
      count,
      numCount,
      sum,
      avg: numCount > 0 ? sum / numCount : 0,
    };
  }, [selectionRange, evaluated, activeSheet.id]);

  const activeCellObj = activeSheet.cells[cellKey(activeCell.r, activeCell.c)];
  const activeStyle = activeCellObj?.style || {};

  // Check conditional formatting color for a cell
  const getConditionalBg = (r: number, c: number, numVal: number | null): string | undefined => {
    if (numVal === null || !activeSheet.conditionalRules?.length) return undefined;
    for (const rule of activeSheet.conditionalRules) {
      const rg = parseA1Range(rule.range);
      if (!rg) continue;
      if (r >= rg.sr && r <= rg.er && c >= rg.sc && c <= rg.ec) {
        if (rule.type === 'positiveNegative') {
          return numVal < 0 ? '#fee2e2' : '#dcfce7';
        }
      }
    }
    return undefined;
  };

  return (
    <div
      style={{ display: 'flex', flexDirection: 'column', flex: 1, overflow: 'hidden' }}
      onMouseUp={() => setIsSelecting(false)}
    >
      {/* ==================== EXCEL FLUENT RIBBON ==================== */}
      <div className="office-ribbon">
        <div className="ribbon-tabs">
          {(
            [
              ['home', '常用'],
              ['insert', '插入'],
              ['formulas', '公式'],
              ['data', '資料'],
              ['view', '檢視'],
            ] as const
          ).map(([key, label]) => (
            <button
              key={key}
              type="button"
              className={`ribbon-tab ${ribbonTab === key ? 'active' : ''}`}
              onClick={() => setRibbonTab(key)}
            >
              {label}
            </button>
          ))}
        </div>

        <div className="ribbon-body">
          {ribbonTab === 'home' && (
            <>
              <div className="ribbon-group">
                <div className="ribbon-group-controls">
                  <button type="button" className="ribbon-btn-lg" onClick={handleUndo} title="復原 ⌘Z">
                    <Undo2 size={18} />
                    復原
                  </button>
                  <button type="button" className="ribbon-btn-lg" onClick={handleRedo} title="重做 ⇧⌘Z">
                    <Redo2 size={18} />
                    重做
                  </button>
                </div>
                <div className="ribbon-group-label">記錄</div>
              </div>

              {/* Font */}
              <div className="ribbon-group">
                <div className="ribbon-stack">
                  <div className="ribbon-row">
                    <select
                      className="ribbon-select"
                      style={{ width: 128 }}
                      value={activeStyle.fontFamily || 'PingFang TC'}
                      onChange={(e) => applyStyleToSelection({ fontFamily: e.target.value })}
                    >
                      {EXCEL_FONTS.map((f) => (
                        <option key={f} value={f}>
                          {f}
                        </option>
                      ))}
                    </select>
                    <select
                      className="ribbon-select"
                      style={{ width: 56 }}
                      value={activeStyle.fontSize || 11}
                      onChange={(e) => applyStyleToSelection({ fontSize: Number(e.target.value) })}
                    >
                      {EXCEL_SIZES.map((s) => (
                        <option key={s} value={s}>
                          {s}
                        </option>
                      ))}
                    </select>
                  </div>
                  <div className="ribbon-row">
                    <button
                      type="button"
                      className={`ribbon-btn ${activeStyle.bold ? 'active' : ''}`}
                      onClick={() => applyStyleToSelection({ bold: !activeStyle.bold })}
                      title="粗體"
                    >
                      <Bold size={14} />
                    </button>
                    <button
                      type="button"
                      className={`ribbon-btn ${activeStyle.italic ? 'active' : ''}`}
                      onClick={() => applyStyleToSelection({ italic: !activeStyle.italic })}
                      title="斜體"
                    >
                      <Italic size={14} />
                    </button>
                    <button
                      type="button"
                      className={`ribbon-btn ${activeStyle.underline ? 'active' : ''}`}
                      onClick={() => applyStyleToSelection({ underline: !activeStyle.underline })}
                      title="底線"
                    >
                      <Underline size={14} />
                    </button>
                    <button
                      type="button"
                      className={`ribbon-btn ${activeStyle.strike ? 'active' : ''}`}
                      onClick={() => applyStyleToSelection({ strike: !activeStyle.strike })}
                      title="刪除線"
                    >
                      <Strikethrough size={14} />
                    </button>
                    <div className="popover-anchor">
                      <button
                        type="button"
                        className="ribbon-btn"
                        onClick={() => setBorderMenuOpen((v) => !v)}
                        title="儲存格框線"
                      >
                        <Grid size={14} />
                      </button>
                      {borderMenuOpen && (
                        <div className="office-popover" style={{ minWidth: 150, display: 'flex', flexDirection: 'column', gap: 4 }}>
                          <button type="button" className="ribbon-btn" style={{ justifyContent: 'flex-start' }} onClick={() => applyBorders('all')}>
                            所有框線
                          </button>
                          <button type="button" className="ribbon-btn" style={{ justifyContent: 'flex-start' }} onClick={() => applyBorders('outer')}>
                            外側框線
                          </button>
                          <button type="button" className="ribbon-btn" style={{ justifyContent: 'flex-start' }} onClick={() => applyBorders('bottomThick')}>
                            底部粗框線
                          </button>
                          <button type="button" className="ribbon-btn" style={{ justifyContent: 'flex-start' }} onClick={() => applyBorders('none')}>
                            無框線
                          </button>
                        </div>
                      )}
                    </div>
                    <ColorPicker
                      title="填滿色彩"
                      value={activeStyle.bgColor || '#ffff00'}
                      icon={<PaintBucket size={13} />}
                      onChange={(c) => applyStyleToSelection({ bgColor: c || undefined })}
                    />
                    <ColorPicker
                      title="字型色彩"
                      value={activeStyle.color || '#111827'}
                      icon={<Palette size={13} />}
                      onChange={(c) => applyStyleToSelection({ color: c || undefined })}
                    />
                  </div>
                </div>
                <div className="ribbon-group-label">字型</div>
              </div>

              {/* Alignment & Merge */}
              <div className="ribbon-group">
                <div className="ribbon-stack">
                  <div className="ribbon-row">
                    <button
                      type="button"
                      className={`ribbon-btn ${activeStyle.align === 'left' ? 'active' : ''}`}
                      onClick={() => applyStyleToSelection({ align: 'left' })}
                      title="靠左對齊"
                    >
                      <AlignLeft size={14} />
                    </button>
                    <button
                      type="button"
                      className={`ribbon-btn ${activeStyle.align === 'center' ? 'active' : ''}`}
                      onClick={() => applyStyleToSelection({ align: 'center' })}
                      title="置中對齊"
                    >
                      <AlignCenter size={14} />
                    </button>
                    <button
                      type="button"
                      className={`ribbon-btn ${activeStyle.align === 'right' ? 'active' : ''}`}
                      onClick={() => applyStyleToSelection({ align: 'right' })}
                      title="靠右對齊"
                    >
                      <AlignRight size={14} />
                    </button>
                    <button
                      type="button"
                      className={`ribbon-btn ${activeStyle.wrapText ? 'active' : ''}`}
                      onClick={() => applyStyleToSelection({ wrapText: !activeStyle.wrapText })}
                      title="自動換列"
                    >
                      <WrapText size={14} />
                      換列
                    </button>
                  </div>
                  <div className="ribbon-row">
                    <button
                      type="button"
                      className="ribbon-btn"
                      onClick={handleToggleMerge}
                      title="跨欄置中 / 取消合併"
                    >
                      <Combine size={14} />
                      跨欄置中 (合併)
                    </button>
                  </div>
                </div>
                <div className="ribbon-group-label">對齊方式</div>
              </div>

              {/* Number Format */}
              <div className="ribbon-group">
                <div className="ribbon-stack">
                  <div className="ribbon-row">
                    <select
                      className="ribbon-select"
                      style={{ width: 138 }}
                      value={activeStyle.numFmt || 'General'}
                      onChange={(e) => applyStyleToSelection({ numFmt: e.target.value })}
                    >
                      {NUM_FORMATS.map((nf) => (
                        <option key={nf.value} value={nf.value}>
                          {nf.label}
                        </option>
                      ))}
                    </select>
                  </div>
                  <div className="ribbon-row">
                    <button
                      type="button"
                      className="ribbon-btn"
                      onClick={() => applyStyleToSelection({ numFmt: 'NT$#,##0', align: 'right' })}
                      title="新台幣格式"
                    >
                      <DollarSign size={13} />
                      NT$
                    </button>
                    <button
                      type="button"
                      className="ribbon-btn"
                      onClick={() => applyStyleToSelection({ numFmt: '0.0%', align: 'right' })}
                      title="百分比樣式"
                    >
                      <Percent size={13} />
                    </button>
                    <button
                      type="button"
                      className="ribbon-btn"
                      onClick={() => applyStyleToSelection({ numFmt: '#,##0', align: 'right' })}
                      title="千分位樣式"
                    >
                      <Hash size={13} />
                      千分位
                    </button>
                  </div>
                </div>
                <div className="ribbon-group-label">數值</div>
              </div>

              {/* Quick AutoSum */}
              <div className="ribbon-group">
                <div className="ribbon-group-controls">
                  <button
                    type="button"
                    className="ribbon-btn-lg"
                    onClick={() => handleInsertFormula('SUM')}
                    title="自動加總選取區或上方數值"
                  >
                    <Sigma size={19} color="#107c41" />
                    自動加總
                  </button>
                </div>
                <div className="ribbon-group-label">編輯</div>
              </div>
            </>
          )}

          {ribbonTab === 'insert' && (
            <>
              <div className="ribbon-group">
                <div className="ribbon-group-controls">
                  <button type="button" className="ribbon-btn-lg" onClick={() => handleInsertChart('bar')}>
                    <BarChart3 size={20} color="#107c41" />
                    直條圖
                  </button>
                  <button type="button" className="ribbon-btn-lg" onClick={() => handleInsertChart('line')}>
                    <LineChart size={20} color="#185abd" />
                    折線圖
                  </button>
                  <button type="button" className="ribbon-btn-lg" onClick={() => handleInsertChart('pie')}>
                    <PieChart size={20} color="#c43e1c" />
                    圓餅圖
                  </button>
                </div>
                <div className="ribbon-group-label">圖表 (依目前選取區建立)</div>
              </div>
              <div className="ribbon-group">
                <div className="ribbon-group-controls">
                  <button type="button" className="ribbon-btn-lg" onClick={handleAddRow}>
                    <Plus size={18} />
                    擴充 10 列
                  </button>
                  <button type="button" className="ribbon-btn-lg" onClick={handleAddCol}>
                    <Plus size={18} />
                    擴充 5 欄
                  </button>
                </div>
                <div className="ribbon-group-label">儲存格</div>
              </div>
            </>
          )}

          {ribbonTab === 'formulas' && (
            <div className="ribbon-group">
              <div className="ribbon-group-controls" style={{ gap: 6 }}>
                {[
                  ['SUM', '加總 SUM'],
                  ['AVERAGE', '平均 AVERAGE'],
                  ['COUNT', '計數 COUNT'],
                  ['MAX', '最大值 MAX'],
                  ['MIN', '最小值 MIN'],
                  ['MEDIAN', '中位數 MEDIAN'],
                ].map(([fn, label]) => (
                  <button
                    key={fn}
                    type="button"
                    className="ribbon-btn-lg"
                    onClick={() => handleInsertFormula(fn)}
                  >
                    <Sigma size={16} color="#107c41" />
                    {label}
                  </button>
                ))}
              </div>
              <div className="ribbon-group-label">函數程式庫（內建 380+ Excel 公式引擎）</div>
            </div>
          )}

          {ribbonTab === 'data' && (
            <>
              <div className="ribbon-group">
                <div className="ribbon-group-controls">
                  <button type="button" className="ribbon-btn-lg" onClick={() => handleSort(true)}>
                    <ArrowDownAZ size={19} color="#107c41" />
                    遞增排序
                  </button>
                  <button type="button" className="ribbon-btn-lg" onClick={() => handleSort(false)}>
                    <ArrowUpZA size={19} color="#107c41" />
                    遞減排序
                  </button>
                </div>
                <div className="ribbon-group-label">排序與篩選</div>
              </div>
              <div className="ribbon-group">
                <div className="ribbon-group-controls">
                  <button
                    type="button"
                    className={`ribbon-btn-lg ${activeSheet.frozenRows > 0 ? 'active' : ''}`}
                    onClick={() =>
                      updateActiveSheet((s) => ({ ...s, frozenRows: s.frozenRows > 0 ? 0 : 1 }))
                    }
                  >
                    <Snowflake size={18} />
                    {activeSheet.frozenRows > 0 ? '取消凍結列' : '凍結頂端列'}
                  </button>
                  <button
                    type="button"
                    className="ribbon-btn-lg"
                    onClick={() => {
                      const rgStr = formatRangeA1(selectionRange);
                      updateActiveSheet((s) => ({
                        ...s,
                        conditionalRules: [
                          ...(s.conditionalRules || []),
                          { id: `cr-${Date.now()}`, range: rgStr, type: 'positiveNegative' },
                        ],
                      }));
                      onNotify(`已對 ${rgStr} 套用正負值條件化格式標色`);
                    }}
                  >
                    <PaintBucket size={18} color="#c43e1c" />
                    正負值標色
                  </button>
                </div>
                <div className="ribbon-group-label">窗格與條件式格式</div>
              </div>
            </>
          )}

          {ribbonTab === 'view' && (
            <div className="ribbon-group">
              <div className="ribbon-group-controls">
                <button
                  type="button"
                  className={`ribbon-btn-lg ${showGridlines ? 'active' : ''}`}
                  onClick={() => setShowGridlines((v) => !v)}
                >
                  <Grid size={18} />
                  格線
                </button>
                <button
                  type="button"
                  className={`ribbon-btn-lg ${showFormulaBar ? 'active' : ''}`}
                  onClick={() => setShowFormulaBar((v) => !v)}
                >
                  <Sigma size={18} />
                  資料編輯列
                </button>
              </div>
              <div className="ribbon-group-label">顯示</div>
            </div>
          )}
        </div>
      </div>

      {/* ==================== FORMULA BAR (Name Box + fx) ==================== */}
      {showFormulaBar && (
        <div className="excel-formula-bar">
          <input
            type="text"
            className="excel-name-box"
            readOnly
            value={formatRangeA1(selectionRange)}
            title="目前選取區座標"
          />
          <span className="excel-fx-label">fx</span>
          <input
            type="text"
            className="excel-formula-input"
            value={editingCell ? editDraft : activeCellObj?.raw ?? ''}
            placeholder="輸入數值、文字或 Excel 公式（例如 =SUM(B2:B10)）"
            onFocus={() => {
              if (!editingCell) startEdit(activeCell.r, activeCell.c);
            }}
            onChange={(e) => setEditDraft(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter' && editingCell) {
                e.preventDefault();
                commitEdit(editingCell.r, editingCell.c, editDraft);
                gridRef.current?.focus();
              } else if (e.key === 'Escape') {
                setEditingCell(null);
                gridRef.current?.focus();
              }
            }}
          />
        </div>
      )}

      {/* ==================== SPREADSHEET GRID ==================== */}
      <div
        ref={gridRef}
        tabIndex={0}
        className="excel-grid-container"
        onKeyDown={handleGridKeyDown}
        style={{ outline: 'none' }}
      >
        <div style={{ transform: `scale(${zoom / 100})`, transformOrigin: 'top left', position: 'relative', display: 'inline-block' }}>
          <table className="excel-table">
            <thead>
              <tr>
                <th className="excel-corner-th" />
                {Array.from({ length: activeSheet.colCount }).map((_, c) => {
                  const width = activeSheet.colWidths[c] || DEFAULT_COL_WIDTH;
                  const isColSel = c >= selectionRange.sc && c <= selectionRange.ec;
                  return (
                    <th
                      key={c}
                      className={`excel-col-th ${isColSel ? 'selected' : ''}`}
                      style={{ width, minWidth: width, maxWidth: width }}
                    >
                      {colToLetter(c)}
                      <div
                        className="excel-col-resizer"
                        onMouseDown={(e) => {
                          e.stopPropagation();
                          startColResize(c, e.clientX);
                        }}
                      />
                    </th>
                  );
                })}
              </tr>
            </thead>
            <tbody>
              {Array.from({ length: activeSheet.rowCount }).map((_, r) => {
                const height = activeSheet.rowHeights[r] || DEFAULT_ROW_HEIGHT;
                const isRowSel = r >= selectionRange.sr && r <= selectionRange.er;
                const isFrozenRow = r < activeSheet.frozenRows;
                return (
                  <tr
                    key={r}
                    style={{
                      height,
                      ...(isFrozenRow ? { position: 'sticky', top: 24 + r * DEFAULT_ROW_HEIGHT, zIndex: 14 } : {}),
                    }}
                  >
                    <th className={`excel-row-th ${isRowSel ? 'selected' : ''}`} style={{ height }}>
                      {r + 1}
                      <div
                        className="excel-row-resizer"
                        onMouseDown={(e) => {
                          e.stopPropagation();
                          startRowResize(r, e.clientY);
                        }}
                      />
                    </th>
                    {Array.from({ length: activeSheet.colCount }).map((__, c) => {
                      const mergeInfo = getMergeInfoForCell(activeSheet.merges, r, c);
                      if (mergeInfo.role === 'covered') return null;

                      const k = cellKey(r, c);
                      const cell = activeSheet.cells[k];
                      const evalCell = evaluated[activeSheet.id]?.[k];
                      const st = cell?.style;
                      const isActive = activeCell.r === r && activeCell.c === c;
                      const isInSel =
                        r >= selectionRange.sr &&
                        r <= selectionRange.er &&
                        c >= selectionRange.sc &&
                        c <= selectionRange.ec;
                      const isEditing = editingCell?.r === r && editingCell?.c === c;

                      const numVal = typeof evalCell?.value === 'number' ? evalCell.value : null;
                      const condBg = getConditionalBg(r, c, numVal);
                      const autoAlign =
                        st?.align || (typeof evalCell?.value === 'number' ? 'right' : 'left');

                      return (
                        <td
                          key={c}
                          rowSpan={mergeInfo.rowSpan}
                          colSpan={mergeInfo.colSpan}
                          className={`excel-cell ${!showGridlines ? 'no-gridlines' : ''} ${
                            isInSel && !(isActive && selectionRange.sr === selectionRange.er && selectionRange.sc === selectionRange.ec)
                              ? 'in-selection'
                              : ''
                          } ${isActive ? 'active-cell' : ''}`}
                          style={{
                            height,
                            fontFamily: st?.fontFamily || 'var(--font-doc)',
                            fontSize: st?.fontSize ? `${st.fontSize}pt` : '10.5pt',
                            fontWeight: st?.bold ? 700 : 400,
                            fontStyle: st?.italic ? 'italic' : 'normal',
                            textDecoration: [
                              st?.underline ? 'underline' : '',
                              st?.strike ? 'line-through' : '',
                            ]
                              .filter(Boolean)
                              .join(' ') || undefined,
                            color: evalCell?.isError ? '#dc2626' : st?.color || '#111827',
                            backgroundColor: st?.bgColor || condBg || '#ffffff',
                            textAlign: autoAlign,
                            verticalAlign: st?.valign || 'middle',
                            whiteSpace: st?.wrapText ? 'pre-wrap' : 'nowrap',
                            borderTop: borderEdgeToCss(st?.borders?.top),
                            borderRight: borderEdgeToCss(st?.borders?.right),
                            borderBottom: borderEdgeToCss(st?.borders?.bottom),
                            borderLeft: borderEdgeToCss(st?.borders?.left),
                          }}
                          onMouseDown={(e) => {
                            if (editingCell && (editingCell.r !== r || editingCell.c !== c)) {
                              commitEdit(editingCell.r, editingCell.c, editDraft);
                            }
                            if (e.shiftKey) {
                              setSelEnd({ r, c });
                            } else {
                              setActiveCell({ r, c });
                              setSelEnd({ r, c });
                              setIsSelecting(true);
                            }
                            gridRef.current?.focus();
                          }}
                          onMouseEnter={() => {
                            if (isSelecting) {
                              setSelEnd({ r, c });
                            }
                          }}
                          onDoubleClick={() => startEdit(r, c)}
                        >
                          {isEditing ? (
                            <input
                              autoFocus
                              className="excel-cell-editor"
                              value={editDraft}
                              onChange={(e) => setEditDraft(e.target.value)}
                              onBlur={() => commitEdit(r, c, editDraft)}
                              onKeyDown={(e) => {
                                e.stopPropagation();
                                if (e.key === 'Enter') {
                                  e.preventDefault();
                                  commitEdit(r, c, editDraft);
                                  const nextR = Math.min(activeSheet.rowCount - 1, r + 1);
                                  setActiveCell({ r: nextR, c });
                                  setSelEnd({ r: nextR, c });
                                  gridRef.current?.focus();
                                } else if (e.key === 'Tab') {
                                  e.preventDefault();
                                  commitEdit(r, c, editDraft);
                                  const nextC = Math.min(activeSheet.colCount - 1, c + 1);
                                  setActiveCell({ r, c: nextC });
                                  setSelEnd({ r, c: nextC });
                                  gridRef.current?.focus();
                                } else if (e.key === 'Escape') {
                                  setEditingCell(null);
                                  gridRef.current?.focus();
                                }
                              }}
                            />
                          ) : (
                            evalCell?.display ?? ''
                          )}
                        </td>
                      );
                    })}
                  </tr>
                );
              })}
            </tbody>
          </table>

          {/* Embedded Interactive Live Charts */}
          {activeSheet.charts.map((chart) => (
            <ExcelChart
              key={chart.id}
              chart={chart}
              sheetId={activeSheet.id}
              evaluated={evaluated}
              onMove={(id, x, y) => {
                onChange({
                  ...value,
                  sheets: value.sheets.map((s) =>
                    s.id === activeSheet.id
                      ? { ...s, charts: s.charts.map((ch) => (ch.id === id ? { ...ch, x, y } : ch)) }
                      : s
                  ),
                });
              }}
              onDelete={(id) => {
                updateActiveSheet((s) => ({
                  ...s,
                  charts: s.charts.filter((ch) => ch.id !== id),
                }));
              }}
            />
          ))}
        </div>
      </div>

      {/* ==================== BOTTOM SHEET TABS ==================== */}
      <div className="excel-sheet-tabs">
        {value.sheets.map((s) => {
          const isActive = s.id === activeSheet.id;
          return (
            <div
              key={s.id}
              className={`excel-sheet-tab ${isActive ? 'active' : ''}`}
              onClick={() => onChange({ ...value, activeSheetId: s.id })}
              onDoubleClick={() => handleRenameSheet(s.id, s.name)}
              title="雙擊可重新命名工作表"
            >
              <span>{s.name}</span>
              {value.sheets.length > 1 && isActive && (
                <Trash2
                  size={12}
                  style={{ opacity: 0.6 }}
                  onClick={(e) => {
                    e.stopPropagation();
                    handleDeleteSheet(s.id);
                  }}
                />
              )}
            </div>
          );
        })}
        <button
          type="button"
          className="ribbon-btn"
          style={{ height: 22 }}
          onClick={handleAddSheet}
          title="新增工作表"
        >
          <Plus size={14} />
        </button>
      </div>

      {/* ==================== EXCEL STATUS BAR ==================== */}
      <footer className="office-statusbar">
        <div className="statusbar-left">
          <span>就緒</span>
          <span>目前儲存格：{coordToA1(activeCell.r, activeCell.c)}</span>
          {activeSheet.frozenRows > 0 && <span>已凍結頂端 {activeSheet.frozenRows} 列</span>}
        </div>
        <div className="statusbar-right">
          {selectionStats.numCount > 0 && (
            <>
              <span>平均值：{selectionStats.avg.toLocaleString('en-US', { maximumFractionDigits: 2 })}</span>
              <span>計數：{selectionStats.count}</span>
              <span style={{ fontWeight: 700, color: 'var(--accent-excel)' }}>
                加總：{selectionStats.sum.toLocaleString('en-US', { maximumFractionDigits: 2 })}
              </span>
            </>
          )}
          <input
            type="range"
            min={65}
            max={150}
            value={zoom}
            onChange={(e) => setZoom(Number(e.target.value))}
            className="zoom-slider"
          />
          <span style={{ minWidth: 38, textAlign: 'right' }}>{zoom}%</span>
        </div>
      </footer>
    </div>
  );
};
