import { CellStyle, ExcelWorkbookData } from '../../types/office';
import { cellKey, createBlankSheet } from './excelModel';

const THIN_BORDER = {
  top: { style: 'thin' as const, color: '#cbd5e1' },
  right: { style: 'thin' as const, color: '#cbd5e1' },
  bottom: { style: 'thin' as const, color: '#cbd5e1' },
  left: { style: 'thin' as const, color: '#cbd5e1' },
};

const HEADER_STYLE: CellStyle = {
  bold: true,
  color: '#ffffff',
  bgColor: '#107c41',
  align: 'center',
  valign: 'middle',
  borders: THIN_BORDER,
};

const TOTAL_STYLE: CellStyle = {
  bold: true,
  bgColor: '#e6f4ea',
  color: '#0b5e31',
  borders: {
    top: { style: 'thin', color: '#107c41' },
    bottom: { style: 'double', color: '#107c41' },
    left: { style: 'thin', color: '#cbd5e1' },
    right: { style: 'thin', color: '#cbd5e1' },
  },
};

export function createExcelTemplate(templateId: string): {
  title: string;
  data: ExcelWorkbookData;
} {
  if (templateId === 'excel-budget') {
    const s1 = createBlankSheet('sheet-budget', '月度預算表', 40, 16);
    s1.frozenRows = 3;
    s1.colWidths = { 0: 150, 1: 110, 2: 125, 3: 125, 4: 125, 5: 105, 6: 110 };
    s1.rowHeights = { 0: 36, 2: 30 };
    s1.merges = [{ sr: 0, sc: 0, er: 0, ec: 6 }];
    s1.conditionalRules = [{ id: 'cr-1', range: 'E4:E9', type: 'positiveNegative' }];

    s1.cells[cellKey(0, 0)] = {
      raw: '2026 年 12 月 部門財務預算執行表',
      style: { bold: true, fontSize: 15, color: '#107c41', bgColor: '#edf8f1', align: 'center' },
    };

    const headers = ['費用項目', '類別', '編列預算', '實際支出', '剩餘差異', '執行率', '狀態警示'];
    headers.forEach((h, c) => {
      s1.cells[cellKey(2, c)] = { raw: h, style: HEADER_STYLE };
    });

    const rows = [
      ['雲端運算與伺服器', 'IT 基礎設施', '180000', '165400'],
      ['軟體授權與 SaaS', 'IT 基礎設施', '95000', '102000'],
      ['數位廣告投放', '行銷推廣', '240000', '218500'],
      ['品牌展覽與活動', '行銷推廣', '150000', '142000'],
      ['員工教育訓練', '人才發展', '80000', '64000'],
      ['差旅與客戶拜訪', '業務營運', '110000', '118500'],
    ];

    rows.forEach((row, idx) => {
      const r = idx + 3;
      const excelRow = r + 1;
      s1.cells[cellKey(r, 0)] = { raw: row[0], style: { borders: THIN_BORDER } };
      s1.cells[cellKey(r, 1)] = { raw: row[1], style: { align: 'center', borders: THIN_BORDER } };
      s1.cells[cellKey(r, 2)] = {
        raw: row[2],
        style: { numFmt: 'NT$#,##0', align: 'right', borders: THIN_BORDER },
      };
      s1.cells[cellKey(r, 3)] = {
        raw: row[3],
        style: { numFmt: 'NT$#,##0', align: 'right', borders: THIN_BORDER },
      };
      s1.cells[cellKey(r, 4)] = {
        raw: `=C${excelRow}-D${excelRow}`,
        style: { numFmt: 'NT$#,##0', align: 'right', borders: THIN_BORDER },
      };
      s1.cells[cellKey(r, 5)] = {
        raw: `=D${excelRow}/C${excelRow}`,
        style: { numFmt: '0.0%', align: 'right', borders: THIN_BORDER },
      };
      s1.cells[cellKey(r, 6)] = {
        raw: `=IF(D${excelRow}>C${excelRow},"⚠ 超支","✓ 正常")`,
        style: { align: 'center', bold: true, borders: THIN_BORDER },
      };
    });

    // Total Row (row 9 -> Excel row 10)
    s1.cells[cellKey(9, 0)] = { raw: '合計 / 平均', style: TOTAL_STYLE };
    s1.cells[cellKey(9, 1)] = { raw: '6 項', style: { ...TOTAL_STYLE, align: 'center' } };
    s1.cells[cellKey(9, 2)] = { raw: '=SUM(C4:C9)', style: { ...TOTAL_STYLE, numFmt: 'NT$#,##0', align: 'right' } };
    s1.cells[cellKey(9, 3)] = { raw: '=SUM(D4:D9)', style: { ...TOTAL_STYLE, numFmt: 'NT$#,##0', align: 'right' } };
    s1.cells[cellKey(9, 4)] = { raw: '=SUM(E4:E9)', style: { ...TOTAL_STYLE, numFmt: 'NT$#,##0', align: 'right' } };
    s1.cells[cellKey(9, 5)] = { raw: '=D10/C10', style: { ...TOTAL_STYLE, numFmt: '0.0%', align: 'right' } };
    s1.cells[cellKey(9, 6)] = {
      raw: '=IF(D10>C10,"整體超支","預算控管良好")',
      style: { ...TOTAL_STYLE, align: 'center' },
    };

    const s2 = createBlankSheet('sheet-notes', '備註說明', 30, 12);
    s2.colWidths = { 0: 180, 1: 360 };
    s2.cells[cellKey(0, 0)] = { raw: '跨工作表公式驗證', style: HEADER_STYLE };
    s2.cells[cellKey(0, 1)] = { raw: '自動引用數值', style: HEADER_STYLE };
    s2.cells[cellKey(1, 0)] = { raw: '總預算金額', style: { borders: THIN_BORDER } };
    s2.cells[cellKey(1, 1)] = {
      raw: "='月度預算表'!C10",
      style: { numFmt: 'NT$#,##0', align: 'right', bold: true, borders: THIN_BORDER },
    };

    return {
      title: '月度財務預算表.xlsx',
      data: { sheets: [s1, s2], activeSheetId: s1.id },
    };
  }

  if (templateId === 'excel-sales') {
    const s1 = createBlankSheet('sheet-sales', '年度銷售儀表板', 45, 16);
    s1.frozenRows = 3;
    s1.colWidths = { 0: 130, 1: 110, 2: 110, 3: 110, 4: 110, 5: 130, 6: 100 };
    s1.rowHeights = { 0: 36, 2: 28 };
    s1.merges = [{ sr: 0, sc: 0, er: 0, ec: 6 }];

    s1.cells[cellKey(0, 0)] = {
      raw: '2026 年度各地區季度銷售業績分析 (單位：千元)',
      style: { bold: true, fontSize: 14, color: '#ffffff', bgColor: '#0f766e', align: 'center' },
    };

    ['營運區域', 'Q1 業績', 'Q2 業績', 'Q3 業績', 'Q4 業績', '年度總計', '業績佔比'].forEach((h, c) => {
      s1.cells[cellKey(2, c)] = { raw: h, style: HEADER_STYLE };
    });

    const dataRows = [
      ['台北北區', '4200', '4680', '5120', '5890'],
      ['台中中區', '2850', '3120', '3450', '3920'],
      ['高雄南區', '2410', '2690', '2980', '3340'],
      ['日本東京', '3100', '3540', '4020', '4650'],
      ['新加坡亞太', '1950', '2280', '2640', '3150'],
    ];

    dataRows.forEach((row, idx) => {
      const r = idx + 3;
      const er = r + 1;
      s1.cells[cellKey(r, 0)] = { raw: row[0], style: { bold: true, borders: THIN_BORDER } };
      for (let q = 1; q <= 4; q++) {
        s1.cells[cellKey(r, q)] = {
          raw: row[q],
          style: { numFmt: '#,##0', align: 'right', borders: THIN_BORDER },
        };
      }
      s1.cells[cellKey(r, 5)] = {
        raw: `=SUM(B${er}:E${er})`,
        style: { numFmt: 'NT$#,##0', align: 'right', bold: true, borders: THIN_BORDER },
      };
      s1.cells[cellKey(r, 6)] = {
        raw: `=F${er}/$F$9`,
        style: { numFmt: '0.0%', align: 'right', borders: THIN_BORDER },
      };
    });

    s1.cells[cellKey(8, 0)] = { raw: '全公司總計', style: TOTAL_STYLE };
    ['B', 'C', 'D', 'E'].forEach((colL, i) => {
      s1.cells[cellKey(8, i + 1)] = {
        raw: `=SUM(${colL}4:${colL}8)`,
        style: { ...TOTAL_STYLE, numFmt: '#,##0', align: 'right' },
      };
    });
    s1.cells[cellKey(8, 5)] = {
      raw: '=SUM(F4:F8)',
      style: { ...TOTAL_STYLE, numFmt: 'NT$#,##0', align: 'right' },
    };
    s1.cells[cellKey(8, 6)] = {
      raw: '=SUM(G4:G8)',
      style: { ...TOTAL_STYLE, numFmt: '0.0%', align: 'right' },
    };

    s1.charts = [
      {
        id: 'chart-sales-1',
        type: 'bar',
        title: '各營運區域年度總業績 (千元)',
        range: 'A4:F8',
        x: 56,
        y: 280,
        width: 540,
        height: 265,
      },
    ];

    return {
      title: '銷售業績分析儀表板.xlsx',
      data: { sheets: [s1], activeSheetId: s1.id },
    };
  }

  const blank = createBlankSheet('sheet-1', '工作表1', 50, 20);
  return {
    title: '活頁簿 1.xlsx',
    data: { sheets: [blank], activeSheetId: blank.id },
  };
}
