export type OfficeAppType = 'hub' | 'word' | 'excel' | 'powerpoint';
export type DocumentKind = 'word' | 'excel' | 'powerpoint';
export type ThemeMode = 'light' | 'dark';

export interface RecentFileEntry {
  id: string;
  name: string;
  kind: DocumentKind;
  filePath?: string;
  updatedAt: number;
  previewText?: string;
}

export interface WordPageSetup {
  size: 'A4' | 'Letter' | 'B5';
  orientation: 'portrait' | 'landscape';
  margins: {
    top: number;    // mm
    right: number;  // mm
    bottom: number; // mm
    left: number;   // mm
  };
  headerText: string;
  footerText: string;
  showPageNumbers: boolean;
}

export interface WordDocumentState {
  html: string;
  pageSetup: WordPageSetup;
  rawDocxBuffer?: Uint8Array | null;
}

export interface OpenDocumentTab {
  id: string;
  kind: DocumentKind;
  title: string;
  filePath?: string;
  dirty: boolean;
  createdAt: number;
  updatedAt: number;
  wordData?: WordDocumentState;
  excelData?: ExcelWorkbookData;
  pptData?: PptPresentationData;
}

/* ==================== EXCEL TYPES ==================== */

export type HorizontalAlign = 'left' | 'center' | 'right';
export type VerticalAlign = 'top' | 'middle' | 'bottom';
export type BorderStyleKind = 'thin' | 'medium' | 'thick' | 'dashed' | 'double';

export interface BorderEdge {
  style: BorderStyleKind;
  color: string;
}

export interface CellBorders {
  top?: BorderEdge;
  right?: BorderEdge;
  bottom?: BorderEdge;
  left?: BorderEdge;
}

export interface CellStyle {
  fontFamily?: string;
  fontSize?: number;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string;
  bgColor?: string;
  align?: HorizontalAlign;
  valign?: VerticalAlign;
  wrapText?: boolean;
  numFmt?: string;
  borders?: CellBorders;
}

export interface ExcelCellData {
  /** Raw input value (string, number, boolean, or formula starting with '=') */
  raw: string;
  style?: CellStyle;
}

export interface MergeRange {
  sr: number;
  sc: number;
  er: number;
  ec: number;
}

export interface ExcelChartSpec {
  id: string;
  type: 'bar' | 'line' | 'pie';
  title: string;
  range: string; // e.g. "A1:B6"
  x: number;
  y: number;
  width: number;
  height: number;
}

export interface ConditionalRule {
  id: string;
  range: string;
  type: 'positiveNegative' | 'greaterThan' | 'lessThan';
  threshold?: number;
}

export interface ExcelSheetData {
  id: string;
  name: string;
  rowCount: number;
  colCount: number;
  cells: Record<string, ExcelCellData>; // key: "r,c" (0-indexed)
  colWidths: Record<number, number>;    // col index -> px
  rowHeights: Record<number, number>;   // row index -> px
  merges: MergeRange[];
  frozenRows: number;
  frozenCols: number;
  charts: ExcelChartSpec[];
  conditionalRules?: ConditionalRule[];
  tabColor?: string;
}

export interface ExcelWorkbookData {
  sheets: ExcelSheetData[];
  activeSheetId: string;
}

/* ==================== POWERPOINT TYPES ==================== */

export type SlideAspect = '16:9' | '4:3';
export type SlideTransition = 'none' | 'fade' | 'push' | 'wipe' | 'zoom';
export type ShapeKind =
  | 'rect'
  | 'roundRect'
  | 'ellipse'
  | 'triangle'
  | 'arrowRight'
  | 'line'
  | 'star';

export interface BaseSlideElement {
  id: string;
  type: 'text' | 'shape' | 'image' | 'table' | 'chart';
  x: number;      // logical canvas px (on 960px width coordinate space)
  y: number;
  w: number;
  h: number;
  rotation?: number;
  opacity?: number;
  zIndex?: number;
}

export interface SlideTextElement extends BaseSlideElement {
  type: 'text';
  text: string;
  fontFamily: string;
  fontSize: number; // pt
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  color: string;
  bgColor?: string;
  borderColor?: string;
  borderWidth?: number;
  align: HorizontalAlign;
  valign?: VerticalAlign;
  bullet?: boolean;
  lineHeight?: number;
}

export interface SlideShapeElement extends BaseSlideElement {
  type: 'shape';
  shape: ShapeKind;
  fill: string;
  stroke: string;
  strokeWidth: number;
  text?: string;
  textColor?: string;
  fontSize?: number;
  bold?: boolean;
}

export interface SlideImageElement extends BaseSlideElement {
  type: 'image';
  src: string; // data URL
  borderRadius?: number;
  objectFit?: 'contain' | 'cover' | 'fill';
}

export interface SlideTableElement extends BaseSlideElement {
  type: 'table';
  rows: string[][];
  headerBg: string;
  headerColor: string;
  cellBg: string;
  altCellBg: string;
  borderColor: string;
  fontSize: number;
}

export interface SlideChartSeries {
  name: string;
  values: number[];
  color: string;
}

export interface SlideChartElement extends BaseSlideElement {
  type: 'chart';
  chartType: 'bar' | 'line' | 'pie';
  title: string;
  categories: string[];
  series: SlideChartSeries[];
}

export type SlideElement =
  | SlideTextElement
  | SlideShapeElement
  | SlideImageElement
  | SlideTableElement
  | SlideChartElement;

export interface PptSlide {
  id: string;
  background: string;
  backgroundGradient?: string;
  transition: SlideTransition;
  notes: string;
  elements: SlideElement[];
}

export interface PptTheme {
  id: string;
  name: string;
  bg: string;
  bgGradient?: string;
  accent: string;
  accent2: string;
  titleColor: string;
  bodyColor: string;
  fontFamily: string;
}

export interface PptPresentationData {
  aspect: SlideAspect;
  themeId: string;
  slides: PptSlide[];
  activeSlideId: string;
}

/* ==================== ELECTRON PRELOAD BRIDGE ==================== */

export interface ElectronFileResult {
  canceled?: boolean;
  filePath?: string;
  fileName?: string;
  data?: Uint8Array;
}

export interface MacOfficeBridge {
  platform: string;
  isElectron: boolean;
  openFileDialog: (extensions?: string[]) => Promise<ElectronFileResult>;
  saveFileDialog: (options: {
    defaultName: string;
    extension: string;
    data: Uint8Array;
    existingPath?: string;
  }) => Promise<{ canceled?: boolean; filePath?: string; fileName?: string; error?: string }>;
  exportPdfDialog: (defaultName: string) => Promise<{ canceled?: boolean; filePath?: string; error?: string }>;
  onMenuAction: (callback: (action: string, payload?: unknown) => void) => () => void;
  onOpenExternalFile: (callback: (file: { filePath: string; fileName: string; data: Uint8Array }) => void) => () => void;
}

declare global {
  interface Window {
    macOffice?: MacOfficeBridge;
  }
}
