export type FileFormat = 'xlsx' | 'xls' | 'csv' | 'tsv';

export type CellType = 's' | 'n' | 'b' | 'd' | 'e';

export type BorderLine = 'thin' | 'medium' | 'thick' | 'dashed' | 'dotted' | 'double';

export interface BorderSide {
  style: BorderLine;
  /** #rrggbb */
  color?: string;
}

export interface CellBorders {
  top?: BorderSide;
  right?: BorderSide;
  bottom?: BorderSide;
  left?: BorderSide;
}

/** 样式只保留常用、可在 jspreadsheet 与 ExcelJS 之间映射的基础属性 */
export interface CellStyle {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  fontSize?: number;
  fontName?: string;
  /** #rrggbb */
  color?: string;
  /** #rrggbb */
  fill?: string;
  align?: 'left' | 'center' | 'right';
  valign?: 'top' | 'middle' | 'bottom';
  wrap?: boolean;
  border?: CellBorders;
}

export type StyleFacet =
  | 'bold'
  | 'italic'
  | 'underline'
  | 'strike'
  | 'fontSize'
  | 'fontName'
  | 'color'
  | 'fill'
  | 'align'
  | 'valign'
  | 'wrap'
  | 'border';

export const ALL_STYLE_FACETS: StyleFacet[] = [
  'bold',
  'italic',
  'underline',
  'strike',
  'fontSize',
  'fontName',
  'color',
  'fill',
  'align',
  'valign',
  'wrap',
  'border',
];

export interface CellModel {
  v: string | number | boolean | null;
  /** 格式化后的显示文本 */
  w?: string;
  /** 公式原文，不含前导 = */
  f?: string;
  /** 数字格式 */
  z?: string;
  t: CellType;
  s?: CellStyle;
}

export type SortDir = 'asc' | 'desc';

export interface SortState {
  col: number;
  dir: SortDir;
}

export type FilterOp =
  | 'contains'
  | 'notContains'
  | 'eq'
  | 'neq'
  | 'gt'
  | 'gte'
  | 'lt'
  | 'lte'
  | 'empty'
  | 'notEmpty';

export interface FilterCond {
  col: number;
  op: FilterOp;
  value: string;
}

export interface ViewState {
  sort?: SortState;
  filters: FilterCond[];
  /** 前 N 行视为标题（可含报表标题行 + 表头行）：固定在视图顶部，不参与排序/筛选 */
  headerRows: number;
  /** null = 原序；[] = 筛选结果为空；否则为视图 y → 模型行号 */
  viewRows: number[] | null;
}

export type SheetState = 'visible' | 'hidden' | 'veryHidden';

/** 工作表保护；raw 保留原文件的 sheetProtection 字段，保证未修改时原样写回 */
export interface SheetProtectionModel {
  sheet: true;
  raw?: Record<string, unknown>;
  options?: Record<string, unknown>;
}

export interface SheetModel {
  id: string;
  name: string;
  /** 文件中的原始名称；新建表为空字符串 */
  originalName: string;
  cells: Map<number, Map<number, CellModel>>;
  /** merge 锚点 A1 → [colspan, rowspan] */
  merges: Map<string, [number, number]>;
  /** 列宽（px） */
  colWidths: Map<number, number>;
  /** 行高（px） */
  rowHeights: Map<number, number>;
  /** 最大行/列，从 0 开始；空表为 -1 */
  maxRow: number;
  maxCol: number;
  view: ViewState;
  /** 本次会话新建 */
  isNew?: boolean;
  /** 发生过行列结构修改，保存时需重建 */
  structural?: boolean;
  /** 合并区域被修改过；补丁保存时用完整 merges 替换该表 */
  mergesChanged?: boolean;
  /** 工作表可见状态，默认 visible */
  state?: SheetState;
  stateChanged?: boolean;
  /** null / undefined 表示未保护 */
  protection?: SheetProtectionModel | null;
  protectionChanged?: boolean;
}

export interface RemovedSheet {
  id: string;
  name: string;
  index: number;
}

export interface WorkbookModel {
  filePath: string;
  fileName: string;
  format: FileFormat;
  encoding?: string;
  delimiter?: string;
  lineEnding?: '\n' | '\r\n';
  bom?: boolean;
  endsWithNewline?: boolean;
  sheets: SheetModel[];
  activeSheetId: string;
  lossyFeatures: string[];
  removedSheets: RemovedSheet[];
  fileSize?: number;
  /** 自动检测或用户指定的标题行假设，仅用于显示/排序对话框 */
  lastOpenDir?: string;
  /** 新建后尚未保存到磁盘 */
  isUntitled?: boolean;
  /** 工作表顺序被调整过 */
  sheetListChanged?: boolean;
}

export type SelectionKind = 'cell' | 'column' | 'row' | 'all';

export interface Selection {
  /** 视图坐标 */
  x1: number;
  y1: number;
  x2: number;
  y2: number;
  kind?: SelectionKind;
}

export interface ParsedSheetData {
  id: string;
  name: string;
  originalName: string;
  cells: Map<number, Map<number, CellModel>>;
  merges: Map<string, [number, number]>;
  colWidths: Map<number, number>;
  rowHeights: Map<number, number>;
  maxRow: number;
  maxCol: number;
}

export interface ParseBinaryRequest {
  kind: 'binary';
  format: 'xlsx' | 'xls';
  filePath: string;
  fileName: string;
  bytes: ArrayBuffer;
}

export interface ParseTextRequest {
  kind: 'text';
  format: 'csv' | 'tsv';
  filePath: string;
  fileName: string;
  text: string;
  encoding: string;
  delimiter?: string;
  lineEnding?: '\n' | '\r\n';
  bom?: boolean;
  endsWithNewline?: boolean;
}

export type ParseWorkerRequest = ParseBinaryRequest | ParseTextRequest;

export interface ParseWorkerResponse {
  id: number;
  ok: boolean;
  workbook?: WorkbookModel;
  error?: string;
}

export interface SaveSheetPayload {
  id: string;
  name: string;
  originalName: string;
  /** patch = 只改单元格；rebuild = 整表按模型重建 */
  kind: 'patch' | 'rebuild';
  isNew: boolean;
  maxRow: number;
  maxCol: number;
  /** rebuild 时使用：[row, col, cell] */
  cells?: Array<[number, number, CellModel]>;
  merges?: Array<[string, [number, number]]>;
  /** patch 表：用 merges 全量替换原文件的合并区域（合并/拆分后使用） */
  replaceMerges?: boolean;
  colWidths?: Array<[number, number]>;
  rowHeights?: Array<[number, number]>;
  /** 只在 stateChanged 时写回，避免补丁表误清原文件隐藏状态 */
  state?: SheetState;
  stateChanged?: boolean;
  protection?: SheetProtectionModel | null;
  protectionChanged?: boolean;
}

export interface SavePatch {
  sheetId: string;
  row: number;
  col: number;
  cell: CellModel | null;
  /** 用户显式修改过对齐/换行等样式，需要按模型写入 alignment */
  styleChanged?: boolean;
  /** 本次显式修改过的样式维度；省略表示沿用旧的 styleChanged 行为 */
  styleFacets?: StyleFacet[];
  /** 数字格式被显式修改（含清除），需要按模型写入或移除 numFmt */
  numFmtChanged?: boolean;
}

/** 用户拖拽调整过的行高/列宽，仅提交这些尺寸，避免纯单元格保存时重写整表尺寸 */
export interface DirtyDimensionRef {
  sheetId: string;
  kind: 'col' | 'row';
  index: number;
}

/** 显式修改过样式的单元格；facets 为与打开文件时相比发生变化的维度 */
export interface DirtyStyleRef {
  sheetId: string;
  row: number;
  col: number;
  facets: StyleFacet[];
  numFmtChanged: boolean;
}

export interface SaveXlsxRequest {
  mode: 'xlsx' | 'xls-to-xlsx';
  source: ArrayBuffer | null;
  sheets: SaveSheetPayload[];
  deletedSheetNames: string[];
  patches: SavePatch[];
}

export interface SaveXlsxResponse {
  id: number;
  ok: boolean;
  bytes?: ArrayBuffer;
  error?: string;
}

export interface TextFilePayload {
  text: string;
  encoding: string;
}

export interface InspectResult {
  size: number;
  lossyFeatures: string[];
}

export interface BackupEntry {
  id: string;
  originalPath: string;
  fileName: string;
  createdAt: number;
  size: number;
}

export interface SaveResult {
  backup: BackupEntry | null;
  path: string;
  bytesWritten: number;
}