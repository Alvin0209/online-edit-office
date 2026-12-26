export type DocType = 'doc' | 'sheet' | 'slide' | 'pdf';

export type DocRole = 'owner' | 'editor' | 'commenter' | 'viewer';

export type OrgNodeType = 'department' | 'team' | 'folder';

export interface OrgNodeDto {
  id: string;
  parentId: string | null;
  name: string;
  nodeType: OrgNodeType;
  sortOrder: number;
  directDocCount: number;
  totalDocCount: number;
  /** Effective role of the requesting user on this org node (`null` when traverse-only). */
  myRole?: DocRole | null;
  /** True when the requesting user can upload/create/move documents into this folder. */
  canWrite?: boolean;
  /** Alias of `canWrite` for Drive upload ergonomics. */
  canUpload?: boolean;
  /** True when the requesting user can manage folder ACLs, rename, or delete this node. */
  canManage?: boolean;
  /** True when shown solely as an ancestor breadcrumb leading to a permitted descendant. */
  isTraverseOnly?: boolean;
  /** True when `myRole` is inherited from an ancestor org node rather than set directly. */
  roleInherited?: boolean;
  inheritedFromId?: string | null;
  inheritedFromName?: string | null;
  /** Count of visible direct child org nodes/folders. */
  childFolderCount?: number;
  createdAt: string;
  updatedAt: string;
}

export interface OrgNodeAclEntryDto {
  userId: string;
  role: DocRole;
  name: string;
  email: string;
  avatarColor: string;
  source: 'direct' | 'inherited';
  inheritedFromId?: string | null;
  inheritedFromName?: string | null;
}

export interface OrgNodeAclResponseDto {
  nodeId: string;
  nodeName: string;
  myRole: DocRole;
  canManage: boolean;
  inherited: boolean;
  sourceNodeId?: string | null;
  sourceNodeName?: string | null;
  entries: OrgNodeAclEntryDto[];
}

export type SnapshotKind =
  | 'initial'
  | 'auto_checkpoint'
  | 'named_version'
  | 'pre_restore_backup'
  | 'approval_freeze';

export const YDOC_ROOTS = {
  META: 'meta',
  COMMENTS: 'comments',
  ASSETS: 'assets',
  PROSEMIRROR: 'prosemirror',
  WORKBOOK: 'workbook',
  SLIDES: 'slides',
  PDF_LAYERS: 'pdfLayers',
} as const;

export const WS_CLOSE_CODES = {
  ROLE_REVOKED: 4401,
  FORBIDDEN_WRITE: 4403,
  EPOCH_MISMATCH: 4409,
} as const;

export const STATELESS_EVENTS = {
  EPOCH_RESET: 'EPOCH_RESET',
  ROLE_UPDATED: 'ROLE_UPDATED',
  CLOSE_ROOM: 'CLOSE_ROOM',
  SNAPSHOT_SAVED: 'SNAPSHOT_SAVED',
  WAL_SAVED: 'WAL_SAVED',
  WAL_SAVE_FAILED: 'WAL_SAVE_FAILED',
} as const;

export interface CollabJwtPayload {
  sub: string;
  name: string;
  avatarColor: string;
  docId: string;
  docType: DocType;
  role: DocRole;
  docEpoch: number;
  iat?: number;
  exp?: number;
}

export interface AssetManifestItem {
  assetId: string;
  sha256: string;
  mimeType: string;
  byteSize: number;
  refType:
    | 'image'
    | 'attachment'
    | 'pdf_base'
    | 'stamp'
    | 'doc_source'
    | 'sheet_source'
    | 'slide_source'
    | 'pptx_source';
  objectKey?: string;
}

export interface ImportWarning {
  code: string;
  feature: string;
  count: number;
  message: string;
}

export interface CommentAnchor {
  kind: 'doc_mark' | 'sheet_range' | 'pdf_rect';
  markId?: string;
  sheetId?: string;
  startRowId?: string;
  endRowId?: string;
  startColId?: string;
  endColId?: string;
  pageNumber?: number;
  rects?: NormalizedRect[];
}

export interface NormalizedRect {
  x: number;
  y: number;
  w: number;
  h: number;
}

export type PdfAnnotationType =
  | 'highlight'
  | 'underline'
  | 'strikeout'
  | 'ink'
  | 'freetext'
  | 'rect'
  | 'stamp';

export interface PdfAnnotationData {
  id: string;
  pageNumber: number;
  type: PdfAnnotationType;
  rects: NormalizedRect[];
  inkPaths?: Array<Array<[number, number]>>;
  textQuote?: {
    exact: string;
    prefix: string;
    suffix: string;
  };
  style: {
    color: string;
    opacity: number;
    strokeWidth?: number;
    fontSize?: number;
  };
  content?: string;
  commentThreadId?: string;
  authorId: string;
  createdAt: number;
  updatedAt: number;
}

export interface DocPageSetup {
  pageWidthPx?: number;
  pageHeightPx?: number;
  marginTopPx?: number;
  marginRightPx?: number;
  marginBottomPx?: number;
  marginLeftPx?: number;
  orientation?: 'portrait' | 'landscape';
  headerText?: string;
  footerText?: string;
}

export interface SheetDefinedName {
  id: string;
  name: string;
  formulaOrRefString: string;
  comment?: string;
  localSheetId?: string;
  hidden?: boolean;
}

export interface SheetCellData {
  v?: string | number | boolean | null;
  f?: string;
  si?: string;
  s?: string;
  t?: number;
  /** Univer IDocumentData for rich-text runs and inline hyperlinks */
  p?: Record<string, unknown>;
  custom?: Record<string, unknown>;
}

export type SheetChartType =
  | 'column'
  | 'stacked_column'
  | 'bar'
  | 'line'
  | 'area'
  | 'pie'
  | 'doughnut'
  | 'combo'
  | 'scatter';

export type SheetChartPalette = 'business' | 'ocean' | 'emerald' | 'warm' | 'vivid';

export interface SheetChartSeriesSpec {
  name?: string;
  valuesRange: string;
  color?: string;
  seriesType?: 'column' | 'line';
  yAxis?: 'left' | 'right';
}

export interface SheetChartConfig {
  id: string;
  sheetId: string;
  chartType: SheetChartType;
  title: string;
  subtitle?: string;
  /** Single A1 data block (e.g. "A4:D12" or "'利润表'!A3:D10") */
  dataRange?: string;
  /** Optional explicit categories range (e.g. "A5:A12") */
  categoriesRange?: string;
  /** Optional explicit series ranges (supports multi-axis combo & cross-sheet series) */
  series?: SheetChartSeriesSpec[];
  /** 0-based Excel top-left cell anchor (embedded inside worksheet grid, scrolls & zooms 1:1 with cells) */
  anchorRow?: number;
  anchorCol?: number;
  /** Sub-cell pixel offset from top-left of anchor cell (preserves exact dragged position) */
  anchorRowOffset?: number;
  anchorColOffset?: number;
  /** Number of columns/rows spanned inside the worksheet grid */
  colSpan?: number;
  rowSpan?: number;
  /** True when user explicitly dragged/resized on canvas so exact w/h are preserved on reload */
  customSized?: boolean;
  /** Legacy fallback pixel dimensions/offsets (kept for backward compatibility & .xlsx export sizing) */
  x: number;
  y: number;
  w: number;
  h: number;
  showLegend?: boolean;
  legendPosition?: 'top' | 'bottom' | 'right';
  showDataLabels?: boolean;
  smooth?: boolean;
  palette?: SheetChartPalette;
  unitSuffix?: string;
}

export type SlideElementType =
  | 'title'
  | 'text'
  | 'card'
  | 'shape'
  | 'image'
  | 'line'
  | 'table'
  | 'chart';

export type SlideShapeKind =
  | 'rect'
  | 'roundRect'
  | 'ellipse'
  | 'triangle'
  | 'diamond'
  | 'hexagon'
  | 'octagon'
  | 'plus'
  | 'star5'
  | 'rightArrow'
  | 'leftArrow'
  | 'upArrow'
  | 'downArrow'
  | 'chevron'
  | 'pentagon'
  | 'parallelogram'
  | 'line'
  | 'connector'
  | 'custom';

export interface SlideTextRun {
  text: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string;
  fontSize?: number;
  fontFamily?: string;
  letterSpacing?: number;
  /** PowerPoint character casing and baseline controls. */
  textTransform?: 'uppercase';
  smallCaps?: boolean;
  verticalAlign?: 'super' | 'sub';
  href?: string;
  slideJumpIndex?: number;
}

export interface SlideParagraph {
  runs: SlideTextRun[];
  align?: 'left' | 'center' | 'right' | 'justify';
  bullet?: string;
  bulletColor?: string;
  bulletFontFamily?: string;
  bulletFontSize?: number;
  emptyFontSize?: number;
  level?: number;
  spaceBefore?: number;
  spaceAfter?: number;
  lineHeight?: number;
  lineHeightPx?: number;
  marginLeft?: number;
  indent?: number;
}

export interface SlideTableBorderSide {
  color?: string;
  width?: number;
  dash?: 'solid' | 'dashed' | 'dotted';
  none?: boolean;
}

export interface SlideTableCell {
  text: string;
  paragraphs?: SlideParagraph[];
  bgColor?: string;
  borderColor?: string;
  borderTop?: SlideTableBorderSide;
  borderRight?: SlideTableBorderSide;
  borderBottom?: SlideTableBorderSide;
  borderLeft?: SlideTableBorderSide;
  padding?: [number, number, number, number];
  colSpan?: number;
  rowSpan?: number;
  valign?: 'top' | 'middle' | 'bottom';
  hidden?: boolean;
}

export interface SlideTableData {
  colWidths: number[];
  rowHeights: number[];
  rows: SlideTableCell[][];
}

export interface SlideChartSeries {
  name: string;
  color?: string;
  values: number[];
  pointColors?: Array<string | undefined>;
}

export interface SlideChartData {
  chartType: 'bar' | 'col' | 'line' | 'pie' | 'doughnut' | 'area';
  /** OOXML bar/col/area chart grouping mode. */
  grouping?: 'clustered' | 'stacked' | 'percentStacked';
  title?: string;
  categories: string[];
  series: SlideChartSeries[];
  /** When true, horizontal bar categories are rendered top-to-bottom in index order; false = PowerPoint minMax (idx 0 at bottom) */
  catReverseOrder?: boolean;
  gapWidth?: number;
  showDataLabels?: boolean;
  dataLabelFormat?: string;
  dataLabelColor?: string;
  dataLabelFontSize?: number;
  dataLabelBold?: boolean;
  axisColor?: string;
  gridColor?: string;
  catLabelColor?: string;
  catLabelFontSize?: number;
  valLabelColor?: string;
  valLabelFontSize?: number;
  valMin?: number;
  valMax?: number;
  showLegend?: boolean;
  legendPos?: 'b' | 't' | 'l' | 'r' | 'tr';
  firstSliceAng?: number;
  titleColor?: string;
  titleFontSize?: number;
  showCatGridlines?: boolean;
  showValGridlines?: boolean;
  bgColor?: string;
  plotBgColor?: string;
  borderColor?: string;
}

export interface SlideImageCrop {
  top: number;
  right: number;
  bottom: number;
  left: number;
}

export interface SlideElementData {
  id: string;
  type: SlideElementType;
  /** Position & size in logical slide canvas coordinates (default 960x540 for 16:9) */
  x: number;
  y: number;
  w: number;
  h: number;
  content: string;
  bgColor?: string;
  bgGradient?: string;
  textColor?: string;
  fontSize?: number;
  fontFamily?: string;
  bold?: boolean;
  italic?: boolean;
  align?: 'left' | 'center' | 'right' | 'justify';
  valign?: 'top' | 'middle' | 'bottom';
  /** Top, Right, Bottom, Left padding in logical px */
  padding?: [number, number, number, number];
  /** PowerPoint bodyPr wrap="none" — keep single-line without wrapping */
  noWrap?: boolean;
  /** DrawingML bodyPr vert mapping for vertical East-Asian text boxes. */
  textOrientation?: 'horizontal' | 'vertical-rl' | 'vertical-lr';
  /** DrawingML bodyPr autofit mode (noAutofit / normAutofit / spAutoFit). */
  autoFit?: 'none' | 'normal' | 'shape';
  /** DrawingML normAutofit fontScale ratio (e.g. 0.85 for 85%). */
  fontScale?: number;
  /** Rich multi-paragraph / multi-run text formatting */
  paragraphs?: SlideParagraph[];
  /** Shape & vector styling */
  shapeKind?: SlideShapeKind;
  /** Exact ECMA-376 DrawingML preset geometry name (187 standard shapes). */
  presetGeom?: string;
  /** Explicit OOXML <a:avLst> adjustment values for presetGeom (e.g. { adj: 25000 }). */
  adjustValues?: Record<string, number>;
  borderColor?: string;
  borderWidth?: number;
  borderDash?: 'solid' | 'dashed' | 'dotted';
  borderRadius?: number;
  shadow?: string;
  textShadow?: string;
  rotation?: number;
  flipH?: boolean;
  flipV?: boolean;
  opacity?: number;
  /** Custom OOXML geometry SVG path */
  customSvgPath?: string;
  customSvgViewBox?: [number, number];
  /** Line / connector arrowheads */
  lineStartArrow?: boolean;
  lineEndArrow?: boolean;
  /** Embedded image asset reference & optional OOXML srcRect crop ratios (0..1) */
  imageAssetId?: string;
  imageUrl?: string;
  imageFit?: 'fill' | 'contain' | 'cover';
  imageCrop?: SlideImageCrop;
  /** Shape-level click hyperlink or internal slide jump */
  href?: string;
  slideJumpIndex?: number;
  /** Native PowerPoint table */
  table?: SlideTableData;
  /** Native PowerPoint DrawingML chart */
  chart?: SlideChartData;
  /** Marks decorative shapes inherited from slideMaster / slideLayout */
  fromMaster?: boolean;
}

export interface SlidePageData {
  id: string;
  title: string;
  background: string;
  backgroundGradient?: string;
  backgroundImageUrl?: string;
  slideWidth?: number;
  slideHeight?: number;
  notes?: string;
  /** Original OOXML part identity used by the package passthrough exporter. */
  sourcePartPath?: string;
  /** Original zero-based slide order. */
  sourceOrder?: number;
  /** Fingerprint of the logical projection at import time. */
  sourceFingerprint?: string;
  elements: SlideElementData[];
}

export interface SlidePackageSource {
  /** SHA-256 of the imported PPTX package. */
  sha256: string;
  fileName?: string;
  /** Original slide part path and logical projection fingerprint in slide order. */
  slides: Array<{ partPath: string; fingerprint: string }>;
  /** Versioned metadata so future exporters can evolve the contract safely. */
  version: 1;
}

export interface SlideEmbeddedFont {
  family: string;
  weight?: 'normal' | 'bold';
  style?: 'normal' | 'italic';
  url: string;
  assetId?: string;
  format?: 'truetype' | 'opentype' | 'woff2';
}

export interface UnifiedDocEnvelope {
  envelopeVersion: '1.0.0';
  docId: string;
  docType: DocType;
  schemaVersion: '1.0';
  docEpoch: number;
  versionNo: number;
  createdAt: string;
  crdtState: {
    engine: 'yjs';
    encoding: 'yjs-v2-zstd' | 'yjs-v2';
    stateVectorB64: string;
    storageMode: 'inline' | 'object_ref';
    inlineBase64?: string;
    objectKey?: string;
    byteSize: number;
    sha256: string;
  };
  canonicalView?: {
    format: string;
    storageMode: 'inline' | 'object_ref';
    objectKey?: string;
    plainTextExcerpt: string;
  };
  assetManifest: AssetManifestItem[];
}

export interface StatelessControlMessage {
  type: (typeof STATELESS_EVENTS)[keyof typeof STATELESS_EVENTS];
  docId: string;
  newEpoch?: number;
  versionNo?: number;
  restoredBy?: string;
  userId?: string;
  role?: DocRole;
  seq?: number;
  /** Map of Yjs clientID (stringified) -> durably persisted clock after WAL commit */
  persistedClocks?: Record<string, number>;
  error?: string;
  timestamp: number;
}
