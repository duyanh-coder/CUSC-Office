export type AppModule = 'home' | 'word' | 'excel' | 'powerpoint';
export type EditorModule = Exclude<AppModule, 'home'>;
export type Lang = 'en' | 'vi';
export type WordContextType = 'none' | 'table' | 'image' | 'shape';

export interface DocumentTab {
  id: string;
  title: string;
  module: EditorModule;
  dirty?: boolean;
  initialHtml?: string;
  initialCells?: Record<string, SheetCell>;
  initialSlides?: SlideItem[];
}

export interface OfficeOptions {
  lang: Lang;
  defaultFont: string;
  defaultPaperSize: PaperSizeKey;
  defaultOrientation: 'portrait' | 'landscape';
  defaultMargins: 'normal' | 'narrow' | 'moderate' | 'wide';
  defaultSpellCheck: boolean;
  defaultPageColor: string;
}

export type WordViewMode = 'print' | 'web' | 'outline' | 'read';
export type PaperSizeKey = 'A3' | 'A4' | 'A5' | 'B4' | 'B5' | 'Letter' | 'Legal' | 'Custom';
export type PageNumberFormat = 'none' | 'number' | 'page_x' | 'page_x_of_y';
export type PageNumberPosition = 'bottom-right' | 'bottom-center' | 'bottom-left' | 'top-right';

export interface SelectionFormatState {
  fontName: string; // '' when mixed across selection
  fontSize: string; // '' when mixed across selection
  bold: boolean;
  italic: boolean;
  underline: boolean;
  strike: boolean;
}

export interface WordPageSettings {
  margins: 'normal' | 'narrow' | 'moderate' | 'wide';
  orientation: 'portrait' | 'landscape';
  pageSize: PaperSizeKey;
  customWidthMm: number;
  customHeightMm: number;
  pageColor: string;
  columns: 1 | 2 | 3;
  showRuler: boolean;
  showNavPane: boolean;
  showHeaderFooter: boolean;
  differentFirstPage: boolean;
  pageNumberFormat: PageNumberFormat;
  pageNumberPosition: PageNumberPosition;
  showPageGuides: boolean;
  viewMode: WordViewMode;
  zoom: number;
}

export interface RibbonGroupItem {
  id: string;
  label: string;
  icon?: string;
  command?: string;
  value?: string;
  active?: boolean;
  primary?: boolean;
  large?: boolean;
  shortcut?: string;
  compact?: boolean;
  tooltipTitle?: string;
  tooltipDesc?: string;
}

export interface RibbonGroup {
  title: string;
  items: RibbonGroupItem[];
  dialogCommand?: string;
  dialogTitle?: string;
}

export interface RibbonTab {
  id: string;
  label: string;
  isFile?: boolean;
  groups: RibbonGroup[];
}

export type PptAnimationType = 'none' | 'fade' | 'fly-left' | 'fly-bottom' | 'zoom' | 'bounce';
export type PptTransitionType = 'none' | 'fade' | 'slide-left' | 'slide-up' | 'zoom' | 'wipe';

export interface SlideBox {
  id: string;
  x: number;
  y: number;
  w: number;
  h: number;
  text: string;
  fontSize?: number;
  fontFamily?: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  align?: 'left' | 'center' | 'right';
  color?: string;
  bg?: string;
  borderColor?: string;
  animation?: PptAnimationType;
}

export interface SlideItem {
  id: string;
  title: string;
  subtitle: string;
  body: string;
  notes: string;
  theme: 'light' | 'blue' | 'dark' | 'warm';
  layout: 'title' | 'title-content' | 'two-column';
  boxes?: SlideBox[];
  transition?: PptTransitionType;
  transitionDuration?: number;
}

export interface SheetCell {
  raw: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  fontSize?: number;
  fontFamily?: string;
  align?: 'left' | 'center' | 'right';
  bg?: string;
  color?: string;
  numberFormat?: 'general' | 'number' | 'currency' | 'percent';
  wrap?: boolean;
  border?: boolean;
  borders?: {
    top?: boolean;
    right?: boolean;
    bottom?: boolean;
    left?: boolean;
  };
  note?: string;
}

export interface SheetData {
  name: string;
  cells: Record<string, SheetCell>;
}

export interface HealthStats {
  rssMB: number;
  heapMB: number;
  mode: string;
  bridgeOnline: boolean;
  docsDir?: string;
}

export interface LocalFileInfo {
  name: string;
  sizeBytes: number;
  updatedAt: string;
}

export interface ExcelUiState {
  bold: boolean;
  italic: boolean;
  underline: boolean;
  align: 'left' | 'center' | 'right';
  wrap: boolean;
  borders: { top: boolean; right: boolean; bottom: boolean; left: boolean };
  showGridlines: boolean;
  showFormulaBar: boolean;
  showHeadings: boolean;
  showFormulasMode: boolean;
  freezeTopRow: boolean;
  autoFilterEnabled: boolean;
  orientation: 'portrait' | 'landscape';
}
