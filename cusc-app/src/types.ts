export type AppModule = 'home' | 'word' | 'excel' | 'powerpoint';
export type EditorModule = Exclude<AppModule, 'home'>;

export interface DocumentTab {
  id: string;
  title: string;
  module: EditorModule;
  dirty?: boolean;
}

export interface WordPageSettings {
  margins: 'normal' | 'narrow' | 'moderate' | 'wide';
  orientation: 'portrait' | 'landscape';
  pageSize: 'A4' | 'Letter';
  pageColor: string;
  columns: 1 | 2 | 3;
  showRuler: boolean;
  showNavPane: boolean;
  showHeaderFooter: boolean;
  readMode: boolean;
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
  shortcut?: string;
  compact?: boolean;
}

export interface RibbonGroup {
  title: string;
  items: RibbonGroupItem[];
}

export interface RibbonTab {
  id: string;
  label: string;
  isFile?: boolean;
  groups: RibbonGroup[];
}

export interface SlideItem {
  id: string;
  title: string;
  subtitle: string;
  body: string;
  notes: string;
  theme: 'light' | 'blue' | 'dark' | 'warm';
  layout: 'title' | 'title-content' | 'two-column';
}

export interface SheetCell {
  raw: string;
  bold?: boolean;
  italic?: boolean;
  align?: 'left' | 'center' | 'right';
  bg?: string;
  color?: string;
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
