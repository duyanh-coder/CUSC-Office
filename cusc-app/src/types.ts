export type AppModule = 'home' | 'word' | 'excel' | 'powerpoint';

export interface RibbonGroupItem {
  id: string;
  label: string;
  icon?: string;
  command?: string;
  value?: string;
  active?: boolean;
  primary?: boolean;
  shortcut?: string;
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
}
