import React, { useEffect, useImperativeHandle, useMemo, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import { ExcelUiState, Lang, SheetCell, SheetData } from '../types';
import { FluentIcon } from '../icons/Office2024Icons';
import { DraggableDialog } from './DraggableDialog';
import { isNativeDesktop, nativeExportPdf, nativeGetPrinters, nativeOpenFile, nativePrintSystem, nativePrintWithSettings, nativeSaveFile } from '../utils/nativeBridge';

export interface ExcelEditorHandle {
  execCommand: (cmd: string, value?: string) => void;
  openXlsxFile: (file: File) => Promise<void>;
  openXlsxBuffer: (buf: ArrayBuffer) => void;
}

interface ExcelEditorProps {
  docTitle: string;
  lang: Lang;
  initialCells?: Record<string, SheetCell>;
  onStatsChange: (stats: string) => void;
  onFormatPainterChange?: (active: boolean) => void;
  onUiStateChange?: (state: ExcelUiState) => void;
  onDirty?: () => void;
  onSaved?: () => void;
}

const COLS = Array.from({ length: 26 }, (_, i) => String.fromCharCode(65 + i)); // A..Z
const ROWS = Array.from({ length: 60 }, (_, i) => i + 1);

interface FormulaDef {
  name: string;
  syntax: string;
  descEn: string;
  descVi: string;
  category: 'Math' | 'Stats' | 'Logic' | 'Text';
}

const FORMULA_CATALOG: FormulaDef[] = [
  { name: 'SUM', syntax: 'SUM(D2:D10)', descEn: 'Adds all numbers in a range of cells.', descVi: 'Tính tổng các số trong vùng ô.', category: 'Math' },
  { name: 'AVERAGE', syntax: 'AVERAGE(D2:D10)', descEn: 'Returns the average (arithmetic mean).', descVi: 'Tính trung bình cộng.', category: 'Stats' },
  { name: 'MIN', syntax: 'MIN(D2:D10)', descEn: 'Returns the smallest number in a set.', descVi: 'Tìm giá trị nhỏ nhất.', category: 'Stats' },
  { name: 'MAX', syntax: 'MAX(D2:D10)', descEn: 'Returns the largest value in a set.', descVi: 'Tìm giá trị lớn nhất.', category: 'Stats' },
  { name: 'COUNT', syntax: 'COUNT(D2:D10)', descEn: 'Counts cells that contain numbers.', descVi: 'Đếm số ô chứa giá trị số.', category: 'Stats' },
  { name: 'COUNTA', syntax: 'COUNTA(A2:A10)', descEn: 'Counts non-empty cells in a range.', descVi: 'Đếm số ô không rỗng.', category: 'Stats' },
  { name: 'IF', syntax: 'IF(B2>5,"High","Low")', descEn: 'Checks a condition and returns one value if TRUE.', descVi: 'Kiểm tra điều kiện Đúng/Sai.', category: 'Logic' },
  { name: 'ROUND', syntax: 'ROUND(D2,0)', descEn: 'Rounds a number to a specified number of digits.', descVi: 'Làm tròn số theo chữ số thập phân.', category: 'Math' },
  { name: 'ABS', syntax: 'ABS(B2)', descEn: 'Returns the absolute value of a number.', descVi: 'Trả về giá trị tuyệt đối.', category: 'Math' },
  { name: 'SQRT', syntax: 'SQRT(B2)', descEn: 'Returns the positive square root.', descVi: 'Tính căn bậc hai.', category: 'Math' },
  { name: 'POWER', syntax: 'POWER(B2,2)', descEn: 'Returns the result of a number raised to a power.', descVi: 'Tính lũy thừa.', category: 'Math' },
  { name: 'UPPER', syntax: 'UPPER(A2)', descEn: 'Converts text to uppercase.', descVi: 'Chuyển văn bản thành chữ HOA.', category: 'Text' },
  { name: 'LOWER', syntax: 'LOWER(A2)', descEn: 'Converts text to lowercase.', descVi: 'Chuyển văn bản thành chữ thường.', category: 'Text' },
  { name: 'LEN', syntax: 'LEN(A2)', descEn: 'Returns the number of characters in text.', descVi: 'Đếm số ký tự trong ô.', category: 'Text' },
];

function cellKey(col: string, row: number) {
  return `${col}${row}`;
}

function parseRef(ref: string): { col: number; row: number } | null {
  const m = /^\$?([A-Z]+)\$?(\d+)$/.exec(ref.trim().toUpperCase());
  if (!m) return null;
  let col = 0;
  for (let i = 0; i < m[1].length; i++) {
    col = col * 26 + (m[1].charCodeAt(i) - 64);
  }
  return { col: col - 1, row: Number(m[2]) };
}

function normalizeRef(ref: string): string {
  return ref.replace(/\$/g, '').trim().toUpperCase();
}

function expandRange(startRef: string, endRef: string): string[] {
  const s = parseRef(startRef);
  const e = parseRef(endRef);
  if (!s || !e) return [];
  const keys: string[] = [];
  for (let c = Math.min(s.col, e.col); c <= Math.max(s.col, e.col); c++) {
    for (let r = Math.min(s.row, e.row); r <= Math.max(s.row, e.row); r++) {
      if (c >= 0 && c < COLS.length && r >= 1 && r <= ROWS.length) {
        keys.push(`${COLS[c]}${r}`);
      }
    }
  }
  return keys;
}

function splitTopLevelArgs(str: string): string[] {
  const args: string[] = [];
  let depth = 0;
  let inQuote: string | null = null;
  let cur = '';
  for (let i = 0; i < str.length; i++) {
    const ch = str[i];
    if (inQuote) {
      cur += ch;
      if (ch === inQuote) inQuote = null;
    } else if (ch === '"' || ch === "'") {
      inQuote = ch;
      cur += ch;
    } else if (ch === '(') {
      depth++;
      cur += ch;
    } else if (ch === ')') {
      depth = Math.max(0, depth - 1);
      cur += ch;
    } else if (ch === ',' && depth === 0) {
      args.push(cur.trim());
      cur = '';
    } else {
      cur += ch;
    }
  }
  if (cur.trim() !== '' || args.length > 0) args.push(cur.trim());
  return args;
}

function toNumber(val: string): number {
  const cleaned = val.trim().replace(/,/g, '');
  if (cleaned === '') return NaN;
  return Number(cleaned);
}

function evalFormula(raw: string, cells: Record<string, SheetCell>, depth = 0): string {
  if (!raw.startsWith('=') || depth > 12) return raw;
  let expr = raw.slice(1).trim();
  if (!expr) return '';

  // Auto-close missing trailing parentheses
  const openCount = (expr.match(/\(/g) || []).length;
  const closeCount = (expr.match(/\)/g) || []).length;
  if (openCount > closeCount) {
    expr += ')'.repeat(openCount - closeCount);
  }

  // Direct single cell reference: =A1 or =$A$1
  if (/^\$?[A-Z]+\$?\d+$/i.test(expr)) {
    const key = normalizeRef(expr);
    const targetRaw = cells[key]?.raw ?? '';
    if (targetRaw === '') return '0';
    return evalFormula(targetRaw, cells, depth + 1);
  }

  // Direct quoted string
  if (/^"[^"]*"$/.test(expr) || /^'[^']*'$/.test(expr)) {
    return expr.slice(1, -1);
  }

  // Top-level IF(cond, trueVal, falseVal)
  const ifStart = /^IF\(([\s\S]+)\)$/i.exec(expr);
  if (ifStart) {
    const args = splitTopLevelArgs(ifStart[1]);
    if (args.length >= 2) {
      const condRaw = args[0];
      const condResolved = condRaw.replace(/\$?[A-Z]+\$?\d+/gi, (ref) => {
        const key = normalizeRef(ref);
        const v = evalFormula(cells[key]?.raw || '0', cells, depth + 1);
        const n = toNumber(v);
        return Number.isNaN(n) ? JSON.stringify(v) : String(n);
      });
      try {
        const jsCond = condResolved
          .replace(/<>/g, '!==')
          .replace(/(?<![<>!])=(?!=)/g, '===');
        const ok = Function(`"use strict"; return (${jsCond})`)();
        const chosen = (ok ? args[1] : (args[2] ?? 'FALSE')).trim();
        if (/^["'].*["']$/.test(chosen)) return chosen.slice(1, -1);
        return evalFormula('=' + chosen, cells, depth + 1);
      } catch {
        return '#VALUE!';
      }
    }
  }

  // Evaluate innermost function calls iteratively (supports nested & compound expressions like =SUM(A1:A3)+10)
  let working = expr;
  const fnRx = /\b(SUM|AVERAGE|AVG|MIN|MAX|COUNT|COUNTA|ROUND|ABS|SQRT|POWER|INT|MOD|UPPER|LOWER|LEN|TRIM)\(([^()]*)\)/i;
  for (let pass = 0; pass < 20; pass++) {
    const m = fnRx.exec(working);
    if (!m) break;
    const fn = m[1].toUpperCase();
    const inner = m[2].trim();
    const args = inner === '' ? [] : splitTopLevelArgs(inner);
    let replacement = '0';

    if (fn === 'SUM' || fn === 'AVERAGE' || fn === 'AVG' || fn === 'MIN' || fn === 'MAX' || fn === 'COUNT' || fn === 'COUNTA') {
      const nums: number[] = [];
      let nonEmpty = 0;
      for (const arg of args) {
        const rangeParts = /^\$?([A-Z]+\$?\d+):\$?([A-Z]+\$?\d+)$/i.exec(arg);
        if (rangeParts) {
          const keys = expandRange(rangeParts[1], rangeParts[2]);
          for (const k of keys) {
            const r = cells[k]?.raw || '';
            if (r !== '') nonEmpty++;
            const ev = evalFormula(r, cells, depth + 1);
            const v = toNumber(ev);
            if (!Number.isNaN(v) && r !== '') nums.push(v);
          }
        } else if (/^\$?[A-Z]+\$?\d+$/i.test(arg)) {
          const k = normalizeRef(arg);
          const r = cells[k]?.raw || '';
          if (r !== '') nonEmpty++;
          const ev = evalFormula(r, cells, depth + 1);
          const v = toNumber(ev);
          if (!Number.isNaN(v) && r !== '') nums.push(v);
        } else {
          const ev = evalFormula('=' + arg, cells, depth + 1);
          const v = toNumber(ev);
          if (ev !== '') nonEmpty++;
          if (!Number.isNaN(v)) nums.push(v);
        }
      }
      if (fn === 'COUNTA') replacement = String(nonEmpty);
      else if (fn === 'COUNT') replacement = String(nums.length);
      else if (nums.length === 0) replacement = '0';
      else if (fn === 'SUM') replacement = String(nums.reduce((a, b) => a + b, 0));
      else if (fn === 'AVERAGE' || fn === 'AVG') replacement = String(nums.reduce((a, b) => a + b, 0) / nums.length);
      else if (fn === 'MIN') replacement = String(Math.min(...nums));
      else if (fn === 'MAX') replacement = String(Math.max(...nums));
    } else if (fn === 'ROUND' || fn === 'ABS' || fn === 'SQRT' || fn === 'POWER' || fn === 'INT' || fn === 'MOD') {
      const parts = args.map((p) => toNumber(evalFormula('=' + p, cells, depth + 1)));
      if (fn === 'ABS') replacement = !Number.isNaN(parts[0]) ? String(Math.abs(parts[0])) : '#VALUE!';
      else if (fn === 'SQRT') replacement = !Number.isNaN(parts[0]) && parts[0] >= 0 ? String(Math.sqrt(parts[0])) : '#NUM!';
      else if (fn === 'INT') replacement = !Number.isNaN(parts[0]) ? String(Math.floor(parts[0])) : '#VALUE!';
      else if (fn === 'ROUND') {
        const dec = Math.max(0, Math.trunc(parts[1] || 0));
        const factor = Math.pow(10, dec);
        replacement = !Number.isNaN(parts[0]) ? String(Math.round(parts[0] * factor) / factor) : '#VALUE!';
      } else if (fn === 'POWER') {
        replacement = !Number.isNaN(parts[0]) && !Number.isNaN(parts[1]) ? String(Math.pow(parts[0], parts[1])) : '#VALUE!';
      } else if (fn === 'MOD') {
        replacement = !Number.isNaN(parts[0]) && parts[1] ? String(parts[0] % parts[1]) : '#DIV/0!';
      }
    } else if (fn === 'UPPER' || fn === 'LOWER' || fn === 'LEN' || fn === 'TRIM') {
      const rawArg = (args[0] || '').trim();
      let val = rawArg;
      if (/^\$?[A-Z]+\$?\d+$/i.test(rawArg)) {
        val = evalFormula(cells[normalizeRef(rawArg)]?.raw || '', cells, depth + 1);
      } else if (/^["'].*["']$/.test(rawArg)) {
        val = rawArg.slice(1, -1);
      }
      if (fn === 'UPPER') return val.toUpperCase();
      if (fn === 'LOWER') return val.toLowerCase();
      if (fn === 'TRIM') return val.trim();
      if (fn === 'LEN') replacement = String(val.length);
    }

    working = working.slice(0, m.index) + replacement + working.slice(m.index + m[0].length);
  }

  // Arithmetic expression with cell references (supports $A$1, %, ^)
  try {
    const replaced = working
      .replace(/\$?[A-Z]+\$?\d+/gi, (ref) => {
        const key = normalizeRef(ref);
        const ev = evalFormula(cells[key]?.raw || '0', cells, depth + 1);
        const v = toNumber(ev);
        return Number.isNaN(v) ? '0' : String(v);
      })
      .replace(/(\d+(?:\.\d+)?)%/g, '($1/100)')
      .replace(/\^/g, '**');

    if (/^[0-9+\-*/().\s*]+$/.test(replaced)) {
      const res = Function(`"use strict"; return (${replaced})`)();
      if (typeof res === 'number') {
        if (!Number.isFinite(res)) return '#DIV/0!';
        // Avoid floating point noise like 0.30000000000000004
        return String(Number(res.toPrecision(12)));
      }
    }
  } catch {
    return '#ERR!';
  }
  return '#FORMULA';
}

function shiftFormulaRefs(formula: string, dc: number, dr: number): string {
  if (!formula.startsWith('=')) return formula;
  return formula.replace(/(\$?)([A-Z]+)(\$?)(\d+)/gi, (_m, absC, colStr, absR, rowStr) => {
    const upperCol = colStr.toUpperCase();
    const colIdx = upperCol.charCodeAt(0) - 65;
    const rowNum = Number(rowStr);
    const nextCol = absC ? colIdx : Math.max(0, Math.min(COLS.length - 1, colIdx + dc));
    const nextRow = absR ? rowNum : Math.max(1, Math.min(ROWS.length, rowNum + dr));
    return `${absC}${COLS[nextCol]}${absR}${nextRow}`;
  });
}

function autoCloseFormulaParens(raw: string): string {
  if (!raw.startsWith('=')) return raw;
  let open = 0;
  let inQuote: string | null = null;
  for (let i = 1; i < raw.length; i++) {
    const ch = raw[i];
    if (inQuote) {
      if (ch === inQuote) inQuote = null;
    } else if (ch === '"' || ch === "'") {
      inQuote = ch;
    } else if (ch === '(') {
      open++;
    } else if (ch === ')') {
      if (open > 0) open--;
    }
  }
  return open > 0 ? raw + ')'.repeat(open) : raw;
}

function cycleSingleRefToken(absC: string, col: string, absR: string, row: string): string {
  if (!absC && !absR) return `$${col}$${row}`; // A1 -> $A$1
  if (absC && absR) return `${col}$${row}`;   // $A$1 -> A$1
  if (!absC && absR) return `$${col}${row}`;  // A$1 -> $A1
  return `${col}${row}`;                      // $A1 -> A1
}

function cycleAbsoluteRefAtCursor(text: string, cursorPos: number): { next: string; nextPos: number } {
  if (!text.startsWith('=')) return { next: text, nextPos: cursorPos };
  const rx = /(\$?)([A-Z]+)(\$?)(\d+)/gi;
  const matches: { index: number; len: number; absC: string; col: string; absR: string; row: string }[] = [];
  let m: RegExpExecArray | null;
  while ((m = rx.exec(text)) !== null) {
    matches.push({ index: m.index, len: m[0].length, absC: m[1], col: m[2].toUpperCase(), absR: m[3], row: m[4] });
  }
  if (matches.length === 0) return { next: text, nextPos: cursorPos };
  let target = matches.find((tok) => cursorPos >= tok.index && cursorPos <= tok.index + tok.len);
  if (!target) {
    target = [...matches].reverse().find((tok) => tok.index <= cursorPos) || matches[matches.length - 1];
  }
  const cycled = cycleSingleRefToken(target.absC, target.col, target.absR, target.row);
  const next = text.slice(0, target.index) + cycled + text.slice(target.index + target.len);
  return { next, nextPos: target.index + cycled.length };
}

function extractFormulaRefKeys(formula: string): { token: string; keys: string[] }[] {
  if (!formula.startsWith('=')) return [];
  const res: { token: string; keys: string[] }[] = [];
  const rx = /(\$?[A-Z]+\$?\d+:\$?[A-Z]+\$?\d+|\$?[A-Z]+\$?\d+)/gi;
  let m: RegExpExecArray | null;
  while ((m = rx.exec(formula)) !== null) {
    const tok = m[1].replace(/\$/g, '').toUpperCase();
    if (tok.includes(':')) {
      const [a, b] = tok.split(':');
      res.push({ token: m[1], keys: expandRange(a, b) });
    } else {
      res.push({ token: m[1], keys: [tok] });
    }
  }
  return res;
}

function formatCellValue(val: string, fmt?: SheetCell['numberFormat']): string {
  if (!fmt || fmt === 'general' || val === '' || val.startsWith('#')) return val;
  const num = Number(val);
  if (Number.isNaN(num)) return val;
  if (fmt === 'number') return num.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  if (fmt === 'currency') return num.toLocaleString('vi-VN') + ' ₫';
  if (fmt === 'percent') return (num * 100).toFixed(1) + '%';
  return val;
}

export const ExcelEditor = React.forwardRef<ExcelEditorHandle, ExcelEditorProps>(
  ({ docTitle, lang, initialCells, onStatsChange, onFormatPainterChange, onUiStateChange, onDirty, onSaved }, ref) => {
    const fileInputRef = useRef<HTMLInputElement>(null);
    const gridWrapRef = useRef<HTMLDivElement>(null);

    const [sheets, setSheets] = useState<SheetData[]>(() => [
      {
        name: 'Sheet1',
        cells: initialCells ?? {
          A1: { raw: 'Hạng mục', bold: true, bg: '#e6f4ec' },
          B1: { raw: 'Số lượng', bold: true, align: 'right', bg: '#e6f4ec' },
          C1: { raw: 'Đơn giá', bold: true, align: 'right', bg: '#e6f4ec' },
          D1: { raw: 'Thành tiền', bold: true, align: 'right', bg: '#e6f4ec' },
          A2: { raw: 'CUSC-Word' },
          B2: { raw: '10', align: 'right' },
          C2: { raw: '150000', align: 'right', numberFormat: 'currency' },
          D2: { raw: '=B2*C2', align: 'right', numberFormat: 'currency' },
          A3: { raw: 'CUSC-Excel' },
          B3: { raw: '5', align: 'right' },
          C3: { raw: '200000', align: 'right', numberFormat: 'currency' },
          D3: { raw: '=B3*C3', align: 'right', numberFormat: 'currency' },
          A4: { raw: 'Tổng cộng', bold: true, bg: '#f5f5f5' },
          D4: { raw: '=SUM(D2:D3)', bold: true, align: 'right', numberFormat: 'currency', bg: '#f5f5f5' },
        },
      },
    ]);
    const [activeSheetIdx, setActiveSheetIdx] = useState(0);
    const [selectedCell, setSelectedCell] = useState('A1');
    const [rangeEnd, setRangeEnd] = useState('A1');
    const [editingCell, setEditingCell] = useState<string | null>(null);
    const [editDraft, setEditDraft] = useState('');
    const [showGridlines, setShowGridlines] = useState(true);
    const [showFormulaBar, setShowFormulaBar] = useState(true);
    const [showFormulasMode, setShowFormulasMode] = useState(false);
    const [showHeadings, setShowHeadings] = useState(true);
    const [excelOrientation, setExcelOrientation] = useState<'portrait' | 'landscape'>('landscape');
    const [zoom, setZoom] = useState(100);
    const [showChartModal, setShowChartModal] = useState(false);
    const [showFxModal, setShowFxModal] = useState(false);
    const [fxSuggestIdx, setFxSuggestIdx] = useState(0);
    const [formulaFocused, setFormulaFocused] = useState(false);
    const [formulaBarDraft, setFormulaBarDraft] = useState<string | null>(null);
    const formulaInputRef = useRef<HTMLInputElement>(null);
    const formulaCancelRef = useRef(false);
    const [formulaNavCell, setFormulaNavCell] = useState<string | null>(null);
    const [formulaNavAnchor, setFormulaNavAnchor] = useState<string | null>(null);
    const [freezeTopRow, setFreezeTopRow] = useState(false);
    const [printArea, setPrintArea] = useState<string | null>(null);
    const [copiedFormat, setCopiedFormat] = useState<Omit<SheetCell, 'raw' | 'note'> | null>(null);
    const [isFormatPainting, setIsFormatPainting] = useState(false);
    const [isDraggingColHdr, setIsDraggingColHdr] = useState(false);
    const [isDraggingRowHdr, setIsDraggingRowHdr] = useState(false);
    const [cellClipboard, setCellClipboard] = useState<{
      minC: number;
      minR: number;
      cols: number;
      rows: number;
      data: Record<string, SheetCell>;
      isCut?: boolean;
    } | null>(null);
    const [contextMenu, setContextMenu] = useState<{
      x: number;
      y: number;
      target: 'cell' | 'col' | 'row';
      colIdx?: number;
      rowNum?: number;
    } | null>(null);
    const [colWidths, setColWidths] = useState<Record<number, number>>({});
    const [rowHeights, setRowHeights] = useState<Record<number, number>>({});
    const resizingColRef = useRef<{ colIdx: number; startX: number; startW: number; targetCols: number[] } | null>(null);
    const resizingRowRef = useRef<{ rowNum: number; startY: number; startH: number; targetRows: number[] } | null>(null);
    const [marchingRange, setMarchingRange] = useState<{ minC: number; maxC: number; minR: number; maxR: number } | null>(null);
    const [autoFilterEnabled, setAutoFilterEnabled] = useState(false);
    const [columnFilters, setColumnFilters] = useState<
      Record<
        number,
        {
          selectedValues?: string[];
          color?: string;
          condOp?: 'none' | 'eq' | 'neq' | 'contains' | 'gt' | 'lt' | 'between' | 'empty' | 'notEmpty';
          condVal1?: string;
          condVal2?: string;
        }
      >
    >({});
    const [activeFilterCol, setActiveFilterCol] = useState<{ colIdx: number; x: number; y: number } | null>(null);
    const [filterSearch, setFilterSearch] = useState('');
    const [filterDraftVals, setFilterDraftVals] = useState<string[] | undefined>(undefined);
    const [filterDraftColor, setFilterDraftColor] = useState<string | undefined>(undefined);
    const [filterDraftOp, setFilterDraftOp] = useState<'none' | 'eq' | 'neq' | 'contains' | 'gt' | 'lt' | 'between' | 'empty' | 'notEmpty'>('none');
    const [filterDraftV1, setFilterDraftV1] = useState('');
    const [filterDraftV2, setFilterDraftV2] = useState('');
    const filterPopRef = useRef<HTMLDivElement>(null);

    const [showSortModal, setShowSortModal] = useState(false);
    const [sortColIdx, setSortColIdx] = useState(0);
    const [sortOn, setSortOn] = useState<'value' | 'cellColor' | 'fontColor' | 'condition'>('value');
    const [sortOrder, setSortOrder] = useState<'asc' | 'desc'>('asc');
    const [sortTargetColor, setSortTargetColor] = useState('#e6f4ec');
    const [sortCondOp, setSortCondOp] = useState<'contains' | 'eq' | 'gt' | 'lt'>('contains');
    const [sortCondVal, setSortCondVal] = useState('');
    const [sortHasHeader, setSortHasHeader] = useState(true);

    const [showFormatCellsModal, setShowFormatCellsModal] = useState(false);
    const [formatCellsTab, setFormatCellsTab] = useState<'font' | 'alignment' | 'border' | 'number' | 'sort' | 'fx' | 'find' | 'page'>('font');
    const [cellDialogDraft, setCellDialogDraft] = useState<{
      fontFamily: string;
      fontSize: number;
      bold: boolean;
      italic: boolean;
      underline: boolean;
      color: string;
      bg: string;
      align?: 'left' | 'center' | 'right';
      wrap: boolean;
      numberFormat: NonNullable<SheetCell['numberFormat']>;
      borders: { top?: boolean; right?: boolean; bottom?: boolean; left?: boolean };
      borderAction?: 'top' | 'bottom' | 'left' | 'right' | 'all' | 'outside' | 'inside' | 'none';
      paperSize: 'A4' | 'A3' | 'Letter' | 'Legal';
      orientation: 'portrait' | 'landscape';
      showGridlines: boolean;
      showHeadings: boolean;
    } | null>(null);

    const openFormatCells = (tab: 'font' | 'alignment' | 'border' | 'number' | 'sort' | 'fx' | 'find' | 'page') => {
      const b = currentCell.borders || (currentCell.border ? { top: true, right: true, bottom: true, left: true } : {});
      setCellDialogDraft({
        fontFamily: currentCell.fontFamily || 'Calibri',
        fontSize: currentCell.fontSize || 12,
        bold: Boolean(currentCell.bold),
        italic: Boolean(currentCell.italic),
        underline: Boolean(currentCell.underline),
        color: currentCell.color || '#1f1f1f',
        bg: currentCell.bg || '#ffffff',
        align: currentCell.align,
        wrap: Boolean(currentCell.wrap),
        numberFormat: currentCell.numberFormat || 'general',
        borders: { ...b },
        paperSize,
        orientation: excelOrientation,
        showGridlines,
        showHeadings,
      });
      setFormatCellsTab(tab);
      setShowFormatCellsModal(true);
    };

    const applyCellDialogDraft = () => {
      if (!cellDialogDraft) return;
      const d = cellDialogDraft;
      const { minC, maxC, minR, maxR } = selectionBounds;
      commitSheets((prev) =>
        prev.map((s, idx) => {
          if (idx !== activeSheetIdx) return s;
          const nextCells = { ...s.cells };
          for (let r = minR; r <= maxR; r++) {
            for (let c = minC; c <= maxC; c++) {
              const k = cellKey(COLS[c], r);
              const cur = nextCells[k] || { raw: '' };
              let nextB = { ...d.borders };
              if (d.borderAction === 'outside') {
                const prevB = cur.borders || (cur.border ? { top: true, right: true, bottom: true, left: true } : {});
                nextB = { ...prevB };
                if (r === minR) nextB.top = true;
                if (r === maxR) nextB.bottom = true;
                if (c === minC) nextB.left = true;
                if (c === maxC) nextB.right = true;
              } else if (d.borderAction === 'inside') {
                const prevB = cur.borders || (cur.border ? { top: true, right: true, bottom: true, left: true } : {});
                nextB = { ...prevB };
                if (r > minR) nextB.top = true;
                if (r < maxR) nextB.bottom = true;
                if (c > minC) nextB.left = true;
                if (c < maxC) nextB.right = true;
              }
              nextCells[k] = {
                ...cur,
                fontFamily: d.fontFamily,
                fontSize: d.fontSize,
                bold: d.bold,
                italic: d.italic,
                underline: d.underline,
                color: d.color === '#1f1f1f' ? undefined : d.color,
                bg: d.bg === '#ffffff' ? undefined : d.bg,
                align: d.align,
                wrap: d.wrap,
                numberFormat: d.numberFormat,
                border: false,
                borders: nextB,
              };
            }
          }
          return { ...s, cells: nextCells };
        })
      );
      setPaperSize(d.paperSize);
      setExcelOrientation(d.orientation);
      setShowGridlines(d.showGridlines);
      setShowHeadings(d.showHeadings);
      setShowFormatCellsModal(false);
    };
    const [showFindReplaceModal, setShowFindReplaceModal] = useState(false);
    const [findText, setFindText] = useState('');
    const [replaceText, setReplaceText] = useState('');
    const [findMatchCase, setFindMatchCase] = useState(false);

    // Print & Page Setup state
    const [showPrintPreview, setShowPrintPreview] = useState(false);
    const [printers, setPrinters] = useState<string[]>([]);
    const [selectedPrinter, setSelectedPrinter] = useState<string>('');
    const [paperSize, setPaperSize] = useState<'A4' | 'A3' | 'Letter' | 'Legal'>('A4');
    const [marginPreset, setMarginPreset] = useState<'normal' | 'wide' | 'narrow' | 'custom'>('normal');
    const [marginsMm, setMarginsMm] = useState({ top: 15, bottom: 15, left: 12, right: 12 });
    const [printScale, setPrintScale] = useState(100);
    const [printScope, setPrintScope] = useState<'active' | 'selection' | 'printArea' | 'workbook'>('active');
    const [printPageMode, setPrintPageMode] = useState<'all' | 'range'>('all');
    const [printPageFrom, setPrintPageFrom] = useState(1);
    const [printPageTo, setPrintPageTo] = useState(1);
    const [printGridlines, setPrintGridlines] = useState(true);
    const [printHeadings, setPrintHeadings] = useState(false);
    const [printHeaderText, setPrintHeaderText] = useState('&A');
    const [printFooterText, setPrintFooterText] = useState('Page &P of &N');
    const [previewPageIdx, setPreviewPageIdx] = useState(0);

    // Mouse drag selection & fill handle state
    const [isDraggingGrid, setIsDraggingGrid] = useState(false);
    const [isFillDragging, setIsFillDragging] = useState(false);
    const [fillEndCell, setFillEndCell] = useState<string | null>(null);
    const [formulaDragStart, setFormulaDragStart] = useState<string | null>(null);
    const [activeRefIndex, setActiveRefIndex] = useState<number | null>(null);

    // Undo/Redo history
    const historyRef = useRef<SheetData[][]>([]);
    const historyIdxRef = useRef<number>(-1);
    const wrapRef = useRef<HTMLDivElement>(null);

    const scrollCellIntoView = (key: string) => {
      requestAnimationFrame(() => {
        const td = gridWrapRef.current?.querySelector(`td[data-cell="${key}"]`) as HTMLElement | null;
        td?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
      });
    };

    const pushHistory = (nextSheets: SheetData[]) => {
      const cloned = JSON.parse(JSON.stringify(nextSheets)) as SheetData[];
      const sliced = historyRef.current.slice(0, historyIdxRef.current + 1);
      sliced.push(cloned);
      if (sliced.length > 50) sliced.shift();
      historyRef.current = sliced;
      historyIdxRef.current = sliced.length - 1;
    };

    useEffect(() => {
      if (historyRef.current.length === 0) pushHistory(sheets);
    }, []);

    const activeSheet = sheets[activeSheetIdx] || sheets[0];
    const currentCell = activeSheet.cells[selectedCell] || { raw: '' };

    const fxQuery = useMemo(() => {
      const val = editingCell ? editDraft : (formulaBarDraft ?? currentCell.raw);
      if (!val.startsWith('=')) return null;
      const m = /=([A-Za-z]*)$/.exec(val);
      if (!m) return null;
      const prefix = m[1].toUpperCase();
      return FORMULA_CATALOG.filter((f) => f.name.startsWith(prefix));
    }, [editingCell, editDraft, formulaBarDraft, currentCell.raw]);

    const selectedKeys = useMemo(() => expandRange(selectedCell, rangeEnd), [selectedCell, rangeEnd]);
    const selectedSet = useMemo(() => new Set(selectedKeys), [selectedKeys]);
    const selectionBounds = useMemo(() => {
      const sP = parseRef(selectedCell);
      const eP = parseRef(rangeEnd);
      if (!sP || !eP) return { minC: 0, maxC: 0, minR: 1, maxR: 1 };
      return {
        minC: Math.min(sP.col, eP.col),
        maxC: Math.max(sP.col, eP.col),
        minR: Math.min(sP.row, eP.row),
        maxR: Math.max(sP.row, eP.row),
      };
    }, [selectedCell, rangeEnd]);

    const activeFormulaStr = editingCell ? editDraft : (formulaBarDraft ?? currentCell.raw);
    const isEditingFormula = (formulaFocused || Boolean(editingCell)) && activeFormulaStr.startsWith('=');

    const formulaRefEntries = useMemo(() => extractFormulaRefKeys(activeFormulaStr), [activeFormulaStr]);
    const formulaRefSet = useMemo(() => {
      const s = new Set<string>();
      formulaRefEntries.forEach((entry) => entry.keys.forEach((k) => s.add(k)));
      return s;
    }, [formulaRefEntries]);

    const fillPreviewKeys = useMemo(() => {
      if (!isFillDragging || !fillEndCell) return new Set<string>();
      return new Set(expandRange(selectedCell, fillEndCell));
    }, [isFillDragging, fillEndCell, selectedCell]);

    const applyAutoFill = (targetEndKey: string) => {
      const sP = parseRef(selectedCell);
      const eP = parseRef(rangeEnd);
      const tP = parseRef(targetEndKey);
      if (!sP || !eP || !tP) return;

      const minC = Math.min(sP.col, eP.col);
      const maxC = Math.max(sP.col, eP.col);
      const minR = Math.min(sP.row, eP.row);
      const maxR = Math.max(sP.row, eP.row);
      const srcCols = maxC - minC + 1;
      const srcRows = maxR - minR + 1;

      commitSheets((prev) =>
        prev.map((s, idx) => {
          if (idx !== activeSheetIdx) return s;
          const nextCells = { ...s.cells };

          // Fill Down
          if (tP.row > maxR) {
            for (let c = minC; c <= maxC; c++) {
              const colChar = COLS[c];
              const srcVals: SheetCell[] = [];
              for (let r = minR; r <= maxR; r++) {
                srcVals.push(s.cells[cellKey(colChar, r)] || { raw: '' });
              }
              const num0 = Number(srcVals[0]?.raw);
              const num1 = srcVals.length >= 2 ? Number(srcVals[1]?.raw) : NaN;
              const hasStep = srcVals.length >= 2 && srcVals[0]?.raw !== '' && srcVals[1]?.raw !== '' && !Number.isNaN(num0) && !Number.isNaN(num1);
              const step = hasStep ? num1 - num0 : 1;

              for (let r = maxR + 1; r <= tP.row; r++) {
                const offset = r - minR;
                const srcIdx = offset % srcRows;
                const srcItem = srcVals[srcIdx];
                let nextRaw = srcItem.raw;
                if (srcItem.raw.startsWith('=')) {
                  const rowDelta = r - (minR + srcIdx);
                  nextRaw = shiftFormulaRefs(srcItem.raw, 0, rowDelta);
                } else if (srcVals.length === 1 && srcItem.raw !== '' && !Number.isNaN(Number(srcItem.raw))) {
                  nextRaw = String(Number(srcItem.raw) + (r - maxR));
                } else if (hasStep) {
                  nextRaw = String(num0 + offset * step);
                } else {
                  const txtNum = /^(.*?)(\d+)$/.exec(srcItem.raw);
                  if (txtNum) nextRaw = `${txtNum[1]}${Number(txtNum[2]) + (r - minR)}`;
                }
                const destKey = cellKey(colChar, r);
                nextCells[destKey] = { ...(nextCells[destKey] || { raw: '' }), raw: nextRaw };
              }
            }
          }
          // Fill Up
          else if (tP.row < minR) {
            for (let c = minC; c <= maxC; c++) {
              const colChar = COLS[c];
              const srcVals: SheetCell[] = [];
              for (let r = minR; r <= maxR; r++) {
                srcVals.push(s.cells[cellKey(colChar, r)] || { raw: '' });
              }
              for (let r = minR - 1; r >= tP.row; r--) {
                const dist = minR - r;
                const srcIdx = (srcRows - (dist % srcRows)) % srcRows;
                const srcItem = srcVals[srcIdx];
                let nextRaw = srcItem.raw;
                if (srcItem.raw.startsWith('=')) {
                  const rowDelta = r - (minR + srcIdx);
                  nextRaw = shiftFormulaRefs(srcItem.raw, 0, rowDelta);
                } else if (srcVals.length === 1 && srcItem.raw !== '' && !Number.isNaN(Number(srcItem.raw))) {
                  nextRaw = String(Number(srcItem.raw) - dist);
                }
                const destKey = cellKey(colChar, r);
                nextCells[destKey] = { ...(nextCells[destKey] || { raw: '' }), raw: nextRaw };
              }
            }
          }
          // Fill Right
          else if (tP.col > maxC) {
            for (let r = minR; r <= maxR; r++) {
              const srcVals: SheetCell[] = [];
              for (let c = minC; c <= maxC; c++) {
                srcVals.push(s.cells[cellKey(COLS[c], r)] || { raw: '' });
              }
              const num0 = Number(srcVals[0]?.raw);
              const num1 = srcVals.length >= 2 ? Number(srcVals[1]?.raw) : NaN;
              const hasStep = srcVals.length >= 2 && srcVals[0]?.raw !== '' && srcVals[1]?.raw !== '' && !Number.isNaN(num0) && !Number.isNaN(num1);
              const step = hasStep ? num1 - num0 : 1;

              for (let c = maxC + 1; c <= tP.col; c++) {
                const offset = c - minC;
                const srcIdx = offset % srcCols;
                const srcItem = srcVals[srcIdx];
                let nextRaw = srcItem.raw;
                if (srcItem.raw.startsWith('=')) {
                  const colDelta = c - (minC + srcIdx);
                  nextRaw = shiftFormulaRefs(srcItem.raw, colDelta, 0);
                } else if (srcVals.length === 1 && srcItem.raw !== '' && !Number.isNaN(Number(srcItem.raw))) {
                  nextRaw = String(Number(srcItem.raw) + (c - maxC));
                } else if (hasStep) {
                  nextRaw = String(num0 + offset * step);
                }
                const destKey = cellKey(COLS[c], r);
                nextCells[destKey] = { ...(nextCells[destKey] || { raw: '' }), raw: nextRaw };
              }
            }
          }
          // Fill Left
          else if (tP.col < minC) {
            for (let r = minR; r <= maxR; r++) {
              const srcVals: SheetCell[] = [];
              for (let c = minC; c <= maxC; c++) {
                srcVals.push(s.cells[cellKey(COLS[c], r)] || { raw: '' });
              }
              for (let c = minC - 1; c >= tP.col; c--) {
                const dist = minC - c;
                const srcIdx = (srcCols - (dist % srcCols)) % srcCols;
                const srcItem = srcVals[srcIdx];
                let nextRaw = srcItem.raw;
                if (srcItem.raw.startsWith('=')) {
                  const colDelta = c - (minC + srcIdx);
                  nextRaw = shiftFormulaRefs(srcItem.raw, colDelta, 0);
                } else if (srcVals.length === 1 && srcItem.raw !== '' && !Number.isNaN(Number(srcItem.raw))) {
                  nextRaw = String(Number(srcItem.raw) - dist);
                }
                const destKey = cellKey(COLS[c], r);
                nextCells[destKey] = { ...(nextCells[destKey] || { raw: '' }), raw: nextRaw };
              }
            }
          }
          return { ...s, cells: nextCells };
        })
      );
      setRangeEnd(targetEndKey);
    };

    const insertOrReplaceFormulaRef = (newRef: string) => {
      const targetStr = editingCell ? editDraft : (formulaBarDraft ?? currentCell.raw);
      if (!targetStr.startsWith('=')) return;
      let next = targetStr;
      if (activeRefIndex !== null && formulaRefEntries[activeRefIndex]) {
        const oldTok = formulaRefEntries[activeRefIndex].token;
        let idxCount = 0;
        next = targetStr.replace(/([A-Z]+\d+:[A-Z]+\d+|[A-Z]+\d+)/gi, (m) => {
          const out = idxCount === activeRefIndex ? newRef : m;
          idxCount++;
          return out;
        });
        if (next === targetStr && oldTok !== newRef) {
          next = targetStr.replace(oldTok, newRef);
        }
      } else if (/[+\-*/,(]$/.test(targetStr.trim())) {
        next = targetStr + newRef;
      } else {
        // Replace the last reference token if user clicked a new cell while editing
        const matches = Array.from(targetStr.matchAll(/([A-Z]+\d+:[A-Z]+\d+|[A-Z]+\d+)/gi));
        if (matches.length > 0) {
          const last = matches[matches.length - 1];
          const pos = last.index ?? 0;
          next = targetStr.slice(0, pos) + newRef + targetStr.slice(pos + last[0].length);
        } else {
          next = targetStr + newRef;
        }
      }
      if (editingCell) setEditDraft(next);
      else if (formulaFocused || formulaBarDraft !== null) setFormulaBarDraft(next);
      else updateSingleCell(selectedCell, { raw: next });
    };

    const copySelectionToClipboard = (isCut = false) => {
      const sP = parseRef(selectedCell);
      const eP = parseRef(rangeEnd);
      if (!sP || !eP) return;
      const minC = Math.min(sP.col, eP.col);
      const maxC = Math.max(sP.col, eP.col);
      const minR = Math.min(sP.row, eP.row);
      const maxR = Math.max(sP.row, eP.row);
      const data: Record<string, SheetCell> = {};
      const lines: string[] = [];
      for (let r = minR; r <= maxR; r++) {
        const rowTexts: string[] = [];
        for (let c = minC; c <= maxC; c++) {
          const k = cellKey(COLS[c], r);
          const cell = activeSheet.cells[k] || { raw: '' };
          data[`${c - minC}:${r - minR}`] = { ...cell };
          rowTexts.push(evalFormula(cell.raw, activeSheet.cells));
        }
        lines.push(rowTexts.join('\t'));
      }
      setCellClipboard({ minC, minR, cols: maxC - minC + 1, rows: maxR - minR + 1, data, isCut });
      setMarchingRange({ minC, maxC, minR, maxR });
      void navigator.clipboard?.writeText(lines.join('\n')).catch(() => {});
      if (isCut) updateSelectionCells({ raw: '' });
    };

    const pasteFromClipboard = async (valuesOnly = false) => {
      const dstP = parseRef(selectedCell);
      if (!dstP) return;
      if (cellClipboard) {
        const dc = dstP.col - cellClipboard.minC;
        const dr = dstP.row - cellClipboard.minR;
        commitSheets((prev) =>
          prev.map((s, idx) => {
            if (idx !== activeSheetIdx) return s;
            const nextCells = { ...s.cells };
            for (let r = 0; r < cellClipboard.rows; r++) {
              for (let c = 0; c < cellClipboard.cols; c++) {
                const tc = dstP.col + c;
                const tr = dstP.row + r;
                if (tc >= COLS.length || tr > ROWS.length) continue;
                const src = cellClipboard.data[`${c}:${r}`];
                if (!src) continue;
                const targetKey = cellKey(COLS[tc], tr);
                if (valuesOnly) {
                  const val = evalFormula(src.raw, activeSheet.cells);
                  nextCells[targetKey] = { ...(nextCells[targetKey] || { raw: '' }), raw: val };
                } else {
                  const nextRaw = src.raw.startsWith('=') ? shiftFormulaRefs(src.raw, dc, dr) : src.raw;
                  nextCells[targetKey] = { ...src, raw: nextRaw };
                }
              }
            }
            return { ...s, cells: nextCells };
          })
        );
        if (cellClipboard.isCut) {
          setCellClipboard(null);
          setMarchingRange(null);
        }
        return;
      }
      try {
        const txt = await navigator.clipboard?.readText();
        if (!txt) return;
        const rowsArr = txt.replace(/\r/g, '').split('\n');
        commitSheets((prev) =>
          prev.map((s, idx) => {
            if (idx !== activeSheetIdx) return s;
            const nextCells = { ...s.cells };
            rowsArr.forEach((line, rIdx) => {
              line.split('\t').forEach((val, cIdx) => {
                const tc = dstP.col + cIdx;
                const tr = dstP.row + rIdx;
                if (tc < COLS.length && tr <= ROWS.length) {
                  const k = cellKey(COLS[tc], tr);
                  nextCells[k] = { ...(nextCells[k] || { raw: '' }), raw: val };
                }
              });
            });
            return { ...s, cells: nextCells };
          })
        );
      } catch {
        // ignore clipboard permission errors
      }
    };

    const startOrApplyFormatPainter = () => {
      if (!isFormatPainting || !copiedFormat) {
        const { raw: _r, note: _n, ...fmt } = currentCell;
        setCopiedFormat(fmt);
        setIsFormatPainting(true);
        onFormatPainterChange?.(true);
      } else {
        updateSelectionCells(copiedFormat);
        setIsFormatPainting(false);
        setCopiedFormat(null);
        onFormatPainterChange?.(false);
      }
    };

    useEffect(() => {
      const onWinMouseUp = () => {
        if (isFillDragging && fillEndCell) {
          applyAutoFill(fillEndCell);
        }
        if ((isDraggingGrid || isDraggingColHdr || isDraggingRowHdr) && isFormatPainting && copiedFormat) {
          updateSelectionCells(copiedFormat);
          setIsFormatPainting(false);
          setCopiedFormat(null);
          onFormatPainterChange?.(false);
        }
        setIsDraggingGrid(false);
        setIsDraggingColHdr(false);
        setIsDraggingRowHdr(false);
        setIsFillDragging(false);
        setFillEndCell(null);
        setFormulaDragStart(null);
      };
      const onWinClick = () => setContextMenu(null);
      const onWinMouseDown = (e: MouseEvent) => {
        if (activeFilterCol && filterPopRef.current && !filterPopRef.current.contains(e.target as Node)) {
          setActiveFilterCol(null);
        }
      };
      const onWinMouseMove = (e: MouseEvent) => {
        if (resizingColRef.current) {
          const { startX, startW, targetCols } = resizingColRef.current;
          const nextW = Math.max(36, Math.min(600, Math.round(startW + (e.clientX - startX))));
          setColWidths((prev) => {
            const copy = { ...prev };
            targetCols.forEach((ci) => { copy[ci] = nextW; });
            return copy;
          });
        }
        if (resizingRowRef.current) {
          const { startY, startH, targetRows } = resizingRowRef.current;
          const nextH = Math.max(18, Math.min(300, Math.round(startH + (e.clientY - startY))));
          setRowHeights((prev) => {
            const copy = { ...prev };
            targetRows.forEach((rn) => { copy[rn] = nextH; });
            return copy;
          });
        }
      };
      const onWinMouseUpResize = () => {
        resizingColRef.current = null;
        resizingRowRef.current = null;
      };
      window.addEventListener('mousemove', onWinMouseMove);
      window.addEventListener('mouseup', onWinMouseUpResize);
      window.addEventListener('mouseup', onWinMouseUp);
      window.addEventListener('click', onWinClick);
      window.addEventListener('mousedown', onWinMouseDown);
      return () => {
        window.removeEventListener('mousemove', onWinMouseMove);
        window.removeEventListener('mouseup', onWinMouseUpResize);
        window.removeEventListener('mouseup', onWinMouseUp);
        window.removeEventListener('click', onWinClick);
        window.removeEventListener('mousedown', onWinMouseDown);
      };
    }, [isFillDragging, fillEndCell, selectedCell, rangeEnd, activeSheetIdx, isDraggingGrid, isDraggingColHdr, isDraggingRowHdr, isFormatPainting, copiedFormat, activeFilterCol]);

    useEffect(() => {
      const nums = selectedKeys
        .map((k) => Number(evalFormula(activeSheet.cells[k]?.raw || '', activeSheet.cells)))
        .filter((n) => !Number.isNaN(n));
      const agg =
        selectedKeys.length > 1 && nums.length > 0
          ? ` | SUM: ${nums.reduce((a, b) => a + b, 0)} | AVG: ${(nums.reduce((a, b) => a + b, 0) / nums.length).toFixed(2)} | COUNT: ${nums.length}`
          : '';
      onStatsChange(`${activeSheet.name} | ${selectedCell}${rangeEnd !== selectedCell ? `:${rangeEnd}` : ''}${agg} | Zoom: ${zoom}%`);
    }, [activeSheet, selectedCell, rangeEnd, selectedKeys, zoom]);

    useEffect(() => {
      if (!onUiStateChange) return;
      const ev = currentCell.raw ? evalFormula(currentCell.raw, activeSheet.cells) : '';
      const isNum = ev !== '' && !ev.startsWith('#') && !Number.isNaN(toNumber(ev));
      const b = currentCell.borders || (currentCell.border ? { top: true, right: true, bottom: true, left: true } : {});
      onUiStateChange({
        bold: Boolean(currentCell.bold),
        italic: Boolean(currentCell.italic),
        underline: Boolean(currentCell.underline),
        align: currentCell.align || (isNum ? 'right' : 'left'),
        wrap: Boolean(currentCell.wrap),
        borders: {
          top: Boolean(b.top),
          right: Boolean(b.right),
          bottom: Boolean(b.bottom),
          left: Boolean(b.left),
        },
        showGridlines,
        showFormulaBar,
        showHeadings,
        showFormulasMode,
        freezeTopRow,
        autoFilterEnabled,
        orientation: excelOrientation,
      });
    }, [currentCell, activeSheet, showGridlines, showFormulaBar, showHeadings, showFormulasMode, freezeTopRow, autoFilterEnabled, excelOrientation]);

    const filteredHiddenRows = useMemo(() => {
      const hidden = new Set<number>();
      const activeCols = Object.entries(columnFilters);
      if (activeCols.length === 0) return hidden;
      for (const r of ROWS) {
        if (r === 1) continue;
        for (const [colStr, flt] of activeCols) {
          const cIdx = Number(colStr);
          const cell = activeSheet.cells[cellKey(COLS[cIdx], r)];
          const disp = cell ? formatCellValue(evalFormula(cell.raw, activeSheet.cells), cell.numberFormat) : '';
          if (flt.selectedValues && !flt.selectedValues.includes(disp)) {
            hidden.add(r);
            break;
          }
          if (flt.color !== undefined) {
            const bg = cell?.bg || 'none';
            if (bg.toLowerCase() !== flt.color.toLowerCase()) {
              hidden.add(r);
              break;
            }
          }
          if (flt.condOp && flt.condOp !== 'none') {
            const v1 = flt.condVal1 || '';
            const v2 = flt.condVal2 || '';
            const nDisp = toNumber(disp);
            const n1 = toNumber(v1);
            const n2 = toNumber(v2);
            let ok = true;
            if (flt.condOp === 'empty') ok = disp.trim() === '';
            else if (flt.condOp === 'notEmpty') ok = disp.trim() !== '';
            else if (flt.condOp === 'eq') ok = disp.toLowerCase() === v1.toLowerCase();
            else if (flt.condOp === 'neq') ok = disp.toLowerCase() !== v1.toLowerCase();
            else if (flt.condOp === 'contains') ok = disp.toLowerCase().includes(v1.toLowerCase());
            else if (flt.condOp === 'gt') ok = !Number.isNaN(nDisp) && !Number.isNaN(n1) && nDisp > n1;
            else if (flt.condOp === 'lt') ok = !Number.isNaN(nDisp) && !Number.isNaN(n1) && nDisp < n1;
            else if (flt.condOp === 'between') {
              const lo = Math.min(n1, n2);
              const hi = Math.max(n1, n2);
              ok = !Number.isNaN(nDisp) && !Number.isNaN(lo) && !Number.isNaN(hi) && nDisp >= lo && nDisp <= hi;
            }
            if (!ok) {
              hidden.add(r);
              break;
            }
          }
        }
      }
      return hidden;
    }, [activeSheet, columnFilters]);

    const commitSheets = (updater: (prev: SheetData[]) => SheetData[]) => {
      setSheets((prev) => {
        const next = updater(prev);
        pushHistory(next);
        return next;
      });
      onDirty?.();
    };

    const updateSelectionCells = (patch: Partial<SheetCell>) => {
      commitSheets((prev) =>
        prev.map((s, idx) => {
          if (idx !== activeSheetIdx) return s;
          const nextCells = { ...s.cells };
          for (const k of selectedKeys) {
            nextCells[k] = { ...(nextCells[k] || { raw: '' }), ...patch };
          }
          return { ...s, cells: nextCells };
        })
      );
    };

    const updateSingleCell = (key: string, patch: Partial<SheetCell>) => {
      commitSheets((prev) =>
        prev.map((s, idx) =>
          idx !== activeSheetIdx
            ? s
            : {
                ...s,
                cells: {
                  ...s.cells,
                  [key]: { ...(s.cells[key] || { raw: '' }), ...patch },
                },
              }
        )
      );
    };

    const exportXlsx = async () => {
      const wb = XLSX.utils.book_new();
      sheets.forEach((s) => {
        const matrix: (string | number)[][] = ROWS.map((r) =>
          COLS.map((c) => {
            const raw = s.cells[cellKey(c, r)]?.raw || '';
            const val = evalFormula(raw, s.cells);
            const num = Number(val);
            return val !== '' && !Number.isNaN(num) ? num : val;
          })
        );
        const ws = XLSX.utils.aoa_to_sheet(matrix);
        XLSX.utils.book_append_sheet(wb, ws, s.name);
      });
      const fileName = `${docTitle.replace(/\.(xlsx|xls|csv)$/i, '')}.xlsx`;
      if (isNativeDesktop()) {
        const out = XLSX.write(wb, { type: 'base64', bookType: 'xlsx' }) as string;
        const saved = await nativeSaveFile(fileName, out);
        if (saved) {
          onStatsChange(`Saved: ${saved}`);
          onSaved?.();
        }
        return;
      }
      XLSX.writeFile(wb, fileName);
      onSaved?.();
    };

    const openXlsxBuffer = (buf: ArrayBuffer) => {
      const wb = XLSX.read(buf, { type: 'array' });
      const loaded: SheetData[] = wb.SheetNames.map((name) => {
        const ws = wb.Sheets[name];
        const aoa = XLSX.utils.sheet_to_json<(string | number | null)[]>(ws, { header: 1 });
        const cells: Record<string, SheetCell> = {};
        aoa.forEach((rowArr, rIdx) => {
          rowArr.forEach((val, cIdx) => {
            if (cIdx < COLS.length && rIdx < ROWS.length && val !== null && val !== undefined && val !== '') {
              cells[cellKey(COLS[cIdx], rIdx + 1)] = { raw: String(val) };
            }
          });
        });
        return { name, cells };
      });
      if (loaded.length > 0) {
        setSheets(loaded);
        pushHistory(loaded);
        setActiveSheetIdx(0);
        setSelectedCell('A1');
        setRangeEnd('A1');
      }
    };

    const openXlsxFile = async (file: File) => {
      openXlsxBuffer(await file.arrayBuffer());
    };

    const handlePrintPreviewOpen = async () => {
      setPreviewPageIdx(0);
      setShowPrintPreview(true);
      if (isNativeDesktop()) {
        try {
          const res = await nativeGetPrinters();
          setPrinters(res.printers);
          if (!selectedPrinter && res.defaultPrinter) setSelectedPrinter(res.defaultPrinter);
        } catch {
          // ignore if unavailable
        }
      }
    };

    const resolveHeaderFooter = (tpl: string, pageNum: number, totalPages: number, sheetName: string) =>
      tpl
        .replace(/&P/gi, String(pageNum))
        .replace(/&N/gi, String(totalPages))
        .replace(/&A/gi, sheetName)
        .replace(/&F/gi, docTitle)
        .replace(/&D/gi, new Date().toLocaleDateString());

    const buildPrintPagesData = () => {
      const targetSheets = printScope === 'workbook' ? sheets : [activeSheet];
      const pages: { sheetName: string; rows: number[]; cols: number[]; sheet: SheetData }[] = [];
      const rowsPerPage = excelOrientation === 'landscape' ? 22 : 34;
      const colsPerPage = excelOrientation === 'landscape' ? 10 : 7;

      targetSheets.forEach((sh) => {
        let minC = 0;
        let maxC = 3;
        let minR = 1;
        let maxR = 10;

        if (printScope === 'selection' && sh === activeSheet) {
          const sP = parseRef(selectedCell);
          const eP = parseRef(rangeEnd);
          if (sP && eP) {
            minC = Math.min(sP.col, eP.col);
            maxC = Math.max(sP.col, eP.col);
            minR = Math.min(sP.row, eP.row);
            maxR = Math.max(sP.row, eP.row);
          }
        } else if (printScope === 'printArea' && printArea && sh === activeSheet) {
          const [a, b] = printArea.split(':');
          const sP = parseRef(a);
          const eP = parseRef(b || a);
          if (sP && eP) {
            minC = Math.min(sP.col, eP.col);
            maxC = Math.max(sP.col, eP.col);
            minR = Math.min(sP.row, eP.row);
            maxR = Math.max(sP.row, eP.row);
          }
        } else {
          Object.keys(sh.cells).forEach((k) => {
            if (!sh.cells[k]?.raw) return;
            const p = parseRef(k);
            if (p) {
              maxR = Math.max(maxR, p.row);
              maxC = Math.max(maxC, p.col);
            }
          });
        }

        const allCols = Array.from({ length: maxC - minC + 1 }, (_, i) => minC + i);
        const allRows = Array.from({ length: maxR - minR + 1 }, (_, i) => minR + i);
        const scaledRowsPerPage = Math.max(5, Math.floor((rowsPerPage * 100) / printScale));
        const scaledColsPerPage = Math.max(3, Math.floor((colsPerPage * 100) / printScale));

        for (let rStart = 0; rStart < allRows.length; rStart += scaledRowsPerPage) {
          const rowSlice = allRows.slice(rStart, rStart + scaledRowsPerPage);
          for (let cStart = 0; cStart < allCols.length; cStart += scaledColsPerPage) {
            const colSlice = allCols.slice(cStart, cStart + scaledColsPerPage);
            pages.push({ sheetName: sh.name, rows: rowSlice, cols: colSlice, sheet: sh });
          }
        }
      });
      return pages;
    };

    const executePrintOrPdf = async (mode: 'print' | 'pdf', useSystemDialog = false) => {
      const pages = buildPrintPagesData();
      const filteredPages =
        printPageMode === 'range'
          ? pages.filter((_, idx) => idx + 1 >= printPageFrom && idx + 1 <= printPageTo)
          : pages;
      const finalPages = filteredPages.length > 0 ? filteredPages : pages;

      const styleEl = document.createElement('style');
      styleEl.textContent = `@page { size: ${paperSize} ${excelOrientation}; margin: ${marginsMm.top}mm ${marginsMm.right}mm ${marginsMm.bottom}mm ${marginsMm.left}mm; }`;
      document.head.appendChild(styleEl);

      let printRoot = document.getElementById('cusc-print-root');
      if (!printRoot) {
        printRoot = document.createElement('div');
        printRoot.id = 'cusc-print-root';
        document.body.appendChild(printRoot);
      }

      const pagesHtml = finalPages
        .map((pg, idx) => {
          const hdr = resolveHeaderFooter(printHeaderText, idx + 1, finalPages.length, pg.sheetName);
          const ftr = resolveHeaderFooter(printFooterText, idx + 1, finalPages.length, pg.sheetName);
          const hdrRow = printHeadings
            ? `<tr><th></th>${pg.cols.map((c) => `<th>${COLS[c]}</th>`).join('')}</tr>`
            : '';
          const bodyRows = pg.rows
            .map((r) => {
              const rowHdr = printHeadings ? `<th>${r}</th>` : '';
              const tds = pg.cols
                .map((c) => {
                  const k = cellKey(COLS[c], r);
                  const cell = pg.sheet.cells[k];
                  const val = cell ? formatCellValue(evalFormula(cell.raw, pg.sheet.cells), cell.numberFormat) : '';
                  const isNum = val !== '' && !val.startsWith('#') && !Number.isNaN(toNumber(val));
                  const align = cell?.align || (isNum ? 'right' : 'left');
                  const bdr = printGridlines || cell?.border ? '1px solid #cfcfcf' : '1px solid transparent';
                  return `<td style="border:${bdr};font-weight:${cell?.bold ? 700 : 400};font-style:${cell?.italic ? 'italic' : 'normal'};text-align:${align};background:${cell?.bg || '#fff'};color:${cell?.color || '#111'};padding:3px 6px;">${val}</td>`;
                })
                .join('');
              return `<tr>${rowHdr}${tds}</tr>`;
            })
            .join('');
          return `<div class="cusc-print-page" style="page-break-after:${idx < finalPages.length - 1 ? 'always' : 'auto'};zoom:${printScale}%;">
            ${hdr ? `<div style="font-size:11px;color:#555;text-align:center;margin-bottom:6px;">${hdr}</div>` : ''}
            <table style="border-collapse:collapse;width:100%;font-size:12px;">${hdrRow}${bodyRows}</table>
            ${ftr ? `<div style="font-size:11px;color:#555;text-align:center;margin-top:8px;">${ftr}</div>` : ''}
          </div>`;
        })
        .join('');

      printRoot.innerHTML = pagesHtml;

      if (mode === 'pdf' && isNativeDesktop()) {
        await nativeExportPdf(`${docTitle.replace(/\.(xlsx|xls|csv)$/i, '')}.pdf`, excelOrientation);
        styleEl.remove();
        return;
      }
      if (isNativeDesktop()) {
        try {
          if (useSystemDialog || !selectedPrinter) {
            await nativePrintSystem();
          } else {
            await nativePrintWithSettings({
              printerName: selectedPrinter,
              orientation: excelOrientation,
              paperSize,
              marginTop: marginsMm.top,
              marginBottom: marginsMm.bottom,
              marginLeft: marginsMm.left,
              marginRight: marginsMm.right,
              scaleFactor: printScale / 100,
              headerText: resolveHeaderFooter(printHeaderText, 1, finalPages.length, activeSheet.name),
              footerText: resolveHeaderFooter(printFooterText, 1, finalPages.length, activeSheet.name),
            });
          }
        } finally {
          setTimeout(() => styleEl.remove(), 1000);
        }
      } else {
        window.print();
        setTimeout(() => styleEl.remove(), 500);
      }
    };

    const printOrPdfExcel = (mode: 'print' | 'pdf') => {
      if (mode === 'print') {
        void handlePrintPreviewOpen();
      } else {
        void executePrintOrPdf('pdf');
      }
    };

    const moveSelection = (dc: number, dr: number, extendRange = false) => {
      const baseRef = extendRange ? rangeEnd : selectedCell;
      const p = parseRef(baseRef);
      if (!p) return;
      const nc = Math.max(0, Math.min(COLS.length - 1, p.col + dc));
      const nr = Math.max(1, Math.min(ROWS.length, p.row + dr));
      const nextKey = cellKey(COLS[nc], nr);
      if (!extendRange) setSelectedCell(nextKey);
      setRangeEnd(nextKey);
      scrollCellIntoView(nextKey);
    };

    const jumpToCell = (colIdx: number, rowNum: number, extendRange = false) => {
      const nc = Math.max(0, Math.min(COLS.length - 1, colIdx));
      const nr = Math.max(1, Math.min(ROWS.length, rowNum));
      const nextKey = cellKey(COLS[nc], nr);
      if (!extendRange) setSelectedCell(nextKey);
      setRangeEnd(nextKey);
      scrollCellIntoView(nextKey);
    };

    const sortColumn = (asc: boolean, colOverride?: number) => {
      const p = parseRef(selectedCell);
      const colIdx = colOverride ?? p?.col ?? 0;
      const colChar = COLS[colIdx];
      const rowNums = ROWS.filter((r) => r > 1 && (activeSheet.cells[cellKey(colChar, r)]?.raw || '') !== '');
      const sorted = [...rowNums].sort((ra, rb) => {
        const va = evalFormula(activeSheet.cells[cellKey(colChar, ra)]?.raw || '', activeSheet.cells);
        const vb = evalFormula(activeSheet.cells[cellKey(colChar, rb)]?.raw || '', activeSheet.cells);
        const na = toNumber(va);
        const nb = toNumber(vb);
        if (!Number.isNaN(na) && !Number.isNaN(nb)) return asc ? na - nb : nb - na;
        return asc ? va.localeCompare(vb) : vb.localeCompare(va);
      });
      commitSheets((prev) =>
        prev.map((s, idx) => {
          if (idx !== activeSheetIdx) return s;
          const nextCells = { ...s.cells };
          rowNums.forEach((origRow, idxPos) => {
            const srcRow = sorted[idxPos];
            COLS.forEach((c) => {
              const srcCell = s.cells[cellKey(c, srcRow)];
              if (srcCell) nextCells[cellKey(c, origRow)] = { ...srcCell };
              else delete nextCells[cellKey(c, origRow)];
            });
          });
          return { ...s, cells: nextCells };
        })
      );
    };

    const applyCustomSort = () => {
      const colChar = COLS[sortColIdx];
      const startRow = sortHasHeader ? 2 : 1;
      const rowNums = ROWS.filter((r) => r >= startRow && COLS.some((c) => (activeSheet.cells[cellKey(c, r)]?.raw || '') !== '' || activeSheet.cells[cellKey(c, r)]?.bg));
      const sorted = [...rowNums].sort((ra, rb) => {
        const ca = activeSheet.cells[cellKey(colChar, ra)];
        const cb = activeSheet.cells[cellKey(colChar, rb)];
        if (sortOn === 'cellColor') {
          const ma = (ca?.bg || '').toLowerCase() === sortTargetColor.toLowerCase() ? 0 : 1;
          const mb = (cb?.bg || '').toLowerCase() === sortTargetColor.toLowerCase() ? 0 : 1;
          return sortOrder === 'asc' ? ma - mb : mb - ma;
        }
        if (sortOn === 'fontColor') {
          const ma = (ca?.color || '').toLowerCase() === sortTargetColor.toLowerCase() ? 0 : 1;
          const mb = (cb?.color || '').toLowerCase() === sortTargetColor.toLowerCase() ? 0 : 1;
          return sortOrder === 'asc' ? ma - mb : mb - ma;
        }
        const va = evalFormula(ca?.raw || '', activeSheet.cells);
        const vb = evalFormula(cb?.raw || '', activeSheet.cells);
        if (sortOn === 'condition') {
          const testCond = (v: string) => {
            const nv = toNumber(v);
            const nc = toNumber(sortCondVal);
            if (sortCondOp === 'eq') return v.toLowerCase() === sortCondVal.toLowerCase();
            if (sortCondOp === 'gt') return !Number.isNaN(nv) && !Number.isNaN(nc) && nv > nc;
            if (sortCondOp === 'lt') return !Number.isNaN(nv) && !Number.isNaN(nc) && nv < nc;
            return v.toLowerCase().includes(sortCondVal.toLowerCase());
          };
          const ma = testCond(va) ? 0 : 1;
          const mb = testCond(vb) ? 0 : 1;
          if (ma !== mb) return sortOrder === 'asc' ? ma - mb : mb - ma;
        }
        const na = toNumber(va);
        const nb = toNumber(vb);
        if (!Number.isNaN(na) && !Number.isNaN(nb)) return sortOrder === 'asc' ? na - nb : nb - na;
        return sortOrder === 'asc' ? va.localeCompare(vb) : vb.localeCompare(va);
      });
      commitSheets((prev) =>
        prev.map((s, idx) => {
          if (idx !== activeSheetIdx) return s;
          const nextCells = { ...s.cells };
          rowNums.forEach((origRow, idxPos) => {
            const srcRow = sorted[idxPos];
            COLS.forEach((c) => {
              const srcCell = s.cells[cellKey(c, srcRow)];
              if (srcCell) nextCells[cellKey(c, origRow)] = { ...srcCell };
              else delete nextCells[cellKey(c, origRow)];
            });
          });
          return { ...s, cells: nextCells };
        })
      );
      setShowSortModal(false);
    };

    const autoFitColumn = (colIdx: number) => {
      const targetCols =
        selectionBounds.minC < selectionBounds.maxC && colIdx >= selectionBounds.minC && colIdx <= selectionBounds.maxC
          ? Array.from({ length: selectionBounds.maxC - selectionBounds.minC + 1 }, (_, i) => selectionBounds.minC + i)
          : [colIdx];
      const canvas = document.createElement('canvas');
      const ctx = canvas.getContext('2d');
      setColWidths((prev) => {
        const next = { ...prev };
        targetCols.forEach((ci) => {
          const colChar = COLS[ci];
          let maxW = 56;
          for (const r of ROWS) {
            const c = activeSheet.cells[cellKey(colChar, r)];
            if (!c || !c.raw) continue;
            const txt = formatCellValue(evalFormula(c.raw, activeSheet.cells), c.numberFormat);
            if (ctx) {
              ctx.font = `${c.bold ? '700' : '400'} 12.5px "Segoe UI", Calibri, sans-serif`;
              const w = ctx.measureText(txt).width + (r === 1 && autoFilterEnabled ? 34 : 18);
              if (w > maxW) maxW = w;
            } else {
              const w = txt.length * 8 + 20;
              if (w > maxW) maxW = w;
            }
          }
          next[ci] = Math.min(480, Math.ceil(maxW));
        });
        return next;
      });
    };

    const autoFitRow = (rowNum: number) => {
      const targetRows =
        selectionBounds.minR < selectionBounds.maxR && rowNum >= selectionBounds.minR && rowNum <= selectionBounds.maxR
          ? Array.from({ length: selectionBounds.maxR - selectionBounds.minR + 1 }, (_, i) => selectionBounds.minR + i)
          : [rowNum];
      setRowHeights((prev) => {
        const next = { ...prev };
        targetRows.forEach((rn) => {
          let maxH = 24;
          COLS.forEach((colChar, ci) => {
            const c = activeSheet.cells[cellKey(colChar, rn)];
            if (!c || !c.raw) return;
            const txt = formatCellValue(evalFormula(c.raw, activeSheet.cells), c.numberFormat);
            const explicitLines = txt.split('\n').length;
            const colW = colWidths[ci] || 96;
            const wrappedLines = c.wrap ? Math.max(1, Math.ceil((txt.length * 7.2) / Math.max(24, colW - 12))) : 1;
            const lines = Math.max(explicitLines, wrappedLines);
            const h = lines * 18 + 6;
            if (h > maxH) maxH = h;
          });
          next[rn] = Math.min(300, maxH);
        });
        return next;
      });
    };

    const openColumnFilterPopover = (colIdx: number, e: React.MouseEvent<HTMLElement>) => {
      e.stopPropagation();
      const rect = e.currentTarget.getBoundingClientRect();
      const existing = columnFilters[colIdx];
      setFilterSearch('');
      setFilterDraftVals(existing?.selectedValues);
      setFilterDraftColor(existing?.color);
      setFilterDraftOp(existing?.condOp || 'none');
      setFilterDraftV1(existing?.condVal1 || '');
      setFilterDraftV2(existing?.condVal2 || '');
      setActiveFilterCol({
        colIdx,
        x: Math.min(rect.left, window.innerWidth - 280),
        y: Math.min(rect.bottom + 4, window.innerHeight - 360),
      });
    };

    useImperativeHandle(ref, () => ({
      openXlsxFile,
      openXlsxBuffer,
      execCommand: (cmd: string, value?: string) => {
        if (cmd === 'undo') {
          if (historyIdxRef.current > 0) {
            historyIdxRef.current -= 1;
            setSheets(JSON.parse(JSON.stringify(historyRef.current[historyIdxRef.current])));
          }
          return;
        }
        if (cmd === 'redo') {
          if (historyIdxRef.current < historyRef.current.length - 1) {
            historyIdxRef.current += 1;
            setSheets(JSON.parse(JSON.stringify(historyRef.current[historyIdxRef.current])));
          }
          return;
        }
        if (cmd === 'copyCells') return copySelectionToClipboard(false);
        if (cmd === 'cutCells') return copySelectionToClipboard(true);
        if (cmd === 'pasteCells') return void pasteFromClipboard(false);
        if (cmd === 'formatPainter') return startOrApplyFormatPainter();
        if (cmd === 'saveXlsx') return void exportXlsx();
        if (cmd === 'exportPdf') return printOrPdfExcel('pdf');
        if (cmd === 'openPrintDialog' || cmd === 'openPrintPreview') return void handlePrintPreviewOpen();
        if (cmd === 'setPrintArea') {
          const area = selectedCell === rangeEnd ? selectedCell : `${selectedCell}:${rangeEnd}`;
          setPrintArea(area);
          setPrintScope('printArea');
          onStatsChange(`Print Area: ${area}`);
          return;
        }
        if (cmd === 'clearPrintArea') {
          setPrintArea(null);
          setPrintScope('active');
          return;
        }
        if (cmd === 'toggleBorder') return updateSelectionCells({ border: !currentCell.border, borders: undefined });
        if (cmd === 'setBorder' && value) {
          const { minC, maxC, minR, maxR } = selectionBounds;
          commitSheets((prev) =>
            prev.map((s, idx) => {
              if (idx !== activeSheetIdx) return s;
              const nextCells = { ...s.cells };
              const getB = (k: string) => {
                const cur = nextCells[k];
                return cur?.borders || (cur?.border ? { top: true, right: true, bottom: true, left: true } : {});
              };
              let allOn = true;
              for (let r = minR; r <= maxR; r++) {
                for (let c = minC; c <= maxC; c++) {
                  const b = getB(cellKey(COLS[c], r));
                  if (value === 'bottom' && !b.bottom) allOn = false;
                  else if (value === 'top' && !b.top) allOn = false;
                  else if (value === 'left' && !b.left) allOn = false;
                  else if (value === 'right' && !b.right) allOn = false;
                  else if (value === 'all' && !(b.top && b.right && b.bottom && b.left)) allOn = false;
                  else if (value === 'outside') {
                    if ((r === minR && !b.top) || (r === maxR && !b.bottom) || (c === minC && !b.left) || (c === maxC && !b.right)) allOn = false;
                  } else if (value === 'inside') {
                    if ((r > minR && !b.top) || (r < maxR && !b.bottom) || (c > minC && !b.left) || (c < maxC && !b.right)) allOn = false;
                  }
                }
              }
              const targetVal = value === 'none' ? false : !allOn;
              for (let r = minR; r <= maxR; r++) {
                for (let c = minC; c <= maxC; c++) {
                  const k = cellKey(COLS[c], r);
                  const cur = nextCells[k] || { raw: '' };
                  const nextB = { ...getB(k) };
                  if (value === 'none') {
                    nextCells[k] = { ...cur, border: false, borders: {} };
                    continue;
                  }
                  if (value === 'all') {
                    nextB.top = targetVal; nextB.right = targetVal; nextB.bottom = targetVal; nextB.left = targetVal;
                  } else if (value === 'bottom') nextB.bottom = targetVal;
                  else if (value === 'top') nextB.top = targetVal;
                  else if (value === 'left') nextB.left = targetVal;
                  else if (value === 'right') nextB.right = targetVal;
                  else if (value === 'outside') {
                    if (r === minR) nextB.top = targetVal;
                    if (r === maxR) nextB.bottom = targetVal;
                    if (c === minC) nextB.left = targetVal;
                    if (c === maxC) nextB.right = targetVal;
                  } else if (value === 'inside') {
                    if (r > minR) nextB.top = targetVal;
                    if (r < maxR) nextB.bottom = targetVal;
                    if (c > minC) nextB.left = targetVal;
                    if (c < maxC) nextB.right = targetVal;
                  }
                  nextCells[k] = { ...cur, border: false, borders: nextB };
                }
              }
              return { ...s, cells: nextCells };
            })
          );
          return;
        }
        if (cmd === 'toggleFreezeTopRow') return setFreezeTopRow((v) => !v);
        if (cmd === 'clearNote') return updateSelectionCells({ note: undefined });
        if (cmd === 'duplicateSheet') {
          const copy: SheetData = { name: `${activeSheet.name} (2)`, cells: JSON.parse(JSON.stringify(activeSheet.cells)) };
          commitSheets((prev) => [...prev, copy]);
          setActiveSheetIdx(sheets.length);
          return;
        }
        if (cmd === 'removeDuplicates') {
          const p = parseRef(selectedCell);
          if (!p) return;
          const colChar = COLS[p.col];
          const seen = new Set<string>();
          commitSheets((prev) =>
            prev.map((s, idx) => {
              if (idx !== activeSheetIdx) return s;
              const nextCells = { ...s.cells };
              for (const r of ROWS) {
                if (r === 1) continue;
                const k = cellKey(colChar, r);
                const val = evalFormula(s.cells[k]?.raw || '', s.cells).trim();
                if (val !== '') {
                  if (seen.has(val)) delete nextCells[k];
                  else seen.add(val);
                }
              }
              return { ...s, cells: nextCells };
            })
          );
          return;
        }
        if (cmd === 'openFile') {
          if (isNativeDesktop()) {
            void nativeOpenFile('Excel Files (*.xlsx;*.xls;*.csv)|*.xlsx;*.xls;*.csv').then((res) => {
              if (res) {
                const bin = atob(res.base64);
                const bytes = new Uint8Array(bin.length);
                for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
                openXlsxBuffer(bytes.buffer);
              }
            });
            return;
          }
          fileInputRef.current?.click();
          return;
        }
        if (cmd === 'toggleBold') return updateSelectionCells({ bold: !currentCell.bold });
        if (cmd === 'toggleItalic') return updateSelectionCells({ italic: !currentCell.italic });
        if (cmd === 'toggleUnderline') return updateSelectionCells({ underline: !currentCell.underline });
        if (cmd === 'foreColor' && value) return updateSelectionCells({ color: value });
        if (cmd === 'cellBg' && value) return updateSelectionCells({ bg: value === 'transparent' ? undefined : value });
        if (cmd === 'align' && value) return updateSelectionCells({ align: value as 'left' | 'center' | 'right' });
        if (cmd === 'numberFormat' && value) return updateSelectionCells({ numberFormat: value as SheetCell['numberFormat'] });
        if (cmd === 'toggleWrap') return updateSelectionCells({ wrap: !currentCell.wrap });
        if (cmd === 'clearCell') return updateSelectionCells({ raw: '' });
        if (cmd === 'autoSum' || cmd === 'insertFormula') {
          return updateSingleCell(selectedCell, { raw: value || '=SUM(D2:D3)' });
        }
        if (cmd === 'sortAsc') return sortColumn(true);
        if (cmd === 'sortDesc') return sortColumn(false);
        if (cmd === 'openSortModal') {
          const p = parseRef(selectedCell);
          if (p) setSortColIdx(p.col);
          setShowSortModal(true);
          return;
        }
        if (cmd === 'openSortDialog') {
          const p = parseRef(selectedCell);
          if (p) setSortColIdx(p.col);
          openFormatCells('sort');
          return;
        }
        if (cmd === 'toggleAutoFilter') {
          setAutoFilterEnabled((v) => {
            if (v) setColumnFilters({});
            return !v;
          });
          return;
        }
        if (cmd === 'clearFilters') {
          setColumnFilters({});
          return;
        }
        if (cmd === 'toggleGridlines') return setShowGridlines((v) => !v);
        if (cmd === 'toggleFormulaBar') return setShowFormulaBar((v) => !v);
        if (cmd === 'toggleHeadings') return setShowHeadings((v) => !v);
        if (cmd === 'toggleShowFormulas') return setShowFormulasMode((v) => !v);
        if (cmd === 'openFxModal') return setShowFxModal(true);
        if (cmd === 'openFxDialog') return openFormatCells('fx');
        if (cmd === 'openFormatCellsDialog') return openFormatCells('font');
        if (cmd === 'openNumberDialog') return openFormatCells('number');
        if (cmd === 'openFindReplaceDialog') return openFormatCells('find');
        if (cmd === 'openExcelPageSetupDialog') return openFormatCells('page');
        if (cmd === 'setOrientation' && (value === 'portrait' || value === 'landscape')) return setExcelOrientation(value);
        if (cmd === 'clearFormats') return updateSelectionCells({ bold: false, italic: false, underline: false, bg: undefined, color: undefined, numberFormat: 'general' });
        if (cmd === 'trimWhitespace') {
          commitSheets((prev) =>
            prev.map((s, idx) => {
              if (idx !== activeSheetIdx) return s;
              const nextCells: Record<string, SheetCell> = {};
              Object.entries(s.cells).forEach(([k, v]) => {
                nextCells[k] = { ...v, raw: v.raw.trim() };
              });
              return { ...s, cells: nextCells };
            })
          );
          return;
        }
        if (cmd === 'insertCol') {
          const p = parseRef(selectedCell);
          if (!p) return;
          commitSheets((prev) =>
            prev.map((s, idx) => {
              if (idx !== activeSheetIdx) return s;
              const nextCells: Record<string, SheetCell> = {};
              Object.entries(s.cells).forEach(([k, v]) => {
                const refP = parseRef(k);
                if (!refP) return;
                if (refP.col >= p.col && refP.col + 1 < COLS.length) nextCells[cellKey(COLS[refP.col + 1], refP.row)] = v;
                else if (refP.col < p.col) nextCells[k] = v;
              });
              return { ...s, cells: nextCells };
            })
          );
          return;
        }
        if (cmd === 'deleteCol') {
          const p = parseRef(selectedCell);
          if (!p) return;
          commitSheets((prev) =>
            prev.map((s, idx) => {
              if (idx !== activeSheetIdx) return s;
              const nextCells: Record<string, SheetCell> = {};
              Object.entries(s.cells).forEach(([k, v]) => {
                const refP = parseRef(k);
                if (!refP || refP.col === p.col) return;
                if (refP.col > p.col) nextCells[cellKey(COLS[refP.col - 1], refP.row)] = v;
                else nextCells[k] = v;
              });
              return { ...s, cells: nextCells };
            })
          );
          return;
        }
        if (cmd === 'addNote') {
          const note = window.prompt(lang === 'vi' ? 'Ghi chú cho ô này:' : 'Cell Note:', currentCell.note || '');
          if (note !== null) updateSingleCell(selectedCell, { note });
          return;
        }
        if (cmd === 'zoom' && value) return setZoom(Number(value));
        if (cmd === 'insertChart') return setShowChartModal(true);
        if (cmd === 'addSheet') {
          commitSheets((prev) => [...prev, { name: `Sheet${prev.length + 1}`, cells: {} }]);
          setActiveSheetIdx(sheets.length);
        }
        if (cmd === 'deleteSheet' && sheets.length > 1) {
          commitSheets((prev) => prev.filter((_, i) => i !== activeSheetIdx));
          setActiveSheetIdx(Math.max(0, activeSheetIdx - 1));
        }
        if (cmd === 'insertRow') {
          const p = parseRef(selectedCell);
          if (!p) return;
          commitSheets((prev) =>
            prev.map((s, idx) => {
              if (idx !== activeSheetIdx) return s;
              const nextCells: Record<string, SheetCell> = {};
              Object.entries(s.cells).forEach(([k, v]) => {
                const refP = parseRef(k);
                if (!refP) return;
                if (refP.row >= p.row) nextCells[cellKey(COLS[refP.col], refP.row + 1)] = v;
                else nextCells[k] = v;
              });
              return { ...s, cells: nextCells };
            })
          );
        }
        if (cmd === 'deleteRow') {
          const p = parseRef(selectedCell);
          if (!p) return;
          commitSheets((prev) =>
            prev.map((s, idx) => {
              if (idx !== activeSheetIdx) return s;
              const nextCells: Record<string, SheetCell> = {};
              Object.entries(s.cells).forEach(([k, v]) => {
                const refP = parseRef(k);
                if (!refP || refP.row === p.row) return;
                if (refP.row > p.row) nextCells[cellKey(COLS[refP.col], refP.row - 1)] = v;
                else nextCells[k] = v;
              });
              return { ...s, cells: nextCells };
            })
          );
        }
      },
    }));

    // Extract chart data from column A (labels) and selected/numeric column
    const chartData = useMemo(() => {
      const items: { label: string; value: number }[] = [];
      for (let r = 2; r <= 20; r++) {
        const lbl = evalFormula(activeSheet.cells[`A${r}`]?.raw || '', activeSheet.cells);
        const val = Number(evalFormula(activeSheet.cells[`D${r}`]?.raw || activeSheet.cells[`B${r}`]?.raw || '', activeSheet.cells));
        if (lbl && !Number.isNaN(val)) items.push({ label: lbl, value: val });
      }
      return items;
    }, [activeSheet]);

    return (
      <div
        ref={wrapRef}
        className="cusc-excel-wrap"
        tabIndex={0}
        onKeyDown={(e) => {
          if (editingCell) return;
          if (
            e.target instanceof HTMLInputElement ||
            e.target instanceof HTMLTextAreaElement ||
            e.target instanceof HTMLSelectElement
          ) {
            return;
          }
          if (e.key === 'Escape') {
            if (isFormatPainting) {
              e.preventDefault();
              setIsFormatPainting(false);
              setCopiedFormat(null);
              onFormatPainterChange?.(false);
              return;
            }
            if (marchingRange) {
              e.preventDefault();
              setMarchingRange(null);
              setCellClipboard(null);
              return;
            }
          }
          if (e.ctrlKey || e.metaKey) {
            const k = e.key.toLowerCase();
            if (k === 'z') {
              e.preventDefault();
              if (historyIdxRef.current > 0) {
                historyIdxRef.current -= 1;
                setSheets(JSON.parse(JSON.stringify(historyRef.current[historyIdxRef.current])));
              }
              return;
            }
            if (k === 'y') {
              e.preventDefault();
              if (historyIdxRef.current < historyRef.current.length - 1) {
                historyIdxRef.current += 1;
                setSheets(JSON.parse(JSON.stringify(historyRef.current[historyIdxRef.current])));
              }
              return;
            }
            if (k === 'c') { e.preventDefault(); copySelectionToClipboard(false); return; }
            if (k === 'x') { e.preventDefault(); copySelectionToClipboard(true); return; }
            if (k === 'v') { e.preventDefault(); void pasteFromClipboard(false); return; }
            if (k === 'b') { e.preventDefault(); updateSelectionCells({ bold: !currentCell.bold }); return; }
            if (k === 'i') { e.preventDefault(); updateSelectionCells({ italic: !currentCell.italic }); return; }
            if (k === 'u') { e.preventDefault(); updateSelectionCells({ underline: !currentCell.underline }); return; }
            if (k === 's') { e.preventDefault(); void exportXlsx(); return; }
            if (k === 'p') { e.preventDefault(); void handlePrintPreviewOpen(); return; }
            if (k === 'f' || k === 'h') { e.preventDefault(); openFormatCells('find'); return; }
            if (k === '1') { e.preventDefault(); openFormatCells('number'); return; }
            if (k === 'a') {
              e.preventDefault();
              setSelectedCell('A1');
              setRangeEnd(`${COLS[COLS.length - 1]}${ROWS.length}`);
              return;
            }
          }
          if (e.key === 'ArrowDown') { e.preventDefault(); moveSelection(0, 1, e.shiftKey); }
          else if (e.key === 'ArrowUp') { e.preventDefault(); moveSelection(0, -1, e.shiftKey); }
          else if (e.key === 'ArrowRight') { e.preventDefault(); moveSelection(1, 0, e.shiftKey); }
          else if (e.key === 'ArrowLeft') { e.preventDefault(); moveSelection(-1, 0, e.shiftKey); }
          else if (e.key === 'Tab') { e.preventDefault(); moveSelection(e.shiftKey ? -1 : 1, 0, false); }
          else if (e.key === 'PageDown') { e.preventDefault(); moveSelection(0, 15, e.shiftKey); }
          else if (e.key === 'PageUp') { e.preventDefault(); moveSelection(0, -15, e.shiftKey); }
          else if (e.key === 'Home') {
            e.preventDefault();
            const p = parseRef(e.shiftKey ? rangeEnd : selectedCell);
            if (e.ctrlKey || e.metaKey) jumpToCell(0, 1, e.shiftKey);
            else if (p) jumpToCell(0, p.row, e.shiftKey);
          } else if (e.key === 'End') {
            e.preventDefault();
            const p = parseRef(e.shiftKey ? rangeEnd : selectedCell);
            if (!p) return;
            if (e.ctrlKey || e.metaKey) {
              let maxC = 0;
              let maxR = 1;
              for (const k of Object.keys(activeSheet.cells)) {
                if ((activeSheet.cells[k]?.raw || '') !== '') {
                  const kp = parseRef(k);
                  if (kp) {
                    if (kp.col > maxC) maxC = kp.col;
                    if (kp.row > maxR) maxR = kp.row;
                  }
                }
              }
              jumpToCell(maxC, maxR, e.shiftKey);
            } else {
              let lastCol = 0;
              for (let c = COLS.length - 1; c >= 0; c--) {
                if ((activeSheet.cells[cellKey(COLS[c], p.row)]?.raw || '') !== '') {
                  lastCol = c;
                  break;
                }
              }
              jumpToCell(lastCol, p.row, e.shiftKey);
            }
          } else if (e.key === 'Enter' && marchingRange && cellClipboard) {
            e.preventDefault();
            void pasteFromClipboard(false);
            setMarchingRange(null);
            setCellClipboard(null);
            return;
          } else if (e.key === 'Enter' || e.key === 'F2') {
            e.preventDefault();
            setMarchingRange(null);
            setEditingCell(selectedCell);
            setEditDraft(currentCell.raw);
          } else if (e.key === 'Delete' || e.key === 'Backspace') {
            e.preventDefault();
            updateSelectionCells({ raw: '' });
          } else if (e.key.length === 1 && !e.ctrlKey && !e.metaKey && !e.altKey) {
            e.preventDefault();
            setMarchingRange(null);
            setEditingCell(selectedCell);
            setEditDraft(e.key);
          }
        }}
      >
        <input
          ref={fileInputRef}
          type="file"
          accept=".xlsx,.xls,.csv"
          style={{ display: 'none' }}
          onChange={(e) => {
            const f = e.target.files?.[0];
            if (f) void openXlsxFile(f);
          }}
        />
        {showFormulaBar && (
          <div className="cusc-formula-bar" style={{ position: 'relative' }}>
            <input className="cusc-cell-ref" value={selectedCell} readOnly />
            <button
              type="button"
              className="cusc-btn compact"
              title={lang === 'vi' ? 'Chèn hàm (fx)' : 'Insert Function (fx)'}
              onClick={() => setShowFxModal(true)}
              style={{ fontStyle: 'italic', fontWeight: 700, color: '#107c41' }}
            >
              fx
            </button>
            <input
              ref={formulaInputRef}
              className="cusc-formula-input"
              value={formulaBarDraft ?? currentCell.raw}
              placeholder={lang === 'vi' ? 'Nhập giá trị hoặc gõ = để xem gợi ý công thức (VD: =SUM(D2:D3))' : 'Enter value or type = for formula suggestions (e.g. =SUM(D2:D3))'}
              onFocus={() => {
                formulaCancelRef.current = false;
                setFormulaFocused(true);
                setFormulaBarDraft(currentCell.raw);
              }}
              onBlur={() => {
                const draftToCommit = formulaBarDraft;
                const wasCancelled = formulaCancelRef.current;
                setTimeout(() => {
                  setFormulaFocused(false);
                  setFormulaNavCell(null);
                  setFormulaNavAnchor(null);
                  if (!wasCancelled && draftToCommit !== null && draftToCommit !== currentCell.raw && !formulaDragStart) {
                    updateSingleCell(selectedCell, { raw: autoCloseFormulaParens(draftToCommit) });
                  }
                  setFormulaBarDraft(null);
                  formulaCancelRef.current = false;
                }, 180);
              }}
              onChange={(e) => {
                setFxSuggestIdx(0);
                setFormulaNavCell(null);
                setFormulaNavAnchor(null);
                setFormulaBarDraft(e.target.value);
              }}
              onKeyDown={(e) => {
                const draftVal = formulaBarDraft ?? currentCell.raw;
                if (fxQuery && fxQuery.length > 0) {
                  if (e.key === 'ArrowDown') { e.preventDefault(); setFxSuggestIdx((i) => Math.min(fxQuery.length - 1, i + 1)); return; }
                  if (e.key === 'ArrowUp') { e.preventDefault(); setFxSuggestIdx((i) => Math.max(0, i - 1)); return; }
                  if (e.key === 'Tab') {
                    e.preventDefault();
                    const picked = fxQuery[fxSuggestIdx] || fxQuery[0];
                    setFormulaBarDraft(`=${picked.name}(`);
                    return;
                  }
                }
                if (e.key === 'Escape') {
                  e.preventDefault();
                  formulaCancelRef.current = true;
                  setFormulaBarDraft(null);
                  setFormulaNavCell(null);
                  setFormulaNavAnchor(null);
                  setFormulaFocused(false);
                  formulaInputRef.current?.blur();
                  wrapRef.current?.focus({ preventScroll: true });
                  return;
                }
                if (e.key === 'F4' && draftVal.startsWith('=')) {
                  e.preventDefault();
                  const inp = e.currentTarget;
                  const pos = inp.selectionStart ?? draftVal.length;
                  const { next, nextPos } = cycleAbsoluteRefAtCursor(draftVal, pos);
                  setFormulaBarDraft(next);
                  requestAnimationFrame(() => inp.setSelectionRange(nextPos, nextPos));
                  return;
                }
                if (e.key === 'Enter') {
                  e.preventDefault();
                  if (formulaBarDraft !== null) {
                    updateSingleCell(selectedCell, { raw: autoCloseFormulaParens(formulaBarDraft) });
                  }
                  setFormulaBarDraft(null);
                  setFormulaNavCell(null);
                  setFormulaNavAnchor(null);
                  setFormulaFocused(false);
                  formulaInputRef.current?.blur();
                  moveSelection(0, 1);
                  wrapRef.current?.focus({ preventScroll: true });
                  return;
                }
                if (
                  draftVal.startsWith('=') &&
                  (e.key === 'ArrowUp' || e.key === 'ArrowDown' || e.key === 'ArrowLeft' || e.key === 'ArrowRight') &&
                  (formulaNavCell !== null || /[=+\-*/,(^<>&]$/.test(draftVal.trim()))
                ) {
                  e.preventDefault();
                  const dc = e.key === 'ArrowLeft' ? -1 : e.key === 'ArrowRight' ? 1 : 0;
                  const dr = e.key === 'ArrowUp' ? -1 : e.key === 'ArrowDown' ? 1 : 0;
                  const base = parseRef(formulaNavCell || selectedCell);
                  if (!base) return;
                  const nc = Math.max(0, Math.min(COLS.length - 1, base.col + dc));
                  const nr = Math.max(1, Math.min(ROWS.length, base.row + dr));
                  const nextKey = cellKey(COLS[nc], nr);
                  if (e.shiftKey) {
                    const anchor = formulaNavAnchor || formulaNavCell || selectedCell;
                    setFormulaNavAnchor(anchor);
                    setFormulaNavCell(nextKey);
                    insertOrReplaceFormulaRef(anchor === nextKey ? nextKey : `${anchor}:${nextKey}`);
                  } else {
                    setFormulaNavAnchor(nextKey);
                    setFormulaNavCell(nextKey);
                    insertOrReplaceFormulaRef(nextKey);
                  }
                  scrollCellIntoView(nextKey);
                }
              }}
            />
            {formulaFocused && fxQuery && fxQuery.length > 0 && (
              <div className="cusc-fx-suggest" onMouseDown={(e) => e.preventDefault()}>
                {fxQuery.map((fn, idx) => (
                  <button
                    key={fn.name}
                    type="button"
                    className={`cusc-fx-suggest-item ${idx === fxSuggestIdx ? 'active' : ''}`}
                    onClick={() => setFormulaBarDraft(`=${fn.name}(`)}
                  >
                    <span className="cusc-fx-name">={fn.name}(...)</span>
                    <span className="cusc-fx-desc">{lang === 'vi' ? fn.descVi : fn.descEn}</span>
                  </button>
                ))}
              </div>
            )}
          </div>
        )}
        <div
          ref={gridWrapRef}
          className="cusc-excel-grid-scroll"
          style={{ cursor: isFormatPainting ? 'crosshair' : undefined }}
          onWheel={(e) => {
            if (e.shiftKey && e.deltaY !== 0 && e.deltaX === 0 && gridWrapRef.current) {
              gridWrapRef.current.scrollLeft += e.deltaY;
              e.preventDefault();
            }
          }}
        >
          <table
            className={`cusc-excel-table ${showGridlines ? '' : 'no-gridlines'} ${isFormatPainting ? 'format-painting' : ''}`}
            style={{ zoom: `${zoom}%` }}
          >
            {showHeadings && (
              <thead>
                <tr>
                  <th
                    className="row-hdr"
                    title={lang === 'vi' ? 'Chọn tất cả' : 'Select All'}
                    onMouseDown={(e) => {
                      if (e.button !== 0) return;
                      setSelectedCell('A1');
                      setRangeEnd(`${COLS[COLS.length - 1]}${ROWS.length}`);
                      setEditingCell(null);
                      wrapRef.current?.focus({ preventScroll: true });
                    }}
                  />
                  {COLS.map((c, cIdx) => {
                    const isColActive = cIdx >= selectionBounds.minC && cIdx <= selectionBounds.maxC;
                    const w = colWidths[cIdx] ?? 96;
                    return (
                      <th
                        key={c}
                        className={isColActive ? 'hdr-active' : undefined}
                        style={{ width: w, minWidth: w, maxWidth: w }}
                        onMouseDown={(e) => {
                          if (e.button !== 0) return;
                          if (e.shiftKey) {
                            const sP = parseRef(selectedCell);
                            const startCol = sP ? COLS[sP.col] : c;
                            setSelectedCell(`${startCol}1`);
                            setRangeEnd(`${c}${ROWS.length}`);
                          } else {
                            setSelectedCell(`${c}1`);
                            setRangeEnd(`${c}${ROWS.length}`);
                            setIsDraggingColHdr(true);
                          }
                          setEditingCell(null);
                          wrapRef.current?.focus({ preventScroll: true });
                        }}
                        onContextMenu={(e) => {
                          e.preventDefault();
                          if (cIdx < selectionBounds.minC || cIdx > selectionBounds.maxC || selectionBounds.minR > 1 || selectionBounds.maxR < ROWS.length) {
                            setSelectedCell(`${c}1`);
                            setRangeEnd(`${c}${ROWS.length}`);
                          }
                          setContextMenu({ x: e.clientX, y: e.clientY, target: 'col', colIdx: cIdx });
                        }}
                        onMouseEnter={() => {
                          if (isDraggingColHdr) setRangeEnd(`${c}${ROWS.length}`);
                        }}
                      >
                        {c}
                        <div
                          className="cusc-col-resizer"
                          onMouseDown={(e) => {
                            e.preventDefault();
                            e.stopPropagation();
                            const targetCols =
                              selectionBounds.minC < selectionBounds.maxC && cIdx >= selectionBounds.minC && cIdx <= selectionBounds.maxC
                                ? Array.from({ length: selectionBounds.maxC - selectionBounds.minC + 1 }, (_, i) => selectionBounds.minC + i)
                                : [cIdx];
                            resizingColRef.current = { colIdx: cIdx, startX: e.clientX, startW: w, targetCols };
                          }}
                          onDoubleClick={(e) => {
                            e.preventDefault();
                            e.stopPropagation();
                            autoFitColumn(cIdx);
                          }}
                        />
                      </th>
                    );
                  })}
                </tr>
              </thead>
            )}
            <tbody>
              {ROWS.map((r) => {
                if (filteredHiddenRows.has(r)) return null;
                const isRowActive = r >= selectionBounds.minR && r <= selectionBounds.maxR;
                const rowH = rowHeights[r] ?? 24;
                return (
                <tr key={r} style={{ height: rowH }}>
                  {showHeadings && (
                    <th
                      className={`row-hdr ${isRowActive ? 'hdr-active' : ''}`}
                      style={{ height: rowH }}
                      onMouseDown={(e) => {
                        if (e.button !== 0) return;
                        if (e.shiftKey) {
                          const sP = parseRef(selectedCell);
                          const startRow = sP ? sP.row : r;
                          setSelectedCell(`A${startRow}`);
                          setRangeEnd(`${COLS[COLS.length - 1]}${r}`);
                        } else {
                          setSelectedCell(`A${r}`);
                          setRangeEnd(`${COLS[COLS.length - 1]}${r}`);
                          setIsDraggingRowHdr(true);
                        }
                        setEditingCell(null);
                        wrapRef.current?.focus({ preventScroll: true });
                      }}
                      onContextMenu={(e) => {
                        e.preventDefault();
                        if (r < selectionBounds.minR || r > selectionBounds.maxR || selectionBounds.minC > 0 || selectionBounds.maxC < COLS.length - 1) {
                          setSelectedCell(`A${r}`);
                          setRangeEnd(`${COLS[COLS.length - 1]}${r}`);
                        }
                        setContextMenu({ x: e.clientX, y: e.clientY, target: 'row', rowNum: r });
                      }}
                      onMouseEnter={() => {
                        if (isDraggingRowHdr) setRangeEnd(`${COLS[COLS.length - 1]}${r}`);
                      }}
                    >
                      {r}
                      <div
                        className="cusc-row-resizer"
                        onMouseDown={(e) => {
                          e.preventDefault();
                          e.stopPropagation();
                          const targetRows =
                            selectionBounds.minR < selectionBounds.maxR && r >= selectionBounds.minR && r <= selectionBounds.maxR
                              ? Array.from({ length: selectionBounds.maxR - selectionBounds.minR + 1 }, (_, i) => selectionBounds.minR + i)
                              : [r];
                          resizingRowRef.current = { rowNum: r, startY: e.clientY, startH: rowH, targetRows };
                        }}
                        onDoubleClick={(e) => {
                          e.preventDefault();
                          e.stopPropagation();
                          autoFitRow(r);
                        }}
                      />
                    </th>
                  )}
                  {COLS.map((c, cIdx) => {
                    const key = cellKey(c, r);
                    const cell = activeSheet.cells[key];
                    const isEditing = editingCell === key;
                    const display = cell
                      ? showFormulasMode
                        ? cell.raw
                        : formatCellValue(evalFormula(cell.raw, activeSheet.cells), cell.numberFormat)
                      : '';
                    const isNum = display !== '' && !display.startsWith('#') && !Number.isNaN(toNumber(display));
                    const inSelection = selectedSet.has(key);
                    const borderShadows: string[] = [];
                    if (inSelection && !isEditing) {
                      if (r === selectionBounds.minR) borderShadows.push('inset 0 2px 0 0 #107c41');
                      if (r === selectionBounds.maxR) borderShadows.push('inset 0 -2px 0 0 #107c41');
                      if (cIdx === selectionBounds.minC) borderShadows.push('inset 2px 0 0 0 #107c41');
                      if (cIdx === selectionBounds.maxC) borderShadows.push('inset -2px 0 0 0 #107c41');
                    }
                    const isMTop = marchingRange && r === marchingRange.minR && cIdx >= marchingRange.minC && cIdx <= marchingRange.maxC;
                    const isMBottom = marchingRange && r === marchingRange.maxR && cIdx >= marchingRange.minC && cIdx <= marchingRange.maxC;
                    const isMLeft = marchingRange && cIdx === marchingRange.minC && r >= marchingRange.minR && r <= marchingRange.maxR;
                    const isMRight = marchingRange && cIdx === marchingRange.maxC && r >= marchingRange.minR && r <= marchingRange.maxR;
                    const b = cell?.borders;
                    const hasAllBorder = cell?.border;
                    return (
                      <td
                        key={key}
                        data-cell={key}
                        title={cell?.note || undefined}
                        className={`${selectedCell === key ? 'selected' : inSelection ? 'in-range' : ''} ${fillPreviewKeys.has(key) ? 'fill-preview' : ''} ${formulaRefSet.has(key) ? 'ref-highlight' : ''}`}
                        style={{
                          position: freezeTopRow && r === 1 ? 'sticky' : 'relative',
                          top: freezeTopRow && r === 1 ? 24 : undefined,
                          zIndex: freezeTopRow && r === 1 ? 2 : undefined,
                          width: colWidths[cIdx] ?? 96,
                          minWidth: colWidths[cIdx] ?? 96,
                          maxWidth: colWidths[cIdx] ?? 96,
                          height: rowH,
                          fontFamily: cell?.fontFamily || undefined,
                          fontSize: cell?.fontSize ? `${cell.fontSize}px` : undefined,
                          fontWeight: cell?.bold ? 700 : 400,
                          fontStyle: cell?.italic ? 'italic' : 'normal',
                          textDecoration: cell?.underline ? 'underline' : 'none',
                          textAlign: cell?.align || (isNum ? 'right' : 'left'),
                          backgroundColor: cell?.bg || (freezeTopRow && r === 1 ? '#f8fafc' : undefined),
                          color: cell?.color || undefined,
                          borderTop: hasAllBorder || b?.top ? '1px solid #333' : undefined,
                          borderRight: hasAllBorder || b?.right ? '1px solid #333' : undefined,
                          borderBottom: hasAllBorder || b?.bottom ? '1px solid #333' : undefined,
                          borderLeft: hasAllBorder || b?.left ? '1px solid #333' : undefined,
                          boxShadow: borderShadows.length > 0 ? borderShadows.join(', ') : undefined,
                          whiteSpace: cell?.wrap ? 'normal' : 'nowrap',
                        }}
                        onMouseDown={(e) => {
                          if (e.button !== 0) return;
                          if (isEditingFormula && key !== selectedCell) {
                            e.preventDefault();
                            const existingIdx = formulaRefEntries.findIndex((ent) => ent.keys.includes(key));
                            if (existingIdx >= 0) {
                              setActiveRefIndex(existingIdx);
                            } else {
                              setActiveRefIndex(null);
                            }
                            setFormulaDragStart(key);
                            insertOrReplaceFormulaRef(key);
                            return;
                          }
                          if (e.shiftKey) {
                            setRangeEnd(key);
                          } else {
                            setSelectedCell(key);
                            setRangeEnd(key);
                            setIsDraggingGrid(true);
                          }
                          setEditingCell(null);
                          wrapRef.current?.focus({ preventScroll: true });
                        }}
                        onContextMenu={(e) => {
                          e.preventDefault();
                          if (!selectedSet.has(key)) {
                            setSelectedCell(key);
                            setRangeEnd(key);
                          }
                          setContextMenu({ x: e.clientX, y: e.clientY, target: 'cell' });
                        }}
                        onMouseEnter={() => {
                          if (isFillDragging) {
                            setFillEndCell(key);
                            return;
                          }
                          if (formulaDragStart && isEditingFormula) {
                            const refStr = formulaDragStart === key ? key : `${formulaDragStart}:${key}`;
                            insertOrReplaceFormulaRef(refStr);
                            return;
                          }
                          if (isDraggingGrid) {
                            setRangeEnd(key);
                          }
                        }}
                        onDoubleClick={() => {
                          setSelectedCell(key);
                          setRangeEnd(key);
                          setEditingCell(key);
                          setEditDraft(cell?.raw || '');
                        }}
                      >
                        {isEditing ? (
                          <input
                            autoFocus
                            className="cusc-excel-inline-input"
                            value={editDraft}
                            onChange={(e) => {
                              setFormulaNavCell(null);
                              setFormulaNavAnchor(null);
                              setEditDraft(e.target.value);
                            }}
                            onBlur={() => {
                              if (!formulaDragStart) {
                                updateSingleCell(key, { raw: autoCloseFormulaParens(editDraft) });
                                setEditingCell(null);
                                setFormulaNavCell(null);
                                setFormulaNavAnchor(null);
                              }
                            }}
                            onKeyDown={(e) => {
                              if (
                                editDraft.startsWith('=') &&
                                (e.key === 'ArrowUp' || e.key === 'ArrowDown' || e.key === 'ArrowLeft' || e.key === 'ArrowRight') &&
                                !(fxQuery && fxQuery.length > 0 && (e.key === 'ArrowUp' || e.key === 'ArrowDown')) &&
                                (formulaNavCell !== null || /[=+\-*/,(^<>&]$/.test(editDraft.trim()))
                              ) {
                                e.preventDefault();
                                const dc = e.key === 'ArrowLeft' ? -1 : e.key === 'ArrowRight' ? 1 : 0;
                                const dr = e.key === 'ArrowUp' ? -1 : e.key === 'ArrowDown' ? 1 : 0;
                                const base = parseRef(formulaNavCell || selectedCell);
                                if (!base) return;
                                const nc = Math.max(0, Math.min(COLS.length - 1, base.col + dc));
                                const nr = Math.max(1, Math.min(ROWS.length, base.row + dr));
                                const nextKey = cellKey(COLS[nc], nr);
                                if (e.shiftKey) {
                                  const anchor = formulaNavAnchor || formulaNavCell || selectedCell;
                                  setFormulaNavAnchor(anchor);
                                  setFormulaNavCell(nextKey);
                                  insertOrReplaceFormulaRef(anchor === nextKey ? nextKey : `${anchor}:${nextKey}`);
                                } else {
                                  setFormulaNavAnchor(nextKey);
                                  setFormulaNavCell(nextKey);
                                  insertOrReplaceFormulaRef(nextKey);
                                }
                                scrollCellIntoView(nextKey);
                                return;
                              }
                              if (e.key === 'F4' && editDraft.startsWith('=')) {
                                e.preventDefault();
                                const inp = e.currentTarget;
                                const pos = inp.selectionStart ?? editDraft.length;
                                const { next, nextPos } = cycleAbsoluteRefAtCursor(editDraft, pos);
                                setEditDraft(next);
                                requestAnimationFrame(() => inp.setSelectionRange(nextPos, nextPos));
                                return;
                              }
                              if (e.key === 'Enter') {
                                e.preventDefault();
                                updateSingleCell(key, { raw: autoCloseFormulaParens(editDraft) });
                                setEditingCell(null);
                                setFormulaNavCell(null);
                                setFormulaNavAnchor(null);
                                moveSelection(0, 1);
                                wrapRef.current?.focus({ preventScroll: true });
                              } else if (e.key === 'Tab') {
                                e.preventDefault();
                                updateSingleCell(key, { raw: autoCloseFormulaParens(editDraft) });
                                setEditingCell(null);
                                setFormulaNavCell(null);
                                setFormulaNavAnchor(null);
                                moveSelection(e.shiftKey ? -1 : 1, 0);
                                wrapRef.current?.focus({ preventScroll: true });
                              } else if (e.key === 'Escape') {
                                setEditingCell(null);
                                setFormulaNavCell(null);
                                setFormulaNavAnchor(null);
                                wrapRef.current?.focus({ preventScroll: true });
                              }
                            }}
                          />
                        ) : (
                          display
                        )}
                        {isMTop && <span className="cusc-ants-top" />}
                        {isMBottom && <span className="cusc-ants-bottom" />}
                        {isMLeft && <span className="cusc-ants-left" />}
                        {isMRight && <span className="cusc-ants-right" />}
                        {autoFilterEnabled && r === 1 && !isEditing && (display !== '' || columnFilters[cIdx]) && (
                          <button
                            type="button"
                            className={`cusc-filter-btn ${columnFilters[cIdx] ? 'active' : ''}`}
                            title={lang === 'vi' ? 'Lọc & Sắp xếp cột này' : 'Filter & Sort Column'}
                            onMouseDown={(e) => openColumnFilterPopover(cIdx, e)}
                          >
                            ▾
                          </button>
                        )}
                        {rangeEnd === key && !isEditing && (
                          <div
                            className="cusc-fill-handle"
                            title={lang === 'vi' ? 'Kéo để điền chuỗi số hoặc sao chép công thức' : 'Drag to fill series or copy formula'}
                            onMouseDown={(e) => {
                              e.preventDefault();
                              e.stopPropagation();
                              setIsFillDragging(true);
                              setFillEndCell(key);
                            }}
                          />
                        )}
                      </td>
                    );
                  })}
                </tr>
                );
              })}
            </tbody>
          </table>
        </div>
        <div className="cusc-sheet-tabs">
          {sheets.map((s, idx) => (
            <button
              key={s.name}
              className={`cusc-sheet-tab ${idx === activeSheetIdx ? 'active' : ''}`}
              onClick={() => setActiveSheetIdx(idx)}
              onDoubleClick={() => {
                const nextName = window.prompt(lang === 'vi' ? 'Đổi tên Sheet:' : 'Rename Sheet:', s.name);
                if (nextName && nextName.trim()) {
                  commitSheets((prev) => prev.map((sh, i) => (i === idx ? { ...sh, name: nextName.trim() } : sh)));
                }
              }}
            >
              {s.name}
            </button>
          ))}
          <button
            className="cusc-sheet-tab"
            title={lang === 'vi' ? 'Thêm Sheet mới' : 'Add Sheet'}
            onClick={() => {
              commitSheets((prev) => [...prev, { name: `Sheet${prev.length + 1}`, cells: {} }]);
              setActiveSheetIdx(sheets.length);
            }}
          >
            +
          </button>
        </div>

        {contextMenu && (
          <div
            className="cusc-context-menu"
            style={{ left: Math.min(contextMenu.x, window.innerWidth - 230), top: Math.min(contextMenu.y, window.innerHeight - 380) }}
            onClick={(e) => e.stopPropagation()}
          >
            <button className="cusc-context-item" onClick={() => { copySelectionToClipboard(true); setContextMenu(null); }}>
              <span style={{ display: 'inline-flex', alignItems: 'center', gap: 7 }}><FluentIcon name="cut" size={14} /> {lang === 'vi' ? 'Cắt (Cut)' : 'Cut'}</span><span style={{ color: '#888' }}>Ctrl+X</span>
            </button>
            <button className="cusc-context-item" onClick={() => { copySelectionToClipboard(false); setContextMenu(null); }}>
              <span style={{ display: 'inline-flex', alignItems: 'center', gap: 7 }}><FluentIcon name="copy" size={14} /> {lang === 'vi' ? 'Sao chép (Copy)' : 'Copy'}</span><span style={{ color: '#888' }}>Ctrl+C</span>
            </button>
            <button className="cusc-context-item" onClick={() => { void pasteFromClipboard(false); setContextMenu(null); }}>
              <span style={{ display: 'inline-flex', alignItems: 'center', gap: 7 }}><FluentIcon name="paste" size={14} /> {lang === 'vi' ? 'Dán (Paste)' : 'Paste'}</span><span style={{ color: '#888' }}>Ctrl+V</span>
            </button>
            {contextMenu.target === 'cell' && (
              <button className="cusc-context-item" onClick={() => { void pasteFromClipboard(true); setContextMenu(null); }}>
                <span style={{ display: 'inline-flex', alignItems: 'center', gap: 7 }}><FluentIcon name="values" size={14} /> {lang === 'vi' ? 'Chỉ dán giá trị (Paste Values)' : 'Paste Values Only'}</span>
              </button>
            )}
            <div className="cusc-context-sep" />
            <button className="cusc-context-item" onClick={() => { startOrApplyFormatPainter(); setContextMenu(null); }}>
              <span style={{ display: 'inline-flex', alignItems: 'center', gap: 7 }}><FluentIcon name="paintbrush" size={14} /> {lang === 'vi' ? 'Sao chép định dạng (Format Paint)' : 'Format Paint'}</span>
            </button>
            <button className="cusc-context-item" onClick={() => { openFormatCells('number'); setContextMenu(null); }}>
              <span style={{ display: 'inline-flex', alignItems: 'center', gap: 7 }}><FluentIcon name="fx" size={14} /> {lang === 'vi' ? 'Định dạng ô (Format Cells...)' : 'Format Cells...'}</span><span style={{ color: '#888' }}>Ctrl+1</span>
            </button>
            <button className="cusc-context-item" onClick={() => { updateSelectionCells({ raw: '' }); setContextMenu(null); }}>
              <span style={{ display: 'inline-flex', alignItems: 'center', gap: 7 }}><FluentIcon name="clear-cell" size={14} /> {lang === 'vi' ? 'Xóa nội dung (Clear Contents)' : 'Clear Contents'}</span><span style={{ color: '#888' }}>Del</span>
            </button>
            <button className="cusc-context-item" onClick={() => { updateSelectionCells({ bold: false, italic: false, underline: false, bg: undefined, color: undefined, border: false, borders: {}, numberFormat: 'general' }); setContextMenu(null); }}>
              <span style={{ display: 'inline-flex', alignItems: 'center', gap: 7 }}><FluentIcon name="eraser" size={14} /> {lang === 'vi' ? 'Xóa định dạng (Clear Formats)' : 'Clear Formats'}</span>
            </button>
            <div className="cusc-context-sep" />
            {contextMenu.target === 'col' && contextMenu.colIdx !== undefined && (
              <>
                <button className="cusc-context-item" onClick={() => {
                  const ci = contextMenu.colIdx!;
                  commitSheets((prev) => prev.map((s, idx) => {
                    if (idx !== activeSheetIdx) return s;
                    const nextCells: Record<string, SheetCell> = {};
                    Object.entries(s.cells).forEach(([k, v]) => {
                      const refP = parseRef(k);
                      if (!refP) return;
                      if (refP.col >= ci && refP.col + 1 < COLS.length) nextCells[cellKey(COLS[refP.col + 1], refP.row)] = v;
                      else if (refP.col < ci) nextCells[k] = v;
                    });
                    return { ...s, cells: nextCells };
                  }));
                  setContextMenu(null);
                }}>
                  <span style={{ display: 'inline-flex', alignItems: 'center', gap: 7 }}><FluentIcon name="col-add" size={14} /> {lang === 'vi' ? 'Chèn cột (Insert Column)' : 'Insert Column'}</span>
                </button>
                <button className="cusc-context-item" onClick={() => {
                  const ci = contextMenu.colIdx!;
                  commitSheets((prev) => prev.map((s, idx) => {
                    if (idx !== activeSheetIdx) return s;
                    const nextCells: Record<string, SheetCell> = {};
                    Object.entries(s.cells).forEach(([k, v]) => {
                      const refP = parseRef(k);
                      if (!refP || refP.col === ci) return;
                      if (refP.col > ci) nextCells[cellKey(COLS[refP.col - 1], refP.row)] = v;
                      else nextCells[k] = v;
                    });
                    return { ...s, cells: nextCells };
                  }));
                  setContextMenu(null);
                }}>
                  <span style={{ display: 'inline-flex', alignItems: 'center', gap: 7 }}><FluentIcon name="col-del" size={14} /> {lang === 'vi' ? 'Xóa cột (Delete Column)' : 'Delete Column'}</span>
                </button>
                <button className="cusc-context-item" onClick={() => {
                  const ci = contextMenu.colIdx!;
                  const curW = colWidths[ci] ?? 96;
                  const val = window.prompt(lang === 'vi' ? 'Nhập độ rộng cột (px):' : 'Column Width (px):', String(curW));
                  if (val !== null && !Number.isNaN(Number(val))) {
                    const nextW = Math.max(36, Math.min(600, Math.round(Number(val))));
                    const targetCols = selectionBounds.minC < selectionBounds.maxC && ci >= selectionBounds.minC && ci <= selectionBounds.maxC
                      ? Array.from({ length: selectionBounds.maxC - selectionBounds.minC + 1 }, (_, i) => selectionBounds.minC + i)
                      : [ci];
                    setColWidths((prev) => {
                      const copy = { ...prev };
                      targetCols.forEach((c) => { copy[c] = nextW; });
                      return copy;
                    });
                  }
                  setContextMenu(null);
                }}>
                  <span style={{ display: 'inline-flex', alignItems: 'center', gap: 7 }}><FluentIcon name="resize-col" size={14} /> {lang === 'vi' ? 'Độ rộng cột (Column Width)...' : 'Column Width...'}</span>
                </button>
                <button className="cusc-context-item" onClick={() => { autoFitColumn(contextMenu.colIdx!); setContextMenu(null); }}>
                  <span style={{ display: 'inline-flex', alignItems: 'center', gap: 7 }}><FluentIcon name="autofit" size={14} /> {lang === 'vi' ? 'Tự động vừa nội dung (AutoFit)' : 'AutoFit Column Width'}</span>
                </button>
              </>
            )}
            {contextMenu.target === 'row' && contextMenu.rowNum !== undefined && (
              <>
                <button className="cusc-context-item" onClick={() => {
                  const rn = contextMenu.rowNum!;
                  commitSheets((prev) => prev.map((s, idx) => {
                    if (idx !== activeSheetIdx) return s;
                    const nextCells: Record<string, SheetCell> = {};
                    Object.entries(s.cells).forEach(([k, v]) => {
                      const refP = parseRef(k);
                      if (!refP) return;
                      if (refP.row >= rn) nextCells[cellKey(COLS[refP.col], refP.row + 1)] = v;
                      else nextCells[k] = v;
                    });
                    return { ...s, cells: nextCells };
                  }));
                  setContextMenu(null);
                }}>
                  <span style={{ display: 'inline-flex', alignItems: 'center', gap: 7 }}><FluentIcon name="row-add" size={14} /> {lang === 'vi' ? 'Chèn dòng (Insert Row)' : 'Insert Row'}</span>
                </button>
                <button className="cusc-context-item" onClick={() => {
                  const rn = contextMenu.rowNum!;
                  commitSheets((prev) => prev.map((s, idx) => {
                    if (idx !== activeSheetIdx) return s;
                    const nextCells: Record<string, SheetCell> = {};
                    Object.entries(s.cells).forEach(([k, v]) => {
                      const refP = parseRef(k);
                      if (!refP || refP.row === rn) return;
                      if (refP.row > rn) nextCells[cellKey(COLS[refP.col], refP.row - 1)] = v;
                      else nextCells[k] = v;
                    });
                    return { ...s, cells: nextCells };
                  }));
                  setContextMenu(null);
                }}>
                  <span style={{ display: 'inline-flex', alignItems: 'center', gap: 7 }}><FluentIcon name="row-del" size={14} /> {lang === 'vi' ? 'Xóa dòng (Delete Row)' : 'Delete Row'}</span>
                </button>
                <button className="cusc-context-item" onClick={() => {
                  const rn = contextMenu.rowNum!;
                  const curH = rowHeights[rn] ?? 24;
                  const val = window.prompt(lang === 'vi' ? 'Nhập chiều cao dòng (px):' : 'Row Height (px):', String(curH));
                  if (val !== null && !Number.isNaN(Number(val))) {
                    const nextH = Math.max(18, Math.min(300, Math.round(Number(val))));
                    const targetRows = selectionBounds.minR < selectionBounds.maxR && rn >= selectionBounds.minR && rn <= selectionBounds.maxR
                      ? Array.from({ length: selectionBounds.maxR - selectionBounds.minR + 1 }, (_, i) => selectionBounds.minR + i)
                      : [rn];
                    setRowHeights((prev) => {
                      const copy = { ...prev };
                      targetRows.forEach((r) => { copy[r] = nextH; });
                      return copy;
                    });
                  }
                  setContextMenu(null);
                }}>
                  <span style={{ display: 'inline-flex', alignItems: 'center', gap: 7 }}><FluentIcon name="resize-row" size={14} /> {lang === 'vi' ? 'Chiều cao dòng (Row Height)...' : 'Row Height...'}</span>
                </button>
                <button className="cusc-context-item" onClick={() => { autoFitRow(contextMenu.rowNum!); setContextMenu(null); }}>
                  <span style={{ display: 'inline-flex', alignItems: 'center', gap: 7 }}><FluentIcon name="autofit" size={14} /> {lang === 'vi' ? 'Tự động vừa nội dung (AutoFit)' : 'AutoFit Row Height'}</span>
                </button>
              </>
            )}
            {contextMenu.target === 'cell' && (
              <>
                <button className="cusc-context-item" onClick={() => { const p = parseRef(selectedCell); if (p) { commitSheets((prev) => prev.map((s, idx) => { if (idx !== activeSheetIdx) return s; const nextCells: Record<string, SheetCell> = {}; Object.entries(s.cells).forEach(([k, v]) => { const refP = parseRef(k); if (!refP) return; if (refP.row >= p.row) nextCells[cellKey(COLS[refP.col], refP.row + 1)] = v; else nextCells[k] = v; }); return { ...s, cells: nextCells }; })); } setContextMenu(null); }}>
                  <span style={{ display: 'inline-flex', alignItems: 'center', gap: 7 }}><FluentIcon name="row-add" size={14} /> {lang === 'vi' ? 'Chèn dòng (Insert Row)' : 'Insert Row'}</span>
                </button>
                <button className="cusc-context-item" onClick={() => { const p = parseRef(selectedCell); if (p) { commitSheets((prev) => prev.map((s, idx) => { if (idx !== activeSheetIdx) return s; const nextCells: Record<string, SheetCell> = {}; Object.entries(s.cells).forEach(([k, v]) => { const refP = parseRef(k); if (!refP || refP.row === p.row) return; if (refP.row > p.row) nextCells[cellKey(COLS[refP.col], refP.row - 1)] = v; else nextCells[k] = v; }); return { ...s, cells: nextCells }; })); } setContextMenu(null); }}>
                  <span style={{ display: 'inline-flex', alignItems: 'center', gap: 7 }}><FluentIcon name="row-del" size={14} /> {lang === 'vi' ? 'Xóa dòng (Delete Row)' : 'Delete Row'}</span>
                </button>
                <button className="cusc-context-item" onClick={() => { const note = window.prompt(lang === 'vi' ? 'Ghi chú cho ô này:' : 'Cell Note:', currentCell.note || ''); if (note !== null) updateSingleCell(selectedCell, { note }); setContextMenu(null); }}>
                  <span style={{ display: 'inline-flex', alignItems: 'center', gap: 7 }}><FluentIcon name="comment" size={14} /> {lang === 'vi' ? 'Thêm / Sửa ghi chú (Cell Note)' : 'Insert / Edit Note'}</span>
                </button>
              </>
            )}
          </div>
        )}

        {activeFilterCol && (() => {
          const { colIdx, x, y } = activeFilterCol;
          const colChar = COLS[colIdx];
          const uniqueValsMap = new Map<string, number>();
          const uniqueColors = new Set<string>();
          for (const r of ROWS) {
            if (r === 1) continue;
            const c = activeSheet.cells[cellKey(colChar, r)];
            if (!c && !ROWS.some((rr) => rr === r && COLS.some((cc) => activeSheet.cells[cellKey(cc, rr)]?.raw))) continue;
            const v = c ? formatCellValue(evalFormula(c.raw, activeSheet.cells), c.numberFormat) : '';
            if (v !== '' || c?.bg) {
              uniqueValsMap.set(v, (uniqueValsMap.get(v) || 0) + 1);
              uniqueColors.add(c?.bg || 'none');
            }
          }
          const allVals = Array.from(uniqueValsMap.keys());
          const visibleVals = allVals.filter((v) => v.toLowerCase().includes(filterSearch.toLowerCase()));
          const curSelected = filterDraftVals ?? allVals;

          return (
            <div ref={filterPopRef} className="cusc-filter-popover" style={{ left: x, top: y }} onMouseDown={(e) => e.stopPropagation()}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', fontWeight: 700 }}>
                <span>{lang === 'vi' ? `Lọc cột ${colChar}` : `Filter Column ${colChar}`}</span>
                <button className="cusc-btn compact" onClick={() => setActiveFilterCol(null)}>✕</button>
              </div>
              <div style={{ display: 'flex', gap: 6 }}>
                <button className="cusc-btn compact" style={{ flex: 1 }} onClick={() => { sortColumn(true, colIdx); setActiveFilterCol(null); }}>A → Z</button>
                <button className="cusc-btn compact" style={{ flex: 1 }} onClick={() => { sortColumn(false, colIdx); setActiveFilterCol(null); }}>Z → A</button>
              </div>
              {uniqueColors.size > 0 && (
                <div>
                  <div style={{ fontWeight: 600, marginBottom: 4 }}>{lang === 'vi' ? 'Lọc theo màu (Color):' : 'Filter by Color:'}</div>
                  <div style={{ display: 'flex', flexWrap: 'wrap', gap: 4 }}>
                    <button
                      className={`cusc-btn compact ${filterDraftColor === undefined ? 'active-fmt' : ''}`}
                      onClick={() => setFilterDraftColor(undefined)}
                    >
                      All
                    </button>
                    {Array.from(uniqueColors).map((clr) => (
                      <button
                        key={clr}
                        className={`cusc-btn compact ${filterDraftColor === clr ? 'active-fmt' : ''}`}
                        onClick={() => setFilterDraftColor(clr)}
                        title={clr === 'none' ? 'No Fill' : clr}
                        style={{ display: 'inline-flex', alignItems: 'center', gap: 4 }}
                      >
                        <span style={{ width: 12, height: 12, borderRadius: 2, border: '1px solid #999', background: clr === 'none' ? '#fff' : clr }} />
                        {clr === 'none' ? 'No Fill' : ''}
                      </button>
                    ))}
                  </div>
                </div>
              )}
              <div>
                <div style={{ fontWeight: 600, marginBottom: 4 }}>{lang === 'vi' ? 'Lọc theo điều kiện:' : 'Filter by Condition:'}</div>
                <select className="cusc-select" style={{ width: '100%', marginBottom: 4 }} value={filterDraftOp} onChange={(e) => setFilterDraftOp(e.target.value as typeof filterDraftOp)}>
                  <option value="none">{lang === 'vi' ? '-- Không dùng điều kiện --' : '-- None --'}</option>
                  <option value="contains">{lang === 'vi' ? 'Chứa (Contains)' : 'Contains'}</option>
                  <option value="eq">{lang === 'vi' ? 'Bằng (=)' : 'Equals'}</option>
                  <option value="neq">{lang === 'vi' ? 'Khác (≠)' : 'Not Equals'}</option>
                  <option value="gt">{lang === 'vi' ? 'Lớn hơn (>)' : 'Greater Than (>)'}</option>
                  <option value="lt">{lang === 'vi' ? 'Nhỏ hơn (<)' : 'Less Than (<)'}</option>
                  <option value="between">{lang === 'vi' ? 'Trong khoảng (Between)' : 'Between'}</option>
                  <option value="empty">{lang === 'vi' ? 'Ô trống (Empty)' : 'Is Empty'}</option>
                  <option value="notEmpty">{lang === 'vi' ? 'Không trống' : 'Is Not Empty'}</option>
                </select>
                {filterDraftOp !== 'none' && filterDraftOp !== 'empty' && filterDraftOp !== 'notEmpty' && (
                  <div style={{ display: 'flex', gap: 4 }}>
                    <input className="cusc-formula-input" style={{ flex: 1 }} placeholder={lang === 'vi' ? 'Giá trị...' : 'Value...'} value={filterDraftV1} onChange={(e) => setFilterDraftV1(e.target.value)} />
                    {filterDraftOp === 'between' && (
                      <input className="cusc-formula-input" style={{ flex: 1 }} placeholder={lang === 'vi' ? 'Đến...' : 'And...'} value={filterDraftV2} onChange={(e) => setFilterDraftV2(e.target.value)} />
                    )}
                  </div>
                )}
              </div>
              <div>
                <input
                  className="cusc-formula-input"
                  style={{ width: '100%', marginBottom: 4 }}
                  placeholder={lang === 'vi' ? 'Tìm giá trị...' : 'Search values...'}
                  value={filterSearch}
                  onChange={(e) => setFilterSearch(e.target.value)}
                />
                <div style={{ maxHeight: 130, overflowY: 'auto', border: '1px solid #e5e7eb', borderRadius: 4, padding: 4 }}>
                  <label style={{ display: 'flex', alignItems: 'center', gap: 6, padding: '2px 4px', fontWeight: 600 }}>
                    <input
                      type="checkbox"
                      checked={curSelected.length === allVals.length}
                      onChange={(e) => setFilterDraftVals(e.target.checked ? undefined : [])}
                    />
                    (Select All)
                  </label>
                  {visibleVals.map((v) => (
                    <label key={v} style={{ display: 'flex', alignItems: 'center', gap: 6, padding: '2px 4px' }}>
                      <input
                        type="checkbox"
                        checked={curSelected.includes(v)}
                        onChange={(e) => {
                          const next = e.target.checked ? [...curSelected, v] : curSelected.filter((x) => x !== v);
                          setFilterDraftVals(next.length === allVals.length ? undefined : next);
                        }}
                      />
                      <span style={{ overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{v || '(Blanks)'}</span>
                    </label>
                  ))}
                </div>
              </div>
              <div style={{ display: 'flex', gap: 6, justifyContent: 'flex-end' }}>
                <button
                  className="cusc-btn compact"
                  onClick={() => {
                    setColumnFilters((prev) => {
                      const next = { ...prev };
                      delete next[colIdx];
                      return next;
                    });
                    setActiveFilterCol(null);
                  }}
                >
                  {lang === 'vi' ? 'Xóa lọc' : 'Clear'}
                </button>
                <button
                  className="cusc-btn compact primary"
                  onClick={() => {
                    setColumnFilters((prev) => {
                      const next = { ...prev };
                      if (filterDraftVals === undefined && filterDraftColor === undefined && filterDraftOp === 'none') {
                        delete next[colIdx];
                      } else {
                        next[colIdx] = {
                          selectedValues: filterDraftVals,
                          color: filterDraftColor,
                          condOp: filterDraftOp,
                          condVal1: filterDraftV1,
                          condVal2: filterDraftV2,
                        };
                      }
                      return next;
                    });
                    setActiveFilterCol(null);
                  }}
                >
                  OK
                </button>
              </div>
            </div>
          );
        })()}

        {showSortModal && (
          <div className="cusc-modal-backdrop" onClick={() => setShowSortModal(false)}>
            <div className="cusc-dialog" onClick={(e) => e.stopPropagation()}>
              <div className="cusc-dialog-hdr excel">
                <span>{lang === 'vi' ? 'Sắp xếp nâng cao (Custom Sort)' : 'Custom Sort'}</span>
                <button className="cusc-dialog-close" onClick={() => setShowSortModal(false)}>✕</button>
              </div>
              <div className="cusc-dialog-body">
                <div className="cusc-dialog-section">
                  <div className="cusc-dialog-section-title">{lang === 'vi' ? 'Cột & Tiêu chí sắp xếp' : 'Column & Sort Criteria'}</div>
                  <label style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                    <span>{lang === 'vi' ? 'Cột sắp xếp:' : 'Sort by Column:'}</span>
                    <select className="cusc-select" style={{ minWidth: 190 }} value={sortColIdx} onChange={(e) => setSortColIdx(Number(e.target.value))}>
                      {COLS.map((c, idx) => {
                        const hdr = activeSheet.cells[cellKey(c, 1)]?.raw;
                        return <option key={c} value={idx}>{hdr ? `${c} (${hdr})` : `Column ${c}`}</option>;
                      })}
                    </select>
                  </label>
                  <label style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                    <span>{lang === 'vi' ? 'Sắp xếp theo:' : 'Sort On:'}</span>
                    <select className="cusc-select" style={{ minWidth: 190 }} value={sortOn} onChange={(e) => setSortOn(e.target.value as typeof sortOn)}>
                      <option value="value">{lang === 'vi' ? 'Giá trị ô (Values)' : 'Cell Values'}</option>
                      <option value="cellColor">{lang === 'vi' ? 'Màu nền ô (Cell Color)' : 'Cell Color'}</option>
                      <option value="fontColor">{lang === 'vi' ? 'Màu chữ (Font Color)' : 'Font Color'}</option>
                      <option value="condition">{lang === 'vi' ? 'Điều kiện (Condition)' : 'Condition'}</option>
                    </select>
                  </label>
                </div>
                {(sortOn === 'cellColor' || sortOn === 'fontColor' || sortOn === 'condition') && (
                  <div className="cusc-dialog-section">
                    <div className="cusc-dialog-section-title">{lang === 'vi' ? 'Tham số lọc ưu tiên' : 'Target Criteria'}</div>
                    {(sortOn === 'cellColor' || sortOn === 'fontColor') && (
                      <label style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                        <span>{lang === 'vi' ? 'Chọn màu ưu tiên:' : 'Target Color:'}</span>
                        <input type="color" value={sortTargetColor} onChange={(e) => setSortTargetColor(e.target.value)} />
                      </label>
                    )}
                    {sortOn === 'condition' && (
                      <div style={{ display: 'flex', gap: 6 }}>
                        <select className="cusc-select" value={sortCondOp} onChange={(e) => setSortCondOp(e.target.value as typeof sortCondOp)}>
                          <option value="contains">Contains</option>
                          <option value="eq">Equals</option>
                          <option value="gt">Greater Than</option>
                          <option value="lt">Less Than</option>
                        </select>
                        <input className="cusc-formula-input" style={{ flex: 1 }} value={sortCondVal} onChange={(e) => setSortCondVal(e.target.value)} placeholder="Value..." />
                      </div>
                    )}
                  </div>
                )}
                <div className="cusc-dialog-section">
                  <div className="cusc-dialog-section-title">{lang === 'vi' ? 'Thứ tự & Tùy chọn' : 'Order & Options'}</div>
                  <label style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                    <span>{lang === 'vi' ? 'Thứ tự:' : 'Order:'}</span>
                    <select className="cusc-select" style={{ minWidth: 190 }} value={sortOrder} onChange={(e) => setSortOrder(e.target.value as 'asc' | 'desc')}>
                      <option value="asc">{sortOn === 'value' ? 'A → Z / Nhỏ → Lớn' : 'On Top (Lên đầu)'}</option>
                      <option value="desc">{sortOn === 'value' ? 'Z → A / Lớn → Nhỏ' : 'On Bottom (Xuống cuối)'}</option>
                    </select>
                  </label>
                  <label style={{ display: 'flex', alignItems: 'center', gap: 6 }}>
                    <input type="checkbox" checked={sortHasHeader} onChange={(e) => setSortHasHeader(e.target.checked)} />
                    {lang === 'vi' ? 'Dữ liệu có dòng tiêu đề (Dòng 1)' : 'My data has headers (Row 1)'}
                  </label>
                </div>
              </div>
              <div className="cusc-dialog-ftr">
                <button className="cusc-btn" onClick={() => setShowSortModal(false)}>Cancel</button>
                <button className="cusc-btn primary" style={{ background: '#107c41', color: '#fff' }} onClick={applyCustomSort}>OK</button>
              </div>
            </div>
          </div>
        )}

        {showPrintPreview && (() => {
          const allPages = buildPrintPagesData();
          const curIdx = Math.min(previewPageIdx, Math.max(0, allPages.length - 1));
          const pg = allPages[curIdx];
          const paperAspect =
            paperSize === 'A3' ? (excelOrientation === 'landscape' ? '420/297' : '297/420')
              : paperSize === 'Letter' ? (excelOrientation === 'landscape' ? '11/8.5' : '8.5/11')
              : paperSize === 'Legal' ? (excelOrientation === 'landscape' ? '14/8.5' : '8.5/14')
              : excelOrientation === 'landscape' ? '297/210' : '210/297';

          return (
            <div className="cusc-modal-backdrop" onClick={() => setShowPrintPreview(false)}>
              <div
                className="cusc-modal"
                style={{ width: '92vw', maxWidth: 1080, height: '88vh', display: 'flex', flexDirection: 'column', padding: 0, overflow: 'hidden' }}
                onClick={(e) => e.stopPropagation()}
              >
                <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', padding: '10px 16px', background: '#107c41', color: '#fff' }}>
                  <strong>{lang === 'vi' ? 'Xem trước khi in & Thiết lập trang (Print Preview)' : 'Print Preview & Page Setup'}</strong>
                  <button className="cusc-btn compact" style={{ background: '#fff', color: '#111' }} onClick={() => setShowPrintPreview(false)}>✕</button>
                </div>
                <div style={{ flex: 1, display: 'flex', overflow: 'hidden' }}>
                  {/* Left Settings Panel */}
                  <div style={{ width: 320, borderRight: '1px solid #e0e0e0', padding: 14, overflowY: 'auto', display: 'flex', flexDirection: 'column', gap: 10, fontSize: 12.5 }}>
                    <div>
                      <div style={{ fontWeight: 600, marginBottom: 4 }}>{lang === 'vi' ? 'Máy in (Printer)' : 'Printer'}</div>
                      <select className="cusc-select" style={{ width: '100%' }} value={selectedPrinter} onChange={(e) => setSelectedPrinter(e.target.value)}>
                        {printers.length === 0 && <option value="">{lang === 'vi' ? 'Hộp thoại in Windows...' : 'System Print Dialog...'}</option>}
                        {printers.map((p) => (
                          <option key={p} value={p}>{p}</option>
                        ))}
                        {printers.length > 0 && <option value="">{lang === 'vi' ? '-- Chọn qua hộp thoại Windows --' : '-- System Print Dialog --'}</option>}
                      </select>
                    </div>

                    <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 8 }}>
                      <div>
                        <div style={{ fontWeight: 600, marginBottom: 3 }}>{lang === 'vi' ? 'Vùng in' : 'Print Area'}</div>
                        <select className="cusc-select" style={{ width: '100%' }} value={printScope} onChange={(e) => setPrintScope(e.target.value as typeof printScope)}>
                          <option value="active">{lang === 'vi' ? 'Sheet hiện tại' : 'Active Sheet'}</option>
                          <option value="selection">{lang === 'vi' ? 'Vùng đang chọn' : 'Selection'}</option>
                          <option value="printArea" disabled={!printArea}>{lang === 'vi' ? `Print Area (${printArea || '-'})` : `Print Area (${printArea || '-'})`}</option>
                          <option value="workbook">{lang === 'vi' ? 'Toàn bộ Workbook' : 'Entire Workbook'}</option>
                        </select>
                      </div>
                      <div>
                        <div style={{ fontWeight: 600, marginBottom: 3 }}>{lang === 'vi' ? 'Trang in' : 'Pages'}</div>
                        <select className="cusc-select" style={{ width: '100%' }} value={printPageMode} onChange={(e) => setPrintPageMode(e.target.value as 'all' | 'range')}>
                          <option value="all">{lang === 'vi' ? `Tất cả (1-${allPages.length})` : `All (1-${allPages.length})`}</option>
                          <option value="range">{lang === 'vi' ? 'Tùy chỉnh từ-đến' : 'Custom Range'}</option>
                        </select>
                      </div>
                    </div>

                    {printPageMode === 'range' && (
                      <div style={{ display: 'flex', alignItems: 'center', gap: 6 }}>
                        <span>{lang === 'vi' ? 'Từ:' : 'From:'}</span>
                        <input type="number" min={1} max={allPages.length} value={printPageFrom} onChange={(e) => setPrintPageFrom(Math.max(1, Number(e.target.value)))} style={{ width: 56, padding: '3px 6px' }} />
                        <span>{lang === 'vi' ? 'Đến:' : 'To:'}</span>
                        <input type="number" min={1} max={allPages.length} value={printPageTo} onChange={(e) => setPrintPageTo(Math.max(1, Number(e.target.value)))} style={{ width: 56, padding: '3px 6px' }} />
                      </div>
                    )}

                    <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 8 }}>
                      <div>
                        <div style={{ fontWeight: 600, marginBottom: 3 }}>{lang === 'vi' ? 'Hướng giấy' : 'Orientation'}</div>
                        <select className="cusc-select" style={{ width: '100%' }} value={excelOrientation} onChange={(e) => setExcelOrientation(e.target.value as 'portrait' | 'landscape')}>
                          <option value="portrait">{lang === 'vi' ? 'Dọc (Portrait)' : 'Portrait'}</option>
                          <option value="landscape">{lang === 'vi' ? 'Ngang (Landscape)' : 'Landscape'}</option>
                        </select>
                      </div>
                      <div>
                        <div style={{ fontWeight: 600, marginBottom: 3 }}>{lang === 'vi' ? 'Khổ giấy' : 'Paper Size'}</div>
                        <select className="cusc-select" style={{ width: '100%' }} value={paperSize} onChange={(e) => setPaperSize(e.target.value as typeof paperSize)}>
                          <option value="A4">A4</option>
                          <option value="A3">A3</option>
                          <option value="Letter">Letter</option>
                          <option value="Legal">Legal</option>
                        </select>
                      </div>
                    </div>

                    <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 8 }}>
                      <div>
                        <div style={{ fontWeight: 600, marginBottom: 3 }}>{lang === 'vi' ? 'Lề giấy (Margins)' : 'Margins'}</div>
                        <select
                          className="cusc-select"
                          style={{ width: '100%' }}
                          value={marginPreset}
                          onChange={(e) => {
                            const v = e.target.value as typeof marginPreset;
                            setMarginPreset(v);
                            if (v === 'normal') setMarginsMm({ top: 15, bottom: 15, left: 12, right: 12 });
                            else if (v === 'wide') setMarginsMm({ top: 25, bottom: 25, left: 25, right: 25 });
                            else if (v === 'narrow') setMarginsMm({ top: 8, bottom: 8, left: 8, right: 8 });
                          }}
                        >
                          <option value="normal">{lang === 'vi' ? 'Bình thường' : 'Normal'}</option>
                          <option value="wide">{lang === 'vi' ? 'Rộng (Wide)' : 'Wide'}</option>
                          <option value="narrow">{lang === 'vi' ? 'Hẹp (Narrow)' : 'Narrow'}</option>
                          <option value="custom">{lang === 'vi' ? 'Tùy chỉnh (mm)' : 'Custom (mm)'}</option>
                        </select>
                      </div>
                      <div>
                        <div style={{ fontWeight: 600, marginBottom: 3 }}>{lang === 'vi' ? 'Tỷ lệ (Scale %)' : 'Scale (%)'}</div>
                        <input type="number" min={50} max={150} step={5} value={printScale} onChange={(e) => setPrintScale(Math.max(50, Math.min(150, Number(e.target.value) || 100)))} style={{ width: '100%', padding: '4px 6px' }} />
                      </div>
                    </div>

                    {marginPreset === 'custom' && (
                      <div style={{ display: 'grid', gridTemplateColumns: 'repeat(4, 1fr)', gap: 4 }}>
                        <label>T:<input type="number" value={marginsMm.top} onChange={(e) => setMarginsMm((m) => ({ ...m, top: Number(e.target.value) }))} style={{ width: '100%' }} /></label>
                        <label>B:<input type="number" value={marginsMm.bottom} onChange={(e) => setMarginsMm((m) => ({ ...m, bottom: Number(e.target.value) }))} style={{ width: '100%' }} /></label>
                        <label>L:<input type="number" value={marginsMm.left} onChange={(e) => setMarginsMm((m) => ({ ...m, left: Number(e.target.value) }))} style={{ width: '100%' }} /></label>
                        <label>R:<input type="number" value={marginsMm.right} onChange={(e) => setMarginsMm((m) => ({ ...m, right: Number(e.target.value) }))} style={{ width: '100%' }} /></label>
                      </div>
                    )}

                    <div>
                      <div style={{ fontWeight: 600, marginBottom: 3 }}>Header (&amp;A, &amp;F, &amp;D)</div>
                      <input type="text" value={printHeaderText} onChange={(e) => setPrintHeaderText(e.target.value)} style={{ width: '100%', padding: '4px 6px' }} />
                    </div>
                    <div>
                      <div style={{ fontWeight: 600, marginBottom: 3 }}>Footer (&amp;P = Page, &amp;N = Total)</div>
                      <input type="text" value={printFooterText} onChange={(e) => setPrintFooterText(e.target.value)} style={{ width: '100%', padding: '4px 6px' }} />
                    </div>

                    <div style={{ display: 'flex', gap: 12 }}>
                      <label style={{ display: 'flex', alignItems: 'center', gap: 4 }}>
                        <input type="checkbox" checked={printGridlines} onChange={(e) => setPrintGridlines(e.target.checked)} />
                        Gridlines
                      </label>
                      <label style={{ display: 'flex', alignItems: 'center', gap: 4 }}>
                        <input type="checkbox" checked={printHeadings} onChange={(e) => setPrintHeadings(e.target.checked)} />
                        Headings
                      </label>
                    </div>

                    <div style={{ marginTop: 'auto', display: 'flex', gap: 8, paddingTop: 10 }}>
                      <button
                        className="cusc-btn primary"
                        style={{ flex: 1, justifyContent: 'center', background: '#107c41', color: '#fff' }}
                        onClick={() => {
                          setShowPrintPreview(false);
                          void executePrintOrPdf('print', !selectedPrinter);
                        }}
                      >
                        🖨 {lang === 'vi' ? 'In ngay' : 'Print'}
                      </button>
                      <button
                        className="cusc-btn"
                        onClick={() => {
                          setShowPrintPreview(false);
                          void executePrintOrPdf('pdf');
                        }}
                      >
                        PDF
                      </button>
                    </div>
                  </div>

                  {/* Right Live Preview Canvas */}
                  <div style={{ flex: 1, background: '#e5e7eb', display: 'flex', flexDirection: 'column', alignItems: 'center', padding: 18, overflow: 'auto' }}>
                    <div style={{ display: 'flex', alignItems: 'center', gap: 10, marginBottom: 12 }}>
                      <button className="cusc-btn compact" disabled={curIdx <= 0} onClick={() => setPreviewPageIdx((i) => Math.max(0, i - 1))}>◀</button>
                      <span style={{ fontSize: 12.5, fontWeight: 600 }}>
                        {lang === 'vi' ? `Trang ${curIdx + 1} / ${allPages.length}` : `Page ${curIdx + 1} of ${allPages.length}`} ({paperSize} · {excelOrientation})
                      </span>
                      <button className="cusc-btn compact" disabled={curIdx >= allPages.length - 1} onClick={() => setPreviewPageIdx((i) => Math.min(allPages.length - 1, i + 1))}>▶</button>
                    </div>
                    {pg && (
                      <div
                        style={{
                          width: excelOrientation === 'landscape' ? 680 : 480,
                          aspectRatio: paperAspect,
                          background: '#ffffff',
                          boxShadow: '0 4px 18px rgba(0,0,0,0.18)',
                          padding: `${marginsMm.top * 1.4}px ${marginsMm.right * 1.4}px ${marginsMm.bottom * 1.4}px ${marginsMm.left * 1.4}px`,
                          display: 'flex',
                          flexDirection: 'column',
                          justifyContent: 'space-between',
                          overflow: 'hidden',
                        }}
                      >
                        <div>
                          {printHeaderText && (
                            <div style={{ fontSize: 10, color: '#666', textAlign: 'center', marginBottom: 6 }}>
                              {resolveHeaderFooter(printHeaderText, curIdx + 1, allPages.length, pg.sheetName)}
                            </div>
                          )}
                          <table style={{ borderCollapse: 'collapse', width: '100%', fontSize: Math.max(8, (11 * printScale) / 100) }}>
                            {printHeadings && (
                              <thead>
                                <tr>
                                  <th style={{ border: '1px solid #ccc', background: '#f5f5f5', padding: 2 }}></th>
                                  {pg.cols.map((c) => (
                                    <th key={c} style={{ border: '1px solid #ccc', background: '#f5f5f5', padding: 2 }}>{COLS[c]}</th>
                                  ))}
                                </tr>
                              </thead>
                            )}
                            <tbody>
                              {pg.rows.map((r) => (
                                <tr key={r}>
                                  {printHeadings && <th style={{ border: '1px solid #ccc', background: '#f5f5f5', padding: 2 }}>{r}</th>}
                                  {pg.cols.map((c) => {
                                    const k = cellKey(COLS[c], r);
                                    const cell = pg.sheet.cells[k];
                                    const val = cell ? formatCellValue(evalFormula(cell.raw, pg.sheet.cells), cell.numberFormat) : '';
                                    const isNum = val !== '' && !val.startsWith('#') && !Number.isNaN(toNumber(val));
                                    return (
                                      <td
                                        key={k}
                                        style={{
                                          border: printGridlines || cell?.border ? '1px solid #d4d4d4' : '1px solid transparent',
                                          fontWeight: cell?.bold ? 700 : 400,
                                          fontStyle: cell?.italic ? 'italic' : 'normal',
                                          textAlign: cell?.align || (isNum ? 'right' : 'left'),
                                          background: cell?.bg || '#fff',
                                          color: cell?.color || '#111',
                                          padding: '2px 4px',
                                        }}
                                      >
                                        {val}
                                      </td>
                                    );
                                  })}
                                </tr>
                              ))}
                            </tbody>
                          </table>
                        </div>
                        {printFooterText && (
                          <div style={{ fontSize: 10, color: '#666', textAlign: 'center', marginTop: 6 }}>
                            {resolveHeaderFooter(printFooterText, curIdx + 1, allPages.length, pg.sheetName)}
                          </div>
                        )}
                      </div>
                    )}
                  </div>
                </div>
              </div>
            </div>
          );
        })()}

        {showFxModal && (
          <div className="cusc-modal-backdrop" onClick={() => setShowFxModal(false)}>
            <div className="cusc-dialog" onClick={(e) => e.stopPropagation()}>
              <div className="cusc-dialog-hdr excel">
                <span>{lang === 'vi' ? 'Chèn hàm Excel (Insert Function - fx)' : 'Insert Function (fx)'}</span>
                <button className="cusc-dialog-close" onClick={() => setShowFxModal(false)}>✕</button>
              </div>
              <div className="cusc-dialog-body">
                <div className="cusc-dialog-section" style={{ gap: 6 }}>
                  <div className="cusc-dialog-section-title">{lang === 'vi' ? 'Chọn hàm để chèn vào ô đang chọn' : 'Select a function'}</div>
                  {FORMULA_CATALOG.map((fn) => (
                    <button
                      key={fn.name}
                      className="cusc-btn"
                      style={{ justifyContent: 'space-between', border: '1px solid #e2e8f0', padding: '7px 10px', borderRadius: 6 }}
                      onClick={() => {
                        updateSingleCell(selectedCell, { raw: `=${fn.syntax}` });
                        setShowFxModal(false);
                      }}
                    >
                      <span>
                        <strong style={{ color: '#107c41', fontFamily: 'Consolas, monospace' }}>={fn.syntax}</strong>
                        <span style={{ marginLeft: 8, fontSize: 11.5, color: '#64748b' }}>{lang === 'vi' ? fn.descVi : fn.descEn}</span>
                      </span>
                      <span style={{ fontSize: 10.5, color: '#475569', background: '#f1f5f9', padding: '2px 6px', borderRadius: 4 }}>{fn.category}</span>
                    </button>
                  ))}
                </div>
              </div>
              <div className="cusc-dialog-ftr">
                <button className="cusc-btn" onClick={() => setShowFxModal(false)}>{lang === 'vi' ? 'Đóng' : 'Close'}</button>
              </div>
            </div>
          </div>
        )}

        {showFormatCellsModal && cellDialogDraft && (() => {
          const rawEval = currentCell.raw ? evalFormula(currentCell.raw, activeSheet.cells) : '1234.5';
          const numSampleBase = !Number.isNaN(toNumber(rawEval)) && rawEval !== '' ? rawEval : '1234.5';
          const d = cellDialogDraft;
          const updDraft = (patch: Partial<typeof cellDialogDraft>) => setCellDialogDraft((prev) => (prev ? { ...prev, ...patch } : prev));
          return (
          <DraggableDialog
            title={lang === 'vi' ? `Format Cells — ${selectedCell} (Ctrl+1)` : `Format Cells — ${selectedCell} (Ctrl+1)`}
            accent="excel"
            width={680}
            height={440}
            onClose={() => setShowFormatCellsModal(false)}
            footer={
              <>
                <button className="cusc-btn" onClick={() => setShowFormatCellsModal(false)}>
                  {lang === 'vi' ? 'Hủy (Cancel)' : 'Cancel'}
                </button>
                <button className="cusc-btn primary" style={{ background: '#107c41', color: '#fff' }} onClick={applyCellDialogDraft}>
                  OK
                </button>
              </>
            }
          >
              <div className="cusc-dialog-split">
                {/* Left Vertical Tabs */}
                <div className="cusc-dialog-vtabs">
                  {([
                    { id: 'number', label: lang === 'vi' ? 'Định dạng số' : 'Number' },
                    { id: 'alignment', label: lang === 'vi' ? 'Căn lề' : 'Alignment' },
                    { id: 'font', label: lang === 'vi' ? 'Phông chữ' : 'Font' },
                    { id: 'border', label: lang === 'vi' ? 'Đường viền' : 'Border' },
                    { id: 'sort', label: lang === 'vi' ? 'Sắp xếp & Lọc' : 'Sort & Filter' },
                    { id: 'fx', label: lang === 'vi' ? 'Hàm (fx)' : 'Functions (fx)' },
                    { id: 'find', label: lang === 'vi' ? 'Tìm & Thay' : 'Find & Replace' },
                    { id: 'page', label: lang === 'vi' ? 'Thiết lập trang' : 'Page Setup' },
                  ] as const).map((tb) => (
                    <button
                      key={tb.id}
                      className={`cusc-dialog-vtab ${formatCellsTab === tb.id ? 'active' : ''}`}
                      onClick={() => setFormatCellsTab(tb.id)}
                    >
                      {tb.label}
                    </button>
                  ))}
                </div>
                {/* Right Options with Per-Option Live Previews */}
                <div className="cusc-dialog-right">
                  <div className="cusc-dialog-options">
                {formatCellsTab === 'font' && (
                  <>
                    <div className="cusc-dialog-section">
                      <div className="cusc-dialog-section-title">{lang === 'vi' ? 'Kiểu chữ & Cỡ chữ' : 'Font & Size'}</div>
                      <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 10 }}>
                        <label>
                          <div style={{ fontSize: 11.5, color: '#475569', marginBottom: 3 }}>Font Family</div>
                          <select className="cusc-select" style={{ width: '100%' }} value={d.fontFamily} onChange={(e) => updDraft({ fontFamily: e.target.value })}>
                            <option value="Calibri">Calibri</option>
                            <option value="Segoe UI">Segoe UI</option>
                            <option value="Arial">Arial</option>
                            <option value="Times New Roman">Times New Roman</option>
                            <option value="Tahoma">Tahoma</option>
                            <option value="Consolas">Consolas</option>
                          </select>
                        </label>
                        <label>
                          <div style={{ fontSize: 11.5, color: '#475569', marginBottom: 3 }}>Font Size</div>
                          <select className="cusc-select" style={{ width: '100%' }} value={d.fontSize} onChange={(e) => updDraft({ fontSize: Number(e.target.value) })}>
                            {[9, 10, 11, 12, 14, 16, 18, 20, 24, 28].map((sz) => <option key={sz} value={sz}>{sz} pt</option>)}
                          </select>
                        </label>
                      </div>
                      <div style={{ display: 'flex', gap: 8 }}>
                        <button className={`cusc-btn compact ${d.bold ? 'active-fmt' : ''}`} onClick={() => updDraft({ bold: !d.bold })}><strong>B</strong> Bold</button>
                        <button className={`cusc-btn compact ${d.italic ? 'active-fmt' : ''}`} onClick={() => updDraft({ italic: !d.italic })}><em>I</em> Italic</button>
                        <button className={`cusc-btn compact ${d.underline ? 'active-fmt' : ''}`} onClick={() => updDraft({ underline: !d.underline })}><u>U</u> Underline</button>
                      </div>
                    </div>
                    <div className="cusc-dialog-section">
                      <div className="cusc-dialog-section-title">{lang === 'vi' ? 'Màu sắc & Xem trước mẫu chữ' : 'Colors & Font Preview'}</div>
                      <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 10 }}>
                        <label style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between' }}>
                          <span>{lang === 'vi' ? 'Màu chữ:' : 'Font Color:'}</span>
                          <input type="color" value={d.color} onChange={(e) => updDraft({ color: e.target.value })} />
                        </label>
                        <label style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between' }}>
                          <span>{lang === 'vi' ? 'Màu nền ô:' : 'Fill Color:'}</span>
                          <input type="color" value={d.bg} onChange={(e) => updDraft({ bg: e.target.value })} />
                        </label>
                      </div>
                      <div
                        className="cusc-dialog-preview"
                        style={{
                          fontFamily: d.fontFamily,
                          fontSize: d.fontSize,
                          fontWeight: d.bold ? 700 : 400,
                          fontStyle: d.italic ? 'italic' : 'normal',
                          textDecoration: d.underline ? 'underline' : 'none',
                          color: d.color,
                          backgroundColor: d.bg,
                        }}
                      >
                        AaBbCc 123,456 — {d.fontFamily} {d.fontSize}pt
                      </div>
                    </div>
                  </>
                )}
                {formatCellsTab === 'alignment' && (
                  <div className="cusc-dialog-section">
                    <div className="cusc-dialog-section-title">{lang === 'vi' ? 'Căn lề & Ngắt dòng' : 'Alignment & Wrapping'}</div>
                    <div style={{ display: 'flex', gap: 6 }}>
                      {(['left', 'center', 'right'] as const).map((al) => (
                        <button key={al} className={`cusc-btn compact ${d.align === al ? 'active-fmt' : ''}`} onClick={() => updDraft({ align: al })} style={{ flex: 1, justifyContent: 'center', textTransform: 'capitalize', gap: 6 }}>
                          <FluentIcon name={`align-${al}`} size={14} />
                          <span>{al}</span>
                        </button>
                      ))}
                    </div>
                    <label style={{ display: 'flex', alignItems: 'center', gap: 6, marginTop: 4 }}>
                      <input type="checkbox" checked={d.wrap} onChange={(e) => updDraft({ wrap: e.target.checked })} />
                      {lang === 'vi' ? 'Tự động xuống dòng (Wrap Text)' : 'Wrap Text'}
                    </label>
                  </div>
                )}
                {formatCellsTab === 'border' && (
                  <div className="cusc-dialog-section">
                    <div className="cusc-dialog-section-title">{lang === 'vi' ? 'Bật / Tắt đường viền ô (Xem trước bên dưới)' : 'Toggle Cell Borders (Preview)'}</div>
                    <div style={{ display: 'grid', gridTemplateColumns: 'repeat(4, 1fr)', gap: 6 }}>
                      {(['top', 'bottom', 'left', 'right', 'all', 'outside', 'inside', 'none'] as const).map((mode) => {
                        const cb = d.borders;
                        const isBOn =
                          (mode === 'top' && cb.top) ||
                          (mode === 'bottom' && cb.bottom) ||
                          (mode === 'left' && cb.left) ||
                          (mode === 'right' && cb.right) ||
                          (mode === 'all' && cb.top && cb.right && cb.bottom && cb.left) ||
                          (mode === d.borderAction);
                        return (
                        <button
                          key={mode}
                          className={`cusc-btn compact ${isBOn ? 'active-fmt' : ''}`}
                          style={{ justifyContent: 'center', textTransform: 'capitalize', border: '1px solid #e2e8f0' }}
                          onClick={() => {
                            if (mode === 'none') updDraft({ borders: {}, borderAction: 'none' });
                            else if (mode === 'all') updDraft({ borders: isBOn ? {} : { top: true, right: true, bottom: true, left: true }, borderAction: 'all' });
                            else if (mode === 'top') updDraft({ borders: { ...cb, top: !cb.top }, borderAction: undefined });
                            else if (mode === 'bottom') updDraft({ borders: { ...cb, bottom: !cb.bottom }, borderAction: undefined });
                            else if (mode === 'left') updDraft({ borders: { ...cb, left: !cb.left }, borderAction: undefined });
                            else if (mode === 'right') updDraft({ borders: { ...cb, right: !cb.right }, borderAction: undefined });
                            else if (mode === 'outside') updDraft({ borders: { top: true, right: true, bottom: true, left: true }, borderAction: 'outside' });
                            else if (mode === 'inside') updDraft({ borderAction: 'inside' });
                          }}
                        >
                          {mode}
                        </button>
                        );
                      })}
                    </div>
                    <div
                      className="cusc-dialog-preview"
                      style={{
                        marginTop: 6,
                        borderTop: d.borders.top ? '2px solid #1f2937' : '1px dashed #cbd5e1',
                        borderRight: d.borders.right ? '2px solid #1f2937' : '1px dashed #cbd5e1',
                        borderBottom: d.borders.bottom ? '2px solid #1f2937' : '1px dashed #cbd5e1',
                        borderLeft: d.borders.left ? '2px solid #1f2937' : '1px dashed #cbd5e1',
                      }}
                    >
                      {lang === 'vi' ? 'Mẫu viền ô' : 'Border Preview'}
                    </div>
                  </div>
                )}
                {formatCellsTab === 'number' && (
                  <div className="cusc-dialog-section">
                    <div className="cusc-dialog-section-title">{lang === 'vi' ? 'Chọn định dạng (kèm kết quả mẫu)' : 'Number Format Category (Live Sample)'}</div>
                    {[
                      { id: 'general', label: 'General', sample: formatCellValue(numSampleBase, 'general') },
                      { id: 'number', label: 'Number (1,234.00)', sample: formatCellValue(numSampleBase, 'number') },
                      { id: 'currency', label: 'Currency (₫)', sample: formatCellValue(numSampleBase, 'currency') },
                      { id: 'percent', label: 'Percent (%)', sample: formatCellValue(numSampleBase, 'percent') },
                    ].map((nf) => (
                      <button
                        key={nf.id}
                        className={`cusc-btn compact ${d.numberFormat === nf.id ? 'active-fmt' : ''}`}
                        style={{ justifyContent: 'space-between', padding: '7px 10px', border: '1px solid #e2e8f0' }}
                        onClick={() => updDraft({ numberFormat: nf.id as SheetCell['numberFormat'] })}
                      >
                        <span>{nf.label}</span>
                        <span style={{ color: '#64748b', fontFamily: 'Consolas, monospace' }}>{nf.sample}</span>
                      </button>
                    ))}
                  </div>
                )}
                {formatCellsTab === 'sort' && (
                  <>
                    <div className="cusc-dialog-section">
                      <div className="cusc-dialog-section-title">{lang === 'vi' ? 'Sắp xếp nâng cao (Sort)' : 'Custom Sort'}</div>
                      <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 8 }}>
                        <label>
                          <div style={{ fontSize: 11.5, color: '#475569', marginBottom: 3 }}>{lang === 'vi' ? 'Cột:' : 'Column:'}</div>
                          <select className="cusc-select" style={{ width: '100%' }} value={sortColIdx} onChange={(e) => setSortColIdx(Number(e.target.value))}>
                            {COLS.map((c, idx) => {
                              const hdr = activeSheet.cells[cellKey(c, 1)]?.raw;
                              return <option key={c} value={idx}>{hdr ? `${c} (${hdr})` : `Column ${c}`}</option>;
                            })}
                          </select>
                        </label>
                        <label>
                          <div style={{ fontSize: 11.5, color: '#475569', marginBottom: 3 }}>{lang === 'vi' ? 'Theo:' : 'Sort On:'}</div>
                          <select className="cusc-select" style={{ width: '100%' }} value={sortOn} onChange={(e) => setSortOn(e.target.value as typeof sortOn)}>
                            <option value="value">{lang === 'vi' ? 'Giá trị ô (Values)' : 'Cell Values'}</option>
                            <option value="cellColor">{lang === 'vi' ? 'Màu nền ô (Cell Color)' : 'Cell Color'}</option>
                            <option value="fontColor">{lang === 'vi' ? 'Màu chữ (Font Color)' : 'Font Color'}</option>
                            <option value="condition">{lang === 'vi' ? 'Điều kiện (Condition)' : 'Condition'}</option>
                          </select>
                        </label>
                      </div>
                      {(sortOn === 'cellColor' || sortOn === 'fontColor') && (
                        <label style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                          <span>{lang === 'vi' ? 'Màu ưu tiên:' : 'Target Color:'}</span>
                          <input type="color" value={sortTargetColor} onChange={(e) => setSortTargetColor(e.target.value)} />
                        </label>
                      )}
                      {sortOn === 'condition' && (
                        <div style={{ display: 'flex', gap: 6 }}>
                          <select className="cusc-select" value={sortCondOp} onChange={(e) => setSortCondOp(e.target.value as typeof sortCondOp)}>
                            <option value="contains">Contains</option>
                            <option value="eq">Equals</option>
                            <option value="gt">Greater Than</option>
                            <option value="lt">Less Than</option>
                          </select>
                          <input className="cusc-formula-input" style={{ flex: 1 }} value={sortCondVal} onChange={(e) => setSortCondVal(e.target.value)} placeholder="Value..." />
                        </div>
                      )}
                      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                        <label style={{ display: 'flex', alignItems: 'center', gap: 6 }}>
                          <input type="checkbox" checked={sortHasHeader} onChange={(e) => setSortHasHeader(e.target.checked)} />
                          {lang === 'vi' ? 'Có dòng tiêu đề' : 'Has headers'}
                        </label>
                        <div style={{ display: 'flex', gap: 6 }}>
                          <select className="cusc-select" value={sortOrder} onChange={(e) => setSortOrder(e.target.value as 'asc' | 'desc')}>
                            <option value="asc">{sortOn === 'value' ? 'A → Z' : 'On Top'}</option>
                            <option value="desc">{sortOn === 'value' ? 'Z → A' : 'On Bottom'}</option>
                          </select>
                          <button className="cusc-btn compact primary" style={{ background: '#107c41', color: '#fff' }} onClick={applyCustomSort}>
                            {lang === 'vi' ? 'Áp dụng Sort' : 'Apply Sort'}
                          </button>
                        </div>
                      </div>
                    </div>
                    <div className="cusc-dialog-section">
                      <div className="cusc-dialog-section-title">{lang === 'vi' ? 'Bộ lọc nhanh (AutoFilter)' : 'AutoFilter'}</div>
                      <div style={{ display: 'flex', gap: 8 }}>
                        <button className={`cusc-btn compact ${autoFilterEnabled ? 'active-fmt' : ''}`} onClick={() => setAutoFilterEnabled((v) => { if (v) setColumnFilters({}); return !v; })}>
                          {autoFilterEnabled ? (lang === 'vi' ? 'Đang bật Filter (Tắt)' : 'Filter ON (Turn Off)') : (lang === 'vi' ? 'Bật AutoFilter' : 'Enable AutoFilter')}
                        </button>
                        <button className="cusc-btn compact" onClick={() => setColumnFilters({})}>
                          {lang === 'vi' ? 'Xóa toàn bộ lọc' : 'Clear All Filters'}
                        </button>
                      </div>
                    </div>
                  </>
                )}
                {formatCellsTab === 'fx' && (
                  <div className="cusc-dialog-section" style={{ gap: 6 }}>
                    <div className="cusc-dialog-section-title">{lang === 'vi' ? 'Click để chèn hàm vào ô đang chọn' : 'Click to insert function'}</div>
                    {FORMULA_CATALOG.map((fn) => (
                      <button
                        key={fn.name}
                        className="cusc-btn"
                        style={{ justifyContent: 'space-between', border: '1px solid #e2e8f0', padding: '6px 10px', borderRadius: 6 }}
                        onClick={() => {
                          updateSingleCell(selectedCell, { raw: `=${fn.syntax}` });
                          setShowFormatCellsModal(false);
                        }}
                      >
                        <span>
                          <strong style={{ color: '#107c41', fontFamily: 'Consolas, monospace' }}>={fn.syntax}</strong>
                          <span style={{ marginLeft: 8, fontSize: 11.5, color: '#64748b' }}>{lang === 'vi' ? fn.descVi : fn.descEn}</span>
                        </span>
                        <span style={{ fontSize: 10.5, color: '#475569', background: '#f1f5f9', padding: '2px 6px', borderRadius: 4 }}>{fn.category}</span>
                      </button>
                    ))}
                  </div>
                )}
                {formatCellsTab === 'find' && (
                  <div className="cusc-dialog-section">
                    <div className="cusc-dialog-section-title">{lang === 'vi' ? 'Tìm kiếm & Thay thế' : 'Find & Replace'}</div>
                    <label>
                      <div style={{ fontSize: 11.5, color: '#475569', marginBottom: 3 }}>{lang === 'vi' ? 'Tìm nội dung:' : 'Find what:'}</div>
                      <input className="cusc-formula-input" style={{ width: '100%' }} value={findText} onChange={(e) => setFindText(e.target.value)} />
                    </label>
                    <label>
                      <div style={{ fontSize: 11.5, color: '#475569', marginBottom: 3 }}>{lang === 'vi' ? 'Thay thế bằng:' : 'Replace with:'}</div>
                      <input className="cusc-formula-input" style={{ width: '100%' }} value={replaceText} onChange={(e) => setReplaceText(e.target.value)} />
                    </label>
                    <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginTop: 4 }}>
                      <label style={{ display: 'flex', alignItems: 'center', gap: 6 }}>
                        <input type="checkbox" checked={findMatchCase} onChange={(e) => setFindMatchCase(e.target.checked)} />
                        Match case
                      </label>
                      <div style={{ display: 'flex', gap: 6 }}>
                        <button
                          className="cusc-btn compact"
                          onClick={() => {
                            if (!findText) return;
                            const keys = Object.keys(activeSheet.cells);
                            const curIdx = keys.indexOf(selectedCell);
                            const ordered = curIdx >= 0 ? [...keys.slice(curIdx + 1), ...keys.slice(0, curIdx + 1)] : keys;
                            const found = ordered.find((k) => {
                              const raw = activeSheet.cells[k]?.raw || '';
                              return findMatchCase ? raw.includes(findText) : raw.toLowerCase().includes(findText.toLowerCase());
                            });
                            if (found) {
                              setSelectedCell(found);
                              setRangeEnd(found);
                              scrollCellIntoView(found);
                            }
                          }}
                        >
                          {lang === 'vi' ? 'Tìm tiếp' : 'Find Next'}
                        </button>
                        <button
                          className="cusc-btn compact primary"
                          style={{ background: '#107c41', color: '#fff' }}
                          onClick={() => {
                            if (!findText) return;
                            commitSheets((prev) =>
                              prev.map((s, idx) => {
                                if (idx !== activeSheetIdx) return s;
                                const nextCells = { ...s.cells };
                                Object.entries(nextCells).forEach(([k, v]) => {
                                  if (!v.raw) return;
                                  const rx = new RegExp(findText.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), findMatchCase ? 'g' : 'gi');
                                  if (rx.test(v.raw)) nextCells[k] = { ...v, raw: v.raw.replace(rx, replaceText) };
                                });
                                return { ...s, cells: nextCells };
                              })
                            );
                          }}
                        >
                          {lang === 'vi' ? 'Thay tất cả' : 'Replace All'}
                        </button>
                      </div>
                    </div>
                  </div>
                )}
                {formatCellsTab === 'page' && (
                  <div className="cusc-dialog-section">
                    <div className="cusc-dialog-section-title">{lang === 'vi' ? 'Thiết lập trang in (Page Setup)' : 'Page Setup'}</div>
                    <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 10 }}>
                      <label>
                        <div style={{ fontSize: 11.5, color: '#475569', marginBottom: 3 }}>{lang === 'vi' ? 'Khổ giấy:' : 'Paper Size:'}</div>
                        <select className="cusc-select" style={{ width: '100%' }} value={d.paperSize} onChange={(e) => updDraft({ paperSize: e.target.value as typeof paperSize })}>
                          <option value="A4">A4</option>
                          <option value="A3">A3</option>
                          <option value="Letter">Letter</option>
                          <option value="Legal">Legal</option>
                        </select>
                      </label>
                      <label>
                        <div style={{ fontSize: 11.5, color: '#475569', marginBottom: 3 }}>{lang === 'vi' ? 'Hướng giấy:' : 'Orientation:'}</div>
                        <select className="cusc-select" style={{ width: '100%' }} value={d.orientation} onChange={(e) => updDraft({ orientation: e.target.value as 'portrait' | 'landscape' })}>
                          <option value="portrait">{lang === 'vi' ? 'Dọc (Portrait)' : 'Portrait'}</option>
                          <option value="landscape">{lang === 'vi' ? 'Ngang (Landscape)' : 'Landscape'}</option>
                        </select>
                      </label>
                    </div>
                    <div style={{ display: 'flex', gap: 12, marginTop: 4 }}>
                      <label style={{ display: 'flex', alignItems: 'center', gap: 5 }}>
                        <input type="checkbox" checked={d.showGridlines} onChange={(e) => updDraft({ showGridlines: e.target.checked })} />
                        Gridlines
                      </label>
                      <label style={{ display: 'flex', alignItems: 'center', gap: 5 }}>
                        <input type="checkbox" checked={d.showHeadings} onChange={(e) => updDraft({ showHeadings: e.target.checked })} />
                        Headings
                      </label>
                    </div>
                  </div>
                )}
                  </div>
                </div>
              </div>
          </DraggableDialog>
          );
        })()}

        {showFindReplaceModal && (
          <div className="cusc-modal-backdrop" onClick={() => setShowFindReplaceModal(false)}>
            <div className="cusc-dialog" onClick={(e) => e.stopPropagation()}>
              <div className="cusc-dialog-hdr excel">
                <span>{lang === 'vi' ? 'Tìm kiếm & Thay thế (Find & Replace)' : 'Find and Replace'}</span>
                <button className="cusc-dialog-close" onClick={() => setShowFindReplaceModal(false)}>✕</button>
              </div>
              <div className="cusc-dialog-body">
                <div className="cusc-dialog-section">
                  <div className="cusc-dialog-section-title">{lang === 'vi' ? 'Từ khóa tìm kiếm' : 'Search & Replace'}</div>
                  <label>
                    <div style={{ fontSize: 11.5, color: '#475569', marginBottom: 3 }}>{lang === 'vi' ? 'Tìm nội dung (Find what):' : 'Find what:'}</div>
                    <input className="cusc-formula-input" style={{ width: '100%' }} value={findText} onChange={(e) => setFindText(e.target.value)} autoFocus />
                  </label>
                  <label>
                    <div style={{ fontSize: 11.5, color: '#475569', marginBottom: 3 }}>{lang === 'vi' ? 'Thay thế bằng (Replace with):' : 'Replace with:'}</div>
                    <input className="cusc-formula-input" style={{ width: '100%' }} value={replaceText} onChange={(e) => setReplaceText(e.target.value)} />
                  </label>
                  <label style={{ display: 'flex', alignItems: 'center', gap: 6, marginTop: 2 }}>
                    <input type="checkbox" checked={findMatchCase} onChange={(e) => setFindMatchCase(e.target.checked)} />
                    {lang === 'vi' ? 'Phân biệt chữ HOA / thường (Match case)' : 'Match case'}
                  </label>
                </div>
              </div>
              <div className="cusc-dialog-ftr">
                <button
                  className="cusc-btn"
                  onClick={() => {
                    if (!findText) return;
                    const keys = Object.keys(activeSheet.cells);
                    const curIdx = keys.indexOf(selectedCell);
                    const ordered = curIdx >= 0 ? [...keys.slice(curIdx + 1), ...keys.slice(0, curIdx + 1)] : keys;
                    const found = ordered.find((k) => {
                      const raw = activeSheet.cells[k]?.raw || '';
                      return findMatchCase ? raw.includes(findText) : raw.toLowerCase().includes(findText.toLowerCase());
                    });
                    if (found) {
                      setSelectedCell(found);
                      setRangeEnd(found);
                      scrollCellIntoView(found);
                    }
                  }}
                >
                  {lang === 'vi' ? 'Tìm tiếp (Find Next)' : 'Find Next'}
                </button>
                <button
                  className="cusc-btn primary"
                  style={{ background: '#107c41', color: '#fff' }}
                  onClick={() => {
                    if (!findText) return;
                    commitSheets((prev) =>
                      prev.map((s, idx) => {
                        if (idx !== activeSheetIdx) return s;
                        const nextCells = { ...s.cells };
                        Object.entries(nextCells).forEach(([k, v]) => {
                          if (!v.raw) return;
                          const rx = new RegExp(findText.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), findMatchCase ? 'g' : 'gi');
                          if (rx.test(v.raw)) nextCells[k] = { ...v, raw: v.raw.replace(rx, replaceText) };
                        });
                        return { ...s, cells: nextCells };
                      })
                    );
                  }}
                >
                  {lang === 'vi' ? 'Thay thế tất cả (Replace All)' : 'Replace All'}
                </button>
              </div>
            </div>
          </div>
        )}

        {showChartModal && (
          <div className="cusc-modal-backdrop" onClick={() => setShowChartModal(false)}>
            <div className="cusc-modal" style={{ width: 520 }} onClick={(e) => e.stopPropagation()}>
              <h3 style={{ margin: '0 0 12px' }}>{lang === 'vi' ? 'Biểu đồ dữ liệu (Bar Chart)' : 'Data Bar Chart'}</h3>
              {chartData.length === 0 ? (
                <p style={{ fontSize: 13, color: '#666' }}>
                  {lang === 'vi' ? 'Chưa có dữ liệu số ở cột B/D để vẽ biểu đồ.' : 'No numeric data found in columns B/D.'}
                </p>
              ) : (
                <div style={{ display: 'flex', alignItems: 'flex-end', gap: 16, height: 190, padding: '16px 12px', borderBottom: '1px solid #ccc' }}>
                  {(() => {
                    const maxV = Math.max(1, ...chartData.map((d) => d.value));
                    return chartData.map((d) => (
                      <div key={d.label} style={{ flex: 1, display: 'flex', flexDirection: 'column', alignItems: 'center', gap: 4 }}>
                        <span style={{ fontSize: 10.5, fontWeight: 600 }}>{d.value.toLocaleString()}</span>
                        <div style={{ width: '100%', maxWidth: 44, height: Math.max(12, (d.value / maxV) * 130), background: '#107c41', borderRadius: '4px 4px 0 0' }} />
                        <span style={{ fontSize: 11, textAlign: 'center', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap', maxWidth: 80 }}>{d.label}</span>
                      </div>
                    ));
                  })()}
                </div>
              )}
              <div style={{ marginTop: 14, textAlign: 'right' }}>
                <button className="cusc-btn primary" onClick={() => setShowChartModal(false)}>OK</button>
              </div>
            </div>
          </div>
        )}
      </div>
    );
  }
);
