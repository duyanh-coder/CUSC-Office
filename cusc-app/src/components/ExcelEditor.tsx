import React, { useEffect, useImperativeHandle, useMemo, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import { Lang, SheetCell, SheetData } from '../types';
import { isNativeDesktop, nativeExportPdf, nativeOpenFile, nativePrintSystem, nativeSaveFile } from '../utils/nativeBridge';

export interface ExcelEditorHandle {
  execCommand: (cmd: string, value?: string) => void;
  openXlsxFile: (file: File) => Promise<void>;
  openXlsxBuffer: (buf: ArrayBuffer) => void;
}

interface ExcelEditorProps {
  docTitle: string;
  lang: Lang;
  onStatsChange: (stats: string) => void;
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
  ({ docTitle, lang, onStatsChange, onDirty, onSaved }, ref) => {
    const fileInputRef = useRef<HTMLInputElement>(null);
    const gridWrapRef = useRef<HTMLDivElement>(null);

    const [sheets, setSheets] = useState<SheetData[]>([
      {
        name: 'Sheet1',
        cells: {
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
      const val = editingCell ? editDraft : currentCell.raw;
      if (!val.startsWith('=')) return null;
      const m = /=([A-Za-z]*)$/.exec(val);
      if (!m) return null;
      const prefix = m[1].toUpperCase();
      return FORMULA_CATALOG.filter((f) => f.name.startsWith(prefix));
    }, [editingCell, editDraft, currentCell.raw]);

    const selectedKeys = useMemo(() => expandRange(selectedCell, rangeEnd), [selectedCell, rangeEnd]);
    const selectedSet = useMemo(() => new Set(selectedKeys), [selectedKeys]);

    const activeFormulaStr = editingCell ? editDraft : currentCell.raw;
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
                nextCells[cellKey(colChar, r)] = { ...srcItem, raw: nextRaw };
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
                nextCells[cellKey(colChar, r)] = { ...srcItem, raw: nextRaw };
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
                nextCells[cellKey(COLS[c], r)] = { ...srcItem, raw: nextRaw };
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
                nextCells[cellKey(COLS[c], r)] = { ...srcItem, raw: nextRaw };
              }
            }
          }
          return { ...s, cells: nextCells };
        })
      );
      setRangeEnd(targetEndKey);
    };

    const insertOrReplaceFormulaRef = (newRef: string) => {
      const targetStr = editingCell ? editDraft : currentCell.raw;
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
      else updateSingleCell(selectedCell, { raw: next });
    };

    useEffect(() => {
      const onWinMouseUp = () => {
        if (isFillDragging && fillEndCell) {
          applyAutoFill(fillEndCell);
        }
        setIsDraggingGrid(false);
        setIsFillDragging(false);
        setFillEndCell(null);
        setFormulaDragStart(null);
      };
      window.addEventListener('mouseup', onWinMouseUp);
      return () => window.removeEventListener('mouseup', onWinMouseUp);
    }, [isFillDragging, fillEndCell, selectedCell, rangeEnd, activeSheetIdx]);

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

    const printOrPdfExcel = (mode: 'print' | 'pdf') => {
      const styleEl = document.createElement('style');
      styleEl.textContent = `@page { size: A4 ${excelOrientation}; margin: 12mm; }`;
      document.head.appendChild(styleEl);

      let printRoot = document.getElementById('cusc-print-root');
      if (!printRoot) {
        printRoot = document.createElement('div');
        printRoot.id = 'cusc-print-root';
        document.body.appendChild(printRoot);
      }

      // Determine used bounds
      let maxR = 10;
      let maxC = 6;
      Object.keys(activeSheet.cells).forEach((k) => {
        if (!activeSheet.cells[k]?.raw) return;
        const p = parseRef(k);
        if (p) {
          maxR = Math.max(maxR, p.row);
          maxC = Math.max(maxC, p.col + 1);
        }
      });

      const tableRows = Array.from({ length: maxR }, (_, rIdx) => {
        const r = rIdx + 1;
        const tds = Array.from({ length: maxC }, (__, cIdx) => {
          const k = cellKey(COLS[cIdx], r);
          const cell = activeSheet.cells[k];
          const val = cell ? formatCellValue(evalFormula(cell.raw, activeSheet.cells), cell.numberFormat) : '';
          return `<td style="font-weight:${cell?.bold ? 700 : 400};text-align:${cell?.align || 'left'};background:${cell?.bg || '#fff'};color:${cell?.color || '#111'}">${val}</td>`;
        }).join('');
        return `<tr>${tds}</tr>`;
      }).join('');

      printRoot.innerHTML = `<div class="cusc-print-page"><h3>${docTitle} — ${activeSheet.name}</h3><table>${tableRows}</table></div>`;

      if (mode === 'pdf' && isNativeDesktop()) {
        void nativeExportPdf(`${docTitle.replace(/\.(xlsx|xls|csv)$/i, '')}.pdf`, excelOrientation).then(() => styleEl.remove());
        return;
      }
      if (isNativeDesktop()) {
        void nativePrintSystem().finally(() => setTimeout(() => styleEl.remove(), 1000));
      } else {
        window.print();
        setTimeout(() => styleEl.remove(), 500);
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

    const sortColumn = (asc: boolean) => {
      const p = parseRef(selectedCell);
      if (!p) return;
      const colChar = COLS[p.col];
      const rowNums = ROWS.filter((r) => r > 1 && (activeSheet.cells[cellKey(colChar, r)]?.raw || '') !== '');
      const sorted = [...rowNums].sort((ra, rb) => {
        const va = evalFormula(activeSheet.cells[cellKey(colChar, ra)]?.raw || '', activeSheet.cells);
        const vb = evalFormula(activeSheet.cells[cellKey(colChar, rb)]?.raw || '', activeSheet.cells);
        const na = Number(va);
        const nb = Number(vb);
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
        if (cmd === 'saveXlsx') return void exportXlsx();
        if (cmd === 'exportPdf') return printOrPdfExcel('pdf');
        if (cmd === 'openPrintDialog') return printOrPdfExcel('print');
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
        if (cmd === 'toggleGridlines') return setShowGridlines((v) => !v);
        if (cmd === 'toggleFormulaBar') return setShowFormulaBar((v) => !v);
        if (cmd === 'toggleHeadings') return setShowHeadings((v) => !v);
        if (cmd === 'toggleShowFormulas') return setShowFormulasMode((v) => !v);
        if (cmd === 'openFxModal') return setShowFxModal(true);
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
          if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'z') {
            e.preventDefault();
            if (historyIdxRef.current > 0) {
              historyIdxRef.current -= 1;
              setSheets(JSON.parse(JSON.stringify(historyRef.current[historyIdxRef.current])));
            }
            return;
          }
          if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'y') {
            e.preventDefault();
            if (historyIdxRef.current < historyRef.current.length - 1) {
              historyIdxRef.current += 1;
              setSheets(JSON.parse(JSON.stringify(historyRef.current[historyIdxRef.current])));
            }
            return;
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
          } else if (e.key === 'Enter' || e.key === 'F2') {
            e.preventDefault();
            setEditingCell(selectedCell);
            setEditDraft(currentCell.raw);
          } else if (e.key === 'Delete' || e.key === 'Backspace') {
            e.preventDefault();
            updateSelectionCells({ raw: '' });
          } else if (e.key.length === 1 && !e.ctrlKey && !e.metaKey && !e.altKey) {
            e.preventDefault();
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
              className="cusc-formula-input"
              value={currentCell.raw}
              placeholder={lang === 'vi' ? 'Nhập giá trị hoặc gõ = để xem gợi ý công thức (VD: =SUM(D2:D3))' : 'Enter value or type = for formula suggestions (e.g. =SUM(D2:D3))'}
              onFocus={() => setFormulaFocused(true)}
              onBlur={() => setTimeout(() => setFormulaFocused(false), 180)}
              onChange={(e) => {
                setFxSuggestIdx(0);
                updateSingleCell(selectedCell, { raw: e.target.value });
              }}
              onKeyDown={(e) => {
                if (fxQuery && fxQuery.length > 0) {
                  if (e.key === 'ArrowDown') { e.preventDefault(); setFxSuggestIdx((i) => Math.min(fxQuery.length - 1, i + 1)); return; }
                  if (e.key === 'ArrowUp') { e.preventDefault(); setFxSuggestIdx((i) => Math.max(0, i - 1)); return; }
                  if (e.key === 'Tab') {
                    e.preventDefault();
                    const picked = fxQuery[fxSuggestIdx] || fxQuery[0];
                    updateSingleCell(selectedCell, { raw: `=${picked.name}(` });
                    return;
                  }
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
                    onClick={() => updateSingleCell(selectedCell, { raw: `=${fn.name}(` })}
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
          onWheel={(e) => {
            if (e.shiftKey && e.deltaY !== 0 && e.deltaX === 0 && gridWrapRef.current) {
              gridWrapRef.current.scrollLeft += e.deltaY;
              e.preventDefault();
            }
          }}
        >
          <table
            className={`cusc-excel-table ${showGridlines ? '' : 'no-gridlines'}`}
            style={{ zoom: `${zoom}%` }}
          >
            {showHeadings && (
              <thead>
                <tr>
                  <th className="row-hdr"></th>
                  {COLS.map((c) => (
                    <th key={c}>{c}</th>
                  ))}
                </tr>
              </thead>
            )}
            <tbody>
              {ROWS.map((r) => (
                <tr key={r}>
                  {showHeadings && <th className="row-hdr">{r}</th>}
                  {COLS.map((c) => {
                    const key = cellKey(c, r);
                    const cell = activeSheet.cells[key];
                    const isEditing = editingCell === key;
                    const display = cell
                      ? showFormulasMode
                        ? cell.raw
                        : formatCellValue(evalFormula(cell.raw, activeSheet.cells), cell.numberFormat)
                      : '';
                    return (
                      <td
                        key={key}
                        data-cell={key}
                        className={`${selectedCell === key ? 'selected' : selectedSet.has(key) ? 'in-range' : ''} ${fillPreviewKeys.has(key) ? 'fill-preview' : ''} ${formulaRefSet.has(key) ? 'ref-highlight' : ''}`}
                        style={{
                          position: 'relative',
                          fontWeight: cell?.bold ? 700 : 400,
                          fontStyle: cell?.italic ? 'italic' : 'normal',
                          textDecoration: cell?.underline ? 'underline' : 'none',
                          textAlign: cell?.align || 'left',
                          backgroundColor: cell?.bg || undefined,
                          color: cell?.color || undefined,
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
                            onChange={(e) => setEditDraft(e.target.value)}
                            onBlur={() => {
                              if (!formulaDragStart) {
                                updateSingleCell(key, { raw: editDraft });
                                setEditingCell(null);
                              }
                            }}
                            onKeyDown={(e) => {
                              if (e.key === 'Enter') {
                                e.preventDefault();
                                updateSingleCell(key, { raw: editDraft });
                                setEditingCell(null);
                                moveSelection(0, 1);
                                wrapRef.current?.focus({ preventScroll: true });
                              } else if (e.key === 'Tab') {
                                e.preventDefault();
                                updateSingleCell(key, { raw: editDraft });
                                setEditingCell(null);
                                moveSelection(e.shiftKey ? -1 : 1, 0);
                                wrapRef.current?.focus({ preventScroll: true });
                              } else if (e.key === 'Escape') {
                                setEditingCell(null);
                                wrapRef.current?.focus({ preventScroll: true });
                              }
                            }}
                          />
                        ) : (
                          display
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
              ))}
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

        {showFxModal && (
          <div className="cusc-modal-backdrop" onClick={() => setShowFxModal(false)}>
            <div className="cusc-modal" style={{ width: 520, maxHeight: '80vh', overflow: 'auto' }} onClick={(e) => e.stopPropagation()}>
              <h3 style={{ margin: '0 0 10px' }}>{lang === 'vi' ? 'Chèn hàm Excel (Insert Function - fx)' : 'Insert Function (fx)'}</h3>
              <div style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
                {FORMULA_CATALOG.map((fn) => (
                  <button
                    key={fn.name}
                    className="cusc-btn"
                    style={{ justifyContent: 'space-between', border: '1px solid #e5e5e5', padding: '7px 10px' }}
                    onClick={() => {
                      updateSingleCell(selectedCell, { raw: `=${fn.syntax}` });
                      setShowFxModal(false);
                    }}
                  >
                    <span>
                      <strong style={{ color: '#107c41', fontFamily: 'Consolas, monospace' }}>={fn.syntax}</strong>
                      <span style={{ marginLeft: 8, fontSize: 11.5, color: '#666' }}>{lang === 'vi' ? fn.descVi : fn.descEn}</span>
                    </span>
                    <span style={{ fontSize: 10.5, color: '#888' }}>{fn.category}</span>
                  </button>
                ))}
              </div>
              <div style={{ marginTop: 12, textAlign: 'right' }}>
                <button className="cusc-btn" onClick={() => setShowFxModal(false)}>Close</button>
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
