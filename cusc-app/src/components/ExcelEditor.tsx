import React, { useEffect, useImperativeHandle, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import { SheetCell, SheetData } from '../types';

export interface ExcelEditorHandle {
  execCommand: (cmd: string, value?: string) => void;
  openXlsxFile: (file: File) => Promise<void>;
}

interface ExcelEditorProps {
  docTitle: string;
  onStatsChange: (stats: string) => void;
}

const COLS = Array.from({ length: 14 }, (_, i) => String.fromCharCode(65 + i)); // A..N
const ROWS = Array.from({ length: 30 }, (_, i) => i + 1);

function cellKey(col: string, row: number) {
  return `${col}${row}`;
}

function parseRef(ref: string): { col: number; row: number } | null {
  const m = /^([A-Z]+)(\d+)$/.exec(ref.trim().toUpperCase());
  if (!m) return null;
  return { col: m[1].charCodeAt(0) - 65, row: Number(m[2]) };
}

function evalFormula(raw: string, cells: Record<string, SheetCell>, depth = 0): string {
  if (!raw.startsWith('=') || depth > 8) return raw;
  const expr = raw.slice(1).trim().toUpperCase();

  const rangeMatch = /^(SUM|AVERAGE|MIN|MAX|COUNT)\(([A-Z]+\d+):([A-Z]+\d+)\)$/.exec(expr);
  if (rangeMatch) {
    const [, fn, startRef, endRef] = rangeMatch;
    const s = parseRef(startRef);
    const e = parseRef(endRef);
    if (!s || !e) return '#REF!';
    const nums: number[] = [];
    for (let c = Math.min(s.col, e.col); c <= Math.max(s.col, e.col); c++) {
      for (let r = Math.min(s.row, e.row); r <= Math.max(s.row, e.row); r++) {
        const k = `${String.fromCharCode(65 + c)}${r}`;
        const val = Number(evalFormula(cells[k]?.raw || '', cells, depth + 1));
        if (!Number.isNaN(val) && cells[k]?.raw !== '') nums.push(val);
      }
    }
    if (fn === 'COUNT') return String(nums.length);
    if (nums.length === 0) return '0';
    if (fn === 'SUM') return String(nums.reduce((a, b) => a + b, 0));
    if (fn === 'AVERAGE') return String((nums.reduce((a, b) => a + b, 0) / nums.length).toFixed(2));
    if (fn === 'MIN') return String(Math.min(...nums));
    if (fn === 'MAX') return String(Math.max(...nums));
  }

  try {
    const replaced = expr.replace(/[A-Z]+\d+/g, (ref) => {
      const v = Number(evalFormula(cells[ref]?.raw || '0', cells, depth + 1));
      return Number.isNaN(v) ? '0' : String(v);
    });
    if (/^[0-9+\-*/().\s]+$/.test(replaced)) {
      const res = Function(`"use strict"; return (${replaced})`)();
      return String(res);
    }
  } catch {
    return '#ERR!';
  }
  return '#FORMULA';
}

export const ExcelEditor = React.forwardRef<ExcelEditorHandle, ExcelEditorProps>(({ docTitle, onStatsChange }, ref) => {
  const fileInputRef = useRef<HTMLInputElement>(null);
  const [sheets, setSheets] = useState<SheetData[]>([
    {
      name: 'Sheet1',
      cells: {
        A1: { raw: 'Hạng mục', bold: true },
        B1: { raw: 'Số lượng', bold: true, align: 'right' },
        C1: { raw: 'Đơn giá', bold: true, align: 'right' },
        D1: { raw: 'Thành tiền', bold: true, align: 'right' },
        A2: { raw: 'License CUSC-OFFICE' },
        B2: { raw: '10', align: 'right' },
        C2: { raw: '150000', align: 'right' },
        D2: { raw: '=B2*C2', align: 'right' },
        A3: { raw: 'Triển khai Windows' },
        B3: { raw: '5', align: 'right' },
        C3: { raw: '200000', align: 'right' },
        D3: { raw: '=B3*C3', align: 'right' },
        A4: { raw: 'Tổng cộng', bold: true },
        D4: { raw: '=SUM(D2:D3)', bold: true, align: 'right' },
      },
    },
  ]);
  const [activeSheetIdx, setActiveSheetIdx] = useState(0);
  const [selectedCell, setSelectedCell] = useState('A1');

  const activeSheet = sheets[activeSheetIdx];
  const currentCell = activeSheet.cells[selectedCell] || { raw: '' };

  useEffect(() => {
    onStatsChange(`Sheet: ${activeSheet.name} | Cell: ${selectedCell} | Ready | Direct XLSX`);
  }, [activeSheet.name, selectedCell]);

  const updateCell = (key: string, patch: Partial<SheetCell>) => {
    setSheets((prev) =>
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

  const exportXlsx = () => {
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
    XLSX.writeFile(wb, `${docTitle.replace(/\.xlsx$/i, '')}.xlsx`);
  };

  const openXlsxFile = async (file: File) => {
    const buf = await file.arrayBuffer();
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
      setActiveSheetIdx(0);
      setSelectedCell('A1');
    }
  };

  useImperativeHandle(ref, () => ({
    openXlsxFile,
    execCommand: (cmd: string, value?: string) => {
      if (cmd === 'saveXlsx') return exportXlsx();
      if (cmd === 'exportPdf') return window.print();
      if (cmd === 'openFile') return fileInputRef.current?.click();
      if (cmd === 'toggleBold') return updateCell(selectedCell, { bold: !currentCell.bold });
      if (cmd === 'toggleItalic') return updateCell(selectedCell, { italic: !currentCell.italic });
      if (cmd === 'align' && value) return updateCell(selectedCell, { align: value as 'left' | 'center' | 'right' });
      if (cmd === 'clearCell') return updateCell(selectedCell, { raw: '' });
      if (cmd === 'autoSum' || cmd === 'insertFormula') {
        return updateCell(selectedCell, { raw: value || '=SUM(A1:A5)' });
      }
      if (cmd === 'addSheet') {
        setSheets((prev) => [...prev, { name: `Sheet${prev.length + 1}`, cells: {} }]);
        setActiveSheetIdx(sheets.length);
      }
    },
  }));

  return (
    <div className="cusc-excel-wrap">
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
      <div className="cusc-formula-bar">
        <input className="cusc-cell-ref" value={selectedCell} readOnly />
        <span className="cusc-fx-badge">fx</span>
        <input
          className="cusc-formula-input"
          value={currentCell.raw}
          placeholder="Nhập giá trị hoặc công thức (VD: =SUM(D2:D3))"
          onChange={(e) => updateCell(selectedCell, { raw: e.target.value })}
        />
      </div>
      <div className="cusc-excel-grid-scroll">
        <table className="cusc-excel-table">
          <thead>
            <tr>
              <th className="row-hdr"></th>
              {COLS.map((c) => (
                <th key={c}>{c}</th>
              ))}
            </tr>
          </thead>
          <tbody>
            {ROWS.map((r) => (
              <tr key={r}>
                <th className="row-hdr">{r}</th>
                {COLS.map((c) => {
                  const key = cellKey(c, r);
                  const cell = activeSheet.cells[key];
                  const display = cell ? evalFormula(cell.raw, activeSheet.cells) : '';
                  return (
                    <td
                      key={key}
                      className={selectedCell === key ? 'selected' : ''}
                      style={{
                        fontWeight: cell?.bold ? 700 : 400,
                        fontStyle: cell?.italic ? 'italic' : 'normal',
                        textAlign: cell?.align || 'left',
                      }}
                      onClick={() => setSelectedCell(key)}
                    >
                      {display}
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
          >
            {s.name}
          </button>
        ))}
        <button
          className="cusc-sheet-tab"
          onClick={() => {
            setSheets((prev) => [...prev, { name: `Sheet${prev.length + 1}`, cells: {} }]);
            setActiveSheetIdx(sheets.length);
          }}
        >
          +
        </button>
      </div>
    </div>
  );
});
