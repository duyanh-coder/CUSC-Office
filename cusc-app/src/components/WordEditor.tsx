import React, { useEffect, useImperativeHandle, useRef, useState } from 'react';
import mammoth from 'mammoth';
import { Document, HeadingLevel, Packer, Paragraph, Table, TableCell, TableRow, TextRun, WidthType } from 'docx';
import { Lang, OfficeOptions, PageNumberFormat, PageNumberPosition, PaperSizeKey, SelectionFormatState, WordContextType, WordPageSettings, WordViewMode } from '../types';
import { createTranslator } from '../i18n/translations';
import { isNativeDesktop, nativeExportPdf, nativeGetPrinters, nativeOpenFile, nativePrintSystem, nativePrintWithSettings, nativeSaveFile } from '../utils/nativeBridge';
import { DraggableDialog } from './DraggableDialog';

export interface WordEditorHandle {
  execCommand: (cmd: string, value?: string) => void;
  openDocxFile: (file: File) => Promise<void>;
  openDocxBuffer: (arrayBuffer: ArrayBuffer) => Promise<void>;
}

interface WordEditorProps {
  docTitle: string;
  lang: Lang;
  initialHtml?: string;
  defaultOptions?: OfficeOptions;
  onStatsChange: (stats: string) => void;
  onContextChange?: (ctx: WordContextType) => void;
  onSelectionFormatChange?: (fmt: SelectionFormatState) => void;
  onFormatPainterChange?: (active: boolean) => void;
  onDirty?: () => void;
  onSaved?: () => void;
}

interface HeadingNode {
  id: string;
  text: string;
  level: string;
}

const PAPER_DIMENSIONS_PX: Record<Exclude<PaperSizeKey, 'Custom'>, { w: number; h: number; label: string }> = {
  A3: { w: 1123, h: 1587, label: 'A3' },
  A4: { w: 794, h: 1123, label: 'A4' },
  A5: { w: 559, h: 794, label: 'A5' },
  B4: { w: 945, h: 1334, label: 'B4' },
  B5: { w: 665, h: 945, label: 'B5' },
  Letter: { w: 816, h: 1056, label: 'Letter' },
  Legal: { w: 816, h: 1344, label: 'Legal' },
};

const MARGIN_PX: Record<WordPageSettings['margins'], string> = {
  normal: '72px 76px',
  narrow: '36px 36px',
  moderate: '56px 56px',
  wide: '72px 120px',
};

const SYMBOLS = ['©', '®', '™', '₫', '€', '£', '±', '×', '÷', '≤', '≥', '≠', '→', '★', '✓'];

export const WordEditor = React.forwardRef<WordEditorHandle, WordEditorProps>(
  ({ docTitle, lang, initialHtml, defaultOptions, onStatsChange, onContextChange, onSelectionFormatChange, onFormatPainterChange, onDirty, onSaved }, ref) => {
    const t = createTranslator(lang);
    const activeCellRef = useRef<HTMLTableCellElement | null>(null);
    const activeImgRef = useRef<HTMLImageElement | null>(null);
    const activeShapeRef = useRef<HTMLElement | null>(null);
    const savedRangeRef = useRef<Range | null>(null);

    // Reliable Undo/Redo snapshot history
    const historyRef = useRef<string[]>([]);
    const historyIdxRef = useRef<number>(-1);
    const inputTimerRef = useRef<number | null>(null);

    const pushHistory = (force = false) => {
      const html = editorRef.current?.innerHTML;
      if (html === undefined) return;
      const cur = historyRef.current[historyIdxRef.current];
      if (!force && cur === html) return;
      const sliced = historyRef.current.slice(0, historyIdxRef.current + 1);
      sliced.push(html);
      if (sliced.length > 80) sliced.shift();
      historyRef.current = sliced;
      historyIdxRef.current = sliced.length - 1;
    };

    const performUndo = () => {
      if (historyIdxRef.current > 0 && editorRef.current) {
        historyIdxRef.current -= 1;
        editorRef.current.innerHTML = historyRef.current[historyIdxRef.current];
        refreshHeadingsAndStats();
      }
    };

    const performRedo = () => {
      if (historyIdxRef.current < historyRef.current.length - 1 && editorRef.current) {
        historyIdxRef.current += 1;
        editorRef.current.innerHTML = historyRef.current[historyIdxRef.current];
        refreshHeadingsAndStats();
      }
    };

    const detectSelectionFormat = () => {
      const el = editorRef.current;
      const sel = window.getSelection();
      if (!el || !sel || sel.rangeCount === 0 || !el.contains(sel.anchorNode)) return;
      const range = sel.getRangeAt(0);
      const fonts = new Set<string>();
      const sizes = new Set<string>();
      const bolds = new Set<boolean>();
      const italics = new Set<boolean>();
      const underlines = new Set<boolean>();
      const strikes = new Set<boolean>();

      const inspectEl = (node: Element) => {
        const cs = window.getComputedStyle(node);
        const primaryFont = cs.fontFamily.split(',')[0].replace(/['"]/g, '').trim();
        fonts.add(primaryFont);
        const px = Math.round(parseFloat(cs.fontSize));
        const sizeMap: Record<number, string> = { 10: '1', 11: '1', 13: '2', 16: '3', 18: '4', 24: '5', 32: '6', 48: '7' };
        sizes.add(sizeMap[px] || (px <= 12 ? '2' : px <= 16 ? '3' : px <= 20 ? '4' : px <= 26 ? '5' : '6'));
        bolds.add(Number(cs.fontWeight) >= 600 || cs.fontWeight === 'bold');
        italics.add(cs.fontStyle === 'italic');
        underlines.add(cs.textDecorationLine.includes('underline'));
        strikes.add(cs.textDecorationLine.includes('line-through'));
      };

      if (range.collapsed) {
        const anchorEl = (range.startContainer instanceof Element ? range.startContainer : range.startContainer.parentElement) || el;
        inspectEl(anchorEl);
      } else {
        const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
        let n = walker.nextNode();
        while (n) {
          if (n.textContent && n.textContent.trim().length > 0 && range.intersectsNode(n) && n.parentElement) {
            inspectEl(n.parentElement);
          }
          n = walker.nextNode();
        }
        if (fonts.size === 0) {
          const anchorEl = (range.startContainer instanceof Element ? range.startContainer : range.startContainer.parentElement) || el;
          inspectEl(anchorEl);
        }
      }

      onSelectionFormatChange?.({
        fontName: fonts.size === 1 ? Array.from(fonts)[0] : '',
        fontSize: sizes.size === 1 ? Array.from(sizes)[0] : '',
        bold: bolds.size === 1 && bolds.has(true),
        italic: italics.size === 1 && italics.has(true),
        underline: underlines.size === 1 && underlines.has(true),
        strike: strikes.size === 1 && strikes.has(true),
      });
    };

    const saveSelection = () => {
      const sel = window.getSelection();
      if (sel && sel.rangeCount > 0 && editorRef.current?.contains(sel.anchorNode)) {
        savedRangeRef.current = sel.getRangeAt(0).cloneRange();
      }
    };

    useEffect(() => {
      if (initialHtml && editorRef.current) {
        editorRef.current.innerHTML = initialHtml;
        refreshHeadingsAndStats();
      }
    }, []);

    const restoreSelection = () => {
      editorRef.current?.focus();
      if (savedRangeRef.current) {
        const sel = window.getSelection();
        if (sel) {
          sel.removeAllRanges();
          sel.addRange(savedRangeRef.current);
        }
      }
    };
  const editorRef = useRef<HTMLDivElement>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const imageInputRef = useRef<HTMLInputElement>(null);

  const [settings, setSettings] = useState<WordPageSettings>({
    margins: defaultOptions?.defaultMargins || 'normal',
    orientation: defaultOptions?.defaultOrientation || 'portrait',
    pageSize: defaultOptions?.defaultPaperSize || 'A4',
    customWidthMm: 210,
    customHeightMm: 297,
    pageColor: defaultOptions?.defaultPageColor || '#ffffff',
    columns: 1,
    showRuler: true,
    showNavPane: false,
    showHeaderFooter: true,
    differentFirstPage: false,
    pageNumberFormat: 'none',
    pageNumberPosition: 'bottom-right',
    showPageGuides: true,
    viewMode: 'print',
    zoom: 100,
  });

  const [lineSpacing, setLineSpacing] = useState(1.5);
  const [headings, setHeadings] = useState<HeadingNode[]>([]);
  const [currentPage, setCurrentPage] = useState(1);
  const [imgFloatPos, setImgFloatPos] = useState<{ x: number; y: number } | null>(null);
  const [imgRect, setImgRect] = useState<{ left: number; top: number; width: number; height: number } | null>(null);
  const [showCropBar, setShowCropBar] = useState(false);
  const [cropInset, setCropInset] = useState({ top: 0, right: 0, bottom: 0, left: 0 });
  const [showMixer, setShowMixer] = useState(false);
  const [imgMixer, setImgMixer] = useState({ brightness: 0, contrast: 0, saturate: 0 });
  const [showCustomPaperModal, setShowCustomPaperModal] = useState(false);
  const [showHeaderFooterModal, setShowHeaderFooterModal] = useState(false);
  const [editingHF, setEditingHF] = useState<'none' | 'header' | 'footer'>('none');
  const [editingHFPage, setEditingHFPage] = useState(1);
  const [zoomPreset, setZoomPreset] = useState<'actual' | 'fit-page' | 'page-width' | 'multi-page' | 'book' | 'custom'>('actual');
  const [repeatHF, setRepeatHF] = useState(true);
  const [sectionHeaders, setSectionHeaders] = useState<Record<number, string>>({});
  const [sectionFooters, setSectionFooters] = useState<Record<number, string>>({});
  const [headerText, setHeaderText] = useState('');
  const [footerText, setFooterText] = useState('');
  const [showHelpModal, setShowHelpModal] = useState(false);

  const syncImgOverlay = () => {
    const img = activeImgRef.current;
    if (!img || !document.body.contains(img)) {
      setImgRect(null);
      setImgFloatPos(null);
      return;
    }
    const r = img.getBoundingClientRect();
    setImgRect({ left: r.left, top: r.top, width: r.width, height: r.height });
    setImgFloatPos({ x: Math.max(12, r.left), y: Math.max(60, r.top - 42) });
  };

  const applyRealCrop = (inset: { top: number; right: number; bottom: number; left: number }) => {
    const img = activeImgRef.current;
    if (!img) return;
    if (inset.top === 0 && inset.right === 0 && inset.bottom === 0 && inset.left === 0) return;
    const natW = img.naturalWidth || img.width;
    const natH = img.naturalHeight || img.height;
    const sx = Math.round((natW * inset.left) / 100);
    const sy = Math.round((natH * inset.top) / 100);
    const sw = Math.max(10, Math.round((natW * (100 - inset.left - inset.right)) / 100));
    const sh = Math.max(10, Math.round((natH * (100 - inset.top - inset.bottom)) / 100));
    const curDisplayW = img.getBoundingClientRect().width;
    const nextDisplayW = Math.max(30, Math.round((curDisplayW * (100 - inset.left - inset.right)) / 100));

    const canvas = document.createElement('canvas');
    canvas.width = sw;
    canvas.height = sh;
    const ctx = canvas.getContext('2d');
    if (ctx) {
      ctx.drawImage(img, sx, sy, sw, sh, 0, 0, sw, sh);
      try {
        img.src = canvas.toDataURL('image/png');
        img.style.clipPath = '';
        img.style.width = `${nextDisplayW}px`;
        setCropInset({ top: 0, right: 0, bottom: 0, left: 0 });
        setTimeout(() => {
          syncImgOverlay();
          pushHistory();
      window.setTimeout(() => refreshHeadingsAndStats(), 60);
          onDirty?.();
        }, 20);
      } catch {
        // Fallback if tainted canvas
      }
    }
  };

  const buildPrintPagesHtml = (rangeMode: 'all' | 'current' | 'custom', customRange: string): string[] => {
    const el = editorRef.current;
    if (!el) return [''];
    const baseSize =
      printSize === 'Custom'
        ? {
            w: Math.round((settings.customWidthMm / 25.4) * 96),
            h: Math.round((settings.customHeightMm / 25.4) * 96),
          }
        : PAPER_DIMENSIONS_PX[printSize];
    const unitH = printOrientation === 'portrait' ? baseSize.h : baseSize.w;

    const total = Math.max(1, wordStats.pages);
    const pageBuckets: string[][] = Array.from({ length: total }, () => []);
    Array.from(el.children).forEach((child) => {
      const ce = child as HTMLElement;
      const pIdx = Math.min(total - 1, Math.max(0, Math.floor(ce.offsetTop / unitH)));
      const clone = ce.cloneNode(true) as HTMLElement;
      clone.style.marginTop = '';
      pageBuckets[pIdx].push(clone.outerHTML);
    });
    if (el.children.length === 0) pageBuckets[0].push(el.innerHTML);

    const allowed = new Set<number>();
    if (rangeMode === 'all') {
      for (let i = 1; i <= total; i++) allowed.add(i);
    } else if (rangeMode === 'current') {
      allowed.add(Math.min(currentPage, total));
    } else {
      customRange.split(',').forEach((part) => {
        const seg = part.trim();
        if (seg.includes('-')) {
          const [a, b] = seg.split('-').map(Number);
          for (let p = Math.max(1, a); p <= Math.min(total, b); p++) allowed.add(p);
        } else {
          const n = Number(seg);
          if (n >= 1 && n <= total) allowed.add(n);
        }
      });
      if (allowed.size === 0) allowed.add(1);
    }

    return Array.from(allowed)
      .sort((a, b) => a - b)
      .map((p) => {
        const hideHf = p === 1 && settings.differentFirstPage;
        const num = settings.showHeaderFooter && !hideHf ? formatPageNum(p, total) : '';
        const hdr = settings.showHeaderFooter && !hideHf && (headerText || (settings.pageNumberPosition === 'top-right' && num))
          ? `<div style="display:flex;justify-content:space-between;font-size:11px;color:#666;border-bottom:1px solid #ececec;padding-bottom:4px;margin-bottom:10px;"><span>${headerText}</span><strong>${settings.pageNumberPosition === 'top-right' ? num : ''}</strong></div>`
          : '';
        const ftr = settings.showHeaderFooter && !hideHf && (footerText || (settings.pageNumberPosition !== 'top-right' && num))
          ? `<div style="display:flex;justify-content:space-between;font-size:11px;color:#666;border-top:1px solid #ececec;padding-top:4px;margin-top:14px;"><span>${footerText}</span><strong>${settings.pageNumberPosition !== 'top-right' ? num : ''}</strong></div>`
          : '';
        return `${hdr}${pageBuckets[p - 1].join('')}${ftr}`;
      });
  };

  const executePrintOrPdf = (mode: 'print' | 'pdf') => {
    const marginCss = printMargins === 'narrow' ? '8mm' : printMargins === 'wide' ? '28mm' : '18mm';
    const sizeName = printSize === 'Custom' ? `${settings.customWidthMm}mm ${settings.customHeightMm}mm` : printSize;
    const styleEl = document.createElement('style');
    styleEl.textContent = `@page { size: ${sizeName} ${printOrientation}; margin: ${marginCss}; }`;
    document.head.appendChild(styleEl);

    let printRoot = document.getElementById('cusc-print-root');
    if (!printRoot) {
      printRoot = document.createElement('div');
      printRoot.id = 'cusc-print-root';
      document.body.appendChild(printRoot);
    }

    const pagesHtml = buildPrintPagesHtml(printRangeMode, printCustomRange);
    const copiesArr = Array.from({ length: Math.max(1, printCopies) }, () => pagesHtml).flat();
    printRoot.innerHTML = copiesArr.map((html) => `<div class="cusc-print-page">${html}</div>`).join('');

    const cleanup = () => {
      styleEl.remove();
    };

    if (mode === 'pdf' && isNativeDesktop()) {
      void nativeExportPdf(`${docTitle.replace(/\.docx$/i, '')}.pdf`, printOrientation).then((saved) => {
        if (saved) onStatsChange(`PDF exported: ${saved}`);
        cleanup();
      });
      return;
    }

    if (isNativeDesktop()) {
      const mMm = printMargins === 'narrow' ? 8 : printMargins === 'wide' ? 28 : 18;
      const pSize = (printSize === 'A3' || printSize === 'Letter' || printSize === 'Legal') ? printSize : 'A4';
      if (selectedPrinter) {
        void nativePrintWithSettings({
          printerName: selectedPrinter,
          orientation: printOrientation,
          paperSize: pSize,
          marginTop: mMm,
          marginBottom: mMm,
          marginLeft: mMm,
          marginRight: mMm,
          scaleFactor: 1,
        }).finally(() => setTimeout(cleanup, 1000));
      } else {
        void nativePrintSystem().finally(() => {
          setTimeout(cleanup, 1000);
        });
      }
    } else {
      window.print();
      setTimeout(cleanup, 500);
    }
  };

  useEffect(() => {
    const scroller = scrollWrapRef.current;
    const onScrollOrResize = () => {
      if (activeImgRef.current) syncImgOverlay();
    };
    scroller?.addEventListener('scroll', onScrollOrResize, { passive: true });
    window.addEventListener('resize', onScrollOrResize);
    return () => {
      scroller?.removeEventListener('scroll', onScrollOrResize);
      window.removeEventListener('resize', onScrollOrResize);
    };
  }, []);
  const [showFindReplace, setShowFindReplace] = useState(false);
  const [findText, setFindText] = useState('');
  const [replaceText, setReplaceText] = useState('');
  const [showSymbolBar, setShowSymbolBar] = useState(false);
  const [showWordCountModal, setShowWordCountModal] = useState(false);
  const [showPrintModal, setShowPrintModal] = useState(false);
  const [showDetailDialog, setShowDetailDialog] = useState<'font' | 'paragraph' | 'pageSetup' | null>(null);
  const [wordDraft, setWordDraft] = useState<{
    fontName: string;
    fontSize: string;
    bold: boolean;
    italic: boolean;
    underline: boolean;
    strike: boolean;
    foreColor: string;
    align: 'left' | 'center' | 'right' | 'justify' | null;
    lineSpacing: number;
    pageSize: PaperSizeKey;
    orientation: 'portrait' | 'landscape';
    margins: 'normal' | 'narrow' | 'wide' | 'moderate';
    columns: 1 | 2 | 3;
    showPageBorder: boolean;
  } | null>(null);

  const openWordDetailDialog = (tab: 'font' | 'paragraph' | 'pageSetup') => {
    setWordDraft({
      fontName: document.queryCommandValue('fontName') || 'Calibri',
      fontSize: document.queryCommandValue('fontSize') || '3',
      bold: document.queryCommandState('bold'),
      italic: document.queryCommandState('italic'),
      underline: document.queryCommandState('underline'),
      strike: document.queryCommandState('strikeThrough'),
      foreColor: '#1f1f1f',
      align: document.queryCommandState('justifyCenter')
        ? 'center'
        : document.queryCommandState('justifyRight')
          ? 'right'
          : document.queryCommandState('justifyFull')
            ? 'justify'
            : 'left',
      lineSpacing,
      pageSize: settings.pageSize,
      orientation: settings.orientation,
      margins: settings.margins,
      columns: settings.columns,
      showPageBorder,
    });
    setShowDetailDialog(tab);
  };

  const applyWordDraft = () => {
    if (!wordDraft) return;
    restoreSelection();
    editorRef.current?.focus();
    document.execCommand('fontName', false, wordDraft.fontName);
    document.execCommand('fontSize', false, wordDraft.fontSize);
    if (wordDraft.bold !== document.queryCommandState('bold')) document.execCommand('bold');
    if (wordDraft.italic !== document.queryCommandState('italic')) document.execCommand('italic');
    if (wordDraft.underline !== document.queryCommandState('underline')) document.execCommand('underline');
    if (wordDraft.strike !== document.queryCommandState('strikeThrough')) document.execCommand('strikeThrough');
    if (wordDraft.foreColor !== '#1f1f1f') document.execCommand('foreColor', false, wordDraft.foreColor);
    if (wordDraft.align === 'left') document.execCommand('justifyLeft');
    else if (wordDraft.align === 'center') document.execCommand('justifyCenter');
    else if (wordDraft.align === 'right') document.execCommand('justifyRight');
    else if (wordDraft.align === 'justify') document.execCommand('justifyFull');
    setLineSpacing(wordDraft.lineSpacing);
    setSettings((s) => ({
      ...s,
      pageSize: wordDraft.pageSize,
      orientation: wordDraft.orientation,
      margins: wordDraft.margins,
      columns: wordDraft.columns,
    }));
    setShowPageBorder(wordDraft.showPageBorder);
    detectSelectionFormat();
    pushHistory();
    onDirty?.();
    setShowDetailDialog(null);
  };
  const [printers, setPrinters] = useState<string[]>([]);
  const [selectedPrinter, setSelectedPrinter] = useState<string>('');
  const [printRangeMode, setPrintRangeMode] = useState<'all' | 'current' | 'custom'>('all');
  const [printCustomRange, setPrintCustomRange] = useState('1-2');
  const [printCopies, setPrintCopies] = useState(1);
  const [printPreviewPage, setPrintPreviewPage] = useState(1);
  const [printSize, setPrintSize] = useState<PaperSizeKey>('A4');
  const [printOrientation, setPrintOrientation] = useState<'portrait' | 'landscape'>('portrait');
  const [printMargins, setPrintMargins] = useState<'normal' | 'narrow' | 'wide'>('normal');
  const [showWatermark, setShowWatermark] = useState(false);
  const [showPageBorder, setShowPageBorder] = useState(false);
  const [spellCheck, setSpellCheck] = useState(defaultOptions?.defaultSpellCheck ?? true);
  const [trackChanges, setTrackChanges] = useState(false);
  const [copiedStyle, setCopiedStyle] = useState<{
    fontName: string;
    fontSize: string;
    bold: boolean;
    italic: boolean;
    underline: boolean;
    foreColor: string;
  } | null>(null);

  const applyCopiedStyleToSelection = () => {
    if (!copiedStyle) return;
    const el = editorRef.current;
    if (!el) return;
    el.focus();
    if (copiedStyle.fontName) document.execCommand('fontName', false, copiedStyle.fontName);
    if (copiedStyle.fontSize) document.execCommand('fontSize', false, copiedStyle.fontSize);
    if (copiedStyle.bold !== document.queryCommandState('bold')) document.execCommand('bold');
    if (copiedStyle.italic !== document.queryCommandState('italic')) document.execCommand('italic');
    if (copiedStyle.underline !== document.queryCommandState('underline')) document.execCommand('underline');
    if (copiedStyle.foreColor) document.execCommand('foreColor', false, copiedStyle.foreColor);
    setCopiedStyle(null);
    onFormatPainterChange?.(false);
    detectSelectionFormat();
    pushHistory();
    onDirty?.();
  };
  const [wordStats, setWordStats] = useState({ pages: 1, words: 0, chars: 0, charsNoSpace: 0, paragraphs: 0 });

  const refreshHeadingsAndStats = () => {
    const el = editorRef.current;
    if (!el) return;
    const text = el.innerText || '';
    const trimmed = text.trim();
    const words = trimmed ? trimmed.split(/\s+/).length : 0;
    const chars = text.length;
    const charsNoSpace = text.replace(/\s+/g, '').length;
    const paragraphs = trimmed ? trimmed.split(/\n+/).length : 0;
    const baseSize =
      settings.pageSize === 'Custom'
        ? {
            w: Math.round((settings.customWidthMm / 25.4) * 96),
            h: Math.round((settings.customHeightMm / 25.4) * 96),
          }
        : PAPER_DIMENSIONS_PX[settings.pageSize];
    const pageUnitH = settings.orientation === 'portrait' ? baseSize.h : baseSize.w;

    // MS Word-style block pagination: push blocks that cross Footer+Gap+Header reserved zone onto next page
    let trailingPageBreak = false;
    if (settings.viewMode === 'print') {
      const collectBlocks = (root: HTMLElement): HTMLElement[] => {
        const out: HTMLElement[] = [];
        Array.from(root.children).forEach((child) => {
          const elChild = child as HTMLElement;
          if (
            (elChild.tagName === 'DIV' || elChild.tagName === 'SECTION' || elChild.tagName === 'ARTICLE') &&
            !elChild.dataset.pageBreak &&
            !elChild.classList.contains('cusc-page-break') &&
            !elChild.classList.contains('cusc-shape') &&
            elChild.querySelector('p, h1, h2, h3, h4, h5, h6, table, ul, ol, blockquote, hr, [data-page-break="true"]')
          ) {
            out.push(...collectBlocks(elChild));
          } else {
            out.push(elChild);
          }
        });
        return out;
      };

      const blocks = collectBlocks(el);
      blocks.forEach((b) => {
        if (b.dataset.pagePush) {
          b.style.marginTop = '';
          delete b.dataset.pagePush;
        }
      });
      const footerReserve = 68;
      const headerReserve = 72;
      let forceNextPage = false;
      for (const b of blocks) {
        const isBreak =
          b.dataset.pageBreak === 'true' ||
          b.classList.contains('cusc-page-break') ||
          b.style.pageBreakAfter === 'always' ||
          b.style.breakAfter === 'page' ||
          Boolean(b.querySelector('.cusc-page-break, [data-page-break="true"]'));

        const top = b.offsetTop;
        const bottom = top + b.offsetHeight;
        const pageIdx = Math.floor(top / pageUnitH);
        const pageEnd = (pageIdx + 1) * pageUnitH;
        const safeBottom = pageEnd - footerReserve;

        if (forceNextPage) {
          const nextContentStart = pageEnd + headerReserve;
          const pushPx = Math.max(0, nextContentStart - top);
          if (pushPx > 0) {
            b.style.marginTop = `${pushPx}px`;
            b.dataset.pagePush = '1';
          }
          forceNextPage = false;
        } else if (
          bottom > safeBottom &&
          (b.offsetHeight < pageUnitH - footerReserve - headerReserve || top > pageEnd - 220)
        ) {
          const nextContentStart = pageEnd + headerReserve;
          const pushPx = Math.max(0, nextContentStart - top);
          if (pushPx > 0) {
            b.style.marginTop = `${pushPx}px`;
            b.dataset.pagePush = '1';
          }
        }

        if (isBreak) {
          forceNextPage = true;
        }
      }
      trailingPageBreak = forceNextPage;
    }

    const pages = Math.max(1, Math.ceil((el.scrollHeight + (trailingPageBreak ? pageUnitH : 0)) / pageUnitH));

    setWordStats({ pages, words, chars, charsNoSpace, paragraphs });
    onStatsChange(
      `Page ${Math.min(currentPage, pages)} / ${pages} | ${settings.pageSize} ${settings.orientation === 'portrait' ? 'Portrait' : 'Landscape'} | Words: ${words} | Zoom: ${settings.zoom}%`
    );

    const foundHeadings: HeadingNode[] = [];
    el.querySelectorAll('h1, h2, h3').forEach((node, idx) => {
      const hid = `cusc-h-${idx}`;
      node.setAttribute('id', hid);
      const label = (node.textContent || '').trim();
      if (label) foundHeadings.push({ id: hid, text: label, level: node.tagName });
    });
    setHeadings(foundHeadings);
  };

  useEffect(() => {
    refreshHeadingsAndStats();
  }, [settings.zoom, settings.orientation, settings.pageSize, settings.customWidthMm, settings.customHeightMm, settings.viewMode, currentPage]);

  const exportDocx = async () => {
    const el = editorRef.current;
    if (!el) return;
    const blocks = Array.from(el.children);
    const children: (Paragraph | Table)[] = (blocks.length > 0 ? blocks : [el]).map((node) => {
      if (node.tagName === 'TABLE') {
        const rows = Array.from(node.querySelectorAll('tr')).map(
          (tr) =>
            new TableRow({
              children: Array.from(tr.querySelectorAll('th, td')).map(
                (cell) =>
                  new TableCell({
                    children: [new Paragraph({ children: [new TextRun((cell.textContent || '').trim())] })],
                  })
              ),
            })
        );
        return new Table({ width: { size: 100, type: WidthType.PERCENTAGE }, rows });
      }
      const tag = node.tagName;
      const text = (node.textContent || '').trim();
      const heading =
        tag === 'H1'
          ? HeadingLevel.HEADING_1
          : tag === 'H2'
          ? HeadingLevel.HEADING_2
          : tag === 'H3'
          ? HeadingLevel.HEADING_3
          : undefined;
      return new Paragraph({
        heading,
        children: [new TextRun(text)],
      });
    });

    const doc = new Document({ sections: [{ children }] });
    const blob = await Packer.toBlob(doc);
    if (isNativeDesktop()) {
      const buf = await blob.arrayBuffer();
      const bytes = new Uint8Array(buf);
      let bin = '';
      for (let i = 0; i < bytes.length; i++) bin += String.fromCharCode(bytes[i]);
      const savedPath = await nativeSaveFile(`${docTitle.replace(/\.docx$/i, '')}.docx`, btoa(bin));
      if (savedPath) {
        onStatsChange(`Saved: ${savedPath}`);
        onSaved?.();
      }
      return;
    }
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${docTitle.replace(/\.docx$/i, '')}.docx`;
    a.click();
    URL.revokeObjectURL(url);
    onSaved?.();
  };

  const openDocxBuffer = async (arrayBuffer: ArrayBuffer) => {
    const result = await mammoth.convertToHtml(
      { arrayBuffer },
      {
        styleMap: [
          "p[style-name='Title'] => h1:fresh",
          "p[style-name='Subtitle'] => h2:fresh",
        ],
      }
    );
    if (editorRef.current) {
      editorRef.current.innerHTML = result.value || '<p></p>';
      editorRef.current.querySelectorAll('table').forEach((tbl) => {
        tbl.removeAttribute('width');
        tbl.style.width = '100%';
        tbl.style.tableLayout = 'fixed';
        tbl.style.borderCollapse = 'collapse';
        tbl.querySelectorAll('td, th').forEach((cell) => {
          const c = cell as HTMLElement;
          c.removeAttribute('width');
          if (!c.style.border) c.style.border = '1px solid #8a8a8a';
        });
      });
      pushHistory();
      window.setTimeout(() => refreshHeadingsAndStats(), 60);
      refreshHeadingsAndStats();
    }
  };

  const openDocxFile = async (file: File) => {
    await openDocxBuffer(await file.arrayBuffer());
  };

  const handleInsertImage = (file: File) => {
    const reader = new FileReader();
    reader.onload = () => {
      if (typeof reader.result === 'string') {
        editorRef.current?.focus();
        document.execCommand('insertHTML', false, `<p><img src="${reader.result}" alt="${file.name}" /></p>`);
        refreshHeadingsAndStats();
      }
    };
    reader.readAsDataURL(file);
  };

  const handleReplaceAll = () => {
    if (!findText || !editorRef.current) return;
    const html = editorRef.current.innerHTML;
    const escaped = findText.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    editorRef.current.innerHTML = html.replace(new RegExp(escaped, 'g'), replaceText);
    refreshHeadingsAndStats();
    onDirty?.();
  };

  useImperativeHandle(ref, () => ({
    openDocxFile,
    openDocxBuffer,
    execCommand: (cmd: string, value?: string) => {
      const el = editorRef.current;
      if (!el) return;

      switch (cmd) {
        case 'undo':
          performUndo();
          return;
        case 'redo':
          performRedo();
          return;
        case 'showHelpModal':
          setShowHelpModal(true);
          return;
        case 'insertFormField': {
          restoreSelection();
          const html =
            value === 'checkbox'
              ? '<label style="display:inline-flex;align-items:center;gap:4px;margin:0 6px;"><input type="checkbox" /> <span>Lựa chá»n</span></label>'
              : value === 'date'
              ? '<input type="date" style="border:1px solid #888;border-radius:4px;padding:2px 6px;margin:0 4px;" />'
              : value === 'signature'
              ? '<div style="margin:18px 0;width:240px;border-top:1px solid #333;padding-top:4px;font-size:12px;">Chữ ký / Signature</div>'
              : '<span style="display:inline-block;min-width:140px;border-bottom:1.5px solid #185abd;background:#f4f8fd;padding:2px 6px;">[Nhập nội dung]</span>';
          document.execCommand('insertHTML', false, html);
          pushHistory();
      window.setTimeout(() => refreshHeadingsAndStats(), 60);
          onDirty?.();
          return;
        }
        case 'saveDocx':
          void exportDocx();
          return;
        case 'openFontDialog':
          openWordDetailDialog('font');
          return;
        case 'openParagraphDialog':
          openWordDetailDialog('paragraph');
          return;
        case 'openPageSetupDialog':
          openWordDetailDialog('pageSetup');
          return;
        case 'openPrintDialog':
          refreshHeadingsAndStats();
          setPrintSize(settings.pageSize);
          setPrintOrientation(settings.orientation);
          setPrintMargins(settings.margins === 'moderate' ? 'normal' : settings.margins);
          setPrintPreviewPage(Math.min(currentPage, wordStats.pages));
          setShowPrintModal(true);
          if (isNativeDesktop()) {
            void nativeGetPrinters().then((res) => {
              setPrinters(res.printers);
              if (!selectedPrinter && res.defaultPrinter) setSelectedPrinter(res.defaultPrinter);
            }).catch(() => {});
          }
          return;
        case 'exportPdf': {
          executePrintOrPdf('pdf');
          return;
        }
        case 'openFile':
          if (isNativeDesktop()) {
            void nativeOpenFile('Word Documents (*.docx)|*.docx').then((res) => {
              if (res) {
                const bin = atob(res.base64);
                const bytes = new Uint8Array(bin.length);
                for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
                void openDocxBuffer(bytes.buffer);
              }
            });
            return;
          }
          fileInputRef.current?.click();
          return;
        case 'insertImage':
          imageInputRef.current?.click();
          return;
        case 'toggleFindReplace':
          setShowFindReplace((v) => !v);
          return;
        case 'toggleSymbolBar':
          setShowSymbolBar((v) => !v);
          return;
        case 'showWordCount':
          refreshHeadingsAndStats();
          setShowWordCountModal(true);
          return;
        case 'toggleRuler':
          setSettings((s) => ({ ...s, showRuler: !s.showRuler }));
          return;
        case 'toggleNavPane':
          refreshHeadingsAndStats();
          setSettings((s) => ({ ...s, showNavPane: !s.showNavPane }));
          return;
        case 'toggleHeaderFooter':
          setSettings((s) => ({ ...s, showHeaderFooter: !s.showHeaderFooter }));
          return;
        case 'openHeaderFooterModal':
          setShowHeaderFooterModal(true);
          return;
        case 'togglePageGuides':
          setSettings((s) => ({ ...s, showPageGuides: !s.showPageGuides }));
          return;
        case 'setViewMode':
          if (value) setSettings((s) => ({ ...s, viewMode: value as WordViewMode }));
          return;
        case 'toggleReadMode':
          setSettings((s) => ({ ...s, viewMode: s.viewMode === 'read' ? 'print' : 'read' }));
          return;
        case 'setPrintLayout':
          setSettings((s) => ({ ...s, viewMode: 'print' }));
          return;
        case 'zoom':
          if (value) {
            setZoomPreset(Number(value) === 100 ? 'actual' : 'custom');
            setSettings((s) => ({ ...s, zoom: Number(value) }));
          }
          return;
        case 'zoomActual':
          applyZoomPreset('actual');
          return;
        case 'zoomFitPage':
          applyZoomPreset('fit-page');
          return;
        case 'zoomPageWidth':
          applyZoomPreset('page-width');
          return;
        case 'zoomMultiPage':
          applyZoomPreset('multi-page');
          return;
        case 'setMargins':
          if (value) setSettings((s) => ({ ...s, margins: value as WordPageSettings['margins'] }));
          return;
        case 'setPaperSize':
          if (value === 'Custom') {
            setShowCustomPaperModal(true);
          } else if (value) {
            setSettings((s) => ({ ...s, pageSize: value as PaperSizeKey }));
          }
          return;
        case 'setOrientation':
          if (value === 'portrait' || value === 'landscape') {
            setSettings((s) => ({ ...s, orientation: value }));
          }
          return;
        case 'toggleOrientation':
          setSettings((s) => ({ ...s, orientation: s.orientation === 'portrait' ? 'landscape' : 'portrait' }));
          return;
        case 'setColumns':
          if (value) setSettings((s) => ({ ...s, columns: Number(value) as 1 | 2 | 3 }));
          return;
        case 'setPageColor':
          if (value) setSettings((s) => ({ ...s, pageColor: value }));
          return;
        case 'applyDocTheme':
          el.style.fontFamily = value === 'serif' ? 'Georgia, Times New Roman, serif' : 'Calibri, Segoe UI, sans-serif';
          return;
        case 'cycleLineSpacing':
          setLineSpacing((prev) => (prev === 1 ? 1.15 : prev === 1.15 ? 1.5 : prev === 1.5 ? 2 : 1));
          return;
        case 'growFont': {
          const cur = Number(document.queryCommandValue('fontSize') || 3);
          document.execCommand('fontSize', false, String(Math.min(7, cur + 1)));
          return;
        }
        case 'shrinkFont': {
          const cur = Number(document.queryCommandValue('fontSize') || 3);
          document.execCommand('fontSize', false, String(Math.max(1, cur - 1)));
          return;
        }
        case 'formatPainter':
          if (!copiedStyle) {
            setCopiedStyle({
              fontName: document.queryCommandValue('fontName') || 'Calibri',
              fontSize: document.queryCommandValue('fontSize') || '3',
              bold: document.queryCommandState('bold'),
              italic: document.queryCommandState('italic'),
              underline: document.queryCommandState('underline'),
              foreColor: document.queryCommandValue('foreColor') || '#1f1f1f',
            });
            onFormatPainterChange?.(true);
          } else {
            applyCopiedStyleToSelection();
          }
          return;
        case 'insertTable': {
          const [cols, rows] = (value || '3x3').split('x').map(Number);
          const header = `<tr>${Array.from({ length: cols }, (_, i) => `<th>Cột ${i + 1}</th>`).join('')}</tr>`;
          const body = Array.from(
            { length: Math.max(1, rows - 1) },
            () => `<tr>${Array.from({ length: cols }, () => '<td>&nbsp;</td>').join('')}</tr>`
          ).join('');
          el.focus();
          document.execCommand('insertHTML', false, `<table>${header}${body}</table><p></p>`);
          refreshHeadingsAndStats();
          return;
        }
        case 'insertCoverPage':
          el.focus();
          document.execCommand(
            'insertHTML',
            false,
            `<div style="padding:48px 24px;border-bottom:3px solid #185abd;margin-bottom:24px;">
              <h1 style="font-size:32px;color:#185abd;margin:0;">TIÊU ÄỀ BÃO CÃO</h1>
              <p style="font-size:16px;color:#555;">Phụ đề tài liệu — CUSC OFFICE</p>
              <p style="font-size:13px;color:#777;">Ngày lập: ${new Date().toLocaleDateString('vi-VN')}</p>
            </div>`
          );
          refreshHeadingsAndStats();
          return;
        case 'insertPageBreak':
          insertPageBreak();
          return;
        case 'insertLink': {
          const url = window.prompt('Nhập đường dẫn URL:', 'https://');
          if (url) {
            el.focus();
            document.execCommand('createLink', false, url);
          }
          return;
        }
        case 'insertTextBox':
          el.focus();
          document.execCommand(
            'insertHTML',
            false,
            '<div style="border:1.5px solid #185abd;background:#f4f8fd;padding:12px 16px;border-radius:6px;margin:10px 0;"><strong>Ghi chú:</strong> Nhập nội dung hộp văn bản...</div><p></p>'
          );
          return;
        case 'insertDateTime':
          el.focus();
          document.execCommand('insertText', false, new Date().toLocaleString('vi-VN'));
          return;
        case 'insertTOC': {
          refreshHeadingsAndStats();
          const items = headings.map((h) => `<li>${h.level}: ${h.text}</li>`).join('');
          el.focus();
          document.execCommand(
            'insertHTML',
            false,
            `<div style="background:#f8f9fa;border:1px solid #dcdcdc;padding:12px 16px;border-radius:6px;margin-bottom:16px;">
              <strong>MỤC LỤC (Table of Contents)</strong>
              <ul style="margin:6px 0 0 18px;">${items || '<li>Chưa có Heading 1/2/3</li>'}</ul>
            </div><p></p>`
          );
          return;
        }
        case 'insertFootnote':
          el.focus();
          document.execCommand('insertHTML', false, '<sup>[1]</sup>');
          return;
        case 'insertComment':
          el.focus();
          document.execCommand('insertHTML', false, '<span style="background:#fff3cd;border-bottom:2px solid #d97706;padding:0 3px;">[Nhận xét: ...]</span>');
          return;
        case 'readAloud':
          if ('speechSynthesis' in window) {
            window.speechSynthesis.cancel();
            const utter = new SpeechSynthesisUtterance(el.innerText);
            utter.lang = 'vi-VN';
            window.speechSynthesis.speak(utter);
          }
          return;
        case 'stopReadAloud':
          if ('speechSynthesis' in window) window.speechSynthesis.cancel();
          return;
        case 'toggleCase': {
          const sel = window.getSelection();
          if (sel && sel.toString().length > 0) {
            const txt = sel.toString();
            const next = txt === txt.toUpperCase() ? txt.toLowerCase() : txt.toUpperCase();
            document.execCommand('insertText', false, next);
          }
          return;
        }
        case 'toggleParaBorder':
          el.focus();
          document.execCommand(
            'insertHTML',
            false,
            '<div style="border:1px solid #185abd;padding:8px 12px;margin:8px 0;border-radius:4px;">Äoạn văn có khung viá»n...</div>'
          );
          return;
        case 'toggleFormattingMarks':
          el.classList.toggle('cusc-show-marks');
          return;
        case 'insertShape':
          el.focus();
          document.execCommand(
            'insertHTML',
            false,
            '<div class="cusc-shape" style="display:inline-block;padding:12px 24px;background:#e8f1fb;border:2px solid #185abd;border-radius:8px;margin:8px 0;font-weight:600;color:#103f91;">Shape Box</div><p></p>'
          );
          return;
        case 'paraShading': {
          const sel = window.getSelection();
          const anchor = sel?.anchorNode;
          const block = (anchor instanceof Element ? anchor : anchor?.parentElement)?.closest('p, h1, h2, h3, div, blockquote') as HTMLElement | null;
          if (block && el.contains(block) && block !== el && value) {
            block.style.backgroundColor = value;
          } else if (value) {
            el.focus();
            document.execCommand('hiliteColor', false, value);
          }
          return;
        }
        case 'tableAddRowAbove':
        case 'tableAddRowBelow': {
          const cell = activeCellRef.current;
          const row = cell?.closest('tr');
          const tbl = cell?.closest('table');
          if (row && tbl) {
            const newRow = row.cloneNode(true) as HTMLTableRowElement;
            newRow.querySelectorAll('td, th').forEach((c) => (c.innerHTML = '&nbsp;'));
            if (cmd === 'tableAddRowAbove') row.parentNode?.insertBefore(newRow, row);
            else row.parentNode?.insertBefore(newRow, row.nextSibling);
            onDirty?.();
          }
          return;
        }
        case 'tableAddColRight': {
          const cell = activeCellRef.current;
          const tbl = cell?.closest('table');
          if (cell && tbl) {
            const idx = cell.cellIndex;
            tbl.querySelectorAll('tr').forEach((tr) => {
              const newCell = tr.insertCell(idx + 1);
              newCell.innerHTML = '&nbsp;';
              newCell.style.border = '1px solid #8a8a8a';
            });
            onDirty?.();
          }
          return;
        }
        case 'tableDelRow': {
          const row = activeCellRef.current?.closest('tr');
          if (row) {
            row.remove();
            onContextChange?.('none');
            onDirty?.();
          }
          return;
        }
        case 'tableDelete': {
          const tbl = activeCellRef.current?.closest('table');
          if (tbl) {
            tbl.remove();
            activeCellRef.current = null;
            onContextChange?.('none');
            onDirty?.();
          }
          return;
        }
        case 'tableCellBg':
          if (activeCellRef.current && value) {
            activeCellRef.current.style.backgroundColor = value;
            onDirty?.();
          }
          return;
        case 'tableToggleBorders': {
          const tbl = activeCellRef.current?.closest('table');
          if (tbl) {
            tbl.querySelectorAll('td, th').forEach((c) => {
              const ce = c as HTMLElement;
              ce.style.border = ce.style.border === 'none' ? '1px solid #8a8a8a' : 'none';
            });
            onDirty?.();
          }
          return;
        }
        case 'imageResize':
          if (activeImgRef.current && value) {
            activeImgRef.current.style.width = value;
            const r = activeImgRef.current.getBoundingClientRect();
            setImgRect({ left: r.left, top: r.top, width: r.width, height: r.height });
            pushHistory();
      window.setTimeout(() => refreshHeadingsAndStats(), 60);
            onDirty?.();
          }
          return;
        case 'imageToggleCrop':
          if (showCropBar) applyRealCrop(cropInset);
          setShowCropBar((v) => !v);
          return;
        case 'imageToggleMixer':
          setShowMixer((v) => !v);
          return;
        case 'imageAdjust':
          if (activeImgRef.current && value) {
            const img = activeImgRef.current;
            const next = { ...imgMixer };
            if (value === 'bright+') next.brightness = Math.min(100, next.brightness + 15);
            if (value === 'bright-') next.brightness = Math.max(-100, next.brightness - 15);
            if (value === 'contrast+') next.contrast = Math.min(100, next.contrast + 15);
            if (value === 'contrast-') next.contrast = Math.max(-100, next.contrast - 15);
            if (value === 'reset') {
              next.brightness = 0;
              next.contrast = 0;
              next.saturate = 0;
              img.style.clipPath = '';
              setCropInset({ top: 0, right: 0, bottom: 0, left: 0 });
            }
            setImgMixer(next);
            img.style.filter = `brightness(${100 + next.brightness}%) contrast(${100 + next.contrast}%) saturate(${100 + next.saturate}%)`;
            pushHistory();
      window.setTimeout(() => refreshHeadingsAndStats(), 60);
            onDirty?.();
          }
          return;
        case 'imageRotate':
          if (activeImgRef.current) {
            const cur = Number(activeImgRef.current.dataset.rot || '0');
            const next = (cur + 90) % 360;
            activeImgRef.current.dataset.rot = String(next);
            const flip = activeImgRef.current.dataset.flip === '1' ? ' scaleX(-1)' : '';
            activeImgRef.current.style.transform = `rotate(${next}deg)${flip}`;
            onDirty?.();
          }
          return;
        case 'imageFlip':
          if (activeImgRef.current) {
            const nextFlip = activeImgRef.current.dataset.flip === '1' ? '0' : '1';
            activeImgRef.current.dataset.flip = nextFlip;
            const rot = activeImgRef.current.dataset.rot || '0';
            activeImgRef.current.style.transform = `rotate(${rot}deg)${nextFlip === '1' ? ' scaleX(-1)' : ''}`;
            onDirty?.();
          }
          return;
        case 'imageAlign':
          if (activeImgRef.current && value) {
            activeImgRef.current.style.float = 'none';
            activeImgRef.current.style.display = 'block';
            activeImgRef.current.style.margin = value === 'center' ? '8px auto' : value === 'right' ? '8px 0 8px auto' : '8px auto 8px 0';
            onDirty?.();
          }
          return;
        case 'imageWrap':
          if (activeImgRef.current && value) {
            activeImgRef.current.style.display = 'inline-block';
            activeImgRef.current.style.float = value;
            activeImgRef.current.style.margin = value === 'left' ? '4px 14px 8px 0' : '4px 0 8px 14px';
            onDirty?.();
          }
          return;
        case 'imageToggleBorder':
          if (activeImgRef.current) {
            activeImgRef.current.style.border = activeImgRef.current.style.border ? '' : '2px solid #185abd';
            onDirty?.();
          }
          return;
        case 'imageToggleShadow':
          if (activeImgRef.current) {
            activeImgRef.current.style.boxShadow = activeImgRef.current.style.boxShadow ? '' : '0 6px 18px rgba(0,0,0,0.22)';
            onDirty?.();
          }
          return;
        case 'imageToggleRound':
          if (activeImgRef.current) {
            activeImgRef.current.style.borderRadius = activeImgRef.current.style.borderRadius === '14px' ? '4px' : '14px';
            onDirty?.();
          }
          return;
        case 'imageToggleGray':
          if (activeImgRef.current) {
            activeImgRef.current.style.filter = activeImgRef.current.style.filter ? '' : 'grayscale(100%)';
            onDirty?.();
          }
          return;
        case 'imageDelete':
          if (activeImgRef.current) {
            activeImgRef.current.remove();
            activeImgRef.current = null;
            setImgFloatPos(null);
            onContextChange?.('none');
            onDirty?.();
          }
          return;
        case 'shapeFill':
          if (activeShapeRef.current && value) {
            activeShapeRef.current.style.backgroundColor = value;
            onDirty?.();
          }
          return;
        case 'shapeDelete':
          if (activeShapeRef.current) {
            activeShapeRef.current.remove();
            activeShapeRef.current = null;
            onContextChange?.('none');
            onDirty?.();
          }
          return;
        case 'insertChartPlaceholder':
          el.focus();
          document.execCommand(
            'insertHTML',
            false,
            '<div style="border:1px solid #d0d0d0;background:#fafafa;padding:14px;border-radius:6px;margin:10px 0;"><strong>📊 Biểu đồ (Chart)</strong><div style="display:flex;gap:8px;align-items:flex-end;height:60px;margin-top:8px;"><div style="width:28px;height:35%;background:#185abd"></div><div style="width:28px;height:70%;background:#107c41"></div><div style="width:28px;height:55%;background:#c43e1c"></div><div style="width:28px;height:90%;background:#0f6cbd"></div></div></div><p></p>'
          );
          return;
        case 'insertBookmark':
          el.focus();
          document.execCommand('insertHTML', false, '<span style="color:#185abd;font-weight:600;">🔖[Bookmark]</span>');
          return;
        case 'insertEquation':
          el.focus();
          document.execCommand(
            'insertHTML',
            false,
            '<span style="font-family:Cambria Math, Georgia, serif;font-style:italic;background:#f7f7f7;padding:2px 6px;border-radius:4px;">x² + y² = r²</span>'
          );
          return;
        case 'toggleWatermark':
          setShowWatermark((v) => !v);
          return;
        case 'togglePageBorder':
          setShowPageBorder((v) => !v);
          return;
        case 'insertCitation':
          el.focus();
          document.execCommand('insertText', false, '(CUSC Software, 2024)');
          return;
        case 'insertCaption':
          el.focus();
          document.execCommand('insertHTML', false, '<p style="font-size:12px;font-style:italic;color:#555;">Hình 1: Minh há»a tài liệu CUSC-OFFICE</p>');
          return;
        case 'toggleSpellCheck':
          setSpellCheck((v) => !v);
          return;
        case 'hideSpellErrors':
          setSpellCheck(false);
          return;
        case 'toggleTrackChanges':
          setTrackChanges((v) => !v);
          return;
        case 'noop':
          return;
        default:
          restoreSelection();
          document.execCommand(cmd, false, value);
          saveSelection();
          detectSelectionFormat();
          pushHistory();
      window.setTimeout(() => refreshHeadingsAndStats(), 60);
          refreshHeadingsAndStats();
          onDirty?.();
      }
    },
  }));

  const basePaper =
    settings.pageSize === 'Custom'
      ? {
          w: Math.max(300, Math.round((settings.customWidthMm / 25.4) * 96)),
          h: Math.max(300, Math.round((settings.customHeightMm / 25.4) * 96)),
        }
      : PAPER_DIMENSIONS_PX[settings.pageSize];
  const pageWidth = settings.orientation === 'portrait' ? basePaper.w : basePaper.h;
  const pageMinHeight = settings.orientation === 'portrait' ? basePaper.h : basePaper.w;
  const isReadMode = settings.viewMode === 'read';
  const scrollWrapRef = useRef<HTMLDivElement>(null);

  const formatPageNum = (pageNum: number, total: number) => {
    if (settings.pageNumberFormat === 'none') return '';
    if (settings.pageNumberFormat === 'number') return String(pageNum);
    if (settings.pageNumberFormat === 'page_x') return lang === 'vi' ? `Trang ${pageNum}` : `Page ${pageNum}`;
    return lang === 'vi' ? `Trang ${pageNum} / ${total}` : `Page ${pageNum} of ${total}`;
  };

  const applyZoomPreset = (mode: 'actual' | 'fit-page' | 'page-width' | 'multi-page' | 'book') => {
    setZoomPreset(mode);
    if (mode === 'actual') {
      setSettings((s) => ({ ...s, viewMode: 'print', zoom: 100 }));
      return;
    }
    const wrap = scrollWrapRef.current;
    const wrapW = wrap?.clientWidth || 1000;
    const wrapH = wrap?.clientHeight || 700;
    if (mode === 'fit-page') {
      const z = Math.max(40, Math.min(150, Math.floor(Math.min((wrapH - 48) / pageMinHeight, (wrapW - 72) / pageWidth) * 100)));
      setSettings((s) => ({ ...s, viewMode: 'print', zoom: z }));
    } else if (mode === 'page-width') {
      const z = Math.max(50, Math.min(200, Math.floor(((wrapW - 84) / pageWidth) * 100)));
      setSettings((s) => ({ ...s, viewMode: 'print', zoom: z }));
    } else if (mode === 'multi-page' || mode === 'book') {
      const z = Math.max(40, Math.min(85, Math.floor(((wrapW - 96) / (pageWidth * 2 + 28)) * 100)));
      setSettings((s) => ({ ...s, viewMode: 'print', zoom: z }));
    }
  };

  const jumpToPage = (targetPage: number) => {
    const p = Math.max(1, Math.min(wordStats.pages, targetPage));
    setCurrentPage(p);
    scrollWrapRef.current?.scrollTo({ top: (p - 1) * pageMinHeight, behavior: 'smooth' });
  };

  const insertPageBreak = () => {
    const el = editorRef.current;
    if (!el) return;
    el.focus();
    restoreSelection();

    const breakEl = document.createElement('div');
    breakEl.className = 'cusc-page-break';
    breakEl.setAttribute('data-page-break', 'true');
    breakEl.setAttribute('contenteditable', 'false');
    breakEl.style.cssText =
      'height:2px;margin:8px 0;border:none;border-top:1px dashed #cbd5e1;page-break-after:always;break-after:page;';

    const nextPara = document.createElement('p');
    nextPara.innerHTML = '<br>';

    const sel = window.getSelection();
    let inserted = false;
    if (sel && sel.rangeCount > 0) {
      const range = sel.getRangeAt(0);
      if (el.contains(range.commonAncestorContainer)) {
        let anchorBlock: Node | null = range.commonAncestorContainer;
        while (anchorBlock && anchorBlock.parentNode !== el) {
          anchorBlock = anchorBlock.parentNode;
        }
        if (anchorBlock && anchorBlock.parentNode === el) {
          const parent = anchorBlock.parentNode;
          const afterNode = anchorBlock.nextSibling;
          parent.insertBefore(breakEl, afterNode);
          parent.insertBefore(nextPara, breakEl.nextSibling);
          inserted = true;
        }
      }
    }
    if (!inserted) {
      el.appendChild(breakEl);
      el.appendChild(nextPara);
    }

    const newRange = document.createRange();
    newRange.setStart(nextPara, 0);
    newRange.collapse(true);
    sel?.removeAllRanges();
    sel?.addRange(newRange);
    saveSelection();

    refreshHeadingsAndStats();
    onDirty?.();
    pushHistory();
  };

  const getHeaderForPage = (pageNum: number) => (repeatHF ? headerText : sectionHeaders[pageNum] ?? '');
  const setHeaderForPage = (pageNum: number, val: string) => {
    if (repeatHF) setHeaderText(val);
    else setSectionHeaders((prev) => ({ ...prev, [pageNum]: val }));
  };
  const getFooterForPage = (pageNum: number) => (repeatHF ? footerText : sectionFooters[pageNum] ?? '');
  const setFooterForPage = (pageNum: number, val: string) => {
    if (repeatHF) setFooterText(val);
    else setSectionFooters((prev) => ({ ...prev, [pageNum]: val }));
  };

  return (
    <div className="cusc-word-shell">
      <input
        ref={fileInputRef}
        type="file"
        accept=".docx"
        style={{ display: 'none' }}
        onChange={(e) => {
          const f = e.target.files?.[0];
          if (f) void openDocxFile(f);
        }}
      />
      <input
        ref={imageInputRef}
        type="file"
        accept="image/*"
        style={{ display: 'none' }}
        onChange={(e) => {
          const f = e.target.files?.[0];
          if (f) handleInsertImage(f);
        }}
      />

      {settings.showNavPane && !isReadMode && (
        <aside className="cusc-word-nav">
          <h4>{t('word.navTitle')}</h4>
          {headings.length === 0 ? (
            <div style={{ fontSize: 12, color: '#777' }}>{t('word.navEmpty')}</div>
          ) : (
            headings.map((h) => (
              <button
                key={h.id}
                className="cusc-word-nav-item"
                style={{ paddingLeft: h.level === 'H1' ? 8 : h.level === 'H2' ? 18 : 28 }}
                onClick={() => document.getElementById(h.id)?.scrollIntoView({ behavior: 'smooth', block: 'center' })}
              >
                {h.text}
              </button>
            ))
          )}
        </aside>
      )}

      <div className="cusc-word-main">
        {showFindReplace && (
          <div className="cusc-word-subbar">
            <strong>{t('cmd.find')}:</strong>
            <input placeholder={t('word.find')} value={findText} onChange={(e) => setFindText(e.target.value)} />
            <input placeholder={t('word.replace')} value={replaceText} onChange={(e) => setReplaceText(e.target.value)} />
            <button className="cusc-btn primary" onClick={handleReplaceAll}>
              {t('word.replaceAll')}
            </button>
            <button className="cusc-btn" onClick={() => setShowFindReplace(false)}>
              {t('word.close')}
            </button>
          </div>
        )}

        {showSymbolBar && (
          <div className="cusc-word-subbar">
            <strong>{t('word.symbols')}</strong>
            {SYMBOLS.map((sym) => (
              <button
                key={sym}
                className="cusc-btn compact"
                onClick={() => {
                  editorRef.current?.focus();
                  document.execCommand('insertText', false, sym);
                  refreshHeadingsAndStats();
                }}
              >
                {sym}
              </button>
            ))}
            <button className="cusc-btn" onClick={() => setShowSymbolBar(false)}>
              {t('word.close')}
            </button>
          </div>
        )}

        {settings.showRuler && !isReadMode && settings.viewMode !== 'web' && (
          <div className="cusc-word-ruler">
            <span>
              {settings.orientation === 'portrait'
                ? '| 1 · 2 · 3 · 4 · 5 · 6 · 7 · 8 · 9 · 10 · 11 · 12 · 13 · 14 · 15 · 16 · 17 · 18 cm |'
                : '| 1 · 2 · 3 · 4 · 5 · 6 · 7 · 8 · 9 · 10 · 11 · 12 · 13 · 14 · 15 · 16 · 17 · 18 · 19 · 20 · 21 · 22 · 23 · 24 · 25 · 26 cm |'}
            </span>
          </div>
        )}

        <div ref={scrollWrapRef} className="cusc-word-scroll" style={{ background: isReadMode ? '#2b2b2b' : undefined, gap: 10, flexWrap: (zoomPreset === 'multi-page' || zoomPreset === 'book') && settings.viewMode === 'print' ? 'wrap' : 'nowrap' }}>
          {(zoomPreset === 'multi-page' || zoomPreset === 'book') && settings.viewMode === 'print' && (
            <div
              style={{
                width: '100%',
                display: 'flex',
                flexWrap: 'wrap',
                justifyContent: 'center',
                alignItems: 'flex-start',
                gap: zoomPreset === 'book' ? 4 : 18,
                paddingBottom: 24,
              }}
            >
              {Array.from({ length: wordStats.pages }, (_, idx) => {
                const pageNum = idx + 1;
                const scale = settings.zoom / 100;
                const scaledW = Math.round(pageWidth * scale);
                const scaledH = Math.round(pageMinHeight * scale);
                const hideOnFirst = pageNum === 1 && settings.differentFirstPage;
                const numLabel = hideOnFirst ? '' : formatPageNum(pageNum, wordStats.pages);
                const pageHeaderVal = getHeaderForPage(pageNum);
                const pageFooterVal = getFooterForPage(pageNum);
                const sheetBg = isReadMode ? '#fdf8ee' : settings.pageColor;
                const htmlSnapshot = editorRef.current?.innerHTML || '';
                return (
                  <div
                    key={`mp-page-${pageNum}`}
                    onClick={() => setCurrentPage(pageNum)}
                    onDoubleClick={() => {
                      setCurrentPage(pageNum);
                      setZoomPreset('actual');
                      setSettings((s) => ({ ...s, zoom: 100 }));
                      setTimeout(() => jumpToPage(pageNum), 40);
                    }}
                    title={
                      zoomPreset === 'book'
                        ? lang === 'vi'
                          ? `Trang ${pageNum} (Chế độ đọc sách)`
                          : `Page ${pageNum} (Book view - Read only)`
                        : lang === 'vi'
                        ? `Trang ${pageNum} — Nhấp để sửa trực tiếp`
                        : `Page ${pageNum} — Click to edit`
                    }
                    style={{
                      width: scaledW,
                      height: scaledH,
                      position: 'relative',
                      background: sheetBg,
                      boxShadow: '0 2px 10px rgba(0,0,0,0.14)',
                      border: pageNum === currentPage ? '2px solid #185abd' : '1px solid #cbd5e1',
                      overflow: 'hidden',
                      cursor: zoomPreset === 'book' ? 'default' : 'text',
                      flexShrink: 0,
                    }}
                  >
                    <div
                      style={{
                        width: pageWidth,
                        height: pageMinHeight,
                        transform: `scale(${scale})`,
                        transformOrigin: 'top left',
                        position: 'relative',
                        background: sheetBg,
                      }}
                    >
                      {settings.showPageGuides && (
                        <div
                          className="cusc-page-guides"
                          style={{
                            top: settings.margins === 'narrow' ? 36 : settings.margins === 'moderate' ? 56 : 72,
                            bottom: settings.margins === 'narrow' ? 36 : settings.margins === 'moderate' ? 56 : 72,
                            left: settings.margins === 'narrow' ? 36 : settings.margins === 'moderate' ? 56 : settings.margins === 'wide' ? 120 : 76,
                            right: settings.margins === 'narrow' ? 36 : settings.margins === 'moderate' ? 56 : settings.margins === 'wide' ? 120 : 76,
                          }}
                        />
                      )}
                      <div
                        style={{
                          position: 'absolute',
                          top: 52,
                          bottom: 58,
                          left: 0,
                          right: 0,
                          overflow: 'hidden',
                          pointerEvents: zoomPreset === 'book' || isReadMode ? 'none' : 'auto',
                        }}
                      >
                        <div
                          ref={(node) => {
                            if (node && document.activeElement !== node && node.innerHTML !== htmlSnapshot) {
                              node.innerHTML = htmlSnapshot;
                            }
                          }}
                          className="cusc-word-page"
                          contentEditable={zoomPreset !== 'book' && !isReadMode}
                          spellCheck={spellCheck}
                          suppressContentEditableWarning
                          onDoubleClick={(e) => e.stopPropagation()}
                          onInput={(e) => {
                            if (editorRef.current) {
                              editorRef.current.innerHTML = e.currentTarget.innerHTML;
                              onDirty?.();
                            }
                          }}
                          onBlur={() => {
                            refreshHeadingsAndStats();
                            pushHistory();
                          }}
                          style={{
                            padding: MARGIN_PX[settings.margins],
                            lineHeight: lineSpacing,
                            columnCount: settings.columns,
                            columnGap: '28px',
                            fontFamily: defaultOptions?.defaultFont || 'Calibri, Segoe UI, sans-serif',
                            marginTop: -(idx * pageMinHeight) - 52,
                            cursor: zoomPreset === 'book' || isReadMode ? 'default' : 'text',
                          }}
                        />
                      </div>
                      <div
                        style={{
                          position: 'absolute',
                          top: 0,
                          left: 0,
                          right: 0,
                          height: 52,
                          padding: '18px 72px 6px',
                          background: sheetBg,
                          display: 'flex',
                          alignItems: 'flex-end',
                          justifyContent: settings.pageNumberPosition === 'top-right' ? 'space-between' : 'flex-start',
                          fontSize: 11,
                          color: '#6b7280',
                        }}
                      >
                        {settings.showHeaderFooter && !hideOnFirst && <span>{pageHeaderVal}</span>}
                        {settings.showHeaderFooter && !hideOnFirst && settings.pageNumberPosition === 'top-right' && numLabel && <strong>{numLabel}</strong>}
                      </div>
                      <div
                        style={{
                          position: 'absolute',
                          bottom: 0,
                          left: 0,
                          right: 0,
                          height: 58,
                          padding: '6px 72px 14px',
                          background: sheetBg,
                          display: 'flex',
                          alignItems: 'flex-start',
                          justifyContent:
                            settings.pageNumberPosition === 'bottom-center'
                              ? 'center'
                              : settings.pageNumberPosition === 'bottom-left'
                              ? 'flex-start'
                              : 'space-between',
                          fontSize: 11,
                          color: '#6b7280',
                        }}
                      >
                        {settings.showHeaderFooter && !hideOnFirst && settings.pageNumberPosition === 'bottom-right' && <span>{pageFooterVal}</span>}
                        {settings.showHeaderFooter && !hideOnFirst && settings.pageNumberPosition !== 'top-right' && numLabel && <strong>{numLabel}</strong>}
                      </div>
                    </div>
                  </div>
                );
              })}
            </div>
          )}
          {settings.showRuler && !isReadMode && settings.viewMode !== 'web' && zoomPreset !== 'multi-page' && zoomPreset !== 'book' && (
            <div
              className="cusc-word-vruler"
              style={{
                width: 22,
                flexShrink: 0,
                display: 'flex',
                flexDirection: 'column',
                background: '#f5f5f5',
                border: '1px solid #d9d9d9',
                borderRadius: 2,
                userSelect: 'none',
                overflow: 'hidden',
                transform: `scale(${settings.zoom / 100})`,
                transformOrigin: 'top right',
              }}
            >
              {Array.from({ length: wordStats.pages }, (_, idx) => {
                const marginH = settings.margins === 'narrow' ? 36 : settings.margins === 'moderate' ? 56 : 72;
                const bodyH = Math.max(60, pageMinHeight - marginH * 2);
                const cmCount = Math.floor(pageMinHeight / 38);
                return (
                  <div
                    key={`vruler-${idx}`}
                    style={{
                      height: pageMinHeight,
                      position: 'relative',
                      borderBottom: idx < wordStats.pages - 1 ? '2px solid #cbd5e1' : 'none',
                      display: 'flex',
                      flexDirection: 'column',
                    }}
                  >
                    <div style={{ height: marginH, background: '#e2e8f0', borderBottom: '1px solid #cbd5e1' }} />
                    <div style={{ height: bodyH, background: '#ffffff', position: 'relative' }} />
                    <div style={{ height: marginH, background: '#e2e8f0', borderTop: '1px solid #cbd5e1' }} />
                    {Array.from({ length: cmCount }, (__, cmIdx) => (
                      <div
                        key={cmIdx}
                        style={{
                          position: 'absolute',
                          top: cmIdx * 38,
                          left: 0,
                          right: 0,
                          height: 12,
                          borderTop: '1px solid #94a3b8',
                          fontSize: 8.5,
                          color: '#64748b',
                          textAlign: 'center',
                          lineHeight: '11px',
                          pointerEvents: 'none',
                        }}
                      >
                        {cmIdx > 0 ? cmIdx : ''}
                      </div>
                    ))}
                  </div>
                );
              })}
            </div>
          )}
          <div
            className={`cusc-word-page-wrap ${settings.viewMode === 'web' ? 'view-web' : ''}`}
            onDoubleClick={(e) => {
              if (editingHF !== 'none') {
                const target = e.target as HTMLElement;
                if (!target.closest('.cusc-hf-zone')) {
                  setEditingHF('none');
                  setTimeout(() => editorRef.current?.focus(), 0);
                }
              }
            }}
            style={{
              width: settings.viewMode === 'web' ? '100%' : pageWidth,
              minHeight: settings.viewMode === 'print' ? wordStats.pages * pageMinHeight : undefined,
              backgroundColor: isReadMode ? '#fdf8ee' : settings.pageColor,
              transform: `scale(${settings.zoom / 100})`,
              position: (zoomPreset === 'multi-page' || zoomPreset === 'book') && settings.viewMode === 'print' ? 'fixed' : 'relative',
              left: (zoomPreset === 'multi-page' || zoomPreset === 'book') && settings.viewMode === 'print' ? -99999 : undefined,
              visibility: (zoomPreset === 'multi-page' || zoomPreset === 'book') && settings.viewMode === 'print' ? 'hidden' : 'visible',
              border: showPageBorder ? '4px double #185abd' : undefined,
            }}
          >
            {settings.showPageGuides && settings.viewMode === 'print' && (
              <div
                className="cusc-page-guides"
                style={{
                  top: settings.margins === 'narrow' ? 36 : settings.margins === 'moderate' ? 56 : 72,
                  bottom: settings.margins === 'narrow' ? 36 : settings.margins === 'moderate' ? 56 : 72,
                  left: settings.margins === 'narrow' ? 36 : settings.margins === 'moderate' ? 56 : settings.margins === 'wide' ? 120 : 76,
                  right: settings.margins === 'narrow' ? 36 : settings.margins === 'moderate' ? 56 : settings.margins === 'wide' ? 120 : 76,
                }}
              />
            )}
            {settings.viewMode === 'print' &&
              Array.from({ length: wordStats.pages }, (_, idx) => {
                const pageNum = idx + 1;
                const hideOnFirst = pageNum === 1 && settings.differentFirstPage;
                const numLabel = hideOnFirst ? '' : formatPageNum(pageNum, wordStats.pages);
                const pageTop = idx * pageMinHeight;
                const sheetBg = isReadMode ? '#fdf8ee' : settings.pageColor;
                const pageHeaderVal = getHeaderForPage(pageNum);
                const pageFooterVal = getFooterForPage(pageNum);
                return (
                  <React.Fragment key={`pg-chrome-${pageNum}`}>
                    {/* Opaque Header Zone */}
                    <div
                      className="cusc-hf-zone"
                      style={{
                        position: 'absolute',
                        top: pageTop,
                        left: 0,
                        right: 0,
                        height: 52,
                        padding: '18px 72px 6px',
                        background: sheetBg,
                        display: 'flex',
                        alignItems: 'flex-end',
                        justifyContent: settings.pageNumberPosition === 'top-right' ? 'space-between' : 'flex-start',
                        gap: 8,
                        fontSize: 11,
                        color: editingHF !== 'none' ? '#1e293b' : '#6b7280',
                        borderBottom: editingHF !== 'none' ? '1.5px dashed #2b579a' : 'none',
                        cursor: editingHF === 'header' ? 'text' : 'default',
                        zIndex: 5,
                      }}
                      title={lang === 'vi' ? 'Nhấp đúp để chỉnh Đầu trang (Header)' : 'Double-click to edit Header'}
                      onDoubleClick={(e) => {
                        e.stopPropagation();
                        setSettings((s) => ({ ...s, showHeaderFooter: true }));
                        setEditingHF('header');
                        setEditingHFPage(pageNum);
                      }}
                    >
                      {editingHF !== 'none' && pageNum === editingHFPage && (
                        <span
                          style={{
                            position: 'absolute',
                            left: 12,
                            bottom: -18,
                            background: '#2b579a',
                            color: '#fff',
                            fontSize: 10,
                            fontWeight: 600,
                            padding: '1px 7px',
                            borderRadius: '0 0 4px 4px',
                            pointerEvents: 'none',
                            letterSpacing: 0.2,
                          }}
                        >
                          {lang === 'vi' ? `Đầu trang · Trang ${pageNum}` : `Header · Page ${pageNum}`}
                        </span>
                      )}
                      {editingHF === 'header' && pageNum === editingHFPage ? (
                        <div style={{ display: 'flex', alignItems: 'center', width: '100%', gap: 4 }}>
                          <input
                            autoFocus
                            value={pageHeaderVal}
                            placeholder={lang === 'vi' ? 'Nhập nội dung đầu trang...' : 'Type header text...'}
                            onChange={(e) => setHeaderForPage(pageNum, e.target.value)}
                            onKeyDown={(e) => {
                              if (e.key === 'Escape' || e.key === 'Enter') {
                                e.preventDefault();
                                setEditingHF('none');
                                setTimeout(() => editorRef.current?.focus(), 0);
                              }
                            }}
                            style={{
                              flex: 1,
                              minWidth: 100,
                              border: 'none',
                              outline: 'none',
                              background: 'transparent',
                              fontSize: 11.5,
                              color: '#1e293b',
                              padding: 0,
                            }}
                          />
                          <button
                            type="button"
                            className="cusc-footer-pill"
                            style={{ fontSize: 10, padding: '1px 5px' }}
                            onClick={() => setHeaderForPage(pageNum, pageHeaderVal ? `${pageHeaderVal} · ${docTitle}` : docTitle)}
                            title={lang === 'vi' ? 'Chèn tiêu đề tài liệu' : 'Insert Document Title'}
                          >
                            + {lang === 'vi' ? 'Tiêu đề' : 'Title'}
                          </button>
                          <button
                            type="button"
                            className={`cusc-footer-pill ${settings.pageNumberFormat !== 'none' ? 'active' : ''}`}
                            style={{ fontSize: 10, padding: '1px 5px' }}
                            onClick={() =>
                              setSettings((s) => ({
                                ...s,
                                pageNumberPosition: 'top-right',
                                pageNumberFormat: s.pageNumberFormat === 'none' ? 'page_x_of_y' : s.pageNumberFormat === 'page_x_of_y' ? 'number' : 'none',
                              }))
                            }
                            title={lang === 'vi' ? 'Chèn / Đổi số trang ở Đầu trang' : 'Insert / Toggle Page Number'}
                          >
                            # {lang === 'vi' ? 'Số trang' : 'Page #'}
                          </button>
                          <button
                            type="button"
                            className={`cusc-footer-pill ${repeatHF ? 'active' : ''}`}
                            style={{ fontSize: 10, padding: '1px 5px' }}
                            onClick={() => setRepeatHF((v) => !v)}
                            title={lang === 'vi' ? 'Lặp lại cho mọi trang hoặc chỉ trang/section này' : 'Repeat on all pages or this section only'}
                          >
                            {repeatHF ? (lang === 'vi' ? '🔁 Lặp lại' : '🔁 Repeat') : (lang === 'vi' ? '📄 Theo trang' : '📄 Per Page')}
                          </button>
                          <button
                            type="button"
                            className="cusc-footer-pill"
                            style={{ fontSize: 10, padding: '1px 5px' }}
                            onClick={() => setShowHeaderFooterModal(true)}
                            title={lang === 'vi' ? 'Tùy chọn Header/Footer' : 'Header & Footer Options'}
                          >
                            ⚙
                          </button>
                          <button
                            type="button"
                            className="cusc-footer-pill active"
                            style={{ fontSize: 10, padding: '1px 6px' }}
                            onClick={() => {
                              setEditingHF('none');
                              setTimeout(() => editorRef.current?.focus(), 0);
                            }}
                            title={lang === 'vi' ? 'Đóng Đầu trang / Chân trang (Esc)' : 'Close Header and Footer (Esc)'}
                          >
                            ✕ {lang === 'vi' ? 'Đóng' : 'Close'}
                          </button>
                        </div>
                      ) : (
                        <>
                          {settings.showHeaderFooter && !hideOnFirst && (
                            <span style={{ opacity: editingHF !== 'none' ? 1 : 0.72 }}>{pageHeaderVal}</span>
                          )}
                          {settings.showHeaderFooter && !hideOnFirst && settings.pageNumberPosition === 'top-right' && numLabel && (
                            <strong style={{ opacity: editingHF !== 'none' ? 1 : 0.72 }}>{numLabel}</strong>
                          )}
                        </>
                      )}
                    </div>

                    {/* Opaque Footer Zone */}
                    <div
                      className="cusc-hf-zone"
                      style={{
                        position: 'absolute',
                        top: pageTop + pageMinHeight - 58,
                        left: 0,
                        right: 0,
                        height: 58,
                        padding: '6px 72px 14px',
                        background: sheetBg,
                        display: 'flex',
                        alignItems: 'flex-start',
                        justifyContent:
                          editingHF === 'footer' && pageNum === editingHFPage
                            ? 'space-between'
                            : settings.pageNumberPosition === 'bottom-center'
                            ? 'center'
                            : settings.pageNumberPosition === 'bottom-left'
                            ? 'flex-start'
                            : 'space-between',
                        fontSize: 11,
                        color: editingHF !== 'none' ? '#1e293b' : '#6b7280',
                        borderTop: editingHF !== 'none' ? '1.5px dashed #2b579a' : 'none',
                        cursor: editingHF === 'footer' ? 'text' : 'default',
                        zIndex: 5,
                        gap: 12,
                      }}
                      title={lang === 'vi' ? 'Nhấp đúp để chỉnh Chân trang (Footer)' : 'Double-click to edit Footer'}
                      onDoubleClick={(e) => {
                        e.stopPropagation();
                        setSettings((s) => ({ ...s, showHeaderFooter: true }));
                        setEditingHF('footer');
                        setEditingHFPage(pageNum);
                      }}
                    >
                      {editingHF !== 'none' && pageNum === editingHFPage && (
                        <span
                          style={{
                            position: 'absolute',
                            left: 12,
                            top: -18,
                            background: '#2b579a',
                            color: '#fff',
                            fontSize: 10,
                            fontWeight: 600,
                            padding: '1px 7px',
                            borderRadius: '4px 4px 0 0',
                            pointerEvents: 'none',
                            letterSpacing: 0.2,
                          }}
                        >
                          {lang === 'vi' ? `Chân trang · Trang ${pageNum}` : `Footer · Page ${pageNum}`}
                        </span>
                      )}
                      {editingHF === 'footer' && pageNum === editingHFPage ? (
                        <div style={{ display: 'flex', alignItems: 'center', width: '100%', gap: 4 }}>
                          <input
                            autoFocus
                            value={pageFooterVal}
                            placeholder={lang === 'vi' ? 'Nhập nội dung chân trang...' : 'Type footer text...'}
                            onChange={(e) => setFooterForPage(pageNum, e.target.value)}
                            onKeyDown={(e) => {
                              if (e.key === 'Escape' || e.key === 'Enter') {
                                e.preventDefault();
                                setEditingHF('none');
                                setTimeout(() => editorRef.current?.focus(), 0);
                              }
                            }}
                            style={{
                              flex: 1,
                              minWidth: 100,
                              border: 'none',
                              outline: 'none',
                              background: 'transparent',
                              fontSize: 11.5,
                              color: '#1e293b',
                              padding: 0,
                            }}
                          />
                          <button
                            type="button"
                            className="cusc-footer-pill"
                            style={{ fontSize: 10, padding: '1px 5px' }}
                            onClick={() => setFooterForPage(pageNum, pageFooterVal ? `${pageFooterVal} · ${docTitle}` : docTitle)}
                            title={lang === 'vi' ? 'Chèn tiêu đề tài liệu' : 'Insert Document Title'}
                          >
                            + {lang === 'vi' ? 'Tiêu đề' : 'Title'}
                          </button>
                          <button
                            type="button"
                            className={`cusc-footer-pill ${settings.pageNumberFormat !== 'none' ? 'active' : ''}`}
                            style={{ fontSize: 10, padding: '1px 5px' }}
                            onClick={() =>
                              setSettings((s) => ({
                                ...s,
                                pageNumberPosition: s.pageNumberPosition === 'top-right' ? 'bottom-right' : s.pageNumberPosition,
                                pageNumberFormat: s.pageNumberFormat === 'none' ? 'page_x_of_y' : s.pageNumberFormat === 'page_x_of_y' ? 'number' : 'none',
                              }))
                            }
                            title={lang === 'vi' ? 'Chèn / Đổi số trang ở Footer' : 'Insert / Toggle Page Number in Footer'}
                          >
                            # {lang === 'vi' ? 'Số trang' : 'Page #'}
                          </button>
                          <button
                            type="button"
                            className={`cusc-footer-pill ${repeatHF ? 'active' : ''}`}
                            style={{ fontSize: 10, padding: '1px 5px' }}
                            onClick={() => setRepeatHF((v) => !v)}
                            title={lang === 'vi' ? 'Lặp lại cho mọi trang hoặc chỉ trang/section này' : 'Repeat on all pages or this section only'}
                          >
                            {repeatHF ? (lang === 'vi' ? '🔁 Lặp lại' : '🔁 Repeat') : (lang === 'vi' ? '📄 Theo trang' : '📄 Per Page')}
                          </button>
                          <button
                            type="button"
                            className="cusc-footer-pill"
                            style={{ fontSize: 10, padding: '1px 5px' }}
                            onClick={() => setShowHeaderFooterModal(true)}
                            title={lang === 'vi' ? 'Tùy chọn Header/Footer' : 'Header & Footer Options'}
                          >
                            ⚙
                          </button>
                          <button
                            type="button"
                            className="cusc-footer-pill active"
                            style={{ fontSize: 10, padding: '1px 6px' }}
                            onClick={() => {
                              setEditingHF('none');
                              setTimeout(() => editorRef.current?.focus(), 0);
                            }}
                            title={lang === 'vi' ? 'Đóng Đầu trang / Chân trang (Esc)' : 'Close Header and Footer (Esc)'}
                          >
                            ✕ {lang === 'vi' ? 'Đóng' : 'Close'}
                          </button>
                        </div>
                      ) : (
                        <>
                          {settings.showHeaderFooter && !hideOnFirst && settings.pageNumberPosition === 'bottom-right' && (
                            <span style={{ opacity: editingHF !== 'none' ? 1 : 0.72 }}>{pageFooterVal}</span>
                          )}
                          {settings.showHeaderFooter && !hideOnFirst && settings.pageNumberPosition !== 'top-right' && numLabel && (
                            <strong style={{ opacity: editingHF !== 'none' ? 1 : 0.72 }}>{numLabel}</strong>
                          )}
                        </>
                      )}
                    </div>

                    {/* Clean MS Word Page Gap (no floating badge) */}
                    {pageNum < wordStats.pages && (
                      <div
                        style={{
                          position: 'absolute',
                          left: -2,
                          right: -2,
                          top: pageTop + pageMinHeight - 10,
                          height: 20,
                          background: '#e5e5e5',
                          borderTop: '1px solid #c6c6c6',
                          borderBottom: '1px solid #c6c6c6',
                          boxShadow: 'inset 0 4px 6px -4px rgba(0,0,0,0.22), inset 0 -4px 6px -4px rgba(0,0,0,0.16)',
                          pointerEvents: 'none',
                          zIndex: 6,
                        }}
                      />
                    )}
                  </React.Fragment>
                );
              })}
            {showWatermark && (
              <div
                style={{
                  position: 'absolute',
                  inset: 0,
                  display: 'flex',
                  alignItems: 'center',
                  justifyContent: 'center',
                  pointerEvents: 'none',
                  fontSize: 72,
                  fontWeight: 800,
                  color: 'rgba(24, 90, 189, 0.09)',
                  transform: 'rotate(-35deg)',
                  userSelect: 'none',
                }}
              >
                CONFIDENTIAL
              </div>
            )}
            <div
              ref={editorRef}
              className={`cusc-word-page ${settings.viewMode === 'outline' ? 'view-outline' : ''} ${copiedStyle ? 'format-painting' : ''}`}
              contentEditable={!isReadMode}
              spellCheck={spellCheck}
              suppressContentEditableWarning
              onKeyDown={(e) => {
                if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'z') {
                  e.preventDefault();
                  if (e.shiftKey) performRedo();
                  else performUndo();
                } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'y') {
                  e.preventDefault();
                  performRedo();
                } else if ((e.ctrlKey || e.metaKey) && e.key === 'Enter') {
                  e.preventDefault();
                  insertPageBreak();
                }
              }}
              onKeyUp={() => {
                saveSelection();
                detectSelectionFormat();
              }}
              onMouseUp={() => {
                saveSelection();
                if (copiedStyle) {
                  const sel = window.getSelection();
                  if (sel && !sel.isCollapsed) {
                    applyCopiedStyleToSelection();
                    return;
                  }
                }
                detectSelectionFormat();
              }}
              onBlur={saveSelection}
              onClick={(e) => {
                saveSelection();
                detectSelectionFormat();
                const target = e.target as HTMLElement;
                const cell = target.closest('td, th') as HTMLTableCellElement | null;
                const img = target.closest('img') as HTMLImageElement | null;
                const shape = target.closest('.cusc-shape') as HTMLElement | null;
                activeCellRef.current = cell;
                activeImgRef.current = img;
                activeShapeRef.current = shape;
                if (img) {
                  syncImgOverlay();
                } else {
                  setImgFloatPos(null);
                  setImgRect(null);
                  setShowCropBar(false);
                  setShowMixer(false);
                }
                if (cell) onContextChange?.('table');
                else if (img) onContextChange?.('image');
                else if (shape) onContextChange?.('shape');
                else onContextChange?.('none');
              }}
              onInput={() => {
                refreshHeadingsAndStats();
                onDirty?.();
                if (inputTimerRef.current) window.clearTimeout(inputTimerRef.current);
                inputTimerRef.current = window.setTimeout(() => pushHistory(), 280);
              }}
              style={{
                padding: MARGIN_PX[settings.margins],
                lineHeight: lineSpacing,
                columnCount: settings.columns,
                columnGap: '28px',
                fontFamily: defaultOptions?.defaultFont || 'Calibri, Segoe UI, sans-serif',
                borderLeft: trackChanges ? '3px solid #c43e1c' : undefined,
                opacity: editingHF !== 'none' ? 0.45 : 1,
                pointerEvents: editingHF !== 'none' ? 'none' : 'auto',
                transition: 'opacity 0.15s ease',
              }}
            >
              <h1>CUSC-Word</h1>
              <p>Tài liệu mới — <strong>CUSC OFFICE</strong>.</p>
            </div>
          </div>
        </div>

        {/* Clean Office 2024 Footer Bar */}
        <div className="cusc-page-badge-bar">
          <div className="cusc-footer-group">
            <button className="cusc-footer-pill" title="Previous Page" onClick={() => jumpToPage(currentPage - 1)}>◀</button>
            <span>
              <strong>
                {lang === 'vi'
                  ? `Trang ${Math.min(currentPage, wordStats.pages)} / ${wordStats.pages}`
                  : `Page ${Math.min(currentPage, wordStats.pages)} of ${wordStats.pages}`}
              </strong>
            </span>
            <button className="cusc-footer-pill" title="Next Page" onClick={() => jumpToPage(currentPage + 1)}>▶</button>
            <button
              className="cusc-footer-pill"
              title={lang === 'vi' ? 'Ngắt trang mới (Ctrl+Enter)' : 'Insert Page Break (Ctrl+Enter)'}
              onClick={insertPageBreak}
            >
              + {lang === 'vi' ? 'Thêm trang' : 'New Page'}
            </button>
            <span className="cusc-footer-sep" />
            <button className="cusc-footer-pill" onClick={() => setShowWordCountModal(true)}>
              {wordStats.words} {lang === 'vi' ? 'từ' : 'words'}
            </button>
            <span className="cusc-footer-sep" />
            <span>{settings.pageSize} · {settings.orientation === 'portrait' ? (lang === 'vi' ? 'Khổ Dá»c' : 'Portrait') : (lang === 'vi' ? 'Khổ Ngang' : 'Landscape')}</span>
            <span className="cusc-footer-sep" />
            <button
              className={`cusc-footer-pill ${spellCheck ? 'active' : ''}`}
              title={lang === 'vi' ? 'Bật/Tắt kiểm tra chính tả (gạch đỏ)' : 'Toggle Spell Check'}
              onClick={() => setSpellCheck((v) => !v)}
            >
              {lang === 'vi' ? (spellCheck ? 'Chính tả: BẬT' : 'Chính tả: TẮT') : (spellCheck ? 'Spell: ON' : 'Spell: OFF')}
            </button>
          </div>

          <div className="cusc-footer-group">
            <button className={`cusc-footer-pill ${settings.viewMode === 'print' ? 'active' : ''}`} onClick={() => setSettings((s) => ({ ...s, viewMode: 'print' }))}>
              {lang === 'vi' ? 'Ngắt trang' : 'Print'}
            </button>
            <button className={`cusc-footer-pill ${settings.viewMode === 'web' ? 'active' : ''}`} onClick={() => setSettings((s) => ({ ...s, viewMode: 'web' }))}>
              Web
            </button>
            <button className={`cusc-footer-pill ${settings.viewMode === 'outline' ? 'active' : ''}`} onClick={() => setSettings((s) => ({ ...s, viewMode: 'outline' }))}>
              Outline
            </button>
            <button className={`cusc-footer-pill ${settings.viewMode === 'read' ? 'active' : ''}`} onClick={() => setSettings((s) => ({ ...s, viewMode: 'read' }))}>
              Reading
            </button>
            <span className="cusc-footer-sep" />
            <button
              className={`cusc-footer-pill ${zoomPreset === 'actual' || zoomPreset === 'fit-page' || zoomPreset === 'page-width' ? 'active' : ''}`}
              title={lang === 'vi' ? 'Chế độ 1 trang (Single-page view)' : 'Single-page view'}
              onClick={() => applyZoomPreset('actual')}
            >
              📄
            </button>
            <button
              className={`cusc-footer-pill ${zoomPreset === 'multi-page' ? 'active' : ''}`}
              title={lang === 'vi' ? 'Nhiều trang cạnh nhau (Multiple-page view)' : 'Multiple-page view'}
              onClick={() => applyZoomPreset('multi-page')}
            >
              ⧉
            </button>
            <button
              className={`cusc-footer-pill ${zoomPreset === 'book' ? 'active' : ''}`}
              title={lang === 'vi' ? 'Chế độ sách (Book view)' : 'Book view'}
              onClick={() => applyZoomPreset('book')}
            >
              📖
            </button>
            <button
              className={`cusc-footer-pill ${zoomPreset === 'fit-page' ? 'active' : ''}`}
              title={lang === 'vi' ? 'Hiển thị vừa 1 trang (Fit Page)' : 'Fit One Page'}
              onClick={() => applyZoomPreset('fit-page')}
            >
              ⊡
            </button>
            <button
              className={`cusc-footer-pill ${zoomPreset === 'page-width' ? 'active' : ''}`}
              title={lang === 'vi' ? 'Hiển thị vừa chiều ngang trang (Page Width)' : 'Fit Page Width'}
              onClick={() => applyZoomPreset('page-width')}
            >
              ⇹
            </button>
            <span className="cusc-footer-sep" />
            <button
              className="cusc-footer-pill"
              title={lang === 'vi' ? 'Thu nhỏ' : 'Zoom Out'}
              onClick={() => {
                setZoomPreset('custom');
                setSettings((s) => ({ ...s, zoom: Math.max(35, s.zoom - 10) }));
              }}
            >
              −
            </button>
            <span style={{ minWidth: 38, textAlign: 'center', fontWeight: 600 }}>{settings.zoom}%</span>
            <button
              className="cusc-footer-pill"
              title={lang === 'vi' ? 'Phóng to' : 'Zoom In'}
              onClick={() => {
                setZoomPreset('custom');
                setSettings((s) => ({ ...s, zoom: Math.min(200, s.zoom + 10) }));
              }}
            >
              +
            </button>
          </div>
        </div>
      </div>

      {imgRect && activeImgRef.current && !showCropBar && (
        <div
          className="cusc-img-selection-box"
          style={{ left: imgRect.left, top: imgRect.top, width: imgRect.width, height: imgRect.height }}
        >
          {(['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'] as const).map((dir) => (
            <div
              key={dir}
              className={`cusc-img-handle ${dir}`}
              onMouseDown={(e) => {
                e.preventDefault();
                e.stopPropagation();
                const img = activeImgRef.current;
                if (!img) return;
                const startX = e.clientX;
                const startW = img.getBoundingClientRect().width;
                const onMove = (ev: MouseEvent) => {
                  const delta = dir.includes('w') ? startX - ev.clientX : ev.clientX - startX;
                  const nextW = Math.max(40, Math.min(720, startW + delta));
                  img.style.width = `${Math.round(nextW)}px`;
                  syncImgOverlay();
                };
                const onUp = () => {
                  window.removeEventListener('mousemove', onMove);
                  window.removeEventListener('mouseup', onUp);
                  pushHistory();
      window.setTimeout(() => refreshHeadingsAndStats(), 60);
                  onDirty?.();
                };
                window.addEventListener('mousemove', onMove);
                window.addEventListener('mouseup', onUp);
              }}
            />
          ))}
        </div>
      )}

      {imgRect && activeImgRef.current && showCropBar && (
        <div
          className="cusc-crop-box"
          style={{
            left: imgRect.left + (imgRect.width * cropInset.left) / 100,
            top: imgRect.top + (imgRect.height * cropInset.top) / 100,
            width: Math.max(20, imgRect.width * (1 - (cropInset.left + cropInset.right) / 100)),
            height: Math.max(20, imgRect.height * (1 - (cropInset.top + cropInset.bottom) / 100)),
          }}
        >
          {(['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'] as const).map((dir) => (
            <div
              key={dir}
              className={`cusc-crop-handle ${dir}`}
              onMouseDown={(e) => {
                e.preventDefault();
                e.stopPropagation();
                const img = activeImgRef.current;
                if (!img || !imgRect) return;
                const startX = e.clientX;
                const startY = e.clientY;
                const startCrop = { ...cropInset };
                const onMove = (ev: MouseEvent) => {
                  const dxPct = ((ev.clientX - startX) / Math.max(1, imgRect.width)) * 100;
                  const dyPct = ((ev.clientY - startY) / Math.max(1, imgRect.height)) * 100;
                  const next = { ...startCrop };
                  if (dir.includes('n')) next.top = Math.max(0, Math.min(45, Math.round(startCrop.top + dyPct)));
                  if (dir.includes('s')) next.bottom = Math.max(0, Math.min(45, Math.round(startCrop.bottom - dyPct)));
                  if (dir.includes('w')) next.left = Math.max(0, Math.min(45, Math.round(startCrop.left + dxPct)));
                  if (dir.includes('e')) next.right = Math.max(0, Math.min(45, Math.round(startCrop.right - dxPct)));
                  setCropInset(next);
                  img.style.clipPath = `inset(${next.top}% ${next.right}% ${next.bottom}% ${next.left}%)`;
                };
                const onUp = () => {
                  window.removeEventListener('mousemove', onMove);
                  window.removeEventListener('mouseup', onUp);
                  pushHistory();
      window.setTimeout(() => refreshHeadingsAndStats(), 60);
                  onDirty?.();
                };
                window.addEventListener('mousemove', onMove);
                window.addEventListener('mouseup', onUp);
              }}
            />
          ))}
        </div>
      )}

      {imgFloatPos && activeImgRef.current && (
        <div className="cusc-img-floatbar" style={{ left: imgFloatPos.x, top: imgFloatPos.y }} onMouseDown={(e) => e.preventDefault()}>
          <button className="cusc-btn compact" onClick={() => { if (activeImgRef.current) { activeImgRef.current.style.width = '25%'; syncImgOverlay(); } }}>25%</button>
          <button className="cusc-btn compact" onClick={() => { if (activeImgRef.current) { activeImgRef.current.style.width = '50%'; syncImgOverlay(); } }}>50%</button>
          <button className="cusc-btn compact" onClick={() => { if (activeImgRef.current) { activeImgRef.current.style.width = '100%'; syncImgOverlay(); } }}>100%</button>
          <button className={`cusc-btn compact ${showCropBar ? 'active-fmt' : ''}`} onClick={() => {
            if (showCropBar) applyRealCrop(cropInset);
            setShowCropBar((v) => !v);
          }}>{showCropBar ? '✓ Apply Crop' : '✂ Crop'}</button>
          <button className={`cusc-btn compact ${showMixer ? 'active-fmt' : ''}`} onClick={() => setShowMixer((v) => !v)}>🎛 Adjustments</button>
          <button className="cusc-btn compact" onClick={() => {
            if (activeImgRef.current) {
              const next = (Number(activeImgRef.current.dataset.rot || '0') + 90) % 360;
              activeImgRef.current.dataset.rot = String(next);
              activeImgRef.current.style.transform = `rotate(${next}deg)`;
              syncImgOverlay();
              pushHistory();
      window.setTimeout(() => refreshHeadingsAndStats(), 60);
            }
          }}>↻ 90°</button>
          <button className="cusc-btn compact" style={{ color: '#c43e1c' }} onClick={() => {
            activeImgRef.current?.remove();
            activeImgRef.current = null;
            setImgFloatPos(null);
            setImgRect(null);
            setShowCropBar(false);
            setShowMixer(false);
            pushHistory();
      window.setTimeout(() => refreshHeadingsAndStats(), 60);
            onContextChange?.('none');
          }}>🗑</button>
        </div>
      )}

      {showMixer && activeImgRef.current && (
        <div
          className="cusc-mixer-panel"
          style={{ left: Math.min((imgFloatPos?.x ?? 40), window.innerWidth - 290), top: (imgFloatPos?.y ?? 100) + 38 }}
        >
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 8 }}>
            <strong style={{ fontSize: 12.5 }}>Image Adjustments</strong>
            <button className="cusc-doctab-close" onClick={() => setShowMixer(false)}>×</button>
          </div>
          {(['brightness', 'contrast', 'saturate'] as const).map((key) => (
            <div key={key} className="cusc-mixer-row">
              <div className="cusc-mixer-row-head">
                <span style={{ textTransform: 'capitalize' }}>{key === 'saturate' ? 'Saturation' : key}</span>
                <span>{imgMixer[key] > 0 ? `+${imgMixer[key]}` : imgMixer[key]}</span>
              </div>
              <div className="cusc-office-slider-wrap">
                <button
                  type="button"
                  className="cusc-office-slider-step"
                  onClick={() => {
                    const nextVal = Math.max(-100, imgMixer[key] - 5);
                    const next = { ...imgMixer, [key]: nextVal };
                    setImgMixer(next);
                    if (activeImgRef.current) {
                      activeImgRef.current.style.filter = `brightness(${100 + next.brightness}%) contrast(${100 + next.contrast}%) saturate(${100 + next.saturate}%)`;
                    }
                    pushHistory();
      window.setTimeout(() => refreshHeadingsAndStats(), 60);
                  }}
                >
                  −
                </button>
                <input
                  className="cusc-office-slider"
                  type="range"
                  min={-100}
                  max={100}
                  step={1}
                  value={imgMixer[key]}
                  onChange={(e) => {
                    const next = { ...imgMixer, [key]: Number(e.target.value) };
                    setImgMixer(next);
                    if (activeImgRef.current) {
                      activeImgRef.current.style.filter = `brightness(${100 + next.brightness}%) contrast(${100 + next.contrast}%) saturate(${100 + next.saturate}%)`;
                    }
                  }}
                  onMouseUp={() => { pushHistory(); onDirty?.(); }}
                />
                <button
                  type="button"
                  className="cusc-office-slider-step"
                  onClick={() => {
                    const nextVal = Math.min(100, imgMixer[key] + 5);
                    const next = { ...imgMixer, [key]: nextVal };
                    setImgMixer(next);
                    if (activeImgRef.current) {
                      activeImgRef.current.style.filter = `brightness(${100 + next.brightness}%) contrast(${100 + next.contrast}%) saturate(${100 + next.saturate}%)`;
                    }
                    pushHistory();
      window.setTimeout(() => refreshHeadingsAndStats(), 60);
                  }}
                >
                  +
                </button>
              </div>
            </div>
          ))}
          <div style={{ display: 'flex', justifyContent: 'flex-end', gap: 6 }}>
            <button
              className="cusc-btn compact"
              onClick={() => {
                setImgMixer({ brightness: 0, contrast: 0, saturate: 0 });
                if (activeImgRef.current) activeImgRef.current.style.filter = '';
                pushHistory();
      window.setTimeout(() => refreshHeadingsAndStats(), 60);
              }}
            >
              Reset (0)
            </button>
            <button className="cusc-btn primary compact" onClick={() => setShowMixer(false)}>OK</button>
          </div>
        </div>
      )}

      {showHeaderFooterModal && (
        <div className="cusc-modal-backdrop" onClick={() => setShowHeaderFooterModal(false)}>
          <div className="cusc-modal" style={{ width: 410 }} onClick={(e) => e.stopPropagation()}>
            <h3 style={{ margin: '0 0 12px' }}>{lang === 'vi' ? 'Äầu trang, Chân trang & Số trang' : 'Header, Footer & Page Numbers'}</h3>
            <div style={{ display: 'flex', flexDirection: 'column', gap: 10, fontSize: 13 }}>
              <label style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 8 }}>
                <span>Header:</span>
                <input value={headerText} onChange={(e) => setHeaderText(e.target.value)} style={{ flex: 1, padding: '4px 8px' }} />
              </label>
              <label style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 8 }}>
                <span>Footer:</span>
                <input value={footerText} onChange={(e) => setFooterText(e.target.value)} style={{ flex: 1, padding: '4px 8px' }} />
              </label>
              <label style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                <span>{lang === 'vi' ? 'Äịnh dạng số trang:' : 'Page Number Format:'}</span>
                <select
                  className="cusc-select"
                  value={settings.pageNumberFormat}
                  onChange={(e) => setSettings((s) => ({ ...s, pageNumberFormat: e.target.value as PageNumberFormat }))}
                >
                  <option value="none">{lang === 'vi' ? 'Không đánh số (Ẩn)' : 'None (Remove)'}</option>
                  <option value="number">1, 2, 3...</option>
                  <option value="page_x">{lang === 'vi' ? 'Trang 1, Trang 2...' : 'Page 1, Page 2...'}</option>
                  <option value="page_x_of_y">{lang === 'vi' ? 'Trang 1 / N' : 'Page 1 of N'}</option>
                </select>
              </label>
              <label style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                <span>{lang === 'vi' ? 'Vị trí số trang:' : 'Position:'}</span>
                <select
                  className="cusc-select"
                  value={settings.pageNumberPosition}
                  onChange={(e) => setSettings((s) => ({ ...s, pageNumberPosition: e.target.value as PageNumberPosition }))}
                >
                  <option value="bottom-right">{lang === 'vi' ? 'Cuối trang - Phải' : 'Bottom - Right'}</option>
                  <option value="bottom-center">{lang === 'vi' ? 'Cuối trang - Giữa' : 'Bottom - Center'}</option>
                  <option value="bottom-left">{lang === 'vi' ? 'Cuối trang - Trái' : 'Bottom - Left'}</option>
                  <option value="top-right">{lang === 'vi' ? 'Äầu trang - Phải' : 'Top of Page - Right'}</option>
                </select>
              </label>
              <label style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
                <input
                  type="checkbox"
                  checked={settings.differentFirstPage}
                  onChange={(e) => setSettings((s) => ({ ...s, differentFirstPage: e.target.checked }))}
                />
                <span>{lang === 'vi' ? 'Trang đầu khác biệt (ẩn ở trang 1)' : 'Different First Page'}</span>
              </label>
            </div>
            <div style={{ marginTop: 14, display: 'flex', justifyContent: 'flex-end', gap: 8 }}>
              <button className="cusc-btn primary" onClick={() => { setSettings((s) => ({ ...s, showHeaderFooter: true })); setShowHeaderFooterModal(false); }}>
                OK
              </button>
            </div>
          </div>
        </div>
      )}

      {showCustomPaperModal && (
        <div className="cusc-modal-backdrop" onClick={() => setShowCustomPaperModal(false)}>
          <div className="cusc-modal" style={{ width: 320 }} onClick={(e) => e.stopPropagation()}>
            <h3 style={{ margin: '0 0 12px' }}>{lang === 'vi' ? 'Kích thước giấy tùy chỉnh (mm)' : 'Custom Paper Size (mm)'}</h3>
            <div style={{ display: 'flex', flexDirection: 'column', gap: 10, fontSize: 13 }}>
              <label style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                <span>{lang === 'vi' ? 'Chiều rộng (mm):' : 'Width (mm):'}</span>
                <input
                  type="number"
                  min={80}
                  max={600}
                  value={settings.customWidthMm}
                  onChange={(e) => setSettings((s) => ({ ...s, customWidthMm: Number(e.target.value) || 210 }))}
                  style={{ width: 90, padding: '4px 6px' }}
                />
              </label>
              <label style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                <span>{lang === 'vi' ? 'Chiều cao (mm):' : 'Height (mm):'}</span>
                <input
                  type="number"
                  min={80}
                  max={800}
                  value={settings.customHeightMm}
                  onChange={(e) => setSettings((s) => ({ ...s, customHeightMm: Number(e.target.value) || 297 }))}
                  style={{ width: 90, padding: '4px 6px' }}
                />
              </label>
            </div>
            <div style={{ marginTop: 14, display: 'flex', justifyContent: 'flex-end', gap: 8 }}>
              <button className="cusc-btn primary" onClick={() => { setSettings((s) => ({ ...s, pageSize: 'Custom' })); setShowCustomPaperModal(false); }}>
                OK
              </button>
            </div>
          </div>
        </div>
      )}

      {showHelpModal && (
        <div className="cusc-modal-backdrop" onClick={() => setShowHelpModal(false)}>
          <div className="cusc-modal" onClick={(e) => e.stopPropagation()}>
            <h3 style={{ margin: '0 0 10px' }}>CUSC OFFICE — Help &amp; Shortcuts</h3>
            <div style={{ fontSize: 12.5, lineHeight: 1.7 }}>
              <div><strong>Ctrl+Z / Ctrl+Y</strong>: Undo / Redo</div>
              <div><strong>Ctrl+B / Ctrl+I / Ctrl+U</strong>: Bold / Italic / Underline</div>
              <div><strong>Ctrl+H</strong>: Find &amp; Replace</div>
              <div><strong>Ctrl+P</strong>: Print Settings</div>
            </div>
            <div style={{ marginTop: 14, textAlign: 'right' }}>
              <button className="cusc-btn primary" onClick={() => setShowHelpModal(false)}>OK</button>
            </div>
          </div>
        </div>
      )}

      {showWordCountModal && (
        <div className="cusc-modal-backdrop" onClick={() => setShowWordCountModal(false)}>
          <div className="cusc-modal" onClick={(e) => e.stopPropagation()}>
            <h3 style={{ margin: '0 0 12px' }}>{t('word.wcTitle')}</h3>
            <div style={{ display: 'grid', gridTemplateColumns: '1fr auto', gap: '8px 16px', fontSize: 13 }}>
              <span>{t('word.wcPages')}</span>
              <strong>{wordStats.pages}</strong>
              <span>{t('word.wcWords')}</span>
              <strong>{wordStats.words}</strong>
              <span>{t('word.wcCharsNoSpace')}</span>
              <strong>{wordStats.charsNoSpace}</strong>
              <span>{t('word.wcChars')}</span>
              <strong>{wordStats.chars}</strong>
              <span>{t('word.wcParagraphs')}</span>
              <strong>{wordStats.paragraphs}</strong>
            </div>
            <div style={{ marginTop: 16, textAlign: 'right' }}>
              <button className="cusc-btn primary" onClick={() => setShowWordCountModal(false)}>
                {t('word.close')}
              </button>
            </div>
          </div>
        </div>
      )}

      {showDetailDialog && wordDraft && (
        <DraggableDialog
          title={lang === 'vi' ? 'Bảng điều khiển & Định dạng Word (Format & Page Setup)' : 'Word Format & Page Setup'}
          accent="word"
          width={580}
          height={440}
          onClose={() => setShowDetailDialog(null)}
          footer={
            <>
              <button className="cusc-btn" onClick={() => setShowDetailDialog(null)}>
                {lang === 'vi' ? 'Hủy (Cancel)' : 'Cancel'}
              </button>
              <button className="cusc-btn primary" style={{ background: '#185abd', color: '#fff' }} onClick={applyWordDraft}>
                OK
              </button>
            </>
          }
        >
            <div className="cusc-dialog-body">
              <div className="cusc-dialog-tabs">
                {([
                  { id: 'font', label: lang === 'vi' ? 'Phông chữ (Font)' : 'Font' },
                  { id: 'paragraph', label: lang === 'vi' ? 'Đoạn văn (Paragraph)' : 'Paragraph' },
                  { id: 'pageSetup', label: lang === 'vi' ? 'Thiết lập trang (Page Setup)' : 'Page Setup' },
                ] as const).map((tb) => (
                  <button
                    key={tb.id}
                    className={`cusc-dialog-tab ${showDetailDialog === tb.id ? 'active' : ''}`}
                    onClick={() => setShowDetailDialog(tb.id)}
                  >
                    {tb.label}
                  </button>
                ))}
              </div>
              {showDetailDialog === 'font' && (
                <>
                  <div className="cusc-dialog-section">
                    <div className="cusc-dialog-section-title">{lang === 'vi' ? 'Phông chữ & Kích thước' : 'Font & Size'}</div>
                    <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 10 }}>
                      <label>
                        <div style={{ fontSize: 11.5, color: '#475569', marginBottom: 3 }}>Font</div>
                        <select className="cusc-select" style={{ width: '100%' }} value={wordDraft.fontName} onChange={(e) => setWordDraft((d) => (d ? { ...d, fontName: e.target.value } : d))}>
                          <option value="Calibri">Calibri</option>
                          <option value="Segoe UI">Segoe UI</option>
                          <option value="Times New Roman">Times New Roman</option>
                          <option value="Arial">Arial</option>
                          <option value="Georgia">Georgia</option>
                          <option value="Consolas">Consolas</option>
                        </select>
                      </label>
                      <label>
                        <div style={{ fontSize: 11.5, color: '#475569', marginBottom: 3 }}>Size</div>
                        <select className="cusc-select" style={{ width: '100%' }} value={wordDraft.fontSize} onChange={(e) => setWordDraft((d) => (d ? { ...d, fontSize: e.target.value } : d))}>
                          <option value="1">8 pt</option>
                          <option value="2">10 pt</option>
                          <option value="3">12 pt</option>
                          <option value="4">14 pt</option>
                          <option value="5">18 pt</option>
                          <option value="6">24 pt</option>
                          <option value="7">36 pt</option>
                        </select>
                      </label>
                    </div>
                  </div>
                  <div className="cusc-dialog-section">
                    <div className="cusc-dialog-section-title">{lang === 'vi' ? 'Kiểu chữ & Xem trước' : 'Style & Preview'}</div>
                    <div style={{ display: 'flex', flexWrap: 'wrap', gap: 6 }}>
                      <button className={`cusc-btn compact ${wordDraft.bold ? 'active-fmt' : ''}`} onClick={() => setWordDraft((d) => (d ? { ...d, bold: !d.bold } : d))}><strong>Bold</strong></button>
                      <button className={`cusc-btn compact ${wordDraft.italic ? 'active-fmt' : ''}`} onClick={() => setWordDraft((d) => (d ? { ...d, italic: !d.italic } : d))}><em>Italic</em></button>
                      <button className={`cusc-btn compact ${wordDraft.underline ? 'active-fmt' : ''}`} onClick={() => setWordDraft((d) => (d ? { ...d, underline: !d.underline } : d))}><u>Underline</u></button>
                      <button className={`cusc-btn compact ${wordDraft.strike ? 'active-fmt' : ''}`} onClick={() => setWordDraft((d) => (d ? { ...d, strike: !d.strike } : d))}><s>Strike</s></button>
                    </div>
                    <label style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', marginTop: 4 }}>
                      <span>{lang === 'vi' ? 'Màu chữ (Font Color):' : 'Font Color:'}</span>
                      <input type="color" value={wordDraft.foreColor} onChange={(e) => setWordDraft((d) => (d ? { ...d, foreColor: e.target.value } : d))} />
                    </label>
                    <div
                      className="cusc-dialog-preview"
                      style={{
                        fontFamily: wordDraft.fontName,
                        fontWeight: wordDraft.bold ? 700 : 400,
                        fontStyle: wordDraft.italic ? 'italic' : 'normal',
                        textDecoration: `${wordDraft.underline ? 'underline' : ''} ${wordDraft.strike ? 'line-through' : ''}`.trim() || 'none',
                        color: wordDraft.foreColor,
                      }}
                    >
                      AaBbCc — {wordDraft.fontName}
                    </div>
                  </div>
                </>
              )}
              {showDetailDialog === 'paragraph' && (
                <>
                  <div className="cusc-dialog-section">
                    <div className="cusc-dialog-section-title">{lang === 'vi' ? 'Căn lề & Giãn dòng' : 'Alignment & Spacing'}</div>
                    <div style={{ display: 'flex', gap: 6 }}>
                      {(['left', 'center', 'right', 'justify'] as const).map((al) => (
                        <button key={al} className={`cusc-btn compact ${wordDraft.align === al ? 'active-fmt' : ''}`} style={{ flex: 1, justifyContent: 'center', textTransform: 'capitalize' }} onClick={() => setWordDraft((d) => (d ? { ...d, align: al } : d))}>
                          {al}
                        </button>
                      ))}
                    </div>
                    <div style={{ display: 'flex', gap: 6, marginTop: 4 }}>
                      {[1.0, 1.15, 1.5, 2.0].map((sp) => (
                        <button key={sp} className={`cusc-btn compact ${wordDraft.lineSpacing === sp ? 'active-fmt' : ''}`} style={{ flex: 1, justifyContent: 'center' }} onClick={() => setWordDraft((d) => (d ? { ...d, lineSpacing: sp } : d))}>
                          {sp}x
                        </button>
                      ))}
                    </div>
                  </div>
                </>
              )}
              {showDetailDialog === 'pageSetup' && (
                <>
                  <div className="cusc-dialog-section">
                    <div className="cusc-dialog-section-title">{lang === 'vi' ? 'Khổ giấy & Hướng trang' : 'Paper & Orientation'}</div>
                    <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 10 }}>
                      <label>
                        <div style={{ fontSize: 11.5, color: '#475569', marginBottom: 3 }}>{lang === 'vi' ? 'Khổ giấy:' : 'Paper Size:'}</div>
                        <select className="cusc-select" style={{ width: '100%' }} value={wordDraft.pageSize} onChange={(e) => setWordDraft((d) => (d ? { ...d, pageSize: e.target.value as PaperSizeKey } : d))}>
                          <option value="A4">A4</option>
                          <option value="A3">A3</option>
                          <option value="A5">A5</option>
                          <option value="B4">B4</option>
                          <option value="B5">B5</option>
                          <option value="Letter">Letter</option>
                          <option value="Legal">Legal</option>
                        </select>
                      </label>
                      <label>
                        <div style={{ fontSize: 11.5, color: '#475569', marginBottom: 3 }}>{lang === 'vi' ? 'Hướng giấy:' : 'Orientation:'}</div>
                        <select className="cusc-select" style={{ width: '100%' }} value={wordDraft.orientation} onChange={(e) => setWordDraft((d) => (d ? { ...d, orientation: e.target.value as 'portrait' | 'landscape' } : d))}>
                          <option value="portrait">{lang === 'vi' ? 'Dọc (Portrait)' : 'Portrait'}</option>
                          <option value="landscape">{lang === 'vi' ? 'Ngang (Landscape)' : 'Landscape'}</option>
                        </select>
                      </label>
                    </div>
                  </div>
                  <div className="cusc-dialog-section">
                    <div className="cusc-dialog-section-title">{lang === 'vi' ? 'Lề, Cột & Viền trang' : 'Margins, Columns & Borders'}</div>
                    <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 10 }}>
                      <label>
                        <div style={{ fontSize: 11.5, color: '#475569', marginBottom: 3 }}>{lang === 'vi' ? 'Lề trang:' : 'Margins:'}</div>
                        <select className="cusc-select" style={{ width: '100%' }} value={wordDraft.margins} onChange={(e) => setWordDraft((d) => (d ? { ...d, margins: e.target.value as 'normal' | 'narrow' | 'wide' | 'moderate' } : d))}>
                          <option value="normal">Normal</option>
                          <option value="narrow">Narrow</option>
                          <option value="moderate">Moderate</option>
                          <option value="wide">Wide</option>
                        </select>
                      </label>
                      <label>
                        <div style={{ fontSize: 11.5, color: '#475569', marginBottom: 3 }}>{lang === 'vi' ? 'Số cột:' : 'Columns:'}</div>
                        <select className="cusc-select" style={{ width: '100%' }} value={wordDraft.columns} onChange={(e) => setWordDraft((d) => (d ? { ...d, columns: Number(e.target.value) as 1 | 2 | 3 } : d))}>
                          <option value={1}>1 Column</option>
                          <option value={2}>2 Columns</option>
                          <option value={3}>3 Columns</option>
                        </select>
                      </label>
                    </div>
                    <label style={{ display: 'flex', alignItems: 'center', gap: 6, marginTop: 4 }}>
                      <input type="checkbox" checked={wordDraft.showPageBorder} onChange={(e) => setWordDraft((d) => (d ? { ...d, showPageBorder: e.target.checked } : d))} />
                      {lang === 'vi' ? 'Hiển thị viền trang (Page Border)' : 'Show Page Border'}
                    </label>
                  </div>
                </>
              )}
            </div>
        </DraggableDialog>
      )}

      {showPrintModal && (() => {
        const previewPages = buildPrintPagesHtml(printRangeMode, printCustomRange);
        const safeIdx = Math.min(previewPages.length - 1, Math.max(0, printPreviewPage - 1));
        return (
          <div className="cusc-modal-backdrop" onClick={() => setShowPrintModal(false)}>
            <div className="cusc-modal" style={{ width: 780, maxWidth: '94vw', display: 'grid', gridTemplateColumns: '290px 1fr', gap: 18 }} onClick={(e) => e.stopPropagation()}>
              <div style={{ display: 'flex', flexDirection: 'column', gap: 10, fontSize: 13 }}>
                <h3 style={{ margin: '0 0 4px' }}>{lang === 'vi' ? 'In ấn & Xem trước (Print)' : 'Print & Preview'}</h3>

                <label style={{ display: 'flex', flexDirection: 'column', gap: 3 }}>
                  <span style={{ fontWeight: 600 }}>{lang === 'vi' ? 'Máy in (Printer):' : 'Printer:'}</span>
                  <select className="cusc-select" style={{ width: '100%' }} value={selectedPrinter} onChange={(e) => setSelectedPrinter(e.target.value)}>
                    {printers.length === 0 && <option value="">{lang === 'vi' ? 'Hộp thoại in Windows...' : 'System Print Dialog...'}</option>}
                    {printers.map((p) => (
                      <option key={p} value={p}>{p}</option>
                    ))}
                    {printers.length > 0 && <option value="">{lang === 'vi' ? '-- Hộp thoại in Windows --' : '-- System Print Dialog --'}</option>}
                  </select>
                </label>

                <div style={{ display: 'flex', gap: 8 }}>
                  <button
                    className="cusc-btn primary"
                    style={{ flex: 1, justifyContent: 'center', padding: '8px 10px' }}
                    onClick={() => {
                      setShowPrintModal(false);
                      setTimeout(() => executePrintOrPdf('print'), 120);
                    }}
                  >
                    🖨 {lang === 'vi' ? 'In ngay (Print)' : 'Print Now'}
                  </button>
                  <button
                    className="cusc-btn"
                    style={{ borderColor: '#d0d0d0' }}
                    onClick={() => {
                      setShowPrintModal(false);
                      setTimeout(() => executePrintOrPdf('pdf'), 120);
                    }}
                  >
                    📄 PDF
                  </button>
                </div>

                <label style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                  <span>{lang === 'vi' ? 'Số bản in (Copies):' : 'Copies:'}</span>
                  <input
                    type="number"
                    min={1}
                    max={99}
                    value={printCopies}
                    onChange={(e) => setPrintCopies(Math.max(1, Number(e.target.value) || 1))}
                    style={{ width: 70, padding: '4px 6px', border: '1px solid #cfcfcf', borderRadius: 4 }}
                  />
                </label>

                <label style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                  <span>{lang === 'vi' ? 'Phạm vi trang:' : 'Pages:'}</span>
                  <select className="cusc-select" value={printRangeMode} onChange={(e) => { setPrintRangeMode(e.target.value as 'all' | 'current' | 'custom'); setPrintPreviewPage(1); }}>
                    <option value="all">{lang === 'vi' ? `Tất cả (${wordStats.pages} trang)` : `All Pages (${wordStats.pages})`}</option>
                    <option value="current">{lang === 'vi' ? `Trang hiện tại (${currentPage})` : `Current Page (${currentPage})`}</option>
                    <option value="custom">{lang === 'vi' ? 'Tùy chỉnh (VD: 1-2)' : 'Custom Range'}</option>
                  </select>
                </label>

                {printRangeMode === 'custom' && (
                  <label style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                    <span>{lang === 'vi' ? 'Nhập trang (1-2, 3):' : 'Range (e.g. 1-2):'}</span>
                    <input
                      style={{ border: '1px solid #cfcfcf', borderRadius: 4, padding: '4px 8px', width: 130 }}
                      value={printCustomRange}
                      onChange={(e) => { setPrintCustomRange(e.target.value); setPrintPreviewPage(1); }}
                    />
                  </label>
                )}

                <label style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                  <span>{lang === 'vi' ? 'Khổ giấy:' : 'Paper Size:'}</span>
                  <select className="cusc-select" value={printSize} onChange={(e) => setPrintSize(e.target.value as PaperSizeKey)}>
                    <option value="A4">A4</option>
                    <option value="A3">A3</option>
                    <option value="A5">A5</option>
                    <option value="B4">B4</option>
                    <option value="B5">B5</option>
                    <option value="Letter">Letter</option>
                    <option value="Legal">Legal</option>
                  </select>
                </label>

                <label style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                  <span>{lang === 'vi' ? 'Hướng giấy:' : 'Orientation:'}</span>
                  <select className="cusc-select" value={printOrientation} onChange={(e) => setPrintOrientation(e.target.value as 'portrait' | 'landscape')}>
                    <option value="portrait">{lang === 'vi' ? 'Dọc (Portrait)' : 'Portrait'}</option>
                    <option value="landscape">{lang === 'vi' ? 'Ngang (Landscape)' : 'Landscape'}</option>
                  </select>
                </label>

                <label style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                  <span>{lang === 'vi' ? 'Lề giấy:' : 'Margins:'}</span>
                  <select className="cusc-select" value={printMargins} onChange={(e) => setPrintMargins(e.target.value as 'normal' | 'narrow' | 'wide')}>
                    <option value="normal">Normal (18mm)</option>
                    <option value="narrow">Narrow (8mm)</option>
                    <option value="wide">Wide (28mm)</option>
                  </select>
                </label>

                <div style={{ marginTop: 'auto', display: 'flex', justifyContent: 'flex-end' }}>
                  <button className="cusc-btn" onClick={() => setShowPrintModal(false)}>
                    {t('word.close')}
                  </button>
                </div>
              </div>

              {/* Live Multi-Page Print Preview */}
              <div style={{ background: '#e5e5e5', borderRadius: 8, padding: 14, display: 'flex', flexDirection: 'column', alignItems: 'center', gap: 10 }}>
                <div
                  style={{
                    width: printOrientation === 'portrait' ? 280 : 360,
                    height: printOrientation === 'portrait' ? 380 : 260,
                    background: '#ffffff',
                    boxShadow: '0 2px 10px rgba(0,0,0,0.16)',
                    padding: printMargins === 'narrow' ? 12 : printMargins === 'wide' ? 28 : 20,
                    overflow: 'hidden',
                    fontSize: 8.5,
                    lineHeight: 1.45,
                  }}
                  dangerouslySetInnerHTML={{ __html: previewPages[safeIdx] || '' }}
                />
                <div style={{ display: 'flex', alignItems: 'center', gap: 8, fontSize: 12 }}>
                  <button className="cusc-btn compact" onClick={() => setPrintPreviewPage((p) => Math.max(1, p - 1))}>◀</button>
                  <span><strong>{lang === 'vi' ? 'Trang' : 'Page'} {safeIdx + 1} / {previewPages.length}</strong></span>
                  <button className="cusc-btn compact" onClick={() => setPrintPreviewPage((p) => Math.min(previewPages.length, p + 1))}>▶</button>
                </div>
              </div>
            </div>
          </div>
        );
      })()}
    </div>
  );
});
