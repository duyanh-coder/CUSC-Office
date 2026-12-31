import React, { useEffect, useRef, useState } from 'react';
import { EditorModule, ExcelUiState, Lang, RibbonTab, SelectionFormatState, WordContextType } from '../types';
import { FluentIcon } from '../icons/Office2024Icons';
import { createTranslator } from '../i18n/translations';
import { ColorPickerButton } from './ColorPickerButton';

interface RibbonProps {
  module: EditorModule;
  lang: Lang;
  activeTab: string;
  wordContext?: WordContextType;
  selectionFormat?: SelectionFormatState;
  formatPainterActive?: boolean;
  excelUiState?: ExcelUiState;
  onSelectTab: (tabId: string) => void;
  onCommand: (cmd: string, value?: string) => void;
}

function buildWordTabs(t: (k: string) => string, wordContext: WordContextType, lang: Lang): RibbonTab[] {
  const base: RibbonTab[] = [
    { id: 'file', label: t('tab.file'), isFile: true, groups: [] },
    { id: 'home', label: t('tab.home'), groups: [] },
    {
      id: 'edit',
      label: lang === 'vi' ? 'Chỉnh sửa' : 'Edit',
      groups: [
        {
          title: lang === 'vi' ? 'Lịch sử' : 'History',
          items: [
            { id: 'undo', label: 'Undo', icon: 'undo', command: 'undo', large: true, shortcut: 'Ctrl+Z', tooltipTitle: 'Undo', tooltipDesc: 'Undo last edit or formatting change.' },
            { id: 'redo', label: 'Redo', icon: 'redo', command: 'redo', large: true, shortcut: 'Ctrl+Y', tooltipTitle: 'Redo', tooltipDesc: 'Redo previously undone action.' },
          ],
        },
        {
          title: t('grp.clipboard'),
          items: [
            { id: 'paste', label: t('cmd.paste'), icon: 'paste', command: 'paste', large: true, shortcut: 'Ctrl+V' },
            { id: 'cut', label: t('cmd.cut'), icon: 'cut', command: 'cut', large: true, shortcut: 'Ctrl+X' },
            { id: 'copy', label: t('cmd.copy'), icon: 'copy', command: 'copy', large: true, shortcut: 'Ctrl+C' },
            { id: 'painter', label: t('cmd.painter'), icon: 'paintbrush', command: 'formatPainter', large: true },
          ],
        },
        {
          title: t('grp.editing'),
          items: [
            { id: 'find', label: t('cmd.find'), icon: 'search', command: 'toggleFindReplace', large: true, shortcut: 'Ctrl+H' },
            { id: 'selectAll', label: t('cmd.selectAll'), icon: 'book', command: 'selectAll', large: true, shortcut: 'Ctrl+A' },
          ],
        },
        {
          title: lang === 'vi' ? 'Chính tả & Ngữ pháp' : 'Spelling & Grammar',
          items: [
            { id: 'e-spell-toggle', label: lang === 'vi' ? 'Bật/Tắt Chính tả' : 'Spell Check', icon: 'book', command: 'toggleSpellCheck', large: true },
            { id: 'e-spell-hide', label: lang === 'vi' ? 'Ẩn gạch đỏ' : 'Hide Red Lines', icon: 'eraser', command: 'hideSpellErrors', large: true },
          ],
        },
        {
          title: t('grp.export'),
          items: [
            { id: 'open-docx', label: t('cmd.openDocx'), icon: 'open', command: 'openFile', large: true },
            { id: 'save-docx', label: t('cmd.saveDocx'), icon: 'save', command: 'saveDocx', large: true, primary: true },
            { id: 'print-doc', label: t('cmd.print'), icon: 'print', command: 'openPrintDialog', large: true, shortcut: 'Ctrl+P' },
            { id: 'export-pdf', label: t('cmd.exportPdf'), icon: 'pdf', command: 'exportPdf', large: true },
          ],
        },
      ],
    },
    {
      id: 'view',
      label: t('tab.view'),
      groups: [
        {
          title: t('grp.views'),
          items: [
            { id: 'print-layout', label: lang === 'vi' ? 'Ngắt trang' : 'Print Layout', icon: 'page-break', command: 'setViewMode', value: 'print', large: true },
            { id: 'web-layout', label: lang === 'vi' ? 'Toàn trang' : 'Web Layout', icon: 'columns', command: 'setViewMode', value: 'web', large: true },
            { id: 'outline-mode', label: 'Outline', icon: 'list-ul', command: 'setViewMode', value: 'outline', large: true },
            { id: 'read-mode', label: t('cmd.readMode'), icon: 'book', command: 'setViewMode', value: 'read', large: true },
          ],
        },
        {
          title: t('grp.show'),
          items: [
            { id: 'ruler', label: t('cmd.ruler'), icon: 'ruler', command: 'toggleRuler', large: true },
            { id: 'navpane', label: t('cmd.navPane'), icon: 'sidebar', command: 'toggleNavPane', large: true },
            { id: 'guides', label: lang === 'vi' ? 'Lề layout' : 'Margins', icon: 'margins', command: 'togglePageGuides', large: true },
          ],
        },
        {
          title: t('grp.zoom'),
          items: [
            { id: 'z-actual', label: lang === 'vi' ? '100% (Thật)' : 'Actual Size', icon: 'actual-size', command: 'zoomActual', large: true },
            { id: 'z-fit', label: lang === 'vi' ? 'Vừa trang' : 'Fit Page', icon: 'fit-page', command: 'zoomFitPage', large: true },
            { id: 'z-width', label: lang === 'vi' ? 'Vừa ngang' : 'Page Width', icon: 'page-width', command: 'zoomPageWidth', large: true },
            { id: 'z-multi', label: lang === 'vi' ? 'Nhiều trang' : 'Multiple Pages', icon: 'multi-page', command: 'zoomMultiPage', large: true },
          ],
        },
      ],
    },
    {
      id: 'insert',
      label: t('tab.insert'),
      groups: [
        {
          title: t('grp.pages'),
          items: [
            { id: 'cover', label: t('cmd.cover'), icon: 'book', command: 'insertCoverPage', large: true },
            { id: 'blank-page', label: 'Blank Page', icon: 'plus', command: 'insertPageBreak', large: true },
            { id: 'page-break', label: t('cmd.pageBreak'), icon: 'page-break', command: 'insertPageBreak', large: true },
          ],
        },
        {
          title: t('grp.illustrations'),
          items: [
            { id: 'picture', label: t('cmd.picture'), icon: 'image', command: 'insertImage', large: true },
            { id: 'shape-box', label: 'Shape', icon: 'plus', command: 'insertShape', large: true },
            { id: 'chart-blk', label: 'Chart', icon: 'table', command: 'insertChartPlaceholder', large: true },
          ],
        },
        {
          title: t('grp.links'),
          items: [
            { id: 'link', label: t('cmd.link'), icon: 'link', command: 'insertLink', large: true },
            { id: 'bookmark', label: 'Bookmark', icon: 'book', command: 'insertBookmark', large: true },
          ],
        },
        {
          title: t('grp.hf'),
          items: [
            { id: 'hf', label: t('cmd.hf'), icon: 'header-footer', command: 'toggleHeaderFooter', large: true },
            { id: 'hf-dlg', label: lang === 'vi' ? 'Số trang & HF' : 'Page Number', icon: 'plus', command: 'openHeaderFooterModal', large: true },
          ],
        },
        {
          title: t('grp.text'),
          items: [
            { id: 'callout', label: t('cmd.textBox'), icon: 'comment', command: 'insertTextBox', large: true },
            { id: 'date', label: t('cmd.date'), icon: 'plus', command: 'insertDateTime', large: true },
            { id: 'fn', label: t('cmd.footnote'), icon: 'plus', command: 'insertFootnote', large: true },
          ],
        },
        {
          title: t('grp.symbols'),
          items: [
            { id: 'eq', label: 'Equation', icon: 'sum', command: 'insertEquation', large: true },
            { id: 'sym-copy', label: t('cmd.symbol'), icon: 'omega', command: 'toggleSymbolBar', large: true },
          ],
        },
      ],
    },
    { id: 'format', label: lang === 'vi' ? 'Định dạng' : 'Format', groups: [] },
    {
      id: 'styles',
      label: lang === 'vi' ? 'Kiểu mẫu' : 'Styles',
      groups: [
        {
          title: t('grp.styles'),
          items: [
            { id: 's-norm', label: 'Normal', icon: 'book', command: 'formatBlock', value: 'P', large: true },
            { id: 's-h1', label: 'Heading 1', icon: 'book', command: 'formatBlock', value: 'H1', large: true },
            { id: 's-h2', label: 'Heading 2', icon: 'book', command: 'formatBlock', value: 'H2', large: true },
            { id: 's-h3', label: 'Heading 3', icon: 'book', command: 'formatBlock', value: 'H3', large: true },
            { id: 's-quote', label: 'Quote', icon: 'comment', command: 'formatBlock', value: 'BLOCKQUOTE', large: true },
          ],
        },
        {
          title: t('grp.docFormat'),
          items: [
            { id: 'theme-office', label: 'CUSC Office', icon: 'paintbrush', command: 'applyDocTheme', value: 'office', large: true },
            { id: 'theme-modern', label: 'Modern Serif', icon: 'paintbrush', command: 'applyDocTheme', value: 'serif', large: true },
            { id: 'clear', label: t('cmd.clearFmt'), icon: 'eraser', command: 'removeFormat', large: true },
          ],
        },
      ],
    },
    {
      id: 'table',
      label: lang === 'vi' ? 'Bảng' : 'Table',
      groups: [
        {
          title: t('grp.tables'),
          items: [
            { id: 'table-3x3', label: t('cmd.table3'), icon: 'table', command: 'insertTable', value: '3x3', large: true },
            { id: 'table-5x4', label: t('cmd.table5'), icon: 'table', command: 'insertTable', value: '5x4', large: true },
          ],
        },
        {
          title: lang === 'vi' ? 'Hàng & Cột' : 'Rows & Columns',
          items: [
            { id: 't-row-above', label: lang === 'vi' ? '+ Dòng trên' : 'Row Above', icon: 'plus', command: 'tableAddRowAbove', large: true },
            { id: 't-row-below', label: lang === 'vi' ? '+ Dòng dưới' : 'Row Below', icon: 'plus', command: 'tableAddRowBelow', large: true },
            { id: 't-col-right', label: lang === 'vi' ? '+ Cột phải' : 'Col Right', icon: 'columns', command: 'tableAddColRight', large: true },
            { id: 't-del-row', label: lang === 'vi' ? 'Xóa dòng' : 'Del Row', icon: 'eraser', command: 'tableDelRow', large: true },
            { id: 't-del-tbl', label: lang === 'vi' ? 'Xóa bảng' : 'Del Table', icon: 'eraser', command: 'tableDelete', large: true },
          ],
        },
        {
          title: lang === 'vi' ? 'Định dạng ô' : 'Table Style',
          items: [
            { id: 't-shade-blue', label: 'Header Blue', icon: 'highlight', command: 'tableCellBg', value: '#dce8f8', large: true },
            { id: 't-shade-gray', label: 'Soft Gray', icon: 'highlight', command: 'tableCellBg', value: '#f2f2f2', large: true },
            { id: 't-shade-clear', label: 'No Fill', icon: 'eraser', command: 'tableCellBg', value: 'transparent', large: true },
            { id: 't-border-all', label: 'Borders', icon: 'table', command: 'tableToggleBorders', large: true },
          ],
        },
      ],
    },
    {
      id: 'form',
      label: lang === 'vi' ? 'Biểu mẫu' : 'Form',
      groups: [
        {
          title: lang === 'vi' ? 'Trường biểu mẫu' : 'Form Fields',
          items: [
            { id: 'frm-text', label: 'Text Field', icon: 'comment', command: 'insertFormField', value: 'text', large: true },
            { id: 'frm-chk', label: 'Checkbox', icon: 'plus', command: 'insertFormField', value: 'checkbox', large: true },
            { id: 'frm-date', label: 'Date Field', icon: 'book', command: 'insertFormField', value: 'date', large: true },
            { id: 'frm-sig', label: 'Signature', icon: 'paintbrush', command: 'insertFormField', value: 'signature', large: true },
          ],
        },
      ],
    },
    {
      id: 'tools',
      label: lang === 'vi' ? 'Công cụ' : 'Tools',
      groups: [
        {
          title: t('grp.proofing'),
          items: [
            { id: 'wordcount', label: t('cmd.wordCount'), icon: 'book', command: 'showWordCount', large: true },
            { id: 'spell', label: 'Spell Check', icon: 'book', command: 'toggleSpellCheck', large: true },
          ],
        },
        {
          title: t('grp.toc'),
          items: [
            { id: 'toc', label: t('cmd.toc'), icon: 'book', command: 'insertTOC', large: true, primary: true },
            { id: 'cite', label: 'Citation', icon: 'comment', command: 'insertCitation', large: true },
          ],
        },
        {
          title: t('grp.speech'),
          items: [
            { id: 'readaloud', label: t('cmd.readAloud'), icon: 'speaker', command: 'readAloud', large: true },
            { id: 'stopread', label: 'Stop', icon: 'eraser', command: 'stopReadAloud', large: true },
          ],
        },
        {
          title: t('grp.tracking'),
          items: [
            { id: 'add-comment', label: t('cmd.comment'), icon: 'comment', command: 'insertComment', large: true },
            { id: 'track', label: 'Track Changes', icon: 'paintbrush', command: 'toggleTrackChanges', large: true },
          ],
        },
      ],
    },
    {
      id: 'window',
      label: lang === 'vi' ? 'Cửa sổ' : 'Window',
      groups: [
        {
          title: lang === 'vi' ? 'Quản lý Tab & Cửa sổ' : 'Windows & Apps',
          items: [
            { id: 'w-word', label: '+ CUSC Word', icon: 'plus', command: 'openNewWordTab', large: true },
            { id: 'w-excel', label: '+ CUSC Excel', icon: 'plus', command: 'openNewExcelTab', large: true },
            { id: 'w-ppt', label: '+ CUSC PPT', icon: 'plus', command: 'openNewPptTab', large: true },
          ],
        },
      ],
    },
    {
      id: 'help',
      label: lang === 'vi' ? 'Trợ giúp' : 'Help',
      groups: [
        {
          title: 'CUSC OFFICE',
          items: [
            { id: 'h-about', label: 'About CUSC', icon: 'book', command: 'showHelpModal', large: true },
            { id: 'h-keys', label: 'Shortcuts', icon: 'search', command: 'showHelpModal', large: true },
          ],
        },
      ],
    },
  ];

  if (wordContext === 'image') {
    base.push({
      id: 'ctx-image',
      label: lang === 'vi' ? 'Định dạng Ảnh' : 'Picture Format',
      groups: [
        {
          title: lang === 'vi' ? 'Kích thước & Cắt' : 'Size & Crop',
          items: [
            { id: 'img-25', label: '25%', icon: 'image', command: 'imageResize', value: '25%', large: true },
            { id: 'img-50', label: '50%', icon: 'image', command: 'imageResize', value: '50%', large: true },
            { id: 'img-100', label: '100%', icon: 'image', command: 'imageResize', value: '100%', large: true },
            { id: 'img-crop', label: 'Crop', icon: 'margins', command: 'imageToggleCrop', large: true },
          ],
        },
        {
          title: lang === 'vi' ? 'Sáng tối & Tương phản' : 'Brightness & Contrast',
          items: [
            { id: 'img-mixer', label: 'Adjustments', icon: 'paintbrush', command: 'imageToggleMixer', large: true, primary: true },
            { id: 'img-br-up', label: 'Bright +', icon: 'highlight', command: 'imageAdjust', value: 'bright+', large: true },
            { id: 'img-br-dn', label: 'Bright -', icon: 'highlight', command: 'imageAdjust', value: 'bright-', large: true },
            { id: 'img-ct-up', label: 'Contrast +', icon: 'paintbrush', command: 'imageAdjust', value: 'contrast+', large: true },
            { id: 'img-rst', label: 'Reset', icon: 'eraser', command: 'imageAdjust', value: 'reset', large: true },
          ],
        },
        {
          title: lang === 'vi' ? 'Xoay & Căn lề' : 'Arrange & Style',
          items: [
            { id: 'img-rot', label: 'Rotate 90°', icon: 'redo', command: 'imageRotate', large: true },
            { id: 'img-flip', label: 'Flip H', icon: 'replace', command: 'imageFlip', large: true },
            { id: 'img-left', label: 'Left', icon: 'align-left', command: 'imageAlign', value: 'left', large: true },
            { id: 'img-center', label: 'Center', icon: 'align-center', command: 'imageAlign', value: 'center', large: true },
            { id: 'img-right', label: 'Right', icon: 'align-right', command: 'imageAlign', value: 'right', large: true },
            { id: 'img-border', label: 'Border', icon: 'table', command: 'imageToggleBorder', large: true },
            { id: 'img-del', label: lang === 'vi' ? 'Xóa ảnh' : 'Delete', icon: 'eraser', command: 'imageDelete', large: true },
          ],
        },
      ],
    });
  } else if (wordContext === 'shape') {
    base.push({
      id: 'ctx-shape',
      label: lang === 'vi' ? 'Định dạng Khối' : 'Shape Format',
      groups: [
        {
          title: lang === 'vi' ? 'Màu nền & Xóa' : 'Shape Style',
          items: [
            { id: 'sh-blue', label: 'Blue Fill', icon: 'highlight', command: 'shapeFill', value: '#e8f1fb', large: true },
            { id: 'sh-green', label: 'Green Fill', icon: 'highlight', command: 'shapeFill', value: '#e8f5e9', large: true },
            { id: 'sh-amber', label: 'Amber Fill', icon: 'highlight', command: 'shapeFill', value: '#fff8e1', large: true },
            { id: 'sh-del', label: lang === 'vi' ? 'Xóa khối' : 'Delete', icon: 'eraser', command: 'shapeDelete', large: true },
          ],
        },
      ],
    });
  }

  return base;
}

function buildExcelTabs(t: (k: string) => string, lang: Lang): RibbonTab[] {
  return [
    { id: 'file', label: t('tab.file'), isFile: true, groups: [] },
    { id: 'home', label: t('tab.home'), groups: [] },
    {
      id: 'insert',
      label: t('tab.insert'),
      groups: [
        {
          title: 'Sheets',
          items: [
            { id: 'add-sheet', label: lang === 'vi' ? 'Thêm Sheet' : 'New Sheet', icon: 'sheet-add', command: 'addSheet', large: true, primary: true },
            { id: 'dup-sheet', label: lang === 'vi' ? 'Nhân bản' : 'Duplicate', icon: 'sheet-dup', command: 'duplicateSheet', large: true },
            { id: 'del-sheet', label: lang === 'vi' ? 'Xóa Sheet' : 'Delete Sheet', icon: 'sheet-del', command: 'deleteSheet', large: true },
          ],
        },
        {
          title: 'Cells',
          items: [
            { id: 'ins-row', label: '+ Row', icon: 'row-add', command: 'insertRow', large: true },
            { id: 'ins-col', label: '+ Col', icon: 'col-add', command: 'insertCol', large: true },
          ],
        },
        {
          title: lang === 'vi' ? 'Biểu đồ & Ghi chú' : 'Charts & Notes',
          items: [
            { id: 'add-chart', label: lang === 'vi' ? 'Biểu đồ cột' : 'Bar Chart', icon: 'chart-bar', command: 'insertChart', large: true },
            { id: 'ins-note', label: lang === 'vi' ? 'Ghi chú ô' : 'Cell Note', icon: 'comment', command: 'addNote', large: true },
          ],
        },
      ],
    },
    {
      id: 'page_layout',
      label: t('tab.page_layout'),
      groups: [
        {
          title: t('grp.pageSetup'),
          dialogCommand: 'openExcelPageSetupDialog',
          dialogTitle: lang === 'vi' ? 'Thiết lập trang (Page Setup)' : 'Page Setup',
          items: [
            { id: 'ex-port', label: lang === 'vi' ? 'Khổ Dọc' : 'Portrait', icon: 'page-break', command: 'setOrientation', value: 'portrait', large: true },
            { id: 'ex-land', label: lang === 'vi' ? 'Khổ Ngang' : 'Landscape', icon: 'columns', command: 'setOrientation', value: 'landscape', large: true },
            { id: 'ex-set-pa', label: lang === 'vi' ? 'Đặt vùng in' : 'Set Print Area', icon: 'print-area', command: 'setPrintArea', large: true },
            { id: 'ex-clr-pa', label: lang === 'vi' ? 'Xóa vùng in' : 'Clear Print Area', icon: 'filter-clear', command: 'clearPrintArea', large: true },
            { id: 'ex-grid', label: 'Gridlines', icon: 'table', command: 'toggleGridlines', large: true },
            { id: 'ex-preview', label: lang === 'vi' ? 'Xem trước in' : 'Print Preview', icon: 'print-preview', command: 'openPrintPreview', large: true, primary: true },
            { id: 'print', label: t('cmd.print'), icon: 'print', command: 'openPrintDialog', large: true },
            { id: 'pdf', label: t('cmd.exportPdf'), icon: 'pdf', command: 'exportPdf', large: true },
          ],
        },
      ],
    },
    {
      id: 'formulas',
      label: t('tab.formulas'),
      groups: [
        {
          title: 'Function Library',
          dialogCommand: 'openFxDialog',
          dialogTitle: lang === 'vi' ? 'Danh sách hàm Excel (Insert Function)' : 'Insert Function (fx)',
          items: [
            { id: 'fx-dlg', label: 'Insert fx', icon: 'fx', command: 'openFxModal', large: true, primary: true },
            { id: 'f-sum', label: 'SUM', icon: 'sum', command: 'insertFormula', value: '=SUM(D2:D3)', large: true },
            { id: 'f-avg', label: 'AVERAGE', icon: 'fn-avg', command: 'insertFormula', value: '=AVERAGE(D2:D3)', large: true },
            { id: 'f-min', label: 'MIN', icon: 'fn-min', command: 'insertFormula', value: '=MIN(D2:D3)', large: true },
            { id: 'f-max', label: 'MAX', icon: 'fn-max', command: 'insertFormula', value: '=MAX(D2:D3)', large: true },
            { id: 'f-cnt', label: 'COUNT', icon: 'fn-count', command: 'insertFormula', value: '=COUNT(D2:D3)', large: true },
            { id: 'f-cnta', label: 'COUNTA', icon: 'fn-count', command: 'insertFormula', value: '=COUNTA(A2:A3)', large: true },
            { id: 'f-if', label: 'IF', icon: 'fn-if', command: 'insertFormula', value: '=IF(B2>5,"High","Low")', large: true },
            { id: 'f-rnd', label: 'ROUND', icon: 'fn-round', command: 'insertFormula', value: '=ROUND(D2,0)', large: true },
            { id: 'f-abs', label: 'ABS', icon: 'fn-abs', command: 'insertFormula', value: '=ABS(B2)', large: true },
            { id: 'f-sqrt', label: 'SQRT', icon: 'fn-sqrt', command: 'insertFormula', value: '=SQRT(B2)', large: true },
          ],
        },
        {
          title: 'Formula Auditing',
          items: [
            { id: 'f-show', label: 'Show Formulas', icon: 'book', command: 'toggleShowFormulas', large: true },
          ],
        },
      ],
    },
    {
      id: 'data',
      label: t('tab.data'),
      groups: [
        {
          title: lang === 'vi' ? 'Sắp xếp & Lọc (Sort & Filter)' : 'Sort & Filter',
          dialogCommand: 'openSortDialog',
          dialogTitle: lang === 'vi' ? 'Sắp xếp nâng cao (Custom Sort)' : 'Custom Sort',
          items: [
            { id: 'sort-a', label: 'Sort A→Z', icon: 'sort-asc', command: 'sortAsc', large: true },
            { id: 'sort-z', label: 'Sort Z→A', icon: 'sort-desc', command: 'sortDesc', large: true },
            { id: 'sort-custom', label: lang === 'vi' ? 'Sort nâng cao' : 'Custom Sort', icon: 'sort-custom', command: 'openSortModal', large: true },
            { id: 'auto-filter', label: 'Filter', icon: 'filter', command: 'toggleAutoFilter', large: true, primary: true },
            { id: 'clear-filter', label: lang === 'vi' ? 'Bỏ lọc' : 'Clear Filter', icon: 'filter-clear', command: 'clearFilters', large: true },
          ],
        },
        {
          title: lang === 'vi' ? 'Công cụ dữ liệu' : 'Data Tools',
          items: [
            { id: 'dedup', label: lang === 'vi' ? 'Xóa trùng lặp' : 'Remove Dups', icon: 'dedup', command: 'removeDuplicates', large: true },
            { id: 'trim-ws', label: 'Trim Spaces', icon: 'trim', command: 'trimWhitespace', large: true },
            { id: 'clear-cell', label: 'Clear Cell', icon: 'clear-cell', command: 'clearCell', large: true },
          ],
        },
      ],
    },
    {
      id: 'review',
      label: t('tab.review'),
      groups: [
        {
          title: t('grp.comments'),
          items: [
            { id: 'ex-note', label: 'Cell Note', icon: 'comment', command: 'addNote', large: true },
            { id: 'ex-clr-note', label: lang === 'vi' ? 'Xóa ghi chú' : 'Clear Note', icon: 'comment-del', command: 'clearNote', large: true },
          ],
        },
      ],
    },
    {
      id: 'view',
      label: t('tab.view'),
      groups: [
        {
          title: t('grp.show'),
          items: [
            { id: 'v-grid', label: 'Gridlines', icon: 'table', command: 'toggleGridlines', large: true },
            { id: 'v-fx', label: 'Formula Bar', icon: 'fx', command: 'toggleFormulaBar', large: true },
            { id: 'v-hdr', label: 'Headings', icon: 'columns', command: 'toggleHeadings', large: true },
            { id: 'v-freeze', label: lang === 'vi' ? 'Cố định dòng 1' : 'Freeze Top Row', icon: 'freeze', command: 'toggleFreezeTopRow', large: true },
          ],
        },
        {
          title: t('grp.zoom'),
          items: [
            { id: 'z-actual', label: lang === 'vi' ? '100% (Thật)' : 'Actual Size', icon: 'actual-size', command: 'zoomActual', large: true },
            { id: 'z-fit', label: lang === 'vi' ? 'Vừa trang' : 'Fit Page', icon: 'fit-page', command: 'zoomFitPage', large: true },
            { id: 'z-width', label: lang === 'vi' ? 'Vừa ngang' : 'Page Width', icon: 'page-width', command: 'zoomPageWidth', large: true },
            { id: 'z-multi', label: lang === 'vi' ? 'Nhiều trang' : 'Multiple Pages', icon: 'multi-page', command: 'zoomMultiPage', large: true },
          ],
        },
      ],
    },
  ];
}

function buildPptTabs(t: (k: string) => string, lang: Lang): RibbonTab[] {
  return [
    { id: 'file', label: t('tab.file'), isFile: true, groups: [] },
    {
      id: 'home',
      label: t('tab.home'),
      groups: [
        {
          title: 'Slides',
          items: [
            { id: 'new-slide', label: lang === 'vi' ? 'Thêm Slide' : 'New Slide', icon: 'plus', command: 'addSlide', large: true, primary: true },
            { id: 'dup-slide', label: lang === 'vi' ? 'Nhân bản' : 'Duplicate', icon: 'copy', command: 'duplicateSlide', large: true },
            { id: 'del-slide', label: lang === 'vi' ? 'Xóa Slide' : 'Delete Slide', icon: 'sheet-del', command: 'deleteSlide', large: true },
            { id: 'ppt-fp', label: 'Format Paint', icon: 'paintbrush', command: 'formatPainter', large: true },
          ],
        },
        {
          title: 'Textbox',
          items: [
            { id: 'add-tb', label: '+ Textbox', icon: 'plus', command: 'addTextbox', large: true },
            { id: 'del-tb', label: lang === 'vi' ? 'Xóa khung' : 'Delete Box', icon: 'clear-cell', command: 'deleteTextbox', large: true },
            { id: 'tb-bold', label: 'B', icon: 'bold', command: 'boxBold', compact: true },
            { id: 'tb-italic', label: 'I', icon: 'italic', command: 'boxItalic', compact: true },
            { id: 'tb-ul', label: 'U', icon: 'underline', command: 'boxUnderline', compact: true },
            { id: 'tb-al', label: 'Left', icon: 'align-left', command: 'boxAlign', value: 'left', compact: true },
            { id: 'tb-ac', label: 'Center', icon: 'align-center', command: 'boxAlign', value: 'center', compact: true },
            { id: 'tb-ar', label: 'Right', icon: 'align-right', command: 'boxAlign', value: 'right', compact: true },
            { id: 'tb-fup', label: 'A+', command: 'boxFontUp', compact: true },
            { id: 'tb-fdn', label: 'A-', command: 'boxFontDown', compact: true },
          ],
        },
        {
          title: t('grp.export'),
          items: [
            { id: 'open-pptx', label: 'Open .pptx', icon: 'open', command: 'openFile', large: true },
            { id: 'save-pptx', label: 'Save .pptx', icon: 'save', command: 'savePptx', large: true },
            { id: 'ppt-print', label: t('cmd.print'), icon: 'print', command: 'openPrintDialog', large: true },
            { id: 'export-pdf', label: t('cmd.exportPdf'), icon: 'pdf', command: 'exportPdf', large: true },
          ],
        },
      ],
    },
    {
      id: 'insert',
      label: t('tab.insert'),
      groups: [
        {
          title: 'Textbox & Callouts',
          items: [
            { id: 'ins-tb', label: 'Textbox', icon: 'plus', command: 'addTextbox', large: true, primary: true },
            { id: 'ins-title', label: 'Title Box', icon: 'bold', command: 'addTitleBox', large: true },
            { id: 'ins-callout', label: 'Callout Box', icon: 'comment', command: 'addCalloutBox', large: true },
          ],
        },
      ],
    },
    {
      id: 'design',
      label: t('tab.design'),
      groups: [
        {
          title: 'Themes',
          items: [
            { id: 't-light', label: 'Light', command: 'setTheme', value: 'light', large: true },
            { id: 't-blue', label: 'Blue', command: 'setTheme', value: 'blue', large: true },
            { id: 't-dark', label: 'Dark', command: 'setTheme', value: 'dark', large: true },
            { id: 't-warm', label: 'Warm', command: 'setTheme', value: 'warm', large: true },
          ],
        },
        {
          title: 'Layouts',
          items: [
            { id: 'l-title', label: 'Title Slide', icon: 'table', command: 'setLayout', value: 'title', large: true },
            { id: 'l-content', label: 'Title + Body', icon: 'columns', command: 'setLayout', value: 'title-content', large: true },
            { id: 'l-two', label: '2 Columns', icon: 'columns', command: 'setLayout', value: 'two-column', large: true },
          ],
        },
      ],
    },
    {
      id: 'transitions',
      label: lang === 'vi' ? 'Chuyển trang' : 'Transitions',
      groups: [
        {
          title: lang === 'vi' ? 'Hiệu ứng chuyển Slide' : 'Page Transition',
          items: [
            { id: 'tr-none', label: 'None', command: 'setTransition', value: 'none', large: true },
            { id: 'tr-fade', label: 'Fade', icon: 'play', command: 'setTransition', value: 'fade', large: true },
            { id: 'tr-slide', label: 'Slide Left', icon: 'indent-dec', command: 'setTransition', value: 'slide-left', large: true },
            { id: 'tr-up', label: 'Slide Up', icon: 'fn-max', command: 'setTransition', value: 'slide-up', large: true },
            { id: 'tr-zoom', label: 'Zoom', icon: 'search', command: 'setTransition', value: 'zoom', large: true },
            { id: 'tr-wipe', label: 'Wipe', icon: 'replace', command: 'setTransition', value: 'wipe', large: true },
          ],
        },
        {
          title: lang === 'vi' ? 'Áp dụng' : 'Timing',
          items: [
            { id: 'tr-prev', label: lang === 'vi' ? 'Xem thử' : 'Preview', icon: 'play', command: 'previewSlide', large: true, primary: true },
            { id: 'tr-all', label: lang === 'vi' ? 'Áp dụng tất cả' : 'Apply All', icon: 'copy', command: 'applyTransitionAll', large: true },
          ],
        },
      ],
    },
    {
      id: 'animations',
      label: lang === 'vi' ? 'Hoạt ảnh' : 'Animations',
      groups: [
        {
          title: lang === 'vi' ? 'Hiệu ứng Textbox đang chọn' : 'Textbox Animation',
          items: [
            { id: 'an-none', label: 'None', command: 'setBoxAnimation', value: 'none', large: true },
            { id: 'an-fade', label: 'Fade In', icon: 'play', command: 'setBoxAnimation', value: 'fade', large: true },
            { id: 'an-left', label: 'Fly Left', icon: 'indent-inc', command: 'setBoxAnimation', value: 'fly-left', large: true },
            { id: 'an-btm', label: 'Fly Bottom', icon: 'fn-max', command: 'setBoxAnimation', value: 'fly-bottom', large: true },
            { id: 'an-zoom', label: 'Zoom In', icon: 'search', command: 'setBoxAnimation', value: 'zoom', large: true },
            { id: 'an-bnc', label: 'Bounce', icon: 'omega', command: 'setBoxAnimation', value: 'bounce', large: true },
          ],
        },
        {
          title: lang === 'vi' ? 'Xem thử' : 'Preview',
          items: [
            { id: 'an-prev', label: lang === 'vi' ? 'Chạy thử' : 'Preview', icon: 'play', command: 'previewSlide', large: true, primary: true },
          ],
        },
      ],
    },
    {
      id: 'slideshow',
      label: t('tab.slideshow'),
      groups: [
        {
          title: lang === 'vi' ? 'Chế độ trình chiếu' : 'Start Slide Show',
          items: [
            { id: 'play-beg', label: lang === 'vi' ? 'Từ đầu (F5)' : 'From Start (F5)', icon: 'play', command: 'startShowBeginning', large: true, primary: true },
            { id: 'play-cur', label: lang === 'vi' ? 'Từ trang này' : 'From Current', icon: 'play', command: 'startShowCurrent', large: true },
            { id: 'play-pres', label: lang === 'vi' ? 'Presenter View' : 'Presenter View', icon: 'columns', command: 'startPresenterView', large: true },
            { id: 'play-dual', label: lang === 'vi' ? 'Màn hình phụ' : '2nd Monitor', icon: 'sidebar', command: 'openAudienceWindow', large: true },
            { id: 'play-loop', label: lang === 'vi' ? 'Tự chạy (Loop)' : 'Auto Loop', icon: 'redo', command: 'toggleAutoLoop', large: true },
          ],
        },
      ],
    },
  ];
}

export const Ribbon: React.FC<RibbonProps> = ({
  module,
  lang,
  activeTab,
  wordContext = 'none',
  selectionFormat = { fontName: 'Calibri', fontSize: '3', bold: false, italic: false, underline: false, strike: false },
  formatPainterActive = false,
  excelUiState,
  onSelectTab,
  onCommand,
}) => {
  const t = createTranslator(lang);
  const [collapsed, setCollapsed] = useState(false);
  const [fileMenuOpen, setFileMenuOpen] = useState(false);
  const [borderMenuOpen, setBorderMenuOpen] = useState(false);
  const [borderMenuPos, setBorderMenuPos] = useState({ x: 200, y: 140 });
  const borderWrapRef = useRef<HTMLDivElement>(null);
  const fileWrapRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    if (!borderMenuOpen && !fileMenuOpen) return;
    const onDown = (e: MouseEvent) => {
      const target = e.target as Node;
      if (borderMenuOpen && borderWrapRef.current && !borderWrapRef.current.contains(target)) {
        setBorderMenuOpen(false);
      }
      if (fileMenuOpen && fileWrapRef.current && !fileWrapRef.current.contains(target)) {
        setFileMenuOpen(false);
      }
    };
    window.addEventListener('mousedown', onDown);
    return () => window.removeEventListener('mousedown', onDown);
  }, [borderMenuOpen, fileMenuOpen]);
  const [fileMenuPos, setFileMenuPos] = useState({ x: 8, y: 104 });
  const [hoveredItem, setHoveredItem] = useState<{ title: string; desc?: string; shortcut?: string; x: number; y: number } | null>(null);

  const tabs = module === 'word' ? buildWordTabs(t, wordContext, lang) : module === 'excel' ? buildExcelTabs(t, lang) : buildPptTabs(t, lang);
  const accent = module === 'word' ? '#185abd' : module === 'excel' ? '#107c41' : '#c43e1c';
  const currentTab = tabs.find((tab) => tab.id === activeTab) || tabs.find((tab) => tab.id === 'home') || tabs[1];

  const renderLauncher = (cmd: string, title: string) => (
    <button
      type="button"
      className="cusc-ribbon-launcher"
      title={title}
      onClick={() => onCommand(cmd)}
    >
      <svg width="10" height="10" viewBox="0 0 12 12" fill="none" stroke="currentColor" strokeWidth="1.4" strokeLinecap="round" strokeLinejoin="round">
        <path d="M2 10L10 2" />
        <path d="M4.5 2H10V7.5" />
      </svg>
    </button>
  );

  const tip = (title: string, desc?: string, shortcut?: string) => ({
    onMouseEnter: (e: React.MouseEvent<HTMLElement>) => {
      const rect = e.currentTarget.getBoundingClientRect();
      setHoveredItem({ title, desc, shortcut, x: Math.min(rect.left, window.innerWidth - 260), y: rect.bottom + 6 });
    },
    onMouseLeave: () => setHoveredItem(null),
  });

  return (
    <div
      className="cusc-ribbon"
      style={{ ['--active-accent' as string]: accent }}
      onMouseDown={(e) => {
        const tag = (e.target as HTMLElement).tagName;
        if (tag !== 'SELECT' && tag !== 'OPTION' && tag !== 'INPUT') {
          e.preventDefault();
        }
      }}
    >
      <div className="cusc-ribbon-tabs">
        {tabs.map((tab) => (
          <button
            key={tab.id}
            className={`cusc-ribbon-tab ${tab.isFile ? 'file-tab' : ''} ${tab.id.startsWith('ctx-') ? 'contextual' : ''} ${activeTab === tab.id && !collapsed ? 'active' : ''}`}
            onClick={(e) => {
              if (tab.isFile) {
                const r = e.currentTarget.getBoundingClientRect();
                setFileMenuPos({ x: r.left, y: r.bottom + 2 });
                setFileMenuOpen((v) => !v);
                return;
              }
              setFileMenuOpen(false);
              onSelectTab(tab.id);
              if (collapsed) setCollapsed(false);
            }}
            onDoubleClick={() => !tab.isFile && setCollapsed((c) => !c)}
          >
            {tab.label}
          </button>
        ))}

        {collapsed && (
          <button
            className="cusc-ribbon-toggle"
            style={{ marginLeft: 'auto' }}
            title={t('ribbon.expand')}
            onClick={() => setCollapsed(false)}
          >
            ▼
          </button>
        )}
      </div>

      {!collapsed && currentTab && (
        <div className="cusc-ribbon-body-wrap">
          {module === 'word' && currentTab.id === 'home' ? (
            <div className="cusc-ribbon-body">
              {/* Clipboard */}
              <div className="cusc-ribbon-group">
                <div className="cusc-ribbon-row">
                  <button className="cusc-btn large" onClick={() => onCommand('paste')} {...tip(t('cmd.paste'), t('tip.paste'), 'Ctrl+V')}>
                    <FluentIcon name="paste" size={20} />
                    <span>{t('cmd.paste')}</span>
                  </button>
                  <div className="cusc-ribbon-rows">
                    <button className="cusc-btn compact" onClick={() => onCommand('cut')} {...tip(t('cmd.cut'), t('tip.cut'), 'Ctrl+X')}>
                      <FluentIcon name="cut" size={16} />
                    </button>
                    <button className="cusc-btn compact" onClick={() => onCommand('copy')} {...tip(t('cmd.copy'), t('tip.copy'), 'Ctrl+C')}>
                      <FluentIcon name="copy" size={16} />
                    </button>
                  </div>
                  <button className={`cusc-btn large ${formatPainterActive ? 'active-fmt' : ''}`} onClick={() => onCommand('formatPainter')} {...tip(t('cmd.painter'), t('tip.painter'))}>
                    <FluentIcon name="paintbrush" size={20} />
                    <span>{t('cmd.painter')}</span>
                  </button>
                </div>
                <div className="cusc-ribbon-group-title">{t('grp.clipboard')}</div>
              </div>

              {/* Font */}
              <div className="cusc-ribbon-group">
                <div className="cusc-ribbon-rows">
                  <div className="cusc-ribbon-row">
                    <select
                      className="cusc-select"
                      style={{ minWidth: 120 }}
                      value={selectionFormat.fontName}
                      onChange={(e) => e.target.value && onCommand('fontName', e.target.value)}
                    >
                      <option value=""> </option>
                      <option value="Calibri">Calibri</option>
                      <option value="Segoe UI">Segoe UI</option>
                      <option value="Times New Roman">Times New Roman</option>
                      <option value="Arial">Arial</option>
                      <option value="Georgia">Georgia</option>
                      <option value="Consolas">Consolas</option>
                    </select>
                    <select
                      className="cusc-select"
                      style={{ minWidth: 48 }}
                      value={selectionFormat.fontSize}
                      onChange={(e) => e.target.value && onCommand('fontSize', e.target.value)}
                    >
                      <option value=""> </option>
                      <option value="1">8</option>
                      <option value="2">10</option>
                      <option value="3">12</option>
                      <option value="4">14</option>
                      <option value="5">18</option>
                      <option value="6">24</option>
                      <option value="7">36</option>
                    </select>
                    <button className="cusc-btn compact" onClick={() => onCommand('growFont')} {...tip(t('cmd.grow'), t('tip.grow'))}>A+</button>
                    <button className="cusc-btn compact" onClick={() => onCommand('shrinkFont')} {...tip(t('cmd.shrink'), t('tip.shrink'))}>A-</button>
                    <button className="cusc-btn compact" onClick={() => onCommand('toggleCase')} {...tip('Change Case', 'UPPERCASE / lowercase')}>Aa</button>
                  </div>
                  <div className="cusc-ribbon-row">
                    <button className={`cusc-btn compact ${selectionFormat.bold ? 'active-fmt' : ''}`} onClick={() => onCommand('bold')} {...tip(t('cmd.bold'), t('tip.bold'), 'Ctrl+B')}><FluentIcon name="bold" size={16} /></button>
                    <button className={`cusc-btn compact ${selectionFormat.italic ? 'active-fmt' : ''}`} onClick={() => onCommand('italic')} {...tip(t('cmd.italic'), t('tip.italic'), 'Ctrl+I')}><FluentIcon name="italic" size={16} /></button>
                    <button className={`cusc-btn compact ${selectionFormat.underline ? 'active-fmt' : ''}`} onClick={() => onCommand('underline')} {...tip(t('cmd.underline'), t('tip.underline'), 'Ctrl+U')}><FluentIcon name="underline" size={16} /></button>
                    <button className={`cusc-btn compact ${selectionFormat.strike ? 'active-fmt' : ''}`} onClick={() => onCommand('strikeThrough')} {...tip(t('cmd.strike'), t('tip.strike'))}><FluentIcon name="strike" size={16} /></button>
                    <button className="cusc-btn compact" onClick={() => onCommand('superscript')} {...tip(t('cmd.sup'), t('tip.sup'))}><FluentIcon name="sup" size={16} /></button>
                    <button className="cusc-btn compact" onClick={() => onCommand('subscript')} {...tip(t('cmd.sub'), t('tip.sub'))}><FluentIcon name="sub" size={16} /></button>
                    <ColorPickerButton
                      title={lang === 'vi' ? 'Màu chữ (Font Color)' : 'Font Color'}
                      lang={lang}
                      defaultColor="#1f1f1f"
                      resetValue="#1f1f1f"
                      resetLabel={lang === 'vi' ? 'Tự động (Automatic)' : 'Automatic'}
                      icon={<span style={{ fontWeight: 700, fontSize: 13 }}>A</span>}
                      onSelectColor={(c) => onCommand('foreColor', c)}
                    />
                    <ColorPickerButton
                      title={lang === 'vi' ? 'Màu nền chữ (Background Color)' : 'Background Color'}
                      lang={lang}
                      defaultColor="#fff59d"
                      resetValue="transparent"
                      resetLabel={lang === 'vi' ? 'Không tô nền (Hủy)' : 'No Color'}
                      icon={<span style={{ fontWeight: 700, fontSize: 11, background: '#fff59d', padding: '0 2px', borderRadius: 2 }}>ab</span>}
                      onSelectColor={(c) => onCommand('hiliteColor', c)}
                    />
                    <button className="cusc-btn compact" onClick={() => onCommand('removeFormat')} {...tip(t('cmd.clearFmt'), t('tip.clearFmt'))}><FluentIcon name="eraser" size={16} /></button>
                  </div>
                </div>
                <div className="cusc-ribbon-group-title">
                  {t('grp.font')}
                  {renderLauncher('openFontDialog', lang === 'vi' ? 'Cài đặt phông chữ chi tiết (Font)' : 'Font Settings')}
                </div>
              </div>

              {/* Paragraph */}
              <div className="cusc-ribbon-group">
                <div className="cusc-ribbon-rows">
                  <div className="cusc-ribbon-row">
                    <button className="cusc-btn compact" onClick={() => onCommand('insertUnorderedList')} {...tip(t('cmd.ul'), t('tip.ul'))}><FluentIcon name="list-ul" size={16} /></button>
                    <button className="cusc-btn compact" onClick={() => onCommand('insertOrderedList')} {...tip(t('cmd.ol'), t('tip.ol'))}><FluentIcon name="list-ol" size={16} /></button>
                    <button className="cusc-btn compact" onClick={() => onCommand('outdent')} {...tip(t('cmd.outdent'), t('tip.outdent'))}><FluentIcon name="indent-dec" size={16} /></button>
                    <button className="cusc-btn compact" onClick={() => onCommand('indent')} {...tip(t('cmd.indent'), t('tip.indent'))}><FluentIcon name="indent-inc" size={16} /></button>
                    <button className="cusc-btn compact" onClick={() => onCommand('cycleLineSpacing')} {...tip(t('cmd.lineSpacing'), t('tip.lineSpacing'))}><FluentIcon name="line-spacing" size={16} /></button>
                    <button className="cusc-btn compact" onClick={() => onCommand('toggleFormattingMarks')} {...tip('Show/Hide ¶', 'Toggle paragraph marks.')}>¶</button>
                  </div>
                  <div className="cusc-ribbon-row">
                    <button className="cusc-btn compact" onClick={() => onCommand('justifyLeft')} {...tip(t('cmd.alignLeft'), t('tip.alignLeft'))}><FluentIcon name="align-left" size={16} /></button>
                    <button className="cusc-btn compact" onClick={() => onCommand('justifyCenter')} {...tip(t('cmd.alignCenter'), t('tip.alignCenter'))}><FluentIcon name="align-center" size={16} /></button>
                    <button className="cusc-btn compact" onClick={() => onCommand('justifyRight')} {...tip(t('cmd.alignRight'), t('tip.alignRight'))}><FluentIcon name="align-right" size={16} /></button>
                    <button className="cusc-btn compact" onClick={() => onCommand('justifyFull')} {...tip(t('cmd.alignJustify'), t('tip.alignJustify'))}><FluentIcon name="align-justify" size={16} /></button>
                    <ColorPickerButton
                      title={lang === 'vi' ? 'Màu nền đoạn (Paragraph Shading)' : 'Paragraph Shading'}
                      lang={lang}
                      defaultColor="#eaf3fc"
                      resetValue="transparent"
                      resetLabel={lang === 'vi' ? 'Không tô nền (Hủy)' : 'No Fill'}
                      icon={<span style={{ fontSize: 13 }}>🎨</span>}
                      onSelectColor={(c) => onCommand('paraShading', c)}
                    />
                    <button className="cusc-btn compact" onClick={() => onCommand('toggleParaBorder')} {...tip('Borders', 'Add paragraph border.')}><FluentIcon name="table" size={16} /></button>
                  </div>
                </div>
                <div className="cusc-ribbon-group-title">
                  {t('grp.paragraph')}
                  {renderLauncher('openParagraphDialog', lang === 'vi' ? 'Cài đặt đoạn văn chi tiết (Paragraph)' : 'Paragraph Settings')}
                </div>
              </div>

              {/* Styles */}
              <div className="cusc-ribbon-group">
                <div className="cusc-style-gallery">
                  <button className="cusc-style-card" onClick={() => onCommand('formatBlock', 'P')}><span>Normal</span></button>
                  <button className="cusc-style-card" onClick={() => onCommand('formatBlock', 'H1')}><strong style={{ fontSize: 13 }}>Heading 1</strong></button>
                  <button className="cusc-style-card" onClick={() => onCommand('formatBlock', 'H2')}><strong style={{ fontSize: 12, color: '#185abd' }}>Heading 2</strong></button>
                  <button className="cusc-style-card" onClick={() => onCommand('formatBlock', 'H3')}><em>Heading 3</em></button>
                  <button className="cusc-style-card" onClick={() => onCommand('formatBlock', 'BLOCKQUOTE')}><span>Quote</span></button>
                </div>
                <div className="cusc-ribbon-group-title">{t('grp.styles')}</div>
              </div>

              {/* Editing */}
              <div className="cusc-ribbon-group">
                <div className="cusc-ribbon-row">
                  <button className="cusc-btn large" onClick={() => onCommand('toggleFindReplace')} {...tip(t('cmd.find'), t('tip.find'), 'Ctrl+H')}>
                    <FluentIcon name="search" size={20} />
                    <span>{t('cmd.find')}</span>
                  </button>
                  <button className="cusc-btn large" onClick={() => onCommand('selectAll')} {...tip(t('cmd.selectAll'), t('tip.selectAll'), 'Ctrl+A')}>
                    <FluentIcon name="book" size={20} />
                    <span>{t('cmd.selectAll')}</span>
                  </button>
                </div>
                <div className="cusc-ribbon-group-title">{t('grp.editing')}</div>
              </div>
            </div>
          ) : module === 'excel' && currentTab.id === 'home' ? (
            <div className="cusc-ribbon-body">
              {/* Clipboard & Format Painter */}
              <div className="cusc-ribbon-group">
                <div className="cusc-ribbon-row">
                  <button className="cusc-btn large" onClick={() => onCommand('pasteCells')} {...tip(lang === 'vi' ? 'Dán' : 'Paste', undefined, 'Ctrl+V')}>
                    <FluentIcon name="paste" size={18} />
                    <span>{lang === 'vi' ? 'Dán' : 'Paste'}</span>
                  </button>
                  <div className="cusc-ribbon-rows">
                    <button className="cusc-btn compact" onClick={() => onCommand('cutCells')} {...tip(lang === 'vi' ? 'Cắt' : 'Cut', undefined, 'Ctrl+X')}><FluentIcon name="cut" size={14} /> {lang === 'vi' ? 'Cắt' : 'Cut'}</button>
                    <button className="cusc-btn compact" onClick={() => onCommand('copyCells')} {...tip(lang === 'vi' ? 'Sao chép' : 'Copy', undefined, 'Ctrl+C')}><FluentIcon name="copy" size={14} /> {lang === 'vi' ? 'Chép' : 'Copy'}</button>
                  </div>
                  <button className={`cusc-btn large ${formatPainterActive ? 'active-fmt' : ''}`} onClick={() => onCommand('formatPainter')} {...tip('Format Painter', lang === 'vi' ? 'Sao chép định dạng ô' : 'Copy formatting from selected cell')}>
                    <FluentIcon name="paintbrush" size={18} />
                    <span>Format Paint</span>
                  </button>
                </div>
                <div className="cusc-ribbon-group-title">{t('grp.clipboard')}</div>
              </div>

              {/* Font & Color */}
              <div className="cusc-ribbon-group">
                <div className="cusc-ribbon-rows">
                  <div className="cusc-ribbon-row">
                    <button className={`cusc-btn compact ${excelUiState?.bold ? 'active-fmt' : ''}`} onClick={() => onCommand('toggleBold')} {...tip(t('cmd.bold'), t('tip.bold'), 'Ctrl+B')}><FluentIcon name="bold" size={16} /></button>
                    <button className={`cusc-btn compact ${excelUiState?.italic ? 'active-fmt' : ''}`} onClick={() => onCommand('toggleItalic')} {...tip(t('cmd.italic'), t('tip.italic'), 'Ctrl+I')}><FluentIcon name="italic" size={16} /></button>
                    <button className={`cusc-btn compact ${excelUiState?.underline ? 'active-fmt' : ''}`} onClick={() => onCommand('toggleUnderline')} {...tip(t('cmd.underline'), t('tip.underline'), 'Ctrl+U')}><FluentIcon name="underline" size={16} /></button>
                    <ColorPickerButton
                      title={lang === 'vi' ? 'Màu chữ (Font Color)' : 'Font Color'}
                      lang={lang}
                      defaultColor="#1f1f1f"
                      resetValue="#1f1f1f"
                      icon={<span style={{ fontWeight: 700, fontSize: 13 }}>A</span>}
                      onSelectColor={(c) => onCommand('foreColor', c)}
                    />
                    <ColorPickerButton
                      title={lang === 'vi' ? 'Màu nền ô (Fill Color)' : 'Fill Color'}
                      lang={lang}
                      defaultColor="#e6f4ec"
                      resetValue="transparent"
                      icon={<span style={{ fontSize: 13 }}>🎨</span>}
                      onSelectColor={(c) => onCommand('cellBg', c)}
                    />
                  </div>
                  <div className="cusc-ribbon-row">
                    <button className={`cusc-btn compact ${excelUiState?.align === 'left' ? 'active-fmt' : ''}`} onClick={() => onCommand('align', 'left')} {...tip(t('cmd.alignLeft'))}><FluentIcon name="align-left" size={16} /></button>
                    <button className={`cusc-btn compact ${excelUiState?.align === 'center' ? 'active-fmt' : ''}`} onClick={() => onCommand('align', 'center')} {...tip(t('cmd.alignCenter'))}><FluentIcon name="align-center" size={16} /></button>
                    <button className={`cusc-btn compact ${excelUiState?.align === 'right' ? 'active-fmt' : ''}`} onClick={() => onCommand('align', 'right')} {...tip(t('cmd.alignRight'))}><FluentIcon name="align-right" size={16} /></button>
                    <button className={`cusc-btn compact ${excelUiState?.wrap ? 'active-fmt' : ''}`} onClick={() => onCommand('toggleWrap')} {...tip('Wrap Text')}>Wrap</button>
                    <div ref={borderWrapRef} style={{ position: 'relative', display: 'inline-flex' }}>
                      <button
                        className="cusc-btn compact"
                        onClick={(e) => {
                          const r = e.currentTarget.getBoundingClientRect();
                          setBorderMenuPos({ x: Math.min(r.left, window.innerWidth - 205), y: r.bottom + 4 });
                          setBorderMenuOpen((o) => !o);
                        }}
                        onBlur={() => setTimeout(() => setBorderMenuOpen(false), 180)}
                        {...tip(lang === 'vi' ? 'Viền ô (Borders)' : 'Borders')}
                        style={{ display: 'inline-flex', alignItems: 'center', gap: 3 }}
                      >
                        <svg width="15" height="15" viewBox="0 0 16 16" fill="none">
                          <rect x="2" y="2" width="12" height="12" stroke="#333" strokeWidth="1.3" />
                          <line x1="8" y1="2" x2="8" y2="14" stroke="#333" strokeWidth="1" />
                          <line x1="2" y1="8" x2="14" y2="8" stroke="#333" strokeWidth="1" />
                        </svg>
                        <span style={{ fontSize: 10 }}>▾</span>
                      </button>
                      {borderMenuOpen && (
                        <div className="cusc-border-menu" style={{ left: borderMenuPos.x, top: borderMenuPos.y }} onMouseDown={(e) => e.preventDefault()}>
                          {[
                            { id: 'bottom', label: lang === 'vi' ? 'Viền dưới (Bottom)' : 'Bottom Border', svg: <><rect x="2" y="2" width="12" height="12" stroke="#ccc" strokeDasharray="2 1" /><line x1="2" y1="14" x2="14" y2="14" stroke="#111" strokeWidth="1.8" /></> },
                            { id: 'top', label: lang === 'vi' ? 'Viền trên (Top)' : 'Top Border', svg: <><rect x="2" y="2" width="12" height="12" stroke="#ccc" strokeDasharray="2 1" /><line x1="2" y1="2" x2="14" y2="2" stroke="#111" strokeWidth="1.8" /></> },
                            { id: 'left', label: lang === 'vi' ? 'Viền trái (Left)' : 'Left Border', svg: <><rect x="2" y="2" width="12" height="12" stroke="#ccc" strokeDasharray="2 1" /><line x1="2" y1="2" x2="2" y2="14" stroke="#111" strokeWidth="1.8" /></> },
                            { id: 'right', label: lang === 'vi' ? 'Viền phải (Right)' : 'Right Border', svg: <><rect x="2" y="2" width="12" height="12" stroke="#ccc" strokeDasharray="2 1" /><line x1="14" y1="2" x2="14" y2="14" stroke="#111" strokeWidth="1.8" /></> },
                            { id: 'none', label: lang === 'vi' ? 'Không viền (No Border)' : 'No Border', svg: <rect x="2" y="2" width="12" height="12" stroke="#ccc" strokeDasharray="2 1" /> },
                            { id: 'all', label: lang === 'vi' ? 'Tất cả viền (All Borders)' : 'All Borders', svg: <><rect x="2" y="2" width="12" height="12" stroke="#111" strokeWidth="1.4" /><line x1="8" y1="2" x2="8" y2="14" stroke="#111" strokeWidth="1.2" /><line x1="2" y1="8" x2="14" y2="8" stroke="#111" strokeWidth="1.2" /></> },
                            { id: 'outside', label: lang === 'vi' ? 'Viền ngoài (Outside)' : 'Outside Borders', svg: <><rect x="2" y="2" width="12" height="12" stroke="#111" strokeWidth="1.6" /><line x1="8" y1="3" x2="8" y2="13" stroke="#ccc" strokeDasharray="2 1" /><line x1="3" y1="8" x2="13" y2="8" stroke="#ccc" strokeDasharray="2 1" /></> },
                            { id: 'inside', label: lang === 'vi' ? 'Viền trong (Inside)' : 'Inside Borders', svg: <><rect x="2" y="2" width="12" height="12" stroke="#ccc" strokeDasharray="2 1" /><line x1="8" y1="2" x2="8" y2="14" stroke="#111" strokeWidth="1.5" /><line x1="2" y1="8" x2="14" y2="8" stroke="#111" strokeWidth="1.5" /></> },
                          ].map((b) => {
                            const brd = excelUiState?.borders;
                            const isBActive =
                              (b.id === 'bottom' && brd?.bottom) ||
                              (b.id === 'top' && brd?.top) ||
                              (b.id === 'left' && brd?.left) ||
                              (b.id === 'right' && brd?.right) ||
                              (b.id === 'all' && brd?.top && brd?.right && brd?.bottom && brd?.left);
                            return (
                            <button
                              key={b.id}
                              type="button"
                              className={`cusc-border-menu-item ${isBActive ? 'active-fmt' : ''}`}
                              style={isBActive ? { background: '#e6f4ec', color: '#107c41', fontWeight: 600 } : undefined}
                              onClick={() => {
                                onCommand('setBorder', b.id);
                                setBorderMenuOpen(false);
                              }}
                            >
                              <svg width="15" height="15" viewBox="0 0 16 16" fill="none">{b.svg}</svg>
                              <span>{b.label}</span>
                            </button>
                            );
                          })}
                        </div>
                      )}
                    </div>
                  </div>
                </div>
                <div className="cusc-ribbon-group-title">
                  {t('grp.font')} &amp; Align
                  {renderLauncher('openFormatCellsDialog', lang === 'vi' ? 'Định dạng ô chi tiết (Format Cells)' : 'Format Cells')}
                </div>
              </div>

              {/* Number Format */}
              <div className="cusc-ribbon-group">
                <div className="cusc-ribbon-row">
                  <select className="cusc-select" defaultValue="general" onChange={(e) => onCommand('numberFormat', e.target.value)}>
                    <option value="general">General</option>
                    <option value="number">Number (1,234.00)</option>
                    <option value="currency">Currency (₫)</option>
                    <option value="percent">Percent (%)</option>
                  </select>
                </div>
                <div className="cusc-ribbon-group-title">
                  Number
                  {renderLauncher('openNumberDialog', lang === 'vi' ? 'Định dạng số chi tiết (Number Format)' : 'Number Format Settings')}
                </div>
              </div>

              {/* Cells & Editing */}
              <div className="cusc-ribbon-group">
                <div className="cusc-ribbon-row">
                  <button className="cusc-btn large" onClick={() => onCommand('insertRow')} {...tip('Insert Row')}>
                    <FluentIcon name="row-add" size={18} />
                    <span>+ Row</span>
                  </button>
                  <button className="cusc-btn large" onClick={() => onCommand('deleteRow')} {...tip('Delete Row')}>
                    <FluentIcon name="row-del" size={18} />
                    <span>- Row</span>
                  </button>
                  <button className="cusc-btn large" onClick={() => onCommand('insertCol')} {...tip('Insert Column')}>
                    <FluentIcon name="col-add" size={18} />
                    <span>+ Col</span>
                  </button>
                  <button className="cusc-btn large" onClick={() => onCommand('deleteCol')} {...tip('Delete Column')}>
                    <FluentIcon name="col-del" size={18} />
                    <span>- Col</span>
                  </button>
                  <button className="cusc-btn large" onClick={() => onCommand('clearFormats')} {...tip('Clear Formats')}>
                    <FluentIcon name="eraser" size={18} />
                    <span>Clear Fmt</span>
                  </button>
                  <button className="cusc-btn large" onClick={() => onCommand('autoSum')} {...tip('AutoSum')}>
                    <FluentIcon name="sum" size={18} />
                    <span>AutoSum</span>
                  </button>
                  <button className="cusc-btn large" onClick={() => onCommand('sortAsc')} {...tip('Sort A→Z')}>
                    <FluentIcon name="sort-asc" size={18} />
                    <span>Sort A→Z</span>
                  </button>
                </div>
                <div className="cusc-ribbon-group-title">
                  Cells &amp; Editing
                  {renderLauncher('openFindReplaceDialog', lang === 'vi' ? 'Tìm kiếm & Thay thế (Find & Replace)' : 'Find & Replace (Ctrl+H)')}
                </div>
              </div>

              {/* File & Export */}
              <div className="cusc-ribbon-group">
                <div className="cusc-ribbon-row">
                  <button className="cusc-btn large" onClick={() => onCommand('openFile')}>
                    <FluentIcon name="open" size={18} />
                    <span>Open .xlsx</span>
                  </button>
                  <button className="cusc-btn large primary" onClick={() => onCommand('saveXlsx')}>
                    <FluentIcon name="save" size={18} />
                    <span>Save .xlsx</span>
                  </button>
                  <button className="cusc-btn large" onClick={() => onCommand('openPrintPreview')} {...tip(lang === 'vi' ? 'Xem trước khi in' : 'Print Preview')}>
                    <FluentIcon name="print-preview" size={18} />
                    <span>{lang === 'vi' ? 'Xem in' : 'Preview'}</span>
                  </button>
                  <button className="cusc-btn large" onClick={() => onCommand('openPrintDialog')}>
                    <FluentIcon name="print" size={18} />
                    <span>{t('cmd.print')}</span>
                  </button>
                  <button className="cusc-btn large" onClick={() => onCommand('exportPdf')}>
                    <FluentIcon name="pdf" size={18} />
                    <span>{t('cmd.exportPdf')}</span>
                  </button>
                </div>
                <div className="cusc-ribbon-group-title">{t('grp.export')}</div>
              </div>
            </div>
          ) : module === 'word' && currentTab.id === 'format' ? (
            <div className="cusc-ribbon-body">
              {/* Font (2-row cluster with Mixed-Font Blank state + Color Pickers) */}
              <div className="cusc-ribbon-group">
                <div className="cusc-ribbon-rows">
                  <div className="cusc-ribbon-row">
                    <select
                      className="cusc-select"
                      style={{ minWidth: 122 }}
                      value={selectionFormat.fontName}
                      onChange={(e) => e.target.value && onCommand('fontName', e.target.value)}
                    >
                      <option value=""> </option>
                      <option value="Calibri">Calibri</option>
                      <option value="Segoe UI">Segoe UI</option>
                      <option value="Times New Roman">Times New Roman</option>
                      <option value="Arial">Arial</option>
                      <option value="Georgia">Georgia</option>
                      <option value="Consolas">Consolas</option>
                    </select>
                    <select
                      className="cusc-select"
                      style={{ minWidth: 50 }}
                      value={selectionFormat.fontSize}
                      onChange={(e) => e.target.value && onCommand('fontSize', e.target.value)}
                    >
                      <option value=""> </option>
                      <option value="1">8</option>
                      <option value="2">10</option>
                      <option value="3">12</option>
                      <option value="4">14</option>
                      <option value="5">18</option>
                      <option value="6">24</option>
                      <option value="7">36</option>
                    </select>
                    <button className="cusc-btn compact" onClick={() => onCommand('growFont')} {...tip(t('cmd.grow'), t('tip.grow'))}>A+</button>
                    <button className="cusc-btn compact" onClick={() => onCommand('shrinkFont')} {...tip(t('cmd.shrink'), t('tip.shrink'))}>A-</button>
                    <button className="cusc-btn compact" onClick={() => onCommand('toggleCase')} {...tip('Change Case', 'UPPERCASE / lowercase')}>Aa</button>
                  </div>
                  <div className="cusc-ribbon-row">
                    <button className={`cusc-btn compact ${selectionFormat.bold ? 'active-fmt' : ''}`} onClick={() => onCommand('bold')} {...tip(t('cmd.bold'), t('tip.bold'), 'Ctrl+B')}><FluentIcon name="bold" size={16} /></button>
                    <button className={`cusc-btn compact ${selectionFormat.italic ? 'active-fmt' : ''}`} onClick={() => onCommand('italic')} {...tip(t('cmd.italic'), t('tip.italic'), 'Ctrl+I')}><FluentIcon name="italic" size={16} /></button>
                    <button className={`cusc-btn compact ${selectionFormat.underline ? 'active-fmt' : ''}`} onClick={() => onCommand('underline')} {...tip(t('cmd.underline'), t('tip.underline'), 'Ctrl+U')}><FluentIcon name="underline" size={16} /></button>
                    <button className={`cusc-btn compact ${selectionFormat.strike ? 'active-fmt' : ''}`} onClick={() => onCommand('strikeThrough')} {...tip(t('cmd.strike'), t('tip.strike'))}><FluentIcon name="strike" size={16} /></button>
                    <button className="cusc-btn compact" onClick={() => onCommand('superscript')} {...tip(t('cmd.sup'), t('tip.sup'))}><FluentIcon name="sup" size={16} /></button>
                    <button className="cusc-btn compact" onClick={() => onCommand('subscript')} {...tip(t('cmd.sub'), t('tip.sub'))}><FluentIcon name="sub" size={16} /></button>
                    <ColorPickerButton
                      title={lang === 'vi' ? 'Màu chữ (Font Color)' : 'Font Color'}
                      lang={lang}
                      defaultColor="#1f1f1f"
                      resetValue="#1f1f1f"
                      resetLabel={lang === 'vi' ? 'Tự động (Automatic)' : 'Automatic'}
                      icon={<span style={{ fontWeight: 700, fontSize: 13 }}>A</span>}
                      onSelectColor={(c) => onCommand('foreColor', c)}
                    />
                    <ColorPickerButton
                      title={lang === 'vi' ? 'Màu nền chữ (Background Color)' : 'Background Color'}
                      lang={lang}
                      defaultColor="#fff59d"
                      resetValue="transparent"
                      resetLabel={lang === 'vi' ? 'Không tô nền (Hủy)' : 'No Color'}
                      icon={<span style={{ fontWeight: 700, fontSize: 11, background: '#fff59d', padding: '0 2px', borderRadius: 2 }}>ab</span>}
                      onSelectColor={(c) => onCommand('hiliteColor', c)}
                    />
                    <button className="cusc-btn compact" onClick={() => onCommand('removeFormat')} {...tip(t('cmd.clearFmt'), t('tip.clearFmt'))}><FluentIcon name="eraser" size={16} /></button>
                  </div>
                </div>
                <div className="cusc-ribbon-group-title">
                  {t('grp.font')}
                  {renderLauncher('openFontDialog', lang === 'vi' ? 'Cài đặt phông chữ chi tiết (Font)' : 'Font Settings')}
                </div>
              </div>

              {/* Paragraph */}
              <div className="cusc-ribbon-group">
                <div className="cusc-ribbon-rows">
                  <div className="cusc-ribbon-row">
                    <button className="cusc-btn compact" onClick={() => onCommand('insertUnorderedList')} {...tip(t('cmd.ul'), t('tip.ul'))}><FluentIcon name="list-ul" size={16} /></button>
                    <button className="cusc-btn compact" onClick={() => onCommand('insertOrderedList')} {...tip(t('cmd.ol'), t('tip.ol'))}><FluentIcon name="list-ol" size={16} /></button>
                    <button className="cusc-btn compact" onClick={() => onCommand('outdent')} {...tip(t('cmd.outdent'), t('tip.outdent'))}><FluentIcon name="indent-dec" size={16} /></button>
                    <button className="cusc-btn compact" onClick={() => onCommand('indent')} {...tip(t('cmd.indent'), t('tip.indent'))}><FluentIcon name="indent-inc" size={16} /></button>
                    <button className="cusc-btn compact" onClick={() => onCommand('cycleLineSpacing')} {...tip(t('cmd.lineSpacing'), t('tip.lineSpacing'))}><FluentIcon name="line-spacing" size={16} /></button>
                    <button className="cusc-btn compact" onClick={() => onCommand('toggleFormattingMarks')} {...tip('Show/Hide ¶', 'Toggle paragraph marks.')}>¶</button>
                  </div>
                  <div className="cusc-ribbon-row">
                    <button className="cusc-btn compact" onClick={() => onCommand('justifyLeft')} {...tip(t('cmd.alignLeft'), t('tip.alignLeft'))}><FluentIcon name="align-left" size={16} /></button>
                    <button className="cusc-btn compact" onClick={() => onCommand('justifyCenter')} {...tip(t('cmd.alignCenter'), t('tip.alignCenter'))}><FluentIcon name="align-center" size={16} /></button>
                    <button className="cusc-btn compact" onClick={() => onCommand('justifyRight')} {...tip(t('cmd.alignRight'), t('tip.alignRight'))}><FluentIcon name="align-right" size={16} /></button>
                    <button className="cusc-btn compact" onClick={() => onCommand('justifyFull')} {...tip(t('cmd.alignJustify'), t('tip.alignJustify'))}><FluentIcon name="align-justify" size={16} /></button>
                    <ColorPickerButton
                      title={lang === 'vi' ? 'Màu nền đoạn (Paragraph Shading)' : 'Paragraph Shading'}
                      lang={lang}
                      defaultColor="#eaf3fc"
                      resetValue="transparent"
                      resetLabel={lang === 'vi' ? 'Không tô nền (Hủy)' : 'No Fill'}
                      icon={<span style={{ fontSize: 13 }}>🎨</span>}
                      onSelectColor={(c) => onCommand('paraShading', c)}
                    />
                    <button className="cusc-btn compact" onClick={() => onCommand('toggleParaBorder')} {...tip('Borders', 'Add paragraph border.')}><FluentIcon name="table" size={16} /></button>
                  </div>
                </div>
                <div className="cusc-ribbon-group-title">{t('grp.paragraph')}</div>
              </div>

              {/* Page Setup (Orientation, Margins, Columns) */}
              <div className="cusc-ribbon-group">
                <div className="cusc-ribbon-row">
                  <button className="cusc-btn large" onClick={() => onCommand('setOrientation', 'portrait')} {...tip('Portrait', 'Vertical A4 page')}>
                    <FluentIcon name="page-break" size={18} />
                    <span>{lang === 'vi' ? 'Dọc' : 'Portrait'}</span>
                  </button>
                  <button className="cusc-btn large" onClick={() => onCommand('setOrientation', 'landscape')} {...tip('Landscape', 'Horizontal A4 page')}>
                    <FluentIcon name="columns" size={18} />
                    <span>{lang === 'vi' ? 'Ngang' : 'Landscape'}</span>
                  </button>
                  <button className="cusc-btn large" onClick={() => onCommand('setMargins', 'narrow')} {...tip('Narrow Margins')}>
                    <FluentIcon name="margins" size={18} />
                    <span>Narrow</span>
                  </button>
                  <button className="cusc-btn large" onClick={() => onCommand('setMargins', 'normal')} {...tip('Normal Margins')}>
                    <FluentIcon name="margins" size={18} />
                    <span>Normal</span>
                  </button>
                  <select
                    className="cusc-select"
                    defaultValue="A4"
                    title={lang === 'vi' ? 'Khổ giấy (Paper Size)' : 'Paper Size'}
                    onChange={(e) => onCommand('setPaperSize', e.target.value)}
                  >
                    <option value="A4">A4 (210×297mm)</option>
                    <option value="A3">A3 (297×420mm)</option>
                    <option value="A5">A5 (148×210mm)</option>
                    <option value="B4">B4 (250×353mm)</option>
                    <option value="B5">B5 (176×250mm)</option>
                    <option value="Letter">Letter (8.5×11in)</option>
                    <option value="Legal">Legal (8.5×14in)</option>
                    <option value="Custom">Custom...</option>
                  </select>
                  <ColorPickerButton
                    title={lang === 'vi' ? 'Màu nền trang (Page Color)' : 'Page Color'}
                    lang={lang}
                    defaultColor="#ffffff"
                    resetValue="#ffffff"
                    resetLabel={lang === 'vi' ? 'Màu trắng mặc định' : 'Default White'}
                    icon={<span style={{ fontSize: 13 }}>📄</span>}
                    onSelectColor={(c) => onCommand('setPageColor', c)}
                  />
                </div>
                <div className="cusc-ribbon-group-title">
                  {t('grp.pageSetup')}
                  {renderLauncher('openPageSetupDialog', lang === 'vi' ? 'Thiết lập trang chi tiết (Page Setup)' : 'Page Setup')}
                </div>
              </div>

              {/* Quick Export */}
              <div className="cusc-ribbon-group">
                <div className="cusc-ribbon-row">
                  <button className="cusc-btn large primary" onClick={() => onCommand('saveDocx')} {...tip(t('cmd.saveDocx'), t('tip.saveDocx'))}>
                    <FluentIcon name="save" size={20} />
                    <span>{t('cmd.saveDocx')}</span>
                  </button>
                  <button className="cusc-btn large" onClick={() => onCommand('openPrintDialog')} {...tip(t('cmd.print'), t('tip.print'), 'Ctrl+P')}>
                    <FluentIcon name="print" size={20} />
                    <span>{t('cmd.print')}</span>
                  </button>
                  <button className="cusc-btn large" onClick={() => onCommand('exportPdf')} {...tip(t('cmd.exportPdf'), t('tip.exportPdf'))}>
                    <FluentIcon name="pdf" size={20} />
                    <span>{t('cmd.exportPdf')}</span>
                  </button>
                </div>
                <div className="cusc-ribbon-group-title">{t('grp.export')}</div>
              </div>
            </div>
          ) : (
            <div className="cusc-ribbon-body">
              {currentTab.groups.map((grp) => (
                <div key={grp.title} className="cusc-ribbon-group">
                  <div className="cusc-ribbon-controls">
                    {grp.items.map((item) => {
                      const isItemActive =
                        (item.command === 'formatPainter' && formatPainterActive) ||
                        (module === 'excel' && excelUiState && (
                          (item.command === 'toggleGridlines' && excelUiState.showGridlines) ||
                          (item.command === 'toggleFormulaBar' && excelUiState.showFormulaBar) ||
                          (item.command === 'toggleHeadings' && excelUiState.showHeadings) ||
                          (item.command === 'toggleShowFormulas' && excelUiState.showFormulasMode) ||
                          (item.command === 'toggleFreezeTopRow' && excelUiState.freezeTopRow) ||
                          (item.command === 'toggleAutoFilter' && excelUiState.autoFilterEnabled) ||
                          (item.command === 'setOrientation' && item.value === excelUiState.orientation)
                        ));
                      return (
                      <button
                        key={item.id}
                        className={`cusc-btn ${item.primary ? 'primary' : ''} ${item.large ? 'large' : ''} ${item.compact ? 'compact' : ''} ${isItemActive ? 'active-fmt' : ''}`}
                        onClick={() => item.command && onCommand(item.command, item.value)}
                        {...tip(item.tooltipTitle || item.label, item.tooltipDesc, item.shortcut)}
                      >
                        {item.icon && <FluentIcon name={item.icon} size={item.large ? 22 : 17} />}
                        {item.label && <span>{item.label}</span>}
                      </button>
                      );
                    })}
                  </div>
                  <div className="cusc-ribbon-group-title">
                    {grp.title}
                    {grp.dialogCommand && renderLauncher(grp.dialogCommand, grp.dialogTitle || grp.title)}
                  </div>
                </div>
              ))}
            </div>
          )}

          <button
            className="cusc-ribbon-collapse-br"
            title={t('ribbon.collapse')}
            onClick={() => setCollapsed(true)}
          >
            ▲
          </button>
        </div>
      )}

      {fileMenuOpen && (
        <>
          <div style={{ position: 'fixed', inset: 0, zIndex: 9840 }} onClick={() => setFileMenuOpen(false)} />
          <div ref={fileWrapRef} className="cusc-file-menu" style={{ left: fileMenuPos.x, top: fileMenuPos.y }}>
            <button
              className="cusc-file-menu-item"
              onClick={() => {
                setFileMenuOpen(false);
                onCommand(module === 'excel' ? 'openNewExcelTab' : module === 'powerpoint' ? 'openNewPptTab' : 'openNewWordTab');
              }}
            >
              <span className="cusc-file-menu-left"><FluentIcon name="plus" size={14} /> {lang === 'vi' ? 'Tạo mới (New)' : 'New'}</span>
              <span className="cusc-file-menu-shortcut">Ctrl+N</span>
            </button>
            <button className="cusc-file-menu-item" onClick={() => { setFileMenuOpen(false); onCommand('openFile'); }}>
              <span className="cusc-file-menu-left"><FluentIcon name="open" size={14} /> {lang === 'vi' ? 'Mở tệp (Open...)' : 'Open...'}</span>
              <span className="cusc-file-menu-shortcut">Ctrl+O</span>
            </button>
            <button className="cusc-file-menu-item" onClick={() => { setFileMenuOpen(false); onSelectTab('file'); }}>
              <span className="cusc-file-menu-left"><FluentIcon name="book" size={14} /> {lang === 'vi' ? 'Trang chủ CUSC Hub' : 'CUSC Office Home'}</span>
            </button>
            <div className="cusc-file-menu-sep" />
            <button className="cusc-file-menu-item" onClick={() => { setFileMenuOpen(false); onCommand(module === 'word' ? 'saveDocx' : module === 'excel' ? 'saveXlsx' : 'savePptx'); }}>
              <span className="cusc-file-menu-left"><FluentIcon name="save" size={14} /> {lang === 'vi' ? 'Lưu (Save)' : 'Save'}</span>
              <span className="cusc-file-menu-shortcut">Ctrl+S</span>
            </button>
            <button className="cusc-file-menu-item" onClick={() => { setFileMenuOpen(false); onCommand(module === 'word' ? 'saveDocx' : module === 'excel' ? 'saveXlsx' : 'savePptx'); }}>
              <span className="cusc-file-menu-left"><FluentIcon name="save" size={14} /> {lang === 'vi' ? 'Lưu thành (Save As...)' : 'Save As...'}</span>
              <span className="cusc-file-menu-shortcut">Ctrl+Shift+S</span>
            </button>
            <div className="cusc-file-menu-sep" />
            <button className="cusc-file-menu-item" onClick={() => { setFileMenuOpen(false); onCommand('exportPdf'); }}>
              <span className="cusc-file-menu-left"><FluentIcon name="pdf" size={14} /> {lang === 'vi' ? 'Xuất PDF (Export as PDF)' : 'Export as PDF...'}</span>
            </button>
            <button className="cusc-file-menu-item" onClick={() => { setFileMenuOpen(false); onCommand('openPrintDialog'); }}>
              <span className="cusc-file-menu-left"><FluentIcon name="print" size={14} /> {lang === 'vi' ? 'In (Print...)' : 'Print...'}</span>
              <span className="cusc-file-menu-shortcut">Ctrl+P</span>
            </button>
            <div className="cusc-file-menu-sep" />
            <button className="cusc-file-menu-item" onClick={() => { setFileMenuOpen(false); onCommand('showWordCount'); }}>
              <span className="cusc-file-menu-left"><FluentIcon name="book" size={14} /> {lang === 'vi' ? 'Thông tin tài liệu (Properties)' : 'Properties...'}</span>
            </button>
            <button className="cusc-file-menu-item" onClick={() => { setFileMenuOpen(false); onCommand('openOptionsModal'); }}>
              <span className="cusc-file-menu-left"><FluentIcon name="paintbrush" size={14} /> {lang === 'vi' ? 'Cấu hình mặc định (Options...)' : 'Options...'}</span>
            </button>
            <button className="cusc-file-menu-item" onClick={() => { setFileMenuOpen(false); onCommand('closeCurrentTab'); }}>
              <span className="cusc-file-menu-left"><FluentIcon name="eraser" size={14} /> {lang === 'vi' ? 'Đóng tài liệu (Close)' : 'Close'}</span>
            </button>
          </div>
        </>
      )}

      {hoveredItem && (
        <div className="cusc-rich-tooltip" style={{ left: hoveredItem.x, top: hoveredItem.y }}>
          <div className="cusc-rich-tooltip-title">
            <span>{hoveredItem.title}</span>
            {hoveredItem.shortcut && <kbd>{hoveredItem.shortcut}</kbd>}
          </div>
          {hoveredItem.desc && <div className="cusc-rich-tooltip-desc">{hoveredItem.desc}</div>}
        </div>
      )}
    </div>
  );
};
