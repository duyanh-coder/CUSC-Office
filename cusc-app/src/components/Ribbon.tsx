import React, { useState } from 'react';
import { EditorModule, Lang, RibbonGroupItem, RibbonTab } from '../types';
import { FluentIcon } from '../icons/Office2024Icons';
import { createTranslator } from '../i18n/translations';

interface RibbonProps {
  module: EditorModule;
  lang: Lang;
  activeTab: string;
  onSelectTab: (tabId: string) => void;
  onCommand: (cmd: string, value?: string) => void;
}

function buildWordTabs(t: (k: string) => string): RibbonTab[] {
  return [
    { id: 'file', label: t('tab.file'), isFile: true, groups: [] },
    {
      id: 'home',
      label: t('tab.home'),
      groups: [
        {
          title: t('grp.clipboard'),
          items: [
            { id: 'paste', label: t('cmd.paste'), icon: 'paste', command: 'paste', large: true, shortcut: 'Ctrl+V', tooltipTitle: t('cmd.paste'), tooltipDesc: t('tip.paste') },
            { id: 'cut', label: '', icon: 'cut', command: 'cut', compact: true, shortcut: 'Ctrl+X', tooltipTitle: t('cmd.cut'), tooltipDesc: t('tip.cut') },
            { id: 'copy', label: '', icon: 'copy', command: 'copy', compact: true, shortcut: 'Ctrl+C', tooltipTitle: t('cmd.copy'), tooltipDesc: t('tip.copy') },
            { id: 'painter', label: t('cmd.painter'), icon: 'paintbrush', command: 'formatPainter', large: true, tooltipTitle: t('cmd.painter'), tooltipDesc: t('tip.painter') },
          ],
        },
        {
          title: t('grp.font'),
          items: [
            { id: 'bold', label: '', icon: 'bold', command: 'bold', compact: true, shortcut: 'Ctrl+B', tooltipTitle: t('cmd.bold'), tooltipDesc: t('tip.bold') },
            { id: 'italic', label: '', icon: 'italic', command: 'italic', compact: true, shortcut: 'Ctrl+I', tooltipTitle: t('cmd.italic'), tooltipDesc: t('tip.italic') },
            { id: 'underline', label: '', icon: 'underline', command: 'underline', compact: true, shortcut: 'Ctrl+U', tooltipTitle: t('cmd.underline'), tooltipDesc: t('tip.underline') },
            { id: 'strike', label: '', icon: 'strike', command: 'strikeThrough', compact: true, tooltipTitle: t('cmd.strike'), tooltipDesc: t('tip.strike') },
            { id: 'sub', label: '', icon: 'sub', command: 'subscript', compact: true, tooltipTitle: t('cmd.sub'), tooltipDesc: t('tip.sub') },
            { id: 'sup', label: '', icon: 'sup', command: 'superscript', compact: true, tooltipTitle: t('cmd.sup'), tooltipDesc: t('tip.sup') },
            { id: 'grow', label: 'A+', command: 'growFont', compact: true, tooltipTitle: t('cmd.grow'), tooltipDesc: t('tip.grow') },
            { id: 'shrink', label: 'A-', command: 'shrinkFont', compact: true, tooltipTitle: t('cmd.shrink'), tooltipDesc: t('tip.shrink') },
            { id: 'case', label: 'Aa', command: 'toggleCase', compact: true, tooltipTitle: 'Change Case', tooltipDesc: 'Toggle UPPERCASE / lowercase / Title Case.' },
            { id: 'hl', label: '', icon: 'highlight', command: 'hiliteColor', value: '#fff59d', compact: true, tooltipTitle: 'Highlight', tooltipDesc: 'Highlight selected text.' },
            { id: 'clear-fmt', label: '', icon: 'eraser', command: 'removeFormat', compact: true, tooltipTitle: t('cmd.clearFmt'), tooltipDesc: t('tip.clearFmt') },
          ],
        },
        {
          title: t('grp.paragraph'),
          items: [
            { id: 'ul', label: '', icon: 'list-ul', command: 'insertUnorderedList', compact: true, tooltipTitle: t('cmd.ul'), tooltipDesc: t('tip.ul') },
            { id: 'ol', label: '', icon: 'list-ol', command: 'insertOrderedList', compact: true, tooltipTitle: t('cmd.ol'), tooltipDesc: t('tip.ol') },
            { id: 'outdent', label: '', icon: 'indent-dec', command: 'outdent', compact: true, tooltipTitle: t('cmd.outdent'), tooltipDesc: t('tip.outdent') },
            { id: 'indent', label: '', icon: 'indent-inc', command: 'indent', compact: true, tooltipTitle: t('cmd.indent'), tooltipDesc: t('tip.indent') },
            { id: 'left', label: '', icon: 'align-left', command: 'justifyLeft', compact: true, tooltipTitle: t('cmd.alignLeft'), tooltipDesc: t('tip.alignLeft') },
            { id: 'center', label: '', icon: 'align-center', command: 'justifyCenter', compact: true, tooltipTitle: t('cmd.alignCenter'), tooltipDesc: t('tip.alignCenter') },
            { id: 'right', label: '', icon: 'align-right', command: 'justifyRight', compact: true, tooltipTitle: t('cmd.alignRight'), tooltipDesc: t('tip.alignRight') },
            { id: 'justify', label: '', icon: 'align-justify', command: 'justifyFull', compact: true, tooltipTitle: t('cmd.alignJustify'), tooltipDesc: t('tip.alignJustify') },
            { id: 'ls', label: '1.5×', icon: 'line-spacing', command: 'cycleLineSpacing', compact: true, tooltipTitle: t('cmd.lineSpacing'), tooltipDesc: t('tip.lineSpacing') },
            { id: 'borders', label: 'Border', command: 'toggleParaBorder', compact: true, tooltipTitle: 'Paragraph Border', tooltipDesc: 'Add or remove border around paragraph.' },
            { id: 'marks', label: '¶', command: 'toggleFormattingMarks', compact: true, tooltipTitle: 'Show/Hide ¶', tooltipDesc: 'Toggle paragraph & spacing guides.' },
          ],
        },
        {
          title: t('grp.styles'),
          items: [
            { id: 'normal', label: 'Normal', command: 'formatBlock', value: 'P', tooltipTitle: 'Normal', tooltipDesc: 'Standard body paragraph style.' },
            { id: 'h1', label: 'H1', command: 'formatBlock', value: 'H1', tooltipTitle: 'Heading 1', tooltipDesc: 'Main section heading.' },
            { id: 'h2', label: 'H2', command: 'formatBlock', value: 'H2', tooltipTitle: 'Heading 2', tooltipDesc: 'Sub-section heading.' },
            { id: 'h3', label: 'H3', command: 'formatBlock', value: 'H3', tooltipTitle: 'Heading 3', tooltipDesc: 'Minor heading.' },
            { id: 'quote', label: 'Quote', command: 'formatBlock', value: 'BLOCKQUOTE', tooltipTitle: 'Quote', tooltipDesc: 'Block quote style.' },
          ],
        },
        {
          title: t('grp.editing'),
          items: [
            { id: 'find', label: t('cmd.find'), icon: 'search', command: 'toggleFindReplace', large: true, shortcut: 'Ctrl+H', tooltipTitle: t('cmd.find'), tooltipDesc: t('tip.find') },
            { id: 'selectAll', label: t('cmd.selectAll'), command: 'selectAll', shortcut: 'Ctrl+A', tooltipTitle: t('cmd.selectAll'), tooltipDesc: t('tip.selectAll') },
          ],
        },
        {
          title: t('grp.export'),
          items: [
            { id: 'open-docx', label: t('cmd.openDocx'), icon: 'open', command: 'openFile', large: true, tooltipTitle: t('cmd.openDocx'), tooltipDesc: t('tip.openDocx') },
            { id: 'save-docx', label: t('cmd.saveDocx'), icon: 'save', command: 'saveDocx', large: true, primary: true, tooltipTitle: t('cmd.saveDocx'), tooltipDesc: t('tip.saveDocx') },
            { id: 'export-pdf', label: t('cmd.exportPdf'), icon: 'pdf', command: 'exportPdf', large: true, tooltipTitle: t('cmd.exportPdf'), tooltipDesc: t('tip.exportPdf') },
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
            { id: 'cover', label: t('cmd.cover'), icon: 'book', command: 'insertCoverPage', large: true, tooltipTitle: t('cmd.cover'), tooltipDesc: t('tip.cover') },
            { id: 'blank-page', label: 'Blank Page', icon: 'plus', command: 'insertPageBreak', large: true, tooltipTitle: 'Blank Page', tooltipDesc: 'Insert a new blank page.' },
            { id: 'page-break', label: t('cmd.pageBreak'), icon: 'page-break', command: 'insertPageBreak', large: true, tooltipTitle: t('cmd.pageBreak'), tooltipDesc: t('tip.pageBreak') },
          ],
        },
        {
          title: t('grp.tables'),
          items: [
            { id: 'table-3x3', label: t('cmd.table3'), icon: 'table', command: 'insertTable', value: '3x3', large: true, tooltipTitle: t('cmd.table3'), tooltipDesc: t('tip.table3') },
            { id: 'table-5x4', label: t('cmd.table5'), icon: 'table', command: 'insertTable', value: '5x4', large: true, tooltipTitle: t('cmd.table5'), tooltipDesc: t('tip.table5') },
          ],
        },
        {
          title: t('grp.illustrations'),
          items: [
            { id: 'picture', label: t('cmd.picture'), icon: 'image', command: 'insertImage', large: true, tooltipTitle: t('cmd.picture'), tooltipDesc: t('tip.picture') },
            { id: 'shape-box', label: 'Shape', icon: 'plus', command: 'insertShape', large: true, tooltipTitle: 'Shapes', tooltipDesc: 'Insert a vector shape block.' },
            { id: 'chart-blk', label: 'Chart', icon: 'table', command: 'insertChartPlaceholder', large: true, tooltipTitle: 'Chart', tooltipDesc: 'Insert a structured chart block.' },
          ],
        },
        {
          title: t('grp.links'),
          items: [
            { id: 'link', label: t('cmd.link'), icon: 'link', command: 'insertLink', large: true, tooltipTitle: t('cmd.link'), tooltipDesc: t('tip.link') },
            { id: 'bookmark', label: 'Bookmark', icon: 'book', command: 'insertBookmark', large: true, tooltipTitle: 'Bookmark', tooltipDesc: 'Create a bookmark anchor at cursor.' },
          ],
        },
        {
          title: t('grp.hf'),
          items: [
            { id: 'hf', label: t('cmd.hf'), icon: 'header-footer', command: 'toggleHeaderFooter', large: true, tooltipTitle: t('cmd.hf'), tooltipDesc: t('tip.hf') },
          ],
        },
        {
          title: t('grp.text'),
          items: [
            { id: 'callout', label: t('cmd.textBox'), icon: 'comment', command: 'insertTextBox', large: true, tooltipTitle: t('cmd.textBox'), tooltipDesc: t('tip.textBox') },
            { id: 'date', label: t('cmd.date'), icon: 'plus', command: 'insertDateTime', large: true, tooltipTitle: t('cmd.date'), tooltipDesc: t('tip.date') },
          ],
        },
        {
          title: t('grp.symbols'),
          items: [
            { id: 'eq', label: 'Equation', icon: 'sum', command: 'insertEquation', large: true, tooltipTitle: 'Equation', tooltipDesc: 'Insert formatted math equation.' },
            { id: 'sym-copy', label: t('cmd.symbol'), icon: 'omega', command: 'toggleSymbolBar', large: true, tooltipTitle: t('cmd.symbol'), tooltipDesc: t('tip.symbol') },
          ],
        },
      ],
    },
    {
      id: 'draw',
      label: t('tab.draw'),
      groups: [
        {
          title: t('grp.tools'),
          items: [
            { id: 'hl-clear', label: t('cmd.clearFmt'), icon: 'eraser', command: 'hiliteColor', value: 'transparent', large: true, tooltipTitle: t('cmd.clearFmt'), tooltipDesc: 'Remove highlight color.' },
          ],
        },
        {
          title: t('grp.pens'),
          items: [
            { id: 'hl-yellow', label: 'Yellow', icon: 'highlight', command: 'hiliteColor', value: '#fff59d', large: true, tooltipTitle: 'Yellow Highlighter', tooltipDesc: 'Highlight selected text in yellow.' },
            { id: 'hl-green', label: 'Green', icon: 'highlight', command: 'hiliteColor', value: '#c8e6c9', large: true, tooltipTitle: 'Green Highlighter', tooltipDesc: 'Highlight selected text in green.' },
            { id: 'hl-cyan', label: 'Cyan', icon: 'highlight', command: 'hiliteColor', value: '#b2ebf2', large: true, tooltipTitle: 'Cyan Highlighter', tooltipDesc: 'Highlight selected text in cyan.' },
            { id: 'hl-pink', label: 'Pink', icon: 'highlight', command: 'hiliteColor', value: '#f8bbd0', large: true, tooltipTitle: 'Pink Highlighter', tooltipDesc: 'Highlight selected text in pink.' },
          ],
        },
      ],
    },
    {
      id: 'design',
      label: t('tab.design'),
      groups: [
        {
          title: t('grp.docFormat'),
          items: [
            { id: 'theme-office', label: 'Office 2024', command: 'applyDocTheme', value: 'office', tooltipTitle: 'Office 2024 Font', tooltipDesc: 'Apply Calibri / Segoe UI modern font family.' },
            { id: 'theme-modern', label: 'Modern Serif', command: 'applyDocTheme', value: 'serif', tooltipTitle: 'Modern Serif', tooltipDesc: 'Apply Georgia / Times New Roman editorial font.' },
            { id: 'clear', label: t('cmd.clearFmt'), icon: 'eraser', command: 'removeFormat', tooltipTitle: t('cmd.clearFmt'), tooltipDesc: t('tip.clearFmt') },
          ],
        },
        {
          title: t('grp.pageBg'),
          items: [
            { id: 'wm-conf', label: 'Watermark', command: 'toggleWatermark', tooltipTitle: 'Watermark', tooltipDesc: 'Toggle CONFIDENTIAL / DRAFT watermark on page.' },
            { id: 'pg-white', label: 'White', command: 'setPageColor', value: '#ffffff', tooltipTitle: 'White Page' },
            { id: 'pg-cream', label: 'Warm', command: 'setPageColor', value: '#fdf8ee', tooltipTitle: 'Warm Paper' },
            { id: 'pg-ice', label: 'Soft Blue', command: 'setPageColor', value: '#f4f8fd', tooltipTitle: 'Soft Blue' },
            { id: 'pg-border', label: 'Page Border', command: 'togglePageBorder', tooltipTitle: 'Page Borders', tooltipDesc: 'Toggle decorative border around the page.' },
          ],
        },
      ],
    },
    {
      id: 'layout',
      label: t('tab.layout'),
      groups: [
        {
          title: t('grp.pageSetup'),
          items: [
            { id: 'm-normal', label: 'Normal', icon: 'margins', command: 'setMargins', value: 'normal', large: true, tooltipTitle: 'Normal Margins', tooltipDesc: 'Standard 2.54cm page margins.' },
            { id: 'm-narrow', label: 'Narrow', icon: 'margins', command: 'setMargins', value: 'narrow', large: true, tooltipTitle: 'Narrow Margins', tooltipDesc: 'Narrow margins for more content.' },
            { id: 'm-wide', label: 'Wide', icon: 'margins', command: 'setMargins', value: 'wide', large: true, tooltipTitle: 'Wide Margins', tooltipDesc: 'Wide editorial margins.' },
            { id: 'orient', label: 'Orientation', command: 'toggleOrientation', tooltipTitle: 'Portrait / Landscape', tooltipDesc: 'Switch page orientation.' },
            { id: 'col-1', label: '1 Col', icon: 'columns', command: 'setColumns', value: '1', tooltipTitle: 'One Column' },
            { id: 'col-2', label: '2 Cols', icon: 'columns', command: 'setColumns', value: '2', tooltipTitle: 'Two Columns' },
            { id: 'col-3', label: '3 Cols', icon: 'columns', command: 'setColumns', value: '3', tooltipTitle: 'Three Columns' },
          ],
        },
        {
          title: t('grp.paraLayout'),
          items: [
            { id: 'l-outdent', label: 'Indent -', icon: 'indent-dec', command: 'outdent', tooltipTitle: t('cmd.outdent') },
            { id: 'l-indent', label: 'Indent +', icon: 'indent-inc', command: 'indent', tooltipTitle: t('cmd.indent') },
            { id: 'l-space', label: 'Spacing', icon: 'line-spacing', command: 'cycleLineSpacing', tooltipTitle: t('cmd.lineSpacing') },
          ],
        },
      ],
    },
    {
      id: 'references',
      label: t('tab.references'),
      groups: [
        {
          title: t('grp.toc'),
          items: [
            { id: 'toc', label: t('cmd.toc'), icon: 'book', command: 'insertTOC', large: true, primary: true, tooltipTitle: t('cmd.toc'), tooltipDesc: t('tip.toc') },
          ],
        },
        {
          title: t('grp.footnotes'),
          items: [
            { id: 'fn', label: t('cmd.footnote'), icon: 'plus', command: 'insertFootnote', large: true, tooltipTitle: t('cmd.footnote'), tooltipDesc: t('tip.footnote') },
          ],
        },
        {
          title: t('grp.citations'),
          items: [
            { id: 'cite', label: 'Citation', icon: 'comment', command: 'insertCitation', large: true, tooltipTitle: 'Insert Citation', tooltipDesc: 'Insert academic / document citation.' },
            { id: 'caption', label: 'Caption', icon: 'plus', command: 'insertCaption', large: true, tooltipTitle: 'Insert Caption', tooltipDesc: 'Add figure or table caption.' },
          ],
        },
      ],
    },
    {
      id: 'review',
      label: t('tab.review'),
      groups: [
        {
          title: t('grp.proofing'),
          items: [
            { id: 'spell', label: 'Spell Check', icon: 'book', command: 'toggleSpellCheck', large: true, tooltipTitle: 'Spelling & Grammar', tooltipDesc: 'Toggle browser spell checking on document.' },
            { id: 'wordcount', label: t('cmd.wordCount'), icon: 'book', command: 'showWordCount', large: true, tooltipTitle: t('cmd.wordCount'), tooltipDesc: t('tip.wordCount') },
          ],
        },
        {
          title: t('grp.speech'),
          items: [
            { id: 'readaloud', label: t('cmd.readAloud'), icon: 'speaker', command: 'readAloud', large: true, tooltipTitle: t('cmd.readAloud'), tooltipDesc: t('tip.readAloud') },
            { id: 'stopread', label: 'Stop', command: 'stopReadAloud', tooltipTitle: 'Stop Reading', tooltipDesc: 'Stop speech playback.' },
          ],
        },
        {
          title: t('grp.comments'),
          items: [
            { id: 'add-comment', label: t('cmd.comment'), icon: 'comment', command: 'insertComment', large: true, tooltipTitle: t('cmd.comment'), tooltipDesc: t('tip.comment') },
          ],
        },
        {
          title: t('grp.tracking'),
          items: [
            { id: 'track', label: 'Track Changes', icon: 'paintbrush', command: 'toggleTrackChanges', large: true, tooltipTitle: 'Track Changes', tooltipDesc: 'Highlight new insertions for review.' },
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
            { id: 'read-mode', label: t('cmd.readMode'), icon: 'book', command: 'toggleReadMode', large: true, tooltipTitle: t('cmd.readMode'), tooltipDesc: t('tip.readMode') },
            { id: 'print-layout', label: t('cmd.printLayout'), command: 'setPrintLayout', tooltipTitle: t('cmd.printLayout'), tooltipDesc: t('tip.printLayout') },
          ],
        },
        {
          title: t('grp.show'),
          items: [
            { id: 'ruler', label: t('cmd.ruler'), icon: 'ruler', command: 'toggleRuler', large: true, tooltipTitle: t('cmd.ruler'), tooltipDesc: t('tip.ruler') },
            { id: 'navpane', label: t('cmd.navPane'), icon: 'sidebar', command: 'toggleNavPane', large: true, tooltipTitle: t('cmd.navPane'), tooltipDesc: t('tip.navPane') },
          ],
        },
        {
          title: t('grp.zoom'),
          items: [
            { id: 'z75', label: '75%', command: 'zoom', value: '75', tooltipTitle: 'Zoom 75%' },
            { id: 'z100', label: '100%', command: 'zoom', value: '100', tooltipTitle: 'Zoom 100%' },
            { id: 'z125', label: '125%', command: 'zoom', value: '125', tooltipTitle: 'Zoom 125%' },
            { id: 'z150', label: '150%', command: 'zoom', value: '150', tooltipTitle: 'Zoom 150%' },
          ],
        },
      ],
    },
  ];
}

function buildExcelTabs(t: (k: string) => string): RibbonTab[] {
  return [
    { id: 'file', label: t('tab.file'), isFile: true, groups: [] },
    {
      id: 'home',
      label: t('tab.home'),
      groups: [
        {
          title: t('grp.font'),
          items: [
            { id: 'bold', label: t('cmd.bold'), icon: 'bold', command: 'toggleBold', tooltipTitle: t('cmd.bold'), tooltipDesc: t('tip.bold') },
            { id: 'italic', label: t('cmd.italic'), icon: 'italic', command: 'toggleItalic', tooltipTitle: t('cmd.italic'), tooltipDesc: t('tip.italic') },
          ],
        },
        {
          title: t('grp.paragraph'),
          items: [
            { id: 'left', label: '', icon: 'align-left', command: 'align', value: 'left', compact: true, tooltipTitle: t('cmd.alignLeft') },
            { id: 'center', label: '', icon: 'align-center', command: 'align', value: 'center', compact: true, tooltipTitle: t('cmd.alignCenter') },
            { id: 'right', label: '', icon: 'align-right', command: 'align', value: 'right', compact: true, tooltipTitle: t('cmd.alignRight') },
          ],
        },
        {
          title: t('grp.editing'),
          items: [{ id: 'autosum', label: 'AutoSum', icon: 'sum', command: 'autoSum', large: true, tooltipTitle: 'AutoSum', tooltipDesc: 'Insert =SUM(...) formula.' }],
        },
        {
          title: t('grp.export'),
          items: [
            { id: 'open-xlsx', label: 'Open .xlsx', icon: 'open', command: 'openFile', large: true },
            { id: 'save-xlsx', label: 'Save .xlsx', icon: 'save', command: 'saveXlsx', large: true, primary: true },
            { id: 'export-pdf', label: t('cmd.exportPdf'), icon: 'pdf', command: 'exportPdf', large: true },
          ],
        },
      ],
    },
    { id: 'insert', label: t('tab.insert'), groups: [{ title: 'Sheets', items: [{ id: 'add-sheet', label: 'New Sheet', icon: 'plus', command: 'addSheet', large: true }] }] },
    { id: 'page_layout', label: t('tab.page_layout'), groups: [{ title: t('grp.pageSetup'), items: [{ id: 'print', label: t('cmd.exportPdf'), icon: 'pdf', command: 'exportPdf', large: true }] }] },
    {
      id: 'formulas',
      label: t('tab.formulas'),
      groups: [
        {
          title: 'Function Library',
          items: [
            { id: 'f-sum', label: 'SUM', icon: 'sum', command: 'insertFormula', value: '=SUM(A1:A5)', large: true },
            { id: 'f-avg', label: 'AVERAGE', command: 'insertFormula', value: '=AVERAGE(A1:A5)' },
            { id: 'f-max', label: 'MAX', command: 'insertFormula', value: '=MAX(A1:A5)' },
          ],
        },
      ],
    },
    { id: 'data', label: t('tab.data'), groups: [{ title: 'Tools', items: [{ id: 'clear-cell', label: 'Clear Cell', command: 'clearCell' }] }] },
    { id: 'review', label: t('tab.review'), groups: [{ title: t('grp.comments'), items: [{ id: 'info', label: 'Local Direct Calc', command: 'noop' }] }] },
    { id: 'view', label: t('tab.view'), groups: [{ title: t('grp.views'), items: [{ id: 'normal', label: 'Normal Grid', command: 'noop' }] }] },
  ];
}

function buildPptTabs(t: (k: string) => string): RibbonTab[] {
  return [
    { id: 'file', label: t('tab.file'), isFile: true, groups: [] },
    {
      id: 'home',
      label: t('tab.home'),
      groups: [
        {
          title: 'Slides',
          items: [
            { id: 'new-slide', label: 'New Slide', icon: 'plus', command: 'addSlide', large: true, primary: true },
            { id: 'dup-slide', label: 'Duplicate', icon: 'copy', command: 'duplicateSlide', large: true },
          ],
        },
        {
          title: t('grp.export'),
          items: [
            { id: 'open-pptx', label: 'Open .pptx', icon: 'open', command: 'openFile', large: true },
            { id: 'save-pptx', label: 'Save .pptx', icon: 'save', command: 'savePptx', large: true },
            { id: 'export-pdf', label: t('cmd.exportPdf'), icon: 'pdf', command: 'exportPdf', large: true },
          ],
        },
      ],
    },
    { id: 'insert', label: t('tab.insert'), groups: [{ title: 'Slides', items: [{ id: 'new-slide-2', label: 'New Slide', icon: 'plus', command: 'addSlide', large: true }] }] },
    { id: 'draw', label: t('tab.draw'), groups: [{ title: 'Tools', items: [{ id: 'del-slide', label: 'Delete Slide', command: 'deleteSlide' }] }] },
    {
      id: 'design',
      label: t('tab.design'),
      groups: [
        {
          title: 'Themes',
          items: [
            { id: 't-light', label: 'Office Light', command: 'setTheme', value: 'light' },
            { id: 't-blue', label: 'Corporate Blue', command: 'setTheme', value: 'blue' },
            { id: 't-dark', label: 'Executive Dark', command: 'setTheme', value: 'dark' },
            { id: 't-warm', label: 'Warm Accent', command: 'setTheme', value: 'warm' },
          ],
        },
      ],
    },
    { id: 'transitions', label: t('tab.transitions'), groups: [{ title: 'Transition', items: [{ id: 'tr-none', label: 'Instant (Zero Lag)', command: 'noop' }] }] },
    { id: 'animations', label: t('tab.animations'), groups: [{ title: 'Preview', items: [{ id: 'anim', label: 'Fade In', command: 'noop' }] }] },
    {
      id: 'slideshow',
      label: t('tab.slideshow'),
      groups: [{ title: 'Start Slide Show', items: [{ id: 'play', label: 'From Current (F5)', icon: 'play', command: 'startShow', large: true, primary: true }] }],
    },
    { id: 'review', label: t('tab.review'), groups: [{ title: 'Notes', items: [{ id: 'notes', label: 'Speaker Notes Ready', command: 'noop' }] }] },
    { id: 'view', label: t('tab.view'), groups: [{ title: t('grp.views'), items: [{ id: 'normal', label: 'Normal View', command: 'noop' }] }] },
  ];
}

export const Ribbon: React.FC<RibbonProps> = ({ module, lang, activeTab, onSelectTab, onCommand }) => {
  const t = createTranslator(lang);
  const [collapsed, setCollapsed] = useState(false);
  const [hoveredItem, setHoveredItem] = useState<{ item: RibbonGroupItem; x: number; y: number } | null>(null);

  const tabs = module === 'word' ? buildWordTabs(t) : module === 'excel' ? buildExcelTabs(t) : buildPptTabs(t);
  const accent = module === 'word' ? '#185abd' : module === 'excel' ? '#107c41' : '#c43e1c';
  const currentTab = tabs.find((tab) => tab.id === activeTab) || tabs[1];

  return (
    <div className="cusc-ribbon" style={{ ['--active-accent' as string]: accent }}>
      <div className="cusc-ribbon-tabs">
        {tabs.map((tab) => (
          <button
            key={tab.id}
            className={`cusc-ribbon-tab ${tab.isFile ? 'file-tab' : ''} ${activeTab === tab.id && !collapsed ? 'active' : ''}`}
            onClick={() => {
              onSelectTab(tab.id);
              if (tab.id !== 'file' && collapsed) setCollapsed(false);
            }}
            onDoubleClick={() => tab.id !== 'file' && setCollapsed((c) => !c)}
          >
            {tab.label}
          </button>
        ))}

        <div className="cusc-ribbon-inline-pickers">
          {module === 'word' && activeTab === 'home' && !collapsed && (
            <>
              <select
                className="cusc-select"
                defaultValue="Calibri"
                title="Font Family"
                onChange={(e) => onCommand('fontName', e.target.value)}
              >
                <option value="Calibri">Calibri</option>
                <option value="Segoe UI">Segoe UI</option>
                <option value="Times New Roman">Times New Roman</option>
                <option value="Arial">Arial</option>
                <option value="Georgia">Georgia</option>
                <option value="Consolas">Consolas</option>
              </select>
              <select
                className="cusc-select"
                defaultValue="3"
                title="Font Size"
                onChange={(e) => onCommand('fontSize', e.target.value)}
              >
                <option value="1">8 pt</option>
                <option value="2">10 pt</option>
                <option value="3">12 pt</option>
                <option value="4">14 pt</option>
                <option value="5">18 pt</option>
                <option value="6">24 pt</option>
                <option value="7">36 pt</option>
              </select>
              <label className="cusc-color-btn" title="Font Color">
                <span>A</span>
                <input type="color" defaultValue="#1f1f1f" onChange={(e) => onCommand('foreColor', e.target.value)} />
              </label>
            </>
          )}
          <button
            className="cusc-ribbon-toggle"
            title={collapsed ? t('ribbon.expand') : t('ribbon.collapse')}
            onClick={() => setCollapsed((c) => !c)}
          >
            {collapsed ? '▼' : '▲'}
          </button>
        </div>
      </div>

      {!collapsed && currentTab && currentTab.groups.length > 0 && (
        <div className="cusc-ribbon-body">
          {currentTab.groups.map((grp) => (
            <div key={grp.title} className="cusc-ribbon-group">
              <div className="cusc-ribbon-controls">
                {grp.items.map((item) => (
                  <button
                    key={item.id}
                    className={`cusc-btn ${item.primary ? 'primary' : ''} ${item.large ? 'large' : ''} ${item.compact ? 'compact' : ''}`}
                    onClick={() => item.command && onCommand(item.command, item.value)}
                    onMouseEnter={(e) => {
                      if (!item.tooltipTitle && !item.tooltipDesc) return;
                      const rect = e.currentTarget.getBoundingClientRect();
                      setHoveredItem({ item, x: Math.min(rect.left, window.innerWidth - 260), y: rect.bottom + 6 });
                    }}
                    onMouseLeave={() => setHoveredItem(null)}
                  >
                    {item.icon && <FluentIcon name={item.icon} size={item.large ? 22 : 17} />}
                    {item.label && <span>{item.label}</span>}
                  </button>
                ))}
              </div>
              <div className="cusc-ribbon-group-title">{grp.title}</div>
            </div>
          ))}
        </div>
      )}

      {hoveredItem && (
        <div className="cusc-rich-tooltip" style={{ left: hoveredItem.x, top: hoveredItem.y }}>
          <div className="cusc-rich-tooltip-title">
            <span>{hoveredItem.item.tooltipTitle || hoveredItem.item.label}</span>
            {hoveredItem.item.shortcut && <kbd>{hoveredItem.item.shortcut}</kbd>}
          </div>
          {hoveredItem.item.tooltipDesc && <div className="cusc-rich-tooltip-desc">{hoveredItem.item.tooltipDesc}</div>}
        </div>
      )}
    </div>
  );
};
