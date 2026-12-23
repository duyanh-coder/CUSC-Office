import React, { useState } from 'react';
import { EditorModule, Lang, RibbonGroupItem, RibbonTab, WordContextType } from '../types';
import { FluentIcon } from '../icons/Office2024Icons';
import { createTranslator } from '../i18n/translations';

interface RibbonProps {
  module: EditorModule;
  lang: Lang;
  activeTab: string;
  wordContext?: WordContextType;
  onSelectTab: (tabId: string) => void;
  onCommand: (cmd: string, value?: string) => void;
}

function buildWordTabs(t: (k: string) => string, wordContext: WordContextType, lang: Lang): RibbonTab[] {
  const base: RibbonTab[] = [
    { id: 'file', label: t('tab.file'), isFile: true, groups: [] },
    { id: 'home', label: t('tab.home'), groups: [] },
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
            { id: 'bookmark', label: 'Bookmark', icon: 'book', command: 'insertBookmark', large: true, tooltipTitle: 'Bookmark', tooltipDesc: 'Create a bookmark anchor.' },
          ],
        },
        {
          title: t('grp.hf'),
          items: [{ id: 'hf', label: t('cmd.hf'), icon: 'header-footer', command: 'toggleHeaderFooter', large: true, tooltipTitle: t('cmd.hf'), tooltipDesc: t('tip.hf') }],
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
            { id: 'eq', label: 'Equation', icon: 'sum', command: 'insertEquation', large: true, tooltipTitle: 'Equation', tooltipDesc: 'Insert math equation.' },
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
          items: [{ id: 'hl-clear', label: t('cmd.clearFmt'), icon: 'eraser', command: 'hiliteColor', value: 'transparent', large: true }],
        },
        {
          title: t('grp.pens'),
          items: [
            { id: 'hl-yellow', label: 'Yellow', icon: 'highlight', command: 'hiliteColor', value: '#fff59d', large: true },
            { id: 'hl-green', label: 'Green', icon: 'highlight', command: 'hiliteColor', value: '#c8e6c9', large: true },
            { id: 'hl-cyan', label: 'Cyan', icon: 'highlight', command: 'hiliteColor', value: '#b2ebf2', large: true },
            { id: 'hl-pink', label: 'Pink', icon: 'highlight', command: 'hiliteColor', value: '#f8bbd0', large: true },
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
            { id: 'theme-office', label: 'Office 2024', command: 'applyDocTheme', value: 'office' },
            { id: 'theme-modern', label: 'Modern Serif', command: 'applyDocTheme', value: 'serif' },
            { id: 'clear', label: t('cmd.clearFmt'), icon: 'eraser', command: 'removeFormat' },
          ],
        },
        {
          title: t('grp.pageBg'),
          items: [
            { id: 'wm-conf', label: 'Watermark', command: 'toggleWatermark' },
            { id: 'pg-white', label: 'White', command: 'setPageColor', value: '#ffffff' },
            { id: 'pg-cream', label: 'Warm', command: 'setPageColor', value: '#fdf8ee' },
            { id: 'pg-ice', label: 'Soft Blue', command: 'setPageColor', value: '#f4f8fd' },
            { id: 'pg-border', label: 'Page Border', command: 'togglePageBorder' },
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
            { id: 'm-normal', label: 'Normal', icon: 'margins', command: 'setMargins', value: 'normal', large: true },
            { id: 'm-narrow', label: 'Narrow', icon: 'margins', command: 'setMargins', value: 'narrow', large: true },
            { id: 'm-wide', label: 'Wide', icon: 'margins', command: 'setMargins', value: 'wide', large: true },
            { id: 'orient-port', label: lang === 'vi' ? 'Khổ Dọc' : 'Portrait', icon: 'page-break', command: 'setOrientation', value: 'portrait', large: true },
            { id: 'orient-land', label: lang === 'vi' ? 'Khổ Ngang' : 'Landscape', icon: 'columns', command: 'setOrientation', value: 'landscape', large: true },
            { id: 'col-1', label: '1 Col', icon: 'columns', command: 'setColumns', value: '1', large: true },
            { id: 'col-2', label: '2 Cols', icon: 'columns', command: 'setColumns', value: '2', large: true },
            { id: 'add-page', label: lang === 'vi' ? '+ Trang mới' : 'New Page', icon: 'plus', command: 'insertPageBreak', large: true },
          ],
        },
        {
          title: t('grp.paraLayout'),
          items: [
            { id: 'l-outdent', label: 'Indent -', icon: 'indent-dec', command: 'outdent', large: true },
            { id: 'l-indent', label: 'Indent +', icon: 'indent-inc', command: 'indent', large: true },
            { id: 'l-space', label: 'Spacing', icon: 'line-spacing', command: 'cycleLineSpacing', large: true },
          ],
        },
      ],
    },
    {
      id: 'references',
      label: t('tab.references'),
      groups: [
        { title: t('grp.toc'), items: [{ id: 'toc', label: t('cmd.toc'), icon: 'book', command: 'insertTOC', large: true, primary: true }] },
        { title: t('grp.footnotes'), items: [{ id: 'fn', label: t('cmd.footnote'), icon: 'plus', command: 'insertFootnote', large: true }] },
        {
          title: t('grp.citations'),
          items: [
            { id: 'cite', label: 'Citation', icon: 'comment', command: 'insertCitation', large: true },
            { id: 'caption', label: 'Caption', icon: 'plus', command: 'insertCaption', large: true },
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
            { id: 'spell', label: 'Spell Check', icon: 'book', command: 'toggleSpellCheck', large: true },
            { id: 'wordcount', label: t('cmd.wordCount'), icon: 'book', command: 'showWordCount', large: true },
          ],
        },
        {
          title: t('grp.speech'),
          items: [
            { id: 'readaloud', label: t('cmd.readAloud'), icon: 'speaker', command: 'readAloud', large: true },
            { id: 'stopread', label: 'Stop', command: 'stopReadAloud' },
          ],
        },
        { title: t('grp.comments'), items: [{ id: 'add-comment', label: t('cmd.comment'), icon: 'comment', command: 'insertComment', large: true }] },
        { title: t('grp.tracking'), items: [{ id: 'track', label: 'Track Changes', icon: 'paintbrush', command: 'toggleTrackChanges', large: true }] },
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
            { id: 'z75', label: '75%', icon: 'search', command: 'zoom', value: '75', large: true },
            { id: 'z100', label: '100%', icon: 'search', command: 'zoom', value: '100', large: true },
            { id: 'z125', label: '125%', icon: 'search', command: 'zoom', value: '125', large: true },
            { id: 'z150', label: '150%', icon: 'search', command: 'zoom', value: '150', large: true },
          ],
        },
      ],
    },
  ];

  if (wordContext === 'table') {
    base.push({
      id: 'ctx-table',
      label: lang === 'vi' ? 'Công cụ Bảng' : 'Table Tools',
      groups: [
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
    });
  } else if (wordContext === 'image') {
    base.push({
      id: 'ctx-image',
      label: lang === 'vi' ? 'Định dạng Ảnh' : 'Picture Format',
      groups: [
        {
          title: lang === 'vi' ? 'Kích thước' : 'Size',
          items: [
            { id: 'img-25', label: '25%', icon: 'image', command: 'imageResize', value: '25%', large: true },
            { id: 'img-50', label: '50%', icon: 'image', command: 'imageResize', value: '50%', large: true },
            { id: 'img-75', label: '75%', icon: 'image', command: 'imageResize', value: '75%', large: true },
            { id: 'img-100', label: '100%', icon: 'image', command: 'imageResize', value: '100%', large: true },
          ],
        },
        {
          title: lang === 'vi' ? 'Xoay & Lật' : 'Transform',
          items: [
            { id: 'img-rot', label: lang === 'vi' ? 'Xoay 90°' : 'Rotate 90°', icon: 'redo', command: 'imageRotate', large: true },
            { id: 'img-flip', label: lang === 'vi' ? 'Lật ngang' : 'Flip H', icon: 'replace', command: 'imageFlip', large: true },
          ],
        },
        {
          title: lang === 'vi' ? 'Căn lề & Wrap' : 'Align & Wrap',
          items: [
            { id: 'img-left', label: 'Left', icon: 'align-left', command: 'imageAlign', value: 'left', large: true },
            { id: 'img-center', label: 'Center', icon: 'align-center', command: 'imageAlign', value: 'center', large: true },
            { id: 'img-right', label: 'Right', icon: 'align-right', command: 'imageAlign', value: 'right', large: true },
            { id: 'img-wrap-l', label: 'Wrap L', icon: 'indent-dec', command: 'imageWrap', value: 'left', large: true },
            { id: 'img-wrap-r', label: 'Wrap R', icon: 'indent-inc', command: 'imageWrap', value: 'right', large: true },
          ],
        },
        {
          title: lang === 'vi' ? 'Hiệu ứng & Xóa' : 'Effects & Actions',
          items: [
            { id: 'img-border', label: 'Border', icon: 'table', command: 'imageToggleBorder', large: true },
            { id: 'img-shadow', label: 'Shadow', icon: 'highlight', command: 'imageToggleShadow', large: true },
            { id: 'img-round', label: 'Rounded', icon: 'margins', command: 'imageToggleRound', large: true },
            { id: 'img-gray', label: 'Grayscale', icon: 'paintbrush', command: 'imageToggleGray', large: true },
            { id: 'img-cap', label: 'Caption', icon: 'comment', command: 'insertCaption', large: true },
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
            { id: 'bold', label: t('cmd.bold'), icon: 'bold', command: 'toggleBold' },
            { id: 'italic', label: t('cmd.italic'), icon: 'italic', command: 'toggleItalic' },
          ],
        },
        {
          title: t('grp.paragraph'),
          items: [
            { id: 'left', label: '', icon: 'align-left', command: 'align', value: 'left', compact: true },
            { id: 'center', label: '', icon: 'align-center', command: 'align', value: 'center', compact: true },
            { id: 'right', label: '', icon: 'align-right', command: 'align', value: 'right', compact: true },
          ],
        },
        { title: t('grp.editing'), items: [{ id: 'autosum', label: 'AutoSum', icon: 'sum', command: 'autoSum', large: true }] },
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
    { id: 'slideshow', label: t('tab.slideshow'), groups: [{ title: 'Start Slide Show', items: [{ id: 'play', label: 'From Current (F5)', icon: 'play', command: 'startShow', large: true, primary: true }] }] },
    { id: 'review', label: t('tab.review'), groups: [{ title: 'Notes', items: [{ id: 'notes', label: 'Speaker Notes Ready', command: 'noop' }] }] },
    { id: 'view', label: t('tab.view'), groups: [{ title: t('grp.views'), items: [{ id: 'normal', label: 'Normal View', command: 'noop' }] }] },
  ];
}

export const Ribbon: React.FC<RibbonProps> = ({ module, lang, activeTab, wordContext = 'none', onSelectTab, onCommand }) => {
  const t = createTranslator(lang);
  const [collapsed, setCollapsed] = useState(false);
  const [hoveredItem, setHoveredItem] = useState<{ title: string; desc?: string; shortcut?: string; x: number; y: number } | null>(null);

  const tabs = module === 'word' ? buildWordTabs(t, wordContext, lang) : module === 'excel' ? buildExcelTabs(t) : buildPptTabs(t);
  const accent = module === 'word' ? '#185abd' : module === 'excel' ? '#107c41' : '#c43e1c';
  const currentTab = tabs.find((tab) => tab.id === activeTab) || tabs[1];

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
            onClick={() => {
              onSelectTab(tab.id);
              if (tab.id !== 'file' && collapsed) setCollapsed(false);
            }}
            onDoubleClick={() => tab.id !== 'file' && setCollapsed((c) => !c)}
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
                  <button className="cusc-btn large" onClick={() => onCommand('formatPainter')} {...tip(t('cmd.painter'), t('tip.painter'))}>
                    <FluentIcon name="paintbrush" size={20} />
                    <span>{t('cmd.painter')}</span>
                  </button>
                </div>
                <div className="cusc-ribbon-group-title">{t('grp.clipboard')}</div>
              </div>

              {/* Font (2-row cluster with Font Color & Highlight Color) */}
              <div className="cusc-ribbon-group">
                <div className="cusc-ribbon-rows">
                  <div className="cusc-ribbon-row">
                    <select className="cusc-select" defaultValue="Calibri" onChange={(e) => onCommand('fontName', e.target.value)}>
                      <option value="Calibri">Calibri</option>
                      <option value="Segoe UI">Segoe UI</option>
                      <option value="Times New Roman">Times New Roman</option>
                      <option value="Arial">Arial</option>
                      <option value="Georgia">Georgia</option>
                      <option value="Consolas">Consolas</option>
                    </select>
                    <select className="cusc-select" defaultValue="3" onChange={(e) => onCommand('fontSize', e.target.value)}>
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
                    <button className="cusc-btn compact" onClick={() => onCommand('bold')} {...tip(t('cmd.bold'), t('tip.bold'), 'Ctrl+B')}><FluentIcon name="bold" size={16} /></button>
                    <button className="cusc-btn compact" onClick={() => onCommand('italic')} {...tip(t('cmd.italic'), t('tip.italic'), 'Ctrl+I')}><FluentIcon name="italic" size={16} /></button>
                    <button className="cusc-btn compact" onClick={() => onCommand('underline')} {...tip(t('cmd.underline'), t('tip.underline'), 'Ctrl+U')}><FluentIcon name="underline" size={16} /></button>
                    <button className="cusc-btn compact" onClick={() => onCommand('strikeThrough')} {...tip(t('cmd.strike'), t('tip.strike'))}><FluentIcon name="strike" size={16} /></button>
                    <button className="cusc-btn compact" onClick={() => onCommand('superscript')} {...tip(t('cmd.sup'), t('tip.sup'))}><FluentIcon name="sup" size={16} /></button>
                    <button className="cusc-btn compact" onClick={() => onCommand('subscript')} {...tip(t('cmd.sub'), t('tip.sub'))}><FluentIcon name="sub" size={16} /></button>
                    <label className="cusc-color-split" {...tip(lang === 'vi' ? 'Màu nền chữ (Highlight)' : 'Text Highlight Color', lang === 'vi' ? 'Tô màu nền phía sau chữ.' : 'Highlight text background color.')}>
                      <FluentIcon name="highlight" size={15} />
                      <input type="color" defaultValue="#fff59d" onChange={(e) => onCommand('hiliteColor', e.target.value)} />
                    </label>
                    <label className="cusc-color-split" {...tip(lang === 'vi' ? 'Màu chữ (Font Color)' : 'Font Color', lang === 'vi' ? 'Đổi màu chữ đang chọn.' : 'Change text color.')}>
                      <span style={{ borderBottom: '2.5px solid #d13438', lineHeight: 1 }}>A</span>
                      <input type="color" defaultValue="#1f1f1f" onChange={(e) => onCommand('foreColor', e.target.value)} />
                    </label>
                    <button className="cusc-btn compact" onClick={() => onCommand('removeFormat')} {...tip(t('cmd.clearFmt'), t('tip.clearFmt'))}><FluentIcon name="eraser" size={16} /></button>
                  </div>
                </div>
                <div className="cusc-ribbon-group-title">{t('grp.font')}</div>
              </div>

              {/* Paragraph (2-row cluster with Shading Color & Borders) */}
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
                    <label className="cusc-color-split" {...tip(lang === 'vi' ? 'Màu nền đoạn (Shading)' : 'Paragraph Shading', lang === 'vi' ? 'Tô màu nền cho đoạn văn bản.' : 'Color the background behind text/paragraph.')}>
                      <span>🎨</span>
                      <input type="color" defaultValue="#eaf3fc" onChange={(e) => onCommand('paraShading', e.target.value)} />
                    </label>
                    <button className="cusc-btn compact" onClick={() => onCommand('toggleParaBorder')} {...tip('Borders', 'Add paragraph border.')}><FluentIcon name="table" size={16} /></button>
                  </div>
                </div>
                <div className="cusc-ribbon-group-title">{t('grp.paragraph')}</div>
              </div>

              {/* Styles Gallery */}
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

              {/* Editing & File */}
              <div className="cusc-ribbon-group">
                <div className="cusc-ribbon-row">
                  <button className="cusc-btn large" onClick={() => onCommand('toggleFindReplace')} {...tip(t('cmd.find'), t('tip.find'), 'Ctrl+H')}>
                    <FluentIcon name="search" size={20} />
                    <span>{t('cmd.find')}</span>
                  </button>
                  <button className="cusc-btn large" onClick={() => onCommand('openFile')} {...tip(t('cmd.openDocx'), t('tip.openDocx'))}>
                    <FluentIcon name="open" size={20} />
                    <span>{t('cmd.openDocx')}</span>
                  </button>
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
                <div className="cusc-ribbon-group-title">{t('grp.editing')} &amp; {t('grp.export')}</div>
              </div>
            </div>
          ) : (
            <div className="cusc-ribbon-body">
              {currentTab.groups.map((grp) => (
                <div key={grp.title} className="cusc-ribbon-group">
                  <div className="cusc-ribbon-controls">
                    {grp.items.map((item) => (
                      <button
                        key={item.id}
                        className={`cusc-btn ${item.primary ? 'primary' : ''} ${item.large ? 'large' : ''} ${item.compact ? 'compact' : ''}`}
                        onClick={() => item.command && onCommand(item.command, item.value)}
                        {...tip(item.tooltipTitle || item.label, item.tooltipDesc, item.shortcut)}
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

          {/* MS Office bottom-right Ribbon collapse button */}
          <button
            className="cusc-ribbon-collapse-br"
            title={t('ribbon.collapse')}
            onClick={() => setCollapsed(true)}
          >
            ▲
          </button>
        </div>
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
