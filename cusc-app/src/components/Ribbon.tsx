import React from 'react';
import { EditorModule, RibbonTab } from '../types';
import { FluentIcon } from '../icons/Office2024Icons';

interface RibbonProps {
  module: EditorModule;
  activeTab: string;
  onSelectTab: (tabId: string) => void;
  onCommand: (cmd: string, value?: string) => void;
}

const WORD_TABS: RibbonTab[] = [
  { id: 'file', label: 'File', isFile: true, groups: [] },
  {
    id: 'home',
    label: 'Home',
    groups: [
      {
        title: 'Clipboard',
        items: [
          { id: 'paste', label: 'Paste', icon: 'paste', command: 'paste' },
          { id: 'cut', label: '', icon: 'cut', command: 'cut', compact: true, shortcut: 'Ctrl+X' },
          { id: 'copy', label: '', icon: 'copy', command: 'copy', compact: true, shortcut: 'Ctrl+C' },
          { id: 'painter', label: 'Format', icon: 'paintbrush', command: 'formatPainter' },
        ],
      },
      {
        title: 'Font',
        items: [
          { id: 'bold', label: '', icon: 'bold', command: 'bold', compact: true, shortcut: 'Ctrl+B' },
          { id: 'italic', label: '', icon: 'italic', command: 'italic', compact: true, shortcut: 'Ctrl+I' },
          { id: 'underline', label: '', icon: 'underline', command: 'underline', compact: true, shortcut: 'Ctrl+U' },
          { id: 'strike', label: '', icon: 'strike', command: 'strikeThrough', compact: true },
          { id: 'sub', label: '', icon: 'sub', command: 'subscript', compact: true },
          { id: 'sup', label: '', icon: 'sup', command: 'superscript', compact: true },
          { id: 'grow', label: 'A+', command: 'growFont' },
          { id: 'shrink', label: 'A-', command: 'shrinkFont' },
          { id: 'clear-fmt', label: '', icon: 'eraser', command: 'removeFormat', compact: true },
        ],
      },
      {
        title: 'Paragraph',
        items: [
          { id: 'ul', label: '', icon: 'list-ul', command: 'insertUnorderedList', compact: true },
          { id: 'ol', label: '', icon: 'list-ol', command: 'insertOrderedList', compact: true },
          { id: 'outdent', label: '', icon: 'indent-dec', command: 'outdent', compact: true },
          { id: 'indent', label: '', icon: 'indent-inc', command: 'indent', compact: true },
          { id: 'left', label: '', icon: 'align-left', command: 'justifyLeft', compact: true },
          { id: 'center', label: '', icon: 'align-center', command: 'justifyCenter', compact: true },
          { id: 'right', label: '', icon: 'align-right', command: 'justifyRight', compact: true },
          { id: 'justify', label: '', icon: 'align-justify', command: 'justifyFull', compact: true },
          { id: 'ls', label: '1.5×', icon: 'line-spacing', command: 'cycleLineSpacing' },
        ],
      },
      {
        title: 'Styles',
        items: [
          { id: 'normal', label: 'Normal', command: 'formatBlock', value: 'P' },
          { id: 'h1', label: 'Heading 1', command: 'formatBlock', value: 'H1' },
          { id: 'h2', label: 'Heading 2', command: 'formatBlock', value: 'H2' },
          { id: 'h3', label: 'Heading 3', command: 'formatBlock', value: 'H3' },
          { id: 'quote', label: 'Quote', command: 'formatBlock', value: 'BLOCKQUOTE' },
        ],
      },
      {
        title: 'Editing',
        items: [
          { id: 'find', label: 'Find & Replace', icon: 'search', command: 'toggleFindReplace', shortcut: 'Ctrl+H' },
          { id: 'selectAll', label: 'Select All', command: 'selectAll', shortcut: 'Ctrl+A' },
        ],
      },
    ],
  },
  {
    id: 'insert',
    label: 'Insert',
    groups: [
      {
        title: 'Pages',
        items: [
          { id: 'cover', label: 'Cover Page', icon: 'book', command: 'insertCoverPage' },
          { id: 'page-break', label: 'Page Break', icon: 'page-break', command: 'insertPageBreak' },
        ],
      },
      {
        title: 'Tables',
        items: [
          { id: 'table-3x3', label: 'Table 3×3', icon: 'table', command: 'insertTable', value: '3x3' },
          { id: 'table-5x4', label: 'Table 5×4', icon: 'table', command: 'insertTable', value: '5x4' },
        ],
      },
      {
        title: 'Illustrations & Links',
        items: [
          { id: 'picture', label: 'Pictures', icon: 'image', command: 'insertImage' },
          { id: 'link', label: 'Link', icon: 'link', command: 'insertLink' },
          { id: 'callout', label: 'Text Box', icon: 'comment', command: 'insertTextBox' },
        ],
      },
      {
        title: 'Header & Footer',
        items: [
          { id: 'hf', label: 'Header / Footer', icon: 'header-footer', command: 'toggleHeaderFooter' },
        ],
      },
      {
        title: 'Text & Symbols',
        items: [
          { id: 'date', label: 'Date & Time', icon: 'plus', command: 'insertDateTime' },
          { id: 'sym-copy', label: '© ® ™ ₫', icon: 'omega', command: 'toggleSymbolBar' },
        ],
      },
    ],
  },
  {
    id: 'draw',
    label: 'Draw',
    groups: [
      {
        title: 'Highlighter Pens',
        items: [
          { id: 'hl-yellow', label: 'Yellow', icon: 'highlight', command: 'hiliteColor', value: '#fff59d' },
          { id: 'hl-green', label: 'Green', icon: 'highlight', command: 'hiliteColor', value: '#c8e6c9' },
          { id: 'hl-cyan', label: 'Cyan', icon: 'highlight', command: 'hiliteColor', value: '#b2ebf2' },
          { id: 'hl-clear', label: 'No Color', icon: 'eraser', command: 'hiliteColor', value: 'transparent' },
        ],
      },
    ],
  },
  {
    id: 'design',
    label: 'Design',
    groups: [
      {
        title: 'Document Formatting',
        items: [
          { id: 'theme-office', label: 'Office 2024', command: 'applyDocTheme', value: 'office' },
          { id: 'theme-modern', label: 'Modern Serif', command: 'applyDocTheme', value: 'serif' },
          { id: 'clear', label: 'Clear Formatting', icon: 'eraser', command: 'removeFormat' },
        ],
      },
      {
        title: 'Page Background',
        items: [
          { id: 'pg-white', label: 'White', command: 'setPageColor', value: '#ffffff' },
          { id: 'pg-cream', label: 'Warm Paper', command: 'setPageColor', value: '#fdf8ee' },
          { id: 'pg-ice', label: 'Soft Blue', command: 'setPageColor', value: '#f4f8fd' },
        ],
      },
    ],
  },
  {
    id: 'layout',
    label: 'Layout',
    groups: [
      {
        title: 'Page Setup',
        items: [
          { id: 'm-normal', label: 'Normal Margins', icon: 'margins', command: 'setMargins', value: 'normal' },
          { id: 'm-narrow', label: 'Narrow', icon: 'margins', command: 'setMargins', value: 'narrow' },
          { id: 'm-wide', label: 'Wide', icon: 'margins', command: 'setMargins', value: 'wide' },
          { id: 'orient', label: 'Portrait / Landscape', command: 'toggleOrientation' },
          { id: 'col-1', label: '1 Col', icon: 'columns', command: 'setColumns', value: '1' },
          { id: 'col-2', label: '2 Cols', icon: 'columns', command: 'setColumns', value: '2' },
        ],
      },
    ],
  },
  {
    id: 'references',
    label: 'References',
    groups: [
      {
        title: 'Table of Contents',
        items: [
          { id: 'toc', label: 'Insert Table of Contents', icon: 'book', command: 'insertTOC', primary: true },
        ],
      },
      {
        title: 'Footnotes',
        items: [
          { id: 'fn', label: 'Insert Footnote', icon: 'plus', command: 'insertFootnote' },
        ],
      },
    ],
  },
  {
    id: 'review',
    label: 'Review',
    groups: [
      {
        title: 'Proofing & Speech',
        items: [
          { id: 'wordcount', label: 'Word Count', icon: 'book', command: 'showWordCount' },
          { id: 'readaloud', label: 'Read Aloud', icon: 'speaker', command: 'readAloud' },
        ],
      },
      {
        title: 'Comments',
        items: [
          { id: 'add-comment', label: 'New Comment', icon: 'comment', command: 'insertComment' },
        ],
      },
    ],
  },
  {
    id: 'view',
    label: 'View',
    groups: [
      {
        title: 'Views',
        items: [
          { id: 'read-mode', label: 'Read Mode', icon: 'book', command: 'toggleReadMode' },
          { id: 'print-layout', label: 'Print Layout', command: 'setPrintLayout' },
        ],
      },
      {
        title: 'Show',
        items: [
          { id: 'ruler', label: 'Ruler', icon: 'ruler', command: 'toggleRuler' },
          { id: 'navpane', label: 'Navigation Pane', icon: 'sidebar', command: 'toggleNavPane' },
        ],
      },
      {
        title: 'Zoom',
        items: [
          { id: 'z75', label: '75%', command: 'zoom', value: '75' },
          { id: 'z100', label: '100%', command: 'zoom', value: '100' },
          { id: 'z125', label: '125%', command: 'zoom', value: '125' },
        ],
      },
      {
        title: 'Export',
        items: [
          { id: 'save-docx', label: 'Save .docx', icon: 'save', command: 'saveDocx', primary: true },
          { id: 'export-pdf', label: 'Export PDF', icon: 'pdf', command: 'exportPdf' },
        ],
      },
    ],
  },
];

const EXCEL_TABS: RibbonTab[] = [
  { id: 'file', label: 'File', isFile: true, groups: [] },
  {
    id: 'home',
    label: 'Home',
    groups: [
      {
        title: 'Font',
        items: [
          { id: 'bold', label: 'Bold', icon: 'bold', command: 'toggleBold' },
          { id: 'italic', label: 'Italic', icon: 'italic', command: 'toggleItalic' },
        ],
      },
      {
        title: 'Alignment',
        items: [
          { id: 'left', label: 'Left', icon: 'align-left', command: 'align', value: 'left' },
          { id: 'center', label: 'Center', icon: 'align-center', command: 'align', value: 'center' },
          { id: 'right', label: 'Right', icon: 'align-right', command: 'align', value: 'right' },
        ],
      },
      {
        title: 'Editing',
        items: [{ id: 'autosum', label: 'AutoSum', icon: 'sum', command: 'autoSum' }],
      },
      {
        title: 'File & Export',
        items: [
          { id: 'open-xlsx', label: 'Open .xlsx', icon: 'open', command: 'openFile' },
          { id: 'save-xlsx', label: 'Save .xlsx', icon: 'save', command: 'saveXlsx', primary: true },
          { id: 'export-pdf', label: 'Export PDF', icon: 'pdf', command: 'exportPdf' },
        ],
      },
    ],
  },
  { id: 'insert', label: 'Insert', groups: [{ title: 'Sheets', items: [{ id: 'add-sheet', label: 'New Sheet', icon: 'plus', command: 'addSheet' }] }] },
  { id: 'page_layout', label: 'Page Layout', groups: [{ title: 'Page Setup', items: [{ id: 'print', label: 'Print / PDF', icon: 'pdf', command: 'exportPdf' }] }] },
  {
    id: 'formulas',
    label: 'Formulas',
    groups: [
      {
        title: 'Function Library',
        items: [
          { id: 'f-sum', label: 'SUM', icon: 'sum', command: 'insertFormula', value: '=SUM(A1:A5)' },
          { id: 'f-avg', label: 'AVERAGE', command: 'insertFormula', value: '=AVERAGE(A1:A5)' },
          { id: 'f-max', label: 'MAX', command: 'insertFormula', value: '=MAX(A1:A5)' },
        ],
      },
    ],
  },
  { id: 'data', label: 'Data', groups: [{ title: 'Sort & Filter', items: [{ id: 'clear-cell', label: 'Clear Cell', command: 'clearCell' }] }] },
  { id: 'review', label: 'Review', groups: [{ title: 'Comments', items: [{ id: 'info', label: 'Local Direct Calc', command: 'noop' }] }] },
  { id: 'view', label: 'View', groups: [{ title: 'Workbook Views', items: [{ id: 'normal', label: 'Normal Grid', command: 'noop' }] }] },
];

const PPT_TABS: RibbonTab[] = [
  { id: 'file', label: 'File', isFile: true, groups: [] },
  {
    id: 'home',
    label: 'Home',
    groups: [
      {
        title: 'Slides',
        items: [
          { id: 'new-slide', label: 'New Slide', icon: 'plus', command: 'addSlide', primary: true },
          { id: 'dup-slide', label: 'Duplicate', icon: 'copy', command: 'duplicateSlide' },
        ],
      },
      {
        title: 'File & Export',
        items: [
          { id: 'open-pptx', label: 'Open .pptx', icon: 'open', command: 'openFile' },
          { id: 'save-pptx', label: 'Save .pptx', icon: 'save', command: 'savePptx' },
          { id: 'export-pdf', label: 'Export PDF', icon: 'pdf', command: 'exportPdf' },
        ],
      },
    ],
  },
  { id: 'insert', label: 'Insert', groups: [{ title: 'Slides', items: [{ id: 'new-slide-2', label: 'New Slide', icon: 'plus', command: 'addSlide' }] }] },
  { id: 'draw', label: 'Draw', groups: [{ title: 'Tools', items: [{ id: 'del-slide', label: 'Delete Current Slide', command: 'deleteSlide' }] }] },
  {
    id: 'design',
    label: 'Design',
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
  { id: 'transitions', label: 'Transitions', groups: [{ title: 'Transition', items: [{ id: 'tr-none', label: 'Instant (Zero Lag)', command: 'noop' }] }] },
  { id: 'animations', label: 'Animations', groups: [{ title: 'Preview', items: [{ id: 'anim', label: 'Fade In', command: 'noop' }] }] },
  {
    id: 'slideshow',
    label: 'Slide Show',
    groups: [{ title: 'Start Slide Show', items: [{ id: 'play', label: 'From Current Slide (F5)', icon: 'play', command: 'startShow', primary: true }] }],
  },
  { id: 'review', label: 'Review', groups: [{ title: 'Notes', items: [{ id: 'notes', label: 'Speaker Notes Ready', command: 'noop' }] }] },
  { id: 'view', label: 'View', groups: [{ title: 'Presentation Views', items: [{ id: 'normal', label: 'Normal View', command: 'noop' }] }] },
];

export const Ribbon: React.FC<RibbonProps> = ({ module, activeTab, onSelectTab, onCommand }) => {
  const tabs = module === 'word' ? WORD_TABS : module === 'excel' ? EXCEL_TABS : PPT_TABS;
  const accent = module === 'word' ? '#185abd' : module === 'excel' ? '#107c41' : '#c43e1c';
  const currentTab = tabs.find((t) => t.id === activeTab) || tabs[1];

  return (
    <div className="cusc-ribbon" style={{ ['--active-accent' as string]: accent }}>
      <div className="cusc-ribbon-tabs">
        {tabs.map((tab) => (
          <button
            key={tab.id}
            className={`cusc-ribbon-tab ${tab.isFile ? 'file-tab' : ''} ${activeTab === tab.id ? 'active' : ''}`}
            onClick={() => onSelectTab(tab.id)}
          >
            {tab.label}
          </button>
        ))}

        {module === 'word' && activeTab === 'home' && (
          <div className="cusc-ribbon-inline-pickers">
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
          </div>
        )}
      </div>

      {currentTab && currentTab.groups.length > 0 && (
        <div className="cusc-ribbon-body">
          {currentTab.groups.map((grp) => (
            <div key={grp.title} className="cusc-ribbon-group">
              <div className="cusc-ribbon-controls">
                {grp.items.map((item) => (
                  <button
                    key={item.id}
                    className={`cusc-btn ${item.primary ? 'primary' : ''} ${item.compact ? 'compact' : ''}`}
                    title={item.shortcut ? `${item.label || item.id} (${item.shortcut})` : item.label || item.id}
                    onClick={() => item.command && onCommand(item.command, item.value)}
                  >
                    {item.icon && <FluentIcon name={item.icon} size={15} />}
                    {item.label && <span>{item.label}</span>}
                  </button>
                ))}
              </div>
              <div className="cusc-ribbon-group-title">{grp.title}</div>
            </div>
          ))}
        </div>
      )}
    </div>
  );
};
