import React from 'react';
import { AppModule, RibbonTab } from '../types';
import { FluentIcon } from '../icons/Office2024Icons';

interface RibbonProps {
  module: Exclude<AppModule, 'home'>;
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
          { id: 'cut', label: 'Cut', icon: 'cut', command: 'cut' },
          { id: 'copy', label: 'Copy', icon: 'copy', command: 'copy' },
        ],
      },
      {
        title: 'Font',
        items: [
          { id: 'bold', label: 'B', icon: 'bold', command: 'bold', shortcut: 'Ctrl+B' },
          { id: 'italic', label: 'I', icon: 'italic', command: 'italic', shortcut: 'Ctrl+I' },
          { id: 'underline', label: 'U', icon: 'underline', command: 'underline', shortcut: 'Ctrl+U' },
          { id: 'strike', label: 'S', icon: 'strike', command: 'strikeThrough' },
        ],
      },
      {
        title: 'Paragraph',
        items: [
          { id: 'ul', label: 'Bullets', icon: 'list-ul', command: 'insertUnorderedList' },
          { id: 'ol', label: 'Numbering', icon: 'list-ol', command: 'insertOrderedList' },
          { id: 'left', label: 'Left', icon: 'align-left', command: 'justifyLeft' },
          { id: 'center', label: 'Center', icon: 'align-center', command: 'justifyCenter' },
          { id: 'right', label: 'Right', icon: 'align-right', command: 'justifyRight' },
        ],
      },
      {
        title: 'Styles',
        items: [
          { id: 'normal', label: 'Normal', command: 'formatBlock', value: 'P' },
          { id: 'h1', label: 'Heading 1', command: 'formatBlock', value: 'H1' },
          { id: 'h2', label: 'Heading 2', command: 'formatBlock', value: 'H2' },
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
  {
    id: 'insert',
    label: 'Insert',
    groups: [
      {
        title: 'Tables & Media',
        items: [
          { id: 'table', label: 'Insert Table 3×3', icon: 'table', command: 'insertTable' },
          { id: 'hr', label: 'Page Break / Line', icon: 'plus', command: 'insertHorizontalRule' },
        ],
      },
      {
        title: 'Document',
        items: [
          { id: 'open-docx', label: 'Open .docx', icon: 'open', command: 'openFile' },
        ],
      },
    ],
  },
  { id: 'draw', label: 'Draw', groups: [{ title: 'Tools', items: [{ id: 'ink', label: 'Highlight Yellow', command: 'hiliteColor', value: '#fff59d' }] }] },
  { id: 'design', label: 'Design', groups: [{ title: 'Document Formatting', items: [{ id: 'clear', label: 'Clear Formatting', command: 'removeFormat' }] }] },
  { id: 'layout', label: 'Layout', groups: [{ title: 'Page Setup', items: [{ id: 'zoom-100', label: 'Zoom 100%', command: 'zoom', value: '100' }, { id: 'zoom-125', label: 'Zoom 125%', command: 'zoom', value: '125' }] }] },
  { id: 'references', label: 'References', groups: [{ title: 'Footnotes & TOC', items: [{ id: 'toc', label: 'Insert Summary Heading', command: 'formatBlock', value: 'H2' }] }] },
  { id: 'review', label: 'Review', groups: [{ title: 'Proofing', items: [{ id: 'wordcount', label: 'Word Count (Status Bar)', command: 'noop' }] }] },
  { id: 'view', label: 'View', groups: [{ title: 'Zoom', items: [{ id: 'z75', label: '75%', command: 'zoom', value: '75' }, { id: 'z100', label: '100%', command: 'zoom', value: '100' }, { id: 'z125', label: '125%', command: 'zoom', value: '125' }] }] },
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
        items: [
          { id: 'autosum', label: 'AutoSum', icon: 'sum', command: 'autoSum' },
        ],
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
    groups: [
      {
        title: 'Start Slide Show',
        items: [
          { id: 'play', label: 'From Current Slide (F5)', icon: 'play', command: 'startShow', primary: true },
        ],
      },
    ],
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
      </div>
      {currentTab && currentTab.groups.length > 0 && (
        <div className="cusc-ribbon-body">
          {currentTab.groups.map((grp) => (
            <div key={grp.title} className="cusc-ribbon-group">
              <div className="cusc-ribbon-controls">
                {grp.items.map((item) => (
                  <button
                    key={item.id}
                    className={`cusc-btn ${item.primary ? 'primary' : ''}`}
                    title={item.shortcut ? `${item.label} (${item.shortcut})` : item.label}
                    onClick={() => item.command && onCommand(item.command, item.value)}
                  >
                    {item.icon && <FluentIcon name={item.icon} size={15} />}
                    <span>{item.label}</span>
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
