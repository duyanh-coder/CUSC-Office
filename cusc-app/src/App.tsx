import React, { useEffect, useRef, useState } from 'react';
import { AppModule, DocumentTab, EditorModule, ExcelUiState, HealthStats, Lang, LocalFileInfo, OfficeOptions, PaperSizeKey, SelectionFormatState, SheetCell, SlideItem, WordContextType } from './types';
import { createTranslator } from './i18n/translations';
import { isNativeDesktop, nativeWindowAction, onNativeWindowState } from './utils/nativeBridge';
import {
  ExcelBadgeIcon,
  FluentIcon,
  PowerPointBadgeIcon,
  WordBadgeIcon,
} from './icons/Office2024Icons';
import { Ribbon } from './components/Ribbon';
import { WordEditor, WordEditorHandle } from './components/WordEditor';
import { ExcelEditor, ExcelEditorHandle } from './components/ExcelEditor';
import { PowerPointEditor, PowerPointEditorHandle } from './components/PowerPointEditor';
import { BackstageHome } from './components/BackstageHome';

const DEFAULT_OPTIONS: OfficeOptions = {
  lang: 'en',
  defaultFont: 'Calibri',
  defaultPaperSize: 'A4',
  defaultOrientation: 'portrait',
  defaultMargins: 'normal',
  defaultSpellCheck: true,
  defaultPageColor: '#ffffff',
};

function loadSavedOptions(): OfficeOptions {
  try {
    const raw = localStorage.getItem('cusc_office_options_v1');
    if (raw) return { ...DEFAULT_OPTIONS, ...JSON.parse(raw) };
  } catch {
    // ignore
  }
  return DEFAULT_OPTIONS;
}

const WORD_TEMPLATES: { id: string; titleEn: string; titleVi: string; descEn: string; descVi: string; html: string }[] = [
  {
    id: 'blank',
    titleEn: 'Blank Document',
    titleVi: 'Trang trắng (Blank)',
    descEn: 'Clean empty page with your default paper & font settings.',
    descVi: 'Trang soạn thảo trống theo cấu hình mặc định.',
    html: '<p><br/></p>',
  },
  {
    id: 'letter',
    titleEn: 'Official Letter',
    titleVi: 'Công văn hành chính',
    descEn: 'Standard Vietnamese/English administrative document layout.',
    descVi: 'Mẫu Quốc hiệu, Tiêu ngữ, Số/Ký hiệu, Kính gửi, Nơi nhận.',
    html: `<p style="text-align:center;"><strong>CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM</strong><br/><u>Độc lập - Tự do - Hạnh phúc</u></p><p style="text-align:right;"><em>Cần Thơ, ngày ${new Date().toLocaleDateString('vi-VN')}</em></p><h2 style="text-align:center;">CÔNG VĂN</h2><p><strong>Kính gửi:</strong> Ban Giám đốc / Quý đơn vị</p><p>Nội dung công văn...</p><p style="text-align:right;"><strong>Đơn vị ban hành</strong></p>`,
  },
  {
    id: 'minutes',
    titleEn: 'Meeting Minutes',
    titleVi: 'Biên bản cuộc họp',
    descEn: 'Agenda, attendees, discussion points, and action items.',
    descVi: 'Thành phần tham dự, nội dung thảo luận và kết luận.',
    html: `<h1 style="text-align:center;">BIÊN BẢN CUỘC HỌP</h1><p><strong>Thời gian:</strong> ${new Date().toLocaleString('vi-VN')}</p><p><strong>Thành phần tham dự:</strong> ...</p><h2>1. Nội dung cuộc họp</h2><p>Chi tiết thảo luận...</p><h2>2. Kết luận &amp; Phân công</h2><table><tr><th>STT</th><th>Nội dung công việc</th><th>Người phụ trách</th><th>Hạn hoàn thành</th></tr><tr><td>1</td><td>...</td><td>...</td><td>...</td></tr></table>`,
  },
  {
    id: 'report',
    titleEn: 'Project Report',
    titleVi: 'Báo cáo tổng hợp',
    descEn: 'Executive summary, milestones table, and recommendations.',
    descVi: 'Tóm tắt điều hành, bảng tiến độ và kiến nghị.',
    html: `<h1>BÁO CÁO TỔNG HỢP</h1><p><em>Người lập: ... | Ngày: ${new Date().toLocaleDateString('vi-VN')}</em></p><h2>1. Tóm tắt kết quả</h2><p>Nhập nội dung tóm tắt...</p><h2>2. Bảng tiến độ thực hiện</h2><table><tr><th>Hạng mục</th><th>Trạng thái</th><th>Ghi chú</th></tr><tr><td>Giai đoạn 1</td><td>Hoàn thành</td><td>Đạt yêu cầu</td></tr></table><h2>3. Đề xuất &amp; Kiến nghị</h2><p>...</p>`,
  },
  {
    id: 'cv',
    titleEn: 'Resume / CV',
    titleVi: 'Hồ sơ năng lực (CV)',
    descEn: 'Clean structured layout for experience, education & skills.',
    descVi: 'Bố cục chuyên nghiệp cho kinh nghiệm, học vấn và kỹ năng.',
    html: `<h1>HỌ VÀ TÊN</h1><p>Email: example@cusc.vn | SĐT: 09xx.xxx.xxx | Địa chỉ: Cần Thơ</p><h2>Mục tiêu nghề nghiệp</h2><p>...</p><h2>Kinh nghiệm làm việc</h2><p><strong>Chức danh — Công ty</strong> (2022 - Nay)</p><h2>Học vấn &amp; Kỹ năng</h2><p>...</p>`,
  },
];

export const App: React.FC = () => {
  const [options, setOptions] = useState<OfficeOptions>(() => loadSavedOptions());
  const [lang, setLang] = useState<Lang>(() => loadSavedOptions().lang);
  const t = createTranslator(lang);
  const [tabs, setTabs] = useState<DocumentTab[]>([]);
  const [activeId, setActiveId] = useState<string>('home');
  const [activeRibbonTab, setActiveRibbonTab] = useState('home');
  const [wordContext, setWordContext] = useState<WordContextType>('none');
  const [selectionFormat, setSelectionFormat] = useState<SelectionFormatState>({
    fontName: 'Calibri',
    fontSize: '3',
    bold: false,
    italic: false,
    underline: false,
    strike: false,
  });
  const [formatPainterActive, setFormatPainterActive] = useState(false);
  const [excelUiState, setExcelUiState] = useState<ExcelUiState | undefined>(undefined);
  const [statusText, setStatusText] = useState('Ready');
  const [isWinMaximized, setIsWinMaximized] = useState(false);
  const [showNewTemplateModal, setShowNewTemplateModal] = useState(false);
  const [showOptionsModal, setShowOptionsModal] = useState(false);
  const [optionsDraft, setOptionsDraft] = useState<OfficeOptions>(() => loadSavedOptions());
  const [pendingCloseTabId, setPendingCloseTabId] = useState<string | null>(null);
  const [pendingCloseApp, setPendingCloseApp] = useState(false);
  const [recentFiles, setRecentFiles] = useState<LocalFileInfo[]>([]);
  const [health, setHealth] = useState<HealthStats>({
    rssMB: 0,
    heapMB: 0,
    mode: 'Direct Local (Zero-Daemon)',
    bridgeOnline: false,
  });

  const wordRefs = useRef<Record<string, WordEditorHandle | null>>({});
  const excelRefs = useRef<Record<string, ExcelEditorHandle | null>>({});
  const pptRefs = useRef<Record<string, PowerPointEditorHandle | null>>({});
  const docTabBarRef = useRef<HTMLDivElement>(null);
  const [showTabListMenu, setShowTabListMenu] = useState(false);

  useEffect(() => {
    return onNativeWindowState((max) => setIsWinMaximized(max));
  }, []);

  useEffect(() => {
    if (isNativeDesktop()) {
      setHealth({
        rssMB: 45,
        heapMB: 0,
        mode: 'Native Windows Desktop Software (Zero HTTP Server)',
        bridgeOnline: true,
      });
      return;
    }
    fetch('/api/health')
      .then((r) => (r.ok ? r.json() : null))
      .then((data) => {
        if (data?.memoryMB) {
          setHealth({
            rssMB: data.memoryMB.rss,
            heapMB: data.memoryMB.heapUsed,
            mode: 'Direct Local + cusc-bridge',
            bridgeOnline: true,
            docsDir: data.docsDir,
          });
        }
      })
      .catch(() => {});

    fetch('/api/files')
      .then((r) => (r.ok ? r.json() : null))
      .then((data) => {
        if (Array.isArray(data?.files)) setRecentFiles(data.files);
      })
      .catch(() => {});
  }, []);

  const currentTab = tabs.find((t) => t.id === activeId);
  const currentModule: AppModule = currentTab ? currentTab.module : 'home';

  const createDocTab = (
    mod: EditorModule,
    customTitle?: string,
    initialData?: string | { html?: string; cells?: Record<string, SheetCell>; slides?: SlideItem[] }
  ) => {
    const id = `tab-${Date.now()}`;
    const ext = mod === 'word' ? 'docx' : mod === 'excel' ? 'xlsx' : 'pptx';
    const prefix = mod === 'word' ? 'Document' : mod === 'excel' ? 'Book' : 'Presentation';
    const count = tabs.filter((t) => t.module === mod).length + 1;
    const title = customTitle || `${prefix}${count}.${ext}`;
    const payload = typeof initialData === 'string' ? { html: initialData } : (initialData || {});
    setTabs((prev) => [
      ...prev,
      {
        id,
        title,
        module: mod,
        dirty: false,
        initialHtml: payload.html,
        initialCells: payload.cells,
        initialSlides: payload.slides,
      },
    ]);
    setActiveId(id);
    setActiveRibbonTab('home');
    return id;
  };

  const openOrFocusModule = (mod: EditorModule) => {
    const existing = tabs.filter((t) => t.module === mod);
    if (existing.length > 0) {
      setActiveId(existing[existing.length - 1].id);
      setActiveRibbonTab('home');
      return;
    }
    createDocTab(mod);
  };

  const forceCloseTab = (id: string) => {
    setTabs((prev) => {
      const next = prev.filter((t) => t.id !== id);
      if (activeId === id) {
        setActiveId(next.length > 0 ? next[next.length - 1].id : 'home');
      }
      return next;
    });
  };

  const closeTab = (id: string, e?: React.MouseEvent) => {
    e?.stopPropagation();
    const target = tabs.find((t) => t.id === id);
    if (target?.dirty) {
      setPendingCloseTabId(id);
      return;
    }
    forceCloseTab(id);
  };

  const requestCloseApp = () => {
    if (tabs.some((t) => t.dirty)) {
      setPendingCloseApp(true);
    } else {
      nativeWindowAction('close');
    }
  };

  const handleWordContextChange = (ctx: WordContextType) => {
    setWordContext(ctx);
    if (ctx === 'none' && activeRibbonTab.startsWith('ctx-')) {
      setActiveRibbonTab('home');
    }
  };
  const handleRibbonSelect = (tabId: string) => {
    if (tabId === 'file') {
      setActiveId('home');
      return;
    }
    setActiveRibbonTab(tabId);
  };

  const handleCommand = (cmd: string, value?: string) => {
    if (cmd === 'openNewWordTab') {
      setShowNewTemplateModal(true);
      return;
    }
    if (cmd === 'openOptionsModal') {
      setOptionsDraft(options);
      setShowOptionsModal(true);
      return;
    }
    if (cmd === 'openNewExcelTab') return void createDocTab('excel');
    if (cmd === 'openNewPptTab') return void createDocTab('powerpoint');
    if (cmd === 'closeCurrentTab' && currentTab) {
      closeTab(currentTab.id);
      return;
    }
    if (!currentTab) return;
    if (currentTab.module === 'word') wordRefs.current[currentTab.id]?.execCommand(cmd, value);
    if (currentTab.module === 'excel') excelRefs.current[currentTab.id]?.execCommand(cmd, value);
    if (currentTab.module === 'powerpoint') pptRefs.current[currentTab.id]?.execCommand(cmd, value);
  };

  const handleOpenLocalFile = async (file: File) => {
    const ext = file.name.split('.').pop()?.toLowerCase();
    if (ext === 'docx') {
      const id = createDocTab('word', file.name);
      setTimeout(() => void wordRefs.current[id]?.openDocxFile(file), 60);
    } else if (ext === 'xlsx' || ext === 'xls' || ext === 'csv') {
      const id = createDocTab('excel', file.name);
      setTimeout(() => void excelRefs.current[id]?.openXlsxFile(file), 60);
    } else if (ext === 'pptx') {
      const id = createDocTab('powerpoint', file.name);
      setTimeout(() => void pptRefs.current[id]?.openPptxFile(file), 60);
    }
  };

  const markDirty = (id: string) => {
    setTabs((prev) => prev.map((t) => (t.id === id && !t.dirty ? { ...t, dirty: true } : t)));
  };

  const markSaved = (id: string) => {
    setTabs((prev) => prev.map((t) => (t.id === id ? { ...t, dirty: false } : t)));
  };

  return (
    <div className="cusc-shell">
      <header
        className={`cusc-titlebar theme-${currentModule}`}
        onMouseDown={(e) => {
          if (!isNativeDesktop()) return;
          const el = e.target as HTMLElement;
          if (el.closest('button, input, select, a, label')) return;
          if (e.detail === 2) nativeWindowAction('maximize');
          else nativeWindowAction('drag');
        }}
      >
        <div className="cusc-qat">
          <span style={{ display: 'inline-flex', alignItems: 'center', gap: 7, marginRight: 6 }}>
            <img
              src="/cusc-logo.png"
              alt="CUSC"
              style={{
                height: 26,
                width: 'auto',
                objectFit: 'contain',
                background: '#ffffff',
                borderRadius: 4,
                padding: '1px 4px',
              }}
            />
            <span style={{ fontWeight: 700, fontSize: 13.5, letterSpacing: '0.4px' }}>CUSC OFFICE</span>
          </span>
          {currentTab && (
            <>
              <button
                className="cusc-qat-btn"
                title="Save"
                onClick={() =>
                  handleCommand(
                    currentTab.module === 'word' ? 'saveDocx' : currentTab.module === 'excel' ? 'saveXlsx' : 'savePptx'
                  )
                }
              >
                <FluentIcon name="save" size={15} />
              </button>
              <button className="cusc-qat-btn" title="Undo" onClick={() => handleCommand('undo')}>
                <FluentIcon name="undo" size={15} />
              </button>
              <button className="cusc-qat-btn" title="Redo" onClick={() => handleCommand('redo')}>
                <FluentIcon name="redo" size={15} />
              </button>
              <button
                className="cusc-qat-btn"
                title="Print (Ctrl+P)"
                onClick={() => handleCommand(currentTab.module === 'powerpoint' ? 'exportPdf' : 'openPrintDialog')}
              >
                <FluentIcon name="print" size={15} />
              </button>
              <button className="cusc-qat-btn" title="Export PDF" onClick={() => handleCommand('exportPdf')}>
                <FluentIcon name="pdf" size={15} />
              </button>
            </>
          )}
          <span className="cusc-doc-title" style={{ opacity: 0.9, fontWeight: 500 }}>
            {currentTab ? `|  ${currentTab.title}${currentTab.dirty ? ' *' : ''}` : ''}
          </span>
        </div>

        <div className="cusc-app-switcher">
          <button
            className={`cusc-switch-pill ${activeId === 'home' ? 'active' : ''}`}
            title={t('app.hub')}
            onClick={() => setActiveId('home')}
          >
            <img
              src="/cusc-logo.png"
              alt="CUSC"
              style={{ height: 15, width: 'auto', background: '#fff', borderRadius: 2, padding: '0 2px' }}
            />
            <span>Home</span>
          </button>
          <button
            className="cusc-switch-pill"
            title="Switch Language (English / Tiếng Việt)"
            onClick={() => setLang((l) => (l === 'en' ? 'vi' : 'en'))}
          >
            🌐 {lang === 'vi' ? 'VN' : 'EN'}
          </button>
          <button
            className="cusc-switch-pill"
            title={lang === 'vi' ? 'Cấu hình (Options)' : 'Options'}
            onClick={() => { setOptionsDraft(options); setShowOptionsModal(true); }}
            style={{ padding: '4px 8px', display: 'inline-flex', alignItems: 'center', justifyContent: 'center' }}
          >
            <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
              <circle cx="12" cy="12" r="3" />
              <path d="M19.4 15a1.65 1.65 0 0 0 .33 1.82l.06.06a2 2 0 1 1-2.83 2.83l-.06-.06a1.65 1.65 0 0 0-1.82-.33 1.65 1.65 0 0 0-1 1.51V21a2 2 0 1 1-4 0v-.09A1.65 1.65 0 0 0 9 19.4a1.65 1.65 0 0 0-1.82.33l-.06.06a2 2 0 1 1-2.83-2.83l.06-.06a1.65 1.65 0 0 0 .33-1.82 1.65 1.65 0 0 0-1.51-1H3a2 2 0 1 1 0-4h.09A1.65 1.65 0 0 0 4.6 9a1.65 1.65 0 0 0-.33-1.82l-.06-.06a2 2 0 1 1 2.83-2.83l.06.06a1.65 1.65 0 0 0 1.82.33H9a1.65 1.65 0 0 0 1-1.51V3a2 2 0 1 1 4 0v.09a1.65 1.65 0 0 0 1 1.51 1.65 1.65 0 0 0 1.82-.33l.06-.06a2 2 0 1 1 2.83 2.83l-.06.06a1.65 1.65 0 0 0-.33 1.82V9a1.65 1.65 0 0 0 1.51 1H21a2 2 0 1 1 0 4h-.09a1.65 1.65 0 0 0-1.51 1z" />
            </svg>
          </button>
          {isNativeDesktop() && (
            <div className="cusc-win-controls">
              <button className="cusc-win-btn" title="Minimize" onClick={() => nativeWindowAction('minimize')}>
                <svg width="11" height="11" viewBox="0 0 12 12" fill="none" stroke="currentColor" strokeWidth="1.25" strokeLinecap="round">
                  <line x1="2" y1="6" x2="10" y2="6" />
                </svg>
              </button>
              <button
                className="cusc-win-btn"
                title={isWinMaximized ? 'Restore Down' : 'Maximize'}
                onClick={() => nativeWindowAction('maximize')}
              >
                {isWinMaximized ? (
                  <svg width="11" height="11" viewBox="0 0 12 12" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" strokeLinejoin="round">
                    <path d="M4 2.2h5.3a1 1 0 0 1 1 1V8.5" />
                    <rect x="1.7" y="4" width="6.6" height="6.6" rx="1.2" />
                  </svg>
                ) : (
                  <svg width="11" height="11" viewBox="0 0 12 12" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" strokeLinejoin="round">
                    <rect x="2" y="2" width="8" height="8" rx="1.4" />
                  </svg>
                )}
              </button>
              <button className="cusc-win-btn close" title="Close" onClick={requestCloseApp}>
                <svg width="11" height="11" viewBox="0 0 12 12" fill="none" stroke="currentColor" strokeWidth="1.25" strokeLinecap="round">
                  <line x1="2.2" y1="2.2" x2="9.8" y2="9.8" />
                  <line x1="9.8" y1="2.2" x2="2.2" y2="9.8" />
                </svg>
              </button>
            </div>
          )}
        </div>
      </header>

      {/* WPS-Style Multi-Document Tab Bar */}
      <div style={{ display: 'flex', alignItems: 'flex-end', background: '#e9e9e9', borderBottom: '1px solid #d6d6d6', flexShrink: 0, position: 'relative' }}>
        <div
          ref={docTabBarRef}
          className="cusc-doctabs"
          style={{ flex: 1, borderBottom: 'none' }}
          onWheel={(e) => {
            if (e.deltaY !== 0 && docTabBarRef.current) {
              docTabBarRef.current.scrollLeft += e.deltaY;
              e.preventDefault();
            }
          }}
        >
          <div
            className={`cusc-doctab ${activeId === 'home' ? 'active' : ''}`}
            title={t('app.hub')}
            onClick={() => setActiveId('home')}
            style={{ flex: '0 0 auto', minWidth: 'auto', padding: '0 10px' }}
          >
            <span style={{ fontSize: 15, lineHeight: 1 }}>🏠</span>
          </div>
          {tabs.map((tab) => (
            <div
              key={tab.id}
              className={`cusc-doctab ${activeId === tab.id ? 'active' : ''}`}
              title={tab.title}
              onMouseDown={(e) => {
                if (e.button === 1) {
                  e.preventDefault();
                  closeTab(tab.id, e);
                }
              }}
              onClick={() => {
                setActiveId(tab.id);
                setActiveRibbonTab('home');
              }}
            >
              <span style={{ flexShrink: 0, display: 'inline-flex' }}>
                {tab.module === 'word' && <WordBadgeIcon size={14} />}
                {tab.module === 'excel' && <ExcelBadgeIcon size={14} />}
                {tab.module === 'powerpoint' && <PowerPointBadgeIcon size={14} />}
              </span>
              <span style={{ flex: 1, minWidth: 0, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
                {tab.title}
                {tab.dirty ? ' *' : ''}
              </span>
              <button className="cusc-doctab-close" style={{ flexShrink: 0 }} title="Close tab" onClick={(e) => closeTab(tab.id, e)}>
                ×
              </button>
            </div>
          ))}
          <button
            className="cusc-doctab-add"
            style={{ flexShrink: 0 }}
            title={lang === 'vi' ? 'Tạo mới tài liệu (Word / Excel / PowerPoint)' : 'New Blank Document (Word / Excel / PowerPoint)'}
            onClick={() => setShowNewTemplateModal(true)}
          >
            <FluentIcon name="plus" size={13} /> {lang === 'vi' ? 'Tạo mới' : 'New'}
          </button>
        </div>
        {tabs.length > 0 && (
          <div style={{ display: 'flex', alignItems: 'center', gap: 2, padding: '0 6px 3px', flexShrink: 0 }}>
            <button
              type="button"
              className="cusc-doctab-add"
              style={{ marginBottom: 0, padding: '0 5px' }}
              title={lang === 'vi' ? 'Cuộn tab sang trái' : 'Scroll tabs left'}
              onClick={() => docTabBarRef.current?.scrollBy({ left: -160, behavior: 'smooth' })}
            >
              ◀
            </button>
            <button
              type="button"
              className="cusc-doctab-add"
              style={{ marginBottom: 0, padding: '0 5px' }}
              title={lang === 'vi' ? 'Cuộn tab sang phải' : 'Scroll tabs right'}
              onClick={() => docTabBarRef.current?.scrollBy({ left: 160, behavior: 'smooth' })}
            >
              ▶
            </button>
            <button
              type="button"
              className="cusc-doctab-add"
              style={{ marginBottom: 0, padding: '0 6px' }}
              title={lang === 'vi' ? `Xem tất cả tab (${tabs.length})` : `All Open Tabs (${tabs.length})`}
              onClick={() => setShowTabListMenu((v) => !v)}
              onBlur={() => setTimeout(() => setShowTabListMenu(false), 180)}
            >
              ▾
            </button>
          </div>
        )}
        {showTabListMenu && (
          <div
            className="cusc-border-menu"
            style={{ right: 8, left: 'auto', top: 34, minWidth: 220, maxHeight: 300, overflowY: 'auto' }}
            onMouseDown={(e) => e.preventDefault()}
          >
            {tabs.map((tab) => (
              <button
                key={tab.id}
                type="button"
                className="cusc-border-menu-item"
                style={activeId === tab.id ? { background: '#eef4fc', fontWeight: 700 } : undefined}
                onClick={() => {
                  setActiveId(tab.id);
                  setActiveRibbonTab('home');
                  setShowTabListMenu(false);
                }}
              >
                {tab.module === 'word' && <WordBadgeIcon size={14} />}
                {tab.module === 'excel' && <ExcelBadgeIcon size={14} />}
                {tab.module === 'powerpoint' && <PowerPointBadgeIcon size={14} />}
                <span style={{ overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{tab.title}</span>
              </button>
            ))}
          </div>
        )}
      </div>

      {currentTab && (
        <Ribbon
          module={currentTab.module}
          lang={lang}
          activeTab={activeRibbonTab}
          wordContext={currentTab.module === 'word' ? wordContext : 'none'}
          selectionFormat={selectionFormat}
          formatPainterActive={formatPainterActive}
          excelUiState={excelUiState}
          onSelectTab={handleRibbonSelect}
          onCommand={handleCommand}
        />
      )}

      <main className="cusc-workspace">
        {activeId === 'home' && (
          <BackstageHome
            lang={lang}
            health={health}
            recentFiles={recentFiles}
            onCreateDoc={openOrFocusModule}
            onCreateWithTemplate={(mod, title, data) => createDocTab(mod, title, data)}
            onOpenLocalFile={handleOpenLocalFile}
            onPrintPdf={() => window.print()}
          />
        )}

        {tabs.map((tab) => (
          <div
            key={tab.id}
            style={{
              display: activeId === tab.id ? 'flex' : 'none',
              flex: 1,
              overflow: 'hidden',
              flexDirection: 'column',
            }}
          >
            {tab.module === 'word' && (
              <WordEditor
                ref={(el) => {
                  wordRefs.current[tab.id] = el;
                }}
                docTitle={tab.title}
                lang={lang}
                initialHtml={tab.initialHtml}
                defaultOptions={options}
                onStatsChange={(s) => activeId === tab.id && setStatusText(s)}
                onContextChange={(ctx) => activeId === tab.id && handleWordContextChange(ctx)}
                onSelectionFormatChange={(fmt) => activeId === tab.id && setSelectionFormat(fmt)}
                onFormatPainterChange={(active) => activeId === tab.id && setFormatPainterActive(active)}
                onDirty={() => markDirty(tab.id)}
                onSaved={() => markSaved(tab.id)}
              />
            )}
            {tab.module === 'excel' && (
              <ExcelEditor
                ref={(el) => {
                  excelRefs.current[tab.id] = el;
                }}
                docTitle={tab.title}
                lang={lang}
                initialCells={tab.initialCells}
                onStatsChange={(s) => activeId === tab.id && setStatusText(s)}
                onFormatPainterChange={(active) => activeId === tab.id && setFormatPainterActive(active)}
                onUiStateChange={(st) => activeId === tab.id && setExcelUiState(st)}
                onDirty={() => markDirty(tab.id)}
                onSaved={() => markSaved(tab.id)}
              />
            )}
            {tab.module === 'powerpoint' && (
              <PowerPointEditor
                ref={(el) => {
                  pptRefs.current[tab.id] = el;
                }}
                docTitle={tab.title}
                lang={lang}
                initialSlides={tab.initialSlides}
                onStatsChange={(s) => activeId === tab.id && setStatusText(s)}
                onFormatPainterChange={(active) => activeId === tab.id && setFormatPainterActive(active)}
              />
            )}
          </div>
        ))}
      </main>

      <footer className="cusc-statusbar">
        <span>{statusText}</span>
        <span style={{ color: '#555' }}>
          CUSC OFFICE · Tabs: {tabs.length}
        </span>
      </footer>

      {/* Universal New Blank App Picker Modal */}
      {showNewTemplateModal && (
        <div className="cusc-modal-backdrop" onClick={() => setShowNewTemplateModal(false)}>
          <div className="cusc-dialog" style={{ width: 520, height: 'auto' }} onClick={(e) => e.stopPropagation()}>
            <div className="cusc-dialog-hdr word">
              <span>{lang === 'vi' ? 'Tạo mới (New Blank)' : 'Create New Blank'}</span>
              <button className="cusc-dialog-close" onClick={() => setShowNewTemplateModal(false)}>✕</button>
            </div>
            <div className="cusc-dialog-body">
              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(3, 1fr)', gap: 12 }}>
                <button
                  type="button"
                  className="cusc-home-tpl-card"
                  style={{ alignItems: 'center', textAlign: 'center', padding: 16 }}
                  onClick={() => {
                    createDocTab('word', undefined, { html: '<p><br></p>' });
                    setShowNewTemplateModal(false);
                  }}
                >
                  <WordBadgeIcon size={36} />
                  <div style={{ fontWeight: 700, fontSize: 13.5, color: '#185abd' }}>CUSC-Word</div>
                  <div style={{ fontSize: 11.5, color: '#64748b' }}>Blank .docx</div>
                </button>
                <button
                  type="button"
                  className="cusc-home-tpl-card"
                  style={{ alignItems: 'center', textAlign: 'center', padding: 16 }}
                  onClick={() => {
                    createDocTab('excel', undefined, { cells: {} });
                    setShowNewTemplateModal(false);
                  }}
                >
                  <ExcelBadgeIcon size={36} />
                  <div style={{ fontWeight: 700, fontSize: 13.5, color: '#107c41' }}>CUSC-Excel</div>
                  <div style={{ fontSize: 11.5, color: '#64748b' }}>Blank .xlsx</div>
                </button>
                <button
                  type="button"
                  className="cusc-home-tpl-card"
                  style={{ alignItems: 'center', textAlign: 'center', padding: 16 }}
                  onClick={() => {
                    createDocTab('powerpoint', undefined, {
                      slides: [{ id: '1', title: 'Tiêu đề bài trình chiếu', subtitle: 'Nhấp để nhập tiêu đề phụ', body: '', notes: '', theme: 'light', layout: 'title' }],
                    });
                    setShowNewTemplateModal(false);
                  }}
                >
                  <PowerPointBadgeIcon size={36} />
                  <div style={{ fontWeight: 700, fontSize: 13.5, color: '#c43e1c' }}>CUSC-PPT</div>
                  <div style={{ fontSize: 11.5, color: '#64748b' }}>Blank .pptx</div>
                </button>
              </div>
            </div>
            <div className="cusc-dialog-ftr">
              <button className="cusc-btn" onClick={() => setShowNewTemplateModal(false)}>
                {lang === 'vi' ? 'Hủy (Cancel)' : 'Cancel'}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Unsaved Changes Warning Modal */}
      {(pendingCloseTabId || pendingCloseApp) && (
        <div className="cusc-modal-backdrop">
          <div className="cusc-modal" style={{ width: 410 }}>
            <h3 style={{ margin: '0 0 8px' }}>{lang === 'vi' ? 'Cảnh báo chưa lưu tài liệu' : 'Unsaved Changes'}</h3>
            <p style={{ fontSize: 13, color: '#444', margin: '0 0 16px' }}>
              {lang === 'vi'
                ? 'Tài liệu hiện tại có thay đổi chưa được lưu. Bạn có muốn lưu trước khi đóng không?'
                : 'You have unsaved changes. Do you want to save before closing?'}
            </p>
            <div style={{ display: 'flex', justifyContent: 'flex-end', gap: 8 }}>
              <button
                className="cusc-btn primary"
                onClick={() => {
                  const targetId = pendingCloseTabId || currentTab?.id;
                  if (targetId) wordRefs.current[targetId]?.execCommand('saveDocx');
                  if (pendingCloseApp) {
                    setPendingCloseApp(false);
                    nativeWindowAction('close');
                  } else if (pendingCloseTabId) {
                    forceCloseTab(pendingCloseTabId);
                    setPendingCloseTabId(null);
                  }
                }}
              >
                {lang === 'vi' ? 'Lưu & Đóng' : 'Save & Close'}
              </button>
              <button
                className="cusc-btn"
                onClick={() => {
                  if (pendingCloseApp) {
                    setPendingCloseApp(false);
                    nativeWindowAction('close');
                  } else if (pendingCloseTabId) {
                    forceCloseTab(pendingCloseTabId);
                    setPendingCloseTabId(null);
                  }
                }}
              >
                {lang === 'vi' ? 'Không lưu' : "Don't Save"}
              </button>
              <button
                className="cusc-btn"
                onClick={() => {
                  setPendingCloseTabId(null);
                  setPendingCloseApp(false);
                }}
              >
                {lang === 'vi' ? 'Hủy' : 'Cancel'}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* CUSC OFFICE Options / Configuration Modal */}
      {showOptionsModal && (
        <div className="cusc-modal-backdrop" onClick={() => setShowOptionsModal(false)}>
          <div className="cusc-modal" style={{ width: 440 }} onClick={(e) => e.stopPropagation()}>
            <h3 style={{ margin: '0 0 12px' }}>{lang === 'vi' ? 'Cấu hình mặc định (CUSC OFFICE Options)' : 'CUSC OFFICE Options'}</h3>
            <div style={{ display: 'flex', flexDirection: 'column', gap: 10, fontSize: 13 }}>
              <label style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                <span>{lang === 'vi' ? 'Ngôn ngữ giao diện:' : 'Interface Language:'}</span>
                <select className="cusc-select" value={optionsDraft.lang} onChange={(e) => setOptionsDraft((o) => ({ ...o, lang: e.target.value as Lang }))}>
                  <option value="en">English (EN)</option>
                  <option value="vi">Tiếng Việt (VI)</option>
                </select>
              </label>
              <label style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                <span>{lang === 'vi' ? 'Phông chữ mặc định:' : 'Default Font:'}</span>
                <select className="cusc-select" value={optionsDraft.defaultFont} onChange={(e) => setOptionsDraft((o) => ({ ...o, defaultFont: e.target.value }))}>
                  <option value="Calibri">Calibri</option>
                  <option value="Segoe UI">Segoe UI</option>
                  <option value="Times New Roman">Times New Roman</option>
                  <option value="Arial">Arial</option>
                  <option value="Georgia">Georgia</option>
                </select>
              </label>
              <label style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                <span>{lang === 'vi' ? 'Khổ giấy mặc định:' : 'Default Paper Size:'}</span>
                <select className="cusc-select" value={optionsDraft.defaultPaperSize} onChange={(e) => setOptionsDraft((o) => ({ ...o, defaultPaperSize: e.target.value as PaperSizeKey }))}>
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
                <span>{lang === 'vi' ? 'Hướng giấy mặc định:' : 'Default Orientation:'}</span>
                <select className="cusc-select" value={optionsDraft.defaultOrientation} onChange={(e) => setOptionsDraft((o) => ({ ...o, defaultOrientation: e.target.value as 'portrait' | 'landscape' }))}>
                  <option value="portrait">{lang === 'vi' ? 'Khổ Dọc (Portrait)' : 'Portrait'}</option>
                  <option value="landscape">{lang === 'vi' ? 'Khổ Ngang (Landscape)' : 'Landscape'}</option>
                </select>
              </label>
              <label style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                <span>{lang === 'vi' ? 'Lề mặc định:' : 'Default Margins:'}</span>
                <select className="cusc-select" value={optionsDraft.defaultMargins} onChange={(e) => setOptionsDraft((o) => ({ ...o, defaultMargins: e.target.value as OfficeOptions['defaultMargins'] }))}>
                  <option value="normal">Normal</option>
                  <option value="narrow">Narrow</option>
                  <option value="moderate">Moderate</option>
                  <option value="wide">Wide</option>
                </select>
              </label>
              <label style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
                <input
                  type="checkbox"
                  checked={optionsDraft.defaultSpellCheck}
                  onChange={(e) => setOptionsDraft((o) => ({ ...o, defaultSpellCheck: e.target.checked }))}
                />
                <span>{lang === 'vi' ? 'Bật kiểm tra chính tả mặc định' : 'Enable Spell Check by default'}</span>
              </label>
            </div>
            <div style={{ marginTop: 16, display: 'flex', justifyContent: 'space-between' }}>
              <button
                className="cusc-btn"
                onClick={() => setOptionsDraft(DEFAULT_OPTIONS)}
              >
                {lang === 'vi' ? 'Khôi phục mặc định' : 'Reset Defaults'}
              </button>
              <div style={{ display: 'flex', gap: 8 }}>
                <button className="cusc-btn" onClick={() => setShowOptionsModal(false)}>
                  {lang === 'vi' ? 'Hủy' : 'Cancel'}
                </button>
                <button
                  className="cusc-btn primary"
                  onClick={() => {
                    setOptions(optionsDraft);
                    setLang(optionsDraft.lang);
                    try {
                      localStorage.setItem('cusc_office_options_v1', JSON.stringify(optionsDraft));
                    } catch {
                      // ignore
                    }
                    setShowOptionsModal(false);
                  }}
                >
                  {lang === 'vi' ? 'Lưu cấu hình' : 'Save Options'}
                </button>
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
