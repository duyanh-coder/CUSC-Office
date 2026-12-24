import React, { useEffect, useRef, useState } from 'react';
import { AppModule, DocumentTab, EditorModule, HealthStats, Lang, LocalFileInfo, SelectionFormatState, WordContextType } from './types';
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

export const App: React.FC = () => {
  const [lang, setLang] = useState<Lang>('en');
  const t = createTranslator(lang);
  const [tabs, setTabs] = useState<DocumentTab[]>([
    { id: 'doc-1', title: 'Document1.docx', module: 'word', dirty: false },
  ]);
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
  const [statusText, setStatusText] = useState('CUSC Office Ready | Ultra-lightweight Mode');
  const [searchQuery, setSearchQuery] = useState('');
  const [isWinMaximized, setIsWinMaximized] = useState(false);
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

  const createDocTab = (mod: EditorModule, customTitle?: string) => {
    const id = `tab-${Date.now()}`;
    const ext = mod === 'word' ? 'docx' : mod === 'excel' ? 'xlsx' : 'pptx';
    const prefix = mod === 'word' ? 'Document' : mod === 'excel' ? 'Book' : 'Presentation';
    const count = tabs.filter((t) => t.module === mod).length + 1;
    const title = customTitle || `${prefix}${count}.${ext}`;
    setTabs((prev) => [...prev, { id, title, module: mod, dirty: false }]);
    setActiveId(id);
    setActiveRibbonTab('home');
    return id;
  };

  const closeTab = (id: string, e: React.MouseEvent) => {
    e.stopPropagation();
    setTabs((prev) => {
      const next = prev.filter((t) => t.id !== id);
      if (activeId === id) {
        setActiveId(next.length > 0 ? next[next.length - 1].id : 'home');
      }
      return next;
    });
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
    if (cmd === 'openNewWordTab') return void createDocTab('word');
    if (cmd === 'openNewExcelTab') return void createDocTab('excel');
    if (cmd === 'openNewPptTab') return void createDocTab('powerpoint');
    if (cmd === 'closeCurrentTab' && currentTab) {
      setTabs((prev) => {
        const next = prev.filter((t) => t.id !== currentTab.id);
        setActiveId(next.length > 0 ? next[next.length - 1].id : 'home');
        return next;
      });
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

  const handleQuickSearch = (e: React.KeyboardEvent<HTMLInputElement>) => {
    if (e.key !== 'Enter') return;
    const q = searchQuery.trim().toLowerCase();
    if (!q) return;
    if (q.includes('pdf')) handleCommand('exportPdf');
    else if (q.includes('find') || q.includes('tìm')) handleCommand('toggleFindReplace');
    else if (q.includes('word count') || q.includes('đếm')) handleCommand('showWordCount');
    else if (q.includes('save') || q.includes('lưu')) {
      if (currentTab) {
        handleCommand(currentTab.module === 'word' ? 'saveDocx' : currentTab.module === 'excel' ? 'saveXlsx' : 'savePptx');
      }
    } else if (q.includes('word')) createDocTab('word');
    else if (q.includes('excel')) createDocTab('excel');
    else if (q.includes('slide') || q.includes('ppt')) createDocTab('powerpoint');
    setSearchQuery('');
  };

  const markDirty = (id: string) => {
    setTabs((prev) => prev.map((t) => (t.id === id && !t.dirty ? { ...t, dirty: true } : t)));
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
                onClick={() => handleCommand(currentTab.module === 'word' ? 'openPrintDialog' : 'exportPdf')}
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

        <div className="cusc-search-box">
          <FluentIcon name="search" size={14} />
          <input
            value={searchQuery}
            onChange={(e) => setSearchQuery(e.target.value)}
            onKeyDown={handleQuickSearch}
            placeholder={t('app.searchPlaceholder')}
          />
        </div>

        <div className="cusc-app-switcher">
          <button
            className="cusc-switch-pill"
            title="Switch Language (English / Tiếng Việt)"
            onClick={() => setLang((l) => (l === 'en' ? 'vi' : 'en'))}
          >
            🌐 {lang.toUpperCase()}
          </button>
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
          <button className="cusc-switch-pill" onClick={() => createDocTab('word')}>
            <WordBadgeIcon size={15} /> + Word
          </button>
          <button className="cusc-switch-pill" onClick={() => createDocTab('excel')}>
            <ExcelBadgeIcon size={15} /> + Excel
          </button>
          <button className="cusc-switch-pill" onClick={() => createDocTab('powerpoint')}>
            <PowerPointBadgeIcon size={15} /> + PPT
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
              <button className="cusc-win-btn close" title="Close" onClick={() => nativeWindowAction('close')}>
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
      <div className="cusc-doctabs">
        <div
          className={`cusc-doctab ${activeId === 'home' ? 'active' : ''}`}
          title={t('app.hub')}
          onClick={() => setActiveId('home')}
          style={{ padding: '0 10px' }}
        >
          <span style={{ fontSize: 15, lineHeight: 1 }}>🏠</span>
        </div>
        {tabs.map((tab) => (
          <div
            key={tab.id}
            className={`cusc-doctab ${activeId === tab.id ? 'active' : ''}`}
            onClick={() => {
              setActiveId(tab.id);
              setActiveRibbonTab('home');
            }}
          >
            {tab.module === 'word' && <WordBadgeIcon size={14} />}
            {tab.module === 'excel' && <ExcelBadgeIcon size={14} />}
            {tab.module === 'powerpoint' && <PowerPointBadgeIcon size={14} />}
            <span style={{ overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
              {tab.title}
              {tab.dirty ? ' *' : ''}
            </span>
            <button className="cusc-doctab-close" title="Close tab" onClick={(e) => closeTab(tab.id, e)}>
              ×
            </button>
          </div>
        ))}
        <button className="cusc-doctab-add" title={t('app.newDoc')} onClick={() => createDocTab('word')}>
          <FluentIcon name="plus" size={13} /> {t('app.newDoc')}
        </button>
      </div>

      {currentTab && (
        <Ribbon
          module={currentTab.module}
          lang={lang}
          activeTab={activeRibbonTab}
          wordContext={currentTab.module === 'word' ? wordContext : 'none'}
          selectionFormat={selectionFormat}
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
            onCreateDoc={(mod) => createDocTab(mod)}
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
                onStatsChange={(s) => activeId === tab.id && setStatusText(s)}
                onContextChange={(ctx) => activeId === tab.id && handleWordContextChange(ctx)}
                onSelectionFormatChange={(fmt) => activeId === tab.id && setSelectionFormat(fmt)}
                onDirty={() => markDirty(tab.id)}
              />
            )}
            {tab.module === 'excel' && (
              <ExcelEditor
                ref={(el) => {
                  excelRefs.current[tab.id] = el;
                }}
                docTitle={tab.title}
                onStatsChange={(s) => activeId === tab.id && setStatusText(s)}
              />
            )}
            {tab.module === 'powerpoint' && (
              <PowerPointEditor
                ref={(el) => {
                  pptRefs.current[tab.id] = el;
                }}
                docTitle={tab.title}
                onStatsChange={(s) => activeId === tab.id && setStatusText(s)}
              />
            )}
          </div>
        ))}
      </main>

      <footer className="cusc-statusbar">
        <span>{statusText}</span>
        <span className="cusc-perf-pill">
          ● Low-RAM Mode {health.bridgeOnline ? `(${health.rssMB} MB Bridge)` : '(Standalone)'} · Tabs: {tabs.length}
        </span>
      </footer>
    </div>
  );
};
