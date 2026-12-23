import React, { useEffect, useRef, useState } from 'react';
import { AppModule, HealthStats } from './types';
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
  const [module, setModule] = useState<AppModule>('home');
  const [activeTab, setActiveTab] = useState('home');
  const [docTitle, setDocTitle] = useState('Document1');
  const [statusText, setStatusText] = useState('CUSC-OFFICE Ready | Ultra-lightweight Mode');
  const [searchQuery, setSearchQuery] = useState('');
  const [health, setHealth] = useState<HealthStats>({
    rssMB: 0,
    heapMB: 0,
    mode: 'Direct Local (Zero-Daemon)',
    bridgeOnline: false,
  });

  const wordRef = useRef<WordEditorHandle>(null);
  const excelRef = useRef<ExcelEditorHandle>(null);
  const pptRef = useRef<PowerPointEditorHandle>(null);

  useEffect(() => {
    fetch('/api/health')
      .then((r) => (r.ok ? r.json() : null))
      .then((data) => {
        if (data?.memoryMB) {
          setHealth({
            rssMB: data.memoryMB.rss,
            heapMB: data.memoryMB.heapUsed,
            mode: 'Direct Local + cusc-bridge',
            bridgeOnline: true,
          });
        }
      })
      .catch(() => {
        // Running standalone Vite/WebView2 without bridge is fine
      });
  }, []);

  const switchModule = (mod: AppModule) => {
    setModule(mod);
    setActiveTab('home');
    if (mod === 'word') setDocTitle('Document1.docx');
    if (mod === 'excel') setDocTitle('Book1.xlsx');
    if (mod === 'powerpoint') setDocTitle('Presentation1.pptx');
  };

  const handleRibbonSelect = (tabId: string) => {
    if (tabId === 'file') {
      setModule('home');
      return;
    }
    setActiveTab(tabId);
  };

  const handleCommand = (cmd: string, value?: string) => {
    if (module === 'word') wordRef.current?.execCommand(cmd, value);
    if (module === 'excel') excelRef.current?.execCommand(cmd, value);
    if (module === 'powerpoint') pptRef.current?.execCommand(cmd, value);
  };

  const handleOpenLocalFile = async (file: File) => {
    const ext = file.name.split('.').pop()?.toLowerCase();
    setDocTitle(file.name);
    if (ext === 'docx') {
      setModule('word');
      setActiveTab('home');
      setTimeout(() => void wordRef.current?.openDocxFile(file), 50);
    } else if (ext === 'xlsx' || ext === 'xls' || ext === 'csv') {
      setModule('excel');
      setActiveTab('home');
      setTimeout(() => void excelRef.current?.openXlsxFile(file), 50);
    } else if (ext === 'pptx') {
      setModule('powerpoint');
      setActiveTab('home');
      setTimeout(() => void pptRef.current?.openPptxFile(file), 50);
    }
  };

  const handleQuickSearch = (e: React.KeyboardEvent<HTMLInputElement>) => {
    if (e.key !== 'Enter') return;
    const q = searchQuery.trim().toLowerCase();
    if (!q) return;
    if (q.includes('pdf')) handleCommand('exportPdf');
    else if (q.includes('save') || q.includes('lưu')) {
      handleCommand(module === 'word' ? 'saveDocx' : module === 'excel' ? 'saveXlsx' : 'savePptx');
    } else if (q.includes('slide')) switchModule('powerpoint');
    else if (q.includes('excel') || q.includes('sheet')) switchModule('excel');
    else if (q.includes('word') || q.includes('doc')) switchModule('word');
    setSearchQuery('');
  };

  return (
    <div className="cusc-shell">
      <header className={`cusc-titlebar theme-${module}`}>
        <div className="cusc-qat">
          {module !== 'home' && (
            <>
              <button
                className="cusc-qat-btn"
                title="Save"
                onClick={() =>
                  handleCommand(module === 'word' ? 'saveDocx' : module === 'excel' ? 'saveXlsx' : 'savePptx')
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
              <button className="cusc-qat-btn" title="Export PDF" onClick={() => handleCommand('exportPdf')}>
                <FluentIcon name="pdf" size={15} />
              </button>
            </>
          )}
          <span className="cusc-doc-title">
            {module === 'home' ? 'CUSC-OFFICE 2024' : `${docTitle} — CUSC-OFFICE`}
          </span>
        </div>

        <div className="cusc-search-box">
          <FluentIcon name="search" size={14} />
          <input
            value={searchQuery}
            onChange={(e) => setSearchQuery(e.target.value)}
            onKeyDown={handleQuickSearch}
            placeholder="Search (Alt+Q): Save, PDF, Word, Excel..."
          />
        </div>

        <div className="cusc-app-switcher">
          <button className={`cusc-switch-pill ${module === 'home' ? 'active' : ''}`} onClick={() => switchModule('home')}>
            Home
          </button>
          <button className={`cusc-switch-pill ${module === 'word' ? 'active' : ''}`} onClick={() => switchModule('word')}>
            <WordBadgeIcon size={15} /> Word
          </button>
          <button className={`cusc-switch-pill ${module === 'excel' ? 'active' : ''}`} onClick={() => switchModule('excel')}>
            <ExcelBadgeIcon size={15} /> Excel
          </button>
          <button
            className={`cusc-switch-pill ${module === 'powerpoint' ? 'active' : ''}`}
            onClick={() => switchModule('powerpoint')}
          >
            <PowerPointBadgeIcon size={15} /> PowerPoint
          </button>
        </div>
      </header>

      {module !== 'home' && (
        <Ribbon module={module} activeTab={activeTab} onSelectTab={handleRibbonSelect} onCommand={handleCommand} />
      )}

      <main className="cusc-workspace">
        {module === 'home' && (
          <BackstageHome health={health} onSelectModule={switchModule} onOpenLocalFile={handleOpenLocalFile} />
        )}
        {module === 'word' && <WordEditor ref={wordRef} docTitle={docTitle} onStatsChange={setStatusText} />}
        {module === 'excel' && <ExcelEditor ref={excelRef} docTitle={docTitle} onStatsChange={setStatusText} />}
        {module === 'powerpoint' && <PowerPointEditor ref={pptRef} docTitle={docTitle} onStatsChange={setStatusText} />}
      </main>

      <footer className="cusc-statusbar">
        <span>{statusText}</span>
        <span className="cusc-perf-pill">
          ● Low-RAM Mode {health.bridgeOnline ? `(${health.rssMB} MB Bridge)` : '(Standalone)'}
        </span>
      </footer>
    </div>
  );
};
