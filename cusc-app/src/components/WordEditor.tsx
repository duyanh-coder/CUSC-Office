import React, { useEffect, useImperativeHandle, useRef, useState } from 'react';
import mammoth from 'mammoth';
import { Document, HeadingLevel, Packer, Paragraph, TextRun } from 'docx';
import { WordPageSettings } from '../types';

export interface WordEditorHandle {
  execCommand: (cmd: string, value?: string) => void;
  openDocxFile: (file: File) => Promise<void>;
}

interface WordEditorProps {
  docTitle: string;
  onStatsChange: (stats: string) => void;
  onDirty?: () => void;
}

interface HeadingNode {
  id: string;
  text: string;
  level: string;
}

const MARGIN_PX: Record<WordPageSettings['margins'], string> = {
  normal: '72px 76px',
  narrow: '36px 36px',
  moderate: '56px 56px',
  wide: '72px 120px',
};

const SYMBOLS = ['©', '®', '™', '₫', '€', '£', '±', '×', '÷', '≤', '≥', '≠', '→', '★', '✓'];

export const WordEditor = React.forwardRef<WordEditorHandle, WordEditorProps>(({ docTitle, onStatsChange, onDirty }, ref) => {
  const editorRef = useRef<HTMLDivElement>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const imageInputRef = useRef<HTMLInputElement>(null);

  const [settings, setSettings] = useState<WordPageSettings>({
    margins: 'normal',
    orientation: 'portrait',
    pageSize: 'A4',
    pageColor: '#ffffff',
    columns: 1,
    showRuler: true,
    showNavPane: false,
    showHeaderFooter: false,
    readMode: false,
    zoom: 100,
  });

  const [lineSpacing, setLineSpacing] = useState(1.5);
  const [headings, setHeadings] = useState<HeadingNode[]>([]);
  const [showFindReplace, setShowFindReplace] = useState(false);
  const [findText, setFindText] = useState('');
  const [replaceText, setReplaceText] = useState('');
  const [showSymbolBar, setShowSymbolBar] = useState(false);
  const [showWordCountModal, setShowWordCountModal] = useState(false);
  const [copiedStyle, setCopiedStyle] = useState<{ fontName: string; bold: boolean; italic: boolean } | null>(null);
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
    const pages = Math.max(1, Math.ceil(el.scrollHeight / 1050));

    setWordStats({ pages, words, chars, charsNoSpace, paragraphs });
    onStatsChange(
      `Page ${pages} | Words: ${words} | ${settings.orientation === 'portrait' ? 'A4 Portrait' : 'A4 Landscape'} | Zoom: ${settings.zoom}%`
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
  }, [settings.zoom, settings.orientation]);

  const exportDocx = async () => {
    const el = editorRef.current;
    if (!el) return;
    const blocks = Array.from(el.children);
    const children = (blocks.length > 0 ? blocks : [el]).map((node) => {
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
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${docTitle.replace(/\.docx$/i, '')}.docx`;
    a.click();
    URL.revokeObjectURL(url);
  };

  const openDocxFile = async (file: File) => {
    const arrayBuffer = await file.arrayBuffer();
    const result = await mammoth.convertToHtml({ arrayBuffer });
    if (editorRef.current) {
      editorRef.current.innerHTML = result.value || '<p></p>';
      refreshHeadingsAndStats();
    }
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
    execCommand: (cmd: string, value?: string) => {
      const el = editorRef.current;
      if (!el) return;

      switch (cmd) {
        case 'saveDocx':
          void exportDocx();
          return;
        case 'exportPdf':
          window.print();
          return;
        case 'openFile':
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
        case 'toggleReadMode':
          setSettings((s) => ({ ...s, readMode: !s.readMode }));
          return;
        case 'setPrintLayout':
          setSettings((s) => ({ ...s, readMode: false }));
          return;
        case 'zoom':
          if (value) setSettings((s) => ({ ...s, zoom: Number(value) }));
          return;
        case 'setMargins':
          if (value) setSettings((s) => ({ ...s, margins: value as WordPageSettings['margins'] }));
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
              bold: document.queryCommandState('bold'),
              italic: document.queryCommandState('italic'),
            });
          } else {
            el.focus();
            document.execCommand('fontName', false, copiedStyle.fontName);
            if (copiedStyle.bold !== document.queryCommandState('bold')) document.execCommand('bold');
            if (copiedStyle.italic !== document.queryCommandState('italic')) document.execCommand('italic');
            setCopiedStyle(null);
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
              <h1 style="font-size:32px;color:#185abd;margin:0;">TIÊU ĐỀ BÁO CÁO</h1>
              <p style="font-size:16px;color:#555;">Phụ đề tài liệu — CUSC-OFFICE 2024</p>
              <p style="font-size:13px;color:#777;">Ngày lập: ${new Date().toLocaleDateString('vi-VN')}</p>
            </div>`
          );
          refreshHeadingsAndStats();
          return;
        case 'insertPageBreak':
          el.focus();
          document.execCommand('insertHTML', false, '<hr style="border:none;border-top:2px dashed #185abd;margin:24px 0;page-break-after:always;" /><p></p>');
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
        case 'noop':
          return;
        default:
          el.focus();
          document.execCommand(cmd, false, value);
          refreshHeadingsAndStats();
          onDirty?.();
      }
    },
  }));

  const pageWidth = settings.orientation === 'portrait' ? 794 : 1123;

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

      {settings.showNavPane && !settings.readMode && (
        <aside className="cusc-word-nav">
          <h4>Navigation (Headings)</h4>
          {headings.length === 0 ? (
            <div style={{ fontSize: 12, color: '#777' }}>Chưa có Heading 1/2/3 nào trong tài liệu.</div>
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
            <strong>Find & Replace:</strong>
            <input placeholder="Tìm nội dung..." value={findText} onChange={(e) => setFindText(e.target.value)} />
            <input placeholder="Thay thế bằng..." value={replaceText} onChange={(e) => setReplaceText(e.target.value)} />
            <button className="cusc-btn primary" onClick={handleReplaceAll}>
              Replace All
            </button>
            <button className="cusc-btn" onClick={() => setShowFindReplace(false)}>
              Đóng
            </button>
          </div>
        )}

        {showSymbolBar && (
          <div className="cusc-word-subbar">
            <strong>Chèn ký tự đặc biệt:</strong>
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
              Đóng
            </button>
          </div>
        )}

        {settings.showRuler && !settings.readMode && (
          <div className="cusc-word-ruler">
            <span>| 1 · 2 · 3 · 4 · 5 · 6 · 7 · 8 · 9 · 10 · 11 · 12 · 13 · 14 · 15 · 16 · 17 · 18 cm |</span>
          </div>
        )}

        <div className="cusc-word-scroll" style={{ background: settings.readMode ? '#2b2b2b' : undefined }}>
          <div
            className="cusc-word-page-wrap"
            style={{
              width: pageWidth,
              backgroundColor: settings.pageColor,
              transform: `scale(${settings.zoom / 100})`,
            }}
          >
            {settings.showHeaderFooter && (
              <div className="cusc-word-hf" contentEditable suppressContentEditableWarning>
                {docTitle} — CUSC-OFFICE 2024
              </div>
            )}
            <div
              ref={editorRef}
              className="cusc-word-page"
              contentEditable={!settings.readMode}
              suppressContentEditableWarning
              onInput={() => {
                refreshHeadingsAndStats();
                onDirty?.();
              }}
              style={{
                padding: MARGIN_PX[settings.margins],
                lineHeight: lineSpacing,
                columnCount: settings.columns,
                columnGap: '28px',
              }}
            >
              <h1>CUSC-OFFICE — CUSC-Word 2024</h1>
              <p>
                Chào mừng bạn đến với <strong>CUSC-Word</strong> (Giai đoạn 1 của hệ sinh thái{' '}
                <strong>CUSC Office</strong>). Giao diện Ribbon, icon và quy trình thao tác được thiết kế theo chuẩn{' '}
                <strong>Microsoft Word 2024</strong>.
              </p>
              <h2>1. Tính năng nổi bật</h2>
              <p>
                Hỗ trợ đầy đủ định dạng Font, Paragraph, Quick Styles, Find &amp; Replace, chèn bảng biểu, hình ảnh,
                Header/Footer, Mục lục tự động (Table of Contents), thước đo (Ruler), Navigation Pane, đọc văn bản
                (Read Aloud), mở/lưu trực tiếp <code>.docx</code> và xuất PDF.
              </p>
            </div>
            {settings.showHeaderFooter && (
              <div className="cusc-word-hf footer" contentEditable suppressContentEditableWarning>
                <span>CUSC Software</span>
                <span>Trang {wordStats.pages}</span>
              </div>
            )}
          </div>
        </div>
      </div>

      {showWordCountModal && (
        <div className="cusc-modal-backdrop" onClick={() => setShowWordCountModal(false)}>
          <div className="cusc-modal" onClick={(e) => e.stopPropagation()}>
            <h3 style={{ margin: '0 0 12px' }}>Word Count (Thống kê tài liệu)</h3>
            <div style={{ display: 'grid', gridTemplateColumns: '1fr auto', gap: '8px 16px', fontSize: 13 }}>
              <span>Pages (Số trang):</span>
              <strong>{wordStats.pages}</strong>
              <span>Words (Số từ):</span>
              <strong>{wordStats.words}</strong>
              <span>Characters (không khoảng trắng):</span>
              <strong>{wordStats.charsNoSpace}</strong>
              <span>Characters (có khoảng trắng):</span>
              <strong>{wordStats.chars}</strong>
              <span>Paragraphs (Số đoạn):</span>
              <strong>{wordStats.paragraphs}</strong>
            </div>
            <div style={{ marginTop: 16, textAlign: 'right' }}>
              <button className="cusc-btn primary" onClick={() => setShowWordCountModal(false)}>
                Close
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
});
