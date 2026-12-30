import React, { useEffect, useImperativeHandle, useRef, useState } from 'react';
import JSZip from 'jszip';
import { SlideItem } from '../types';

export interface PowerPointEditorHandle {
  execCommand: (cmd: string, value?: string) => void;
  openPptxFile: (file: File) => Promise<void>;
}

interface PowerPointEditorProps {
  docTitle: string;
  initialSlides?: SlideItem[];
  onStatsChange: (stats: string) => void;
  onFormatPainterChange?: (active: boolean) => void;
}

function escapeXml(str: string) {
  return str.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

export const PowerPointEditor = React.forwardRef<PowerPointEditorHandle, PowerPointEditorProps>(
  ({ docTitle, initialSlides, onStatsChange, onFormatPainterChange }, ref) => {
    const fileInputRef = useRef<HTMLInputElement>(null);
    const [slides, setSlides] = useState<SlideItem[]>(() => initialSlides ?? [
      {
        id: '1',
        title: 'CUSC OFFICE',
        subtitle: 'Trình chiếu chuyên nghiệp',
        body: '• Thiết kế slide 16:9\n• Tương thích .pptx & xuất PDF',
        notes: '',
        theme: 'blue',
        layout: 'title',
      },
      {
        id: '2',
        title: 'Nội dung trình bày',
        subtitle: 'Nhấp để chỉnh sửa tiêu đề phụ',
        body: '• Nhập nội dung tại đây',
        notes: '',
        theme: 'light',
        layout: 'title-content',
      },
    ]);
    const [activeIdx, setActiveIdx] = useState(0);
    const [isPresenting, setIsPresenting] = useState(false);
    const [copiedSlideFmt, setCopiedSlideFmt] = useState<{ theme: SlideItem['theme']; layout: SlideItem['layout'] } | null>(null);

    const current = slides[activeIdx] || slides[0];

    useEffect(() => {
      onStatsChange(`Slide ${activeIdx + 1} of ${slides.length} | Theme: ${current.theme} | 16:9 Widescreen`);
    }, [activeIdx, slides.length, current.theme]);

    const updateCurrent = (patch: Partial<SlideItem>) => {
      setSlides((prev) => prev.map((s, idx) => (idx === activeIdx ? { ...s, ...patch } : s)));
    };

    const exportPptx = async () => {
      const zip = new JSZip();
      zip.file(
        '[Content_Types].xml',
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  ${slides.map((_, i) => `<Override PartName="/ppt/slides/slide${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`).join('\n  ')}
</Types>`
      );
      zip.folder('_rels')?.file(
        '.rels',
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>`
      );
      zip.folder('ppt')?.file(
        'presentation.xml',
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <p:sldIdLst>
    ${slides.map((_, i) => `<p:sldId id="${256 + i}" r:id="rId${i + 1}"/>`).join('\n    ')}
  </p:sldIdLst>
  <p:sldSz cx="12192000" cy="6858000"/>
</p:presentation>`
      );
      zip.folder('ppt/_rels')?.file(
        'presentation.xml.rels',
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${slides.map((_, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${i + 1}.xml"/>`).join('\n  ')}
</Relationships>`
      );
      slides.forEach((s, i) => {
        zip.folder('ppt/slides')?.file(
          `slide${i + 1}.xml`,
          `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <p:cSld><p:spTree>
    <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
    <p:grpSpPr/>
    <p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
      <p:txBody><a:bodyPr/><a:p><a:r><a:t>${escapeXml(s.title)}</a:t></a:r></a:p></p:txBody>
    </p:sp>
    <p:sp><p:nvSpPr><p:cNvPr id="3" name="Content"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
      <p:txBody><a:bodyPr/><a:p><a:r><a:t>${escapeXml(s.subtitle + '\n' + s.body)}</a:t></a:r></a:p></p:txBody>
    </p:sp>
  </p:spTree></p:cSld>
</p:sld>`
        );
      });
      const blob = await zip.generateAsync({ type: 'blob' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `${docTitle.replace(/\.pptx$/i, '')}.pptx`;
      a.click();
      URL.revokeObjectURL(url);
    };

    const openPptxFile = async (file: File) => {
      const zip = await JSZip.loadAsync(await file.arrayBuffer());
      const slideNames = Object.keys(zip.files)
        .filter((k) => /^ppt\/slides\/slide\d+\.xml$/.test(k))
        .sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));
      const parsed: SlideItem[] = [];
      for (const name of slideNames) {
        const xml = await zip.files[name].async('string');
        const matches = Array.from(xml.matchAll(/<a:t>([\s\S]*?)<\/a:t>/g)).map((m) => m[1]);
        parsed.push({
          id: String(parsed.length + 1),
          title: matches[0] || `Slide ${parsed.length + 1}`,
          subtitle: matches[1] || '',
          body: matches.slice(2).join('\n'),
          notes: '',
          theme: 'light',
          layout: 'title-content',
        });
      }
      if (parsed.length > 0) {
        setSlides(parsed);
        setActiveIdx(0);
      }
    };

    useImperativeHandle(ref, () => ({
      openPptxFile,
      execCommand: (cmd: string, value?: string) => {
        if (cmd === 'savePptx') return void exportPptx();
        if (cmd === 'exportPdf') return window.print();
        if (cmd === 'openFile') return fileInputRef.current?.click();
        if (cmd === 'startShow') return setIsPresenting(true);
        if (cmd === 'setTheme' && value) return updateCurrent({ theme: value as SlideItem['theme'] });
        if (cmd === 'formatPainter') {
          if (!copiedSlideFmt) {
            setCopiedSlideFmt({ theme: current.theme, layout: current.layout });
            onFormatPainterChange?.(true);
          } else {
            updateCurrent({ theme: copiedSlideFmt.theme, layout: copiedSlideFmt.layout });
            setCopiedSlideFmt(null);
            onFormatPainterChange?.(false);
          }
          return;
        }
        if (cmd === 'addSlide') {
          const next: SlideItem = {
            id: String(Date.now()),
            title: `Slide ${slides.length + 1}`,
            subtitle: 'Nhấn để nhập tiêu đề phụ',
            body: '• Nhập nội dung trình bày tại đây',
            notes: '',
            theme: current.theme,
            layout: 'title-content',
          };
          setSlides((prev) => [...prev, next]);
          setActiveIdx(slides.length);
        }
        if (cmd === 'duplicateSlide') {
          const copy = { ...current, id: String(Date.now()) };
          setSlides((prev) => [...prev.slice(0, activeIdx + 1), copy, ...prev.slice(activeIdx + 1)]);
          setActiveIdx(activeIdx + 1);
        }
        if (cmd === 'deleteSlide' && slides.length > 1) {
          setSlides((prev) => prev.filter((_, idx) => idx !== activeIdx));
          setActiveIdx(Math.max(0, activeIdx - 1));
        }
      },
    }));

    if (isPresenting) {
      return (
        <div
          style={{
            position: 'fixed',
            inset: 0,
            zIndex: 9999,
            background: '#000',
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'center',
          }}
          tabIndex={0}
          onKeyDown={(e) => {
            if (e.key === 'Escape') setIsPresenting(false);
            if (e.key === 'ArrowRight' || e.key === ' ') setActiveIdx((i) => Math.min(slides.length - 1, i + 1));
            if (e.key === 'ArrowLeft') setActiveIdx((i) => Math.max(0, i - 1));
          }}
        >
          <div className={`cusc-ppt-slide slide-${current.theme}`} style={{ width: '90vw', maxWidth: 1200 }}>
            <h1 style={{ fontSize: 44, margin: 0 }}>{current.title}</h1>
            <h3 style={{ fontSize: 22, opacity: 0.85, margin: 0 }}>{current.subtitle}</h3>
            <div style={{ fontSize: 20, whiteSpace: 'pre-line', lineHeight: 1.6 }}>{current.body}</div>
          </div>
          <button
            onClick={() => setIsPresenting(false)}
            style={{ position: 'fixed', top: 16, right: 20, padding: '6px 12px', cursor: 'pointer' }}
          >
            Thoát (ESC)
          </button>
        </div>
      );
    }

    return (
      <div className="cusc-ppt-wrap">
        <input
          ref={fileInputRef}
          type="file"
          accept=".pptx"
          style={{ display: 'none' }}
          onChange={(e) => {
            const f = e.target.files?.[0];
            if (f) void openPptxFile(f);
          }}
        />
        <div className="cusc-ppt-thumbs">
          {slides.map((s, idx) => (
            <div
              key={s.id}
              className={`cusc-ppt-thumb ${idx === activeIdx ? 'active' : ''}`}
              onClick={() => setActiveIdx(idx)}
            >
              <div style={{ fontSize: 10, color: '#888', marginBottom: 4 }}>#{idx + 1}</div>
              <div style={{ fontSize: 12, fontWeight: 700, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
                {s.title}
              </div>
              <div style={{ fontSize: 10, color: '#666', marginTop: 2 }}>{s.subtitle}</div>
            </div>
          ))}
        </div>
        <div className="cusc-ppt-stage">
          <div className="cusc-ppt-canvas-wrap">
            <div className={`cusc-ppt-slide slide-${current.theme} ${copiedSlideFmt ? 'format-painting' : ''}`}>
              <input
                value={current.title}
                onChange={(e) => updateCurrent({ title: e.target.value })}
                style={{
                  fontSize: 34,
                  fontWeight: 700,
                  border: 'none',
                  outline: 'none',
                  background: 'transparent',
                  color: 'inherit',
                }}
              />
              <input
                value={current.subtitle}
                onChange={(e) => updateCurrent({ subtitle: e.target.value })}
                style={{
                  fontSize: 18,
                  border: 'none',
                  outline: 'none',
                  background: 'transparent',
                  color: 'inherit',
                  opacity: 0.85,
                }}
              />
              <textarea
                value={current.body}
                onChange={(e) => updateCurrent({ body: e.target.value })}
                rows={5}
                style={{
                  fontSize: 16,
                  border: 'none',
                  outline: 'none',
                  resize: 'none',
                  background: 'transparent',
                  color: 'inherit',
                  lineHeight: 1.6,
                  fontFamily: 'inherit',
                }}
              />
            </div>
          </div>
          <div className="cusc-ppt-notes">
            <span style={{ fontSize: 11, fontWeight: 600, color: '#666' }}>Speaker Notes</span>
            <textarea
              value={current.notes}
              placeholder="Ghi chú trình chiếu..."
              onChange={(e) => updateCurrent({ notes: e.target.value })}
            />
          </div>
        </div>
      </div>
    );
  }
);
