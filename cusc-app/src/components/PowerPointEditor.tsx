import React, { useEffect, useImperativeHandle, useMemo, useRef, useState } from 'react';
import JSZip from 'jszip';
import { Lang, PptAnimationType, PptTransitionType, SlideBox, SlideItem } from '../types';
import { isNativeDesktop, nativeExportPdf, nativeGetPrinters, nativeOpenFile, nativePrintSystem, nativePrintWithSettings, nativeSaveFile } from '../utils/nativeBridge';

export interface PowerPointEditorHandle {
  execCommand: (cmd: string, value?: string) => void;
  openPptxFile: (file: File) => Promise<void>;
}

interface PowerPointEditorProps {
  docTitle: string;
  lang?: Lang;
  initialSlides?: SlideItem[];
  onStatsChange: (stats: string) => void;
  onFormatPainterChange?: (active: boolean) => void;
}

function escapeXml(str: string) {
  return str.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

function buildDefaultBoxes(s: SlideItem): SlideBox[] {
  if (s.boxes && s.boxes.length > 0) return s.boxes;
  const boxes: SlideBox[] = [];
  if (s.layout === 'title') {
    boxes.push({
      id: `${s.id}-t`,
      x: 8,
      y: 24,
      w: 84,
      h: 20,
      text: s.title || '',
      fontSize: 36,
      bold: true,
      align: 'center',
    });
    boxes.push({
      id: `${s.id}-st`,
      x: 12,
      y: 46,
      w: 76,
      h: 14,
      text: s.subtitle || '',
      fontSize: 20,
      align: 'center',
    });
    if (s.body) {
      boxes.push({
        id: `${s.id}-b`,
        x: 16,
        y: 64,
        w: 68,
        h: 24,
        text: s.body,
        fontSize: 16,
        align: 'center',
      });
    }
  } else if (s.layout === 'two-column') {
    boxes.push({ id: `${s.id}-t`, x: 7, y: 8, w: 86, h: 14, text: s.title || '', fontSize: 30, bold: true, align: 'left' });
    boxes.push({ id: `${s.id}-st`, x: 7, y: 22, w: 86, h: 9, text: s.subtitle || '', fontSize: 16, align: 'left' });
    const lines = (s.body || '').split('\n');
    const mid = Math.ceil(lines.length / 2);
    boxes.push({ id: `${s.id}-c1`, x: 7, y: 34, w: 41, h: 54, text: lines.slice(0, mid).join('\n'), fontSize: 16, align: 'left' });
    boxes.push({ id: `${s.id}-c2`, x: 52, y: 34, w: 41, h: 54, text: lines.slice(mid).join('\n') || '• Nội dung cột 2', fontSize: 16, align: 'left' });
  } else {
    boxes.push({ id: `${s.id}-t`, x: 7, y: 8, w: 86, h: 14, text: s.title || '', fontSize: 30, bold: true, align: 'left' });
    boxes.push({ id: `${s.id}-st`, x: 7, y: 22, w: 86, h: 9, text: s.subtitle || '', fontSize: 16, align: 'left' });
    boxes.push({ id: `${s.id}-b`, x: 7, y: 34, w: 86, h: 54, text: s.body || '', fontSize: 17, align: 'left' });
  }
  return boxes;
}

export const PowerPointEditor = React.forwardRef<PowerPointEditorHandle, PowerPointEditorProps>(
  ({ docTitle, lang = 'en', initialSlides, onStatsChange, onFormatPainterChange }, ref) => {
    const fileInputRef = useRef<HTMLInputElement>(null);
    const stageSlideRef = useRef<HTMLDivElement>(null);
    const [slides, setSlides] = useState<SlideItem[]>(() => {
      const base = initialSlides ?? [
        {
          id: '1',
          title: 'CUSC OFFICE',
          subtitle: 'Trình chiếu chuyên nghiệp',
          body: '• Thiết kế slide 16:9 với Textbox linh hoạt\n• Hiệu ứng Animation, Page Transition & Presenter View',
          notes: '',
          theme: 'blue',
          layout: 'title',
          transition: 'fade',
          transitionDuration: 0.5,
        },
        {
          id: '2',
          title: 'Nội dung trình bày',
          subtitle: 'Nhấp đúp vào Textbox để chỉnh sửa',
          body: '• Kéo di chuyển hoặc đổi kích thước từng Textbox\n• Chọn tab Hoạt ảnh / Chuyển trang để thêm hiệu ứng',
          notes: '',
          theme: 'light',
          layout: 'title-content',
          transition: 'slide-left',
          transitionDuration: 0.5,
        },
      ];
      return base.map((s) => ({ ...s, boxes: buildDefaultBoxes(s) }));
    });
    const [activeIdx, setActiveIdx] = useState(0);
    const [selectedBoxId, setSelectedBoxId] = useState<string | null>(null);
    const [editingBoxId, setEditingBoxId] = useState<string | null>(null);
    const [pptViewMode, setPptViewMode] = useState<'normal' | 'sorter'>('normal');
    const [showNotes, setShowNotes] = useState(true);
    const [pptZoom, setPptZoom] = useState(100);

    // Show modes
    const [showMode, setShowMode] = useState<'none' | 'fullscreen' | 'presenter'>('none');
    const [animStep, setAnimStep] = useState(0);
    const [previewKey, setPreviewKey] = useState(0);
    const [autoLoop, setAutoLoop] = useState(false);
    const [laserOn, setLaserOn] = useState(false);
    const [laserPos, setLaserPos] = useState({ x: 50, y: 50 });
    const [elapsedSec, setElapsedSec] = useState(0);
    const audienceWinRef = useRef<Window | null>(null);

    // Format Painter
    const [copiedStyle, setCopiedStyle] = useState<{
      theme?: SlideItem['theme'];
      boxStyle?: Partial<SlideBox>;
    } | null>(null);

    // Print Modal
    const [showPrintModal, setShowPrintModal] = useState(false);
    const [printers, setPrinters] = useState<string[]>([]);
    const [selectedPrinter, setSelectedPrinter] = useState('');
    const [printLayout, setPrintLayout] = useState<'full' | 'handout2' | 'notes'>('full');
    const [printOrientation, setPrintOrientation] = useState<'landscape' | 'portrait'>('landscape');
    const [printPaperSize, setPrintPaperSize] = useState<'A4' | 'A3' | 'Letter' | 'Legal'>('A4');

    // Drag / Resize refs
    const dragBoxRef = useRef<{ boxId: string; startX: number; startY: number; origX: number; origY: number } | null>(null);
    const resizeBoxRef = useRef<{
      boxId: string;
      dir: string;
      startX: number;
      startY: number;
      origX: number;
      origY: number;
      origW: number;
      origH: number;
    } | null>(null);

    const current = slides[activeIdx] || slides[0];
    const currentBoxes = useMemo(() => buildDefaultBoxes(current), [current]);
    const selectedBox = currentBoxes.find((b) => b.id === selectedBoxId) || null;

    useEffect(() => {
      onStatsChange(
        `Slide ${activeIdx + 1}/${slides.length} | Theme: ${current.theme} | Transition: ${current.transition || 'none'}${autoLoop ? ' | Loop ON' : ''}`
      );
    }, [activeIdx, slides.length, current.theme, current.transition, autoLoop]);

    const syncBoxesToSlide = (s: SlideItem, boxes: SlideBox[]): SlideItem => ({
      ...s,
      boxes,
      title: boxes[0]?.text ?? s.title,
      subtitle: boxes[1]?.text ?? s.subtitle,
      body: boxes.slice(2).map((b) => b.text).join('\n') || s.body,
    });

    const updateCurrent = (patch: Partial<SlideItem>) => {
      setSlides((prev) => prev.map((s, idx) => (idx === activeIdx ? { ...s, ...patch } : s)));
    };

    const updateBox = (boxId: string, patch: Partial<SlideBox>) => {
      setSlides((prev) =>
        prev.map((s, idx) => {
          if (idx !== activeIdx) return s;
          const nextBoxes = buildDefaultBoxes(s).map((b) => (b.id === boxId ? { ...b, ...patch } : b));
          return syncBoxesToSlide(s, nextBoxes);
        })
      );
    };

    // Mouse drag / resize for Textboxes
    useEffect(() => {
      const onMove = (e: MouseEvent) => {
        const rect = stageSlideRef.current?.getBoundingClientRect();
        if (!rect || rect.width === 0 || rect.height === 0) return;
        if (dragBoxRef.current) {
          const { boxId, startX, startY, origX, origY } = dragBoxRef.current;
          const dxPct = ((e.clientX - startX) / rect.width) * 100;
          const dyPct = ((e.clientY - startY) / rect.height) * 100;
          updateBox(boxId, {
            x: Math.max(0, Math.min(92, Number((origX + dxPct).toFixed(1)))),
            y: Math.max(0, Math.min(92, Number((origY + dyPct).toFixed(1)))),
          });
        } else if (resizeBoxRef.current) {
          const { boxId, dir, startX, startY, origX, origY, origW, origH } = resizeBoxRef.current;
          const dxPct = ((e.clientX - startX) / rect.width) * 100;
          const dyPct = ((e.clientY - startY) / rect.height) * 100;
          let nx = origX;
          let ny = origY;
          let nw = origW;
          let nh = origH;
          if (dir.includes('e')) nw = Math.max(10, Math.min(100 - origX, origW + dxPct));
          if (dir.includes('s')) nh = Math.max(8, Math.min(100 - origY, origH + dyPct));
          if (dir.includes('w')) {
            const clamped = Math.min(origW - 10, dxPct);
            nx = Math.max(0, origX + clamped);
            nw = origW - (nx - origX);
          }
          if (dir.includes('n')) {
            const clamped = Math.min(origH - 8, dyPct);
            ny = Math.max(0, origY + clamped);
            nh = origH - (ny - origY);
          }
          updateBox(boxId, {
            x: Number(nx.toFixed(1)),
            y: Number(ny.toFixed(1)),
            w: Number(nw.toFixed(1)),
            h: Number(nh.toFixed(1)),
          });
        }
      };
      const onUp = () => {
        dragBoxRef.current = null;
        resizeBoxRef.current = null;
      };
      window.addEventListener('mousemove', onMove);
      window.addEventListener('mouseup', onUp);
      return () => {
        window.removeEventListener('mousemove', onMove);
        window.removeEventListener('mouseup', onUp);
      };
    }, [activeIdx]);

    // Animated boxes in current slide
    const animatedBoxIds = useMemo(
      () => currentBoxes.filter((b) => b.animation && b.animation !== 'none').map((b) => b.id),
      [currentBoxes]
    );

    const advancePresentation = () => {
      if (animStep < animatedBoxIds.length) {
        setAnimStep((s) => s + 1);
        return;
      }
      if (activeIdx < slides.length - 1) {
        setActiveIdx((i) => i + 1);
        setAnimStep(0);
        setPreviewKey((k) => k + 1);
      } else if (autoLoop) {
        setActiveIdx(0);
        setAnimStep(0);
        setPreviewKey((k) => k + 1);
      }
    };

    const retreatPresentation = () => {
      if (animStep > 0) {
        setAnimStep((s) => s - 1);
        return;
      }
      if (activeIdx > 0) {
        setActiveIdx((i) => i - 1);
        setAnimStep(0);
        setPreviewKey((k) => k + 1);
      }
    };

    // Presenter timer + Auto-loop
    useEffect(() => {
      if (showMode === 'none') return;
      const timer = setInterval(() => setElapsedSec((s) => s + 1), 1000);
      return () => clearInterval(timer);
    }, [showMode]);

    useEffect(() => {
      if (showMode === 'none' || !autoLoop) return;
      const iv = setInterval(() => advancePresentation(), 4000);
      return () => clearInterval(iv);
    }, [showMode, autoLoop, activeIdx, animStep, slides.length, animatedBoxIds.length]);

    // Sync External Audience Window (2nd Monitor / Projector)
    const renderAudienceWindowHtml = (s: SlideItem, revealedCount: number) => {
      const boxes = buildDefaultBoxes(s);
      const animList = boxes.filter((b) => b.animation && b.animation !== 'none').map((b) => b.id);
      const bgStyle =
        s.theme === 'blue'
          ? 'background:linear-gradient(135deg,#0f6cbd,#0a3d6e);color:#fff;'
          : s.theme === 'dark'
            ? 'background:#1e1e24;color:#f5f5f5;'
            : s.theme === 'warm'
              ? 'background:linear-gradient(135deg,#fdf3ef,#f8dfd6);color:#3b1d14;'
              : 'background:#ffffff;color:#242424;';
      const boxesHtml = boxes
        .map((b) => {
          const animIdx = animList.indexOf(b.id);
          const visible = animIdx === -1 || animIdx < revealedCount;
          return `<div style="position:absolute;left:${b.x}%;top:${b.y}%;width:${b.w}%;height:${b.h}%;font-size:${b.fontSize || 18}px;font-weight:${b.bold ? 700 : 400};font-style:${b.italic ? 'italic' : 'normal'};text-decoration:${b.underline ? 'underline' : 'none'};text-align:${b.align || 'left'};color:${b.color || 'inherit'};background:${b.bg || 'transparent'};white-space:pre-line;opacity:${visible ? 1 : 0};transition:opacity 0.35s ease;padding:6px 10px;box-sizing:border-box;">${escapeXml(b.text)}</div>`;
        })
        .join('');
      return `<!doctype html><html><body style="margin:0;background:#000;display:flex;align-items:center;justify-content:center;height:100vh;font-family:'Segoe UI',Calibri,sans-serif;overflow:hidden;"><div style="position:relative;width:100vw;max-width:177.78vh;aspect-ratio:16/9;${bgStyle}">${boxesHtml}</div></body></html>`;
    };

    const syncAudienceWindow = () => {
      const w = audienceWinRef.current;
      if (w && !w.closed) {
        w.document.open();
        w.document.write(renderAudienceWindowHtml(current, animStep));
        w.document.close();
      }
    };

    useEffect(() => {
      syncAudienceWindow();
    }, [activeIdx, animStep, slides]);

    const openAudienceWindow = () => {
      const w = window.open('', 'CUSC_PPT_AUDIENCE', 'width=1024,height=576');
      if (w) {
        audienceWinRef.current = w;
        syncAudienceWindow();
      }
    };

    const exportPptx = async () => {
      const zip = new JSZip();
      zip.file(
        '[Content_Types].xml',
        `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${slides
          .map((_, i) => `<Override PartName="/ppt/slides/slide${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`)
          .join('')}<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/></Types>`
      );
      zip.file(
        '_rels/.rels',
        `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/></Relationships>`
      );
      zip.file(
        'ppt/presentation.xml',
        `<?xml version="1.0" encoding="UTF-8"?><p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst>${slides
          .map((_, i) => `<p:sldId id="${256 + i}" r:id="rId${i + 1}"/>`)
          .join('')}</p:sldIdLst></p:presentation>`
      );
      zip.file(
        'ppt/_rels/presentation.xml.rels',
        `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${slides
          .map((_, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${i + 1}.xml"/>`)
          .join('')}</Relationships>`
      );
      slides.forEach((s, i) => {
        const boxes = buildDefaultBoxes(s);
        const shapesXml = boxes
          .map(
            (b, bIdx) =>
              `<p:sp><p:nvSpPr><p:cNvPr id="${bIdx + 2}" name="Box${bIdx + 1}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:txBody><a:bodyPr/><a:p><a:r><a:t>${escapeXml(b.text)}</a:t></a:r></a:p></p:txBody></p:sp>`
          )
          .join('');
        zip.file(
          `ppt/slides/slide${i + 1}.xml`,
          `<?xml version="1.0" encoding="UTF-8"?><p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree>${shapesXml}</p:spTree></p:cSld></p:sld>`
        );
      });
      const outName = `${docTitle.replace(/\.pptx$/i, '')}.pptx`;
      if (isNativeDesktop()) {
        const b64 = await zip.generateAsync({ type: 'base64' });
        const saved = await nativeSaveFile(outName, b64);
        if (saved) onStatsChange(`Saved: ${saved}`);
        return;
      }
      const blob = await zip.generateAsync({ type: 'blob' });
      const a = document.createElement('a');
      a.href = URL.createObjectURL(blob);
      a.download = outName;
      a.click();
    };

    const openPptxFile = async (file: File) => {
      const zip = await JSZip.loadAsync(await file.arrayBuffer());
      const slideFiles = Object.keys(zip.files)
        .filter((k) => /^ppt\/slides\/slide\d+\.xml$/.test(k))
        .sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));
      const parsed: SlideItem[] = [];
      for (const path of slideFiles) {
        const xml = await zip.files[path].async('string');
        const texts = Array.from(xml.matchAll(/<a:t>([^<]*)<\/a:t>/g)).map((m) => m[1]);
        const sItem: SlideItem = {
          id: path,
          title: texts[0] || 'Slide',
          subtitle: texts[1] || '',
          body: texts.slice(2).join('\n'),
          notes: '',
          theme: 'light',
          layout: 'title-content',
        };
        sItem.boxes = buildDefaultBoxes(sItem);
        parsed.push(sItem);
      }
      if (parsed.length > 0) {
        setSlides(parsed);
        setActiveIdx(0);
        setSelectedBoxId(null);
      }
    };

    const executePrintOrPdf = async (mode: 'print' | 'pdf', useSystemDlg = false) => {
      const styleEl = document.createElement('style');
      styleEl.textContent = `@page { size: ${printPaperSize} ${printOrientation}; margin: 10mm; }`;
      document.head.appendChild(styleEl);

      let printRoot = document.getElementById('cusc-print-root');
      if (!printRoot) {
        printRoot = document.createElement('div');
        printRoot.id = 'cusc-print-root';
        document.body.appendChild(printRoot);
      }

      const renderSlideCard = (s: SlideItem) => {
        const boxes = buildDefaultBoxes(s);
        const bg =
          s.theme === 'blue' ? '#0f6cbd' : s.theme === 'dark' ? '#1e1e24' : s.theme === 'warm' ? '#fdf3ef' : '#ffffff';
        const fg = s.theme === 'blue' || s.theme === 'dark' ? '#ffffff' : '#222222';
        return `<div style="position:relative;width:100%;aspect-ratio:16/9;background:${bg};color:${fg};border:1px solid #cbd5e1;border-radius:4px;overflow:hidden;">
          ${boxes
            .map(
              (b) =>
                `<div style="position:absolute;left:${b.x}%;top:${b.y}%;width:${b.w}%;height:${b.h}%;font-size:${Math.max(10, (b.fontSize || 16) * 0.72)}px;font-weight:${b.bold ? 700 : 400};text-align:${b.align || 'left'};color:${b.color || fg};white-space:pre-line;padding:4px 8px;box-sizing:border-box;">${escapeXml(b.text)}</div>`
            )
            .join('')}
        </div>`;
      };

      let html = '';
      if (printLayout === 'handout2') {
        for (let i = 0; i < slides.length; i += 2) {
          html += `<div class="cusc-print-page" style="display:flex;flex-direction:column;gap:14px;page-break-after:always;">
            ${renderSlideCard(slides[i])}
            ${slides[i + 1] ? renderSlideCard(slides[i + 1]) : ''}
          </div>`;
        }
      } else if (printLayout === 'notes') {
        html = slides
          .map(
            (s, i) => `<div class="cusc-print-page" style="display:flex;flex-direction:column;gap:12px;page-break-after:always;">
              ${renderSlideCard(s)}
              <div style="border:1px solid #cbd5e1;padding:10px;border-radius:4px;font-size:12px;min-height:120px;">
                <strong>Slide ${i + 1} Notes:</strong><br/>${escapeXml(s.notes || '(No notes)')}
              </div>
            </div>`
          )
          .join('');
      } else {
        html = slides
          .map((s) => `<div class="cusc-print-page" style="page-break-after:always;">${renderSlideCard(s)}</div>`)
          .join('');
      }

      printRoot.innerHTML = html;

      if (mode === 'pdf' && isNativeDesktop()) {
        await nativeExportPdf(`${docTitle.replace(/\.pptx$/i, '')}.pdf`, printOrientation);
        styleEl.remove();
        return;
      }
      if (isNativeDesktop()) {
        try {
          if (useSystemDlg || !selectedPrinter) await nativePrintSystem();
          else {
            await nativePrintWithSettings({
              printerName: selectedPrinter,
              orientation: printOrientation,
              paperSize: printPaperSize,
              marginTop: 10,
              marginBottom: 10,
              marginLeft: 10,
              marginRight: 10,
              scaleFactor: 1,
            });
          }
        } finally {
          setTimeout(() => styleEl.remove(), 1000);
        }
      } else {
        window.print();
        setTimeout(() => styleEl.remove(), 500);
      }
    };

    useImperativeHandle(ref, () => ({
      openPptxFile,
      execCommand: (cmd: string, value?: string) => {
        if (cmd === 'savePptx') return void exportPptx();
        if (cmd === 'exportPdf') return void executePrintOrPdf('pdf');
        if (cmd === 'openPrintDialog') {
          setShowPrintModal(true);
          if (isNativeDesktop()) {
            void nativeGetPrinters().then((r) => {
              setPrinters(r.printers);
              if (!selectedPrinter && r.defaultPrinter) setSelectedPrinter(r.defaultPrinter);
            }).catch(() => {});
          }
          return;
        }
        if (cmd === 'openFile') {
          if (isNativeDesktop()) {
            void nativeOpenFile('PowerPoint (*.pptx)|*.pptx').then((res) => {
              if (res) {
                const bin = atob(res.base64);
                const bytes = new Uint8Array(bin.length);
                for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
                void openPptxFile(new File([bytes], res.name));
              }
            });
            return;
          }
          fileInputRef.current?.click();
          return;
        }
        if (cmd === 'startShow' || cmd === 'startShowBeginning') {
          setActiveIdx(0);
          setAnimStep(0);
          setElapsedSec(0);
          setPreviewKey((k) => k + 1);
          setShowMode('fullscreen');
          return;
        }
        if (cmd === 'startShowCurrent') {
          setAnimStep(0);
          setElapsedSec(0);
          setPreviewKey((k) => k + 1);
          setShowMode('fullscreen');
          return;
        }
        if (cmd === 'startPresenterView') {
          setAnimStep(0);
          setElapsedSec(0);
          setPreviewKey((k) => k + 1);
          setShowMode('presenter');
          return;
        }
        if (cmd === 'openAudienceWindow') return openAudienceWindow();
        if (cmd === 'toggleAutoLoop') return setAutoLoop((v) => !v);
        if (cmd === 'previewSlide') {
          setPreviewKey((k) => k + 1);
          return;
        }
        if (cmd === 'setTransition' && value) {
          updateCurrent({ transition: value as PptTransitionType });
          setPreviewKey((k) => k + 1);
          return;
        }
        if (cmd === 'applyTransitionAll') {
          const tr = current.transition || 'none';
          setSlides((prev) => prev.map((s) => ({ ...s, transition: tr })));
          return;
        }
        if (cmd === 'setBoxAnimation' && value && selectedBoxId) {
          updateBox(selectedBoxId, { animation: value as PptAnimationType });
          setPreviewKey((k) => k + 1);
          return;
        }
        if (cmd === 'setTheme' && value) return updateCurrent({ theme: value as SlideItem['theme'] });
        if (cmd === 'setLayout' && value) {
          const nextLayout = value as SlideItem['layout'];
          const updated = { ...current, layout: nextLayout, boxes: undefined };
          updateCurrent({ layout: nextLayout, boxes: buildDefaultBoxes(updated) });
          return;
        }
        if (cmd === 'formatPainter') {
          if (!copiedStyle) {
            setCopiedStyle({
              theme: current.theme,
              boxStyle: selectedBox
                ? {
                    fontSize: selectedBox.fontSize,
                    bold: selectedBox.bold,
                    italic: selectedBox.italic,
                    underline: selectedBox.underline,
                    align: selectedBox.align,
                    color: selectedBox.color,
                    bg: selectedBox.bg,
                  }
                : undefined,
            });
            onFormatPainterChange?.(true);
          } else {
            if (copiedStyle.boxStyle && selectedBoxId) updateBox(selectedBoxId, copiedStyle.boxStyle);
            else if (copiedStyle.theme) updateCurrent({ theme: copiedStyle.theme });
            setCopiedStyle(null);
            onFormatPainterChange?.(false);
          }
          return;
        }
        if (cmd === 'addTextbox' || cmd === 'addTitleBox' || cmd === 'addCalloutBox') {
          const id = `box-${Date.now()}`;
          const newBox: SlideBox =
            cmd === 'addTitleBox'
              ? { id, x: 10, y: 12, w: 80, h: 16, text: 'Tiêu đề mới', fontSize: 30, bold: true, align: 'center' }
              : cmd === 'addCalloutBox'
                ? { id, x: 20, y: 38, w: 60, h: 22, text: 'Ghi chú nổi bật...', fontSize: 18, bg: '#fff7ed', color: '#9a3412', borderColor: '#f97316', align: 'center' }
                : { id, x: 18, y: 40, w: 64, h: 22, text: 'Nhập nội dung Textbox...', fontSize: 18, align: 'left' };
          const nextBoxes = [...currentBoxes, newBox];
          setSlides((prev) => prev.map((s, i) => (i === activeIdx ? syncBoxesToSlide(s, nextBoxes) : s)));
          setSelectedBoxId(id);
          setEditingBoxId(id);
          return;
        }
        if (cmd === 'deleteTextbox' && selectedBoxId && currentBoxes.length > 1) {
          const nextBoxes = currentBoxes.filter((b) => b.id !== selectedBoxId);
          setSlides((prev) => prev.map((s, i) => (i === activeIdx ? syncBoxesToSlide(s, nextBoxes) : s)));
          setSelectedBoxId(null);
          return;
        }
        if (cmd === 'boxBold' && selectedBox) return updateBox(selectedBox.id, { bold: !selectedBox.bold });
        if (cmd === 'boxItalic' && selectedBox) return updateBox(selectedBox.id, { italic: !selectedBox.italic });
        if (cmd === 'boxUnderline' && selectedBox) return updateBox(selectedBox.id, { underline: !selectedBox.underline });
        if (cmd === 'boxAlign' && selectedBox && value) return updateBox(selectedBox.id, { align: value as SlideBox['align'] });
        if (cmd === 'boxFontUp' && selectedBox) return updateBox(selectedBox.id, { fontSize: Math.min(64, (selectedBox.fontSize || 18) + 2) });
        if (cmd === 'boxFontDown' && selectedBox) return updateBox(selectedBox.id, { fontSize: Math.max(10, (selectedBox.fontSize || 18) - 2) });
        if (cmd === 'addSlide') {
          const id = String(Date.now());
          const next: SlideItem = {
            id,
            title: `Slide ${slides.length + 1}`,
            subtitle: 'Nhấp đúp để chỉnh sửa tiêu đề phụ',
            body: '• Nhập nội dung trình bày tại đây',
            notes: '',
            theme: current.theme,
            layout: 'title-content',
            transition: current.transition || 'none',
          };
          next.boxes = buildDefaultBoxes(next);
          setSlides((prev) => [...prev, next]);
          setActiveIdx(slides.length);
          setSelectedBoxId(null);
        }
        if (cmd === 'duplicateSlide') {
          const copy: SlideItem = JSON.parse(JSON.stringify(current));
          copy.id = String(Date.now());
          setSlides((prev) => [...prev.slice(0, activeIdx + 1), copy, ...prev.slice(activeIdx + 1)]);
          setActiveIdx(activeIdx + 1);
        }
        if (cmd === 'deleteSlide' && slides.length > 1) {
          setSlides((prev) => prev.filter((_, idx) => idx !== activeIdx));
          setActiveIdx(Math.max(0, activeIdx - 1));
          setSelectedBoxId(null);
        }
      },
    }));

    const renderSlideBoxesForShow = (s: SlideItem, revealed: number, isInteractive: boolean) => {
      const boxes = buildDefaultBoxes(s);
      const animList = boxes.filter((b) => b.animation && b.animation !== 'none').map((b) => b.id);
      return boxes.map((b) => {
        const animIdx = animList.indexOf(b.id);
        const isVisible = animIdx === -1 || animIdx < revealed;
        const animClass = isVisible && b.animation && b.animation !== 'none' ? `ppt-anim-${b.animation}` : '';
        return (
          <div
            key={`${b.id}-${isVisible ? 'v' : 'h'}`}
            className={`cusc-ppt-box ${animClass}`}
            style={{
              left: `${b.x}%`,
              top: `${b.y}%`,
              width: `${b.w}%`,
              height: `${b.h}%`,
              fontSize: b.fontSize || 18,
              fontFamily: b.fontFamily || 'inherit',
              fontWeight: b.bold ? 700 : 400,
              fontStyle: b.italic ? 'italic' : 'normal',
              textDecoration: b.underline ? 'underline' : 'none',
              textAlign: b.align || 'left',
              color: b.color || 'inherit',
              backgroundColor: b.bg || 'transparent',
              border: b.borderColor ? `1.5px solid ${b.borderColor}` : 'none',
              whiteSpace: 'pre-line',
              lineHeight: 1.45,
              opacity: isVisible ? 1 : 0,
              pointerEvents: isInteractive ? 'auto' : 'none',
              cursor: 'inherit',
            }}
          >
            {b.text}
          </div>
        );
      });
    };

    const formatTimer = (sec: number) => {
      const m = String(Math.floor(sec / 60)).padStart(2, '0');
      const s = String(sec % 60).padStart(2, '0');
      return `${m}:${s}`;
    };

    // Fullscreen Show Mode
    if (showMode === 'fullscreen') {
      const trClass = current.transition && current.transition !== 'none' ? `ppt-tr-${current.transition}` : '';
      return (
        <div
          autoFocus
          tabIndex={0}
          style={{ position: 'fixed', inset: 0, zIndex: 9999, background: '#000', display: 'flex', alignItems: 'center', justifyContent: 'center', cursor: laserOn ? 'none' : 'pointer' }}
          onClick={advancePresentation}
          onMouseMove={(e) => {
            if (laserOn) setLaserPos({ x: (e.clientX / window.innerWidth) * 100, y: (e.clientY / window.innerHeight) * 100 });
          }}
          onKeyDown={(e) => {
            if (e.key === 'Escape') setShowMode('none');
            else if (e.key === 'ArrowRight' || e.key === ' ' || e.key === 'Enter') advancePresentation();
            else if (e.key === 'ArrowLeft') retreatPresentation();
            else if (e.key.toLowerCase() === 'l') setLaserOn((v) => !v);
          }}
        >
          <div key={`${activeIdx}-${previewKey}`} className={`cusc-ppt-slide slide-${current.theme} ${trClass}`} style={{ width: '92vw', maxWidth: 1280 }}>
            {renderSlideBoxesForShow(current, animStep, false)}
          </div>
          {laserOn && (
            <div style={{ position: 'fixed', left: `${laserPos.x}%`, top: `${laserPos.y}%`, width: 14, height: 14, borderRadius: '50%', background: '#ef4444', boxShadow: '0 0 12px 4px rgba(239,68,68,0.8)', pointerEvents: 'none', transform: 'translate(-50%,-50%)' }} />
          )}
          <div style={{ position: 'fixed', bottom: 16, left: '50%', transform: 'translateX(-50%)', display: 'flex', gap: 8, background: 'rgba(15,23,42,0.75)', padding: '6px 12px', borderRadius: 20, color: '#fff', fontSize: 12 }} onClick={(e) => e.stopPropagation()}>
            <button className="cusc-btn compact" style={{ color: '#fff' }} onClick={retreatPresentation}>◀</button>
            <span style={{ alignSelf: 'center' }}>{activeIdx + 1} / {slides.length}</span>
            <button className="cusc-btn compact" style={{ color: '#fff' }} onClick={advancePresentation}>▶</button>
            <button className="cusc-btn compact" style={{ color: laserOn ? '#f87171' : '#fff' }} onClick={() => setLaserOn((v) => !v)}>Laser (L)</button>
            <button className="cusc-btn compact" style={{ color: '#fff' }} onClick={() => setShowMode('presenter')}>Presenter</button>
            <button className="cusc-btn compact" style={{ color: '#fff' }} onClick={() => setShowMode('none')}>ESC</button>
          </div>
        </div>
      );
    }

    // Presenter View (Multi-Monitor / Speaker Notes + Next Slide + Timer)
    if (showMode === 'presenter') {
      const nextSlide = slides[activeIdx + 1];
      const trClass = current.transition && current.transition !== 'none' ? `ppt-tr-${current.transition}` : '';
      return (
        <div
          autoFocus
          tabIndex={0}
          style={{ position: 'fixed', inset: 0, zIndex: 9999, background: '#0f172a', color: '#f8fafc', display: 'flex', flexDirection: 'column', padding: 18, gap: 14 }}
          onKeyDown={(e) => {
            if (e.key === 'Escape') setShowMode('none');
            else if (e.key === 'ArrowRight' || e.key === ' ') advancePresentation();
            else if (e.key === 'ArrowLeft') retreatPresentation();
          }}
        >
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
            <div style={{ display: 'flex', alignItems: 'center', gap: 14 }}>
              <strong style={{ fontSize: 15 }}>Presenter View — CUSC PowerPoint</strong>
              <span style={{ background: '#1e293b', padding: '4px 10px', borderRadius: 6, fontFamily: 'Consolas, monospace' }}>⏱ {formatTimer(elapsedSec)}</span>
              <span>Slide {activeIdx + 1} / {slides.length}</span>
            </div>
            <div style={{ display: 'flex', gap: 8 }}>
              <button className="cusc-btn compact" style={{ background: '#1e293b', color: '#fff', border: '1px solid #334155' }} onClick={openAudienceWindow}>
                🖥 {lang === 'vi' ? 'Mở màn hình trình chiếu phụ (2nd Monitor)' : 'Launch 2nd Monitor Window'}
              </button>
              <button className="cusc-btn compact" style={{ background: '#1e293b', color: '#fff', border: '1px solid #334155' }} onClick={() => setShowMode('fullscreen')}>
                ⛶ Fullscreen
              </button>
              <button className="cusc-btn compact" style={{ background: '#c43e1c', color: '#fff' }} onClick={() => setShowMode('none')}>
                Thoát (ESC)
              </button>
            </div>
          </div>
          <div style={{ flex: 1, display: 'grid', gridTemplateColumns: '1.6fr 1fr', gap: 18, overflow: 'hidden' }}>
            <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'center', justifyContent: 'center', gap: 12, background: '#020617', borderRadius: 8, padding: 16 }}>
              <div key={`${activeIdx}-${previewKey}`} className={`cusc-ppt-slide slide-${current.theme} ${trClass}`} style={{ width: '100%', maxWidth: 760 }} onClick={advancePresentation}>
                {renderSlideBoxesForShow(current, animStep, false)}
              </div>
              <div style={{ display: 'flex', gap: 10 }}>
                <button className="cusc-btn" style={{ background: '#1e293b', color: '#fff' }} onClick={retreatPresentation}>◀ Previous</button>
                <button className="cusc-btn primary" style={{ background: '#c43e1c', color: '#fff' }} onClick={advancePresentation}>Next / Animate ▶</button>
              </div>
            </div>
            <div style={{ display: 'flex', flexDirection: 'column', gap: 12 }}>
              <div style={{ background: '#1e293b', borderRadius: 8, padding: 12 }}>
                <div style={{ fontSize: 11.5, color: '#94a3b8', marginBottom: 6 }}>{lang === 'vi' ? 'Slide tiếp theo (Next Slide):' : 'Next Slide:'}</div>
                {nextSlide ? (
                  <div className={`cusc-ppt-slide slide-${nextSlide.theme}`} style={{ width: '100%' }}>
                    {renderSlideBoxesForShow(nextSlide, 99, false)}
                  </div>
                ) : (
                  <div style={{ padding: 24, textAlign: 'center', color: '#64748b', border: '1px dashed #334155', borderRadius: 6 }}>
                    {lang === 'vi' ? 'Đã đến slide cuối cùng' : 'End of presentation'}
                  </div>
                )}
              </div>
              <div style={{ flex: 1, background: '#1e293b', borderRadius: 8, padding: 12, display: 'flex', flexDirection: 'column' }}>
                <div style={{ fontSize: 11.5, color: '#94a3b8', marginBottom: 6 }}>Speaker Notes:</div>
                <div style={{ flex: 1, fontSize: 15, lineHeight: 1.6, whiteSpace: 'pre-line', overflowY: 'auto' }}>
                  {current.notes || (lang === 'vi' ? '(Không có ghi chú cho slide này)' : '(No speaker notes)')}
                </div>
              </div>
            </div>
          </div>
        </div>
      );
    }

    const trClass = current.transition && current.transition !== 'none' ? `ppt-tr-${current.transition}` : '';

    return (
      <div
        className="cusc-ppt-wrap"
        tabIndex={0}
        onKeyDown={(e) => {
          if (editingBoxId) return;
          if (e.key === 'F5') {
            e.preventDefault();
            setActiveIdx(0);
            setAnimStep(0);
            setShowMode('fullscreen');
          } else if ((e.key === 'Delete' || e.key === 'Backspace') && selectedBoxId && currentBoxes.length > 1) {
            if (e.target instanceof HTMLInputElement || e.target instanceof HTMLTextAreaElement) return;
            e.preventDefault();
            const nextBoxes = currentBoxes.filter((b) => b.id !== selectedBoxId);
            setSlides((prev) => prev.map((s, i) => (i === activeIdx ? syncBoxesToSlide(s, nextBoxes) : s)));
            setSelectedBoxId(null);
          } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'd' && selectedBox) {
            e.preventDefault();
            const dup: SlideBox = { ...selectedBox, id: `box-${Date.now()}`, x: Math.min(85, selectedBox.x + 3), y: Math.min(85, selectedBox.y + 3) };
            const nextBoxes = [...currentBoxes, dup];
            setSlides((prev) => prev.map((s, i) => (i === activeIdx ? syncBoxesToSlide(s, nextBoxes) : s)));
            setSelectedBoxId(dup.id);
          }
        }}
      >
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
              onClick={() => {
                setActiveIdx(idx);
                setSelectedBoxId(null);
                setEditingBoxId(null);
              }}
            >
              <div style={{ fontSize: 10, color: '#888', marginBottom: 4 }}>#{idx + 1}</div>
              <div style={{ fontSize: 12, fontWeight: 700, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
                {s.title}
              </div>
              <div style={{ fontSize: 10, color: '#666', marginTop: 2, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{s.subtitle}</div>
            </div>
          ))}
        </div>
        <div className="cusc-ppt-stage">
          {pptViewMode === 'sorter' ? (
            <div
              style={{
                flex: 1,
                overflowY: 'auto',
                padding: 20,
                display: 'grid',
                gridTemplateColumns: 'repeat(auto-fill, minmax(220px, 1fr))',
                gap: 16,
                alignContent: 'start',
                background: '#f1f5f9',
              }}
            >
              {slides.map((s, i) => (
                <div
                  key={s.id}
                  onClick={() => {
                    setActiveIdx(i);
                    setPptViewMode('normal');
                  }}
                  style={{
                    cursor: 'pointer',
                    background: '#fff',
                    borderRadius: 6,
                    padding: 8,
                    border: i === activeIdx ? '2px solid #c43e1c' : '1px solid #cbd5e1',
                    boxShadow: i === activeIdx ? '0 2px 10px rgba(196,62,28,0.18)' : '0 1px 3px rgba(0,0,0,0.08)',
                    display: 'flex',
                    flexDirection: 'column',
                    gap: 6,
                  }}
                >
                  <div
                    className={`cusc-ppt-slide slide-${s.theme}`}
                    style={{
                      width: '100%',
                      aspectRatio: '16 / 9',
                      minHeight: 0,
                      height: 'auto',
                      position: 'relative',
                      overflow: 'hidden',
                      borderRadius: 4,
                      pointerEvents: 'none',
                    }}
                  >
                    {(s.boxes || buildDefaultBoxes(s)).map((b) => (
                      <div
                        key={b.id}
                        style={{
                          position: 'absolute',
                          left: `${b.x}%`,
                          top: `${b.y}%`,
                          width: `${b.w}%`,
                          height: `${b.h}%`,
                          fontSize: Math.max(6, Math.round((b.fontSize || 18) * 0.28)),
                          fontWeight: b.bold ? 700 : 400,
                          textAlign: b.align || 'left',
                          color: b.color || 'inherit',
                          overflow: 'hidden',
                          whiteSpace: 'pre-line',
                          lineHeight: 1.2,
                        }}
                      >
                        {b.text}
                      </div>
                    ))}
                  </div>
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', fontSize: 11.5, color: '#475569' }}>
                    <span style={{ fontWeight: 700, color: i === activeIdx ? '#c43e1c' : '#334155' }}>
                      {lang === 'vi' ? `Trang ${i + 1}` : `Slide ${i + 1}`}
                    </span>
                    <span style={{ fontSize: 10.5, opacity: 0.75 }}>{s.transition || 'none'}</span>
                  </div>
                </div>
              ))}
            </div>
          ) : (
            <>
              <div
                className="cusc-ppt-canvas-wrap"
                onMouseDown={(e) => {
                  if (e.target === e.currentTarget) {
                    setSelectedBoxId(null);
                    setEditingBoxId(null);
                  }
                }}
              >
                <div
                  ref={stageSlideRef}
                  key={`${activeIdx}-${previewKey}`}
                  className={`cusc-ppt-slide slide-${current.theme} ${trClass} ${copiedStyle ? 'format-painting' : ''}`}
                  style={{ zoom: `${pptZoom}%` }}
                  onMouseDown={(e) => {
                    if (e.target === e.currentTarget) {
                      setSelectedBoxId(null);
                      setEditingBoxId(null);
                    }
                  }}
                >
              {currentBoxes.map((b) => {
                const isSel = selectedBoxId === b.id;
                const isEdit = editingBoxId === b.id;
                const animOrder = animatedBoxIds.indexOf(b.id) + 1;
                const animClass = b.animation && b.animation !== 'none' ? `ppt-anim-${b.animation}` : '';
                return (
                  <div
                    key={b.id}
                    className={`cusc-ppt-box ${isSel ? 'selected' : ''} ${previewKey > 0 ? animClass : ''}`}
                    style={{
                      left: `${b.x}%`,
                      top: `${b.y}%`,
                      width: `${b.w}%`,
                      height: `${b.h}%`,
                      fontSize: b.fontSize || 18,
                      fontFamily: b.fontFamily || 'inherit',
                      fontWeight: b.bold ? 700 : 400,
                      fontStyle: b.italic ? 'italic' : 'normal',
                      textDecoration: b.underline ? 'underline' : 'none',
                      textAlign: b.align || 'left',
                      color: b.color || 'inherit',
                      backgroundColor: b.bg || 'transparent',
                      borderColor: isSel ? '#c43e1c' : b.borderColor || undefined,
                    }}
                    onMouseDown={(e) => {
                      e.stopPropagation();
                      if (copiedStyle) {
                        if (copiedStyle.boxStyle) updateBox(b.id, copiedStyle.boxStyle);
                        setCopiedStyle(null);
                        onFormatPainterChange?.(false);
                        return;
                      }
                      setSelectedBoxId(b.id);
                      if (!isEdit) {
                        dragBoxRef.current = { boxId: b.id, startX: e.clientX, startY: e.clientY, origX: b.x, origY: b.y };
                      }
                    }}
                    onDoubleClick={(e) => {
                      e.stopPropagation();
                      setSelectedBoxId(b.id);
                      setEditingBoxId(b.id);
                    }}
                  >
                    {animOrder > 0 && <span className="cusc-ppt-anim-badge">{animOrder}</span>}
                    {isEdit ? (
                      <textarea
                        autoFocus
                        value={b.text}
                        onChange={(e) => updateBox(b.id, { text: e.target.value })}
                        onBlur={() => setEditingBoxId(null)}
                        onMouseDown={(e) => e.stopPropagation()}
                        style={{
                          width: '100%',
                          height: '100%',
                          border: 'none',
                          outline: 'none',
                          resize: 'none',
                          background: 'transparent',
                          color: 'inherit',
                          fontFamily: 'inherit',
                          fontSize: 'inherit',
                          fontWeight: 'inherit',
                          fontStyle: 'inherit',
                          textDecoration: 'inherit',
                          textAlign: b.align || 'left',
                          lineHeight: 1.4,
                        }}
                      />
                    ) : (
                      <div style={{ whiteSpace: 'pre-line', lineHeight: 1.4, width: '100%', height: '100%', overflow: 'hidden' }}>
                        {b.text || <span style={{ opacity: 0.45 }}>{lang === 'vi' ? 'Nhấp đúp để nhập...' : 'Double-click to edit...'}</span>}
                      </div>
                    )}
                    {isSel && !isEdit && (
                      <>
                        {[
                          { dir: 'nw', top: -4, left: -4, cursor: 'nwse-resize' },
                          { dir: 'n', top: -4, left: 'calc(50% - 4px)', cursor: 'ns-resize' },
                          { dir: 'ne', top: -4, right: -4, cursor: 'nesw-resize' },
                          { dir: 'e', top: 'calc(50% - 4px)', right: -4, cursor: 'ew-resize' },
                          { dir: 'se', bottom: -4, right: -4, cursor: 'nwse-resize' },
                          { dir: 's', bottom: -4, left: 'calc(50% - 4px)', cursor: 'ns-resize' },
                          { dir: 'sw', bottom: -4, left: -4, cursor: 'nesw-resize' },
                          { dir: 'w', top: 'calc(50% - 4px)', left: -4, cursor: 'ew-resize' },
                        ].map((h) => (
                          <div
                            key={h.dir}
                            className="cusc-ppt-handle"
                            style={{ top: h.top, left: h.left, right: h.right, bottom: h.bottom, cursor: h.cursor }}
                            onMouseDown={(e) => {
                              e.stopPropagation();
                              resizeBoxRef.current = { boxId: b.id, dir: h.dir, startX: e.clientX, startY: e.clientY, origX: b.x, origY: b.y, origW: b.w, origH: b.h };
                            }}
                          />
                        ))}
                      </>
                    )}
                  </div>
                );
              })}
            </div>
          </div>
          {showNotes && (
            <div className="cusc-ppt-notes">
              <span style={{ fontSize: 11, fontWeight: 600, color: '#666' }}>Speaker Notes</span>
              <textarea
                value={current.notes}
                placeholder="Ghi chú trình chiếu..."
                onChange={(e) => updateCurrent({ notes: e.target.value })}
              />
            </div>
          )}
            </>
          )}
          <div className="cusc-page-badge-bar">
            <div className="cusc-footer-group">
              <button
                type="button"
                className="cusc-footer-pill"
                disabled={activeIdx <= 0}
                onClick={() => setActiveIdx((i) => Math.max(0, i - 1))}
                title={lang === 'vi' ? 'Slide trước' : 'Previous Slide'}
              >
                ◀
              </button>
              <span style={{ fontSize: 11.5, fontWeight: 600, padding: '0 4px' }}>
                {lang === 'vi' ? `Slide ${activeIdx + 1} / ${slides.length}` : `Slide ${activeIdx + 1} of ${slides.length}`}
              </span>
              <button
                type="button"
                className="cusc-footer-pill"
                disabled={activeIdx >= slides.length - 1}
                onClick={() => setActiveIdx((i) => Math.min(slides.length - 1, i + 1))}
                title={lang === 'vi' ? 'Slide tiếp' : 'Next Slide'}
              >
                ▶
              </button>
              <button
                type="button"
                className={`cusc-footer-pill ${showNotes ? 'active' : ''}`}
                onClick={() => setShowNotes((v) => !v)}
                title={lang === 'vi' ? 'Bật/Tắt Ghi chú diễn giả' : 'Toggle Speaker Notes'}
              >
                📝 {lang === 'vi' ? 'Ghi chú' : 'Notes'}
              </button>
            </div>
            <div className="cusc-footer-group">
              <button
                type="button"
                className={`cusc-footer-pill ${pptViewMode === 'normal' ? 'active' : ''}`}
                onClick={() => setPptViewMode('normal')}
                title={lang === 'vi' ? 'Chế độ Thường' : 'Normal View'}
              >
                ◧ {lang === 'vi' ? 'Thường' : 'Normal'}
              </button>
              <button
                type="button"
                className={`cusc-footer-pill ${pptViewMode === 'sorter' ? 'active' : ''}`}
                onClick={() => setPptViewMode('sorter')}
                title={lang === 'vi' ? 'Sắp xếp Slide' : 'Slide Sorter'}
              >
                ⊞ {lang === 'vi' ? 'Sắp xếp' : 'Slide Sorter'}
              </button>
              <button
                type="button"
                className="cusc-footer-pill"
                onClick={() => {
                  setAnimStep(0);
                  setElapsedSec(0);
                  setPreviewKey((k) => k + 1);
                  setShowMode('presenter');
                }}
                title={lang === 'vi' ? 'Chế độ Diễn giả' : 'Presenter View'}
              >
                🎤 {lang === 'vi' ? 'Diễn giả' : 'Presenter'}
              </button>
              <button
                type="button"
                className="cusc-footer-pill"
                onClick={() => {
                  setAnimStep(0);
                  setElapsedSec(0);
                  setPreviewKey((k) => k + 1);
                  setShowMode('fullscreen');
                }}
                title={lang === 'vi' ? 'Trình chiếu (F5)' : 'Slide Show (F5)'}
              >
                ▶ {lang === 'vi' ? 'Trình chiếu' : 'Slide Show'}
              </button>
              <div className="cusc-footer-zoom">
                <button
                  type="button"
                  className="cusc-footer-zoom-btn"
                  onClick={() => setPptZoom((z) => Math.max(50, z - 10))}
                  title="Zoom Out"
                >
                  −
                </button>
                <span
                  style={{ cursor: 'pointer', minWidth: 38, textAlign: 'center', fontSize: 11.5 }}
                  onClick={() => setPptZoom(100)}
                  title={lang === 'vi' ? 'Đặt lại 100%' : 'Reset 100%'}
                >
                  {pptZoom}%
                </span>
                <button
                  type="button"
                  className="cusc-footer-zoom-btn"
                  onClick={() => setPptZoom((z) => Math.min(200, z + 10))}
                  title="Zoom In"
                >
                  +
                </button>
              </div>
            </div>
          </div>
        </div>

        {showPrintModal && (
          <div className="cusc-modal-backdrop" onClick={() => setShowPrintModal(false)}>
            <div className="cusc-dialog" style={{ width: 480, height: 'auto' }} onClick={(e) => e.stopPropagation()}>
              <div className="cusc-dialog-hdr ppt" style={{ background: '#c43e1c' }}>
                <span>{lang === 'vi' ? 'In bài trình chiếu (Print PowerPoint)' : 'Print Presentation'}</span>
                <button className="cusc-dialog-close" onClick={() => setShowPrintModal(false)}>✕</button>
              </div>
              <div className="cusc-dialog-body">
                <div className="cusc-dialog-section">
                  <div className="cusc-dialog-section-title">{lang === 'vi' ? 'Máy in & Bố cục in' : 'Printer & Layout'}</div>
                  <label>
                    <div style={{ fontSize: 11.5, color: '#475569', marginBottom: 3 }}>{lang === 'vi' ? 'Máy in:' : 'Printer:'}</div>
                    <select className="cusc-select" style={{ width: '100%' }} value={selectedPrinter} onChange={(e) => setSelectedPrinter(e.target.value)}>
                      {printers.length === 0 && <option value="">System Print Dialog...</option>}
                      {printers.map((p) => <option key={p} value={p}>{p}</option>)}
                      {printers.length > 0 && <option value="">-- System Print Dialog --</option>}
                    </select>
                  </label>
                  <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 8 }}>
                    <label>
                      <div style={{ fontSize: 11.5, color: '#475569', marginBottom: 3 }}>{lang === 'vi' ? 'Kiểu trang in:' : 'Print Layout:'}</div>
                      <select className="cusc-select" style={{ width: '100%' }} value={printLayout} onChange={(e) => setPrintLayout(e.target.value as typeof printLayout)}>
                        <option value="full">{lang === 'vi' ? '1 Slide / Trang' : 'Full Page Slides'}</option>
                        <option value="handout2">{lang === 'vi' ? 'Handouts (2 Slide / Trang)' : 'Handouts (2 per page)'}</option>
                        <option value="notes">{lang === 'vi' ? 'Notes Pages (Kèm ghi chú)' : 'Notes Pages'}</option>
                      </select>
                    </label>
                    <label>
                      <div style={{ fontSize: 11.5, color: '#475569', marginBottom: 3 }}>{lang === 'vi' ? 'Khổ giấy & Hướng:' : 'Paper & Orientation:'}</div>
                      <div style={{ display: 'flex', gap: 4 }}>
                        <select className="cusc-select" style={{ flex: 1 }} value={printPaperSize} onChange={(e) => setPrintPaperSize(e.target.value as typeof printPaperSize)}>
                          <option value="A4">A4</option>
                          <option value="A3">A3</option>
                          <option value="Letter">Letter</option>
                          <option value="Legal">Legal</option>
                        </select>
                        <select className="cusc-select" style={{ flex: 1 }} value={printOrientation} onChange={(e) => setPrintOrientation(e.target.value as 'landscape' | 'portrait')}>
                          <option value="landscape">Landscape</option>
                          <option value="portrait">Portrait</option>
                        </select>
                      </div>
                    </label>
                  </div>
                </div>
              </div>
              <div className="cusc-dialog-ftr">
                <button className="cusc-btn" onClick={() => setShowPrintModal(false)}>{lang === 'vi' ? 'Hủy' : 'Cancel'}</button>
                <button className="cusc-btn" onClick={() => { setShowPrintModal(false); void executePrintOrPdf('pdf'); }}>PDF</button>
                <button className="cusc-btn primary" style={{ background: '#c43e1c', color: '#fff' }} onClick={() => { setShowPrintModal(false); void executePrintOrPdf('print', !selectedPrinter); }}>
                  🖨 {lang === 'vi' ? 'In ngay' : 'Print'}
                </button>
              </div>
            </div>
          </div>
        )}
      </div>
    );
  }
);
