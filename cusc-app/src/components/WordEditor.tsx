import React, { useEffect, useImperativeHandle, useRef, useState } from 'react';
import mammoth from 'mammoth';
import { Document, HeadingLevel, Packer, Paragraph, TextRun } from 'docx';

export interface WordEditorHandle {
  execCommand: (cmd: string, value?: string) => void;
  openDocxFile: (file: File) => Promise<void>;
}

interface WordEditorProps {
  docTitle: string;
  onStatsChange: (stats: string) => void;
}

export const WordEditor = React.forwardRef<WordEditorHandle, WordEditorProps>(({ docTitle, onStatsChange }, ref) => {
  const editorRef = useRef<HTMLDivElement>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const [zoom, setZoom] = useState(100);

  const updateStats = () => {
    const text = editorRef.current?.innerText || '';
    const words = text.trim() ? text.trim().split(/\s+/).length : 0;
    onStatsChange(`Pages: 1 | Words: ${words} | Zoom: ${zoom}% | Direct Local Engine`);
  };

  useEffect(() => {
    updateStats();
  }, [zoom]);

  const exportDocx = async () => {
    const text = editorRef.current?.innerText || '';
    const lines = text.split('\n');
    const doc = new Document({
      sections: [
        {
          children: lines.map((line, idx) =>
            new Paragraph({
              heading: idx === 0 && line.trim().length > 0 ? HeadingLevel.HEADING_1 : undefined,
              children: [new TextRun(line)],
            })
          ),
        },
      ],
    });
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
      updateStats();
    }
  };

  useImperativeHandle(ref, () => ({
    openDocxFile,
    execCommand: (cmd: string, value?: string) => {
      if (cmd === 'saveDocx') {
        void exportDocx();
        return;
      }
      if (cmd === 'exportPdf') {
        window.print();
        return;
      }
      if (cmd === 'openFile') {
        fileInputRef.current?.click();
        return;
      }
      if (cmd === 'zoom' && value) {
        setZoom(Number(value));
        return;
      }
      if (cmd === 'insertTable') {
        const html =
          '<table><tr><th>Column 1</th><th>Column 2</th><th>Column 3</th></tr><tr><td>Data 1</td><td>Data 2</td><td>Data 3</td></tr><tr><td>Data 4</td><td>Data 5</td><td>Data 6</td></tr></table><p></p>';
        document.execCommand('insertHTML', false, html);
        updateStats();
        return;
      }
      if (cmd !== 'noop') {
        editorRef.current?.focus();
        document.execCommand(cmd, false, value);
        updateStats();
      }
    },
  }));

  return (
    <div className="cusc-word-scroll">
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
      <div
        ref={editorRef}
        className="cusc-word-page"
        contentEditable
        suppressContentEditableWarning
        onInput={updateStats}
        style={{ transform: `scale(${zoom / 100})` }}
      >
        <h1>CUSC-OFFICE Document</h1>
        <p>
          Chào mừng bạn đến với <strong>CUSC-OFFICE</strong> — trình soạn thảo văn bản siêu nhẹ với giao diện và quy trình
          chuẩn <strong>Microsoft Office 2024</strong>.
        </p>
        <p>
          Kiến trúc đã được tối ưu bằng cách loại bỏ các service nền nặng của OnlyOffice DocumentServer (PostgreSQL,
          RabbitMQ, Redis, các plugin dư thừa) và xử lý trực tiếp tập tin <code>.docx</code> tại máy theo triết lý
          nhanh gọn của LibreOffice.
        </p>
      </div>
    </div>
  );
});
