import React from 'react';
import { EditorModule, HealthStats, LocalFileInfo } from '../types';
import { ExcelBadgeIcon, PdfBadgeIcon, PowerPointBadgeIcon, WordBadgeIcon } from '../icons/Office2024Icons';

interface BackstageHomeProps {
  health: HealthStats;
  recentFiles: LocalFileInfo[];
  onCreateDoc: (mod: EditorModule) => void;
  onOpenLocalFile: (file: File) => void;
  onPrintPdf: () => void;
}

export const BackstageHome: React.FC<BackstageHomeProps> = ({
  health,
  recentFiles,
  onCreateDoc,
  onOpenLocalFile,
  onPrintPdf,
}) => {
  return (
    <div className="cusc-home">
      <div style={{ maxWidth: 1120, margin: '0 auto' }}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 12 }}>
          <div>
            <h1 style={{ margin: 0, fontSize: 26, fontWeight: 700 }}>Hệ sinh thái CUSC Office 2024</h1>
            <p style={{ margin: '6px 0 0', color: '#555', fontSize: 13.5 }}>
              Nền tảng văn phòng hợp nhất (kiểu WPS Office) — Mở nhiều tab tài liệu trong 1 cửa sổ, xử lý cục bộ siêu nhẹ.
            </p>
          </div>
          <label className="cusc-btn primary" style={{ padding: '8px 14px', fontSize: 13 }}>
            Mở file từ Windows (.docx / .xlsx / .pptx)
            <input
              type="file"
              accept=".docx,.xlsx,.pptx"
              style={{ display: 'none' }}
              onChange={(e) => {
                const f = e.target.files?.[0];
                if (f) onOpenLocalFile(f);
              }}
            />
          </label>
        </div>

        <h3 style={{ margin: '22px 0 6px', fontSize: 14, color: '#333' }}>Các ứng dụng trong hệ sinh thái CUSC Office</h3>
        <div className="cusc-home-cards">
          <div className="cusc-home-card" onClick={() => onCreateDoc('word')}>
            <span className="cusc-phase-badge ready">Giai đoạn 1 · Hoàn thiện</span>
            <WordBadgeIcon size={34} />
            <div style={{ fontWeight: 700, fontSize: 16 }}>CUSC-Word</div>
            <div style={{ fontSize: 12.5, color: '#666' }}>
              Soạn thảo văn bản chuẩn MS Word 2024: Styles, Bảng, Ảnh, Header/Footer, Mục lục, Find &amp; Replace, .docx &amp; PDF.
            </div>
          </div>

          <div className="cusc-home-card" onClick={() => onCreateDoc('excel')}>
            <span className="cusc-phase-badge next">Giai đoạn 2</span>
            <ExcelBadgeIcon size={34} />
            <div style={{ fontWeight: 700, fontSize: 16 }}>CUSC-Excel</div>
            <div style={{ fontSize: 12.5, color: '#666' }}>
              Bảng tính nhanh, công thức SUM/AVG/MIN/MAX, đa sheet, mở/lưu .xlsx trực tiếp.
            </div>
          </div>

          <div className="cusc-home-card" onClick={() => onCreateDoc('powerpoint')}>
            <span className="cusc-phase-badge next">Giai đoạn 3</span>
            <PowerPointBadgeIcon size={34} />
            <div style={{ fontWeight: 700, fontSize: 16 }}>CUSC-PowerPoint</div>
            <div style={{ fontSize: 12.5, color: '#666' }}>
              Thiết kế slide 16:9, chọn theme, Speaker Notes, trình chiếu F5, xuất .pptx.
            </div>
          </div>

          <div className="cusc-home-card" onClick={onPrintPdf}>
            <span className="cusc-phase-badge ready">Tích hợp sẵn</span>
            <PdfBadgeIcon size={34} />
            <div style={{ fontWeight: 700, fontSize: 16 }}>CUSC-PDF</div>
            <div style={{ fontSize: 12.5, color: '#666' }}>
              Xuất và in tài liệu sang PDF chuẩn A4/Landscape ngay lập tức không cần server chuyển đổi.
            </div>
          </div>
        </div>

        <div
          style={{
            marginTop: 24,
            display: 'grid',
            gridTemplateColumns: 'repeat(auto-fit, minmax(320px, 1fr))',
            gap: 16,
          }}
        >
          <div style={{ background: '#fff', border: '1px solid #e0e0e0', borderRadius: 10, padding: 18 }}>
            <div style={{ fontWeight: 700, fontSize: 14, marginBottom: 8 }}>Tài liệu cục bộ (Documents\CUSC-Office)</div>
            {recentFiles.length === 0 ? (
              <div style={{ fontSize: 12.5, color: '#777' }}>
                Chưa có file trong thư mục workspace hoặc đang chạy chế độ Standalone.
              </div>
            ) : (
              <ul style={{ margin: 0, paddingLeft: 18, fontSize: 12.5, lineHeight: 1.8 }}>
                {recentFiles.slice(0, 6).map((f) => (
                  <li key={f.name}>
                    <strong>{f.name}</strong> ({Math.round(f.sizeBytes / 1024)} KB)
                  </li>
                ))}
              </ul>
            )}
          </div>

          <div style={{ background: '#fff', border: '1px solid #e0e0e0', borderRadius: 10, padding: 18 }}>
            <div style={{ fontWeight: 700, fontSize: 14, marginBottom: 8 }}>Resource Guard (Hạn chế RAM &amp; CPU)</div>
            <div style={{ fontSize: 12.5, color: '#333', lineHeight: 1.7 }}>
              <div>
                <strong>Chế độ:</strong> {health.mode}
              </div>
              <div>
                <strong>Bridge RAM:</strong> {health.bridgeOnline ? `${health.rssMB} MB RSS` : 'Standalone (<60 MB)'}
              </div>
              <div>
                <strong>Đã loại bỏ:</strong> PostgreSQL, RabbitMQ, Redis, SpellChecker Daemon, 11 Plugin thừa.
              </div>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};
