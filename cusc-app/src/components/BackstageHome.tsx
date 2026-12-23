import React from 'react';
import { AppModule, HealthStats } from '../types';
import { ExcelBadgeIcon, PowerPointBadgeIcon, WordBadgeIcon } from '../icons/Office2024Icons';

interface BackstageHomeProps {
  health: HealthStats;
  onSelectModule: (mod: Exclude<AppModule, 'home'>) => void;
  onOpenLocalFile: (file: File) => void;
}

export const BackstageHome: React.FC<BackstageHomeProps> = ({ health, onSelectModule, onOpenLocalFile }) => {
  return (
    <div className="cusc-home">
      <div style={{ maxWidth: 1080, margin: '0 auto' }}>
        <h1 style={{ margin: 0, fontSize: 26, fontWeight: 700 }}>CUSC-OFFICE 2024</h1>
        <p style={{ margin: '6px 0 20px', color: '#555', fontSize: 14 }}>
          Bộ công cụ văn phòng hợp nhất (Word · Excel · PowerPoint) — Tối ưu tốc độ & tài nguyên từ nền tảng OnlyOffice
          và triết lý xử lý trực tiếp của LibreOffice.
        </p>

        <h3 style={{ marginBottom: 8, fontSize: 14, color: '#444' }}>Tạo tài liệu mới (Microsoft Office 2024 Workflow)</h3>
        <div className="cusc-home-cards">
          <div className="cusc-home-card" onClick={() => onSelectModule('word')}>
            <WordBadgeIcon size={32} />
            <div style={{ fontWeight: 700, fontSize: 16 }}>CUSC Word (.docx)</div>
            <div style={{ fontSize: 12.5, color: '#666' }}>Soạn thảo văn bản A4, mở/lưu .docx trực tiếp, xuất PDF.</div>
          </div>
          <div className="cusc-home-card" onClick={() => onSelectModule('excel')}>
            <ExcelBadgeIcon size={32} />
            <div style={{ fontWeight: 700, fontSize: 16 }}>CUSC Excel (.xlsx)</div>
            <div style={{ fontSize: 12.5, color: '#666' }}>Bảng tính nhanh, công thức SUM/AVG/MIN/MAX, mở/lưu .xlsx.</div>
          </div>
          <div className="cusc-home-card" onClick={() => onSelectModule('powerpoint')}>
            <PowerPointBadgeIcon size={32} />
            <div style={{ fontWeight: 700, fontSize: 16 }}>CUSC PowerPoint (.pptx)</div>
            <div style={{ fontSize: 12.5, color: '#666' }}>Thiết kế slide 16:9, trình chiếu F5 tức thì, mở/lưu .pptx.</div>
          </div>
          <label className="cusc-home-card" style={{ borderStyle: 'dashed', borderColor: '#0f6cbd' }}>
            <div style={{ fontWeight: 700, fontSize: 16, color: '#0f6cbd' }}>Mở file từ máy tính</div>
            <div style={{ fontSize: 12.5, color: '#666' }}>Chọn file .docx, .xlsx hoặc .pptx từ ổ đĩa Windows.</div>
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

        <div
          style={{
            marginTop: 28,
            background: '#ffffff',
            border: '1px solid #e0e0e0',
            borderRadius: 10,
            padding: 18,
          }}
        >
          <div style={{ fontWeight: 700, fontSize: 14, marginBottom: 8 }}>
            Giám sát tài nguyên & Tối ưu hiệu năng (Resource Guard)
          </div>
          <div style={{ display: 'flex', flexWrap: 'wrap', gap: 20, fontSize: 13, color: '#333' }}>
            <div>
              <strong>Chế độ:</strong> {health.mode}
            </div>
            <div>
              <strong>Bridge RAM (RSS):</strong> {health.bridgeOnline ? `${health.rssMB} MB` : 'Standalone Browser (<60 MB)'}
            </div>
            <div>
              <strong>Services đã cắt giảm:</strong> PostgreSQL, RabbitMQ, Redis, SpellChecker Daemon, 11 Plugin thừa
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};
