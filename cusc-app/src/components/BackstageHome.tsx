import React from 'react';
import { EditorModule, HealthStats, Lang, LocalFileInfo } from '../types';
import { ExcelBadgeIcon, PdfBadgeIcon, PowerPointBadgeIcon, WordBadgeIcon } from '../icons/Office2024Icons';
import { createTranslator } from '../i18n/translations';

interface BackstageHomeProps {
  lang: Lang;
  health: HealthStats;
  recentFiles: LocalFileInfo[];
  onCreateDoc: (mod: EditorModule) => void;
  onOpenLocalFile: (file: File) => void;
  onPrintPdf: () => void;
}

export const BackstageHome: React.FC<BackstageHomeProps> = ({
  lang,
  health,
  recentFiles,
  onCreateDoc,
  onOpenLocalFile,
  onPrintPdf,
}) => {
  const t = createTranslator(lang);

  return (
    <div className="cusc-home">
      <div style={{ maxWidth: 1120, margin: '0 auto' }}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 12 }}>
          <div>
            <h1 style={{ margin: 0, fontSize: 26, fontWeight: 700 }}>{t('home.title')}</h1>
            <p style={{ margin: '6px 0 0', color: '#555', fontSize: 13.5 }}>{t('home.subtitle')}</p>
          </div>
          <label className="cusc-btn primary" style={{ padding: '8px 14px', fontSize: 13 }}>
            {t('home.openBtn')}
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

        <h3 style={{ margin: '22px 0 6px', fontSize: 14, color: '#333' }}>{t('home.appsTitle')}</h3>
        <div className="cusc-home-cards">
          <div className="cusc-home-card" onClick={() => onCreateDoc('word')}>
            <span className="cusc-phase-badge ready">{t('home.phase1')}</span>
            <WordBadgeIcon size={36} />
            <div style={{ fontWeight: 700, fontSize: 16 }}>CUSC-Word</div>
            <div style={{ fontSize: 12.5, color: '#666' }}>{t('home.wordDesc')}</div>
          </div>

          <div className="cusc-home-card" onClick={() => onCreateDoc('excel')}>
            <span className="cusc-phase-badge ready">{lang === 'vi' ? 'Giai đoạn 2 · Hoàn thiện' : 'Phase 2 · Complete'}</span>
            <ExcelBadgeIcon size={36} />
            <div style={{ fontWeight: 700, fontSize: 16 }}>CUSC-Excel</div>
            <div style={{ fontSize: 12.5, color: '#666' }}>{t('home.excelDesc')}</div>
          </div>

          <div className="cusc-home-card" onClick={() => onCreateDoc('powerpoint')}>
            <span className="cusc-phase-badge next">{t('home.phase3')}</span>
            <PowerPointBadgeIcon size={36} />
            <div style={{ fontWeight: 700, fontSize: 16 }}>CUSC-PowerPoint</div>
            <div style={{ fontSize: 12.5, color: '#666' }}>{t('home.pptDesc')}</div>
          </div>

          <div className="cusc-home-card" onClick={onPrintPdf}>
            <span className="cusc-phase-badge ready">{t('home.builtIn')}</span>
            <PdfBadgeIcon size={36} />
            <div style={{ fontWeight: 700, fontSize: 16 }}>CUSC-PDF</div>
            <div style={{ fontSize: 12.5, color: '#666' }}>{t('home.pdfDesc')}</div>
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
            <div style={{ fontWeight: 700, fontSize: 14, marginBottom: 8 }}>{t('home.recentTitle')}</div>
            {recentFiles.length === 0 ? (
              <div style={{ fontSize: 12.5, color: '#777' }}>{t('home.recentEmpty')}</div>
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
            <div style={{ fontWeight: 700, fontSize: 14, marginBottom: 8 }}>{t('home.resourceTitle')}</div>
            <div style={{ fontSize: 12.5, color: '#333', lineHeight: 1.7 }}>
              <div>
                <strong>{t('home.mode')}:</strong> {health.mode}
              </div>
              <div>
                <strong>Bridge RAM:</strong> {health.bridgeOnline ? `${health.rssMB} MB RSS` : 'Standalone (<60 MB)'}
              </div>
              <div>
                <strong>{t('home.removed')}:</strong> PostgreSQL, RabbitMQ, Redis, SpellChecker Daemon, 11 Plugins.
              </div>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};
