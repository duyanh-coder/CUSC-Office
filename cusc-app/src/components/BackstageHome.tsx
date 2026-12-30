import React, { useState } from 'react';
import { EditorModule, HealthStats, Lang, LocalFileInfo } from '../types';
import { ExcelBadgeIcon, FluentIcon, PdfBadgeIcon, PowerPointBadgeIcon, WordBadgeIcon } from '../icons/Office2024Icons';
import { createTranslator } from '../i18n/translations';

interface BackstageHomeProps {
  lang: Lang;
  health: HealthStats;
  recentFiles: LocalFileInfo[];
  onCreateDoc: (mod: EditorModule) => void;
  onCreateWithTemplate?: (mod: EditorModule, title?: string, initialHtml?: string) => void;
  onOpenLocalFile: (file: File) => void;
  onPrintPdf: () => void;
}

type HomeSection = 'word' | 'excel' | 'powerpoint' | 'pdf';

export const BackstageHome: React.FC<BackstageHomeProps> = ({
  lang,
  recentFiles,
  onCreateDoc,
  onCreateWithTemplate,
  onOpenLocalFile,
  onPrintPdf,
}) => {
  const t = createTranslator(lang);
  const [selectedApp, setSelectedApp] = useState<HomeSection>('word');

  const apps: { id: HomeSection; name: string; accent: string; desc: string; accept: string; icon: React.ReactNode }[] = [
    {
      id: 'word',
      name: 'CUSC-Word',
      accent: '#185abd',
      desc: t('home.wordDesc'),
      accept: '.docx',
      icon: <WordBadgeIcon size={26} />,
    },
    {
      id: 'excel',
      name: 'CUSC-Excel',
      accent: '#107c41',
      desc: t('home.excelDesc'),
      accept: '.xlsx,.xls,.csv',
      icon: <ExcelBadgeIcon size={26} />,
    },
    {
      id: 'powerpoint',
      name: 'CUSC-PowerPoint',
      accent: '#c43e1c',
      desc: t('home.pptDesc'),
      accept: '.pptx',
      icon: <PowerPointBadgeIcon size={26} />,
    },
    {
      id: 'pdf',
      name: 'CUSC-PDF',
      accent: '#d13438',
      desc: t('home.pdfDesc'),
      accept: '.docx,.xlsx,.pptx',
      icon: <PdfBadgeIcon size={26} />,
    },
  ];

  const activeMeta = apps.find((a) => a.id === selectedApp) || apps[0];

  const wordTemplates = [
    {
      id: 'blank',
      title: lang === 'vi' ? 'Tài liệu trống (Blank)' : 'Blank Document',
      desc: lang === 'vi' ? 'Trang trắng khổ A4 chuẩn.' : 'Clean A4 blank document.',
      html: undefined,
    },
    {
      id: 'minutes',
      title: lang === 'vi' ? 'Biên bản cuộc họp' : 'Meeting Minutes',
      desc: lang === 'vi' ? 'Thành phần, nội dung, phân công.' : 'Agenda, attendees & action items.',
      html: `<h1 style="text-align:center;">BIÊN BẢN CUỘC HỌP</h1><p><strong>Thời gian:</strong> ${new Date().toLocaleString('vi-VN')}</p><p><strong>Thành phần tham dự:</strong> ...</p><h2>1. Nội dung cuộc họp</h2><p>Chi tiết thảo luận...</p><h2>2. Kết luận &amp; Phân công</h2><table><tr><th>STT</th><th>Nội dung công việc</th><th>Người phụ trách</th><th>Hạn hoàn thành</th></tr><tr><td>1</td><td>...</td><td>...</td><td>...</td></tr></table>`,
    },
    {
      id: 'report',
      title: lang === 'vi' ? 'Báo cáo tổng hợp' : 'Project Report',
      desc: lang === 'vi' ? 'Tóm tắt, bảng tiến độ, kiến nghị.' : 'Summary, milestones & recommendations.',
      html: `<h1>BÁO CÁO TỔNG HỢP</h1><p><em>Người lập: ... | Ngày: ${new Date().toLocaleDateString('vi-VN')}</em></p><h2>1. Tóm tắt kết quả</h2><p>Nhập nội dung tóm tắt...</p><h2>2. Bảng tiến độ thực hiện</h2><table><tr><th>Hạng mục</th><th>Trạng thái</th><th>Ghi chú</th></tr><tr><td>Giai đoạn 1</td><td>Hoàn thành</td><td>Đạt yêu cầu</td></tr></table><h2>3. Đề xuất &amp; Kiến nghị</h2><p>...</p>`,
    },
    {
      id: 'cv',
      title: lang === 'vi' ? 'Hồ sơ năng lực (CV)' : 'Resume / CV',
      desc: lang === 'vi' ? 'Bố cục kinh nghiệm, kỹ năng.' : 'Structured experience & skills.',
      html: `<h1>HỌ VÀ TÊN</h1><p>Email: example@cusc.vn | SĐT: 09xx.xxx.xxx | Địa chỉ: Cần Thơ</p><h2>Mục tiêu nghề nghiệp</h2><p>...</p><h2>Kinh nghiệm làm việc</h2><p><strong>Chức danh — Công ty</strong> (2022 - Nay)</p><h2>Học vấn &amp; Kỹ năng</h2><p>...</p>`,
    },
  ];

  const excelTemplates = [
    { id: 'blank', title: lang === 'vi' ? 'Bảng tính trống (Blank)' : 'Blank Workbook', desc: lang === 'vi' ? 'Tạo bảng tính .xlsx mới.' : 'Start a new spreadsheet.' },
    { id: 'invoice', title: lang === 'vi' ? 'Bảng kê & Hóa đơn' : 'Sales & Invoice', desc: lang === 'vi' ? 'Số lượng, đơn giá, thành tiền.' : 'Quantities, prices & totals.' },
    { id: 'budget', title: lang === 'vi' ? 'Quản lý ngân sách' : 'Monthly Budget', desc: lang === 'vi' ? 'Theo dõi thu chi hàng tháng.' : 'Track income & expenses.' },
    { id: 'attendance', title: lang === 'vi' ? 'Bảng chấm công' : 'Attendance Sheet', desc: lang === 'vi' ? 'Theo dõi ngày công nhân sự.' : 'Daily employee attendance.' },
  ];

  const pptTemplates = [
    { id: 'blank', title: lang === 'vi' ? 'Trình chiếu trống (Blank)' : 'Blank Presentation', desc: lang === 'vi' ? 'Tạo slide 16:9 mới.' : 'Start a new 16:9 deck.' },
    { id: 'pitch', title: lang === 'vi' ? 'Giới thiệu dự án' : 'Business Pitch', desc: lang === 'vi' ? 'Mục tiêu, giải pháp, lộ trình.' : 'Problem, solution & roadmap.' },
    { id: 'review', title: lang === 'vi' ? 'Báo cáo định kỳ' : 'Quarterly Review', desc: lang === 'vi' ? 'Tổng hợp KPI & kế hoạch.' : 'KPI highlights & next steps.' },
    { id: 'training', title: lang === 'vi' ? 'Bài giảng đào tạo' : 'Training Deck', desc: lang === 'vi' ? 'Nội dung bài học & thực hành.' : 'Lesson outline & exercises.' },
  ];

  const filteredRecent = recentFiles.filter((f) => {
    const ext = f.name.split('.').pop()?.toLowerCase() || '';
    if (selectedApp === 'word') return ext === 'docx' || ext === 'doc';
    if (selectedApp === 'excel') return ext === 'xlsx' || ext === 'xls' || ext === 'csv';
    if (selectedApp === 'powerpoint') return ext === 'pptx' || ext === 'ppt';
    return true;
  });

  const handleLaunchNew = (title?: string, html?: string) => {
    if (selectedApp === 'pdf') {
      onPrintPdf();
      return;
    }
    if (onCreateWithTemplate) {
      onCreateWithTemplate(selectedApp, title, html);
    } else {
      onCreateDoc(selectedApp);
    }
  };

  return (
    <div className="cusc-home">
      {/* Left Sidebar: Applications */}
      <aside className="cusc-home-sidebar">
        <div style={{ padding: '4px 10px 12px', borderBottom: '1px solid #f1f5f9', marginBottom: 6 }}>
          <div style={{ fontSize: 16, fontWeight: 800, color: '#0f172a' }}>{t('home.title')}</div>
          <div style={{ fontSize: 11.5, color: '#64748b', marginTop: 2 }}>{t('home.subtitle')}</div>
        </div>
        {apps.map((app) => {
          const isActive = selectedApp === app.id;
          return (
            <button
              key={app.id}
              type="button"
              className={`cusc-home-nav-item ${isActive ? 'active' : ''}`}
              style={isActive ? { borderLeftColor: app.accent } : undefined}
              onClick={() => setSelectedApp(app.id)}
            >
              {app.icon}
              <span>{app.name}</span>
            </button>
          );
        })}

        <div style={{ marginTop: 'auto', paddingTop: 12, borderTop: '1px solid #f1f5f9' }}>
          <label className="cusc-btn" style={{ width: '100%', justifyContent: 'center', border: '1px solid #cbd5e1', padding: '8px 10px', borderRadius: 7 }}>
            <FluentIcon name="open" size={16} />
            <span>{lang === 'vi' ? 'Mở tệp từ máy...' : 'Open from PC...'}</span>
            <input
              type="file"
              accept=".docx,.xlsx,.xls,.csv,.pptx"
              style={{ display: 'none' }}
              onChange={(e) => {
                const f = e.target.files?.[0];
                if (f) onOpenLocalFile(f);
              }}
            />
          </label>
        </div>
      </aside>

      {/* Right Main Area: Open, New Blank, Templates & Recent for selected app */}
      <section className="cusc-home-main">
        <div style={{ maxWidth: 980 }}>
          {/* App Header + Quick Open / New Blank */}
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 12, paddingBottom: 16, borderBottom: '1px solid #e2e8f0' }}>
            <div style={{ display: 'flex', alignItems: 'center', gap: 12 }}>
              {activeMeta.icon}
              <div>
                <h2 style={{ margin: 0, fontSize: 21, fontWeight: 700, color: '#0f172a' }}>{activeMeta.name}</h2>
                <div style={{ fontSize: 12.5, color: '#64748b', marginTop: 2 }}>{activeMeta.desc}</div>
              </div>
            </div>
            <div style={{ display: 'flex', gap: 8 }}>
              <label className="cusc-btn" style={{ border: '1px solid #cbd5e1', background: '#fff', padding: '7px 14px', borderRadius: 7 }}>
                <FluentIcon name="open" size={15} />
                <span>{lang === 'vi' ? `Mở (${activeMeta.accept})` : `Open (${activeMeta.accept})`}</span>
                <input
                  type="file"
                  accept={activeMeta.accept}
                  style={{ display: 'none' }}
                  onChange={(e) => {
                    const f = e.target.files?.[0];
                    if (f) onOpenLocalFile(f);
                  }}
                />
              </label>
              <button
                type="button"
                className="cusc-btn primary"
                style={{ background: activeMeta.accent, color: '#fff', padding: '7px 16px', borderRadius: 7 }}
                onClick={() => handleLaunchNew()}
              >
                <FluentIcon name="plus" size={15} />
                <span>{selectedApp === 'pdf' ? (lang === 'vi' ? 'Xuất / In PDF' : 'Export / Print PDF') : (lang === 'vi' ? 'Tạo mới (New Blank)' : 'New Blank')}</span>
              </button>
            </div>
          </div>

          {/* New Blank & Suggested Templates */}
          <h3 style={{ margin: '20px 0 4px', fontSize: 13.5, fontWeight: 700, color: '#334155' }}>
            {lang === 'vi' ? 'Tạo mới & Mẫu gợi ý (Templates)' : 'New & Suggested Templates'}
          </h3>
          <div className="cusc-home-tpl-grid">
            {selectedApp === 'word' &&
              wordTemplates.map((tpl) => (
                <button key={tpl.id} type="button" className="cusc-home-tpl-card" onClick={() => handleLaunchNew(undefined, tpl.html)}>
                  <div className="cusc-home-tpl-thumb">
                    <WordBadgeIcon size={32} />
                  </div>
                  <div style={{ fontWeight: 700, fontSize: 13, color: '#0f172a' }}>{tpl.title}</div>
                  <div style={{ fontSize: 11.5, color: '#64748b' }}>{tpl.desc}</div>
                </button>
              ))}
            {selectedApp === 'excel' &&
              excelTemplates.map((tpl) => (
                <button key={tpl.id} type="button" className="cusc-home-tpl-card" onClick={() => handleLaunchNew(tpl.id === 'blank' ? undefined : `${tpl.title}.xlsx`)}>
                  <div className="cusc-home-tpl-thumb">
                    <ExcelBadgeIcon size={32} />
                  </div>
                  <div style={{ fontWeight: 700, fontSize: 13, color: '#0f172a' }}>{tpl.title}</div>
                  <div style={{ fontSize: 11.5, color: '#64748b' }}>{tpl.desc}</div>
                </button>
              ))}
            {selectedApp === 'powerpoint' &&
              pptTemplates.map((tpl) => (
                <button key={tpl.id} type="button" className="cusc-home-tpl-card" onClick={() => handleLaunchNew(tpl.id === 'blank' ? undefined : `${tpl.title}.pptx`)}>
                  <div className="cusc-home-tpl-thumb">
                    <PowerPointBadgeIcon size={32} />
                  </div>
                  <div style={{ fontWeight: 700, fontSize: 13, color: '#0f172a' }}>{tpl.title}</div>
                  <div style={{ fontSize: 11.5, color: '#64748b' }}>{tpl.desc}</div>
                </button>
              ))}
            {selectedApp === 'pdf' && (
              <button type="button" className="cusc-home-tpl-card" onClick={onPrintPdf}>
                <div className="cusc-home-tpl-thumb">
                  <PdfBadgeIcon size={32} />
                </div>
                <div style={{ fontWeight: 700, fontSize: 13, color: '#0f172a' }}>{lang === 'vi' ? 'Xuất & In PDF' : 'Export & Print PDF'}</div>
                <div style={{ fontSize: 11.5, color: '#64748b' }}>{t('home.pdfDesc')}</div>
              </button>
            )}
          </div>

          {/* Recent Documents for selected app */}
          <div style={{ marginTop: 22, background: '#ffffff', border: '1px solid #e2e8f0', borderRadius: 10, padding: 18 }}>
            <div style={{ fontWeight: 700, fontSize: 13.5, color: '#0f172a', marginBottom: 8 }}>
              {t('home.recentTitle')} — {activeMeta.name}
            </div>
            {filteredRecent.length === 0 ? (
              <div style={{ fontSize: 12.5, color: '#64748b' }}>{t('home.recentEmpty')}</div>
            ) : (
              <ul style={{ margin: 0, paddingLeft: 18, fontSize: 12.5, lineHeight: 1.9 }}>
                {filteredRecent.slice(0, 10).map((f) => (
                  <li key={f.name}>
                    <strong>{f.name}</strong> <span style={{ color: '#64748b' }}>({Math.round(f.sizeBytes / 1024)} KB)</span>
                  </li>
                ))}
              </ul>
            )}
          </div>
        </div>
      </section>
    </div>
  );
};
