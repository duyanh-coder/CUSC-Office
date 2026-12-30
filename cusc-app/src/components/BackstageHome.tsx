import React, { useState } from 'react';
import { EditorModule, HealthStats, Lang, LocalFileInfo, SheetCell, SlideItem } from '../types';
import { ExcelBadgeIcon, FluentIcon, PdfBadgeIcon, PowerPointBadgeIcon, WordBadgeIcon } from '../icons/Office2024Icons';
import { createTranslator } from '../i18n/translations';

interface BackstageHomeProps {
  lang: Lang;
  health: HealthStats;
  recentFiles: LocalFileInfo[];
  onCreateDoc: (mod: EditorModule) => void;
  onCreateWithTemplate?: (
    mod: EditorModule,
    title?: string,
    data?: { html?: string; cells?: Record<string, SheetCell>; slides?: SlideItem[] }
  ) => void;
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

  const excelTemplates: { id: string; title: string; desc: string; cells: Record<string, SheetCell> }[] = [
    {
      id: 'blank',
      title: lang === 'vi' ? 'Bảng tính trống (Blank)' : 'Blank Workbook',
      desc: lang === 'vi' ? 'Tạo bảng tính .xlsx trống.' : 'Start a clean blank spreadsheet.',
      cells: {},
    },
    {
      id: 'invoice',
      title: lang === 'vi' ? 'Bảng kê & Hóa đơn' : 'Sales & Invoice',
      desc: lang === 'vi' ? 'Số lượng, đơn giá, thành tiền.' : 'Quantities, prices & totals.',
      cells: {
        A1: { raw: 'Hạng mục / Sản phẩm', bold: true, bg: '#107c41', color: '#ffffff' },
        B1: { raw: 'Số lượng', bold: true, align: 'right', bg: '#107c41', color: '#ffffff' },
        C1: { raw: 'Đơn giá', bold: true, align: 'right', bg: '#107c41', color: '#ffffff' },
        D1: { raw: 'Thành tiền', bold: true, align: 'right', bg: '#107c41', color: '#ffffff' },
        A2: { raw: 'Sản phẩm A' },
        B2: { raw: '10', align: 'right' },
        C2: { raw: '150000', align: 'right', numberFormat: 'currency' },
        D2: { raw: '=B2*C2', align: 'right', numberFormat: 'currency' },
        A3: { raw: 'Sản phẩm B' },
        B3: { raw: '5', align: 'right' },
        C3: { raw: '200000', align: 'right', numberFormat: 'currency' },
        D3: { raw: '=B3*C3', align: 'right', numberFormat: 'currency' },
        A4: { raw: 'Tổng cộng', bold: true, bg: '#e6f4ec' },
        D4: { raw: '=SUM(D2:D3)', bold: true, align: 'right', numberFormat: 'currency', bg: '#e6f4ec' },
      },
    },
    {
      id: 'budget',
      title: lang === 'vi' ? 'Quản lý ngân sách' : 'Monthly Budget',
      desc: lang === 'vi' ? 'Theo dõi thu chi hàng tháng.' : 'Track income & expenses.',
      cells: {
        A1: { raw: 'Khoản mục chi tiêu', bold: true, bg: '#107c41', color: '#ffffff' },
        B1: { raw: 'Dự kiến', bold: true, align: 'right', bg: '#107c41', color: '#ffffff' },
        C1: { raw: 'Thực tế', bold: true, align: 'right', bg: '#107c41', color: '#ffffff' },
        D1: { raw: 'Chênh lệch', bold: true, align: 'right', bg: '#107c41', color: '#ffffff' },
        A2: { raw: 'Vận hành & Hạ tầng' },
        B2: { raw: '12000000', align: 'right', numberFormat: 'currency' },
        C2: { raw: '10500000', align: 'right', numberFormat: 'currency' },
        D2: { raw: '=B2-C2', align: 'right', numberFormat: 'currency' },
        A3: { raw: 'Nhân sự & Đào tạo' },
        B3: { raw: '25000000', align: 'right', numberFormat: 'currency' },
        C3: { raw: '24000000', align: 'right', numberFormat: 'currency' },
        D3: { raw: '=B3-C3', align: 'right', numberFormat: 'currency' },
        A4: { raw: 'Tổng cộng', bold: true, bg: '#e6f4ec' },
        B4: { raw: '=SUM(B2:B3)', bold: true, align: 'right', numberFormat: 'currency', bg: '#e6f4ec' },
        C4: { raw: '=SUM(C2:C3)', bold: true, align: 'right', numberFormat: 'currency', bg: '#e6f4ec' },
        D4: { raw: '=SUM(D2:D3)', bold: true, align: 'right', numberFormat: 'currency', bg: '#e6f4ec' },
      },
    },
    {
      id: 'attendance',
      title: lang === 'vi' ? 'Bảng chấm công' : 'Attendance Sheet',
      desc: lang === 'vi' ? 'Theo dõi ngày công nhân sự.' : 'Daily employee attendance.',
      cells: {
        A1: { raw: 'Họ và tên', bold: true, bg: '#107c41', color: '#ffffff' },
        B1: { raw: 'T2', bold: true, align: 'center', bg: '#107c41', color: '#ffffff' },
        C1: { raw: 'T3', bold: true, align: 'center', bg: '#107c41', color: '#ffffff' },
        D1: { raw: 'T4', bold: true, align: 'center', bg: '#107c41', color: '#ffffff' },
        E1: { raw: 'T5', bold: true, align: 'center', bg: '#107c41', color: '#ffffff' },
        F1: { raw: 'T6', bold: true, align: 'center', bg: '#107c41', color: '#ffffff' },
        G1: { raw: 'Tổng công', bold: true, align: 'right', bg: '#107c41', color: '#ffffff' },
        A2: { raw: 'Nguyễn Văn A' },
        B2: { raw: 'X', align: 'center' },
        C2: { raw: 'X', align: 'center' },
        D2: { raw: 'X', align: 'center' },
        E2: { raw: 'X', align: 'center' },
        F2: { raw: 'X', align: 'center' },
        G2: { raw: '=COUNTA(B2:F2)', bold: true, align: 'right' },
        A3: { raw: 'Trần Thị B' },
        B3: { raw: 'X', align: 'center' },
        C3: { raw: 'X', align: 'center' },
        D3: { raw: 'X', align: 'center' },
        E3: { raw: 'X', align: 'center' },
        G3: { raw: '=COUNTA(B3:F3)', bold: true, align: 'right' },
      },
    },
  ];

  const pptTemplates: { id: string; title: string; desc: string; slides: SlideItem[] }[] = [
    {
      id: 'blank',
      title: lang === 'vi' ? 'Trình chiếu trống (Blank)' : 'Blank Presentation',
      desc: lang === 'vi' ? 'Tạo slide 16:9 trống.' : 'Start a clean blank deck.',
      slides: [
        { id: '1', title: 'Tiêu đề bài trình chiếu', subtitle: 'Nhấp để nhập tiêu đề phụ', body: '', notes: '', theme: 'light', layout: 'title' },
      ],
    },
    {
      id: 'pitch',
      title: lang === 'vi' ? 'Giới thiệu dự án' : 'Business Pitch',
      desc: lang === 'vi' ? 'Mục tiêu, giải pháp, lộ trình.' : 'Problem, solution & roadmap.',
      slides: [
        { id: '1', title: 'ĐỀ ÁN PHÁT TRIỂN SẢN PHẨM', subtitle: 'Giải pháp tối ưu & Lộ trình triển khai', body: '• Đơn vị thực hiện: CUSC\n• Năm 2026', notes: '', theme: 'blue', layout: 'title' },
        { id: '2', title: '1. Vấn đề & Giải pháp', subtitle: 'Tổng quan thị trường', body: '• Thách thức hiện tại\n• Giải pháp đề xuất\n• Giá trị cốt lõi mang lại', notes: '', theme: 'light', layout: 'title-content' },
        { id: '3', title: '2. Lộ trình thực hiện', subtitle: 'Kế hoạch 3 giai đoạn', body: '• Giai đoạn 1: Khảo sát & Thiết kế\n• Giai đoạn 2: Triển khai\n• Giai đoạn 3: Vận hành & Mở rộng', notes: '', theme: 'light', layout: 'title-content' },
      ],
    },
    {
      id: 'review',
      title: lang === 'vi' ? 'Báo cáo định kỳ' : 'Quarterly Review',
      desc: lang === 'vi' ? 'Tổng hợp KPI & kế hoạch.' : 'KPI highlights & next steps.',
      slides: [
        { id: '1', title: 'BÁO CÁO KẾT QUẢ HOẠT ĐỘNG', subtitle: 'Tổng hợp chỉ số KPI định kỳ', body: '• Tăng trưởng doanh thu: +18%\n• Mức độ hài lòng: 95%', notes: '', theme: 'dark', layout: 'title' },
        { id: '2', title: 'Kết quả nổi bật', subtitle: 'Các chỉ tiêu chính', body: '• Hoàn thành 100% mục tiêu quý\n• Tối ưu chi phí vận hành 15%', notes: '', theme: 'light', layout: 'title-content' },
      ],
    },
    {
      id: 'training',
      title: lang === 'vi' ? 'Bài giảng đào tạo' : 'Training Deck',
      desc: lang === 'vi' ? 'Nội dung bài học & thực hành.' : 'Lesson outline & exercises.',
      slides: [
        { id: '1', title: 'BÀI GIẢNG CHUYÊN ĐỀ', subtitle: 'Giảng viên: ... | Khoa / Bộ môn', body: '• Mục tiêu học tập\n• Tài liệu tham khảo', notes: '', theme: 'blue', layout: 'title' },
        { id: '2', title: 'Nội dung chính', subtitle: 'Phần 1 — Kiến thức nền tảng', body: '1. Khái niệm cơ bản\n2. Ví dụ minh họa\n3. Bài tập thực hành', notes: '', theme: 'light', layout: 'title-content' },
      ],
    },
  ];

  const filteredRecent = recentFiles.filter((f) => {
    const ext = f.name.split('.').pop()?.toLowerCase() || '';
    if (selectedApp === 'word') return ext === 'docx' || ext === 'doc';
    if (selectedApp === 'excel') return ext === 'xlsx' || ext === 'xls' || ext === 'csv';
    if (selectedApp === 'powerpoint') return ext === 'pptx' || ext === 'ppt';
    return true;
  });

  const handleLaunchNew = (
    title?: string,
    data?: { html?: string; cells?: Record<string, SheetCell>; slides?: SlideItem[] }
  ) => {
    if (selectedApp === 'pdf') {
      onPrintPdf();
      return;
    }
    if (onCreateWithTemplate) {
      onCreateWithTemplate(selectedApp, title, data);
    } else {
      onCreateDoc(selectedApp);
    }
  };

  const renderTemplateThumb = (app: HomeSection, id: string) => {
    if (app === 'word') {
      const pageStyle: React.CSSProperties = {
        width: 66,
        height: 86,
        background: '#ffffff',
        border: '1px solid #cbd5e1',
        borderRadius: 3,
        boxShadow: '0 2px 6px rgba(15,23,42,0.08)',
        padding: 7,
        display: 'flex',
        flexDirection: 'column',
        gap: 4,
      };
      if (id === 'blank') return <div style={pageStyle} />;
      if (id === 'minutes') {
        return (
          <div style={pageStyle}>
            <div style={{ height: 5, width: '70%', margin: '0 auto', background: '#185abd', borderRadius: 2 }} />
            <div style={{ height: 2.5, width: '85%', background: '#cbd5e1', borderRadius: 1 }} />
            <div style={{ height: 2.5, width: '60%', background: '#e2e8f0', borderRadius: 1 }} />
            <div style={{ display: 'grid', gridTemplateColumns: 'repeat(3, 1fr)', gap: 2, marginTop: 3 }}>
              {Array.from({ length: 9 }).map((_, i) => (
                <div key={i} style={{ height: 5, background: i < 3 ? '#dbeafe' : '#f1f5f9', border: '1px solid #cbd5e1' }} />
              ))}
            </div>
          </div>
        );
      }
      if (id === 'report') {
        return (
          <div style={pageStyle}>
            <div style={{ height: 10, background: '#185abd', borderRadius: 2 }} />
            <div style={{ height: 3, width: '90%', background: '#94a3b8', borderRadius: 1 }} />
            <div style={{ height: 3, width: '75%', background: '#cbd5e1', borderRadius: 1 }} />
            <div style={{ display: 'flex', gap: 3, alignItems: 'flex-end', height: 22, marginTop: 'auto', padding: '0 4px', borderBottom: '1px solid #cbd5e1' }}>
              <div style={{ flex: 1, height: '55%', background: '#60a5fa' }} />
              <div style={{ flex: 1, height: '85%', background: '#2563eb' }} />
              <div style={{ flex: 1, height: '65%', background: '#93c5fd' }} />
            </div>
          </div>
        );
      }
      return (
        <div style={{ ...pageStyle, flexDirection: 'row', padding: 0, overflow: 'hidden' }}>
          <div style={{ width: 20, background: '#185abd', padding: 4, display: 'flex', flexDirection: 'column', alignItems: 'center', gap: 4 }}>
            <div style={{ width: 10, height: 10, borderRadius: '50%', background: '#ffffff' }} />
            <div style={{ width: '100%', height: 2, background: 'rgba(255,255,255,0.6)' }} />
            <div style={{ width: '80%', height: 2, background: 'rgba(255,255,255,0.4)' }} />
          </div>
          <div style={{ flex: 1, padding: 6, display: 'flex', flexDirection: 'column', gap: 4 }}>
            <div style={{ height: 4, width: '75%', background: '#334155', borderRadius: 1 }} />
            <div style={{ height: 2.5, width: '95%', background: '#cbd5e1' }} />
            <div style={{ height: 2.5, width: '85%', background: '#cbd5e1' }} />
            <div style={{ height: 2.5, width: '65%', background: '#e2e8f0' }} />
          </div>
        </div>
      );
    }

    if (app === 'excel') {
      const sheetStyle: React.CSSProperties = {
        width: 112,
        height: 78,
        background: '#ffffff',
        border: '1px solid #cbd5e1',
        borderRadius: 3,
        boxShadow: '0 2px 6px rgba(15,23,42,0.07)',
        overflow: 'hidden',
        display: 'flex',
        flexDirection: 'column',
      };
      if (id === 'blank') {
        return (
          <div style={sheetStyle}>
            <div style={{ height: 11, background: '#f1f5f9', borderBottom: '1px solid #cbd5e1', display: 'grid', gridTemplateColumns: '14px repeat(4, 1fr)' }}>
              <div style={{ borderRight: '1px solid #cbd5e1' }} />
              {['A', 'B', 'C', 'D'].map((col) => (
                <div key={col} style={{ fontSize: 6.5, color: '#64748b', textAlign: 'center', lineHeight: '11px', borderRight: '1px solid #e2e8f0' }}>{col}</div>
              ))}
            </div>
            <div style={{ flex: 1, display: 'grid', gridTemplateColumns: '14px repeat(4, 1fr)', gridTemplateRows: 'repeat(4, 1fr)' }}>
              {Array.from({ length: 20 }).map((_, i) => (
                <div key={i} style={{ borderRight: '1px solid #f1f5f9', borderBottom: '1px solid #f1f5f9', background: i % 5 === 0 ? '#f8fafc' : '#fff' }} />
              ))}
            </div>
          </div>
        );
      }
      if (id === 'invoice') {
        return (
          <div style={sheetStyle}>
            <div style={{ height: 12, background: '#107c41', display: 'flex', alignItems: 'center', padding: '0 6px', gap: 4 }}>
              <div style={{ width: 32, height: 3, background: '#fff', borderRadius: 1 }} />
            </div>
            <div style={{ flex: 1, padding: 5, display: 'grid', gridTemplateColumns: '2fr 1fr 1fr', gap: 2 }}>
              {Array.from({ length: 12 }).map((_, i) => (
                <div key={i} style={{ background: i < 3 ? '#dcfce7' : i >= 9 ? '#f1f5f9' : '#fff', border: '1px solid #e2e8f0', borderRadius: 1 }} />
              ))}
            </div>
          </div>
        );
      }
      if (id === 'budget') {
        return (
          <div style={sheetStyle}>
            <div style={{ height: 11, background: '#15803d', borderBottom: '1px solid #cbd5e1' }} />
            <div style={{ flex: 1, padding: 6, display: 'flex', gap: 6, alignItems: 'flex-end' }}>
              <div style={{ flex: 1, display: 'flex', flexDirection: 'column', gap: 3 }}>
                <div style={{ height: 4, background: '#dcfce7' }} />
                <div style={{ height: 4, background: '#bbf7d0' }} />
                <div style={{ height: 4, background: '#86efac' }} />
                <div style={{ height: 4, background: '#e2e8f0' }} />
              </div>
              <div style={{ width: 36, height: 42, display: 'flex', alignItems: 'flex-end', gap: 3 }}>
                <div style={{ flex: 1, height: '55%', background: '#22c55e' }} />
                <div style={{ flex: 1, height: '90%', background: '#107c41' }} />
                <div style={{ flex: 1, height: '70%', background: '#86efac' }} />
              </div>
            </div>
          </div>
        );
      }
      return (
        <div style={sheetStyle}>
          <div style={{ height: 11, background: '#107c41' }} />
          <div style={{ flex: 1, padding: 4, display: 'grid', gridTemplateColumns: '2fr repeat(5, 1fr)', gap: 2 }}>
            {Array.from({ length: 24 }).map((_, i) => (
              <div key={i} style={{ background: i % 6 === 0 ? '#f1f5f9' : i % 7 === 0 ? '#bbf7d0' : '#fff', border: '1px solid #e2e8f0' }} />
            ))}
          </div>
        </div>
      );
    }

    if (app === 'powerpoint') {
      const slideStyle: React.CSSProperties = {
        width: 124,
        height: 74,
        background: '#ffffff',
        border: '1px solid #cbd5e1',
        borderRadius: 4,
        boxShadow: '0 2px 6px rgba(15,23,42,0.08)',
        overflow: 'hidden',
        display: 'flex',
        flexDirection: 'column',
      };
      if (id === 'blank') return <div style={slideStyle} />;
      if (id === 'pitch') {
        return (
          <div style={slideStyle}>
            <div style={{ height: 22, background: '#c43e1c', padding: 6, display: 'flex', alignItems: 'center' }}>
              <div style={{ width: '65%', height: 4, background: '#fff', borderRadius: 2 }} />
            </div>
            <div style={{ flex: 1, padding: 6, display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 5 }}>
              <div style={{ background: '#fff7ed', border: '1px solid #fed7aa', borderRadius: 3 }} />
              <div style={{ background: '#f8fafc', border: '1px solid #e2e8f0', borderRadius: 3 }} />
            </div>
          </div>
        );
      }
      if (id === 'review') {
        return (
          <div style={{ ...slideStyle, padding: 7, gap: 5 }}>
            <div style={{ height: 5, width: '55%', background: '#c43e1c', borderRadius: 2 }} />
            <div style={{ flex: 1, display: 'grid', gridTemplateColumns: 'repeat(3, 1fr)', gap: 4 }}>
              <div style={{ background: '#fef2f2', border: '1px solid #fecaca', borderRadius: 3 }} />
              <div style={{ background: '#fff7ed', border: '1px solid #fed7aa', borderRadius: 3 }} />
              <div style={{ background: '#f0fdf4', border: '1px solid #bbf7d0', borderRadius: 3 }} />
            </div>
          </div>
        );
      }
      return (
        <div style={{ ...slideStyle, flexDirection: 'row' }}>
          <div style={{ width: 28, background: '#9a3412' }} />
          <div style={{ flex: 1, padding: 7, display: 'flex', flexDirection: 'column', gap: 4 }}>
            <div style={{ height: 5, width: '75%', background: '#1e293b', borderRadius: 2 }} />
            <div style={{ height: 3, width: '90%', background: '#cbd5e1' }} />
            <div style={{ height: 3, width: '80%', background: '#cbd5e1' }} />
            <div style={{ height: 3, width: '65%', background: '#e2e8f0' }} />
          </div>
        </div>
      );
    }

    return (
      <div style={{ width: 66, height: 86, background: '#fff', border: '1px solid #cbd5e1', borderRadius: 3, padding: 7, display: 'flex', flexDirection: 'column', gap: 4 }}>
        <div style={{ alignSelf: 'flex-end', background: '#d13438', color: '#fff', fontSize: 7, fontWeight: 800, padding: '1px 4px', borderRadius: 2 }}>PDF</div>
        <div style={{ height: 3, width: '90%', background: '#94a3b8' }} />
        <div style={{ height: 3, width: '75%', background: '#cbd5e1' }} />
        <div style={{ height: 3, width: '85%', background: '#e2e8f0' }} />
      </div>
    );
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
          const renderTemplateThumb = (app: HomeSection, id: string) => {
    if (app === 'word') {
      const pageStyle: React.CSSProperties = {
        width: 66,
        height: 86,
        background: '#ffffff',
        border: '1px solid #cbd5e1',
        borderRadius: 3,
        boxShadow: '0 2px 6px rgba(15,23,42,0.08)',
        padding: 7,
        display: 'flex',
        flexDirection: 'column',
        gap: 4,
      };
      if (id === 'blank') return <div style={pageStyle} />;
      if (id === 'minutes') {
        return (
          <div style={pageStyle}>
            <div style={{ height: 5, width: '70%', margin: '0 auto', background: '#185abd', borderRadius: 2 }} />
            <div style={{ height: 2.5, width: '85%', background: '#cbd5e1', borderRadius: 1 }} />
            <div style={{ height: 2.5, width: '60%', background: '#e2e8f0', borderRadius: 1 }} />
            <div style={{ display: 'grid', gridTemplateColumns: 'repeat(3, 1fr)', gap: 2, marginTop: 3 }}>
              {Array.from({ length: 9 }).map((_, i) => (
                <div key={i} style={{ height: 5, background: i < 3 ? '#dbeafe' : '#f1f5f9', border: '1px solid #cbd5e1' }} />
              ))}
            </div>
          </div>
        );
      }
      if (id === 'report') {
        return (
          <div style={pageStyle}>
            <div style={{ height: 10, background: '#185abd', borderRadius: 2 }} />
            <div style={{ height: 3, width: '90%', background: '#94a3b8', borderRadius: 1 }} />
            <div style={{ height: 3, width: '75%', background: '#cbd5e1', borderRadius: 1 }} />
            <div style={{ display: 'flex', gap: 3, alignItems: 'flex-end', height: 22, marginTop: 'auto', padding: '0 4px', borderBottom: '1px solid #cbd5e1' }}>
              <div style={{ flex: 1, height: '55%', background: '#60a5fa' }} />
              <div style={{ flex: 1, height: '85%', background: '#2563eb' }} />
              <div style={{ flex: 1, height: '65%', background: '#93c5fd' }} />
            </div>
          </div>
        );
      }
      return (
        <div style={{ ...pageStyle, flexDirection: 'row', padding: 0, overflow: 'hidden' }}>
          <div style={{ width: 20, background: '#185abd', padding: 4, display: 'flex', flexDirection: 'column', alignItems: 'center', gap: 4 }}>
            <div style={{ width: 10, height: 10, borderRadius: '50%', background: '#ffffff' }} />
            <div style={{ width: '100%', height: 2, background: 'rgba(255,255,255,0.6)' }} />
            <div style={{ width: '80%', height: 2, background: 'rgba(255,255,255,0.4)' }} />
          </div>
          <div style={{ flex: 1, padding: 6, display: 'flex', flexDirection: 'column', gap: 4 }}>
            <div style={{ height: 4, width: '75%', background: '#334155', borderRadius: 1 }} />
            <div style={{ height: 2.5, width: '95%', background: '#cbd5e1' }} />
            <div style={{ height: 2.5, width: '85%', background: '#cbd5e1' }} />
            <div style={{ height: 2.5, width: '65%', background: '#e2e8f0' }} />
          </div>
        </div>
      );
    }

    if (app === 'excel') {
      const sheetStyle: React.CSSProperties = {
        width: 112,
        height: 78,
        background: '#ffffff',
        border: '1px solid #cbd5e1',
        borderRadius: 3,
        boxShadow: '0 2px 6px rgba(15,23,42,0.07)',
        overflow: 'hidden',
        display: 'flex',
        flexDirection: 'column',
      };
      if (id === 'blank') {
        return (
          <div style={sheetStyle}>
            <div style={{ height: 11, background: '#f1f5f9', borderBottom: '1px solid #cbd5e1', display: 'grid', gridTemplateColumns: '14px repeat(4, 1fr)' }}>
              <div style={{ borderRight: '1px solid #cbd5e1' }} />
              {['A', 'B', 'C', 'D'].map((col) => (
                <div key={col} style={{ fontSize: 6.5, color: '#64748b', textAlign: 'center', lineHeight: '11px', borderRight: '1px solid #e2e8f0' }}>{col}</div>
              ))}
            </div>
            <div style={{ flex: 1, display: 'grid', gridTemplateColumns: '14px repeat(4, 1fr)', gridTemplateRows: 'repeat(4, 1fr)' }}>
              {Array.from({ length: 20 }).map((_, i) => (
                <div key={i} style={{ borderRight: '1px solid #f1f5f9', borderBottom: '1px solid #f1f5f9', background: i % 5 === 0 ? '#f8fafc' : '#fff' }} />
              ))}
            </div>
          </div>
        );
      }
      if (id === 'invoice') {
        return (
          <div style={sheetStyle}>
            <div style={{ height: 12, background: '#107c41', display: 'flex', alignItems: 'center', padding: '0 6px', gap: 4 }}>
              <div style={{ width: 32, height: 3, background: '#fff', borderRadius: 1 }} />
            </div>
            <div style={{ flex: 1, padding: 5, display: 'grid', gridTemplateColumns: '2fr 1fr 1fr', gap: 2 }}>
              {Array.from({ length: 12 }).map((_, i) => (
                <div key={i} style={{ background: i < 3 ? '#dcfce7' : i >= 9 ? '#f1f5f9' : '#fff', border: '1px solid #e2e8f0', borderRadius: 1 }} />
              ))}
            </div>
          </div>
        );
      }
      if (id === 'budget') {
        return (
          <div style={sheetStyle}>
            <div style={{ height: 11, background: '#15803d', borderBottom: '1px solid #cbd5e1' }} />
            <div style={{ flex: 1, padding: 6, display: 'flex', gap: 6, alignItems: 'flex-end' }}>
              <div style={{ flex: 1, display: 'flex', flexDirection: 'column', gap: 3 }}>
                <div style={{ height: 4, background: '#dcfce7' }} />
                <div style={{ height: 4, background: '#bbf7d0' }} />
                <div style={{ height: 4, background: '#86efac' }} />
                <div style={{ height: 4, background: '#e2e8f0' }} />
              </div>
              <div style={{ width: 36, height: 42, display: 'flex', alignItems: 'flex-end', gap: 3 }}>
                <div style={{ flex: 1, height: '55%', background: '#22c55e' }} />
                <div style={{ flex: 1, height: '90%', background: '#107c41' }} />
                <div style={{ flex: 1, height: '70%', background: '#86efac' }} />
              </div>
            </div>
          </div>
        );
      }
      return (
        <div style={sheetStyle}>
          <div style={{ height: 11, background: '#107c41' }} />
          <div style={{ flex: 1, padding: 4, display: 'grid', gridTemplateColumns: '2fr repeat(5, 1fr)', gap: 2 }}>
            {Array.from({ length: 24 }).map((_, i) => (
              <div key={i} style={{ background: i % 6 === 0 ? '#f1f5f9' : i % 7 === 0 ? '#bbf7d0' : '#fff', border: '1px solid #e2e8f0' }} />
            ))}
          </div>
        </div>
      );
    }

    if (app === 'powerpoint') {
      const slideStyle: React.CSSProperties = {
        width: 124,
        height: 74,
        background: '#ffffff',
        border: '1px solid #cbd5e1',
        borderRadius: 4,
        boxShadow: '0 2px 6px rgba(15,23,42,0.08)',
        overflow: 'hidden',
        display: 'flex',
        flexDirection: 'column',
      };
      if (id === 'blank') return <div style={slideStyle} />;
      if (id === 'pitch') {
        return (
          <div style={slideStyle}>
            <div style={{ height: 22, background: '#c43e1c', padding: 6, display: 'flex', alignItems: 'center' }}>
              <div style={{ width: '65%', height: 4, background: '#fff', borderRadius: 2 }} />
            </div>
            <div style={{ flex: 1, padding: 6, display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 5 }}>
              <div style={{ background: '#fff7ed', border: '1px solid #fed7aa', borderRadius: 3 }} />
              <div style={{ background: '#f8fafc', border: '1px solid #e2e8f0', borderRadius: 3 }} />
            </div>
          </div>
        );
      }
      if (id === 'review') {
        return (
          <div style={{ ...slideStyle, padding: 7, gap: 5 }}>
            <div style={{ height: 5, width: '55%', background: '#c43e1c', borderRadius: 2 }} />
            <div style={{ flex: 1, display: 'grid', gridTemplateColumns: 'repeat(3, 1fr)', gap: 4 }}>
              <div style={{ background: '#fef2f2', border: '1px solid #fecaca', borderRadius: 3 }} />
              <div style={{ background: '#fff7ed', border: '1px solid #fed7aa', borderRadius: 3 }} />
              <div style={{ background: '#f0fdf4', border: '1px solid #bbf7d0', borderRadius: 3 }} />
            </div>
          </div>
        );
      }
      return (
        <div style={{ ...slideStyle, flexDirection: 'row' }}>
          <div style={{ width: 28, background: '#9a3412' }} />
          <div style={{ flex: 1, padding: 7, display: 'flex', flexDirection: 'column', gap: 4 }}>
            <div style={{ height: 5, width: '75%', background: '#1e293b', borderRadius: 2 }} />
            <div style={{ height: 3, width: '90%', background: '#cbd5e1' }} />
            <div style={{ height: 3, width: '80%', background: '#cbd5e1' }} />
            <div style={{ height: 3, width: '65%', background: '#e2e8f0' }} />
          </div>
        </div>
      );
    }

    return (
      <div style={{ width: 66, height: 86, background: '#fff', border: '1px solid #cbd5e1', borderRadius: 3, padding: 7, display: 'flex', flexDirection: 'column', gap: 4 }}>
        <div style={{ alignSelf: 'flex-end', background: '#d13438', color: '#fff', fontSize: 7, fontWeight: 800, padding: '1px 4px', borderRadius: 2 }}>PDF</div>
        <div style={{ height: 3, width: '90%', background: '#94a3b8' }} />
        <div style={{ height: 3, width: '75%', background: '#cbd5e1' }} />
        <div style={{ height: 3, width: '85%', background: '#e2e8f0' }} />
      </div>
    );
  };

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
                onClick={() => handleLaunchNew(undefined, selectedApp === 'word' ? { html: '<p><br></p>' } : selectedApp === 'excel' ? { cells: {} } : selectedApp === 'powerpoint' ? { slides: pptTemplates[0].slides } : undefined)}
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
                <button key={tpl.id} type="button" className="cusc-home-tpl-card" onClick={() => handleLaunchNew(undefined, { html: tpl.html ?? '<p><br></p>' })}>
                  <div className="cusc-home-tpl-thumb">
                    {renderTemplateThumb('word', tpl.id)}
                  </div>
                  <div style={{ fontWeight: 700, fontSize: 13, color: '#0f172a' }}>{tpl.title}</div>
                  <div style={{ fontSize: 11.5, color: '#64748b' }}>{tpl.desc}</div>
                </button>
              ))}
            {selectedApp === 'excel' &&
              excelTemplates.map((tpl) => (
                <button key={tpl.id} type="button" className="cusc-home-tpl-card" onClick={() => handleLaunchNew(tpl.id === 'blank' ? undefined : `${tpl.title}.xlsx`, { cells: tpl.cells })}>
                  <div className="cusc-home-tpl-thumb">
                    {renderTemplateThumb('excel', tpl.id)}
                  </div>
                  <div style={{ fontWeight: 700, fontSize: 13, color: '#0f172a' }}>{tpl.title}</div>
                  <div style={{ fontSize: 11.5, color: '#64748b' }}>{tpl.desc}</div>
                </button>
              ))}
            {selectedApp === 'powerpoint' &&
              pptTemplates.map((tpl) => (
                <button key={tpl.id} type="button" className="cusc-home-tpl-card" onClick={() => handleLaunchNew(tpl.id === 'blank' ? undefined : `${tpl.title}.pptx`, { slides: tpl.slides })}>
                  <div className="cusc-home-tpl-thumb">
                    {renderTemplateThumb('powerpoint', tpl.id)}
                  </div>
                  <div style={{ fontWeight: 700, fontSize: 13, color: '#0f172a' }}>{tpl.title}</div>
                  <div style={{ fontSize: 11.5, color: '#64748b' }}>{tpl.desc}</div>
                </button>
              ))}
            {selectedApp === 'pdf' && (
              <button type="button" className="cusc-home-tpl-card" onClick={onPrintPdf}>
                <div className="cusc-home-tpl-thumb">
                  {renderTemplateThumb('pdf', 'pdf')}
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
