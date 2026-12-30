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

const B_ALL = { top: true, right: true, bottom: true, left: true };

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
      html: '<p><br></p>',
    },
    {
      id: 'minutes',
      title: lang === 'vi' ? 'Biên bản cuộc họp' : 'Meeting Minutes',
      desc: lang === 'vi' ? 'Hành chính, thành phần, bảng phân công.' : 'Formal agenda, attendees & action table.',
      html: `<div style="border-bottom:2px solid #185abd;padding-bottom:8px;margin-bottom:14px;">
        <p style="margin:0;font-size:11pt;color:#475569;text-align:center;"><strong>CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM</strong><br/>Độc lập - Tự do - Hạnh phúc</p>
        <h1 style="text-align:center;color:#185abd;margin:10px 0 4px;">BIÊN BẢN CUỘC HỌP</h1>
        <p style="text-align:center;margin:0;color:#64748b;"><em>Số: .../BB-CUSC</em></p>
      </div>
      <p><strong>1. Thời gian &amp; Địa điểm:</strong> ${new Date().toLocaleDateString('vi-VN')} — Phòng họp tầng 2, Trung tâm Công nghệ Phần mềm</p>
      <p><strong>2. Thành phần tham dự:</strong></p>
      <ul><li>Chủ tọa: Ông/Bà ... — Giám đốc</li><li>Thư ký: Ông/Bà ... — Điều phối dự án</li><li>Thành viên: Các trưởng bộ phận chuyên môn</li></ul>
      <h2>3. Nội dung thảo luận</h2>
      <p>• Đánh giá tiến độ triển khai công việc trong tuần qua.<br/>• Thống nhất phương án tối ưu quy trình và phân bổ nguồn lực.</p>
      <h2>4. Kết luận &amp; Phân công nhiệm vụ</h2>
      <table><tr><th>STT</th><th>Nội dung công việc</th><th>Người phụ trách</th><th>Thời hạn</th><th>Ghi chú</th></tr><tr><td>1</td><td>Hoàn thiện tài liệu đặc tả</td><td>Nhóm Phân tích</td><td>Thứ 6</td><td>Ưu tiên</td></tr><tr><td>2</td><td>Kiểm thử giao diện &amp; in ấn</td><td>Nhóm QA</td><td>Thứ 2</td><td>Đúng chuẩn</td></tr></table>
      <p style="margin-top:20px;"><strong>THƯ KÝ</strong> &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; <strong>CHỦ TỌA</strong></p>`,
    },
    {
      id: 'report',
      title: lang === 'vi' ? 'Báo cáo tổng hợp' : 'Project Report',
      desc: lang === 'vi' ? 'Tiêu đề xanh, tóm tắt, bảng tiến độ.' : 'Executive header, summary & progress table.',
      html: `<div style="background:#185abd;color:#ffffff;padding:16px 20px;border-radius:6px;margin-bottom:16px;">
        <h1 style="margin:0;color:#ffffff;">BÁO CÁO TỔNG HỢP TIẾN ĐỘ DỰ ÁN</h1>
        <p style="margin:4px 0 0;opacity:0.9;">Kỳ báo cáo: Tháng ${new Date().getMonth() + 1}/${new Date().getFullYear()} &nbsp;|&nbsp; Đơn vị: CUSC OFFICE</p>
      </div>
      <h2>1. Tóm tắt điều hành (Executive Summary)</h2>
      <p>Các hạng mục trọng tâm đã hoàn thành đúng kế hoạch đề ra, hiệu năng xử lý ổn định và đáp ứng đầy đủ các tiêu chuẩn chất lượng.</p>
      <h2>2. Bảng theo dõi tiến độ thực hiện</h2>
      <table><tr><th>Hạng mục</th><th>Phụ trách</th><th>Tiến độ</th><th>Trạng thái</th></tr><tr><td>Phân tích &amp; Thiết kế</td><td>Team UI/UX</td><td>100%</td><td>Hoàn thành</td></tr><tr><td>Phát triển tính năng chính</td><td>Team Core</td><td>95%</td><td>Đang nghiệm thu</td></tr><tr><td>Đóng gói &amp; Tài liệu hướng dẫn</td><td>Team QA</td><td>80%</td><td>Đúng hạn</td></tr></table>
      <h2>3. Đề xuất &amp; Kiến nghị</h2>
      <p>• Tiếp tục duy trì kiểm thử định kỳ và thu thập phản hồi người dùng.<br/>• Chuẩn bị kế hoạch phát hành phiên bản tiếp theo.</p>`,
    },
    {
      id: 'cv',
      title: lang === 'vi' ? 'Hồ sơ năng lực (CV)' : 'Resume / CV',
      desc: lang === 'vi' ? 'Bố cục hiện đại cho ứng viên.' : 'Modern structured candidate resume.',
      html: `<div style="background:#0f172a;color:#ffffff;padding:18px 22px;border-radius:6px;margin-bottom:14px;">
        <h1 style="margin:0;color:#ffffff;">NGUYỄN VĂN AN</h1>
        <p style="margin:4px 0 0;color:#93c5fd;"><strong>Chuyên viên Phát triển Phần mềm (Senior Developer)</strong></p>
        <p style="margin:6px 0 0;font-size:10.5pt;color:#cbd5e1;">Email: vanan@cusc.vn &nbsp;|&nbsp; SĐT: 0909 123 456 &nbsp;|&nbsp; Cần Thơ, Việt Nam</p>
      </div>
      <h2>Mục tiêu nghề nghiệp</h2>
      <p>Ứng dụng kiến thức chuyên sâu về kiến trúc phần mềm và tối ưu hiệu năng để xây dựng các sản phẩm công nghệ chất lượng cao cho doanh nghiệp.</p>
      <h2>Kinh nghiệm làm việc</h2>
      <p><strong>Kỹ sư Phần mềm — Trung tâm CUSC</strong> (2022 – Hiện tại)</p>
      <ul><li>Thiết kế và tối ưu ứng dụng văn phòng đa nền tảng với giao diện chuẩn Fluent.</li><li>Tăng tốc độ xử lý bảng tính và tài liệu cục bộ, giảm 60% tài nguyên hệ thống.</li></ul>
      <h2>Học vấn &amp; Kỹ năng</h2>
      <table><tr><th>Học vấn</th><th>Kỹ năng chuyên môn</th></tr><tr><td>Cử nhân Công nghệ Thông tin — Đại học Cần Thơ (Loại Giỏi)</td><td>TypeScript, React, C#/.NET, SQL, UI/UX Design</td></tr></table>`,
    },
    {
      id: 'notice',
      title: lang === 'vi' ? 'Thông báo / Công văn' : 'Official Notice',
      desc: lang === 'vi' ? 'Mẫu thông báo nội bộ chuẩn.' : 'Clean formal notice & memo.',
      html: `<p style="text-align:center;"><strong>CÔNG TY / ĐƠN VỊ: CUSC OFFICE</strong><br/><em>Số: .../TB-VP</em></p>
      <h1 style="text-align:center;color:#185abd;">THÔNG BÁO</h1>
      <p style="text-align:center;"><em>V/v: Triển khai kế hoạch làm việc và lịch nghỉ lễ</em></p>
      <p><strong>Kính gửi:</strong> Toàn thể cán bộ, nhân viên và các phòng ban liên quan.</p>
      <p>Căn cứ kế hoạch hoạt động năm ${new Date().getFullYear()}, Ban Giám đốc xin thông báo:</p>
      <ul><li>Thời gian áp dụng: Từ ngày ${new Date().toLocaleDateString('vi-VN')}.</li><li>Các bộ phận chủ động sắp xếp bàn giao công việc đúng tiến độ.</li></ul>
      <p style="text-align:right;margin-top:24px;"><strong>ĐẠI DIỆN BAN GIÁM ĐỐC</strong><br/><em>(Ký và ghi rõ họ tên)</em></p>`,
    },
  ];

  const excelTemplates: { id: string; title: string; desc: string; cells: Record<string, SheetCell> }[] = [
    {
      id: 'blank',
      title: lang === 'vi' ? 'Bảng tính trống (Blank)' : 'Blank Workbook',
      desc: lang === 'vi' ? 'Tạo bảng tính .xlsx trống hoàn toàn.' : 'Start a clean blank spreadsheet.',
      cells: {},
    },
    {
      id: 'invoice',
      title: lang === 'vi' ? 'Hóa đơn bán hàng' : 'Sales Invoice',
      desc: lang === 'vi' ? 'Đơn hàng, VAT 10%, tự động tính tổng.' : 'Line items, 10% VAT & auto-totals.',
      cells: {
        A1: { raw: 'HÓA ĐƠN BÁN HÀNG (SALES INVOICE)', bold: true, fontSize: 15, color: '#107c41', bg: '#e6f4ec', borders: B_ALL },
        B1: { raw: '', bg: '#e6f4ec', borders: B_ALL },
        C1: { raw: '', bg: '#e6f4ec', borders: B_ALL },
        D1: { raw: '', bg: '#e6f4ec', borders: B_ALL },
        E1: { raw: 'Số: HD-001', bold: true, align: 'right', color: '#107c41', bg: '#e6f4ec', borders: B_ALL },
        A2: { raw: 'Khách hàng: Công ty ABC', italic: true },
        E2: { raw: `Ngày: ${new Date().toLocaleDateString('vi-VN')}`, align: 'right', italic: true },
        A3: { raw: 'STT', bold: true, align: 'center', bg: '#107c41', color: '#ffffff', borders: B_ALL },
        B3: { raw: 'Tên hàng hóa / Dịch vụ', bold: true, bg: '#107c41', color: '#ffffff', borders: B_ALL },
        C3: { raw: 'Số lượng', bold: true, align: 'right', bg: '#107c41', color: '#ffffff', borders: B_ALL },
        D3: { raw: 'Đơn giá', bold: true, align: 'right', bg: '#107c41', color: '#ffffff', borders: B_ALL },
        E3: { raw: 'Thành tiền', bold: true, align: 'right', bg: '#107c41', color: '#ffffff', borders: B_ALL },
        A4: { raw: '1', align: 'center', borders: B_ALL },
        B4: { raw: 'Bản quyền CUSC-Word', borders: B_ALL },
        C4: { raw: '10', align: 'right', borders: B_ALL },
        D4: { raw: '250000', align: 'right', numberFormat: 'currency', borders: B_ALL },
        E4: { raw: '=C4*D4', align: 'right', numberFormat: 'currency', borders: B_ALL },
        A5: { raw: '2', align: 'center', bg: '#f8fafc', borders: B_ALL },
        B5: { raw: 'Bản quyền CUSC-Excel', bg: '#f8fafc', borders: B_ALL },
        C5: { raw: '8', align: 'right', bg: '#f8fafc', borders: B_ALL },
        D5: { raw: '300000', align: 'right', numberFormat: 'currency', bg: '#f8fafc', borders: B_ALL },
        E5: { raw: '=C5*D5', align: 'right', numberFormat: 'currency', bg: '#f8fafc', borders: B_ALL },
        A6: { raw: '3', align: 'center', borders: B_ALL },
        B6: { raw: 'Gói hỗ trợ triển khai', borders: B_ALL },
        C6: { raw: '2', align: 'right', borders: B_ALL },
        D6: { raw: '500000', align: 'right', numberFormat: 'currency', borders: B_ALL },
        E6: { raw: '=C6*D6', align: 'right', numberFormat: 'currency', borders: B_ALL },
        D7: { raw: 'Tạm tính:', bold: true, align: 'right', borders: B_ALL },
        E7: { raw: '=SUM(E4:E6)', bold: true, align: 'right', numberFormat: 'currency', borders: B_ALL },
        D8: { raw: 'Thuế VAT (10%):', align: 'right', borders: B_ALL },
        E8: { raw: '=E7*0.1', align: 'right', numberFormat: 'currency', borders: B_ALL },
        D9: { raw: 'TỔNG CỘNG:', bold: true, align: 'right', bg: '#dcfce7', color: '#14532d', borders: B_ALL },
        E9: { raw: '=E7+E8', bold: true, align: 'right', numberFormat: 'currency', bg: '#dcfce7', color: '#14532d', borders: B_ALL },
      },
    },
    {
      id: 'budget',
      title: lang === 'vi' ? 'Quản lý ngân sách' : 'Monthly Budget',
      desc: lang === 'vi' ? 'Kế hoạch, thực tế, chênh lệch & tỷ lệ.' : 'Plan vs actual, variance & % ratio.',
      cells: {
        A1: { raw: 'QUẢN LÝ NGÂN SÁCH THÁNG', bold: true, fontSize: 15, color: '#ffffff', bg: '#107c41', borders: B_ALL },
        B1: { raw: '', bg: '#107c41', borders: B_ALL },
        C1: { raw: '', bg: '#107c41', borders: B_ALL },
        D1: { raw: '', bg: '#107c41', borders: B_ALL },
        E1: { raw: '', bg: '#107c41', borders: B_ALL },
        F1: { raw: '', bg: '#107c41', borders: B_ALL },
        A3: { raw: 'Khoản mục chi tiêu', bold: true, bg: '#dcfce7', color: '#14532d', borders: B_ALL },
        B3: { raw: 'Dự kiến', bold: true, align: 'right', bg: '#dcfce7', color: '#14532d', borders: B_ALL },
        C3: { raw: 'Thực tế', bold: true, align: 'right', bg: '#dcfce7', color: '#14532d', borders: B_ALL },
        D3: { raw: 'Chênh lệch', bold: true, align: 'right', bg: '#dcfce7', color: '#14532d', borders: B_ALL },
        E3: { raw: 'Tỷ lệ chi', bold: true, align: 'right', bg: '#dcfce7', color: '#14532d', borders: B_ALL },
        F3: { raw: 'Đánh giá', bold: true, align: 'center', bg: '#dcfce7', color: '#14532d', borders: B_ALL },
        A4: { raw: 'Nhân sự & Lương', borders: B_ALL },
        B4: { raw: '35000000', align: 'right', numberFormat: 'currency', borders: B_ALL },
        C4: { raw: '34000000', align: 'right', numberFormat: 'currency', borders: B_ALL },
        D4: { raw: '=B4-C4', align: 'right', numberFormat: 'currency', borders: B_ALL },
        E4: { raw: '=C4/B4', align: 'right', numberFormat: 'percent', borders: B_ALL },
        F4: { raw: '=IF(C4<=B4,"Đạt","Vượt")', align: 'center', color: '#15803d', bold: true, borders: B_ALL },
        A5: { raw: 'Hạ tầng & Cloud', bg: '#f8fafc', borders: B_ALL },
        B5: { raw: '12000000', align: 'right', numberFormat: 'currency', bg: '#f8fafc', borders: B_ALL },
        C5: { raw: '10800000', align: 'right', numberFormat: 'currency', bg: '#f8fafc', borders: B_ALL },
        D5: { raw: '=B5-C5', align: 'right', numberFormat: 'currency', bg: '#f8fafc', borders: B_ALL },
        E5: { raw: '=C5/B5', align: 'right', numberFormat: 'percent', bg: '#f8fafc', borders: B_ALL },
        F5: { raw: '=IF(C5<=B5,"Đạt","Vượt")', align: 'center', color: '#15803d', bold: true, bg: '#f8fafc', borders: B_ALL },
        A6: { raw: 'Marketing & Sự kiện', borders: B_ALL },
        B6: { raw: '8000000', align: 'right', numberFormat: 'currency', borders: B_ALL },
        C6: { raw: '8500000', align: 'right', numberFormat: 'currency', borders: B_ALL },
        D6: { raw: '=B6-C6', align: 'right', numberFormat: 'currency', borders: B_ALL },
        E6: { raw: '=C6/B6', align: 'right', numberFormat: 'percent', borders: B_ALL },
        F6: { raw: '=IF(C6<=B6,"Đạt","Vượt")', align: 'center', color: '#dc2626', bold: true, borders: B_ALL },
        A7: { raw: 'TỔNG CỘNG', bold: true, bg: '#e6f4ec', borders: B_ALL },
        B7: { raw: '=SUM(B4:B6)', bold: true, align: 'right', numberFormat: 'currency', bg: '#e6f4ec', borders: B_ALL },
        C7: { raw: '=SUM(C4:C6)', bold: true, align: 'right', numberFormat: 'currency', bg: '#e6f4ec', borders: B_ALL },
        D7: { raw: '=SUM(D4:D6)', bold: true, align: 'right', numberFormat: 'currency', bg: '#e6f4ec', borders: B_ALL },
        E7: { raw: '=C7/B7', bold: true, align: 'right', numberFormat: 'percent', bg: '#e6f4ec', borders: B_ALL },
        F7: { raw: '=IF(C7<=B7,"Trong hạn","Vượt mức")', bold: true, align: 'center', bg: '#e6f4ec', borders: B_ALL },
      },
    },
    {
      id: 'attendance',
      title: lang === 'vi' ? 'Bảng chấm công' : 'Attendance Sheet',
      desc: lang === 'vi' ? 'Theo dõi ngày công & tổng hợp tự động.' : 'Weekly attendance & auto-count.',
      cells: {
        A1: { raw: 'BẢNG CHẤM CÔNG TUẦN', bold: true, fontSize: 14, color: '#ffffff', bg: '#107c41', borders: B_ALL },
        B1: { raw: '', bg: '#107c41', borders: B_ALL },
        C1: { raw: '', bg: '#107c41', borders: B_ALL },
        D1: { raw: '', bg: '#107c41', borders: B_ALL },
        E1: { raw: '', bg: '#107c41', borders: B_ALL },
        F1: { raw: '', bg: '#107c41', borders: B_ALL },
        G1: { raw: '', bg: '#107c41', borders: B_ALL },
        H1: { raw: '', bg: '#107c41', borders: B_ALL },
        A3: { raw: 'Họ và tên nhân viên', bold: true, bg: '#dcfce7', color: '#14532d', borders: B_ALL },
        B3: { raw: 'T2', bold: true, align: 'center', bg: '#dcfce7', color: '#14532d', borders: B_ALL },
        C3: { raw: 'T3', bold: true, align: 'center', bg: '#dcfce7', color: '#14532d', borders: B_ALL },
        D3: { raw: 'T4', bold: true, align: 'center', bg: '#dcfce7', color: '#14532d', borders: B_ALL },
        E3: { raw: 'T5', bold: true, align: 'center', bg: '#dcfce7', color: '#14532d', borders: B_ALL },
        F3: { raw: 'T6', bold: true, align: 'center', bg: '#dcfce7', color: '#14532d', borders: B_ALL },
        G3: { raw: 'Tổng công', bold: true, align: 'right', bg: '#dcfce7', color: '#14532d', borders: B_ALL },
        H3: { raw: 'Xếp loại', bold: true, align: 'center', bg: '#dcfce7', color: '#14532d', borders: B_ALL },
        A4: { raw: 'Nguyễn Văn An', borders: B_ALL },
        B4: { raw: 'X', align: 'center', color: '#107c41', bold: true, borders: B_ALL },
        C4: { raw: 'X', align: 'center', color: '#107c41', bold: true, borders: B_ALL },
        D4: { raw: 'X', align: 'center', color: '#107c41', bold: true, borders: B_ALL },
        E4: { raw: 'X', align: 'center', color: '#107c41', bold: true, borders: B_ALL },
        F4: { raw: 'X', align: 'center', color: '#107c41', bold: true, borders: B_ALL },
        G4: { raw: '=COUNTA(B4:F4)', bold: true, align: 'right', borders: B_ALL },
        H4: { raw: '=IF(G4>=5,"Đủ công","Thiếu")', align: 'center', color: '#15803d', bold: true, borders: B_ALL },
        A5: { raw: 'Trần Thị Bình', bg: '#f8fafc', borders: B_ALL },
        B5: { raw: 'X', align: 'center', color: '#107c41', bold: true, bg: '#f8fafc', borders: B_ALL },
        C5: { raw: 'X', align: 'center', color: '#107c41', bold: true, bg: '#f8fafc', borders: B_ALL },
        D5: { raw: '', align: 'center', bg: '#f8fafc', borders: B_ALL },
        E5: { raw: 'X', align: 'center', color: '#107c41', bold: true, bg: '#f8fafc', borders: B_ALL },
        F5: { raw: 'X', align: 'center', color: '#107c41', bold: true, bg: '#f8fafc', borders: B_ALL },
        G5: { raw: '=COUNTA(B5:F5)', bold: true, align: 'right', bg: '#f8fafc', borders: B_ALL },
        H5: { raw: '=IF(G5>=5,"Đủ công","Thiếu")', align: 'center', color: '#d97706', bold: true, bg: '#f8fafc', borders: B_ALL },
        A6: { raw: 'Lê Minh Cường', borders: B_ALL },
        B6: { raw: 'X', align: 'center', color: '#107c41', bold: true, borders: B_ALL },
        C6: { raw: 'X', align: 'center', color: '#107c41', bold: true, borders: B_ALL },
        D6: { raw: 'X', align: 'center', color: '#107c41', bold: true, borders: B_ALL },
        E6: { raw: 'X', align: 'center', color: '#107c41', bold: true, borders: B_ALL },
        F6: { raw: 'X', align: 'center', color: '#107c41', bold: true, borders: B_ALL },
        G6: { raw: '=COUNTA(B6:F6)', bold: true, align: 'right', borders: B_ALL },
        H6: { raw: '=IF(G6>=5,"Đủ công","Thiếu")', align: 'center', color: '#15803d', bold: true, borders: B_ALL },
      },
    },
    {
      id: 'kpi',
      title: lang === 'vi' ? 'Đánh giá KPI' : 'KPI Scorecard',
      desc: lang === 'vi' ? 'Mục tiêu, thực đạt, tỷ lệ hoàn thành.' : 'Targets, actuals & % achievement.',
      cells: {
        A1: { raw: 'BẢNG ĐÁNH GIÁ HIỆU SUẤT (KPI)', bold: true, fontSize: 14, color: '#ffffff', bg: '#107c41', borders: B_ALL },
        B1: { raw: '', bg: '#107c41', borders: B_ALL },
        C1: { raw: '', bg: '#107c41', borders: B_ALL },
        D1: { raw: '', bg: '#107c41', borders: B_ALL },
        E1: { raw: '', bg: '#107c41', borders: B_ALL },
        A3: { raw: 'Chỉ tiêu KPI', bold: true, bg: '#dcfce7', color: '#14532d', borders: B_ALL },
        B3: { raw: 'Mục tiêu', bold: true, align: 'right', bg: '#dcfce7', color: '#14532d', borders: B_ALL },
        C3: { raw: 'Đạt được', bold: true, align: 'right', bg: '#dcfce7', color: '#14532d', borders: B_ALL },
        D3: { raw: 'Hoàn thành', bold: true, align: 'right', bg: '#dcfce7', color: '#14532d', borders: B_ALL },
        E3: { raw: 'Xếp loại', bold: true, align: 'center', bg: '#dcfce7', color: '#14532d', borders: B_ALL },
        A4: { raw: 'Doanh số bán hàng (triệu)', borders: B_ALL },
        B4: { raw: '500', align: 'right', borders: B_ALL },
        C4: { raw: '540', align: 'right', borders: B_ALL },
        D4: { raw: '=C4/B4', align: 'right', numberFormat: 'percent', borders: B_ALL },
        E4: { raw: '=IF(D4>=1,"Vượt KPI","Đạt")', align: 'center', color: '#15803d', bold: true, borders: B_ALL },
        A5: { raw: 'Khách hàng mới', bg: '#f8fafc', borders: B_ALL },
        B5: { raw: '40', align: 'right', bg: '#f8fafc', borders: B_ALL },
        C5: { raw: '42', align: 'right', bg: '#f8fafc', borders: B_ALL },
        D5: { raw: '=C5/B5', align: 'right', numberFormat: 'percent', bg: '#f8fafc', borders: B_ALL },
        E5: { raw: '=IF(D5>=1,"Vượt KPI","Đạt")', align: 'center', color: '#15803d', bold: true, bg: '#f8fafc', borders: B_ALL },
        A6: { raw: 'Trung bình hoàn thành', bold: true, bg: '#e6f4ec', borders: B_ALL },
        D6: { raw: '=AVERAGE(D4:D5)', bold: true, align: 'right', numberFormat: 'percent', bg: '#e6f4ec', borders: B_ALL },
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
      desc: lang === 'vi' ? 'Đề án, giải pháp, lộ trình 3 bước.' : 'Problem, solution & 3-step roadmap.',
      slides: [
        { id: '1', title: 'ĐỀ ÁN PHÁT TRIỂN SẢN PHẨM', subtitle: 'Giải pháp tối ưu & Lộ trình triển khai 2026', body: '• Đơn vị thực hiện: CUSC\n• Phiên bản: Commercial Release', notes: 'Chào mừng quý đại biểu.', theme: 'blue', layout: 'title' },
        { id: '2', title: '1. Thách thức & Cơ hội', subtitle: 'Bối cảnh thị trường hiện tại', body: '• Nhu cầu tối ưu hiệu năng xử lý văn phòng\n• Giảm thiểu chi phí bản quyền & hạ tầng\n• Yêu cầu tương thích chuẩn mở .docx / .xlsx / .pptx', notes: '', theme: 'light', layout: 'title-content' },
        { id: '3', title: '2. Giải pháp CUSC OFFICE', subtitle: 'Nhanh — Nhẹ — Đầy đủ tính năng', body: '• Khởi động tức thì dưới 1 giây\n• Giao diện Ribbon trực quan theo chuẩn MS Office\n• Hỗ trợ in ấn và xuất PDF trực tiếp', notes: '', theme: 'dark', layout: 'title-content' },
        { id: '4', title: '3. Lộ trình triển khai', subtitle: 'Kế hoạch 3 giai đoạn', body: '• Giai đoạn 1: CUSC-Word & In ấn hoàn chỉnh\n• Giai đoạn 2: CUSC-Excel & Công thức nâng cao\n• Giai đoạn 3: CUSC-PowerPoint & Đa nền tảng', notes: '', theme: 'light', layout: 'title-content' },
      ],
    },
    {
      id: 'review',
      title: lang === 'vi' ? 'Báo cáo định kỳ' : 'Quarterly Review',
      desc: lang === 'vi' ? 'Tổng hợp KPI, doanh thu & kế hoạch.' : 'KPI highlights, financials & next steps.',
      slides: [
        { id: '1', title: 'BÁO CÁO KẾT QUẢ HOẠT ĐỘNG', subtitle: 'Tổng kết chỉ số KPI & Hiệu suất định kỳ', body: '• Tăng trưởng doanh thu: +18%\n• Mức độ hài lòng khách hàng: 96%', notes: '', theme: 'dark', layout: 'title' },
        { id: '2', title: 'Kết quả nổi bật trong kỳ', subtitle: 'Các cột mốc đã đạt được', body: '• Hoàn thành 100% các gói bàn giao trọng điểm\n• Tối ưu chi phí vận hành hệ thống 25%\n• Mở rộng thêm 12 đối tác doanh nghiệp', notes: '', theme: 'light', layout: 'title-content' },
        { id: '3', title: 'Kế hoạch hành động kỳ tới', subtitle: 'Trọng tâm ưu tiên', body: '• Nâng cấp trải nghiệm người dùng\n• Tự động hóa quy trình báo cáo\n• Đào tạo nhân sự chuyên sâu', notes: '', theme: 'blue', layout: 'title-content' },
      ],
    },
    {
      id: 'training',
      title: lang === 'vi' ? 'Bài giảng đào tạo' : 'Training Deck',
      desc: lang === 'vi' ? 'Mục tiêu, kiến thức & thực hành.' : 'Objectives, core lesson & practice.',
      slides: [
        { id: '1', title: 'BÀI GIẢNG CHUYÊN ĐỀ', subtitle: 'Ứng dụng Tin học Văn phòng Chuyên nghiệp', body: '• Giảng viên: ...\n• Thời lượng: 90 phút', notes: '', theme: 'blue', layout: 'title' },
        { id: '2', title: 'Mục tiêu bài học', subtitle: 'Sau buổi học, học viên có thể:', body: '1. Thành thạo soạn thảo & định dạng văn bản chuẩn\n2. Sử dụng công thức, lọc & sắp xếp dữ liệu Excel\n3. Thiết kế bài trình chiếu khoa học, sinh động', notes: '', theme: 'light', layout: 'title-content' },
        { id: '3', title: 'Bài tập thực hành', subtitle: 'Áp dụng trực tiếp trên CUSC OFFICE', body: '• Bài 1: Lập hóa đơn & tính tổng tự động\n• Bài 2: Lọc dữ liệu theo điều kiện và màu sắc\n• Bài 3: Thiết kế 3 slide tổng kết dự án', notes: '', theme: 'light', layout: 'title-content' },
      ],
    },
    {
      id: 'profile',
      title: lang === 'vi' ? 'Hồ sơ doanh nghiệp' : 'Company Profile',
      desc: lang === 'vi' ? 'Giới thiệu, tầm nhìn & dịch vụ.' : 'Overview, vision & core services.',
      slides: [
        { id: '1', title: 'HỒ SƠ NĂNG LỰC DOANH NGHIỆP', subtitle: 'Sáng tạo — Chuyên nghiệp — Bền vững', body: '• Hơn 15 năm kinh nghiệm phát triển phần mềm\n• Đối tác tin cậy của hàng trăm tổ chức', notes: '', theme: 'dark', layout: 'title' },
        { id: '2', title: 'Tầm nhìn & Sứ mệnh', subtitle: 'Giá trị cốt lõi', body: '• Tầm nhìn: Dẫn đầu giải pháp phần mềm tối ưu\n• Sứ mệnh: Mang công nghệ hiện đại đến mọi đơn vị', notes: '', theme: 'blue', layout: 'title-content' },
        { id: '3', title: 'Thông tin liên hệ', subtitle: 'Kết nối với chúng tôi', body: '• Website: https://cusc.vn\n• Email: contact@cusc.vn', notes: '', theme: 'light', layout: 'title-content' },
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
      if (id === 'notice') {
        return (
          <div style={pageStyle}>
            <div style={{ height: 3, width: '50%', margin: '0 auto', background: '#64748b' }} />
            <div style={{ height: 5, width: '45%', margin: '2px auto', background: '#185abd', borderRadius: 2 }} />
            <div style={{ height: 2.5, width: '90%', background: '#cbd5e1' }} />
            <div style={{ height: 2.5, width: '80%', background: '#cbd5e1' }} />
            <div style={{ height: 4, width: '38%', marginLeft: 'auto', marginTop: 'auto', background: '#334155' }} />
          </div>
        );
      }
      return (
        <div style={{ ...pageStyle, padding: 0, overflow: 'hidden' }}>
          <div style={{ height: 18, background: '#0f172a', padding: '4px 6px', display: 'flex', flexDirection: 'column', gap: 2 }}>
            <div style={{ width: '65%', height: 3.5, background: '#fff', borderRadius: 1 }} />
            <div style={{ width: '45%', height: 2, background: '#93c5fd' }} />
          </div>
          <div style={{ flex: 1, padding: 6, display: 'flex', flexDirection: 'column', gap: 4 }}>
            <div style={{ height: 3, width: '85%', background: '#cbd5e1' }} />
            <div style={{ height: 3, width: '70%', background: '#cbd5e1' }} />
            <div style={{ height: 14, border: '1px solid #cbd5e1', background: '#f8fafc', marginTop: 'auto' }} />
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
            <div style={{ height: 12, background: '#107c41', display: 'flex', alignItems: 'center', padding: '0 6px' }}>
              <div style={{ width: 42, height: 3, background: '#fff', borderRadius: 1 }} />
            </div>
            <div style={{ flex: 1, padding: 5, display: 'grid', gridTemplateColumns: '2fr 1fr 1fr', gap: 2 }}>
              {Array.from({ length: 12 }).map((_, i) => (
                <div key={i} style={{ background: i < 3 ? '#dcfce7' : i >= 9 ? '#bbf7d0' : '#fff', border: '1px solid #e2e8f0', borderRadius: 1 }} />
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
      if (id === 'kpi') {
        return (
          <div style={sheetStyle}>
            <div style={{ height: 11, background: '#107c41' }} />
            <div style={{ flex: 1, padding: 5, display: 'flex', flexDirection: 'column', gap: 3 }}>
              <div style={{ height: 8, background: '#dcfce7', borderRadius: 2 }} />
              <div style={{ height: 8, background: '#f8fafc', border: '1px solid #e2e8f0' }} />
              <div style={{ height: 8, background: '#e6f4ec', border: '1px solid #86efac' }} />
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
            <div style={{ height: 22, background: '#185abd', padding: 6, display: 'flex', alignItems: 'center' }}>
              <div style={{ width: '65%', height: 4, background: '#fff', borderRadius: 2 }} />
            </div>
            <div style={{ flex: 1, padding: 6, display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 5 }}>
              <div style={{ background: '#eff6ff', border: '1px solid #bfdbfe', borderRadius: 3 }} />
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
      if (id === 'profile') {
        return (
          <div style={{ ...slideStyle, background: '#0f172a', padding: 8, justifyContent: 'center', gap: 4 }}>
            <div style={{ height: 5, width: '75%', background: '#fff', borderRadius: 2 }} />
            <div style={{ height: 3, width: '50%', background: '#f97316', borderRadius: 1 }} />
          </div>
        );
      }
      return (
        <div style={{ ...slideStyle, flexDirection: 'row' }}>
          <div style={{ width: 28, background: '#c43e1c' }} />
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

      <section className="cusc-home-main">
        <div style={{ maxWidth: 980 }}>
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

          <h3 style={{ margin: '20px 0 4px', fontSize: 13.5, fontWeight: 700, color: '#334155' }}>
            {lang === 'vi' ? 'Tạo mới & Mẫu gợi ý (Templates)' : 'New & Suggested Templates'}
          </h3>
          <div className="cusc-home-tpl-grid">
            {selectedApp === 'word' &&
              wordTemplates.map((tpl) => (
                <button key={tpl.id} type="button" className="cusc-home-tpl-card" onClick={() => handleLaunchNew(undefined, { html: tpl.html })}>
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
