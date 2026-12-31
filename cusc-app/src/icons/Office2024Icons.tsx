import React from 'react';

export const CuscLogoIcon: React.FC<{ size?: number }> = ({ size = 24 }) => (
  <svg width={size} height={size} viewBox="0 0 28 28" fill="none">
    <rect x="0" y="0" width="28" height="28" rx="6" fill="#FFFFFF" />
    <path d="M13 3L4 23H22L19 19H9.5L13.5 10.5L16 16H19.5L13 3Z" fill="#DFB278" />
    <text x="14.5" y="19.5" textAnchor="middle" fill="#104E9B" fontSize="8.5" fontWeight="900" fontFamily="Georgia, serif">
      CUSC
    </text>
  </svg>
);

export const HomeTabIcon: React.FC<{ size?: number }> = ({ size = 15 }) => (
  <svg width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
    <path d="M3 10.5 12 3l9 7.5" />
    <path d="M5 9.5V20a1 1 0 0 0 1 1h4v-6h4v6h4a1 1 0 0 0 1-1V9.5" />
  </svg>
);

export const WordBadgeIcon: React.FC<{ size?: number }> = ({ size = 22 }) => (
  <svg width={size} height={size} viewBox="0 0 24 24" fill="none">
    <rect x="2" y="3" width="20" height="18" rx="3" fill="#185ABD" />
    <path d="M12 6H20V9H12V6ZM12 11H20V13H12V11ZM12 15H20V17H12V15Z" fill="#FFFFFF" fillOpacity="0.85" />
    <rect x="2" y="5" width="11" height="14" rx="2" fill="#103F91" />
    <path d="M4.5 8.5H6L7.2 13.2L8.4 8.5H9.6L10.8 13.2L12 8.5H13.5L11.5 15.5H10.1L9 11L7.9 15.5H6.5L4.5 8.5Z" fill="#FFFFFF" />
  </svg>
);

export const ExcelBadgeIcon: React.FC<{ size?: number }> = ({ size = 22 }) => (
  <svg width={size} height={size} viewBox="0 0 24 24" fill="none">
    <rect x="2" y="3" width="20" height="18" rx="3" fill="#107C41" />
    <path d="M12 6H20V9H12V6ZM12 11H20V13H12V11ZM12 15H20V17H12V15Z" fill="#FFFFFF" fillOpacity="0.85" />
    <rect x="2" y="5" width="11" height="14" rx="2" fill="#185C37" />
    <path d="M5.2 8.5H6.8L8 10.8L9.2 8.5H10.8L8.8 12L11 15.5H9.3L8 13.1L6.7 15.5H5L7.2 12L5.2 8.5Z" fill="#FFFFFF" />
  </svg>
);

export const PowerPointBadgeIcon: React.FC<{ size?: number }> = ({ size = 22 }) => (
  <svg width={size} height={size} viewBox="0 0 24 24" fill="none">
    <rect x="2" y="3" width="20" height="18" rx="3" fill="#C43E1C" />
    <circle cx="15" cy="12" r="5" fill="#FFFFFF" fillOpacity="0.85" />
    <path d="M15 7V12H20A5 5 0 0 0 15 7Z" fill="#F3B29E" />
    <rect x="2" y="5" width="11" height="14" rx="2" fill="#A92B10" />
    <path d="M5.5 8.5H8.5C9.8 8.5 10.6 9.3 10.6 10.6C10.6 11.9 9.8 12.7 8.5 12.7H7V15.5H5.5V8.5ZM7 11.4H8.3C8.9 11.4 9.2 11.1 9.2 10.6C9.2 10.1 8.9 9.8 8.3 9.8H7V11.4Z" fill="#FFFFFF" />
  </svg>
);

export const PdfBadgeIcon: React.FC<{ size?: number }> = ({ size = 22 }) => (
  <svg width={size} height={size} viewBox="0 0 24 24" fill="none">
    <rect x="3" y="2" width="18" height="20" rx="3" fill="#D13438" />
    <text x="12" y="15" textAnchor="middle" fill="#FFFFFF" fontSize="7.5" fontWeight="700" fontFamily="Segoe UI, sans-serif">
      PDF
    </text>
  </svg>
);

export const FluentIcon: React.FC<{ name: string; size?: number }> = ({ name, size = 16 }) => {
  const s = size;
  const props = {
    width: s,
    height: s,
    viewBox: '0 0 24 24',
    fill: 'none',
    stroke: 'currentColor',
    strokeWidth: 1.8,
    strokeLinecap: 'round' as const,
    strokeLinejoin: 'round' as const,
  };
  switch (name) {
    case 'save':
      return <svg {...props}><path d="M19 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11l5 5v11a2 2 0 0 1-2 2z" /><polyline points="17 21 17 13 7 13 7 21" /><polyline points="7 3 7 8 15 8" /></svg>;
    case 'undo':
      return <svg {...props}><path d="M3 7v6h6" /><path d="M21 17a9 9 0 0 0-9-9 9 9 0 0 0-6 2.3L3 13" /></svg>;
    case 'redo':
      return <svg {...props}><path d="M21 7v6h-6" /><path d="M3 17a9 9 0 0 1 9-9 9 9 0 0 1 6 2.3L21 13" /></svg>;
    case 'print':
      return <svg {...props}><polyline points="6 9 6 2 18 2 18 9" /><path d="M6 18H4a2 2 0 0 1-2-2v-5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2v5a2 2 0 0 1-2 2h-2" /><rect x="6" y="14" width="12" height="8" /></svg>;
    case 'pdf':
      return <svg {...props}><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z" /><polyline points="14 2 14 8 20 8" /><path d="M8 13h2a1.5 1.5 0 0 1 0 3H8v-3zm0 3v3" /></svg>;
    case 'open':
      return <svg {...props}><path d="M22 19a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h5l2 3h9a2 2 0 0 1 2 2z" /></svg>;
    case 'copy':
      return <svg {...props}><rect x="9" y="9" width="13" height="13" rx="2" /><path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1" /></svg>;
    case 'cut':
      return <svg {...props}><circle cx="6" cy="6" r="3" /><circle cx="6" cy="18" r="3" /><line x1="20" y1="4" x2="8.12" y2="15.88" /><line x1="14.47" y1="14.48" x2="20" y2="20" /><line x1="8.12" y1="8.12" x2="12" y2="12" /></svg>;
    case 'paste':
      return <svg {...props}><path d="M16 4h2a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V6a2 2 0 0 1 2-2h2" /><rect x="8" y="2" width="8" height="4" rx="1" /></svg>;
    case 'paintbrush':
      return <svg {...props}><path d="M18.37 2.63 14 7l-1.59-1.59a2 2 0 0 0-2.82 0L8 7l9 9 1.59-1.59a2 2 0 0 0 0-2.82L17 10l4.37-4.37a2.12 2.12 0 1 0-3-3Z" /><path d="M9 8c-2 3-4 3.5-7 4l8 10c2-1 6-5 6-7" /></svg>;
    case 'bold':
      return <svg {...props}><path d="M6 4h8a4 4 0 0 1 4 4 4 4 0 0 1-4 4H6z" /><path d="M6 12h9a4 4 0 0 1 4 4 4 4 0 0 1-4 4H6z" /></svg>;
    case 'italic':
      return <svg {...props}><line x1="19" y1="4" x2="10" y2="4" /><line x1="14" y1="20" x2="5" y2="20" /><line x1="15" y1="4" x2="9" y2="20" /></svg>;
    case 'underline':
      return <svg {...props}><path d="M6 3v7a6 6 0 0 0 6 6 6 6 0 0 0 6-6V3" /><line x1="4" y1="21" x2="20" y2="21" /></svg>;
    case 'strike':
      return <svg {...props}><path d="M16 4H9a3 3 0 0 0-2.83 4" /><path d="M14 12a4 4 0 0 1 0 8H6" /><line x1="4" y1="12" x2="20" y2="12" /></svg>;
    case 'sub':
      return <svg {...props}><path d="m4 5 8 8" /><path d="m12 5-8 8" /><path d="M20 19h-4c0-1.5.44-2 1.5-2.5S20 15.33 20 14c0-.47-.17-.93-.48-1.29a2.11 2.11 0 0 0-2.62-.44c-.42.24-.74.62-.9 1.07" /></svg>;
    case 'sup':
      return <svg {...props}><path d="m4 19 8-8" /><path d="m12 19-8-8" /><path d="M20 9h-4c0-1.5.44-2 1.5-2.5S20 5.33 20 4c0-.47-.17-.93-.48-1.29a2.11 2.11 0 0 0-2.62-.44c-.42.24-.74.62-.9 1.07" /></svg>;
    case 'eraser':
      return <svg {...props}><path d="m7 21-4.3-4.3c-1-1-1-2.5 0-3.4l9.6-9.6c1-1 2.5-1 3.4 0l5.6 5.6c1 1 1 2.5 0 3.4L13 21" /><path d="M22 21H7" /><path d="m5 11 9 9" /></svg>;
    case 'highlight':
      return <svg {...props}><path d="m9 11-6 6v3h9l3-3" /><path d="m22 12-4.6 4.6a2 2 0 0 1-2.8 0l-5.2-5.2a2 2 0 0 1 0-2.8L14 4" /></svg>;
    case 'align-left':
      return <svg {...props}><line x1="17" y1="10" x2="3" y2="10" /><line x1="21" y1="6" x2="3" y2="6" /><line x1="21" y1="14" x2="3" y2="14" /><line x1="17" y1="18" x2="3" y2="18" /></svg>;
    case 'align-center':
      return <svg {...props}><line x1="18" y1="10" x2="6" y2="10" /><line x1="21" y1="6" x2="3" y2="6" /><line x1="21" y1="14" x2="3" y2="14" /><line x1="18" y1="18" x2="6" y2="18" /></svg>;
    case 'align-right':
      return <svg {...props}><line x1="21" y1="10" x2="7" y2="10" /><line x1="21" y1="6" x2="3" y2="6" /><line x1="21" y1="14" x2="3" y2="14" /><line x1="21" y1="18" x2="7" y2="18" /></svg>;
    case 'align-justify':
      return <svg {...props}><line x1="21" y1="6" x2="3" y2="6" /><line x1="21" y1="10" x2="3" y2="10" /><line x1="21" y1="14" x2="3" y2="14" /><line x1="21" y1="18" x2="3" y2="18" /></svg>;
    case 'indent-inc':
      return <svg {...props}><polyline points="3 8 7 12 3 16" /><line x1="21" y1="12" x2="11" y2="12" /><line x1="21" y1="6" x2="11" y2="6" /><line x1="21" y1="18" x2="11" y2="18" /></svg>;
    case 'indent-dec':
      return <svg {...props}><polyline points="7 8 3 12 7 16" /><line x1="21" y1="12" x2="11" y2="12" /><line x1="21" y1="6" x2="11" y2="6" /><line x1="21" y1="18" x2="11" y2="18" /></svg>;
    case 'line-spacing':
      return <svg {...props}><path d="M21 10H11" /><path d="M21 6H11" /><path d="M21 14H11" /><path d="M21 18H11" /><path d="m6 4-2 2 2 2" /><path d="m4 6v12" /><path d="m6 16-2 2 2 2" /></svg>;
    case 'list-ul':
      return <svg {...props}><line x1="8" y1="6" x2="21" y2="6" /><line x1="8" y1="12" x2="21" y2="12" /><line x1="8" y1="18" x2="21" y2="18" /><circle cx="4" cy="6" r="1" /><circle cx="4" cy="12" r="1" /><circle cx="4" cy="18" r="1" /></svg>;
    case 'list-ol':
      return <svg {...props}><line x1="10" y1="6" x2="21" y2="6" /><line x1="10" y1="12" x2="21" y2="12" /><line x1="10" y1="18" x2="21" y2="18" /><path d="M4 6h1v4" /><path d="M4 10h2" /><path d="M6 18H4c0-1 2-2 2-3s-1-1.5-2-1" /></svg>;
    case 'table':
      return <svg {...props}><rect x="3" y="3" width="18" height="18" rx="2" /><line x1="3" y1="9" x2="21" y2="9" /><line x1="3" y1="15" x2="21" y2="15" /><line x1="12" y1="3" x2="12" y2="21" /></svg>;
    case 'image':
      return <svg {...props}><rect x="3" y="3" width="18" height="18" rx="2" /><circle cx="8.5" cy="8.5" r="1.5" /><path d="m21 15-5-5L5 21" /></svg>;
    case 'link':
      return <svg {...props}><path d="M10 13a5 5 0 0 0 7.54.54l3-3a5 5 0 0 0-7.07-7.07l-1.72 1.71" /><path d="M14 11a5 5 0 0 0-7.54-.54l-3 3a5 5 0 0 0 7.07 7.07l1.71-1.71" /></svg>;
    case 'page-break':
      return <svg {...props}><path d="M4 12h16" strokeDasharray="3 2" /><path d="M6 3v5h12V3" /><path d="M6 21v-5h12v5" /></svg>;
    case 'header-footer':
      return <svg {...props}><rect x="4" y="2" width="16" height="20" rx="2" /><line x1="7" y1="6" x2="17" y2="6" /><line x1="7" y1="18" x2="17" y2="18" /></svg>;
    case 'comment':
      return <svg {...props}><path d="M21 15a2 2 0 0 1-2 2H7l-4 4V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2z" /></svg>;
    case 'speaker':
      return <svg {...props}><polygon points="11 5 6 9 2 9 2 15 6 15 11 19 11 5" /><path d="M15.54 8.46a5 5 0 0 1 0 7.07" /><path d="M19.07 4.93a10 10 0 0 1 0 14.14" /></svg>;
    case 'ruler':
      return <svg {...props}><path d="M21.3 8.7 8.7 21.3c-1 1-2.5 1-3.4 0l-2.6-2.6c-1-1-1-2.5 0-3.4L15.3 2.7c1-1 2.5-1 3.4 0l2.6 2.6c1 1 1 2.5 0 3.4Z" /><path d="m7.5 10.5 2 2" /><path d="m10.5 7.5 2 2" /><path d="m13.5 4.5 2 2" /></svg>;
    case 'book':
      return <svg {...props}><path d="M2 3h6a4 4 0 0 1 4 4v14a3 3 0 0 0-3-3H2z" /><path d="M22 3h-6a4 4 0 0 0-4 4v14a3 3 0 0 1 3-3h7z" /></svg>;
    case 'sidebar':
      return <svg {...props}><rect x="3" y="3" width="18" height="18" rx="2" /><line x1="9" y1="3" x2="9" y2="21" /></svg>;
    case 'plus':
      return <svg {...props}><line x1="12" y1="5" x2="12" y2="19" /><line x1="5" y1="12" x2="19" y2="12" /></svg>;
    case 'play':
      return <svg {...props}><polygon points="5 3 19 12 5 21 5 3" /></svg>;
    case 'sum':
      return <svg {...props}><path d="M18 5H6l6 7-6 7h12" /></svg>;
    case 'search':
      return <svg {...props}><circle cx="11" cy="11" r="8" /><line x1="21" y1="21" x2="16.65" y2="16.65" /></svg>;
    case 'replace':
      return <svg {...props}><path d="M14 4h6v6" /><path d="M10 20H4v-6" /><path d="M20 4 4 20" /></svg>;
    case 'columns':
      return <svg {...props}><rect x="3" y="3" width="18" height="18" rx="2" /><line x1="12" y1="3" x2="12" y2="21" /></svg>;
    case 'margins':
      return <svg {...props}><rect x="3" y="3" width="18" height="18" rx="2" /><rect x="7" y="7" width="10" height="10" strokeDasharray="2 2" /></svg>;
    case 'actual-size':
      return <svg {...props}><rect x="4" y="3" width="16" height="18" rx="2" /><path d="M9 10v4" /><path d="M15 10v4" /><circle cx="12" cy="11" r="0.6" /><circle cx="12" cy="13.5" r="0.6" /></svg>;
    case 'fit-page':
      return <svg {...props}><rect x="5" y="3" width="14" height="18" rx="1.5" /><path d="M2 7V4a1 1 0 0 1 1-1h2" /><path d="M22 7V4a1 1 0 0 0-1-1h-2" /><path d="M2 17v3a1 1 0 0 0 1 1h2" /><path d="M22 17v3a1 1 0 0 1-1 1h-2" /></svg>;
    case 'page-width':
      return <svg {...props}><rect x="4" y="3" width="16" height="18" rx="1.5" /><path d="M7 12h10" /><path d="m9 9-3 3 3 3" /><path d="m15 9 3 3-3 3" /></svg>;
    case 'multi-page':
      return <svg {...props}><rect x="2" y="4" width="9" height="13" rx="1.2" /><rect x="13" y="4" width="9" height="13" rx="1.2" /><line x1="4" y1="8" x2="9" y2="8" /><line x1="4" y1="11" x2="9" y2="11" /><line x1="15" y1="8" x2="20" y2="8" /><line x1="15" y1="11" x2="20" y2="11" /></svg>;
    case 'omega':
      return <svg {...props}><path d="M3 19h5v-2a6 6 0 1 1 8 0v2h5" /></svg>;
    case 'filter':
      return <svg {...props}><polygon points="22 3 2 3 10 12.46 10 19 14 21 14 12.46 22 3" /></svg>;
    case 'filter-clear':
      return <svg {...props}><path d="M13.013 3H2l8 9.46V19l4 2v-8.54l.9-1.055" /><path d="m22 3-5 5" /><path d="m17 3 5 5" /></svg>;
    case 'sort-asc':
      return <svg {...props}><path d="m3 16 4 4 4-4" /><path d="M7 20V4" /><path d="M14 4h7l-7 8h7" /><path d="M14 20l3-5 3 5" /></svg>;
    case 'sort-desc':
      return <svg {...props}><path d="m3 8 4-4 4 4" /><path d="M7 4v16" /><path d="M14 4h7l-7 8h7" /><path d="M14 20l3-5 3 5" /></svg>;
    case 'sort-custom':
      return <svg {...props}><path d="m3 16 4 4 4-4" /><path d="M7 20V4" /><path d="m21 8-4-4-4 4" /><path d="M17 4v16" /></svg>;
    case 'chart-bar':
      return <svg {...props}><line x1="18" y1="20" x2="18" y2="10" /><line x1="12" y1="20" x2="12" y2="4" /><line x1="6" y1="20" x2="6" y2="14" /><line x1="3" y1="20" x2="21" y2="20" /></svg>;
    case 'sheet-add':
      return <svg {...props}><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z" /><polyline points="14 2 14 8 20 8" /><line x1="12" y1="12" x2="12" y2="18" /><line x1="9" y1="15" x2="15" y2="15" /></svg>;
    case 'sheet-dup':
      return <svg {...props}><rect x="8" y="8" width="12" height="14" rx="2" /><path d="M16 8V4a2 2 0 0 0-2-2H6a2 2 0 0 0-2 2v12a2 2 0 0 0 2 2h2" /></svg>;
    case 'sheet-del':
      return <svg {...props}><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z" /><polyline points="14 2 14 8 20 8" /><line x1="9.5" y1="12.5" x2="14.5" y2="17.5" /><line x1="14.5" y1="12.5" x2="9.5" y2="17.5" /></svg>;
    case 'row-add':
      return <svg {...props}><rect x="3" y="4" width="18" height="6" rx="1" /><path d="M12 14v6" /><path d="M9 17h6" /></svg>;
    case 'row-del':
      return <svg {...props}><rect x="3" y="4" width="18" height="6" rx="1" /><path d="m9.5 14.5 5 5" /><path d="m14.5 14.5-5 5" /></svg>;
    case 'col-add':
      return <svg {...props}><rect x="4" y="3" width="6" height="18" rx="1" /><path d="M17 9v6" /><path d="M14 12h6" /></svg>;
    case 'col-del':
      return <svg {...props}><rect x="4" y="3" width="6" height="18" rx="1" /><path d="m14.5 9.5 5 5" /><path d="m19.5 9.5-5 5" /></svg>;
    case 'freeze':
      return <svg {...props}><rect x="3" y="3" width="18" height="18" rx="2" /><line x1="3" y1="9" x2="21" y2="9" /><path d="M7 6h10" strokeWidth="2.4" /></svg>;
    case 'print-area':
      return <svg {...props}><rect x="3" y="3" width="18" height="18" rx="2" strokeDasharray="3 2" /><rect x="7" y="7" width="10" height="10" /></svg>;
    case 'print-preview':
      return <svg {...props}><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h7" /><circle cx="17" cy="17" r="3" /><path d="m21 21-1.8-1.8" /></svg>;
    case 'dedup':
      return <svg {...props}><rect x="3" y="4" width="12" height="5" rx="1" /><rect x="3" y="12" width="12" height="5" rx="1" strokeDasharray="2 2" /><path d="m18 11 4 4" /><path d="m22 11-4 4" /></svg>;
    case 'trim':
      return <svg {...props}><path d="M4 7h16" /><path d="M6 12h12" /><path d="M9 17h6" /></svg>;
    case 'clear-cell':
      return <svg {...props}><polyline points="3 6 5 6 21 6" /><path d="M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6" /><path d="M10 11v6" /><path d="M14 11v6" /></svg>;
    case 'fx':
      return <svg {...props}><path d="M8 20c1.5 0 2.5-1 3-3l2-10c.5-2 1.5-3 3-3" /><path d="M8 11h6" /><path d="m15 14 5 6" /><path d="m20 14-5 6" /></svg>;
    case 'fn-avg':
      return <svg {...props}><line x1="6" y1="6" x2="18" y2="6" /><path d="m7 18 10-9" /><path d="m7 9 10 9" /></svg>;
    case 'fn-min':
      return <svg {...props}><path d="M12 4v14" /><path d="m6 13 6 6 6-6" /><line x1="5" y1="21" x2="19" y2="21" /></svg>;
    case 'fn-max':
      return <svg {...props}><path d="M12 20V6" /><path d="m6 11 6-6 6 6" /><line x1="5" y1="3" x2="19" y2="3" /></svg>;
    case 'fn-count':
      return <svg {...props}><line x1="4" y1="9" x2="20" y2="9" /><line x1="4" y1="15" x2="20" y2="15" /><line x1="10" y1="3" x2="8" y2="21" /><line x1="16" y1="3" x2="14" y2="21" /></svg>;
    case 'fn-if':
      return <svg {...props}><path d="M6 4v16" /><path d="M18 4l-6 8 6 8" /><circle cx="12" cy="12" r="1.5" /></svg>;
    case 'fn-round':
      return <svg {...props}><path d="M4 10c2-2 4-2 6 0s4 2 6 0 2-1 4 0" /><path d="M4 16c2-2 4-2 6 0s4 2 6 0 2-1 4 0" /></svg>;
    case 'fn-abs':
      return <svg {...props}><line x1="6" y1="4" x2="6" y2="20" /><line x1="18" y1="4" x2="18" y2="20" /><path d="m9 9 6 6" /><path d="m15 9-6 6" /></svg>;
    case 'fn-sqrt':
      return <svg {...props}><path d="M3 13h3l3 7 4-15h8" /></svg>;
    case 'resize-col':
      return <svg {...props}><line x1="12" y1="3" x2="12" y2="21" /><path d="m8 8-4 4 4 4" /><path d="m16 8 4 4-4 4" /><line x1="4" y1="12" x2="20" y2="12" /></svg>;
    case 'resize-row':
      return <svg {...props}><line x1="3" y1="12" x2="21" y2="12" /><path d="m8 8 4-4 4 4" /><path d="m8 16 4 4 4-4" /><line x1="12" y1="4" x2="12" y2="20" /></svg>;
    case 'autofit':
      return <svg {...props}><path d="m15 3 6 6-6 6" /><path d="m9 21-6-6 6-6" /><line x1="3" y1="9" x2="21" y2="9" /><line x1="3" y1="15" x2="21" y2="15" /></svg>;
    case 'values':
      return <svg {...props}><rect x="4" y="4" width="16" height="16" rx="2" /><path d="M9 9h6v6H9z" /></svg>;
    case 'comment-del':
      return <svg {...props}><path d="M21 15a2 2 0 0 1-2 2H7l-4 4V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2z" /><path d="m9.5 8.5 5 5" /><path d="m14.5 8.5-5 5" /></svg>;
    default:
      return <svg {...props}><rect x="4" y="4" width="16" height="16" rx="3" /></svg>;
  }
};
