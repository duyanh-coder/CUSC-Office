import React from 'react';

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

export const FluentIcon: React.FC<{ name: string; size?: number }> = ({ name, size = 16 }) => {
  const s = size;
  const props = { width: s, height: s, viewBox: '0 0 24 24', fill: 'none', stroke: 'currentColor', strokeWidth: 1.8, strokeLinecap: 'round' as const, strokeLinejoin: 'round' as const };
  switch (name) {
    case 'save':
      return <svg {...props}><path d="M19 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11l5 5v11a2 2 0 0 1-2 2z" /><polyline points="17 21 17 13 7 13 7 21" /><polyline points="7 3 7 8 15 8" /></svg>;
    case 'undo':
      return <svg {...props}><path d="M3 7v6h6" /><path d="M21 17a9 9 0 0 0-9-9 9 9 0 0 0-6 2.3L3 13" /></svg>;
    case 'redo':
      return <svg {...props}><path d="M21 7v6h-6" /><path d="M3 17a9 9 0 0 1 9-9 9 9 0 0 1 6 2.3L21 13" /></svg>;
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
    case 'bold':
      return <svg {...props}><path d="M6 4h8a4 4 0 0 1 4 4 4 4 0 0 1-4 4H6z" /><path d="M6 12h9a4 4 0 0 1 4 4 4 4 0 0 1-4 4H6z" /></svg>;
    case 'italic':
      return <svg {...props}><line x1="19" y1="4" x2="10" y2="4" /><line x1="14" y1="20" x2="5" y2="20" /><line x1="15" y1="4" x2="9" y2="20" /></svg>;
    case 'underline':
      return <svg {...props}><path d="M6 3v7a6 6 0 0 0 6 6 6 6 0 0 0 6-6V3" /><line x1="4" y1="21" x2="20" y2="21" /></svg>;
    case 'strike':
      return <svg {...props}><path d="M16 4H9a3 3 0 0 0-2.83 4" /><path d="M14 12a4 4 0 0 1 0 8H6" /><line x1="4" y1="12" x2="20" y2="12" /></svg>;
    case 'align-left':
      return <svg {...props}><line x1="17" y1="10" x2="3" y2="10" /><line x1="21" y1="6" x2="3" y2="6" /><line x1="21" y1="14" x2="3" y2="14" /><line x1="17" y1="18" x2="3" y2="18" /></svg>;
    case 'align-center':
      return <svg {...props}><line x1="18" y1="10" x2="6" y2="10" /><line x1="21" y1="6" x2="3" y2="6" /><line x1="21" y1="14" x2="3" y2="14" /><line x1="18" y1="18" x2="6" y2="18" /></svg>;
    case 'align-right':
      return <svg {...props}><line x1="21" y1="10" x2="7" y2="10" /><line x1="21" y1="6" x2="3" y2="6" /><line x1="21" y1="14" x2="3" y2="14" /><line x1="21" y1="18" x2="7" y2="18" /></svg>;
    case 'list-ul':
      return <svg {...props}><line x1="8" y1="6" x2="21" y2="6" /><line x1="8" y1="12" x2="21" y2="12" /><line x1="8" y1="18" x2="21" y2="18" /><circle cx="4" cy="6" r="1" /><circle cx="4" cy="12" r="1" /><circle cx="4" cy="18" r="1" /></svg>;
    case 'list-ol':
      return <svg {...props}><line x1="10" y1="6" x2="21" y2="6" /><line x1="10" y1="12" x2="21" y2="12" /><line x1="10" y1="18" x2="21" y2="18" /><path d="M4 6h1v4" /><path d="M4 10h2" /><path d="M6 18H4c0-1 2-2 2-3s-1-1.5-2-1" /></svg>;
    case 'table':
      return <svg {...props}><rect x="3" y="3" width="18" height="18" rx="2" /><line x1="3" y1="9" x2="21" y2="9" /><line x1="3" y1="15" x2="21" y2="15" /><line x1="12" y1="3" x2="12" y2="21" /></svg>;
    case 'plus':
      return <svg {...props}><line x1="12" y1="5" x2="12" y2="19" /><line x1="5" y1="12" x2="19" y2="12" /></svg>;
    case 'play':
      return <svg {...props}><polygon points="5 3 19 12 5 21 5 3" /></svg>;
    case 'sum':
      return <svg {...props}><path d="M18 5H6l6 7-6 7h12" /></svg>;
    case 'search':
      return <svg {...props}><circle cx="11" cy="11" r="8" /><line x1="21" y1="21" x2="16.65" y2="16.65" /></svg>;
    default:
      return <svg {...props}><rect x="4" y="4" width="16" height="16" rx="3" /></svg>;
  }
};
