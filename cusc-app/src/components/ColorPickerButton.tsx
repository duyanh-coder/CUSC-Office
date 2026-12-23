import React, { useEffect, useRef, useState } from 'react';
import { Lang } from '../types';

interface ColorPickerButtonProps {
  title: string;
  lang: Lang;
  defaultColor: string;
  resetValue: string;
  resetLabel?: string;
  icon: React.ReactNode;
  onSelectColor: (color: string) => void;
}

const PALETTE_ROWS: string[][] = [
  ['#000000', '#1f1f1f', '#333333', '#4d4d4d', '#666666', '#808080', '#999999', '#b3b3b3', '#cccccc', '#e6e6e6', '#f2f2f2', '#ffffff'],
  ['#ffff00', '#ffc000', '#ff6600', '#ff3300', '#ff0000', '#c00040', '#800080', '#503291', '#185abd', '#0f766e', '#107c41', '#70ad47'],
  ['#fff9cc', '#ffe699', '#ffd9b3', '#ffccb3', '#ffcccc', '#f2ccd9', '#e6cce6', '#d9d2e9', '#cfe2f3', '#cce6e4', '#d9ead3', '#e2efda'],
  ['#fff299', '#ffd966', '#ffbf80', '#ff9980', '#ff9999', '#e699b3', '#cc99cc', '#b4a7d6', '#9fc5e8', '#99ccc8', '#b6d7a8', '#c6e0b4'],
  ['#ffeb66', '#ffcc33', '#ffa64d', '#ff664d', '#ff6666', '#d9668c', '#b366b3', '#8e7cc3', '#6fa8dc', '#66b2ac', '#93c47d', '#a9d08e'],
  ['#e6c200', '#cc9900', '#cc5200', '#cc2900', '#cc0000', '#990033', '#660066', '#351c75', '#103f91', '#0b534d', '#0b532b', '#548235'],
  ['#998100', '#806000', '#803300', '#801a00', '#800000', '#660022', '#400040', '#20124d', '#092659', '#06332f', '#07371d', '#375623'],
  ['#4d4000', '#403000', '#401a00', '#400d00', '#400000', '#330011', '#200020', '#12092b', '#04132d', '#031918', '#031c0e', '#1c2b12'],
];

const DEFAULT_RECENT = ['#185abd', '#107c41', '#ffff00', '#ff0000', '#000000', '#e6e6e6'];

export const ColorPickerButton: React.FC<ColorPickerButtonProps> = ({
  title,
  lang,
  defaultColor,
  resetValue,
  resetLabel,
  icon,
  onSelectColor,
}) => {
  const [open, setOpen] = useState(false);
  const [activeColor, setActiveColor] = useState(defaultColor);
  const [recentColors, setRecentColors] = useState<string[]>(DEFAULT_RECENT);
  const [popPos, setPopPos] = useState({ x: 0, y: 0 });
  const wrapRef = useRef<HTMLDivElement>(null);
  const customInputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    if (!open) return;
    const onDown = (e: MouseEvent) => {
      if (wrapRef.current && !wrapRef.current.contains(e.target as Node)) {
        setOpen(false);
      }
    };
    window.addEventListener('mousedown', onDown);
    return () => window.removeEventListener('mousedown', onDown);
  }, [open]);

  const applyColor = (color: string) => {
    setActiveColor(color);
    if (color !== 'transparent') {
      setRecentColors((prev) => [color, ...prev.filter((c) => c.toLowerCase() !== color.toLowerCase())].slice(0, 8));
    }
    onSelectColor(color);
    setOpen(false);
  };

  const toggleOpen = (e: React.MouseEvent) => {
    e.stopPropagation();
    if (!open && wrapRef.current) {
      const r = wrapRef.current.getBoundingClientRect();
      setPopPos({ x: Math.min(r.left, window.innerWidth - 252), y: r.bottom + 4 });
    }
    setOpen((v) => !v);
  };

  return (
    <div ref={wrapRef} className="cusc-color-picker-wrap">
      <div className="cusc-color-split-btn">
        <button
          type="button"
          className="cusc-btn compact"
          title={title}
          onClick={() => onSelectColor(activeColor)}
        >
          <span style={{ display: 'inline-flex', flexDirection: 'column', alignItems: 'center', lineHeight: 1 }}>
            {icon}
            <span
              style={{
                width: 14,
                height: 3,
                marginTop: 1,
                background: activeColor === 'transparent' ? '#ccc' : activeColor,
                borderRadius: 1,
              }}
            />
          </span>
        </button>
        <button type="button" className="cusc-color-arrow" title={title} onClick={toggleOpen}>
          ▾
        </button>
      </div>

      {open && (
        <div
          className="cusc-color-popover"
          style={{ left: popPos.x, top: popPos.y }}
          onMouseDown={(e) => {
            if ((e.target as HTMLElement).tagName !== 'INPUT') e.preventDefault();
          }}
        >
          <div className="cusc-color-pop-header">
            <span>{title}</span>
            <button type="button" className="cusc-doctab-close" onClick={() => setOpen(false)}>
              ×
            </button>
          </div>

          <button type="button" className="cusc-color-auto-btn" onClick={() => applyColor(resetValue)}>
            <span className="cusc-color-auto-box">/</span>
            <span>{resetLabel || (lang === 'vi' ? 'Tự động / Hủy màu' : 'Automatic / No Color')}</span>
          </button>

          <div className="cusc-color-section-label">{lang === 'vi' ? 'Bảng màu chuẩn' : 'Standard Colors'}</div>
          <div className="cusc-color-grid">
            {PALETTE_ROWS.flat().map((c, idx) => (
              <button
                key={`${c}-${idx}`}
                type="button"
                className="cusc-color-swatch"
                style={{ backgroundColor: c }}
                title={c}
                onClick={() => applyColor(c)}
              />
            ))}
          </div>

          <div className="cusc-color-section-label">{lang === 'vi' ? 'Màu vừa dùng (Recent)' : 'Recent'}</div>
          <div className="cusc-color-recent-row">
            {recentColors.map((c) => (
              <button
                key={c}
                type="button"
                className="cusc-color-swatch"
                style={{ backgroundColor: c }}
                title={c}
                onClick={() => applyColor(c)}
              />
            ))}
          </div>

          <div className="cusc-color-footer">
            <button
              type="button"
              className="cusc-color-custom-btn"
              onClick={() => customInputRef.current?.click()}
            >
              🎨 {lang === 'vi' ? 'Tùy chọn màu khác...' : 'Custom Color...'}
            </button>
            <input
              ref={customInputRef}
              type="color"
              style={{ position: 'absolute', opacity: 0, width: 0, height: 0 }}
              onChange={(e) => applyColor(e.target.value)}
            />
          </div>
        </div>
      )}
    </div>
  );
};
