import React, { useEffect, useRef, useState } from 'react';

interface DraggableDialogProps {
  title: string;
  accent?: 'excel' | 'word' | 'ppt';
  width?: number;
  height?: number;
  onClose: () => void;
  footer?: React.ReactNode;
  children: React.ReactNode;
}

/** Cross-platform draggable modal dialog without OS window chrome. */
export const DraggableDialog: React.FC<DraggableDialogProps> = ({
  title,
  accent = 'excel',
  width = 680,
  height = 460,
  onClose,
  footer,
  children,
}) => {
  const [offset, setOffset] = useState({ x: 0, y: 0 });
  const dragRef = useRef<{ startX: number; startY: number; origX: number; origY: number } | null>(null);

  useEffect(() => {
    const onMove = (e: MouseEvent) => {
      if (!dragRef.current) return;
      setOffset({
        x: dragRef.current.origX + (e.clientX - dragRef.current.startX),
        y: dragRef.current.origY + (e.clientY - dragRef.current.startY),
      });
    };
    const onUp = () => {
      dragRef.current = null;
    };
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
    return () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
    };
  }, []);

  return (
    <div className="cusc-modal-backdrop" onClick={onClose}>
      <div
        className="cusc-dialog"
        style={{
          width,
          height,
          transform: `translate(${offset.x}px, ${offset.y}px)`,
        }}
        onClick={(e) => e.stopPropagation()}
      >
        <div
          className={`cusc-dialog-hdr ${accent}`}
          style={{ cursor: 'move', userSelect: 'none' }}
          onMouseDown={(e) => {
            if ((e.target as HTMLElement).closest('button')) return;
            dragRef.current = { startX: e.clientX, startY: e.clientY, origX: offset.x, origY: offset.y };
          }}
        >
          <span>{title}</span>
          <button type="button" className="cusc-dialog-close" onClick={onClose}>
            ✕
          </button>
        </div>
        {children}
        {footer && <div className="cusc-dialog-ftr">{footer}</div>}
      </div>
    </div>
  );
};
