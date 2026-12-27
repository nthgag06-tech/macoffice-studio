import React, { useState, useRef, useEffect } from 'react';

const THEME_COLORS = [
  '#ffffff', '#000000', '#e7e6e6', '#44546a', '#4472c4', '#ed7d31', '#a5a5a5', '#ffc000', '#5b9bd5', '#70ad47',
  '#f2f2f2', '#7f7f7f', '#d0cece', '#d6dce4', '#d9e1f2', '#fce4d6', '#ededed', '#fff2cc', '#ddebf7', '#e2efda',
  '#d9d9d9', '#595959', '#aeaaaa', '#adb9ca', '#b4c6e7', '#f8cbad', '#dbdbdb', '#ffe699', '#bdd7ee', '#c6e0b4',
  '#bfbfbf', '#3f3f3f', '#757070', '#8497b0', '#8ea9db', '#f4b084', '#c9c9c9', '#ffd966', '#9bc2e6', '#a9d08e',
  '#a6a6a6', '#262626', '#3a3838', '#333f4f', '#2f5597', '#c65911', '#7b7b7b', '#bf8f00', '#2e75b6', '#548235',
];

const STANDARD_COLORS = [
  '#c00000', '#ff0000', '#ffc000', '#ffff00', '#92d050', '#00b050', '#00b0f0', '#0070c0', '#002060', '#7030a0',
];

interface ColorPickerProps {
  value?: string;
  onChange: (color: string) => void;
  title: string;
  icon: React.ReactNode;
  allowClear?: boolean;
  clearLabel?: string;
}

export const ColorPicker: React.FC<ColorPickerProps> = ({
  value,
  onChange,
  title,
  icon,
  allowClear = true,
  clearLabel = '無色彩 / 自動',
}) => {
  const [open, setOpen] = useState(false);
  const ref = useRef<HTMLDivElement>(null);

  useEffect(() => {
    if (!open) return;
    const handler = (e: MouseEvent) => {
      if (ref.current && !ref.current.contains(e.target as Node)) {
        setOpen(false);
      }
    };
    document.addEventListener('mousedown', handler);
    return () => document.removeEventListener('mousedown', handler);
  }, [open]);

  return (
    <div className="popover-anchor" ref={ref}>
      <button
        type="button"
        className="ribbon-btn"
        title={title}
        onClick={() => setOpen((v) => !v)}
        style={{ flexDirection: 'column', gap: 1, padding: '2px 5px' }}
      >
        {icon}
        <span
          style={{
            width: 15,
            height: 3,
            borderRadius: 1,
            background: value && value !== 'transparent' ? value : '#185abd',
            border: value === '#ffffff' ? '0.5px solid #999' : 'none',
          }}
        />
      </button>
      {open && (
        <div className="office-popover">
          <div style={{ fontSize: 11, fontWeight: 600, color: 'var(--text-secondary)' }}>
            佈景主題色彩
          </div>
          <div className="color-swatch-grid">
            {THEME_COLORS.map((c) => (
              <button
                key={c}
                type="button"
                className="color-swatch"
                style={{ background: c }}
                title={c}
                onClick={() => {
                  onChange(c);
                  setOpen(false);
                }}
              />
            ))}
          </div>
          <div style={{ fontSize: 11, fontWeight: 600, color: 'var(--text-secondary)', marginTop: 8 }}>
            標準色彩
          </div>
          <div className="color-swatch-grid">
            {STANDARD_COLORS.map((c) => (
              <button
                key={c}
                type="button"
                className="color-swatch"
                style={{ background: c }}
                title={c}
                onClick={() => {
                  onChange(c);
                  setOpen(false);
                }}
              />
            ))}
          </div>
          <div
            style={{
              display: 'flex',
              alignItems: 'center',
              justifyContent: 'space-between',
              marginTop: 8,
              paddingTop: 7,
              borderTop: '1px solid var(--border-subtle)',
              gap: 8,
            }}
          >
            {allowClear && (
              <button
                type="button"
                className="ribbon-btn"
                style={{ fontSize: 11, flex: 1 }}
                onClick={() => {
                  onChange('');
                  setOpen(false);
                }}
              >
                {clearLabel}
              </button>
            )}
            <label
              style={{
                display: 'inline-flex',
                alignItems: 'center',
                gap: 4,
                fontSize: 11,
                cursor: 'pointer',
              }}
            >
              自訂
              <input
                type="color"
                value={value && /^#[0-9a-fA-F]{6}$/.test(value) ? value : '#185abd'}
                onChange={(e) => {
                  onChange(e.target.value);
                }}
                style={{ width: 22, height: 20, border: 'none', padding: 0, cursor: 'pointer' }}
              />
            </label>
          </div>
        </div>
      )}
    </div>
  );
};
