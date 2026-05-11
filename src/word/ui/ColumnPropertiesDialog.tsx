import React, { useEffect, useState } from 'react';
import { createRoot } from 'react-dom/client';

export interface ColumnPropertiesResult {
  readonly columnCount: number;
  readonly columnGapPx: number;
  readonly columnSeparator: boolean;
}

interface ColumnPropertiesDialogProps {
  readonly initialColumnCount: number;
  readonly initialColumnGapPx: number;
  readonly initialColumnSeparator: boolean;
  readonly onApply: (result: ColumnPropertiesResult) => void;
  readonly onClose: () => void;
}

interface FormState {
  columnCount: number;
  columnGapPx: number;
  columnSeparator: boolean;
}

// ── Styles ────────────────────────────────────────────────────────────────────

const overlayStyle: React.CSSProperties = {
  position: 'fixed',
  inset: 0,
  background: 'rgba(15, 23, 42, 0.46)',
  display: 'flex',
  alignItems: 'center',
  justifyContent: 'center',
  padding: '24px',
  zIndex: 3000,
};

const dialogStyle: React.CSSProperties = {
  width: 'min(480px, 100%)',
  maxHeight: 'min(520px, calc(100vh - 48px))',
  overflow: 'hidden',
  background: 'var(--bg-elevated, #ffffff)',
  color: 'var(--text-primary, #111827)',
  border: '1px solid var(--border, #d1d5db)',
  borderRadius: '16px',
  boxShadow: '0 24px 64px rgba(15, 23, 42, 0.24)',
  display: 'flex',
  flexDirection: 'column',
};

const headerStyle: React.CSSProperties = {
  display: 'flex',
  alignItems: 'center',
  justifyContent: 'space-between',
  gap: '12px',
  padding: '18px 20px',
  borderBottom: '1px solid var(--border, #d1d5db)',
};

const bodyStyle: React.CSSProperties = {
  overflow: 'auto',
  padding: '20px',
  display: 'grid',
  gap: '20px',
};

const fieldStyle: React.CSSProperties = {
  display: 'grid',
  gap: '6px',
};

const inputStyle: React.CSSProperties = {
  width: '100%',
  border: '1px solid var(--border, #d1d5db)',
  borderRadius: '10px',
  padding: '10px 12px',
  fontSize: '0.95rem',
  background: 'var(--bg, #ffffff)',
  color: 'inherit',
  boxSizing: 'border-box',
};

const footerStyle: React.CSSProperties = {
  display: 'flex',
  justifyContent: 'flex-end',
  gap: '12px',
  padding: '16px 20px 20px',
  borderTop: '1px solid var(--border, #d1d5db)',
};

const secondaryButtonStyle: React.CSSProperties = {
  ...inputStyle,
  width: 'auto',
  cursor: 'pointer',
  fontWeight: 600,
};

const primaryButtonStyle: React.CSSProperties = {
  ...secondaryButtonStyle,
  background: 'var(--accent, #2563eb)',
  borderColor: 'var(--accent, #2563eb)',
  color: '#ffffff',
};

const PRESET_COLUMNS = [1, 2, 3] as const;

const presetButtonStyle = (active: boolean): React.CSSProperties => ({
  flex: '1 1 0',
  display: 'flex',
  flexDirection: 'column',
  alignItems: 'center',
  gap: '6px',
  padding: '12px 8px',
  border: `2px solid ${active ? 'var(--accent, #2563eb)' : 'var(--border, #d1d5db)'}`,
  borderRadius: '10px',
  background: active ? 'rgba(37, 99, 235, 0.06)' : 'transparent',
  color: active ? 'var(--accent, #2563eb)' : 'inherit',
  cursor: 'pointer',
  fontWeight: active ? 700 : 400,
  fontSize: '0.9rem',
  transition: 'border-color 0.15s, background 0.15s',
});

function ColumnPreviewIcon({ count }: { count: number }): React.ReactElement {
  const columns = Array.from({ length: count });
  return (
    <div
      style={{
        display: 'flex',
        gap: '3px',
        width: '48px',
        height: '36px',
      }}
    >
      {columns.map((_, i) => (
        <div
          key={i}
          style={{
            flex: 1,
            background: 'currentColor',
            opacity: 0.35,
            borderRadius: '2px',
          }}
        />
      ))}
    </div>
  );
}

function toPositiveInt(raw: number, fallback: number): number {
  const n = Math.floor(raw);
  return Number.isFinite(n) && n >= 1 ? n : fallback;
}

function toNonNegativeNumber(raw: number, fallback: number): number {
  return Number.isFinite(raw) && raw >= 0 ? raw : fallback;
}

export function ColumnPropertiesDialog({
  initialColumnCount,
  initialColumnGapPx,
  initialColumnSeparator,
  onApply,
  onClose,
}: ColumnPropertiesDialogProps): React.ReactElement {
  const [state, setState] = useState<FormState>({
    columnCount: toPositiveInt(initialColumnCount, 1),
    columnGapPx: toNonNegativeNumber(initialColumnGapPx, 36),
    columnSeparator: Boolean(initialColumnSeparator),
  });

  const update = (patch: Partial<FormState>): void => {
    setState((prev) => ({ ...prev, ...patch }));
  };

  useEffect(() => {
    const onKeyDown = (event: KeyboardEvent): void => {
      if (event.key === 'Escape') {
        event.preventDefault();
        onClose();
      }
    };
    document.addEventListener('keydown', onKeyDown);
    return () => document.removeEventListener('keydown', onKeyDown);
  }, [onClose]);

  const handleApply = (): void => {
    onApply({
      columnCount: toPositiveInt(state.columnCount, 1),
      columnGapPx: toNonNegativeNumber(state.columnGapPx, 36),
      columnSeparator: state.columnSeparator,
    });
  };

  const onOverlayMouseDown = (event: React.MouseEvent<HTMLDivElement>): void => {
    if (event.target === event.currentTarget) onClose();
  };

  return (
    <div style={overlayStyle} onMouseDown={onOverlayMouseDown}>
      <div className="dialog" role="dialog" aria-modal="true" aria-label="Column Properties" style={dialogStyle}>
        {/* Header */}
        <div style={headerStyle}>
          <div>
            <h2 style={{ margin: 0, fontSize: '1.1rem' }}>Column Properties</h2>
            <p style={{ margin: '4px 0 0', color: 'var(--text-secondary, #6b7280)', fontSize: '0.92rem' }}>
              Configure the column layout for the current section.
            </p>
          </div>
          <button type="button" onClick={onClose} style={{ ...secondaryButtonStyle, padding: '8px 12px' }}>
            Close
          </button>
        </div>

        {/* Body */}
        <div style={bodyStyle}>
          {/* Preset column buttons */}
          <div style={fieldStyle}>
            <span style={{ fontSize: '0.9rem', fontWeight: 600 }}>Number of columns</span>
            <div style={{ display: 'flex', gap: '10px' }}>
              {PRESET_COLUMNS.map((n) => (
                <button
                  key={n}
                  type="button"
                  style={presetButtonStyle(state.columnCount === n)}
                  onClick={() => update({ columnCount: n })}
                >
                  <ColumnPreviewIcon count={n} />
                  {n === 1 ? 'One' : n === 2 ? 'Two' : 'Three'}
                </button>
              ))}
            </div>
          </div>

          {/* Custom count */}
          <label style={fieldStyle}>
            <span style={{ fontSize: '0.9rem', fontWeight: 600 }}>Custom count (1 – 10)</span>
            <input
              type="number"
              min={1}
              max={10}
              value={state.columnCount}
              onChange={(e) => update({ columnCount: Math.max(1, Math.min(10, Number(e.target.value) || 1)) })}
              style={inputStyle}
            />
          </label>

          {/* Column gap */}
          <label style={fieldStyle}>
            <span style={{ fontSize: '0.9rem', fontWeight: 600 }}>Gap between columns (px)</span>
            <input
              type="number"
              min={0}
              value={state.columnGapPx}
              onChange={(e) => update({ columnGapPx: Math.max(0, Number(e.target.value) || 0) })}
              style={inputStyle}
            />
          </label>

          {/* Column separator */}
          <label
            style={{
              display: 'flex',
              alignItems: 'center',
              gap: '10px',
              cursor: 'pointer',
              userSelect: 'none',
            }}
          >
            <input
              type="checkbox"
              checked={state.columnSeparator}
              onChange={(e) => update({ columnSeparator: e.target.checked })}
              style={{ width: '16px', height: '16px', cursor: 'pointer' }}
            />
            <span style={{ fontSize: '0.95rem' }}>Show line between columns</span>
          </label>
        </div>

        {/* Footer */}
        <div style={footerStyle}>
          <button type="button" onClick={onClose} style={secondaryButtonStyle}>
            Cancel
          </button>
          <button type="button" onClick={handleApply} style={primaryButtonStyle}>
            Apply
          </button>
        </div>
      </div>
    </div>
  );
}

export function openColumnPropertiesDialog(options: {
  readonly initialColumnCount: number;
  readonly initialColumnGapPx: number;
  readonly initialColumnSeparator: boolean;
}): Promise<ColumnPropertiesResult | null> {
  return new Promise((resolve) => {
    const host = document.createElement('div');
    document.body.appendChild(host);
    const root = createRoot(host);

    const cleanup = (): void => {
      root.unmount();
      host.remove();
    };

    const handleClose = (): void => {
      cleanup();
      resolve(null);
    };

    const handleApply = (result: ColumnPropertiesResult): void => {
      cleanup();
      resolve(result);
    };

    root.render(
      <ColumnPropertiesDialog
        initialColumnCount={options.initialColumnCount}
        initialColumnGapPx={options.initialColumnGapPx}
        initialColumnSeparator={options.initialColumnSeparator}
        onApply={handleApply}
        onClose={handleClose}
      />,
    );
  });
}
