import React, { useEffect, useMemo, useState } from 'react';
import { createRoot } from 'react-dom/client';
import type { IDocumentLayout, IDocumentSaveOptions } from '../interfaces';

type DialogTab = 'page' | 'info';
type PagePresetId = 'letter' | 'legal' | 'a4' | 'a5' | 'tabloid' | 'custom';
type PageOrientation = 'portrait' | 'landscape';

interface PagePreset {
  readonly id: Exclude<PagePresetId, 'custom'>;
  readonly label: string;
  readonly widthPx: number;
  readonly heightPx: number;
}

export interface DocumentPropertiesDialogResult {
  readonly layout: IDocumentLayout;
  readonly saveOptions: IDocumentSaveOptions;
}

interface DocumentPropertiesDialogProps {
  readonly initialLayout?: IDocumentLayout;
  readonly initialSaveOptions?: IDocumentSaveOptions;
  readonly fallbackTitle?: string;
  readonly onApply: (result: DocumentPropertiesDialogResult) => void;
  readonly onClose: () => void;
}

interface DocumentPropertiesFormState {
  presetId: PagePresetId;
  orientation: PageOrientation;
  widthPx: number;
  heightPx: number;
  marginTopPx: number;
  marginRightPx: number;
  marginBottomPx: number;
  marginLeftPx: number;
  headerDistancePx: number;
  footerDistancePx: number;
  title: string;
  subject: string;
  description: string;
  keywords: string;
  creator: string;
  company: string;
  manager: string;
  category: string;
}

const PAGE_PRESETS: readonly PagePreset[] = [
  { id: 'letter', label: 'US Letter', widthPx: 816, heightPx: 1056 },
  { id: 'legal', label: 'US Legal', widthPx: 816, heightPx: 1344 },
  { id: 'a4', label: 'A4', widthPx: 794, heightPx: 1123 },
  { id: 'a5', label: 'A5', widthPx: 559, heightPx: 794 },
  { id: 'tabloid', label: 'Tabloid', widthPx: 1056, heightPx: 1632 },
];

const DEFAULT_LAYOUT: IDocumentLayout = {
  pageWidthPx: 816,
  pageHeightPx: 1056,
  marginTopPx: 96,
  marginRightPx: 96,
  marginBottomPx: 96,
  marginLeftPx: 96,
  paddingTopPx: 96,
  paddingRightPx: 96,
  paddingBottomPx: 96,
  paddingLeftPx: 96,
  columnCount: 1,
  columnGapPx: 36,
  columnSeparator: false,
  headerDistancePx: 48,
  footerDistancePx: 48,
};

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
  width: 'min(760px, 100%)',
  maxHeight: 'min(720px, calc(100vh - 48px))',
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

const tabBarStyle: React.CSSProperties = {
  display: 'flex',
  gap: '8px',
  padding: '16px 20px 0',
};

const tabButtonStyle = (active: boolean): React.CSSProperties => ({
  border: '1px solid var(--border, #d1d5db)',
  borderRadius: '999px',
  padding: '8px 14px',
  background: active ? 'var(--accent, #2563eb)' : 'transparent',
  color: active ? '#ffffff' : 'inherit',
  cursor: 'pointer',
  fontSize: '0.92rem',
  fontWeight: 600,
});

const bodyStyle: React.CSSProperties = {
  overflow: 'auto',
  padding: '20px',
};

const sectionGridStyle: React.CSSProperties = {
  display: 'grid',
  gap: '16px',
  gridTemplateColumns: 'repeat(auto-fit, minmax(220px, 1fr))',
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

function getPresetById(id: Exclude<PagePresetId, 'custom'>): PagePreset {
  return PAGE_PRESETS.find((preset) => preset.id === id) ?? PAGE_PRESETS[0];
}

function applyOrientation(preset: PagePreset, orientation: PageOrientation): { widthPx: number; heightPx: number } {
  if (orientation === 'landscape') {
    return { widthPx: preset.heightPx, heightPx: preset.widthPx };
  }

  return { widthPx: preset.widthPx, heightPx: preset.heightPx };
}

function detectPreset(widthPx: number, heightPx: number): { presetId: PagePresetId; orientation: PageOrientation } {
  for (const preset of PAGE_PRESETS) {
    if (preset.widthPx === widthPx && preset.heightPx === heightPx) {
      return { presetId: preset.id, orientation: 'portrait' };
    }
    if (preset.heightPx === widthPx && preset.widthPx === heightPx) {
      return { presetId: preset.id, orientation: 'landscape' };
    }
  }

  return {
    presetId: 'custom',
    orientation: widthPx > heightPx ? 'landscape' : 'portrait',
  };
}

function buildInitialState(
  layout: IDocumentLayout | undefined,
  saveOptions: IDocumentSaveOptions | undefined,
  fallbackTitle: string | undefined,
): DocumentPropertiesFormState {
  const resolvedLayout: IDocumentLayout = {
    ...DEFAULT_LAYOUT,
    ...layout,
  };
  const size = detectPreset(resolvedLayout.pageWidthPx, resolvedLayout.pageHeightPx);

  return {
    presetId: size.presetId,
    orientation: size.orientation,
    widthPx: resolvedLayout.pageWidthPx,
    heightPx: resolvedLayout.pageHeightPx,
    marginTopPx: resolvedLayout.marginTopPx,
    marginRightPx: resolvedLayout.marginRightPx,
    marginBottomPx: resolvedLayout.marginBottomPx,
    marginLeftPx: resolvedLayout.marginLeftPx,
    headerDistancePx: resolvedLayout.headerDistancePx,
    footerDistancePx: resolvedLayout.footerDistancePx,
    title: saveOptions?.title ?? fallbackTitle ?? '',
    subject: saveOptions?.subject ?? '',
    description: saveOptions?.description ?? '',
    keywords: saveOptions?.keywords ?? '',
    creator: saveOptions?.creator ?? '',
    company: saveOptions?.company ?? '',
    manager: saveOptions?.manager ?? '',
    category: saveOptions?.category ?? '',
  };
}

function toNonNegativeNumber(value: number, fallback: number): number {
  return Number.isFinite(value) && value >= 0 ? value : fallback;
}

function toPositiveNumber(value: number, fallback: number): number {
  return Number.isFinite(value) && value > 0 ? value : fallback;
}

function buildSaveOptions(state: DocumentPropertiesFormState): IDocumentSaveOptions {
  const title = state.title.trim();
  const subject = state.subject.trim();
  const description = state.description.trim();
  const keywords = state.keywords.trim();
  const creator = state.creator.trim();
  const company = state.company.trim();
  const manager = state.manager.trim();
  const category = state.category.trim();
  const includeBasicDocumentProperties = [title, subject, description, keywords, creator, company, manager, category]
    .some((value) => value.length > 0);

  return {
    includeBasicDocumentProperties,
    title,
    subject,
    description,
    keywords,
    creator,
    company,
    manager,
    category,
  };
}

export function openDocumentPropertiesDialog(options: {
  readonly initialLayout?: IDocumentLayout;
  readonly initialSaveOptions?: IDocumentSaveOptions;
  readonly fallbackTitle?: string;
}): Promise<DocumentPropertiesDialogResult | null> {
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

    const handleApply = (result: DocumentPropertiesDialogResult): void => {
      cleanup();
      resolve(result);
    };

    root.render(
      <DocumentPropertiesDialog
        initialLayout={options.initialLayout}
        initialSaveOptions={options.initialSaveOptions}
        fallbackTitle={options.fallbackTitle}
        onApply={handleApply}
        onClose={handleClose}
      />,
    );
  });
}

export function DocumentPropertiesDialog({
  initialLayout,
  initialSaveOptions,
  fallbackTitle,
  onApply,
  onClose,
}: DocumentPropertiesDialogProps): React.ReactElement {
  const [activeTab, setActiveTab] = useState<DialogTab>('page');
  const [state, setState] = useState<DocumentPropertiesFormState>(() => buildInitialState(initialLayout, initialSaveOptions, fallbackTitle));

  const baseLayout = useMemo<IDocumentLayout>(() => ({
    ...DEFAULT_LAYOUT,
    ...initialLayout,
  }), [initialLayout]);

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

  const updateState = (patch: Partial<DocumentPropertiesFormState>): void => {
    setState((current) => ({ ...current, ...patch }));
  };

  const updatePreset = (presetId: PagePresetId, orientation: PageOrientation = state.orientation): void => {
    if (presetId === 'custom') {
      updateState({ presetId, orientation });
      return;
    }

    const preset = getPresetById(presetId);
    const size = applyOrientation(preset, orientation);
    updateState({
      presetId,
      orientation,
      widthPx: size.widthPx,
      heightPx: size.heightPx,
    });
  };

  const handleApply = (): void => {
    const layout: IDocumentLayout = {
      ...baseLayout,
      pageWidthPx: toPositiveNumber(state.widthPx, DEFAULT_LAYOUT.pageWidthPx),
      pageHeightPx: toPositiveNumber(state.heightPx, DEFAULT_LAYOUT.pageHeightPx),
      marginTopPx: toNonNegativeNumber(state.marginTopPx, DEFAULT_LAYOUT.marginTopPx),
      marginRightPx: toNonNegativeNumber(state.marginRightPx, DEFAULT_LAYOUT.marginRightPx),
      marginBottomPx: toNonNegativeNumber(state.marginBottomPx, DEFAULT_LAYOUT.marginBottomPx),
      marginLeftPx: toNonNegativeNumber(state.marginLeftPx, DEFAULT_LAYOUT.marginLeftPx),
      paddingTopPx: toNonNegativeNumber(state.marginTopPx, DEFAULT_LAYOUT.marginTopPx),
      paddingRightPx: toNonNegativeNumber(state.marginRightPx, DEFAULT_LAYOUT.marginRightPx),
      paddingBottomPx: toNonNegativeNumber(state.marginBottomPx, DEFAULT_LAYOUT.marginBottomPx),
      paddingLeftPx: toNonNegativeNumber(state.marginLeftPx, DEFAULT_LAYOUT.marginLeftPx),
      headerDistancePx: toNonNegativeNumber(state.headerDistancePx, DEFAULT_LAYOUT.headerDistancePx),
      footerDistancePx: toNonNegativeNumber(state.footerDistancePx, DEFAULT_LAYOUT.footerDistancePx),
    };

    onApply({
      layout,
      saveOptions: buildSaveOptions(state),
    });
  };

  const onOverlayMouseDown = (event: React.MouseEvent<HTMLDivElement>): void => {
    if (event.target === event.currentTarget) {
      onClose();
    }
  };

  return (
    <div style={overlayStyle} onMouseDown={onOverlayMouseDown}>
      <div className="dialog" role="dialog" aria-modal="true" aria-label="Document Properties" style={dialogStyle}>
        <div style={headerStyle}>
          <div>
            <h2 style={{ margin: 0, fontSize: '1.1rem' }}>Document Properties</h2>
            <p style={{ margin: '4px 0 0', color: 'var(--text-secondary, #6b7280)', fontSize: '0.92rem' }}>
              Update page size, margins, and exported metadata.
            </p>
          </div>
          <button type="button" onClick={onClose} style={{ ...secondaryButtonStyle, padding: '8px 12px' }}>
            Close
          </button>
        </div>

        <div style={tabBarStyle}>
          <button type="button" onClick={() => setActiveTab('page')} style={tabButtonStyle(activeTab === 'page')}>
            Page
          </button>
          <button type="button" onClick={() => setActiveTab('info')} style={tabButtonStyle(activeTab === 'info')}>
            Info
          </button>
        </div>

        <div style={bodyStyle}>
          {activeTab === 'page' ? (
            <div style={{ display: 'grid', gap: '20px' }}>
              <div style={sectionGridStyle}>
                <label style={fieldStyle}>
                  <span>Paper Size</span>
                  <select
                    value={state.presetId}
                    onChange={(event) => updatePreset(event.target.value as PagePresetId)}
                    style={inputStyle}
                  >
                    {PAGE_PRESETS.map((preset) => (
                      <option key={preset.id} value={preset.id}>{preset.label}</option>
                    ))}
                    <option value="custom">Custom</option>
                  </select>
                </label>
                <label style={fieldStyle}>
                  <span>Orientation</span>
                  <select
                    value={state.orientation}
                    onChange={(event) => updatePreset(state.presetId, event.target.value as PageOrientation)}
                    style={inputStyle}
                  >
                    <option value="portrait">Portrait</option>
                    <option value="landscape">Landscape</option>
                  </select>
                </label>
                <label style={fieldStyle}>
                  <span>Width (px)</span>
                  <input
                    type="number"
                    min="1"
                    value={state.widthPx}
                    onChange={(event) => updateState({ presetId: 'custom', widthPx: Number(event.target.value) })}
                    style={inputStyle}
                  />
                </label>
                <label style={fieldStyle}>
                  <span>Height (px)</span>
                  <input
                    type="number"
                    min="1"
                    value={state.heightPx}
                    onChange={(event) => updateState({ presetId: 'custom', heightPx: Number(event.target.value) })}
                    style={inputStyle}
                  />
                </label>
              </div>

              <div>
                <h3 style={{ margin: '0 0 12px', fontSize: '1rem' }}>Margins</h3>
                <div style={sectionGridStyle}>
                  <label style={fieldStyle}>
                    <span>Top (px)</span>
                    <input type="number" min="0" value={state.marginTopPx} onChange={(event) => updateState({ marginTopPx: Number(event.target.value) })} style={inputStyle} />
                  </label>
                  <label style={fieldStyle}>
                    <span>Right (px)</span>
                    <input type="number" min="0" value={state.marginRightPx} onChange={(event) => updateState({ marginRightPx: Number(event.target.value) })} style={inputStyle} />
                  </label>
                  <label style={fieldStyle}>
                    <span>Bottom (px)</span>
                    <input type="number" min="0" value={state.marginBottomPx} onChange={(event) => updateState({ marginBottomPx: Number(event.target.value) })} style={inputStyle} />
                  </label>
                  <label style={fieldStyle}>
                    <span>Left (px)</span>
                    <input type="number" min="0" value={state.marginLeftPx} onChange={(event) => updateState({ marginLeftPx: Number(event.target.value) })} style={inputStyle} />
                  </label>
                </div>
              </div>

              <div>
                <h3 style={{ margin: '0 0 12px', fontSize: '1rem' }}>Header and Footer</h3>
                <div style={sectionGridStyle}>
                  <label style={fieldStyle}>
                    <span>Header Distance (px)</span>
                    <input type="number" min="0" value={state.headerDistancePx} onChange={(event) => updateState({ headerDistancePx: Number(event.target.value) })} style={inputStyle} />
                  </label>
                  <label style={fieldStyle}>
                    <span>Footer Distance (px)</span>
                    <input type="number" min="0" value={state.footerDistancePx} onChange={(event) => updateState({ footerDistancePx: Number(event.target.value) })} style={inputStyle} />
                  </label>
                </div>
              </div>
            </div>
          ) : (
            <div style={{ display: 'grid', gap: '20px' }}>
              <div style={sectionGridStyle}>
                <label style={fieldStyle}>
                  <span>Title</span>
                  <input type="text" value={state.title} onChange={(event) => updateState({ title: event.target.value })} style={inputStyle} />
                </label>
                <label style={fieldStyle}>
                  <span>Subject</span>
                  <input type="text" value={state.subject} onChange={(event) => updateState({ subject: event.target.value })} style={inputStyle} />
                </label>
                <label style={fieldStyle}>
                  <span>Author</span>
                  <input type="text" value={state.creator} onChange={(event) => updateState({ creator: event.target.value })} style={inputStyle} />
                </label>
                <label style={fieldStyle}>
                  <span>Company</span>
                  <input type="text" value={state.company} onChange={(event) => updateState({ company: event.target.value })} style={inputStyle} />
                </label>
                <label style={fieldStyle}>
                  <span>Manager</span>
                  <input type="text" value={state.manager} onChange={(event) => updateState({ manager: event.target.value })} style={inputStyle} />
                </label>
                <label style={fieldStyle}>
                  <span>Category</span>
                  <input type="text" value={state.category} onChange={(event) => updateState({ category: event.target.value })} style={inputStyle} />
                </label>
              </div>
              <label style={fieldStyle}>
                <span>Keywords</span>
                <input type="text" value={state.keywords} onChange={(event) => updateState({ keywords: event.target.value })} style={inputStyle} />
              </label>
              <label style={fieldStyle}>
                <span>Description</span>
                <textarea value={state.description} onChange={(event) => updateState({ description: event.target.value })} style={{ ...inputStyle, minHeight: '120px', resize: 'vertical' }} />
              </label>
            </div>
          )}
        </div>

        <div style={footerStyle}>
          <button type="button" onClick={onClose} style={secondaryButtonStyle}>Cancel</button>
          <button type="button" onClick={handleApply} style={primaryButtonStyle}>Apply</button>
        </div>
      </div>
    </div>
  );
}