// Toolbar.ts — Shared, context-aware toolbar for all apps.
//
// Only visible when in edit mode. Sections are declared via ToolbarSectionDef[]
// and can be conditionally shown based on the current ToolbarContext (e.g. "show
// Table section only when selection is inside a table").
//
// Usage:
//   const toolbar = new Toolbar(container, sections, { showSave: true, onSave: () => save() });
//   toolbar.setEditMode(true);
//   toolbar.refresh({ bold: true, fontFamily: 'Arial', isInsideTable: false });

import { SVG_UNDO, SVG_REDO } from './ToolbarIcons';
import { ColorPickerDropdown } from './ColorPickerDropdown';
import { TableGridPicker } from './TableGridPicker';
import { FontPickerDropdown } from './FontPickerDropdown';

export type ToolbarContext = Record<string, unknown>;

export interface ToolbarSelectOption {
  value: string;
  label: string;
}

// ── Item definitions ──────────────────────────────────────────────────────────

export interface ToolbarButtonDef {
  type: 'button';
  id: string;
  label: string;
  title?: string;
  onClick: (ctx: ToolbarContext) => void;
  activeWhen?: (ctx: ToolbarContext) => boolean;
  disabledWhen?: (ctx: ToolbarContext) => boolean;
}

export interface ToolbarIconButtonDef {
  type: 'icon-button';
  id: string;
  label: string;
  /** Path to an SVG/PNG icon. */
  iconSrc?: string;
  /** Inline SVG markup string — avoids HTTP requests and supports currentColor theming. */
  iconSvg?: string;
  /** Unicode glyph used when no iconSrc/iconSvg is available. */
  glyph?: string;
  /** When true, the title tooltip is not shown on hover. */
  noTooltip?: boolean;
  onClick: (ctx: ToolbarContext, anchorEl?: HTMLElement) => void;
  activeWhen?: (ctx: ToolbarContext) => boolean;
  disabledWhen?: (ctx: ToolbarContext) => boolean;
}

export interface ToolbarSelectDef {
  type: 'select';
  id: string;
  /** Small label rendered above the select (inside a control group). */
  groupLabel?: string;
  options?: ToolbarSelectOption[];
  optionsFrom?: (ctx: ToolbarContext) => ToolbarSelectOption[];
  /** CSS class added to the select for font previewing. */
  previewMode?: 'font-family' | 'font-size' | 'header-style';
  defaultValue?: string;
  /** Returns the currently active value from the context. Empty string = mixed / unknown. */
  valueFrom: (ctx: ToolbarContext) => string;
  /** Called on every interactive change (e.g. keyboard navigation) for live preview. */
  onPreview?: (value: string, ctx: ToolbarContext) => void;
  /** Called when the select loses focus without committing (used to reset previews). */
  onBlur?: (ctx: ToolbarContext) => void;
  onChange: (value: string, ctx: ToolbarContext) => void;
}

export interface ToolbarColorDef {
  type: 'color';
  id: string;
  groupLabel?: string;
  defaultValue?: string;
  valueFrom: (ctx: ToolbarContext) => string;
  onChange: (value: string, ctx: ToolbarContext) => void;
}

/**
 * A font-color picker button that opens a rich dropdown panel with theme colors,
 * a basic palette, recently used colors, and a native custom-color picker.
 */
export interface ToolbarColorPickerDef {
  type: 'color-picker';
  id: string;
  groupLabel?: string;
  defaultValue?: string;
  /**
   * Optional inline SVG icon markup. When provided it replaces the default "A"
   * text glyph inside the button, allowing different icons for text color vs.
   * text highlight color pickers.
   */
  iconSvg?: string;
  /** Returns the currently active hex color from the context. */
  valueFrom: (ctx: ToolbarContext) => string;
  /**
   * Returns the document's theme colors keyed by OOXML names
   * (e.g. dk1, lt1, accent1…6).  Return null / undefined when no theme is
   * available — the theme section will simply be omitted.
   */
  themeColorsFrom?: (ctx: ToolbarContext) => Record<string, string> | null | undefined;
  /** Called when hovering over a color swatch for live preview. */
  onPreview?: (value: string) => void;
  onChange: (value: string, ctx: ToolbarContext) => void;
}

export interface ToolbarSeparatorDef {
  type: 'separator';
}

/**
 * A table-size picker button that opens a hover grid.
 * Clicking a cell fires onChange(rows, cols, ctx).
 */
export interface ToolbarTablePickerDef {
  type: 'table-picker';
  id: string;
  /** Tooltip / aria-label for the button. */
  label?: string;
  /** Optional inline SVG icon markup. */
  iconSvg?: string;
  /** Maximum rows shown in the picker grid. Default 8. */
  maxRows?: number;
  /** Maximum columns shown in the picker grid. Default 8. */
  maxCols?: number;
  /** Called when the user confirms a table size. */
  onChange: (rows: number, cols: number, ctx: ToolbarContext) => void;
}

export type ToolbarItemDef =
  | ToolbarButtonDef
  | ToolbarIconButtonDef
  | ToolbarSelectDef
  | ToolbarColorDef
  | ToolbarColorPickerDef
  | ToolbarTablePickerDef
  | ToolbarSeparatorDef;

// ── Section definition ────────────────────────────────────────────────────────

export interface ToolbarSectionDef {
  id: string;
  title: string;
  items: ToolbarItemDef[];
  /** When provided, the section is hidden unless this returns true. */
  visibleWhen?: (ctx: ToolbarContext) => boolean;
}

export interface RibbonGroupDef {
  id: string;
  title: string;
  items: ToolbarItemDef[];
  /** Lower number = higher priority (stays visible longer before overflow). */
  priority?: number;
  /** When provided, the group is hidden unless this returns true. */
  visibleWhen?: (ctx: ToolbarContext) => boolean;
}

export interface RibbonTabDef {
  id: string;
  title: string;
  groups: RibbonGroupDef[];
  /** When provided, the tab is hidden unless this returns true. */
  visibleWhen?: (ctx: ToolbarContext) => boolean;
  /** Optional marker for context-specific tabs (e.g. Table/Shape). */
  contextual?: boolean;
}

// ── Options ───────────────────────────────────────────────────────────────────

export interface ToolbarOptions {
  /** Show a "Save" button in the primary strip. */
  showSave?: boolean;
  /** Show Undo / Redo buttons. */
  showUndoRedo?: boolean;
  /** Show the Edit Mode toggle button. */
  showEditModeToggle?: boolean;
  /** Show a "← Open" back button. */
  showBack?: boolean;
  /** Reserve a title slot at the right end of the primary strip. */
  showTitle?: boolean;
  onSave?: () => void;
  onUndo?: () => void;
  onRedo?: () => void;
  /** Called after the toolbar's internal edit-mode state flips, with the new value. */
  onEditModeChange?: (enabled: boolean) => void;
  onNewFile?: () => void;
}

// ── Toolbar class ─────────────────────────────────────────────────────────────

export class Toolbar {
  readonly primaryStrip: HTMLElement;
  readonly editorStrip: HTMLElement;

  private editButton: HTMLButtonElement | null = null;
  private undoButton: HTMLButtonElement | null = null;
  private redoButton: HTMLButtonElement | null = null;
  private readonly mobileMenuButton: HTMLButtonElement;

  /** sectionId → section <section> element */
  private readonly sectionEls = new Map<string, HTMLElement>();
  /** tabId → tab button element */
  private readonly tabEls = new Map<string, HTMLButtonElement>();
  /** tabId → tab panel element */
  private readonly tabPanelEls = new Map<string, HTMLElement>();
  /** `${tabId}:${groupId}` → group element */
  private readonly ribbonGroupEls = new Map<string, HTMLElement>();
  /** tabId → effective groups (includes injected History group when enabled) */
  private readonly ribbonGroupsByTab = new Map<string, RibbonGroupDef[]>();
  /** tabId → tab group host element */
  private readonly ribbonGroupHostEls = new Map<string, HTMLElement>();
  /** itemId → the primary interactive element (button / select / input) */
  private readonly itemEls = new Map<string, HTMLElement>();
  /** itemId → FontPickerDropdown instance (for font-family selects with hover preview) */
  private readonly fontPickers = new Map<string, FontPickerDropdown>();

  private editMode = false;
  private currentCtx: ToolbarContext = {};
  private readonly ribbonTabs: RibbonTabDef[];
  private readonly sectionDefs: ToolbarSectionDef[];
  private activeRibbonTabId: string | null = null;
  private readonly opts: ToolbarOptions;

  private readonly resizeHandler: () => void;

  constructor(container: HTMLElement, sectionsOrTabs: ToolbarSectionDef[] | RibbonTabDef[], opts: ToolbarOptions = {}) {
    this.opts = opts;
    if (this.isRibbonTabs(sectionsOrTabs)) {
      this.ribbonTabs = sectionsOrTabs;
      this.sectionDefs = [];
    } else {
      this.ribbonTabs = [];
      this.sectionDefs = sectionsOrTabs;
    }

    // ── Primary strip ────────────────────────────────────────────────────────
    this.primaryStrip = document.createElement('div');
    this.primaryStrip.className = 'toolbar-primary';

    if (opts.showBack) {
      const backBtn = this.makePrimaryButton('← Open', 'Open another file');
      backBtn.addEventListener('click', () => opts.onNewFile?.());
      this.primaryStrip.appendChild(backBtn);
    }

    if (opts.showSave) {
      const saveBtn = this.makePrimaryButton('Save', 'Save');
      saveBtn.addEventListener('click', () => opts.onSave?.());
      this.primaryStrip.appendChild(saveBtn);
    }

    if (opts.showEditModeToggle) {
      const editBtn = this.makePrimaryButton('Edit: Off', 'Toggle edit mode');
      editBtn.addEventListener('click', () => this.toggleEditMode());
      this.primaryStrip.appendChild(editBtn);
      this.editButton = editBtn;
    }

    // Mobile menu toggle — hidden on desktop, shown on mobile in edit mode
    this.mobileMenuButton = this.makePrimaryButton('☰ Tools', 'Toggle toolbar');
    this.mobileMenuButton.classList.add('toolbar-btn--menu-toggle', 'toolbar-btn--hidden');
    this.mobileMenuButton.setAttribute('aria-expanded', 'false');
    this.mobileMenuButton.addEventListener('click', () => this.toggleMobileMenu());
    this.primaryStrip.appendChild(this.mobileMenuButton);

    if (opts.showTitle) {
      const titleEl = document.createElement('span');
      titleEl.className = 'toolbar-title';
      this.primaryStrip.appendChild(titleEl);
    }

    // ── Editor strip ─────────────────────────────────────────────────────────
    this.editorStrip = document.createElement('div');
    this.editorStrip.className = 'toolbar-editor';

    // Undo / Redo icon-buttons pinned at the start of the editor strip in legacy section mode.
    // In ribbon mode this group is injected into the Home tab instead.
    if (opts.showUndoRedo && this.ribbonTabs.length === 0) {
      const undoRedoSection = document.createElement('section');
      undoRedoSection.className = 'toolbar-section toolbar-section--undo-redo';

      const title = document.createElement('span');
      title.className = 'toolbar-section__title';
      title.textContent = 'History';
      undoRedoSection.appendChild(title);

      const undoBtn = this.makeIconButton(SVG_UNDO, 'Undo (Ctrl+Z)');
      undoBtn.disabled = true;
      undoBtn.addEventListener('click', () => opts.onUndo?.());
      this.undoButton = undoBtn;

      const redoBtn = this.makeIconButton(SVG_REDO, 'Redo (Ctrl+Y)');
      redoBtn.disabled = true;
      redoBtn.addEventListener('click', () => opts.onRedo?.());
      this.redoButton = redoBtn;

      const controls = document.createElement('div');
      controls.className = 'toolbar-section__controls';
      controls.appendChild(undoBtn);
      controls.appendChild(redoBtn);
      undoRedoSection.appendChild(controls);
      this.editorStrip.appendChild(undoRedoSection);
    }

    if (this.ribbonTabs.length > 0) {
      this.buildRibbon();
    } else {
      for (const sectionDef of this.sectionDefs) {
        const sectionEl = this.buildSection(sectionDef);
        this.sectionEls.set(sectionDef.id, sectionEl);
        this.editorStrip.appendChild(sectionEl);
      }
    }

    // Auto-close mobile menu after any interaction in the editor strip
    this.editorStrip.addEventListener('click', () => this.closeMobileAfterInteraction());
    this.editorStrip.addEventListener('change', () => this.closeMobileAfterInteraction());

    container.appendChild(this.primaryStrip);
    container.appendChild(this.editorStrip);

    // If the primary strip has no persistent controls, keep it hidden permanently.
    if (!opts.showEditModeToggle && !opts.showSave && !opts.showBack) {
      this.primaryStrip.classList.add('hidden');
    }

    this.resizeHandler = () => this.syncMobileState();
    window.addEventListener('resize', this.resizeHandler);
    this.syncMobileState();
  }

  // ── Public API ────────────────────────────────────────────────────────────

  setEditMode(enabled: boolean): void {
    this.editMode = enabled;
    if (this.editButton) {
      this.editButton.textContent = enabled ? 'Edit: On' : 'Edit: Off';
      this.editButton.classList.toggle('toolbar-btn--active', enabled);
    }
    // Primary strip is only needed when it contains persistent controls.
    // When no such controls are configured, keep it hidden at all times.
    if (!this.opts.showEditModeToggle && !this.opts.showSave && !this.opts.showBack) {
      this.primaryStrip.classList.add('hidden');
    }
    if (!enabled) {
      this.editorStrip.classList.remove('toolbar-editor--open');
    }
    this.syncMobileState();
  }

  setUndoRedoState(canUndo: boolean, canRedo: boolean): void {
    if (this.undoButton) this.undoButton.disabled = !canUndo;
    if (this.redoButton) this.redoButton.disabled = !canRedo;
  }

  setTitle(title: string): void {
    const el = this.primaryStrip.querySelector('.toolbar-title');
    if (el) el.textContent = title;
  }

  /**
   * Sync all section visibility and item active/value states from context.
   * Call this whenever selection or document state changes.
   */
  refresh(ctx: ToolbarContext): void {
    this.currentCtx = ctx;

    if (this.ribbonTabs.length > 0) {
      this.syncRibbonTabs(ctx);

      for (const tabDef of this.ribbonTabs) {
        const groups = this.ribbonGroupsByTab.get(tabDef.id) ?? tabDef.groups;
        for (const groupDef of groups) {
          const groupEl = this.ribbonGroupEls.get(`${tabDef.id}:${groupDef.id}`);
          if (!groupEl) continue;

          const visible = groupDef.visibleWhen ? groupDef.visibleWhen(ctx) : true;
          groupEl.classList.toggle('toolbar-section--hidden', !visible);
          this.refreshItems(groupDef.items, ctx);
        }
      }

      if (this.activeRibbonTabId) {
        this.applyRibbonOverflow(this.activeRibbonTabId);
      }
      return;
    }

    for (const sectionDef of this.sectionDefs) {
      const sectionEl = this.sectionEls.get(sectionDef.id);
      if (!sectionEl) continue;

      const visible = sectionDef.visibleWhen ? sectionDef.visibleWhen(ctx) : true;
      sectionEl.classList.toggle('toolbar-section--hidden', !visible);

      this.refreshItems(sectionDef.items, ctx);
    }
  }

  private refreshItems(items: ToolbarItemDef[], ctx: ToolbarContext): void {
    for (const item of items) {
      if (item.type === 'separator') continue;
      const itemEl = this.itemEls.get(item.id);
      if (!itemEl) continue;

      switch (item.type) {
        case 'button':
          if (item.activeWhen) {
            itemEl.classList.toggle('toolbar-btn--active', item.activeWhen(ctx));
          }
          if (item.disabledWhen) {
            (itemEl as HTMLButtonElement).disabled = item.disabledWhen(ctx);
          }
          break;

        case 'icon-button':
          if (item.activeWhen) {
            itemEl.classList.toggle('toolbar-btn--active', item.activeWhen(ctx));
          }
          if (item.disabledWhen) {
            (itemEl as HTMLButtonElement).disabled = item.disabledWhen(ctx);
          }
          break;

        case 'select': {
          const rawVal = item.valueFrom(ctx);
          if (item.previewMode === 'font-family' || item.previewMode === 'font-size') {
            const picker = this.fontPickers.get(item.id);
            if (picker) picker.setValue(rawVal);
          } else {
            if (item.optionsFrom) {
              const selectEl = itemEl as HTMLSelectElement;
              const newOptions = item.optionsFrom(ctx);
              selectEl.innerHTML = '';
              for (const opt of newOptions) {
                const option = document.createElement('option');
                option.value = opt.value;
                option.textContent = opt.label;
                selectEl.appendChild(option);
              }
            }
            this.syncSelectValue(itemEl as HTMLSelectElement, rawVal, item.defaultValue ?? '');
            if (item.previewMode === 'header-style') {
              this.applyHeaderPreview(itemEl as HTMLSelectElement);
            }
          }
          break;
        }

        case 'color': {
          const raw = item.valueFrom(ctx);
          (itemEl as HTMLInputElement).value = this.toHexColor(
            raw.length > 0 ? raw : (item.defaultValue ?? '#000000'),
          );
          break;
        }

        case 'color-picker': {
          const raw = item.valueFrom(ctx);
          const hex = this.toHexColor(raw.length > 0 ? raw : (item.defaultValue ?? '#000000'));
          const swatch = itemEl.querySelector('.toolbar-color-picker__swatch') as HTMLElement | null;
          if (swatch) swatch.style.backgroundColor = hex;
          itemEl.dataset.color = hex;
          if (!item.iconSvg) {
            const icon = itemEl.querySelector('.toolbar-color-picker__icon') as HTMLElement | null;
            if (icon) icon.style.color = hex;
          }
          break;
        }
      }
    }
  }

  dispose(): void {
    window.removeEventListener('resize', this.resizeHandler);
    for (const picker of this.fontPickers.values()) { picker.dispose(); }
    this.fontPickers.clear();
    this.primaryStrip.remove();
    this.editorStrip.remove();
  }

  // ── Private: toggle ───────────────────────────────────────────────────────

  private toggleEditMode(): void {
    this.setEditMode(!this.editMode);
    this.opts.onEditModeChange?.(this.editMode);
  }

  /** Selects a ribbon tab by id when the toolbar is in ribbon mode. */
  selectRibbonTab(tabId: string): void {
    if (this.ribbonTabs.length === 0) return;
    if (!this.tabEls.has(tabId)) return;
    this.activateRibbonTab(tabId);
  }

  private isRibbonTabs(defs: ToolbarSectionDef[] | RibbonTabDef[]): defs is RibbonTabDef[] {
    return defs.length > 0 && 'groups' in defs[0];
  }

  private resolveHistoryTabId(): string | null {
    const nonContextualTabs = this.ribbonTabs.filter((tab) => !tab.contextual);
    const homeTab = nonContextualTabs.find((tab) => /home/i.test(tab.id) || /home/i.test(tab.title));
    if (homeTab) return homeTab.id;
    if (nonContextualTabs.length > 0) return nonContextualTabs[0].id;
    return this.ribbonTabs.length > 0 ? this.ribbonTabs[0].id : null;
  }

  private buildEffectiveRibbonGroups(): void {
    this.ribbonGroupsByTab.clear();
    const historyTabId = this.opts.showUndoRedo ? this.resolveHistoryTabId() : null;

    for (const tabDef of this.ribbonTabs) {
      const groups = [...tabDef.groups];

      if (historyTabId === tabDef.id) {
        groups.unshift({
          id: 'toolbar-history-group',
          title: 'History',
          priority: 0,
          items: [
            {
              type: 'icon-button',
              id: 'toolbar-history-undo',
              label: 'Undo (Ctrl+Z)',
              iconSvg: SVG_UNDO,
              onClick: () => this.opts.onUndo?.(),
            },
            {
              type: 'icon-button',
              id: 'toolbar-history-redo',
              label: 'Redo (Ctrl+Y)',
              iconSvg: SVG_REDO,
              onClick: () => this.opts.onRedo?.(),
            },
          ],
        });
      }

      this.ribbonGroupsByTab.set(tabDef.id, groups);
    }
  }

  private buildRibbon(): void {
    this.editorStrip.classList.add('toolbar-editor--ribbon');
    this.buildEffectiveRibbonGroups();

    const tabsRow = document.createElement('div');
    tabsRow.className = 'toolbar-ribbon-tabs';

    const panelsHost = document.createElement('div');
    panelsHost.className = 'toolbar-ribbon-panels';

    for (const tabDef of this.ribbonTabs) {
      const tabBtn = document.createElement('button');
      tabBtn.type = 'button';
      tabBtn.className = 'toolbar-ribbon-tab';
      tabBtn.textContent = tabDef.title;
      tabBtn.dataset.tabId = tabDef.id;
      if (tabDef.contextual) tabBtn.classList.add('toolbar-ribbon-tab--contextual');
      tabBtn.addEventListener('click', () => this.activateRibbonTab(tabDef.id));
      tabsRow.appendChild(tabBtn);
      this.tabEls.set(tabDef.id, tabBtn);

      const panel = document.createElement('div');
      panel.className = 'toolbar-ribbon-panel toolbar-ribbon-panel--hidden';
      panel.dataset.tabId = tabDef.id;

      const groupsHost = document.createElement('div');
      groupsHost.className = 'toolbar-ribbon-groups';
      panel.appendChild(groupsHost);
      this.ribbonGroupHostEls.set(tabDef.id, groupsHost);

      const groups = this.ribbonGroupsByTab.get(tabDef.id) ?? tabDef.groups;
      for (const groupDef of groups) {
        const groupEl = this.buildRibbonGroup(tabDef, groupDef);
        groupsHost.appendChild(groupEl);
      }

      panelsHost.appendChild(panel);
      this.tabPanelEls.set(tabDef.id, panel);
    }

    this.editorStrip.appendChild(tabsRow);
    this.editorStrip.appendChild(panelsHost);

    const defaultTabId = this.resolveHistoryTabId() ?? this.ribbonTabs[0]?.id ?? null;
    if (defaultTabId) {
      this.activateRibbonTab(defaultTabId);
    }
  }

  private buildRibbonGroup(tabDef: RibbonTabDef, groupDef: RibbonGroupDef): HTMLElement {
    const group = document.createElement('section');
    group.className = 'toolbar-ribbon-group toolbar-section';
    group.dataset.tabId = tabDef.id;
    group.dataset.groupId = groupDef.id;
    group.dataset.priority = String(groupDef.priority ?? 100);
    if (groupDef.visibleWhen) {
      group.classList.add('toolbar-section--hidden');
    }

    const title = document.createElement('span');
    title.className = 'toolbar-section__title';
    title.textContent = groupDef.title;

    const controls = document.createElement('div');
    controls.className = 'toolbar-section__controls';
    for (const item of groupDef.items) {
      const el = this.buildItem(item);
      if (el) controls.appendChild(el);
    }

    group.appendChild(title);
    group.appendChild(controls);
    this.ribbonGroupEls.set(`${tabDef.id}:${groupDef.id}`, group);

    if (groupDef.id === 'toolbar-history-group') {
      this.undoButton = this.itemEls.get('toolbar-history-undo') as HTMLButtonElement | null;
      this.redoButton = this.itemEls.get('toolbar-history-redo') as HTMLButtonElement | null;
      if (this.undoButton) this.undoButton.disabled = true;
      if (this.redoButton) this.redoButton.disabled = true;
    }

    return group;
  }

  private activateRibbonTab(tabId: string): void {
    this.activeRibbonTabId = tabId;
    for (const [id, btn] of this.tabEls.entries()) {
      btn.classList.toggle('toolbar-ribbon-tab--active', id === tabId);
    }
    for (const [id, panel] of this.tabPanelEls.entries()) {
      panel.classList.toggle('toolbar-ribbon-panel--hidden', id !== tabId);
    }
    this.applyRibbonOverflow(tabId);
  }

  private syncRibbonTabs(ctx: ToolbarContext): void {
    let firstVisibleTabId: string | null = null;
    for (const tabDef of this.ribbonTabs) {
      const visible = tabDef.visibleWhen ? tabDef.visibleWhen(ctx) : true;
      const tabEl = this.tabEls.get(tabDef.id);
      const panelEl = this.tabPanelEls.get(tabDef.id);
      if (tabEl) tabEl.classList.toggle('toolbar-ribbon-tab--hidden', !visible);
      if (panelEl) panelEl.classList.toggle('toolbar-ribbon-panel--context-hidden', !visible);
      if (visible && firstVisibleTabId === null) firstVisibleTabId = tabDef.id;
    }

    if (!this.activeRibbonTabId || this.tabEls.get(this.activeRibbonTabId)?.classList.contains('toolbar-ribbon-tab--hidden')) {
      this.activeRibbonTabId = firstVisibleTabId;
    }

    if (this.activeRibbonTabId) {
      this.activateRibbonTab(this.activeRibbonTabId);
    }
  }

  private applyRibbonOverflow(tabId: string): void {
    const tabDef = this.ribbonTabs.find((tab) => tab.id === tabId);
    const groupsHost = this.ribbonGroupHostEls.get(tabId);
    if (!tabDef || !groupsHost) return;

    const groups = this.ribbonGroupsByTab.get(tabId) ?? tabDef.groups;

    // Keep all groups in the host so horizontal scrolling can reveal them.
    for (const groupDef of groups) {
      const key = `${tabId}:${groupDef.id}`;
      const groupEl = this.ribbonGroupEls.get(key);
      if (!groupEl) continue;
      groupsHost.appendChild(groupEl);
    }
  }

  // ── Private: DOM builders ─────────────────────────────────────────────────

  private buildSection(def: ToolbarSectionDef): HTMLElement {
    const section = document.createElement('section');
    section.className = 'toolbar-section';
    if (def.visibleWhen) {
      section.classList.add('toolbar-section--hidden');
    }

    const title = document.createElement('span');
    title.className = 'toolbar-section__title';
    title.textContent = def.title;

    const controls = document.createElement('div');
    controls.className = 'toolbar-section__controls';

    for (const item of def.items) {
      const el = this.buildItem(item);
      if (el) controls.appendChild(el);
    }

    section.appendChild(title);
    section.appendChild(controls);
    return section;
  }

  private buildItem(item: ToolbarItemDef): HTMLElement | null {
    switch (item.type) {
      case 'button': {
        const btn = this.makeEditorButton(item.label);
        if (item.title) btn.title = item.title;
        btn.dataset.itemId = item.id;
        btn.addEventListener('click', () => item.onClick(this.currentCtx));
        this.itemEls.set(item.id, btn);
        return btn;
      }

      case 'icon-button': {
        const btn = document.createElement('button');
        btn.className = 'toolbar-btn toolbar-btn--icon';
        btn.type = 'button';
        if (!item.noTooltip) btn.title = item.label;
        btn.dataset.itemId = item.id;
        btn.setAttribute('aria-label', item.label);
        btn.addEventListener('mousedown', (e) => e.preventDefault());
        btn.addEventListener('click', () => item.onClick(this.currentCtx, btn));

        if (item.iconSvg) {
          const iconSpan = document.createElement('span');
          iconSpan.className = 'toolbar-icon toolbar-icon--inline-svg';
          iconSpan.setAttribute('aria-hidden', 'true');
          iconSpan.innerHTML = item.iconSvg;
          btn.appendChild(iconSpan);
        } else if (item.iconSrc) {
          const img = document.createElement('img');
          img.className = 'toolbar-icon';
          img.src = item.iconSrc;
          img.alt = item.label;
          img.width = 18;
          img.height = 18;
          btn.appendChild(img);
        } else if (item.glyph) {
          btn.textContent = item.glyph;
        }

        this.itemEls.set(item.id, btn);
        return btn;
      }

      case 'select': {
        // Font-family selects use a custom dropdown so hover preview fires per-option
        if (item.previewMode === 'font-family' || item.previewMode === 'font-size') {
          const picker = new FontPickerDropdown({
            options: item.options ?? [],
            value: item.defaultValue ?? '',
            minWidth: item.previewMode === 'font-size' ? '100px' : '190px',
            showFontStyling: item.previewMode === 'font-family',
            onPreview: (v) => item.onPreview?.(v, this.currentCtx),
            onBlur: () => item.onBlur?.(this.currentCtx),
            onChange: (v) => item.onChange(v, this.currentCtx),
          });
          picker.triggerEl.dataset.itemId = item.id;
          this.fontPickers.set(item.id, picker);
          this.itemEls.set(item.id, picker.triggerEl);
          if (item.groupLabel) return this.wrapInGroup(item.groupLabel, picker.triggerEl);
          return picker.triggerEl;
        }

        const select = document.createElement('select');
        select.className = 'toolbar-select';
        if (item.previewMode === 'header-style') {
          select.classList.add('toolbar-select--header-preview');
        }

        const initialOptions = item.options ?? [];
        for (const opt of initialOptions) {
          const option = document.createElement('option');
          option.value = opt.value;
          option.textContent = opt.label;
          if (item.previewMode === 'header-style') {
            this.applyHeaderOptionStyle(option, opt.value);
          }
          select.appendChild(option);
        }

        if (item.defaultValue) select.value = item.defaultValue;
        select.dataset.itemId = item.id;
        select.addEventListener('change', () => item.onChange(select.value, this.currentCtx));
        if (item.onPreview) {
          select.addEventListener('input', () => item.onPreview!(select.value, this.currentCtx));
        }
        if (item.onBlur) {
          select.addEventListener('blur', () => item.onBlur!(this.currentCtx));
        }
        this.itemEls.set(item.id, select);

        if (item.groupLabel) return this.wrapInGroup(item.groupLabel, select);
        return select;
      }

      case 'color': {
        const input = document.createElement('input');
        input.type = 'color';
        input.className = 'toolbar-color';
        input.value = item.defaultValue ?? '#000000';
        input.dataset.itemId = item.id;

        // Preserve text selection while opening the native color picker
        input.addEventListener('mousedown', (e) => {
          if (e.button !== 0) return;
          e.preventDefault();
          const picker = input as HTMLInputElement & { showPicker?: () => void };
          if (typeof picker.showPicker === 'function') {
            picker.showPicker();
          } else {
            input.click();
          }
        });

        // Only fire on 'change' (confirmed pick), not on 'input' (every drag frame).
        // Firing on every input event would re-render the document while the picker
        // is open, destroying the text selection the color needs to target.
        input.addEventListener('change', () => item.onChange(input.value, this.currentCtx));
        this.itemEls.set(item.id, input);

        if (item.groupLabel) return this.wrapInGroup(item.groupLabel, input);
        return input;
      }

      case 'color-picker': {
        const btn = document.createElement('button');
        btn.type = 'button';
        btn.className = 'toolbar-btn toolbar-btn--color-picker';
        btn.dataset.itemId = item.id;
        btn.dataset.color = item.defaultValue ?? '#000000';
        btn.title = item.groupLabel ?? 'Font Color';
        btn.setAttribute('aria-label', item.groupLabel ?? 'Font Color');
        btn.addEventListener('mousedown', (e) => e.preventDefault());

        // Icon: use provided SVG markup, or fall back to the default "A" text glyph
        const icon = document.createElement('span');
        icon.className = 'toolbar-color-picker__icon';
        icon.setAttribute('aria-hidden', 'true');
        if (item.iconSvg) {
          icon.innerHTML = item.iconSvg;
        } else {
          icon.textContent = 'A';
        }

        const swatch = document.createElement('span');
        swatch.className = 'toolbar-color-picker__swatch';
        swatch.style.backgroundColor = item.defaultValue ?? '#000000';

        btn.appendChild(icon);
        btn.appendChild(swatch);

        btn.addEventListener('click', () => {
          const dropdown = new ColorPickerDropdown({
            anchorEl: btn,
            currentColor: btn.dataset.color ?? '#000000',
            themeColors: item.themeColorsFrom?.(this.currentCtx) ?? null,
            onPreview: item.onPreview ? (hex) => item.onPreview!(hex) : undefined,
            onChange: (hex) => {
              if (hex === 'transparent') {
                swatch.style.backgroundColor = '';
                swatch.classList.add('toolbar-color-picker__swatch--no-fill');
              } else {
                swatch.style.backgroundColor = hex;
                swatch.classList.remove('toolbar-color-picker__swatch--no-fill');
              }
              btn.dataset.color = hex;
              item.onChange(hex, this.currentCtx);
            },
          });
          dropdown.open();
        });

        this.itemEls.set(item.id, btn);

        if (item.groupLabel) return this.wrapInGroup(item.groupLabel, btn);
        return btn;
      }

      case 'table-picker': {
        const btn = document.createElement('button');
        btn.className = 'toolbar-btn toolbar-btn--icon';
        btn.type = 'button';
        const pickerLabel = item.label ?? 'Insert Table';
        btn.title = pickerLabel;
        btn.setAttribute('aria-label', pickerLabel);
        btn.setAttribute('aria-haspopup', 'dialog');
        btn.addEventListener('mousedown', (e) => e.preventDefault());

        if (item.iconSvg) {
          const iconSpan = document.createElement('span');
          iconSpan.className = 'toolbar-icon toolbar-icon--inline-svg';
          iconSpan.setAttribute('aria-hidden', 'true');
          iconSpan.innerHTML = item.iconSvg;
          btn.appendChild(iconSpan);
        }

        let activePicker: TableGridPicker | null = null;
        btn.addEventListener('click', () => {
          if (activePicker) {
            activePicker.close();
            activePicker = null;
            return;
          }
          activePicker = new TableGridPicker({
            anchorEl: btn,
            maxRows: item.maxRows,
            maxCols: item.maxCols,
            onSelect: (rows, cols) => {
              activePicker = null;
              item.onChange(rows, cols, this.currentCtx);
            },
          });
          // Clear reference when the picker closes from outside
          const originalClose = activePicker.close.bind(activePicker);
          activePicker.close = () => {
            originalClose();
            activePicker = null;
          };
          activePicker.open();
        });

        this.itemEls.set(item.id, btn);
        return btn;
      }

      case 'separator': {
        const sep = document.createElement('div');
        sep.className = 'toolbar-separator';
        return sep;
      }
    }
  }

  // ── Private: DOM helpers ──────────────────────────────────────────────────

  private makePrimaryButton(label: string, title?: string): HTMLButtonElement {
    const btn = document.createElement('button');
    btn.className = 'toolbar-btn';
    btn.type = 'button';
    btn.textContent = label;
    if (title) btn.title = title;
    return btn;
  }

  private makeIconButton(iconSvg: string, title: string): HTMLButtonElement {
    const btn = document.createElement('button');
    btn.className = 'toolbar-btn toolbar-btn--icon';
    btn.type = 'button';
    btn.title = title;
    btn.setAttribute('aria-label', title);
    btn.addEventListener('mousedown', (e) => e.preventDefault());
    const iconSpan = document.createElement('span');
    iconSpan.className = 'toolbar-icon toolbar-icon--inline-svg';
    iconSpan.setAttribute('aria-hidden', 'true');
    iconSpan.innerHTML = iconSvg;
    btn.appendChild(iconSpan);
    return btn;
  }

  /** Editor strip button — mousedown preventDefault keeps document selection intact. */
  private makeEditorButton(label: string): HTMLButtonElement {
    const btn = document.createElement('button');
    btn.className = 'toolbar-btn';
    btn.type = 'button';
    btn.textContent = label;
    btn.addEventListener('mousedown', (e) => e.preventDefault());
    return btn;
  }

  private wrapInGroup(labelText: string, control: HTMLElement): HTMLElement {
    // Use a <div> (not <label>) so clicking the group label text does not
    // trigger the browser's default label→input focus behaviour, which would
    // steal focus from the document's active contenteditable element and cause
    // the text selection to be lost before the toolbar action fires.
    // Skip preventDefault for <select> elements so their native dropdown opens normally.
    const group = document.createElement('div');
    group.className = 'toolbar-group';
    group.addEventListener('mousedown', (e) => {
      if (e.target instanceof HTMLSelectElement) return;
      e.preventDefault();
    });
    const label = document.createElement('span');
    label.className = 'toolbar-group__label';
    label.textContent = labelText;
    group.appendChild(label);
    group.appendChild(control);
    return group;
  }

  // ── Private: select helpers ───────────────────────────────────────────────

  private syncSelectValue(select: HTMLSelectElement, rawValue: string, fallback: string): void {
    const value = rawValue.trim();

    if (!value) {
      // Mixed / unknown state — show a blank option
      let mixedOpt = Array.from(select.options).find((o) => o.value === '');
      if (!mixedOpt) {
        mixedOpt = document.createElement('option');
        mixedOpt.value = '';
        mixedOpt.textContent = '';
        select.appendChild(mixedOpt);
      }
      select.value = '';
      return;
    }

    // Remove stale blank option
    Array.from(select.options).find((o) => o.value === '')?.remove();

    const effective = value.length > 0 ? value : fallback;
    if (!Array.from(select.options).find((o) => o.value === effective)) {
      const customOpt = document.createElement('option');
      customOpt.value = effective;
      customOpt.textContent = effective;
      select.appendChild(customOpt);
    }
    select.value = effective;
  }

  private applyFontPreview(select: HTMLSelectElement): void {
    const font = select.value.trim();
    select.style.fontFamily = font.length > 0 ? font : 'Calibri';
  }

  private applyHeaderPreview(select: HTMLSelectElement): void {
    this.applyHeaderOptionStyle(select, select.value);
  }

  private applyHeaderOptionStyle(target: HTMLElement, level: string): void {
    target.style.lineHeight = '1.25';
    target.style.minHeight = '1.25em';
    const presets: Record<string, [string, string]> = {
      heading1: ['1rem', '700'],
      heading2: ['0.95rem', '700'],
      heading3: ['0.9rem', '700'],
    };
    const [fontSize, fontWeight] = presets[level] ?? ['0.85rem', '500'];
    target.style.fontSize = fontSize;
    target.style.fontWeight = fontWeight;
  }

  // ── Private: color helpers ────────────────────────────────────────────────

  private toHexColor(color: string): string {
    if (/^#[0-9a-f]{6}$/i.test(color)) return color;
    const m = color.match(/rgba?\((\d+),\s*(\d+),\s*(\d+)/i);
    if (!m) return '#000000';
    const hex = (n: string): string => Number(n).toString(16).padStart(2, '0');
    return `#${hex(m[1])}${hex(m[2])}${hex(m[3])}`;
  }

  // ── Private: mobile state ─────────────────────────────────────────────────

  private isMobileViewport(): boolean {
    return (
      document.body.dataset.deviceView === 'mobile' ||
      (typeof window.matchMedia === 'function' && window.matchMedia('(max-width: 767px)').matches)
    );
  }

  private toggleMobileMenu(): void {
    if (!this.isMobileViewport()) return;
    const next = !this.editorStrip.classList.contains('toolbar-editor--open');
    this.editorStrip.classList.toggle('toolbar-editor--open', next);
    this.mobileMenuButton.setAttribute('aria-expanded', String(next));
  }

  private closeMobileAfterInteraction(): void {
    if (!this.isMobileViewport()) return;
    this.editorStrip.classList.remove('toolbar-editor--open');
    this.mobileMenuButton.setAttribute('aria-expanded', 'false');
  }

  private syncMobileState(): void {
    const isMobile = this.isMobileViewport();

    // ☰ button only visible on mobile when in edit mode
    this.mobileMenuButton.classList.toggle('toolbar-btn--hidden', !isMobile || !this.editMode);

    if (!isMobile && this.editMode) {
      // Desktop in edit mode: always show editor strip
      this.editorStrip.classList.add('toolbar-editor--open');
      this.mobileMenuButton.setAttribute('aria-expanded', 'true');
      if (this.activeRibbonTabId) this.applyRibbonOverflow(this.activeRibbonTabId);
    } else if (!this.editorStrip.classList.contains('toolbar-editor--open')) {
      this.mobileMenuButton.setAttribute('aria-expanded', 'false');
    }
  }
}
