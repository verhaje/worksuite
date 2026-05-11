import { describe, it, expect, beforeEach } from 'vitest';
import { Toolbar, type RibbonTabDef, type ToolbarSectionDef, type ToolbarOptions } from '@/shared/ui/Toolbar';

// Minimal section for testing
function makeSection(id: string, visibleWhen?: (ctx: Record<string, unknown>) => boolean): ToolbarSectionDef {
  return {
    id,
    title: id,
    visibleWhen,
    items: [
      {
        type: 'button',
        id: `${id}-btn`,
        label: 'Click',
        onClick: () => {},
        activeWhen: (ctx) => Boolean(ctx[`${id}-active`]),
      },
      {
        type: 'select',
        id: `${id}-select`,
        options: [
          { value: 'a', label: 'A' },
          { value: 'b', label: 'B' },
        ],
        valueFrom: (ctx) => String(ctx[`${id}-val`] ?? 'a'),
        onChange: () => {},
      },
    ],
  };
}

function makeRibbonTabs(): RibbonTabDef[] {
  return [
    {
      id: 'home',
      title: 'Home',
      groups: [
        {
          id: 'text',
          title: 'Text',
          items: [
            {
              type: 'button',
              id: 'home-bold',
              label: 'Bold',
              onClick: () => {},
            },
          ],
        },
      ],
    },
    {
      id: 'table',
      title: 'Table',
      contextual: true,
      visibleWhen: (ctx) => Boolean(ctx.inTable),
      groups: [
        {
          id: 'table-tools',
          title: 'Table',
          items: [
            {
              type: 'button',
              id: 'table-add-row',
              label: 'Add row',
              onClick: () => {},
            },
          ],
        },
      ],
    },
  ];
}

describe('Toolbar', () => {
  let container: HTMLElement;

  beforeEach(() => {
    container = document.createElement('div');
    document.body.appendChild(container);
  });

  it('renders primary and editor strips into the container', () => {
    const toolbar = new Toolbar(container, [], {});
    expect(container.querySelector('.toolbar-primary')).not.toBeNull();
    expect(container.querySelector('.toolbar-editor')).not.toBeNull();
    toolbar.dispose();
  });

  it('editor strip is hidden by default (no edit mode)', () => {
    const toolbar = new Toolbar(container, [], {});
    const editor = container.querySelector('.toolbar-editor') as HTMLElement;
    expect(editor.classList.contains('toolbar-editor--open')).toBe(false);
    toolbar.dispose();
  });

  it('setEditMode(true) opens editor strip and updates button label', () => {
    const toolbar = new Toolbar(container, [], { showEditModeToggle: true });
    toolbar.setEditMode(true);
    const editor = container.querySelector('.toolbar-editor') as HTMLElement;
    expect(editor.classList.contains('toolbar-editor--open')).toBe(true);
    toolbar.dispose();
  });

  it('setEditMode(false) closes editor strip', () => {
    const toolbar = new Toolbar(container, [], { showEditModeToggle: true });
    toolbar.setEditMode(true);
    toolbar.setEditMode(false);
    const editor = container.querySelector('.toolbar-editor') as HTMLElement;
    expect(editor.classList.contains('toolbar-editor--open')).toBe(false);
    toolbar.dispose();
  });

  it('shows a title element when showTitle is true and setTitle is called', () => {
    const toolbar = new Toolbar(container, [], { showTitle: true });
    toolbar.setTitle('My Document');
    const title = container.querySelector('.toolbar-title');
    expect(title?.textContent).toBe('My Document');
    toolbar.dispose();
  });

  it('renders save button when showSave is true', () => {
    const toolbar = new Toolbar(container, [], { showSave: true });
    const buttons = Array.from(container.querySelectorAll('.toolbar-primary .toolbar-btn'));
    expect(buttons.some((b) => b.textContent?.includes('Save'))).toBe(true);
    toolbar.dispose();
  });

  it('renders undo/redo buttons when showUndoRedo is true', () => {
    const toolbar = new Toolbar(container, [], { showUndoRedo: true });
    const buttons = Array.from(container.querySelectorAll('.toolbar-editor .toolbar-btn--icon'));
    expect(buttons.some((b) => (b as HTMLButtonElement).title.includes('Undo'))).toBe(true);
    expect(buttons.some((b) => (b as HTMLButtonElement).title.includes('Redo'))).toBe(true);
    toolbar.dispose();
  });

  it('refresh() hides a section when visibleWhen returns false', () => {
    const section = makeSection('s1', (ctx) => Boolean(ctx.visible));
    const toolbar = new Toolbar(container, [section], {});
    toolbar.setEditMode(true);
    toolbar.refresh({ visible: false });
    const sectionEl = container.querySelector('.toolbar-section');
    expect(sectionEl?.classList.contains('toolbar-section--hidden')).toBe(true);
    toolbar.dispose();
  });

  it('refresh() shows a section when visibleWhen returns true', () => {
    const section = makeSection('s2', (ctx) => Boolean(ctx.visible));
    const toolbar = new Toolbar(container, [section], {});
    toolbar.setEditMode(true);
    toolbar.refresh({ visible: true });
    const sectionEl = container.querySelector('.toolbar-section');
    expect(sectionEl?.classList.contains('toolbar-section--hidden')).toBe(false);
    toolbar.dispose();
  });

  it('refresh() marks a button active when activeWhen returns true', () => {
    const section = makeSection('s3');
    const toolbar = new Toolbar(container, [section], {});
    toolbar.setEditMode(true);
    toolbar.refresh({ 's3-active': true });
    const btn = container.querySelector('[data-item-id="s3-btn"]');
    expect(btn?.classList.contains('toolbar-btn--active')).toBe(true);
    toolbar.dispose();
  });

  it('refresh() removes active class when activeWhen returns false', () => {
    const section = makeSection('s4');
    const toolbar = new Toolbar(container, [section], {});
    toolbar.setEditMode(true);
    toolbar.refresh({ 's4-active': true });
    toolbar.refresh({ 's4-active': false });
    const btn = container.querySelector('[data-item-id="s4-btn"]');
    expect(btn?.classList.contains('toolbar-btn--active')).toBe(false);
    toolbar.dispose();
  });

  it('refresh() syncs select value from context', () => {
    const section = makeSection('s5');
    const toolbar = new Toolbar(container, [section], {});
    toolbar.setEditMode(true);
    toolbar.refresh({ 's5-val': 'b' });
    const select = container.querySelector('[data-item-id="s5-select"]') as HTMLSelectElement;
    expect(select?.value).toBe('b');
    toolbar.dispose();
  });

  it('dispose() removes the toolbar strips from the DOM', () => {
    const toolbar = new Toolbar(container, [], {});
    toolbar.dispose();
    expect(container.querySelector('.toolbar-primary')).toBeNull();
    expect(container.querySelector('.toolbar-editor')).toBeNull();
  });

  it('sections without visibleWhen are always visible', () => {
    const section = makeSection('s6');
    const toolbar = new Toolbar(container, [section], {});
    toolbar.setEditMode(true);
    toolbar.refresh({});
    const sectionEl = container.querySelector('.toolbar-section');
    expect(sectionEl?.classList.contains('toolbar-section--hidden')).toBe(false);
    toolbar.dispose();
  });

  it('renders ribbon tabs when RibbonTabDef[] is provided', () => {
    const toolbar = new Toolbar(container, makeRibbonTabs(), {});
    toolbar.setEditMode(true);
    toolbar.refresh({});

    expect(container.querySelectorAll('.toolbar-ribbon-tab').length).toBe(2);
    expect(container.querySelector('[data-tab-id="home"]')).not.toBeNull();
    toolbar.dispose();
  });

  it('hides contextual ribbon tabs when tab visibleWhen is false', () => {
    const toolbar = new Toolbar(container, makeRibbonTabs(), {});
    toolbar.setEditMode(true);
    toolbar.refresh({ inTable: false });

    const tableTab = container.querySelector('[data-tab-id="table"]') as HTMLElement;
    expect(tableTab.classList.contains('toolbar-ribbon-tab--hidden')).toBe(true);
    toolbar.dispose();
  });

  it('shows contextual ribbon tabs when tab visibleWhen is true', () => {
    const toolbar = new Toolbar(container, makeRibbonTabs(), {});
    toolbar.setEditMode(true);
    toolbar.refresh({ inTable: true });

    const tableTab = container.querySelector('[data-tab-id="table"]') as HTMLElement;
    expect(tableTab.classList.contains('toolbar-ribbon-tab--hidden')).toBe(false);
    toolbar.dispose();
  });

  it('renders History group in Home ribbon when showUndoRedo is enabled', () => {
    const toolbar = new Toolbar(container, makeRibbonTabs(), { showUndoRedo: true });
    toolbar.setEditMode(true);
    toolbar.refresh({});

    expect(container.querySelector('[data-tab-id="home"] [data-group-id="toolbar-history-group"]')).not.toBeNull();
    expect(container.querySelector('[data-item-id="toolbar-history-undo"]')).not.toBeNull();
    expect(container.querySelector('[data-item-id="toolbar-history-redo"]')).not.toBeNull();

    toolbar.dispose();
  });

  it('keeps ribbon groups in the host for horizontal scrolling', () => {
    const tabs: RibbonTabDef[] = [
      {
        id: 'home',
        title: 'Home',
        groups: [
          {
            id: 'high',
            title: 'High',
            priority: 10,
            items: [{ type: 'button', id: 'g-high', label: 'High', onClick: () => {} }],
          },
          {
            id: 'low',
            title: 'Low',
            priority: 99,
            items: [{ type: 'button', id: 'g-low', label: 'Low', onClick: () => {} }],
          },
        ],
      },
    ];

    const toolbar = new Toolbar(container, tabs, {});
    toolbar.setEditMode(true);
    toolbar.refresh({});

    const groupsHost = container.querySelector('[data-tab-id="home"] .toolbar-ribbon-groups') as HTMLElement;
    const highGroup = container.querySelector('[data-group-id="high"]') as HTMLElement;
    const lowGroup = container.querySelector('[data-group-id="low"]') as HTMLElement;

    expect(groupsHost).not.toBeNull();
    expect(groupsHost.contains(highGroup)).toBe(true);
    expect(groupsHost.contains(lowGroup)).toBe(true);

    toolbar.dispose();
  });
});
