// style-editor-dialog.test.ts — Tests for StyleEditorDialog

import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { StyleEditorDialog, type StyleEditorCallbacks } from '../../../src/word/ui/StyleEditorDialog';
import type { INamedStyle } from '../../../src/word/interfaces/INamedStyle';

// ── Helpers ──────────────────────────────────────────────────────────────────

function makeStyles(): INamedStyle[] {
  return [
    { id: 'Normal', name: 'Normal', type: 'paragraph' },
    { id: 'Heading1', name: 'Heading 1', type: 'paragraph', basedOn: 'Normal' },
    { id: 'Heading2', name: 'Heading 2', type: 'paragraph', basedOn: 'Heading1' },
  ];
}

function makeCallbacks(): StyleEditorCallbacks & {
  updated: Array<{ styleId: string; name: string }>;
  created: Array<{ id: string; name: string; basedOn?: string }>;
} {
  const updated: Array<{ styleId: string; name: string }> = [];
  const created: Array<{ id: string; name: string; basedOn?: string }> = [];
  return {
    onUpdateStyle: (styleId, name) => updated.push({ styleId, name }),
    onCreateStyle: (id, name, basedOn) => created.push({ id, name, basedOn }),
    updated,
    created,
  };
}

function openDialog(styles = makeStyles(), callbacks = makeCallbacks()) {
  const dialog = new StyleEditorDialog();
  dialog.open(styles, callbacks);
  return { dialog, callbacks };
}

function getOverlay(): HTMLElement {
  return document.querySelector('.style-editor-overlay') as HTMLElement;
}

function getModal(): HTMLElement {
  return document.querySelector('.style-editor-modal') as HTMLElement;
}

function getListItems(): NodeListOf<HTMLElement> {
  return document.querySelectorAll('.style-editor-list__item');
}

function getNameInput(): HTMLInputElement {
  return document.querySelector('[data-testid="style-editor-name-input"]') as HTMLInputElement;
}

function getBasedOnSelect(): HTMLSelectElement {
  return document.querySelector('[data-testid="style-editor-basedon-select"]') as HTMLSelectElement;
}

function getSaveBtn(): HTMLButtonElement {
  return document.querySelector('[data-testid="style-editor-save-btn"]') as HTMLButtonElement;
}

function getModeLabel(): HTMLElement {
  return document.querySelector('[data-testid="style-editor-mode-label"]') as HTMLElement;
}

function getNewBtn(): HTMLButtonElement {
  return document.querySelector('[data-testid="style-editor-new-btn"]') as HTMLButtonElement;
}

function getCloseBtn(): HTMLButtonElement {
  return document.querySelector('[data-testid="style-editor-close-btn"]') as HTMLButtonElement;
}

// ── Lifecycle ─────────────────────────────────────────────────────────────────

afterEach(() => {
  document.body.innerHTML = '';
});

// ── Tests ─────────────────────────────────────────────────────────────────────

describe('StyleEditorDialog — rendering', () => {
  it('appends overlay and modal to document.body', () => {
    openDialog();
    expect(getOverlay()).toBeTruthy();
    expect(getModal()).toBeTruthy();
  });

  it('renders one list item per style', () => {
    openDialog();
    expect(getListItems().length).toBe(3);
  });

  it('list items carry the correct data-style-id', () => {
    openDialog();
    const ids = Array.from(getListItems()).map((li) => li.dataset.styleId);
    expect(ids).toEqual(['Normal', 'Heading1', 'Heading2']);
  });

  it('auto-selects the first style and populates the name input', () => {
    openDialog();
    // First item should be active
    const first = getListItems()[0];
    expect(first.classList.contains('style-editor-list__item--active')).toBe(true);
    expect(getNameInput().value).toBe('Normal');
  });

  it('based-on select has a (none) option plus all styles', () => {
    openDialog();
    const select = getBasedOnSelect();
    const values = Array.from(select.options).map((o) => o.value);
    expect(values[0]).toBe('');
    expect(values).toContain('Normal');
    expect(values).toContain('Heading1');
  });

  it('sets dialog role and aria attributes', () => {
    openDialog();
    const modal = getModal();
    expect(modal.getAttribute('role')).toBe('dialog');
    expect(modal.getAttribute('aria-modal')).toBe('true');
  });
});

describe('StyleEditorDialog — style selection', () => {
  it('clicking a list item populates the name input', () => {
    openDialog();
    const items = getListItems();
    items[1].click();
    expect(getNameInput().value).toBe('Heading 1');
  });

  it('clicking a list item with a basedOn value sets the select', () => {
    openDialog();
    const items = getListItems();
    items[1].click(); // Heading 1, basedOn: Normal
    expect(getBasedOnSelect().value).toBe('Normal');
  });

  it('clicking a list item enables the save button', () => {
    openDialog();
    const items = getListItems();
    items[1].click();
    expect(getSaveBtn().disabled).toBe(false);
  });

  it('marks the clicked item as active and deactivates the previous', () => {
    openDialog();
    const items = getListItems();
    items[2].click();
    expect(items[2].classList.contains('style-editor-list__item--active')).toBe(true);
    expect(items[0].classList.contains('style-editor-list__item--active')).toBe(false);
  });

  it('uses update mode label and button text when editing an existing style', () => {
    openDialog();
    expect(getModeLabel().textContent).toBe('Update style');
    expect(getSaveBtn().textContent).toBe('Update Style');
  });
});

describe('StyleEditorDialog — saving edits', () => {
  it('calls onUpdateStyle with the correct styleId and new name', () => {
    const cbs = makeCallbacks();
    openDialog(makeStyles(), cbs);

    // First item (Normal) already selected
    getNameInput().value = 'Normal Text';
    getSaveBtn().click();

    expect(cbs.updated).toEqual([{ styleId: 'Normal', name: 'Normal Text' }]);
  });

  it('updates the list item text after saving', () => {
    openDialog();
    getNameInput().value = 'Renamed';
    getSaveBtn().click();

    const first = getListItems()[0];
    expect(first.textContent).toBe('Renamed');
  });

  it('does not call onUpdateStyle when name is empty', () => {
    const cbs = makeCallbacks();
    openDialog(makeStyles(), cbs);

    getNameInput().value = '   ';
    getSaveBtn().click();

    expect(cbs.updated).toHaveLength(0);
  });
});

describe('StyleEditorDialog — creating new styles', () => {
  it('clicking New style clears the name input', () => {
    openDialog();
    getNewBtn().click();
    expect(getNameInput().value).toBe('');
  });

  it('clicking New style deactivates all list items', () => {
    openDialog();
    getNewBtn().click();
    const active = Array.from(getListItems()).filter((li) =>
      li.classList.contains('style-editor-list__item--active'),
    );
    expect(active).toHaveLength(0);
  });

  it('clicking New style switches mode label and save button text', () => {
    openDialog();
    getNewBtn().click();
    expect(getModeLabel().textContent).toBe('Create new style');
    expect(getSaveBtn().textContent).toBe('Create Style');
  });

  it('calls onCreateStyle with slugified id and provided name', () => {
    const cbs = makeCallbacks();
    openDialog(makeStyles(), cbs);

    getNewBtn().click();
    getNameInput().value = 'My Custom Style';
    getSaveBtn().click();

    expect(cbs.created).toHaveLength(1);
    expect(cbs.created[0].name).toBe('My Custom Style');
    expect(cbs.created[0].id).toBe('mycustomstyle');
  });

  it('passes basedOn when a style is selected in the based-on dropdown', () => {
    const cbs = makeCallbacks();
    openDialog(makeStyles(), cbs);

    getNewBtn().click();
    getNameInput().value = 'Derived';
    getBasedOnSelect().value = 'Normal';
    getSaveBtn().click();

    expect(cbs.created[0].basedOn).toBe('Normal');
  });

  it('passes undefined basedOn when (none) is selected', () => {
    const cbs = makeCallbacks();
    openDialog(makeStyles(), cbs);

    getNewBtn().click();
    getNameInput().value = 'Fresh';
    getBasedOnSelect().value = '';
    getSaveBtn().click();

    expect(cbs.created[0].basedOn).toBeUndefined();
  });

  it('adds new style item to the list', () => {
    openDialog();
    getNewBtn().click();
    getNameInput().value = 'Added Style';
    getSaveBtn().click();

    const ids = Array.from(getListItems()).map((li) => li.dataset.styleId);
    expect(ids).toContain('addedstyle');
  });
});

describe('StyleEditorDialog — closing', () => {
  it('Close button removes the overlay', () => {
    openDialog();
    getCloseBtn().click();
    expect(getOverlay()).toBeNull();
  });

  it('clicking the backdrop removes the overlay', () => {
    openDialog();
    const overlay = getOverlay();
    overlay.dispatchEvent(new MouseEvent('click', { bubbles: true }));
    expect(document.querySelector('.style-editor-overlay')).toBeNull();
  });

  it('pressing Escape removes the overlay', () => {
    openDialog();
    window.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape' }));
    expect(document.querySelector('.style-editor-overlay')).toBeNull();
  });
});
