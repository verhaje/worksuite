import { BaseDialog } from '@/shared/ui/BaseDialog';

interface CellPropertiesValues {
  numberFormat: string;
  borderStyle: string;
  fontFamily: string;
  textTransparency: number;
  textColor: string;
}

interface CellPropertiesChanges {
  numberFormat?: string;
  borderStyle?: string;
  fontFamily?: string;
  textTransparency?: number;
  textColor?: string;
}

export interface CellPropertiesDialogOptions {
  targetCell: HTMLTableCellElement | null;
  onApply: (changes: CellPropertiesChanges) => void;
}

export class CellPropertiesDialog extends BaseDialog {
  private readonly options: CellPropertiesDialogOptions;

  private constructor(options: CellPropertiesDialogOptions) {
    super('Cell properties');
    this.options = options;
    this.container.classList.add('ss-cell-properties-dialog');
  }

  static open(options: CellPropertiesDialogOptions): void {
    const dialog = new CellPropertiesDialog(options);
    dialog.open();
  }

  protected buildContent(container: HTMLElement): void {
    container.innerHTML = '';

    const initial = this.readInitialValues();
    const working: CellPropertiesValues = { ...initial };

    const title = document.createElement('h2');
    title.className = 'ss-cell-properties-dialog__title';
    title.textContent = 'Cell Properties';

    const tabs = document.createElement('div');
    tabs.className = 'ss-cell-properties-dialog__tabs';

    const content = document.createElement('div');
    content.className = 'ss-cell-properties-dialog__content';

    const actions = document.createElement('div');
    actions.className = 'ss-cell-properties-dialog__actions';

    const cancelButton = document.createElement('button');
    cancelButton.type = 'button';
    cancelButton.className = 'btn';
    cancelButton.textContent = 'Cancel';
    cancelButton.addEventListener('click', () => this.close());

    const applyButton = document.createElement('button');
    applyButton.type = 'button';
    applyButton.className = 'btn btn-primary';
    applyButton.textContent = 'Apply';
    applyButton.addEventListener('click', () => {
      this.options.onApply(this.diffValues(initial, working));
      this.close();
    });

    actions.append(cancelButton, applyButton);

    const tabSpecs = [
      { id: 'numbers', label: 'Numbers' },
      { id: 'border', label: 'Border' },
      { id: 'lettertype', label: 'Lettertype' },
      { id: 'text-effects', label: 'Text Effects' },
    ] as const;

    let activeTab: (typeof tabSpecs)[number]['id'] = tabSpecs[0].id;

    const renderTab = () => {
      content.innerHTML = '';
      if (activeTab === 'numbers') {
        this.renderNumbersTab(content, working);
      } else if (activeTab === 'border') {
        this.renderBorderTab(content, working);
      } else if (activeTab === 'lettertype') {
        this.renderLettertypeTab(content, working);
      } else {
        this.renderTextEffectsTab(content, working);
      }
    };

    for (const spec of tabSpecs) {
      const tabButton = document.createElement('button');
      tabButton.type = 'button';
      tabButton.className = 'ss-cell-properties-dialog__tab';
      tabButton.textContent = spec.label;
      tabButton.addEventListener('click', () => {
        activeTab = spec.id;
        tabs.querySelectorAll('button').forEach((btn) => btn.classList.remove('is-active'));
        tabButton.classList.add('is-active');
        renderTab();
      });
      if (spec.id === activeTab) tabButton.classList.add('is-active');
      tabs.appendChild(tabButton);
    }

    renderTab();
    container.append(title, tabs, content, actions);
  }

  private readInitialValues(): CellPropertiesValues {
    const td = this.options.targetCell;
    const style = td ? window.getComputedStyle(td) : null;

    return {
      numberFormat: td?.dataset.numberFormat ?? 'General',
      borderStyle: style?.borderTopStyle && style.borderTopStyle !== 'none' ? style.borderTopStyle : 'none',
      fontFamily: style?.fontFamily.split(',')[0]?.trim().replace(/^['"]|['"]$/g, '') ?? 'Calibri',
      textTransparency: style?.opacity ? Math.max(0, Math.min(100, Math.round((1 - parseFloat(style.opacity)) * 100))) : 0,
      textColor: this.toHexColor(style?.color ?? '#000000'),
    };
  }

  private diffValues(initial: CellPropertiesValues, next: CellPropertiesValues): CellPropertiesChanges {
    const changes: CellPropertiesChanges = {};
    if (initial.numberFormat !== next.numberFormat) changes.numberFormat = next.numberFormat;
    if (initial.borderStyle !== next.borderStyle) changes.borderStyle = next.borderStyle;
    if (initial.fontFamily !== next.fontFamily) changes.fontFamily = next.fontFamily;
    if (initial.textTransparency !== next.textTransparency) changes.textTransparency = next.textTransparency;
    if (initial.textColor !== next.textColor) changes.textColor = next.textColor;
    return changes;
  }

  private renderNumbersTab(host: HTMLElement, values: CellPropertiesValues): void {
    host.appendChild(this.makeSelectField('Number format', [
      ['General', 'General'],
      ['0', 'Integer'],
      ['#,##0', 'Number'],
      ['#,##0.00', 'Number (2dp)'],
      ['yyyy-mm-dd', 'Date'],
      ['h:mm AM/PM', 'Time'],
      ['@', 'Text'],
    ], values.numberFormat, (value) => {
      values.numberFormat = value;
    }));
  }

  private renderBorderTab(host: HTMLElement, values: CellPropertiesValues): void {
    host.appendChild(this.makeSelectField('Border style', [
      ['none', 'None'],
      ['solid', 'Solid'],
      ['dashed', 'Dashed'],
      ['dotted', 'Dotted'],
      ['double', 'Double'],
    ], values.borderStyle, (value) => {
      values.borderStyle = value;
    }));
  }

  private renderLettertypeTab(host: HTMLElement, values: CellPropertiesValues): void {
    host.appendChild(this.makeTextField('Font family', values.fontFamily, (value) => {
      values.fontFamily = value;
    }));
  }

  private renderTextEffectsTab(host: HTMLElement, values: CellPropertiesValues): void {
    host.appendChild(this.makeRangeField('Transparency (%)', 0, 100, values.textTransparency, (value) => {
      values.textTransparency = value;
    }));
    host.appendChild(this.makeColorField('Color', values.textColor, (value) => {
      values.textColor = value;
    }));
  }

  private makeSelectField(
    labelText: string,
    options: Array<[string, string]>,
    currentValue: string,
    onChange: (value: string) => void,
  ): HTMLElement {
    const row = document.createElement('label');
    row.className = 'ss-cell-properties-dialog__field';

    const label = document.createElement('span');
    label.className = 'ss-cell-properties-dialog__field-label';
    label.textContent = labelText;

    const select = document.createElement('select');
    select.className = 'ss-cell-properties-dialog__field-input';
    for (const [value, text] of options) {
      const option = document.createElement('option');
      option.value = value;
      option.textContent = text;
      select.appendChild(option);
    }
    select.value = currentValue;
    select.addEventListener('change', () => onChange(select.value));

    row.append(label, select);
    return row;
  }

  private makeTextField(labelText: string, currentValue: string, onChange: (value: string) => void): HTMLElement {
    const row = document.createElement('label');
    row.className = 'ss-cell-properties-dialog__field';

    const label = document.createElement('span');
    label.className = 'ss-cell-properties-dialog__field-label';
    label.textContent = labelText;

    const input = document.createElement('input');
    input.type = 'text';
    input.className = 'ss-cell-properties-dialog__field-input';
    input.value = currentValue;
    input.addEventListener('input', () => onChange(input.value));

    row.append(label, input);
    return row;
  }

  private makeRangeField(
    labelText: string,
    min: number,
    max: number,
    currentValue: number,
    onChange: (value: number) => void,
  ): HTMLElement {
    const row = document.createElement('label');
    row.className = 'ss-cell-properties-dialog__field';

    const label = document.createElement('span');
    label.className = 'ss-cell-properties-dialog__field-label';
    label.textContent = labelText;

    const valueEl = document.createElement('span');
    valueEl.className = 'ss-cell-properties-dialog__field-value';
    valueEl.textContent = String(currentValue);

    const input = document.createElement('input');
    input.type = 'range';
    input.min = String(min);
    input.max = String(max);
    input.value = String(currentValue);
    input.className = 'ss-cell-properties-dialog__field-input';
    input.addEventListener('input', () => {
      const next = Number(input.value);
      valueEl.textContent = String(next);
      onChange(next);
    });

    row.append(label, input, valueEl);
    return row;
  }

  private makeColorField(labelText: string, currentValue: string, onChange: (value: string) => void): HTMLElement {
    const row = document.createElement('label');
    row.className = 'ss-cell-properties-dialog__field';

    const label = document.createElement('span');
    label.className = 'ss-cell-properties-dialog__field-label';
    label.textContent = labelText;

    const input = document.createElement('input');
    input.type = 'color';
    input.className = 'ss-cell-properties-dialog__field-input ss-cell-properties-dialog__field-input--color';
    input.value = currentValue;
    input.addEventListener('input', () => onChange(input.value));

    row.append(label, input);
    return row;
  }

  private toHexColor(color: string): string {
    if (/^#[0-9a-f]{6}$/i.test(color)) return color;
    const match = color.match(/rgba?\((\d+),\s*(\d+),\s*(\d+)/i);
    if (!match) return '#000000';
    const hex = (n: string): string => Number(n).toString(16).padStart(2, '0');
    return `#${hex(match[1])}${hex(match[2])}${hex(match[3])}`;
  }
}
