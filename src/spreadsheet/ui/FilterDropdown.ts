// FilterDropdown.ts - Dropdown panel for column filtering
//
// Provides a popup panel with:
// - Filter type menu (Value Filters, Text Filters, Number Filters, Sort)
// - Search box to filter the value list
// - "Select All" checkbox
// - Individual checkboxes for each unique value
// - "(Blanks)" checkbox for empty cells
// - Text filter conditions (Contains, Begins With, etc.)
// - Number filter conditions (Greater Than, Less Than, etc.)
// - Sort options (Sort A→Z, Sort Z→A)
// - OK/Cancel buttons

import type { TextCondition, NumberCondition } from '../data/FilterManager';

export interface FilterDropdownOptions {
  /** All unique values in the column (excluding blanks) */
  values: string[];
  /** Currently selected values */
  selectedValues: Set<string>;
  /** Whether blanks are currently shown */
  showBlanks: boolean;
  /** Column name/letter for display */
  columnName: string;
  /** Column index for sorting */
  columnIndex: number;
  /** Callback when OK is clicked (value-based filter) */
  onApply: (selectedValues: Set<string>, showBlanks: boolean) => void;
  /** Callback when text filter is applied */
  onApplyTextFilter?: (condition: TextCondition, value: string, caseSensitive: boolean) => void;
  /** Callback when number filter is applied */
  onApplyNumberFilter?: (condition: NumberCondition, value: number, value2?: number) => void;
  /** Callback when sort is requested */
  onSort?: (ascending: boolean) => void;
  /** Callback when Cancel or close is clicked */
  onCancel: () => void;
  /** Callback when "Clear Filter" is clicked */
  onClearFilter: () => void;
}

export class FilterDropdown {
  private panel: HTMLElement | null = null;
  private currentView: 'menu' | 'values' | 'text-filter' | 'number-filter' = 'values';
  private searchInput: HTMLInputElement | null = null;
  private selectAllCheckbox: HTMLInputElement | null = null;
  private valueCheckboxes = new Map<string, HTMLInputElement>();
  private blanksCheckbox: HTMLInputElement | null = null;
  private valueListContainer: HTMLElement | null = null;
  private allValues: string[] = [];
  private filteredValues: string[] = [];
  
  private currentSelectedValues: Set<string>;
  private currentShowBlanks: boolean;
  private hasBlankValues: boolean;

  private dismissOnOutside: ((e: MouseEvent) => void) | null = null;

  constructor(private options: FilterDropdownOptions) {
    this.currentSelectedValues = new Set(options.selectedValues);
    this.currentShowBlanks = options.showBlanks;
    this.hasBlankValues = false; // Will be set during render
    
    // Start with menu view if advanced filter callbacks are provided
    if (options.onApplyTextFilter || options.onApplyNumberFilter || options.onSort) {
      this.currentView = 'menu';
    }
  }

  /**
   * Show the filter dropdown at the specified position.
   */
  show(anchorEl: HTMLElement): void {
    this.panel = this.buildPanel();
    document.body.appendChild(this.panel);

    // Position relative to anchor element
    const rect = anchorEl.getBoundingClientRect();
    this.panel.style.left = `${rect.left}px`;
    this.panel.style.top = `${rect.bottom + 2}px`;

    // Ensure panel stays within viewport
    requestAnimationFrame(() => {
      if (!this.panel) return;
      const panelRect = this.panel.getBoundingClientRect();
      if (panelRect.right > window.innerWidth) {
        this.panel.style.left = `${window.innerWidth - panelRect.width - 10}px`;
      }
      if (panelRect.bottom > window.innerHeight) {
        this.panel.style.top = `${rect.top - panelRect.height - 2}px`;
      }
    });

    // Focus search input
    this.searchInput?.focus();

    // Dismiss on outside click
    this.dismissOnOutside = (e: MouseEvent) => {
      if (this.panel && !this.panel.contains(e.target as Node) && !anchorEl.contains(e.target as Node)) {
        this.close();
      }
    };
    setTimeout(() => {
      document.addEventListener('mousedown', this.dismissOnOutside!);
    }, 0);
  }

  /**
   * Close and remove the dropdown.
   */
  close(): void {
    if (this.dismissOnOutside) {
      document.removeEventListener('mousedown', this.dismissOnOutside);
      this.dismissOnOutside = null;
    }
    if (this.panel) {
      this.panel.remove();
      this.panel = null;
    }
    this.searchInput = null;
    this.selectAllCheckbox = null;
    this.valueCheckboxes.clear();
    this.blanksCheckbox = null;
    this.valueListContainer = null;
  }

  private buildPanel(): HTMLElement {
    const panel = document.createElement('div');
    panel.className = 'filter-dropdown';
    
    // Build content based on current view
    if (this.currentView === 'menu') {
      this.buildMenuView(panel);
    } else if (this.currentView === 'text-filter') {
      this.buildTextFilterView(panel);
    } else if (this.currentView === 'number-filter') {
      this.buildNumberFilterView(panel);
    } else {
      this.buildValuesView(panel);
    }

    return panel;
  }

  private buildMenuView(panel: HTMLElement): void {
    panel.innerHTML = `
      <div class="filter-dropdown-content filter-menu">
        <div class="filter-menu-section">
          <button class="filter-menu-item" data-action="sort-asc">
            <span class="filter-menu-icon">↑</span>
            <span>Sort A → Z</span>
          </button>
          <button class="filter-menu-item" data-action="sort-desc">
            <span class="filter-menu-icon">↓</span>
            <span>Sort Z → A</span>
          </button>
        </div>
        <div class="filter-menu-divider"></div>
        <div class="filter-menu-section">
          <button class="filter-menu-item" data-action="text-filter">
            <span class="filter-menu-icon">T</span>
            <span>Text Filters...</span>
          </button>
          <button class="filter-menu-item" data-action="number-filter">
            <span class="filter-menu-icon">#</span>
            <span>Number Filters...</span>
          </button>
        </div>
        <div class="filter-menu-divider"></div>
        <div class="filter-menu-section">
          <button class="filter-menu-item" data-action="value-filter">
            <span class="filter-menu-icon">☑</span>
            <span>Filter by Values...</span>
          </button>
        </div>
      </div>
      <div class="filter-dropdown-footer">
        <button class="filter-btn filter-btn-clear">Clear Filter</button>
        <button class="filter-btn filter-btn-cancel">Close</button>
      </div>
    `;

    // Event listeners for menu items
    panel.querySelectorAll('.filter-menu-item').forEach(item => {
      item.addEventListener('click', () => {
        const action = (item as HTMLElement).dataset.action;
        this.handleMenuAction(action!);
      });
    });

    const btnClear = panel.querySelector('.filter-btn-clear') as HTMLButtonElement;
    const btnCancel = panel.querySelector('.filter-btn-cancel') as HTMLButtonElement;
    btnClear.addEventListener('click', () => this.onClearFilterClick());
    btnCancel.addEventListener('click', () => this.onCancelClick());
  }

  private buildValuesView(panel: HTMLElement): void {
    panel.innerHTML = `
      <div class="filter-dropdown-header">
        <input type="text" class="filter-search" placeholder="Search...">
      </div>
      <div class="filter-dropdown-content">
        ${this.currentView === 'values' && (this.options.onApplyTextFilter || this.options.onSort) ? '<button class="filter-back-btn" title="Back to menu">← Back</button>' : ''}
        <label class="filter-item filter-select-all">
          <input type="checkbox" class="filter-checkbox-all">
          <span>Select All</span>
        </label>
        <div class="filter-value-list"></div>
      </div>
      <div class="filter-dropdown-footer">
        <button class="filter-btn filter-btn-clear">Clear Filter</button>
        <div class="filter-btn-group">
          <button class="filter-btn filter-btn-cancel">Cancel</button>
          <button class="filter-btn filter-btn-ok">OK</button>
        </div>
      </div>
    `;

    this.searchInput = panel.querySelector('.filter-search')!;
    this.selectAllCheckbox = panel.querySelector('.filter-checkbox-all')!;
    this.valueListContainer = panel.querySelector('.filter-value-list')!;

    const btnOk = panel.querySelector('.filter-btn-ok') as HTMLButtonElement;
    const btnCancel = panel.querySelector('.filter-btn-cancel') as HTMLButtonElement;
    const btnClear = panel.querySelector('.filter-btn-clear') as HTMLButtonElement;
    const btnBack = panel.querySelector('.filter-back-btn') as HTMLButtonElement | null;

    // Build value list
    this.allValues = [...this.options.values].sort((a, b) => {
      // Try numeric comparison first
      const aNum = Number(a);
      const bNum = Number(b);
      if (!Number.isNaN(aNum) && !Number.isNaN(bNum)) {
        return aNum - bNum;
      }
      // Fall back to string comparison
      return a.localeCompare(b);
    });
    this.filteredValues = [...this.allValues];
    this.renderValueList();

    // Update Select All checkbox state
    this.updateSelectAllState();

    // Event listeners
    this.searchInput.addEventListener('input', () => this.onSearchInput());
    this.selectAllCheckbox.addEventListener('change', () => this.onSelectAllChange());
    btnOk.addEventListener('click', () => this.onOkClick());
    btnCancel.addEventListener('click', () => this.onCancelClick());
    btnClear.addEventListener('click', () => this.onClearFilterClick());
    if (btnBack) {
      btnBack.addEventListener('click', () => this.switchView('menu'));
    }
  }

  private buildTextFilterView(panel: HTMLElement): void {
    panel.innerHTML = `
      <div class="filter-dropdown-header">
        <button class="filter-back-btn">← Back</button>
        <h4 class="filter-view-title">Text Filters</h4>
      </div>
      <div class="filter-dropdown-content filter-condition-form">
        <label class="filter-form-label">
          <span>Condition:</span>
          <select class="filter-condition-select">
            <option value="equals">Equals</option>
            <option value="notEquals">Does Not Equal</option>
            <option value="contains" selected>Contains</option>
            <option value="notContains">Does Not Contain</option>
            <option value="beginsWith">Begins With</option>
            <option value="endsWith">Ends With</option>
          </select>
        </label>
        <label class="filter-form-label">
          <span>Value:</span>
          <input type="text" class="filter-text-input" placeholder="Enter text...">
        </label>
        <label class="filter-form-checkbox">
          <input type="checkbox" class="filter-case-sensitive">
          <span>Case sensitive</span>
        </label>
      </div>
      <div class="filter-dropdown-footer">
        <button class="filter-btn filter-btn-cancel">Cancel</button>
        <button class="filter-btn filter-btn-ok">Apply</button>
      </div>
    `;

    const btnBack = panel.querySelector('.filter-back-btn') as HTMLButtonElement;
    const btnOk = panel.querySelector('.filter-btn-ok') as HTMLButtonElement;
    const btnCancel = panel.querySelector('.filter-btn-cancel') as HTMLButtonElement;
    const conditionSelect = panel.querySelector('.filter-condition-select') as HTMLSelectElement;
    const textInput = panel.querySelector('.filter-text-input') as HTMLInputElement;
    const caseSensitive = panel.querySelector('.filter-case-sensitive') as HTMLInputElement;

    btnBack.addEventListener('click', () => this.switchView('menu'));
    btnCancel.addEventListener('click', () => this.onCancelClick());
    btnOk.addEventListener('click', () => {
      if (this.options.onApplyTextFilter && textInput.value.trim()) {
        this.options.onApplyTextFilter(
          conditionSelect.value as TextCondition,
          textInput.value,
          caseSensitive.checked
        );
        this.close();
      }
    });

    // Focus the text input
    setTimeout(() => textInput.focus(), 100);
  }

  private buildNumberFilterView(panel: HTMLElement): void {
    panel.innerHTML = `
      <div class="filter-dropdown-header">
        <button class="filter-back-btn">← Back</button>
        <h4 class="filter-view-title">Number Filters</h4>
      </div>
      <div class="filter-dropdown-content filter-condition-form">
        <label class="filter-form-label">
          <span>Condition:</span>
          <select class="filter-condition-select">
            <option value="equals">Equals</option>
            <option value="notEquals">Does Not Equal</option>
            <option value="greaterThan" selected>Greater Than</option>
            <option value="greaterThanOrEqual">Greater Than or Equal</option>
            <option value="lessThan">Less Than</option>
            <option value="lessThanOrEqual">Less Than or Equal</option>
            <option value="between">Between</option>
          </select>
        </label>
        <label class="filter-form-label">
          <span>Value:</span>
          <input type="number" class="filter-number-input" placeholder="Enter number...">
        </label>
        <label class="filter-form-label filter-value2-label" style="display: none;">
          <span>And:</span>
          <input type="number" class="filter-number-input2" placeholder="Enter second number...">
        </label>
      </div>
      <div class="filter-dropdown-footer">
        <button class="filter-btn filter-btn-cancel">Cancel</button>
        <button class="filter-btn filter-btn-ok">Apply</button>
      </div>
    `;

    const btnBack = panel.querySelector('.filter-back-btn') as HTMLButtonElement;
    const btnOk = panel.querySelector('.filter-btn-ok') as HTMLButtonElement;
    const btnCancel = panel.querySelector('.filter-btn-cancel') as HTMLButtonElement;
    const conditionSelect = panel.querySelector('.filter-condition-select') as HTMLSelectElement;
    const numberInput = panel.querySelector('.filter-number-input') as HTMLInputElement;
    const numberInput2 = panel.querySelector('.filter-number-input2') as HTMLInputElement;
    const value2Label = panel.querySelector('.filter-value2-label') as HTMLElement;

    // Show/hide second value input for "between" condition
    conditionSelect.addEventListener('change', () => {
      value2Label.style.display = conditionSelect.value === 'between' ? 'block' : 'none';
    });

    btnBack.addEventListener('click', () => this.switchView('menu'));
    btnCancel.addEventListener('click', () => this.onCancelClick());
    btnOk.addEventListener('click', () => {
      if (this.options.onApplyNumberFilter && numberInput.value) {
        const value = Number(numberInput.value);
        const value2 = conditionSelect.value === 'between' && numberInput2.value ? 
                       Number(numberInput2.value) : undefined;
        
        if (!Number.isNaN(value)) {
          this.options.onApplyNumberFilter(
            conditionSelect.value as NumberCondition,
            value,
            value2
          );
          this.close();
        }
      }
    });

    // Focus the number input
    setTimeout(() => numberInput.focus(), 100);
  }

  private handleMenuAction(action: string): void {
    switch (action) {
      case 'sort-asc':
        if (this.options.onSort) {
          this.options.onSort(true);
          this.close();
        }
        break;
      case 'sort-desc':
        if (this.options.onSort) {
          this.options.onSort(false);
          this.close();
        }
        break;
      case 'text-filter':
        this.switchView('text-filter');
        break;
      case 'number-filter':
        this.switchView('number-filter');
        break;
      case 'value-filter':
        this.switchView('values');
        break;
    }
  }

  private switchView(view: 'menu' | 'values' | 'text-filter' | 'number-filter'): void {
    this.currentView = view;
    if (this.panel) {
      const anchorEl = document.elementFromPoint(
        parseFloat(this.panel.style.left),
        parseFloat(this.panel.style.top) - 10
      ) as HTMLElement;
      
      this.panel.remove();
      this.panel = this.buildPanel();
      document.body.appendChild(this.panel);
      
      // Restore position
      const rect = anchorEl?.getBoundingClientRect();
      if (rect) {
        this.panel.style.left = `${rect.left}px`;
        this.panel.style.top = `${rect.bottom + 2}px`;
      }
    }
  }

  private renderValueList(): void {
    if (!this.valueListContainer) return;

    this.valueListContainer.innerHTML = '';
    this.valueCheckboxes.clear();

    // Check if we have any blank values in the data (indicated by the caller)
    // For now, we'll always show the blanks option if showBlanks was initially true or any value might be blank
    this.hasBlankValues = true; // Can be refined based on actual data

    // Add (Blanks) checkbox if there are blank values
    if (this.hasBlankValues) {
      const blanksItem = document.createElement('label');
      blanksItem.className = 'filter-item filter-blanks';
      blanksItem.innerHTML = `
        <input type="checkbox" class="filter-checkbox-blanks">
        <span><em>(Blanks)</em></span>
      `;
      this.blanksCheckbox = blanksItem.querySelector('.filter-checkbox-blanks')!;
      this.blanksCheckbox.checked = this.currentShowBlanks;
      this.blanksCheckbox.addEventListener('change', () => this.updateSelectAllState());
      this.valueListContainer.appendChild(blanksItem);
    }

    // Add value checkboxes
    for (const value of this.filteredValues) {
      const item = document.createElement('label');
      item.className = 'filter-item';
      
      const checkbox = document.createElement('input');
      checkbox.type = 'checkbox';
      checkbox.className = 'filter-checkbox-value';
      checkbox.checked = this.currentSelectedValues.has(value);
      checkbox.dataset.value = value;
      checkbox.addEventListener('change', () => this.onValueCheckboxChange(value, checkbox.checked));

      const span = document.createElement('span');
      span.textContent = value;

      item.appendChild(checkbox);
      item.appendChild(span);
      this.valueListContainer.appendChild(item);

      this.valueCheckboxes.set(value, checkbox);
    }
  }

  private onSearchInput(): void {
    if (!this.searchInput) return;

    const searchTerm = this.searchInput.value.toLowerCase().trim();
    if (searchTerm === '') {
      this.filteredValues = [...this.allValues];
    } else {
      this.filteredValues = this.allValues.filter(v => 
        v.toLowerCase().includes(searchTerm)
      );
    }

    this.renderValueList();
    this.updateSelectAllState();
  }

  private onSelectAllChange(): void {
    if (!this.selectAllCheckbox) return;

    const isChecked = this.selectAllCheckbox.checked;

    // Update all visible value checkboxes
    for (const value of this.filteredValues) {
      const checkbox = this.valueCheckboxes.get(value);
      if (checkbox) {
        checkbox.checked = isChecked;
        if (isChecked) {
          this.currentSelectedValues.add(value);
        } else {
          this.currentSelectedValues.delete(value);
        }
      }
    }

    // Update blanks checkbox
    if (this.blanksCheckbox && this.searchInput?.value.trim() === '') {
      this.blanksCheckbox.checked = isChecked;
      this.currentShowBlanks = isChecked;
    }
  }

  private onValueCheckboxChange(value: string, checked: boolean): void {
    if (checked) {
      this.currentSelectedValues.add(value);
    } else {
      this.currentSelectedValues.delete(value);
    }
    this.updateSelectAllState();
  }

  private updateSelectAllState(): void {
    if (!this.selectAllCheckbox) return;

    // Count checked boxes in the current filtered view
    let checkedCount = 0;
    let totalCount = this.filteredValues.length;

    for (const value of this.filteredValues) {
      if (this.currentSelectedValues.has(value)) {
        checkedCount++;
      }
    }

    if (this.hasBlankValues && this.blanksCheckbox && this.searchInput?.value.trim() === '') {
      totalCount++;
      if (this.currentShowBlanks) checkedCount++;
    }

    // Update Select All checkbox state
    if (checkedCount === 0) {
      this.selectAllCheckbox.checked = false;
      this.selectAllCheckbox.indeterminate = false;
    } else if (checkedCount === totalCount) {
      this.selectAllCheckbox.checked = true;
      this.selectAllCheckbox.indeterminate = false;
    } else {
      this.selectAllCheckbox.checked = false;
      this.selectAllCheckbox.indeterminate = true;
    }
  }

  private onOkClick(): void {
    // Get current state of blanks checkbox
    if (this.blanksCheckbox) {
      this.currentShowBlanks = this.blanksCheckbox.checked;
    }

    this.options.onApply(this.currentSelectedValues, this.currentShowBlanks);
    this.close();
  }

  private onCancelClick(): void {
    this.options.onCancel();
    this.close();
  }

  private onClearFilterClick(): void {
    this.options.onClearFilter();
    this.close();
  }
}
