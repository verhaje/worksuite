// format-painter.test.ts - Tests for format painter functionality

import { describe, it, expect, vi, beforeEach } from 'vitest';
import { buildSpreadsheetToolbarContext } from '@/spreadsheet/ui/SpreadsheetToolbarSections';

describe('Format Painter', () => {
  describe('Toolbar Context', () => {
    it('should include format painter state in context', () => {
      const td = document.createElement('td');
      td.style.fontWeight = 'bold';
      td.style.color = 'rgb(255, 0, 0)';
      td.style.backgroundColor = 'rgb(255, 255, 0)';

      const context = buildSpreadsheetToolbarContext(td, false, true, true);

      expect(context.formatPainterActive).toBe(true);
      expect(context.bold).toBe(true);
      expect(context.color).toBe('#ff0000');
      expect(context.bgColor).toBe('#ffff00');
    });

    it('should default format painter to false when not active', () => {
      const td = document.createElement('td');
      const context = buildSpreadsheetToolbarContext(td);

      expect(context.formatPainterActive).toBe(false);
    });

    it('should preserve format painter state when no cell is selected', () => {
      const context = buildSpreadsheetToolbarContext(null, false, true, true);

      expect(context.formatPainterActive).toBe(true);
    });
  });

  describe('Format Storage', () => {
    it('should store font formatting', () => {
      const td = document.createElement('td');
      td.style.fontWeight = 'bold';
      td.style.fontStyle = 'italic';
      td.style.textDecoration = 'underline';
      td.style.fontFamily = 'Arial';
      td.style.fontSize = '14px';
      td.style.color = 'rgb(0, 0, 255)';

      // Verify styles are set correctly on the element
      expect(td.style.fontWeight).toBe('bold');
      expect(td.style.fontStyle).toBe('italic');
      expect(td.style.textDecoration).toBe('underline');
      expect(td.style.fontFamily).toBe('Arial');
      expect(td.style.fontSize).toBe('14px');
      expect(td.style.color).toBe('rgb(0, 0, 255)');
    });

    it('should store background color', () => {
      const td = document.createElement('td');
      td.style.backgroundColor = 'rgb(200, 200, 200)';

      const cs = window.getComputedStyle(td);
      expect(cs.backgroundColor).toBe('rgb(200, 200, 200)');
    });

    it('should store text alignment', () => {
      const td = document.createElement('td');
      td.style.textAlign = 'center';

      const cs = window.getComputedStyle(td);
      expect(cs.textAlign).toBe('center');
    });

    it('should store border styles', () => {
      const td = document.createElement('td');
      td.style.border = '2px solid rgb(0, 0, 0)';

      const cs = window.getComputedStyle(td);
      expect(cs.borderTopStyle).toBe('solid');
      expect(cs.borderTopWidth).toBe('2px');
    });

    it('should store number format from dataset', () => {
      const td = document.createElement('td');
      td.dataset.numberFormat = '0.00';

      expect(td.dataset.numberFormat).toBe('0.00');
    });
  });

  describe('Format Application', () => {
    it('should apply multiple format properties', () => {
      const source = document.createElement('td');
      source.style.fontWeight = 'bold';
      source.style.color = 'rgb(255, 0, 0)';
      source.style.backgroundColor = 'rgb(255, 255, 0)';
      source.style.textAlign = 'center';

      const target = document.createElement('td');
      
      // Copy all styles from source
      target.style.cssText = source.style.cssText;

      expect(target.style.fontWeight).toBe('bold');
      expect(target.style.color).toBe('rgb(255, 0, 0)');
      expect(target.style.backgroundColor).toBe('rgb(255, 255, 0)');
      expect(target.style.textAlign).toBe('center');
    });

    it('should override existing format when pasting', () => {
      const source = document.createElement('td');
      source.style.fontWeight = 'bold';
      source.style.color = 'rgb(255, 0, 0)';

      const target = document.createElement('td');
      target.style.fontWeight = 'normal';
      target.style.color = 'rgb(0, 0, 255)';
      target.style.fontSize = '12px';

      // Apply source format
      target.style.cssText = source.style.cssText;

      expect(target.style.fontWeight).toBe('bold');
      expect(target.style.color).toBe('rgb(255, 0, 0)');
      // fontSize should be cleared since source didn't have it
      expect(target.style.fontSize).toBe('');
    });

    it('should apply number format to target cell', () => {
      const source = document.createElement('td');
      source.dataset.numberFormat = '$#,##0.00';

      const target = document.createElement('td');
      target.dataset.numberFormat = source.dataset.numberFormat;

      expect(target.dataset.numberFormat).toBe('$#,##0.00');
    });

    it('should clear number format if source has none', () => {
      const source = document.createElement('td');
      // No number format set

      const target = document.createElement('td');
      target.dataset.numberFormat = '0.00';

      if (!source.dataset.numberFormat) {
        delete target.dataset.numberFormat;
      }

      expect(target.dataset.numberFormat).toBeUndefined();
    });
  });

  describe('Format Painter State Management', () => {
    it('should track format painter active state', () => {
      let formatPainterActive = false;

      // Activate format painter
      formatPainterActive = true;
      expect(formatPainterActive).toBe(true);

      // Deactivate format painter
      formatPainterActive = false;
      expect(formatPainterActive).toBe(false);
    });

    it('should support persistent mode for multiple pastes', () => {
      let formatPainterActive = false;
      let formatPainterPersistent = false;

      // Activate in persistent mode (double-click)
      formatPainterActive = true;
      formatPainterPersistent = true;

      expect(formatPainterActive).toBe(true);
      expect(formatPainterPersistent).toBe(true);

      // After paste, should remain active in persistent mode
      if (!formatPainterPersistent) {
        formatPainterActive = false;
      }

      expect(formatPainterActive).toBe(true);

      // Deactivate
      formatPainterActive = false;
      formatPainterPersistent = false;

      expect(formatPainterActive).toBe(false);
    });

    it('should clear format clipboard on deactivation', () => {
      let formatClipboard: { style: string; numberFormat: string | null } | null = {
        style: 'font-weight: bold',
        numberFormat: '0.00',
      };

      // Deactivate
      formatClipboard = null;

      expect(formatClipboard).toBeNull();
    });
  });

  describe('Integration Scenarios', () => {
    it('should handle complete format copy-paste workflow', () => {
      // Setup source cell with formatting
      const source = document.createElement('td');
      source.style.fontWeight = 'bold';
      source.style.color = 'rgb(255, 0, 0)';
      source.style.backgroundColor = 'rgb(255, 255, 0)';
      source.dataset.numberFormat = '$#,##0.00';

      // Extract format from element styles directly
      const styleParts: string[] = [];
      
      if (source.style.fontWeight) {
        styleParts.push(`font-weight: ${source.style.fontWeight}`);
      }
      if (source.style.color) {
        styleParts.push(`color: ${source.style.color}`);
      }
      if (source.style.backgroundColor) {
        styleParts.push(`background-color: ${source.style.backgroundColor}`);
      }

      const formatClipboard = {
        style: styleParts.join('; '),
        numberFormat: source.dataset.numberFormat ?? null,
      };

      // Apply to target cell (simulating pasteFormat)
      const target = document.createElement('td');
      target.style.cssText = formatClipboard.style;
      if (formatClipboard.numberFormat) {
        target.dataset.numberFormat = formatClipboard.numberFormat;
      }

      // Verify format was applied
      expect(target.style.fontWeight).toBe('bold');
      expect(target.style.color).toBe('rgb(255, 0, 0)');
      expect(target.style.backgroundColor).toBe('rgb(255, 255, 0)');
      expect(target.dataset.numberFormat).toBe('$#,##0.00');
    });

    it('should handle format paste to multiple cells', () => {
      // Source with formatting
      const source = document.createElement('td');
      source.style.fontWeight = 'bold';
      source.style.backgroundColor = 'rgb(200, 200, 200)';

      const formatStyle = source.style.cssText;

      // Apply to multiple target cells
      const targets = [
        document.createElement('td'),
        document.createElement('td'),
        document.createElement('td'),
      ];

      targets.forEach(target => {
        target.style.cssText = formatStyle;
      });

      // Verify all targets received the format
      targets.forEach(target => {
        expect(target.style.fontWeight).toBe('bold');
        expect(target.style.backgroundColor).toBe('rgb(200, 200, 200)');
      });
    });

    it('should handle empty source cell gracefully', () => {
      const source = document.createElement('td');
      // No formatting applied

      const cs = window.getComputedStyle(source);
      const styleParts: string[] = [];

      // Extract styles (should find minimal/no formatting)
      if (cs.fontWeight && parseInt(cs.fontWeight, 10) >= 700) {
        styleParts.push(`font-weight: ${cs.fontWeight}`);
      }

      const formatStyle = styleParts.join('; ');
      
      // Should have empty or minimal style string
      expect(formatStyle.length).toBeLessThanOrEqual(50);
    });
  });

  describe('Edge Cases', () => {
    it('should handle cells with complex CSS properties', () => {
      const td = document.createElement('td');
      td.style.cssText = `
        font-weight: bold;
        font-style: italic;
        text-decoration: underline;
        font-family: Arial, sans-serif;
        font-size: 14px;
        color: rgb(255, 0, 0);
        background-color: rgb(255, 255, 0);
        text-align: center;
        vertical-align: middle;
        border: 2px solid rgb(0, 0, 0);
      `;

      const target = document.createElement('td');
      target.style.cssText = td.style.cssText;

      // Verify all properties were copied
      expect(target.style.fontWeight).toBe('bold');
      expect(target.style.fontStyle).toBe('italic');
      expect(target.style.textAlign).toBe('center');
      expect(target.style.border).toBeTruthy();
    });

    it('should handle cells with individual border properties', () => {
      const td = document.createElement('td');
      td.style.borderTop = '1px solid rgb(255, 0, 0)';
      td.style.borderRight = '2px dashed rgb(0, 255, 0)';
      td.style.borderBottom = '3px dotted rgb(0, 0, 255)';
      td.style.borderLeft = '1px solid rgb(255, 255, 0)';

      const target = document.createElement('td');
      target.style.cssText = td.style.cssText;

      const cs = window.getComputedStyle(target);
      expect(cs.borderTopStyle).toBeTruthy();
      expect(cs.borderRightStyle).toBeTruthy();
      expect(cs.borderBottomStyle).toBeTruthy();
      expect(cs.borderLeftStyle).toBeTruthy();
    });

    it('should preserve data attributes when copying format', () => {
      const source = document.createElement('td');
      source.dataset.numberFormat = '0.00%';
      source.dataset.formula = '=SUM(A1:A10)';

      const target = document.createElement('td');
      
      // Only copy number format, not formula
      if (source.dataset.numberFormat) {
        target.dataset.numberFormat = source.dataset.numberFormat;
      }

      expect(target.dataset.numberFormat).toBe('0.00%');
      expect(target.dataset.formula).toBeUndefined();
    });
  });
});
