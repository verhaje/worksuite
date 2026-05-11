/**
 * Shared font definitions used across all applications (Slides, Spreadsheet, Word).
 *
 * FONT_STACKS  – maps a font family name to a CSS font-family stack with safe fallbacks.
 * TOOLBAR_FONT_OPTIONS – ordered list of fonts shown in toolbar dropdowns.
 */

export const FONT_STACKS: Record<string, string> = {
  // --- Sans-serif (system) ---
  'Aptos':                  'Aptos, Calibri, Arial, sans-serif',
  'Aptos Display':          '"Aptos Display", Aptos, Calibri, Arial, sans-serif',
  'Calibri':                '"Calibri", "Segoe UI", Arial, sans-serif',
  'Calibri Light':          '"Calibri Light", "Calibri", "Segoe UI Light", Arial, sans-serif',
  'Arial':                  'Arial, Helvetica, sans-serif',
  'Arial Black':            '"Arial Black", Arial, sans-serif',
  'Helvetica':              'Helvetica, Arial, sans-serif',
  'Tahoma':                 'Tahoma, Geneva, sans-serif',
  'Verdana':                'Verdana, Geneva, sans-serif',
  'Trebuchet MS':           '"Trebuchet MS", Helvetica, sans-serif',
  'Segoe UI':               '"Segoe UI", Tahoma, Geneva, sans-serif',
  'Century Gothic':         '"Century Gothic", Arial, sans-serif',
  'Gill Sans MT':           '"Gill Sans MT", "Gill Sans", Arial, sans-serif',
  'Franklin Gothic Medium': '"Franklin Gothic Medium", "Franklin Gothic", Arial, sans-serif',
  'Impact':                 'Impact, "Arial Black", sans-serif',

  // --- Sans-serif (Google Fonts) ---
  'Lato':        '"Lato", Arial, sans-serif',
  'Montserrat':  '"Montserrat", Arial, sans-serif',
  'Nunito':      '"Nunito", Arial, sans-serif',
  'Open Sans':   '"Open Sans", Arial, sans-serif',
  'Oswald':      '"Oswald", Arial, sans-serif',
  'Poppins':     '"Poppins", Arial, sans-serif',
  'Raleway':     '"Raleway", Arial, sans-serif',
  'Roboto':      '"Roboto", Arial, sans-serif',

  // --- Serif (system) ---
  'Times New Roman':  '"Times New Roman", Times, serif',
  'Georgia':          'Georgia, "Times New Roman", serif',
  'Palatino Linotype': '"Palatino Linotype", Palatino, Georgia, serif',
  'Book Antiqua':     '"Book Antiqua", Palatino, Georgia, serif',
  'Garamond':         'Garamond, "Times New Roman", serif',
  'Cambria':          'Cambria, Georgia, serif',

  // --- Serif (Google Fonts) ---
  'Lora':            '"Lora", Georgia, serif',
  'Merriweather':    '"Merriweather", Georgia, serif',
  'Playfair Display': '"Playfair Display", Georgia, serif',

  // --- Monospace (system) ---
  'Courier New':   '"Courier New", Courier, monospace',
  'Consolas':      'Consolas, Monaco, "Courier New", monospace',
  'Lucida Console': '"Lucida Console", Monaco, monospace',

  // --- Monospace (Google Fonts) ---
  'JetBrains Mono':  '"JetBrains Mono", Consolas, Monaco, monospace',
  'Source Code Pro': '"Source Code Pro", Consolas, Monaco, monospace',

  // --- Decorative ---
  'Comic Sans MS':  '"Comic Sans MS", cursive, sans-serif',
  'Brush Script MT': '"Brush Script MT", cursive',
};

export interface FontOption {
  value: string;
  label: string;
}

/** Ordered list of fonts for toolbar dropdowns, grouped by category. */
export const TOOLBAR_FONT_OPTIONS: FontOption[] = [
  // Sans-serif — modern office
  { value: 'Aptos',                   label: 'Aptos' },
  { value: 'Aptos Display',           label: 'Aptos Display' },
  { value: 'Calibri',                 label: 'Calibri' },
  { value: 'Calibri Light',           label: 'Calibri Light' },
  { value: 'Arial',                   label: 'Arial' },
  { value: 'Arial Black',             label: 'Arial Black' },
  { value: 'Helvetica',               label: 'Helvetica' },
  { value: 'Tahoma',                  label: 'Tahoma' },
  { value: 'Verdana',                 label: 'Verdana' },
  { value: 'Trebuchet MS',            label: 'Trebuchet MS' },
  { value: 'Segoe UI',                label: 'Segoe UI' },
  { value: 'Century Gothic',          label: 'Century Gothic' },
  { value: 'Gill Sans MT',            label: 'Gill Sans MT' },
  { value: 'Franklin Gothic Medium',  label: 'Franklin Gothic Medium' },
  { value: 'Impact',                  label: 'Impact' },

  // Sans-serif — Google Fonts
  { value: 'Lato',       label: 'Lato' },
  { value: 'Montserrat', label: 'Montserrat' },
  { value: 'Nunito',     label: 'Nunito' },
  { value: 'Open Sans',  label: 'Open Sans' },
  { value: 'Oswald',     label: 'Oswald' },
  { value: 'Poppins',    label: 'Poppins' },
  { value: 'Raleway',    label: 'Raleway' },
  { value: 'Roboto',     label: 'Roboto' },

  // Serif — system
  { value: 'Times New Roman',   label: 'Times New Roman' },
  { value: 'Georgia',           label: 'Georgia' },
  { value: 'Palatino Linotype', label: 'Palatino Linotype' },
  { value: 'Book Antiqua',      label: 'Book Antiqua' },
  { value: 'Garamond',          label: 'Garamond' },
  { value: 'Cambria',           label: 'Cambria' },

  // Serif — Google Fonts
  { value: 'Lora',             label: 'Lora' },
  { value: 'Merriweather',     label: 'Merriweather' },
  { value: 'Playfair Display', label: 'Playfair Display' },

  // Monospace — system
  { value: 'Courier New',    label: 'Courier New' },
  { value: 'Consolas',       label: 'Consolas' },
  { value: 'Lucida Console', label: 'Lucida Console' },

  // Monospace — Google Fonts
  { value: 'JetBrains Mono',  label: 'JetBrains Mono' },
  { value: 'Source Code Pro', label: 'Source Code Pro' },

  // Decorative
  { value: 'Comic Sans MS',  label: 'Comic Sans MS' },
  { value: 'Brush Script MT', label: 'Brush Script MT' },
];

/** Returns the CSS font-family stack for a given font name, falling back gracefully. */
export function getFontStack(fontFamily: string): string {
  if (!fontFamily) return 'inherit';
  if (FONT_STACKS[fontFamily]) return FONT_STACKS[fontFamily];

  const lower = fontFamily.toLowerCase();
  if (lower.includes('mono') || lower.includes('code') || lower.includes('console') || lower.includes('courier')) {
    return `"${fontFamily}", "Courier New", monospace`;
  }
  if (lower.includes('serif') || lower.includes('roman') || lower.includes('georgia') || lower.includes('garamond')) {
    return `"${fontFamily}", "Times New Roman", serif`;
  }
  return `"${fontFamily}", Arial, sans-serif`;
}
