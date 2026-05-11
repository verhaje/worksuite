/**
 * ClipboardManager — in-memory clipboard shared across all apps.
 *
 * Supports three clip types:
 *  - 'word-elements'  — one or more IDocumentElement objects from the Word app.
 *  - 'slide-shapes'   — one or more AnyShape objects from the Slides app.
 *  - 'spreadsheet-charts' — one or more UserChart objects from the Spreadsheet app.
 */
import type { IDocumentElement } from '@/word/interfaces';
import type { AnyShape } from '@/slides/types';
import type { UserChart } from '@/spreadsheet/types';

export type WordClipboard = {
  readonly kind: 'word-elements';
  /** Deep-clones captured at copy time. */
  readonly elements: readonly IDocumentElement[];
};

export type SlideShapesClipboard = {
  readonly kind: 'slide-shapes';
  /** Deep-clones captured at copy time. */
  readonly shapes: readonly AnyShape[];
};

export type SpreadsheetChartsClipboard = {
  readonly kind: 'spreadsheet-charts';
  /** Deep-clones captured at copy time. */
  readonly charts: readonly UserChart[];
};

export type ClipboardContent =
  | WordClipboard
  | SlideShapesClipboard
  | SpreadsheetChartsClipboard;

/**
 * Singleton in-memory clipboard. Does not interact with the OS clipboard API.
 * All content is deep-cloned on both copy and paste so originals are never mutated.
 */
export class ClipboardManager {
  private static _instance: ClipboardManager | null = null;

  private content: ClipboardContent | null = null;

  private constructor() {}

  static getInstance(): ClipboardManager {
    if (!ClipboardManager._instance) {
      ClipboardManager._instance = new ClipboardManager();
    }
    return ClipboardManager._instance;
  }

  /** Store word document elements. Clones are stored immediately. */
  copyWordElements(elements: readonly IDocumentElement[]): void {
    this.content = {
      kind: 'word-elements',
      elements: structuredClone(elements) as IDocumentElement[],
    };
  }

  /** Store slide shapes. Clones are stored immediately. */
  copySlideShapes(shapes: readonly AnyShape[]): void {
    this.content = {
      kind: 'slide-shapes',
      shapes: structuredClone(shapes) as AnyShape[],
    };
  }

  /** Store spreadsheet charts. Clones are stored immediately. */
  copySpreadsheetCharts(charts: readonly UserChart[]): void {
    this.content = {
      kind: 'spreadsheet-charts',
      charts: structuredClone(charts) as UserChart[],
    };
  }

  /** Returns fresh clones of the current clipboard, or null if empty. */
  paste(): ClipboardContent | null {
    if (!this.content) return null;
    return structuredClone(this.content) as ClipboardContent;
  }

  /** Returns the kind of the current clipboard content, or null. */
  get currentKind(): ClipboardContent['kind'] | null {
    return this.content?.kind ?? null;
  }

  isEmpty(): boolean {
    return this.content === null;
  }

  clear(): void {
    this.content = null;
  }
}
