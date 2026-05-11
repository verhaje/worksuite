// WordCountUtils.ts — Utility functions for counting words and characters in a document.

import type { IDocumentModel, IDocumentElement } from '../interfaces';
import { ElementType } from '../interfaces';
import type { ParagraphElement, RunElement } from '../models';

export interface WordCountStats {
  words: number;
  characters: number;
  charactersNoSpaces: number;
}

/**
 * Counts words and characters in a document model.
 * Traverses all text runs across all paragraphs, including nested content like tables.
 */
export function countDocumentWords(model: IDocumentModel): WordCountStats {
  let words = 0;
  let characters = 0;
  let charactersNoSpaces = 0;

  const processRun = (run: RunElement): void => {
    const text = run.text || '';
    characters += text.length;
    charactersNoSpaces += text.replace(/\s/g, '').length;
    
    // Split by whitespace and count non-empty segments as words
    const wordMatches = text.match(/\S+/g);
    if (wordMatches) {
      words += wordMatches.length;
    }
  };

  const processElement = (element: IDocumentElement): void => {
    if (element.type === ElementType.Run) {
      processRun(element as RunElement);
    } else if (element.type === ElementType.Paragraph) {
      const paragraph = element as ParagraphElement;
      for (const child of paragraph.children) {
        processElement(child);
      }
    } else if (element.type === ElementType.Table) {
      // Tables have rows > cells > paragraphs
      for (const row of element.children) {
        for (const cell of row.children) {
          for (const cellContent of cell.children) {
            processElement(cellContent);
          }
        }
      }
    } else if (element.type === ElementType.Hyperlink) {
      // Hyperlinks contain runs
      for (const child of element.children) {
        processElement(child);
      }
    }
    // Skip images, shapes, charts - they don't contribute to word count
  };

  // Process the main document body
  for (const element of model.body) {
    processElement(element);
  }

  // Process headers
  if (model.headers) {
    for (const element of model.headers.default) {
      processElement(element);
    }
    if (model.headers.first) {
      for (const element of model.headers.first) {
        processElement(element);
      }
    }
    if (model.headers.even) {
      for (const element of model.headers.even) {
        processElement(element);
      }
    }
  }

  // Process footers
  if (model.footers) {
    for (const element of model.footers.default) {
      processElement(element);
    }
    if (model.footers.first) {
      for (const element of model.footers.first) {
        processElement(element);
      }
    }
    if (model.footers.even) {
      for (const element of model.footers.even) {
        processElement(element);
      }
    }
  }

  // Process footnotes (Map structure)
  if (model.footnotes) {
    for (const footnoteElements of model.footnotes.values()) {
      for (const element of footnoteElements) {
        processElement(element);
      }
    }
  }

  // Process endnotes (Map structure)
  if (model.endnotes) {
    for (const endnoteElements of model.endnotes.values()) {
      for (const element of endnoteElements) {
        processElement(element);
      }
    }
  }

  return { words, characters, charactersNoSpaces };
}

/**
 * Formats word count stats for display.
 * Returns a string like "1,234 words | 5,678 characters"
 */
export function formatWordCount(stats: WordCountStats): string {
  const wordStr = stats.words.toLocaleString();
  const charStr = stats.characters.toLocaleString();
  return `${wordStr} word${stats.words === 1 ? '' : 's'} | ${charStr} character${stats.characters === 1 ? '' : 's'}`;
}
