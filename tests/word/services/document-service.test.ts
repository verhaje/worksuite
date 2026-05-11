import { describe, expect, it, vi } from 'vitest';
import { DocumentService } from '../../../src/word/services';
import type {
  IDocumentModel,
  IDocumentParser,
  IDocumentRenderer,
  IDocumentSaver,
} from '../../../src/word/interfaces';

function createService(): DocumentService {
  const parser: IDocumentParser = {
    parse: vi.fn(async () => ({ body: [], headers: { default: [] }, footers: { default: [] }, hasFirstPageHeaderFooter: false, hasEvenOddHeaderFooter: false } as IDocumentModel)),
  };
  const renderer: IDocumentRenderer = {
    render: vi.fn(() => document.createElement('div')),
  };
  const saver: IDocumentSaver = {
    save: vi.fn(),
  };

  return new DocumentService(parser, renderer, saver);
}

describe('DocumentService', () => {
  it('normalizes template file names to editable .docx names', () => {
    const service = createService();

    expect(service.getEditableFileName('Proposal.dotx')).toBe('Proposal.docx');
    expect(service.getEditableFileName('Proposal.DOTX')).toBe('Proposal.docx');
    expect(service.getEditableFileName('Proposal.docx')).toBe('Proposal.docx');
  });
});