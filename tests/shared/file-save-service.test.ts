import { describe, expect, it, vi, beforeEach, afterEach } from 'vitest';
import { saveFileWithPrompt } from '../../src/shared/app/FileSaveService';
import { FileNamePromptDialog } from '../../src/shared/ui/FileNamePromptDialog';

describe('saveFileWithPrompt', () => {
  const originalElectronApi = window.electronAPI;
  const originalCreateObjectUrl = URL.createObjectURL;
  const originalRevokeObjectUrl = URL.revokeObjectURL;

  beforeEach(() => {
    vi.restoreAllMocks();
    window.electronAPI = undefined;
  });

  afterEach(() => {
    window.electronAPI = originalElectronApi;
    URL.createObjectURL = originalCreateObjectUrl;
    URL.revokeObjectURL = originalRevokeObjectUrl;
    document.body.innerHTML = '';
  });

  it('uses filename prompt and browser download flow on web', async () => {
    const promptSpy = vi.spyOn(FileNamePromptDialog, 'prompt').mockResolvedValue('renamed?.docx');
    const createObjectUrlSpy = vi.fn(() => 'blob:test');
    const revokeObjectUrlSpy = vi.fn();
    URL.createObjectURL = createObjectUrlSpy;
    URL.revokeObjectURL = revokeObjectUrlSpy;

    const clickSpy = vi.fn();
    const originalCreateElement = document.createElement.bind(document);
    const createElementSpy = vi.spyOn(document, 'createElement').mockImplementation((tagName: string): any => {
      const element = originalCreateElement(tagName);
      if (tagName.toLowerCase() === 'a') {
        (element as HTMLAnchorElement).click = clickSpy;
      }
      return element;
    });

    const result = await saveFileWithPrompt(new Blob(['abc']), {
      defaultFileName: 'document.docx',
      title: 'Save Word Document',
    });

    expect(promptSpy).toHaveBeenCalled();
    expect(createObjectUrlSpy).toHaveBeenCalledTimes(1);
    expect(clickSpy).toHaveBeenCalledTimes(1);
    expect(revokeObjectUrlSpy).toHaveBeenCalledWith('blob:test');
    expect(result).toBe('renamed_.docx');

    createElementSpy.mockRestore();
  });

  it('uses native desktop Save As flow when electron api is available', async () => {
    const showSaveDialog = vi.fn().mockResolvedValue('C:\\temp\\slides-final.pptx');
    const writeFile = vi.fn().mockResolvedValue(true);
    window.electronAPI = {
      isDesktop: true,
      platform: 'win32',
      onOpenFile: vi.fn(),
      readFile: vi.fn(),
      getSpellcheckLanguages: vi.fn(),
      setSpellcheckLanguages: vi.fn(),
      showSaveDialog,
      writeFile,
    };

    const promptSpy = vi.spyOn(FileNamePromptDialog, 'prompt');

    const result = await saveFileWithPrompt(new Uint8Array([1, 2, 3]), {
      defaultFileName: 'presentation.pptx',
      title: 'Save Presentation',
      filters: [{ name: 'PowerPoint Presentation', extensions: ['pptx'] }],
    });

    expect(showSaveDialog).toHaveBeenCalledTimes(1);
    expect(writeFile).toHaveBeenCalledTimes(1);
    expect(promptSpy).not.toHaveBeenCalled();
    expect(result).toBe('slides-final.pptx');
  });
});
