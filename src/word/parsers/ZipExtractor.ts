import JSZip from 'jszip';
import { IZipExtractor } from '../interfaces';

/**
 * Single Responsibility: extracts content from ZIP (docx) archives.
 * Dependency Inversion: wraps JSZip behind IZipExtractor interface.
 */
export class ZipExtractor implements IZipExtractor {
  private async load(file: File | ArrayBuffer): Promise<JSZip> {
    return JSZip.loadAsync(file);
  }

  async extract(file: File | ArrayBuffer): Promise<Map<string, ArrayBuffer | string>> {
    const zip = await this.load(file);
    const result = new Map<string, ArrayBuffer | string>();
    const entries = Object.keys(zip.files);

    for (const entry of entries) {
      if (!zip.files[entry].dir) {
        const content = await zip.files[entry].async('arraybuffer');
        result.set(entry, content);
      }
    }

    return result;
  }

  async extractText(file: File | ArrayBuffer, entryPath: string): Promise<string> {
    const zip = await this.load(file);
    const entry = zip.file(entryPath);
    if (!entry) {
      throw new Error(`Entry not found in archive: ${entryPath}`);
    }
    return entry.async('text');
  }

  async extractBinary(file: File | ArrayBuffer, entryPath: string): Promise<ArrayBuffer> {
    const zip = await this.load(file);
    const entry = zip.file(entryPath);
    if (!entry) {
      throw new Error(`Entry not found in archive: ${entryPath}`);
    }
    return entry.async('arraybuffer');
  }

  async listEntries(file: File | ArrayBuffer): Promise<string[]> {
    const zip = await this.load(file);
    return Object.keys(zip.files).filter((name) => !zip.files[name].dir);
  }

  async updateEntries(file: File | ArrayBuffer, updates: Map<string, string | ArrayBuffer>): Promise<ArrayBuffer> {
    const zip = await this.load(file);

    for (const [entryPath, content] of updates.entries()) {
      zip.file(entryPath, content);
    }

    return zip.generateAsync({
      type: 'arraybuffer',
      compression: 'DEFLATE',
    });
  }

  async createArchive(entries: Map<string, string | ArrayBuffer>): Promise<ArrayBuffer> {
    const zip = new JSZip();

    for (const [entryPath, content] of entries.entries()) {
      zip.file(entryPath, content);
    }

    return zip.generateAsync({
      type: 'arraybuffer',
      compression: 'DEFLATE',
    });
  }
}
