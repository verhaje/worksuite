/**
 * Single Responsibility: only extracts files from a ZIP archive.
 * Dependency Inversion: consumers depend on this interface, not on JSZip directly.
 */
export interface IZipExtractor {
  extract(file: File | ArrayBuffer): Promise<Map<string, ArrayBuffer | string>>;
  extractText(file: File | ArrayBuffer, entryPath: string): Promise<string>;
  extractBinary(file: File | ArrayBuffer, entryPath: string): Promise<ArrayBuffer>;
  listEntries(file: File | ArrayBuffer): Promise<string[]>;
  updateEntries(file: File | ArrayBuffer, updates: Map<string, string | ArrayBuffer>): Promise<ArrayBuffer>;
  createArchive(entries: Map<string, string | ArrayBuffer>): Promise<ArrayBuffer>;
}
