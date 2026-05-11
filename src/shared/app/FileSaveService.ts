import { FileNamePromptDialog } from '@/shared/ui/FileNamePromptDialog';

export interface SaveFileFilter {
  name: string;
  extensions: string[];
}

export interface SaveFileRequest {
  defaultFileName: string;
  title?: string;
  filters?: SaveFileFilter[];
  mimeType?: string;
}

function normalizeFileName(input: string, fallback: string): string {
  const value = input.trim();
  if (!value) {
    return fallback;
  }
  return value.replace(/[\\/:*?"<>|]/g, '_');
}

function splitBaseName(filePath: string): string {
  const parts = filePath.split(/[\\/]/g);
  return parts[parts.length - 1] || filePath;
}

function asBlob(payload: Blob | File | ArrayBuffer | Uint8Array, mimeType?: string): Blob {
  if (payload instanceof Blob) {
    return payload;
  }
  if (payload instanceof ArrayBuffer) {
    return new Blob([payload], { type: mimeType ?? 'application/octet-stream' });
  }
  const bytes = new Uint8Array(payload.byteLength);
  bytes.set(payload);
  return new Blob([bytes.buffer], { type: mimeType ?? 'application/octet-stream' });
}

async function toUint8Array(payload: Blob | File | ArrayBuffer | Uint8Array): Promise<Uint8Array> {
  if (payload instanceof Uint8Array) {
    return payload;
  }

  if (payload instanceof ArrayBuffer) {
    return new Uint8Array(payload);
  }

  if (typeof payload.arrayBuffer === 'function') {
    return new Uint8Array(await payload.arrayBuffer());
  }

  return await new Promise<Uint8Array>((resolve, reject) => {
    const reader = new FileReader();
    reader.onerror = () => reject(reader.error ?? new Error('Failed to read blob bytes'));
    reader.onload = () => {
      const result = reader.result;
      if (result instanceof ArrayBuffer) {
        resolve(new Uint8Array(result));
        return;
      }
      reject(new Error('Unexpected blob reader result type'));
    };
    reader.readAsArrayBuffer(payload);
  });
}

/**
 * Saves file bytes with a user-facing rename prompt.
 * Web: custom filename modal + browser download.
 * Desktop: native Save As dialog + write via Electron main process.
 */
export async function saveFileWithPrompt(
  payload: Blob | File | ArrayBuffer | Uint8Array,
  request: SaveFileRequest,
): Promise<string | null> {
  const fallbackName = request.defaultFileName;
  const blob = asBlob(payload, request.mimeType);

  if (window.electronAPI?.showSaveDialog && window.electronAPI?.writeFile) {
    const targetPath = await window.electronAPI.showSaveDialog({
      defaultPath: fallbackName,
      title: request.title ?? 'Save File',
      filters: request.filters,
    });

    if (!targetPath) {
      return null;
    }

    const bytes = await toUint8Array(payload);
    await window.electronAPI.writeFile(targetPath, bytes);
    return splitBaseName(targetPath);
  }

  const chosenName = await FileNamePromptDialog.prompt({
    title: request.title ?? 'Save File',
    message: 'Choose a file name for the download.',
    defaultValue: fallbackName,
    confirmText: 'Download',
  });

  if (!chosenName) {
    return null;
  }

  const fileName = normalizeFileName(chosenName, fallbackName);
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = fileName;
  document.body.appendChild(link);
  link.click();
  link.remove();
  URL.revokeObjectURL(url);
  return fileName;
}
