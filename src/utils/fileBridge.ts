import { DocumentKind } from '../types/office';

export interface OpenedBinaryFile {
  fileName: string;
  filePath?: string;
  data: Uint8Array;
  kind: DocumentKind;
}

export function detectKindFromFilename(name: string): DocumentKind | null {
  const lower = name.toLowerCase();
  if (lower.endsWith('.docx')) return 'word';
  if (lower.endsWith('.xlsx')) return 'excel';
  if (lower.endsWith('.pptx')) return 'powerpoint';
  return null;
}

export function isRunningInElectron(): boolean {
  return Boolean(typeof window !== 'undefined' && window.macOffice?.isElectron);
}

export function isMacPlatform(): boolean {
  if (typeof window !== 'undefined' && window.macOffice?.platform) {
    return window.macOffice.platform === 'darwin';
  }
  if (typeof navigator !== 'undefined') {
    return /Mac|iPhone|iPad/i.test(navigator.platform || navigator.userAgent);
  }
  return false;
}

/**
 * Open a local .docx / .xlsx / .pptx file via Electron native dialog or Web file picker fallback
 */
export async function pickAndReadOfficeFile(
  allowedExtensions: string[] = ['docx', 'xlsx', 'pptx']
): Promise<OpenedBinaryFile | null> {
  if (window.macOffice?.openFileDialog) {
    const res = await window.macOffice.openFileDialog(allowedExtensions);
    if (res.canceled || !res.data || !res.fileName) return null;
    const kind = detectKindFromFilename(res.fileName);
    if (!kind) return null;
    return {
      fileName: res.fileName,
      filePath: res.filePath,
      data: res.data instanceof Uint8Array ? res.data : new Uint8Array(res.data),
      kind,
    };
  }

  // Browser preview fallback
  return new Promise((resolve) => {
    const input = document.createElement('input');
    input.type = 'file';
    input.accept = allowedExtensions.map((e) => `.${e}`).join(',');
    input.onchange = async () => {
      const file = input.files?.[0];
      if (!file) {
        resolve(null);
        return;
      }
      const kind = detectKindFromFilename(file.name);
      if (!kind) {
        resolve(null);
        return;
      }
      const buf = await file.arrayBuffer();
      resolve({
        fileName: file.name,
        data: new Uint8Array(buf),
        kind,
      });
    };
    input.click();
  });
}

/**
 * Save a binary file via Electron native dialog/fs or browser download fallback
 */
export async function saveBinaryFile(options: {
  defaultName: string;
  extension: 'docx' | 'xlsx' | 'pptx';
  data: Uint8Array;
  existingPath?: string;
}): Promise<{ saved: boolean; filePath?: string; fileName?: string }> {
  const safeName = options.defaultName.toLowerCase().endsWith(`.${options.extension}`)
    ? options.defaultName
    : `${options.defaultName}.${options.extension}`;

  if (window.macOffice?.saveFileDialog) {
    const res = await window.macOffice.saveFileDialog({
      defaultName: safeName,
      extension: options.extension,
      data: options.data,
      existingPath: options.existingPath,
    });
    if (res.canceled || res.error) {
      return { saved: false };
    }
    return { saved: true, filePath: res.filePath, fileName: res.fileName || safeName };
  }

  // Browser download fallback
  const mimeMap: Record<string, string> = {
    docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  };
  const blob = new Blob([options.data as unknown as BlobPart], {
    type: mimeMap[options.extension] || 'application/octet-stream',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = safeName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
  return { saved: true, fileName: safeName };
}

/**
 * Export current view to PDF via Electron printToPDF or window.print()
 */
export async function exportDocumentToPdf(defaultName: string): Promise<boolean> {
  if (window.macOffice?.exportPdfDialog) {
    const res = await window.macOffice.exportPdfDialog(defaultName);
    return !res.canceled && !res.error;
  }
  window.print();
  return true;
}

/**
 * Pick an image file as a Data URL (for Word / PowerPoint insertion)
 */
export function pickImageAsDataUrl(): Promise<string | null> {
  return new Promise((resolve) => {
    const input = document.createElement('input');
    input.type = 'file';
    input.accept = 'image/png,image/jpeg,image/webp,image/gif,image/svg+xml';
    input.onchange = () => {
      const file = input.files?.[0];
      if (!file) {
        resolve(null);
        return;
      }
      const reader = new FileReader();
      reader.onload = () => resolve(typeof reader.result === 'string' ? reader.result : null);
      reader.onerror = () => resolve(null);
      reader.readAsDataURL(file);
    };
    input.click();
  });
}
