import { DocKind } from '../types/office';

export function uid(prefix = 'id'): string {
  return `${prefix}_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 8)}`;
}

export function base64ToUint8Array(base64: string): Uint8Array {
  const clean = base64.includes(',') ? base64.split(',')[1] : base64;
  const binary = atob(clean);
  const len = binary.length;
  const bytes = new Uint8Array(len);
  for (let i = 0; i < len; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
}

export function uint8ArrayToBase64(bytes: Uint8Array): string {
  let binary = '';
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunk));
  }
  return btoa(binary);
}

export function arrayBufferToBase64(buffer: ArrayBuffer): string {
  return uint8ArrayToBase64(new Uint8Array(buffer));
}

export function blobToBase64(blob: Blob): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onloadend = () => {
      const result = String(reader.result || '');
      const idx = result.indexOf(',');
      resolve(idx >= 0 ? result.slice(idx + 1) : result);
    };
    reader.onerror = () => reject(reader.error);
    reader.readAsDataURL(blob);
  });
}

export function detectDocKind(filename: string, mimeType = ''): { kind: DocKind; extension: string } | null {
  const lower = filename.toLowerCase();
  const mime = mimeType.toLowerCase();

  if (lower.endsWith('.docx') || mime.includes('wordprocessingml')) {
    return { kind: 'word', extension: 'docx' };
  }
  if (lower.endsWith('.doc') || lower.endsWith('.rtf') || mime === 'application/msword' || mime.includes('rtf')) {
    return { kind: 'word', extension: 'docx' };
  }
  if (lower.endsWith('.txt') || lower.endsWith('.html') || lower.endsWith('.htm') || lower.endsWith('.md') || lower.endsWith('.xml')) {
    return { kind: 'word', extension: 'docx' };
  }
  if (lower.endsWith('.xlsx') || mime.includes('spreadsheetml')) {
    return { kind: 'excel', extension: 'xlsx' };
  }
  if (lower.endsWith('.xls') || mime === 'application/vnd.ms-excel') {
    return { kind: 'excel', extension: 'xlsx' };
  }
  if (lower.endsWith('.csv') || mime.includes('csv')) {
    return { kind: 'excel', extension: 'xlsx' };
  }
  if (lower.endsWith('.pptx') || mime.includes('presentationml')) {
    return { kind: 'ppt', extension: 'pptx' };
  }
  if (lower.endsWith('.ppt') || mime === 'application/vnd.ms-powerpoint') {
    return { kind: 'ppt', extension: 'pptx' };
  }
  return null;
}

export function getMimeTypeForKind(kind: DocKind): string {
  switch (kind) {
    case 'word':
      return 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
    case 'excel':
      return 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
    case 'ppt':
      return 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
  }
}

export function ensureExtension(name: string, ext: string): string {
  const trimmed = name.trim() || 'Dokumen';
  const suffix = `.${ext.toLowerCase()}`;
  return trimmed.toLowerCase().endsWith(suffix) ? trimmed : `${trimmed}${suffix}`;
}

export function formatBytes(bytes: number): string {
  if (!bytes || bytes <= 0) return '0 B';
  const units = ['B', 'KB', 'MB', 'GB'];
  let val = bytes;
  let u = 0;
  while (val >= 1024 && u < units.length - 1) {
    val /= 1024;
    u++;
  }
  return `${val < 10 && u > 0 ? val.toFixed(1) : Math.round(val)} ${units[u]}`;
}

export function formatRelativeTime(timestamp: number): string {
  const diff = Date.now() - timestamp;
  if (diff < 60_000) return 'Baru saja';
  if (diff < 3_600_000) return `${Math.floor(diff / 60_000)} mnt lalu`;
  if (diff < 86_400_000) return `${Math.floor(diff / 3_600_000)} jam lalu`;
  const d = new Date(timestamp);
  return d.toLocaleDateString('id-ID', { day: 'numeric', month: 'short', year: 'numeric' });
}

export function colIndexToLetter(index: number): string {
  let n = index + 1;
  let result = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    result = String.fromCharCode(65 + rem) + result;
    n = Math.floor((n - 1) / 26);
  }
  return result;
}

export function letterToColIndex(letters: string): number {
  let col = 0;
  const upper = letters.toUpperCase();
  for (let i = 0; i < upper.length; i++) {
    col = col * 26 + (upper.charCodeAt(i) - 64);
  }
  return col - 1;
}

export function toCellKey(col: number, row: number): string {
  return `${colIndexToLetter(col)}${row + 1}`;
}

export function parseCellKey(key: string): { col: number; row: number } | null {
  const m = /^\$?([A-Za-z]+)\$?(\d+)$/.exec(key.trim());
  if (!m) return null;
  return {
    col: letterToColIndex(m[1]),
    row: parseInt(m[2], 10) - 1,
  };
}
