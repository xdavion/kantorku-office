import { DocKind, NativePickedFile, StoredDocMeta } from '../types/office';
import { base64ToUint8Array, blobToBase64 } from '../utils/fileHelpers';

export interface AppInfo {
  versionName: string;
  versionCode: number;
  packageName: string;
  androidSdk: number;
}

export interface UpdateCheckResult {
  ok: boolean;
  hasUpdate?: boolean;
  currentVersionName?: string;
  currentVersionCode?: number;
  remoteVersionName?: string;
  remoteVersionCode?: number;
  apkUrl?: string;
  changelog?: string;
  error?: string;
}

export interface UpdateInstallResult {
  ok: boolean;
  needsPermission?: boolean;
  cancelled?: boolean;
  message?: string;
  error?: string;
}

export interface UpdateSettings {
  manifestUrl: string;
  autoCheck: boolean;
}

interface AndroidOfficeInterface {
  listLocalDocs(): string;
  readLocalDoc(id: string): string;
  saveLocalDoc(id: string, name: string, kind: string, extension: string, base64: string): string;
  deleteLocalDoc(id: string): boolean;
  renameLocalDoc(id: string, newName: string): boolean;
  openFilePicker(requestId: string): void;
  saveFileAs(requestId: string, suggestedName: string, mimeType: string, base64: string): void;
  overwriteUri(uri: string, base64: string): boolean;
  shareFile(filename: string, mimeType: string, base64: string): boolean;
  printCurrentPage(jobName: string): void;
  consumePendingIntentFile(): string;
  getAppInfo(): string;
  checkUpdate(requestId: string, manifestUrl: string): void;
  downloadAndInstallUpdate(requestId: string, apkUrl: string): void;
  pickAndInstallLocalApk(requestId: string): void;
  setSystemBarColors(statusHex: string, navHex: string, lightNavIcons: boolean): void;
  openExternalUrl?(url: string): void;
  exitApp(): void;
}

declare global {
  interface Window {
    AndroidOffice?: AndroidOfficeInterface;
    __onAndroidCallback?: (requestId: string, payloadJson: string) => void;
    __onAndroidIntentFile?: (payloadJson: string) => void;
    __onAndroidBackPress?: () => boolean;
    __onAndroidUpdateProgress?: (percent: number) => void;
  }
}

const pendingCallbacks = new Map<string, (payload: unknown) => void>();
const intentListeners = new Set<(file: NativePickedFile) => void>();
let backPressHandler: (() => boolean) | null = null;
let updateProgressListener: ((percent: number) => void) | null = null;

if (typeof window !== 'undefined') {
  window.__onAndroidCallback = (requestId: string, payloadJson: string) => {
    const resolver = pendingCallbacks.get(requestId);
    if (!resolver) return;
    pendingCallbacks.delete(requestId);
    try {
      resolver(payloadJson ? JSON.parse(payloadJson) : null);
    } catch {
      resolver(null);
    }
  };

  window.__onAndroidIntentFile = (payloadJson: string) => {
    try {
      const file = JSON.parse(payloadJson) as NativePickedFile;
      if (file && file.base64) {
        intentListeners.forEach((cb) => cb(file));
      }
    } catch {
      // ignore malformed payload
    }
  };

  window.__onAndroidBackPress = () => {
    if (backPressHandler) {
      return backPressHandler();
    }
    return false;
  };

  window.__onAndroidUpdateProgress = (percent: number) => {
    if (updateProgressListener) {
      updateProgressListener(percent);
    }
  };
}

const WEB_META_KEY = 'kantorku_office_meta_v1';
const WEB_DATA_PREFIX = 'kantorku_office_data_v1_';
const UPDATE_SETTINGS_KEY = 'kantorku_update_settings_v1';
const THEME_KEY = 'kantorku_theme_v1';

export const DEFAULT_UPDATE_MANIFEST_URL =
  'https://api.github.com/repos/xdavion/kantorku-office/releases/latest';

function readWebMetas(): StoredDocMeta[] {
  try {
    const raw = localStorage.getItem(WEB_META_KEY);
    return raw ? (JSON.parse(raw) as StoredDocMeta[]) : [];
  } catch {
    return [];
  }
}

function writeWebMetas(metas: StoredDocMeta[]): void {
  localStorage.setItem(WEB_META_KEY, JSON.stringify(metas));
}

export function isNativeAndroid(): boolean {
  return typeof window !== 'undefined' && Boolean(window.AndroidOffice);
}

export function getAppInfo(): AppInfo {
  if (isNativeAndroid()) {
    try {
      const raw = window.AndroidOffice!.getAppInfo();
      return JSON.parse(raw) as AppInfo;
    } catch {
      // fallback below
    }
  }
  return {
    versionName: '1.4.2',
    versionCode: 11,
    packageName: 'com.kantorku.office',
    androidSdk: 0,
  };
}

export function getUpdateSettings(): UpdateSettings {
  try {
    const raw = localStorage.getItem(UPDATE_SETTINGS_KEY);
    if (raw) {
      const parsed = JSON.parse(raw) as Partial<UpdateSettings>;
      const savedUrl = typeof parsed.manifestUrl === 'string' ? parsed.manifestUrl.trim() : '';
      const migratedUrl = savedUrl
        .replace('mahzumirizal-lab/kantorku-office', 'xdavion/kantorku-office')
        .replace('deathhc/kantorku-office', 'xdavion/kantorku-office');
      return {
        manifestUrl: migratedUrl || DEFAULT_UPDATE_MANIFEST_URL,
        autoCheck: parsed.autoCheck !== false,
      };
    }
  } catch {
    // ignore
  }
  return { manifestUrl: DEFAULT_UPDATE_MANIFEST_URL, autoCheck: true };
}

export function saveUpdateSettings(settings: UpdateSettings): void {
  try {
    localStorage.setItem(UPDATE_SETTINGS_KEY, JSON.stringify(settings));
  } catch {
    // ignore
  }
}

export function getThemePreference(): 'light' | 'dark' {
  try {
    return localStorage.getItem(THEME_KEY) === 'dark' ? 'dark' : 'light';
  } catch {
    return 'light';
  }
}

export function saveThemePreference(theme: 'light' | 'dark'): void {
  try {
    localStorage.setItem(THEME_KEY, theme);
  } catch {
    // ignore
  }
}

export async function checkForAppUpdate(manifestUrl: string): Promise<UpdateCheckResult> {
  const clean = manifestUrl.trim();
  if (!clean) {
    return { ok: false, error: 'URL server pembaruan belum diisi.' };
  }

  if (isNativeAndroid()) {
    const reqId = `upd_chk_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`;
    return new Promise((resolve) => {
      pendingCallbacks.set(reqId, (payload) => {
        const res = payload as UpdateCheckResult | null;
        resolve(res || { ok: false, error: 'Tidak ada respons dari modul pembaruan.' });
      });
      window.AndroidOffice!.checkUpdate(reqId, clean);
    });
  }

  try {
    const resp = await fetch(clean, { headers: { Accept: 'application/json' } });
    if (!resp.ok) return { ok: false, error: `Server mengembalikan HTTP ${resp.status}` };
    const data = (await resp.json()) as Record<string, unknown>;
    const info = getAppInfo();
    const remoteCode = Number(data.versionCode || 0);
    const remoteName = String(data.versionName || data.tag_name || info.versionName).replace(/^v/i, '');
    return {
      ok: true,
      hasUpdate: remoteCode > info.versionCode,
      currentVersionName: info.versionName,
      currentVersionCode: info.versionCode,
      remoteVersionName: remoteName,
      remoteVersionCode: remoteCode,
      apkUrl: String(data.apkUrl || ''),
      changelog: String(data.changelog || data.body || ''),
    };
  } catch (err) {
    return { ok: false, error: err instanceof Error ? err.message : 'Gagal memeriksa pembaruan.' };
  }
}

export async function downloadAndInstallAppUpdate(
  apkUrl: string,
  onProgress: (percent: number) => void
): Promise<UpdateInstallResult> {
  if (!isNativeAndroid()) {
    window.open(apkUrl, '_blank', 'noopener,noreferrer');
    return { ok: true, message: 'Tautan unduhan dibuka di browser.' };
  }

  const reqId = `upd_dl_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`;
  updateProgressListener = onProgress;
  return new Promise((resolve) => {
    pendingCallbacks.set(reqId, (payload) => {
      updateProgressListener = null;
      const res = payload as UpdateInstallResult | null;
      resolve(res || { ok: false, error: 'Gagal mengunduh pembaruan.' });
    });
    window.AndroidOffice!.downloadAndInstallUpdate(reqId, apkUrl);
  });
}

export async function pickAndInstallLocalApk(): Promise<UpdateInstallResult> {
  if (!isNativeAndroid()) {
    return { ok: false, error: 'Instalasi APK lokal hanya tersedia di aplikasi Android.' };
  }

  const reqId = `apk_local_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`;
  return new Promise((resolve) => {
    pendingCallbacks.set(reqId, (payload) => {
      const res = payload as UpdateInstallResult | null;
      resolve(res || { ok: false, error: 'Gagal memilih file APK.' });
    });
    window.AndroidOffice!.pickAndInstallLocalApk(reqId);
  });
}

export function onNativeFileOpened(cb: (file: NativePickedFile) => void): () => void {
  intentListeners.add(cb);
  return () => intentListeners.delete(cb);
}

export function setAndroidBackHandler(handler: (() => boolean) | null): void {
  backPressHandler = handler;
}

export async function consumePendingIntentFile(): Promise<NativePickedFile | null> {
  if (!isNativeAndroid()) return null;
  try {
    const raw = window.AndroidOffice!.consumePendingIntentFile();
    if (!raw) return null;
    const parsed = JSON.parse(raw) as NativePickedFile;
    return parsed?.base64 ? parsed : null;
  } catch {
    return null;
  }
}

export async function listLocalDocs(): Promise<StoredDocMeta[]> {
  if (isNativeAndroid()) {
    try {
      const raw = window.AndroidOffice!.listLocalDocs();
      const parsed = JSON.parse(raw) as StoredDocMeta[];
      return Array.isArray(parsed) ? parsed.sort((a, b) => b.updatedAt - a.updatedAt) : [];
    } catch {
      return [];
    }
  }
  return readWebMetas().sort((a, b) => b.updatedAt - a.updatedAt);
}

export async function readLocalDoc(id: string): Promise<{ meta: StoredDocMeta; base64: string } | null> {
  if (isNativeAndroid()) {
    try {
      const raw = window.AndroidOffice!.readLocalDoc(id);
      if (!raw) return null;
      return JSON.parse(raw) as { meta: StoredDocMeta; base64: string };
    } catch {
      return null;
    }
  }
  const metas = readWebMetas();
  const meta = metas.find((m) => m.id === id);
  const base64 = localStorage.getItem(`${WEB_DATA_PREFIX}${id}`);
  if (!meta || !base64) return null;
  return { meta, base64 };
}

export async function saveLocalDoc(
  id: string,
  name: string,
  kind: DocKind,
  extension: string,
  base64: string
): Promise<StoredDocMeta> {
  if (isNativeAndroid()) {
    const raw = window.AndroidOffice!.saveLocalDoc(id, name, kind, extension, base64);
    return JSON.parse(raw) as StoredDocMeta;
  }
  const approxSize = Math.floor((base64.length * 3) / 4);
  const meta: StoredDocMeta = {
    id,
    name,
    kind,
    extension,
    updatedAt: Date.now(),
    size: approxSize,
  };
  try {
    localStorage.setItem(`${WEB_DATA_PREFIX}${id}`, base64);
    const metas = readWebMetas().filter((m) => m.id !== id);
    metas.unshift(meta);
    writeWebMetas(metas);
  } catch {
    // storage quota fallback
  }
  return meta;
}

export async function deleteLocalDoc(id: string): Promise<void> {
  if (isNativeAndroid()) {
    window.AndroidOffice!.deleteLocalDoc(id);
    return;
  }
  localStorage.removeItem(`${WEB_DATA_PREFIX}${id}`);
  writeWebMetas(readWebMetas().filter((m) => m.id !== id));
}

export async function renameLocalDoc(id: string, newName: string): Promise<void> {
  if (isNativeAndroid()) {
    window.AndroidOffice!.renameLocalDoc(id, newName);
    return;
  }
  const metas = readWebMetas().map((m) =>
    m.id === id ? { ...m, name: newName, updatedAt: Date.now() } : m
  );
  writeWebMetas(metas);
}

export async function openSystemFilePicker(): Promise<NativePickedFile | null> {
  if (isNativeAndroid()) {
    const reqId = `pick_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`;
    return new Promise((resolve) => {
      pendingCallbacks.set(reqId, (payload) => {
        const file = payload as NativePickedFile | null;
        resolve(file && file.base64 ? file : null);
      });
      window.AndroidOffice!.openFilePicker(reqId);
    });
  }

  return new Promise((resolve) => {
    const input = document.createElement('input');
    input.type = 'file';
    input.accept = '.docx,.doc,.txt,.html,.xlsx,.xls,.csv,.pptx,.ppt';
    input.onchange = async () => {
      const file = input.files?.[0];
      if (!file) {
        resolve(null);
        return;
      }
      const base64 = await blobToBase64(file);
      resolve({
        name: file.name,
        mimeType: file.type,
        uri: '',
        base64,
      });
    };
    input.oncancel = () => resolve(null);
    input.click();
  });
}

export async function saveToDeviceStorage(
  suggestedName: string,
  mimeType: string,
  base64: string,
  existingUri?: string
): Promise<{ uri: string; name: string } | null> {
  if (isNativeAndroid()) {
    if (existingUri) {
      const ok = window.AndroidOffice!.overwriteUri(existingUri, base64);
      if (ok) {
        return { uri: existingUri, name: suggestedName };
      }
    }
    const reqId = `save_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`;
    return new Promise((resolve) => {
      pendingCallbacks.set(reqId, (payload) => {
        const res = payload as { uri?: string; name?: string } | null;
        if (res?.uri) {
          resolve({ uri: res.uri, name: res.name || suggestedName });
        } else {
          resolve(null);
        }
      });
      window.AndroidOffice!.saveFileAs(reqId, suggestedName, mimeType, base64);
    });
  }

  const bytes = base64ToUint8Array(base64);
  const blob = new Blob([bytes as BlobPart], { type: mimeType });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = suggestedName;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
  return { uri: '', name: suggestedName };
}

export async function shareFile(filename: string, mimeType: string, base64: string): Promise<boolean> {
  if (isNativeAndroid()) {
    return window.AndroidOffice!.shareFile(filename, mimeType, base64);
  }
  const bytes = base64ToUint8Array(base64);
  const file = new File([bytes as BlobPart], filename, { type: mimeType });
  if (navigator.share && navigator.canShare?.({ files: [file] })) {
    await navigator.share({ files: [file], title: filename });
    return true;
  }
  await saveToDeviceStorage(filename, mimeType, base64);
  return true;
}

export function printDocument(jobName: string): void {
  if (isNativeAndroid()) {
    window.AndroidOffice!.printCurrentPage(jobName);
  } else {
    window.print();
  }
}

export function setSystemBarColors(
  statusHex: string,
  navHex = '#F8FAFC',
  lightNavIcons = true
): void {
  if (isNativeAndroid()) {
    window.AndroidOffice!.setSystemBarColors(statusHex, navHex, lightNavIcons);
  }
}

export function openExternalUrl(url: string): void {
  if (isNativeAndroid() && typeof window.AndroidOffice?.openExternalUrl === 'function') {
    window.AndroidOffice.openExternalUrl(url);
    return;
  }
  window.open(url, '_blank', 'noopener,noreferrer');
}

export function exitApp(): void {
  if (isNativeAndroid()) {
    window.AndroidOffice!.exitApp();
  }
}
