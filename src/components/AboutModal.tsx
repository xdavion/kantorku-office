import React, { useEffect, useState } from 'react';
import {
  ArrowLeft,
  RefreshCw,
  Download,
  ShieldCheck,
  HardDrive,
  CheckCircle2,
  AlertCircle,
  Package,
  ChevronDown,
  ChevronUp,
} from 'lucide-react';
import {
  AppInfo,
  DEFAULT_UPDATE_MANIFEST_URL,
  UpdateCheckResult,
  UpdateSettings,
  checkForAppUpdate,
  downloadAndInstallAppUpdate,
  getAppInfo,
  getUpdateSettings,
  pickAndInstallLocalApk,
  saveUpdateSettings,
} from '../bridge/nativeBridge';
import { DeveloperFooter } from './DeveloperFooter';

interface AboutModalProps {
  dark: boolean;
  initialUpdateResult: UpdateCheckResult | null;
  onUpdateResultChange: (res: UpdateCheckResult | null) => void;
  onClose: () => void;
  onNotify: (text: string, tone?: 'info' | 'success' | 'error') => void;
}

export const BrandMark: React.FC<{ size?: number }> = ({ size = 40 }) => (
  <svg
    width={size}
    height={size}
    viewBox="0 0 48 48"
    fill="none"
    aria-hidden="true"
    className="shrink-0"
  >
    <rect width="48" height="48" rx="12" fill="#0F172A" />
    <rect x="9" y="10" width="17" height="24" rx="3" fill="#1D4ED8" />
    <rect x="16" y="13" width="17" height="24" rx="3" fill="#047857" />
    <rect x="23" y="16" width="16" height="22" rx="3" fill="#C2410C" />
    <rect x="26.5" y="21.5" width="9" height="2" rx="1" fill="#FFFFFF" />
    <rect x="26.5" y="26" width="9" height="2" rx="1" fill="#FFFFFF" />
    <rect x="26.5" y="30.5" width="6" height="2" rx="1" fill="#FFFFFF" />
  </svg>
);

export const AboutModal: React.FC<AboutModalProps> = ({
  dark,
  initialUpdateResult,
  onUpdateResultChange,
  onClose,
  onNotify,
}) => {
  const [appInfo] = useState<AppInfo>(() => getAppInfo());
  const [settings, setSettings] = useState<UpdateSettings>(() => getUpdateSettings());
  const [urlDraft, setUrlDraft] = useState(settings.manifestUrl);
  const [checking, setChecking] = useState(false);
  const [downloading, setDownloading] = useState(false);
  const [downloadPct, setDownloadPct] = useState(0);
  const [updateResult, setUpdateResult] = useState<UpdateCheckResult | null>(initialUpdateResult);
  const [showServerConfig, setShowServerConfig] = useState(false);

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [onClose]);

  const handleSaveUrl = () => {
    const nextUrl = urlDraft.trim() || DEFAULT_UPDATE_MANIFEST_URL;
    setUrlDraft(nextUrl);
    const next: UpdateSettings = { ...settings, manifestUrl: nextUrl };
    setSettings(next);
    saveUpdateSettings(next);
    onNotify('URL server pembaruan disimpan', 'success');
  };

  const handleResetDefaultUrl = () => {
    setUrlDraft(DEFAULT_UPDATE_MANIFEST_URL);
    const next: UpdateSettings = { ...settings, manifestUrl: DEFAULT_UPDATE_MANIFEST_URL };
    setSettings(next);
    saveUpdateSettings(next);
    onNotify('URL dikembalikan ke GitHub Releases default', 'info');
  };

  const handleToggleAutoCheck = () => {
    const next: UpdateSettings = { ...settings, autoCheck: !settings.autoCheck };
    setSettings(next);
    saveUpdateSettings(next);
  };

  const handleCheckUpdate = async () => {
    const targetUrl = urlDraft.trim();
    if (!targetUrl) {
      setShowServerConfig(true);
      onNotify('Isi URL update.json atau GitHub Releases API terlebih dahulu', 'info');
      return;
    }
    if (targetUrl !== settings.manifestUrl) {
      const next: UpdateSettings = { ...settings, manifestUrl: targetUrl };
      setSettings(next);
      saveUpdateSettings(next);
    }

    setChecking(true);
    try {
      const res = await checkForAppUpdate(targetUrl);
      setUpdateResult(res);
      onUpdateResultChange(res);
      if (!res.ok) {
        onNotify(res.error || 'Gagal memeriksa pembaruan', 'error');
      } else if (res.hasUpdate) {
        onNotify(`Pembaruan tersedia: v${res.remoteVersionName}`, 'success');
      } else {
        onNotify('Aplikasi sudah menggunakan versi terbaru', 'success');
      }
    } finally {
      setChecking(false);
    }
  };

  const handleDownloadAndInstall = async () => {
    if (!updateResult?.apkUrl) {
      onNotify('Tautan file APK tidak ditemukan di manifest update', 'error');
      return;
    }
    setDownloading(true);
    setDownloadPct(0);
    try {
      const res = await downloadAndInstallAppUpdate(updateResult.apkUrl, (pct) => {
        setDownloadPct(pct);
      });
      if (res.ok) {
        onNotify(res.message || 'Membuka installer Android', 'success');
      } else if (res.needsPermission) {
        onNotify(res.message || 'Aktifkan izin instal aplikasi tidak dikenal', 'info');
      } else {
        onNotify(res.error || 'Gagal mengunduh pembaruan', 'error');
      }
    } finally {
      setDownloading(false);
    }
  };

  const handleLocalApkInstall = async () => {
    const res = await pickAndInstallLocalApk();
    if (res.cancelled) return;
    if (res.ok) {
      onNotify(res.message || 'Membuka installer APK', 'success');
    } else if (res.needsPermission) {
      onNotify(res.message || 'Aktifkan izin instal aplikasi tidak dikenal', 'info');
    } else {
      onNotify(res.error || 'Gagal memasang APK lokal', 'error');
    }
  };

  const pageBg = dark ? 'bg-slate-950 text-slate-100' : 'bg-slate-50 text-slate-900';
  const cardBg = dark ? 'bg-slate-900 border-slate-800' : 'bg-white border-slate-200';
  const mutedText = dark ? 'text-slate-300' : 'text-slate-600';
  const inputBg = dark
    ? 'bg-slate-950 border-slate-700 text-slate-100 placeholder-slate-400'
    : 'bg-slate-50 border-slate-300 text-slate-900 placeholder-slate-500';

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-label="Tentang KantorKu Office"
      className={`fixed inset-0 z-50 flex flex-col ${pageBg}`}
    >
      {/* Header */}
      <header className="bg-slate-900 text-white px-3 py-2.5 flex items-center gap-2 shrink-0 border-b border-slate-800">
        <button
          type="button"
          onClick={onClose}
          aria-label="Tutup halaman Tentang"
          className="w-11 h-11 rounded-xl flex items-center justify-center active:bg-white/15 shrink-0"
        >
          <ArrowLeft className="w-5 h-5" aria-hidden="true" />
        </button>
        <div>
          <h1 className="text-base font-bold leading-tight">Tentang Aplikasi</h1>
          <p className="text-xs text-slate-300">Informasi versi, privasi, dan pembaruan</p>
        </div>
      </header>

      {/* Body */}
      <main className="flex-1 overflow-y-auto px-4 py-5 space-y-4">
        {/* App Identity Card */}
        <section className={`rounded-2xl border p-4 ${cardBg}`}>
          <div className="flex items-center gap-3.5">
            <BrandMark size={52} />
            <div className="min-w-0 flex-1">
              <h2 className="text-lg font-bold tracking-tight">KantorKu Office</h2>
              <p className={`text-sm ${mutedText}`}>
                Versi {appInfo.versionName} (Build {appInfo.versionCode})
              </p>
              <p className={`text-xs mt-0.5 ${mutedText}`}>
                ID Paket: {appInfo.packageName}
                {appInfo.androidSdk > 0 ? ` | Android API ${appInfo.androidSdk}` : ''}
              </p>
            </div>
          </div>

          <p className={`text-sm mt-3.5 leading-relaxed ${mutedText}`}>
            Pembaca dan editor dokumen Word (.docx), Excel (.xlsx, .csv), dan PowerPoint (.pptx)
            yang berjalan penuh secara offline di perangkat Android.
          </p>

          <div className="mt-3.5 grid grid-cols-3 gap-2 text-center">
            <div className={`rounded-xl px-2 py-2 border ${dark ? 'bg-blue-950/50 border-blue-800 text-blue-200' : 'bg-blue-50 border-blue-200 text-blue-800'}`}>
              <p className="text-xs font-bold">Word</p>
              <p className="text-[11px] mt-0.5">.docx .doc .txt</p>
            </div>
            <div className={`rounded-xl px-2 py-2 border ${dark ? 'bg-emerald-950/50 border-emerald-800 text-emerald-200' : 'bg-emerald-50 border-emerald-200 text-emerald-800'}`}>
              <p className="text-xs font-bold">Excel</p>
              <p className="text-[11px] mt-0.5">.xlsx .xls .csv</p>
            </div>
            <div className={`rounded-xl px-2 py-2 border ${dark ? 'bg-orange-950/50 border-orange-800 text-orange-200' : 'bg-orange-50 border-orange-200 text-orange-800'}`}>
              <p className="text-xs font-bold">PowerPoint</p>
              <p className="text-[11px] mt-0.5">.pptx + Slide</p>
            </div>
          </div>
        </section>

        {/* Auto-Update Section */}
        <section className={`rounded-2xl border p-4 space-y-3.5 ${cardBg}`}>
          <div className="flex items-center justify-between gap-2">
            <div>
              <h2 className="text-sm font-bold">Pembaruan Aplikasi (Auto-Update)</h2>
              <p className={`text-xs mt-0.5 ${mutedText}`}>
                Periksa versi terbaru lewat server JSON atau GitHub Releases.
              </p>
            </div>
          </div>

          {/* Update Check Status Banner */}
          {updateResult && (
            <div
              className={`rounded-xl p-3 border text-xs space-y-2 ${
                !updateResult.ok
                  ? dark
                    ? 'bg-red-950/60 border-red-800 text-red-200'
                    : 'bg-red-50 border-red-200 text-red-800'
                  : updateResult.hasUpdate
                    ? dark
                      ? 'bg-blue-950/60 border-blue-800 text-blue-100'
                      : 'bg-blue-50 border-blue-200 text-blue-900'
                    : dark
                      ? 'bg-emerald-950/60 border-emerald-800 text-emerald-200'
                      : 'bg-emerald-50 border-emerald-200 text-emerald-900'
              }`}
            >
              <div className="flex items-start gap-2">
                {!updateResult.ok ? (
                  <AlertCircle className="w-4 h-4 shrink-0 mt-0.5" aria-hidden="true" />
                ) : (
                  <CheckCircle2 className="w-4 h-4 shrink-0 mt-0.5" aria-hidden="true" />
                )}
                <div className="min-w-0 flex-1">
                  {!updateResult.ok ? (
                    <p className="font-semibold">{updateResult.error}</p>
                  ) : updateResult.hasUpdate ? (
                    <>
                      <p className="font-bold">
                        Versi baru tersedia: v{updateResult.remoteVersionName}
                        {updateResult.remoteVersionCode ? ` (Build ${updateResult.remoteVersionCode})` : ''}
                      </p>
                      {updateResult.changelog && (
                        <p className="mt-1 whitespace-pre-line opacity-90">{updateResult.changelog}</p>
                      )}
                    </>
                  ) : (
                    <p className="font-semibold">
                      Sudah menggunakan versi terbaru (v{appInfo.versionName}).
                    </p>
                  )}
                </div>
              </div>

              {updateResult.ok && updateResult.hasUpdate && updateResult.apkUrl && (
                <div className="pt-1 space-y-2">
                  {downloading && (
                    <div className="space-y-1">
                      <div className="flex justify-between text-[11px] font-semibold">
                        <span>Mengunduh APK pembaruan...</span>
                        <span>{downloadPct}%</span>
                      </div>
                      <div className={`w-full h-2 rounded-full overflow-hidden ${dark ? 'bg-slate-800' : 'bg-slate-200'}`}>
                        <div
                          className="h-full bg-blue-700 transition-all"
                          style={{ width: `${downloadPct}%` }}
                        />
                      </div>
                    </div>
                  )}
                  <button
                    type="button"
                    disabled={downloading}
                    onClick={handleDownloadAndInstall}
                    className="w-full min-h-[44px] px-4 py-2.5 rounded-xl bg-blue-700 active:bg-blue-800 text-white text-xs font-bold flex items-center justify-center gap-2 disabled:opacity-50"
                  >
                    <Download className="w-4 h-4" aria-hidden="true" />
                    <span>{downloading ? `Mengunduh (${downloadPct}%)` : 'Unduh & Instal Sekarang'}</span>
                  </button>
                </div>
              )}
            </div>
          )}

          {/* Action Buttons */}
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
            <button
              type="button"
              disabled={checking || downloading}
              onClick={handleCheckUpdate}
              className={`min-h-[44px] px-4 py-2.5 rounded-xl text-xs font-bold flex items-center justify-center gap-2 active:opacity-90 disabled:opacity-50 ${
                dark ? 'bg-slate-100 text-slate-950' : 'bg-slate-900 text-white'
              }`}
            >
              <RefreshCw className={`w-4 h-4 ${checking ? 'animate-spin' : ''}`} aria-hidden="true" />
              <span>{checking ? 'Memeriksa...' : 'Periksa Pembaruan'}</span>
            </button>

            <button
              type="button"
              disabled={downloading}
              onClick={handleLocalApkInstall}
              className={`min-h-[44px] px-4 py-2.5 rounded-xl border text-xs font-bold flex items-center justify-center gap-2 ${
                dark
                  ? 'border-slate-700 bg-slate-800 text-slate-100 active:bg-slate-700'
                  : 'border-slate-300 bg-white text-slate-800 active:bg-slate-100'
              }`}
            >
              <Package className="w-4 h-4" aria-hidden="true" />
              <span>Instal APK Lokal</span>
            </button>
          </div>

          {/* Auto-check toggle */}
          <label
            htmlFor="auto-check-toggle"
            className={`flex items-center justify-between gap-3 pt-2 border-t ${dark ? 'border-slate-800' : 'border-slate-100'}`}
          >
            <span className="text-xs font-medium">Cek pembaruan otomatis saat aplikasi dibuka</span>
            <input
              id="auto-check-toggle"
              type="checkbox"
              checked={settings.autoCheck}
              onChange={handleToggleAutoCheck}
              className="w-5 h-5 accent-blue-700 rounded"
            />
          </label>

          {/* Expandable Update Server URL Configuration */}
          <div className={`pt-2 border-t ${dark ? 'border-slate-800' : 'border-slate-100'}`}>
            <button
              type="button"
              onClick={() => setShowServerConfig((v) => !v)}
              aria-expanded={showServerConfig}
              className="w-full min-h-[44px] flex items-center justify-between text-xs font-semibold"
            >
              <span>Pengaturan URL Server Update</span>
              {showServerConfig ? (
                <ChevronUp className="w-4 h-4" aria-hidden="true" />
              ) : (
                <ChevronDown className="w-4 h-4" aria-hidden="true" />
              )}
            </button>

            {showServerConfig && (
              <div className="mt-2 space-y-2.5">
                <div>
                  <label htmlFor="update-url-input" className={`block text-xs font-medium mb-1 ${mutedText}`}>
                    URL Manifest (update.json) atau GitHub Releases API
                  </label>
                  <input
                    id="update-url-input"
                    type="url"
                    value={urlDraft}
                    onChange={(e) => setUrlDraft(e.target.value)}
                    placeholder="https://raw.githubusercontent.com/user/repo/main/update.json"
                    className={`w-full min-h-[44px] px-3 py-2 rounded-xl border text-xs ${inputBg}`}
                  />
                </div>
                <div className="flex flex-wrap gap-2">
                  <button
                    type="button"
                    onClick={handleSaveUrl}
                    className="min-h-[44px] px-4 py-2 rounded-xl bg-blue-700 text-white text-xs font-bold active:bg-blue-800"
                  >
                    Simpan URL Update
                  </button>
                  <button
                    type="button"
                    onClick={handleResetDefaultUrl}
                    className={`min-h-[44px] px-4 py-2 rounded-xl border text-xs font-bold ${
                      dark
                        ? 'border-slate-700 bg-slate-800 text-slate-200 active:bg-slate-700'
                        : 'border-slate-300 bg-white text-slate-700 active:bg-slate-100'
                    }`}
                  >
                    Reset Default GitHub
                  </button>
                </div>
                <div className={`rounded-xl p-3 text-[11px] font-mono overflow-x-auto ${dark ? 'bg-slate-950 text-slate-300 border border-slate-800' : 'bg-slate-100 text-slate-700'}`}>
                  {`{\n  "versionCode": 5,\n  "versionName": "1.2.0",\n  "apkUrl": "https://.../KantorKu-Office.apk",\n  "changelog": "Catatan pembaruan"\n}`}
                </div>
              </div>
            )}
          </div>
        </section>

        {/* Privacy & Safe Delete Explanation */}
        <section className={`rounded-2xl border p-4 space-y-3 ${cardBg}`}>
          <div className="flex items-start gap-3">
            <HardDrive className={`w-5 h-5 shrink-0 mt-0.5 ${dark ? 'text-blue-400' : 'text-blue-700'}`} aria-hidden="true" />
            <div>
              <h3 className="text-sm font-bold">Keamanan File Asli Anda</h3>
              <p className={`text-xs mt-1 leading-relaxed ${mutedText}`}>
                Saat Anda membuka dokumen dari penyimpanan HP atau WhatsApp, aplikasi menyimpan
                salinan kerja lokal. Memilih tombol Hapus di beranda hanya menghapus salinan di
                dalam KantorKu Office; file asli di HP Anda tidak ikut terhapus.
              </p>
            </div>
          </div>

          <div className={`flex items-start gap-3 pt-3 border-t ${dark ? 'border-slate-800' : 'border-slate-100'}`}>
            <ShieldCheck className={`w-5 h-5 shrink-0 mt-0.5 ${dark ? 'text-emerald-400' : 'text-emerald-700'}`} aria-hidden="true" />
            <div>
              <h3 className="text-sm font-bold">100% Proses Dokumen Offline</h3>
              <p className={`text-xs mt-1 leading-relaxed ${mutedText}`}>
                Seluruh dokumen Word, Excel, dan PowerPoint dibaca dan diedit langsung di perangkat
                Anda tanpa dikirim ke server pihak ketiga. Koneksi internet hanya digunakan saat Anda
                memeriksa atau mengunduh pembaruan aplikasi.
              </p>
            </div>
          </div>
        </section>

        <DeveloperFooter dark={dark} versionName={appInfo.versionName} />
      </main>
    </div>
  );
};
