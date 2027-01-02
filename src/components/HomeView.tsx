import React, { useMemo, useState } from 'react';
import {
  FileText,
  Table2,
  Presentation,
  FolderOpen,
  Search,
  MoreVertical,
  Trash2,
  Pencil,
  Share2,
  X,
  Info,
  Sun,
  Moon,
  Download,
  ArrowUpDown,
} from 'lucide-react';
import { DocKind, StoredDocMeta } from '../types/office';
import { UpdateCheckResult } from '../bridge/nativeBridge';
import { formatBytes, formatRelativeTime } from '../utils/fileHelpers';
import { BrandMark } from './AboutModal';
import { DeveloperFooter } from './DeveloperFooter';

interface HomeViewProps {
  docs: StoredDocMeta[];
  loading: boolean;
  dark: boolean;
  availableUpdate: UpdateCheckResult | null;
  onToggleTheme: () => void;
  onOpenAbout: () => void;
  onCreateDoc: (kind: DocKind, useSample?: boolean) => void;
  onOpenLocalDoc: (id: string) => void;
  onOpenFromDevice: () => void;
  onDeleteDoc: (id: string) => void;
  onRenameDoc: (id: string, newName: string) => void;
  onShareLocalDoc: (id: string) => void;
}

const KIND_META: Record<
  DocKind,
  {
    label: string;
    extLabel: string;
    solidBg: string;
    softLight: string;
    softDark: string;
    textLight: string;
    textDark: string;
    icon: React.ComponentType<{ className?: string }>;
  }
> = {
  word: {
    label: 'Word',
    extLabel: '.docx',
    solidBg: 'bg-blue-700',
    softLight: 'bg-blue-50 border-blue-200',
    softDark: 'bg-blue-950/60 border-blue-800',
    textLight: 'text-blue-800',
    textDark: 'text-blue-200',
    icon: FileText,
  },
  excel: {
    label: 'Excel',
    extLabel: '.xlsx',
    solidBg: 'bg-emerald-700',
    softLight: 'bg-emerald-50 border-emerald-200',
    softDark: 'bg-emerald-950/60 border-emerald-800',
    textLight: 'text-emerald-800',
    textDark: 'text-emerald-200',
    icon: Table2,
  },
  ppt: {
    label: 'PowerPoint',
    extLabel: '.pptx',
    solidBg: 'bg-orange-700',
    softLight: 'bg-orange-50 border-orange-200',
    softDark: 'bg-orange-950/60 border-orange-800',
    textLight: 'text-orange-800',
    textDark: 'text-orange-200',
    icon: Presentation,
  },
};

export const HomeView: React.FC<HomeViewProps> = ({
  docs,
  loading,
  dark,
  availableUpdate,
  onToggleTheme,
  onOpenAbout,
  onCreateDoc,
  onOpenLocalDoc,
  onOpenFromDevice,
  onDeleteDoc,
  onRenameDoc,
  onShareLocalDoc,
}) => {
  const [filter, setFilter] = useState<'all' | DocKind>('all');
  const [sortBy, setSortBy] = useState<'newest' | 'nameAsc' | 'nameDesc' | 'size'>('newest');
  const [query, setQuery] = useState('');
  const [menuDoc, setMenuDoc] = useState<StoredDocMeta | null>(null);
  const [renameTarget, setRenameTarget] = useState<StoredDocMeta | null>(null);
  const [renameInput, setRenameInput] = useState('');
  const [deleteTarget, setDeleteTarget] = useState<StoredDocMeta | null>(null);

  const filteredDocs = useMemo(() => {
    const q = query.trim().toLowerCase();
    const list = docs.filter((d) => {
      if (filter !== 'all' && d.kind !== filter) return false;
      if (q && !d.name.toLowerCase().includes(q)) return false;
      return true;
    });
    return [...list].sort((a, b) => {
      if (sortBy === 'nameAsc') return a.name.localeCompare(b.name, 'id', { numeric: true });
      if (sortBy === 'nameDesc') return b.name.localeCompare(a.name, 'id', { numeric: true });
      if (sortBy === 'size') return b.size - a.size;
      return b.updatedAt - a.updatedAt;
    });
  }, [docs, filter, query, sortBy]);

  const cycleSort = () => {
    setSortBy((prev) =>
      prev === 'newest' ? 'nameAsc' : prev === 'nameAsc' ? 'nameDesc' : prev === 'nameDesc' ? 'size' : 'newest'
    );
  };

  const sortLabel =
    sortBy === 'newest' ? 'Terbaru' : sortBy === 'nameAsc' ? 'Nama A-Z' : sortBy === 'nameDesc' ? 'Nama Z-A' : 'Ukuran';

  const startRename = (doc: StoredDocMeta) => {
    setMenuDoc(null);
    setRenameTarget(doc);
    setRenameInput(doc.name);
  };

  const commitRename = () => {
    if (renameTarget && renameInput.trim()) {
      onRenameDoc(renameTarget.id, renameInput.trim());
    }
    setRenameTarget(null);
  };

  const confirmDelete = () => {
    if (deleteTarget) {
      onDeleteDoc(deleteTarget.id);
    }
    setDeleteTarget(null);
  };

  const surfacePage = dark ? 'bg-slate-950 text-slate-100' : 'bg-slate-50 text-slate-900';
  const surfaceCard = dark ? 'bg-slate-900 border-slate-800' : 'bg-white border-slate-200';
  const muted = dark ? 'text-slate-300' : 'text-slate-600';
  const hasRealUpdate = Boolean(availableUpdate?.ok && availableUpdate.hasUpdate);

  return (
    <div className={`flex flex-col h-full ${surfacePage}`}>
      {/* Header */}
      <header className="bg-slate-900 text-white px-4 pt-3.5 pb-4 shrink-0 border-b border-slate-800">
        <div className="flex items-center justify-between gap-2">
          <div className="flex items-center gap-3 min-w-0">
            <BrandMark size={40} />
            <div className="min-w-0">
              <h1 className="text-base font-bold tracking-tight truncate">KantorKu Office</h1>
              <p className="text-xs text-slate-300 truncate">Dokumen Word, Excel, dan Slide</p>
            </div>
          </div>

          <div className="flex items-center gap-1.5 shrink-0">
            <button
              type="button"
              onClick={onToggleTheme}
              aria-label={dark ? 'Beralih ke tema terang' : 'Beralih ke tema gelap'}
              className="w-11 h-11 rounded-xl bg-slate-800 active:bg-slate-700 text-slate-100 flex items-center justify-center"
            >
              {dark ? (
                <Sun className="w-5 h-5" aria-hidden="true" />
              ) : (
                <Moon className="w-5 h-5" aria-hidden="true" />
              )}
            </button>

            <button
              type="button"
              onClick={onOpenAbout}
              aria-label="Tentang aplikasi dan pembaruan"
              className="relative w-11 h-11 rounded-xl bg-slate-800 active:bg-slate-700 text-slate-100 flex items-center justify-center"
            >
              <Info className="w-5 h-5" aria-hidden="true" />
              {hasRealUpdate && (
                <span
                  aria-label="Pembaruan tersedia"
                  className="absolute top-2 right-2 w-2.5 h-2.5 rounded-full bg-orange-500 ring-2 ring-slate-800"
                />
              )}
            </button>
          </div>
        </div>

        {/* Search + Open File Row */}
        <div className="mt-3.5 flex items-center gap-2">
          <div className="relative flex-1 min-w-0">
            <label htmlFor="doc-search" className="sr-only">
              Cari dokumen
            </label>
            <Search
              className="w-4 h-4 text-slate-300 absolute left-3.5 top-1/2 -translate-y-1/2"
              aria-hidden="true"
            />
            <input
              id="doc-search"
              type="search"
              value={query}
              onChange={(e) => setQuery(e.target.value)}
              placeholder="Cari dokumen..."
              className="w-full h-11 bg-slate-800 text-white placeholder-slate-400 text-sm rounded-xl pl-10 pr-10 border border-slate-700"
            />
            {query && (
              <button
                type="button"
                aria-label="Hapus pencarian"
                onClick={() => setQuery('')}
                className="absolute right-1 top-1/2 -translate-y-1/2 w-9 h-9 flex items-center justify-center text-slate-300"
              >
                <X className="w-4 h-4" aria-hidden="true" />
              </button>
            )}
          </div>

          <button
            type="button"
            onClick={onOpenFromDevice}
            className="h-11 px-3.5 rounded-xl bg-blue-700 active:bg-blue-800 text-white text-xs font-bold flex items-center gap-1.5 shrink-0"
          >
            <FolderOpen className="w-4 h-4" aria-hidden="true" />
            <span>Buka File</span>
          </button>
        </div>
      </header>

      {/* Main Content */}
      <main className="flex-1 overflow-y-auto px-4 py-4 space-y-5">
        {/* Real Update Available Banner */}
        {hasRealUpdate && (
          <button
            type="button"
            onClick={onOpenAbout}
            className={`w-full rounded-2xl border p-3.5 flex items-center justify-between gap-3 text-left ${
              dark
                ? 'bg-blue-950/70 border-blue-800 text-blue-100'
                : 'bg-blue-50 border-blue-200 text-blue-950'
            }`}
          >
            <div className="flex items-center gap-3 min-w-0">
              <div className="w-10 h-10 rounded-xl bg-blue-700 text-white flex items-center justify-center shrink-0">
                <Download className="w-5 h-5" aria-hidden="true" />
              </div>
              <div className="min-w-0">
                <p className="text-sm font-bold truncate">
                  Pembaruan v{availableUpdate?.remoteVersionName} tersedia
                </p>
                <p className={`text-xs truncate ${dark ? 'text-blue-200' : 'text-blue-800'}`}>
                  Ketuk untuk melihat detail dan memasang pembaruan.
                </p>
              </div>
            </div>
          </button>
        )}

        {/* Quick Create Section */}
        <section aria-labelledby="create-heading">
          <div className="flex items-center justify-between mb-2.5">
            <h2 id="create-heading" className={`text-xs font-bold uppercase tracking-wider ${muted}`}>
              Buat Baru
            </h2>
          </div>

          <div className="grid grid-cols-3 gap-2.5">
            {(['word', 'excel', 'ppt'] as DocKind[]).map((kind) => {
              const info = KIND_META[kind];
              const Icon = info.icon;
              return (
                <button
                  key={kind}
                  type="button"
                  onClick={() => onCreateDoc(kind)}
                  className={`flex flex-col items-start p-3 rounded-2xl border active:scale-[0.98] transition text-left min-h-[100px] ${surfaceCard}`}
                >
                  <div
                    className={`w-10 h-10 rounded-xl ${info.solidBg} text-white flex items-center justify-center mb-2.5`}
                  >
                    <Icon className="w-5 h-5" aria-hidden="true" />
                  </div>
                  <span className="text-sm font-bold leading-tight">{info.label}</span>
                  <span className={`text-xs mt-0.5 ${muted}`}>{info.extLabel}</span>
                </button>
              );
            })}
          </div>
        </section>

        {/* Filter Bar */}
        <section aria-label="Filter jenis dokumen">
          <div className="flex items-center gap-2 overflow-x-auto no-scrollbar pb-0.5">
            {(
              [
                { id: 'all', label: `Semua (${docs.length})` },
                { id: 'word', label: 'Word' },
                { id: 'excel', label: 'Excel' },
                { id: 'ppt', label: 'PowerPoint' },
              ] as const
            ).map((chip) => {
              const active = filter === chip.id;
              return (
                <button
                  key={chip.id}
                  type="button"
                  aria-pressed={active}
                  onClick={() => setFilter(chip.id)}
                  className={`min-h-[40px] px-4 py-2 rounded-xl text-xs font-bold shrink-0 border transition ${
                    active
                      ? dark
                        ? 'bg-slate-100 text-slate-950 border-slate-100'
                        : 'bg-slate-900 text-white border-slate-900'
                      : dark
                        ? 'bg-slate-900 text-slate-200 border-slate-700 active:bg-slate-800'
                        : 'bg-white text-slate-700 border-slate-300 active:bg-slate-100'
                  }`}
                >
                  {chip.label}
                </button>
              );
            })}
          </div>
        </section>

        {/* Documents List */}
        <section aria-labelledby="recent-heading" className="pb-8">
          <div className="flex items-center justify-between mb-2.5 gap-2">
            <h2 id="recent-heading" className={`text-xs font-bold uppercase tracking-wider ${muted}`}>
              Dokumen di Aplikasi
            </h2>
            <div className="flex items-center gap-1.5">
              {docs.length > 1 && (
                <button
                  type="button"
                  onClick={cycleSort}
                  aria-label={`Urutkan dokumen, saat ini ${sortLabel}`}
                  className={`min-h-[36px] px-2.5 rounded-lg border text-xs font-semibold flex items-center gap-1.5 ${
                    dark
                      ? 'bg-slate-900 border-slate-700 text-slate-200 active:bg-slate-800'
                      : 'bg-white border-slate-300 text-slate-700 active:bg-slate-100'
                  }`}
                >
                  <ArrowUpDown className="w-3.5 h-3.5" aria-hidden="true" />
                  <span>{sortLabel}</span>
                </button>
              )}
              {docs.length === 0 && !loading && (
                <button
                  type="button"
                  onClick={() => onCreateDoc('word', true)}
                  className={`min-h-[36px] px-2.5 rounded-lg text-xs font-bold ${
                    dark ? 'text-blue-300 active:bg-slate-800' : 'text-blue-700 active:bg-blue-50'
                  }`}
                >
                  Buat Dokumen Contoh
                </button>
              )}
            </div>
          </div>

          {loading ? (
            <div className={`py-12 text-center text-sm ${muted}`}>Memuat daftar dokumen...</div>
          ) : filteredDocs.length === 0 ? (
            <div className={`rounded-2xl border border-dashed p-6 text-center ${dark ? 'bg-slate-900 border-slate-700' : 'bg-white border-slate-300'}`}>
              <div className={`w-12 h-12 rounded-2xl flex items-center justify-center mx-auto mb-3 ${dark ? 'bg-slate-800 text-slate-300' : 'bg-slate-100 text-slate-600'}`}>
                <FolderOpen className="w-6 h-6" aria-hidden="true" />
              </div>
              <p className="text-sm font-bold">
                {docs.length === 0 ? 'Belum ada dokumen tersimpan' : 'Tidak ada dokumen yang cocok'}
              </p>
              <p className={`text-xs mt-1.5 max-w-xs mx-auto leading-relaxed ${muted}`}>
                Buat dokumen baru lewat tombol di atas, atau buka file .docx, .xlsx, .csv, atau .pptx
                dari penyimpanan HP Anda.
              </p>
              <button
                type="button"
                onClick={onOpenFromDevice}
                className={`mt-4 min-h-[44px] inline-flex items-center gap-2 px-4 py-2.5 rounded-xl text-xs font-bold ${
                  dark ? 'bg-slate-100 text-slate-950' : 'bg-slate-900 text-white'
                }`}
              >
                <FolderOpen className="w-4 h-4" aria-hidden="true" />
                <span>Buka dari Penyimpanan HP</span>
              </button>
            </div>
          ) : (
            <div className="space-y-2">
              {filteredDocs.map((doc) => {
                const info = KIND_META[doc.kind];
                const Icon = info.icon;
                return (
                  <div
                    key={doc.id}
                    className={`flex items-center gap-2 p-2.5 rounded-2xl border transition ${surfaceCard}`}
                  >
                    <button
                      type="button"
                      onClick={() => onOpenLocalDoc(doc.id)}
                      className="flex items-center gap-3 flex-1 min-w-0 text-left min-h-[48px] px-1 rounded-xl active:opacity-80"
                    >
                      <div
                        className={`w-11 h-11 rounded-xl border flex items-center justify-center shrink-0 ${
                          dark ? `${info.softDark} ${info.textDark}` : `${info.softLight} ${info.textLight}`
                        }`}
                      >
                        <Icon className="w-5 h-5" aria-hidden="true" />
                      </div>
                      <div className="min-w-0 flex-1">
                        <p className="text-sm font-bold truncate">{doc.name}</p>
                        <div className={`flex items-center gap-1.5 text-xs mt-0.5 ${muted}`}>
                          <span className={`font-bold uppercase ${dark ? info.textDark : info.textLight}`}>
                            {doc.extension}
                          </span>
                          <span>•</span>
                          <span>{formatBytes(doc.size)}</span>
                          <span>•</span>
                          <span className="truncate">{formatRelativeTime(doc.updatedAt)}</span>
                        </div>
                      </div>
                    </button>

                    <button
                      type="button"
                      aria-label={`Opsi untuk ${doc.name}`}
                      onClick={() => setMenuDoc(doc)}
                      className={`w-11 h-11 rounded-xl flex items-center justify-center shrink-0 ${
                        dark ? 'text-slate-300 active:bg-slate-800' : 'text-slate-600 active:bg-slate-100'
                      }`}
                    >
                      <MoreVertical className="w-5 h-5" aria-hidden="true" />
                    </button>
                  </div>
                );
              })}
            </div>
          )}
        </section>

        <div className="pb-4">
          <DeveloperFooter dark={dark} compact />
        </div>
      </main>

      {/* Document Action Sheet */}
      {menuDoc && (
        <div
          className="fixed inset-0 z-40 bg-black/50 flex items-end justify-center"
          onClick={() => setMenuDoc(null)}
        >
          <div
            role="dialog"
            aria-modal="true"
            aria-label={`Aksi dokumen ${menuDoc.name}`}
            className={`w-full max-w-md rounded-t-3xl p-4 pb-6 space-y-1 border-t ${
              dark ? 'bg-slate-900 border-slate-800 text-slate-100' : 'bg-white border-slate-200 text-slate-900'
            }`}
            onClick={(e) => e.stopPropagation()}
          >
            <div className={`w-10 h-1 rounded-full mx-auto mb-3 ${dark ? 'bg-slate-700' : 'bg-slate-300'}`} />
            <p className={`px-3 pb-2.5 text-sm font-bold truncate border-b ${dark ? 'border-slate-800' : 'border-slate-100'}`}>
              {menuDoc.name}
            </p>
            <button
              type="button"
              onClick={() => startRename(menuDoc)}
              className={`w-full min-h-[48px] flex items-center gap-3 px-3 py-3 rounded-xl text-sm font-semibold ${
                dark ? 'active:bg-slate-800' : 'active:bg-slate-100'
              }`}
            >
              <Pencil className="w-4 h-4" aria-hidden="true" />
              <span>Ubah Nama</span>
            </button>
            <button
              type="button"
              onClick={() => {
                const id = menuDoc.id;
                setMenuDoc(null);
                onShareLocalDoc(id);
              }}
              className={`w-full min-h-[48px] flex items-center gap-3 px-3 py-3 rounded-xl text-sm font-semibold ${
                dark ? 'active:bg-slate-800' : 'active:bg-slate-100'
              }`}
            >
              <Share2 className="w-4 h-4" aria-hidden="true" />
              <span>Bagikan File</span>
            </button>
            <button
              type="button"
              onClick={() => {
                const target = menuDoc;
                setMenuDoc(null);
                setDeleteTarget(target);
              }}
              className={`w-full min-h-[48px] flex items-center gap-3 px-3 py-3 rounded-xl text-sm font-semibold ${
                dark ? 'text-red-400 active:bg-red-950/60' : 'text-red-700 active:bg-red-50'
              }`}
            >
              <Trash2 className="w-4 h-4" aria-hidden="true" />
              <span>Hapus dari Aplikasi</span>
            </button>
          </div>
        </div>
      )}

      {/* Safe Delete Confirmation Dialog */}
      {deleteTarget && (
        <div
          className="fixed inset-0 z-50 bg-black/55 flex items-center justify-center p-4"
          onClick={() => setDeleteTarget(null)}
        >
          <div
            role="dialog"
            aria-modal="true"
            aria-labelledby="delete-dialog-title"
            className={`w-full max-w-sm rounded-2xl p-5 border space-y-3 ${
              dark ? 'bg-slate-900 border-slate-700 text-slate-100' : 'bg-white border-slate-200 text-slate-900'
            }`}
            onClick={(e) => e.stopPropagation()}
          >
            <h3 id="delete-dialog-title" className="text-base font-bold">
              Hapus Salinan Dokumen?
            </h3>
            <p className={`text-sm font-semibold truncate ${dark ? 'text-slate-200' : 'text-slate-800'}`}>
              {deleteTarget.name}
            </p>
            <p className={`text-xs leading-relaxed ${muted}`}>
              Tindakan ini hanya menghapus salinan dokumen di dalam KantorKu Office. File asli di
              penyimpanan HP Anda (Downloads atau WhatsApp) tetap aman dan tidak terhapus.
            </p>
            <div className="flex justify-end gap-2 pt-2">
              <button
                type="button"
                onClick={() => setDeleteTarget(null)}
                className={`min-h-[44px] px-4 py-2 rounded-xl text-xs font-bold ${
                  dark ? 'bg-slate-800 text-slate-200' : 'bg-slate-100 text-slate-700'
                }`}
              >
                Batal
              </button>
              <button
                type="button"
                onClick={confirmDelete}
                className="min-h-[44px] px-4 py-2 rounded-xl text-xs font-bold bg-red-700 active:bg-red-800 text-white"
              >
                Hapus Salinan
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Rename Modal */}
      {renameTarget && (
        <div
          className="fixed inset-0 z-50 bg-black/55 flex items-center justify-center p-4"
          onClick={() => setRenameTarget(null)}
        >
          <div
            role="dialog"
            aria-modal="true"
            aria-labelledby="rename-dialog-title"
            className={`w-full max-w-sm rounded-2xl p-5 border space-y-3 ${
              dark ? 'bg-slate-900 border-slate-700 text-slate-100' : 'bg-white border-slate-200 text-slate-900'
            }`}
            onClick={(e) => e.stopPropagation()}
          >
            <h3 id="rename-dialog-title" className="text-base font-bold">
              Ubah Nama Dokumen
            </h3>
            <div>
              <label htmlFor="rename-doc-input" className={`block text-xs font-medium mb-1 ${muted}`}>
                Nama file baru
              </label>
              <input
                id="rename-doc-input"
                type="text"
                value={renameInput}
                onChange={(e) => setRenameInput(e.target.value)}
                autoFocus
                className={`w-full min-h-[44px] px-3 py-2.5 rounded-xl border text-sm ${
                  dark ? 'bg-slate-950 border-slate-700 text-white' : 'bg-white border-slate-300 text-slate-900'
                }`}
                onKeyDown={(e) => {
                  if (e.key === 'Enter') commitRename();
                  if (e.key === 'Escape') setRenameTarget(null);
                }}
              />
            </div>
            <div className="flex justify-end gap-2 pt-1">
              <button
                type="button"
                onClick={() => setRenameTarget(null)}
                className={`min-h-[44px] px-4 py-2 rounded-xl text-xs font-bold ${
                  dark ? 'bg-slate-800 text-slate-200' : 'bg-slate-100 text-slate-700'
                }`}
              >
                Batal
              </button>
              <button
                type="button"
                onClick={commitRename}
                className="min-h-[44px] px-4 py-2 rounded-xl text-xs font-bold bg-blue-700 active:bg-blue-800 text-white"
              >
                Simpan
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
