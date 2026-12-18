import React, { useCallback, useEffect, useRef, useState } from 'react';
import {
  DocKind,
  NativePickedFile,
  OpenedDocument,
  PresentationModel,
  StoredDocMeta,
  ToastMessage,
  WorkbookModel,
} from './types/office';
import {
  UpdateCheckResult,
  checkForAppUpdate,
  consumePendingIntentFile,
  deleteLocalDoc,
  getThemePreference,
  getUpdateSettings,
  listLocalDocs,
  onNativeFileOpened,
  openSystemFilePicker,
  printDocument,
  readLocalDoc,
  renameLocalDoc,
  saveLocalDoc,
  saveThemePreference,
  saveToDeviceStorage,
  setAndroidBackHandler,
  setSystemBarColors,
  shareFile,
} from './bridge/nativeBridge';
import {
  detectDocKind,
  ensureExtension,
  getMimeTypeForKind,
  uid,
  uint8ArrayToBase64,
} from './utils/fileHelpers';
import {
  createBlankPresentation,
  createBlankWordHtml,
  createBlankWorkbook,
  createSampleWordHtml,
} from './utils/templates';
import { exportWordToBase64, importWordFromBase64, isDocxBase64 } from './engines/wordEngine';
import { exportExcelToBase64, exportSheetToCsv, importExcelFromBase64 } from './engines/excelEngine';
import { exportPptToBase64, exportPptToPdfBase64, importPptFromBase64 } from './engines/pptEngine';
import { HomeView } from './components/HomeView';
import { WordEditor } from './components/WordEditor';
import { ExcelEditor } from './components/ExcelEditor';
import { PptEditor } from './components/PptEditor';
import { AboutModal } from './components/AboutModal';
import { Toast } from './components/Toast';

export const App: React.FC = () => {
  const [docs, setDocs] = useState<StoredDocMeta[]>([]);
  const [loadingList, setLoadingList] = useState(true);
  const [activeDoc, setActiveDoc] = useState<OpenedDocument | null>(null);
  const [showAbout, setShowAbout] = useState(false);
  const [theme, setTheme] = useState<'light' | 'dark'>(() => getThemePreference());
  const [availableUpdate, setAvailableUpdate] = useState<UpdateCheckResult | null>(null);
  const [busy, setBusy] = useState(false);
  const [saving, setSaving] = useState(false);
  const [toast, setToast] = useState<ToastMessage | null>(null);
  const toastTimerRef = useRef<number | null>(null);

  const dark = theme === 'dark';

  const showToast = useCallback((text: string, tone: ToastMessage['tone'] = 'info') => {
    if (toastTimerRef.current) window.clearTimeout(toastTimerRef.current);
    setToast({ id: uid('toast'), text, tone });
    toastTimerRef.current = window.setTimeout(() => setToast(null), 3000);
  }, []);

  const refreshDocs = useCallback(async () => {
    setLoadingList(true);
    try {
      const list = await listLocalDocs();
      setDocs(list);
    } finally {
      setLoadingList(false);
    }
  }, []);

  const serializeDocToBase64 = useCallback(async (doc: OpenedDocument): Promise<string> => {
    if (doc.kind === 'word') {
      if (!doc.dirty && doc.wordRawBase64) {
        return doc.wordRawBase64;
      }
      return exportWordToBase64(doc.wordHtml || '<p></p>');
    }
    if (doc.kind === 'excel') {
      return exportExcelToBase64(doc.workbook || createBlankWorkbook());
    }
    return exportPptToBase64(doc.presentation || createBlankPresentation());
  }, []);

  const openPickedFile = useCallback(
    async (picked: NativePickedFile) => {
      const detected = detectDocKind(picked.name, picked.mimeType);
      if (!detected) {
        showToast(`Format file tidak didukung: ${picked.name}`, 'error');
        return;
      }

      setBusy(true);
      try {
        const id = uid(detected.kind);
        if (detected.kind === 'word') {
          const wordHtml = await importWordFromBase64(picked.base64, picked.name);
          const cleanName = ensureExtension(picked.name.replace(/\.[^.]+$/, ''), 'docx');
          // Preserve original .docx bytes verbatim for high-fidelity paginated docx-preview reading
          const storedDocxBase64 = isDocxBase64(picked.base64)
            ? picked.base64
            : await exportWordToBase64(wordHtml);
          const nextDoc: OpenedDocument = {
            id,
            name: cleanName,
            kind: 'word',
            extension: 'docx',
            sourceUri: picked.uri || undefined,
            wordHtml,
            wordRawBase64: storedDocxBase64,
            initialReadMode: true,
            dirty: false,
          };
          await saveLocalDoc(id, cleanName, 'word', 'docx', storedDocxBase64);
          setActiveDoc(nextDoc);
        } else if (detected.kind === 'excel') {
          const workbook = importExcelFromBase64(picked.base64, picked.name);
          const cleanName = ensureExtension(picked.name.replace(/\.[^.]+$/, ''), 'xlsx');
          const nextDoc: OpenedDocument = {
            id,
            name: cleanName,
            kind: 'excel',
            extension: 'xlsx',
            sourceUri: picked.uri || undefined,
            workbook,
            dirty: false,
          };
          const outB64 = exportExcelToBase64(workbook);
          await saveLocalDoc(id, cleanName, 'excel', 'xlsx', outB64);
          setActiveDoc(nextDoc);
        } else {
          const presentation = await importPptFromBase64(picked.base64);
          const cleanName = ensureExtension(picked.name.replace(/\.[^.]+$/, ''), 'pptx');
          const nextDoc: OpenedDocument = {
            id,
            name: cleanName,
            kind: 'ppt',
            extension: 'pptx',
            sourceUri: picked.uri || undefined,
            presentation,
            dirty: false,
          };
          const outB64 = await exportPptToBase64(presentation);
          await saveLocalDoc(id, cleanName, 'ppt', 'pptx', outB64);
          setActiveDoc(nextDoc);
        }
        setShowAbout(false);
        await refreshDocs();
        showToast(`Berhasil membuka ${picked.name}`, 'success');
      } catch (err) {
        console.error(err);
        showToast(`Gagal membaca file: ${picked.name}`, 'error');
      } finally {
        setBusy(false);
      }
    },
    [refreshDocs, showToast]
  );

  // Initial load, incoming Android intent file, and silent auto-update check
  useEffect(() => {
    refreshDocs();
    consumePendingIntentFile().then((file) => {
      if (file) openPickedFile(file);
    });

    const settings = getUpdateSettings();
    if (settings.autoCheck && settings.manifestUrl) {
      checkForAppUpdate(settings.manifestUrl).then((res) => {
        if (res.ok && res.hasUpdate) {
          setAvailableUpdate(res);
        }
      });
    }

    const unsubscribe = onNativeFileOpened((file) => {
      openPickedFile(file);
    });
    return unsubscribe;
  }, [refreshDocs, openPickedFile]);

  const handleToggleTheme = () => {
    const next = theme === 'dark' ? 'light' : 'dark';
    setTheme(next);
    saveThemePreference(next);
  };

  const handleSaveLocal = useCallback(
    async (docToSave?: OpenedDocument, silent = false) => {
      const target = docToSave || activeDoc;
      if (!target) return;
      setSaving(true);
      try {
        const base64 = await serializeDocToBase64(target);
        await saveLocalDoc(target.id, target.name, target.kind, target.extension, base64);
        setActiveDoc((prev) =>
          prev && prev.id === target.id
            ? {
                ...prev,
                dirty: false,
                wordRawBase64: prev.kind === 'word' ? base64 : prev.wordRawBase64,
              }
            : prev
        );
        await refreshDocs();
        if (!silent) showToast('Dokumen tersimpan', 'success');
      } catch (err) {
        console.error(err);
        if (!silent) showToast('Gagal menyimpan dokumen', 'error');
      } finally {
        setSaving(false);
      }
    },
    [activeDoc, serializeDocToBase64, refreshDocs, showToast]
  );

  const handleBackToHome = useCallback(async () => {
    if (activeDoc?.dirty) {
      await handleSaveLocal(activeDoc, true);
    }
    setActiveDoc(null);
  }, [activeDoc, handleSaveLocal]);

  // Sync native Android status & navigation bar colors with active screen
  useEffect(() => {
    if (showAbout || !activeDoc) {
      setSystemBarColors('#0F172A', dark ? '#020617' : '#F8FAFC', !dark);
    } else if (activeDoc.kind === 'word') {
      setSystemBarColors('#1D4ED8', '#FFFFFF', true);
    } else if (activeDoc.kind === 'excel') {
      setSystemBarColors('#047857', '#F1F5F9', true);
    } else {
      setSystemBarColors('#C2410C', '#E2E8F0', true);
    }
  }, [activeDoc?.id, activeDoc?.kind, showAbout, dark]);

  // Wire Android hardware/gesture Back button
  useEffect(() => {
    setAndroidBackHandler(() => {
      if (showAbout) {
        setShowAbout(false);
        return true;
      }
      if (activeDoc) {
        handleBackToHome();
        return true;
      }
      return false;
    });
    return () => setAndroidBackHandler(null);
  }, [activeDoc, showAbout, handleBackToHome]);

  const handleCreateDoc = async (kind: DocKind, useSample = false) => {
    setBusy(true);
    try {
      const id = uid(kind);
      const ext = kind === 'word' ? 'docx' : kind === 'excel' ? 'xlsx' : 'pptx';
      const defaultTitle =
        kind === 'word'
          ? useSample
            ? 'Laporan_Proyek.docx'
            : `Dokumen_${docs.length + 1}.docx`
          : kind === 'excel'
            ? `Spreadsheet_${docs.length + 1}.xlsx`
            : `Presentasi_${docs.length + 1}.pptx`;

      const newDoc: OpenedDocument = {
        id,
        name: defaultTitle,
        kind,
        extension: ext,
        wordHtml: kind === 'word' ? (useSample ? createSampleWordHtml() : createBlankWordHtml()) : undefined,
        workbook: kind === 'excel' ? createBlankWorkbook() : undefined,
        presentation: kind === 'ppt' ? createBlankPresentation() : undefined,
        dirty: false,
      };

      const base64 = await serializeDocToBase64(newDoc);
      await saveLocalDoc(id, defaultTitle, kind, ext, base64);
      setActiveDoc(
        kind === 'word'
          ? { ...newDoc, wordRawBase64: base64, initialReadMode: false }
          : newDoc
      );
      await refreshDocs();
    } catch (err) {
      console.error(err);
      showToast('Gagal membuat dokumen baru', 'error');
    } finally {
      setBusy(false);
    }
  };

  const handleOpenLocalDoc = async (id: string) => {
    setBusy(true);
    try {
      const record = await readLocalDoc(id);
      if (!record) {
        showToast('File tidak ditemukan', 'error');
        return;
      }
      const { meta, base64 } = record;
      if (meta.kind === 'word') {
        const wordHtml = await importWordFromBase64(base64, meta.name);
        setActiveDoc({
          id: meta.id,
          name: meta.name,
          kind: 'word',
          extension: 'docx',
          wordHtml,
          wordRawBase64: isDocxBase64(base64) ? base64 : await exportWordToBase64(wordHtml),
          initialReadMode: true,
          dirty: false,
        });
      } else if (meta.kind === 'excel') {
        const workbook = importExcelFromBase64(base64, meta.name);
        setActiveDoc({
          id: meta.id,
          name: meta.name,
          kind: 'excel',
          extension: 'xlsx',
          workbook,
          dirty: false,
        });
      } else {
        const presentation = await importPptFromBase64(base64);
        setActiveDoc({
          id: meta.id,
          name: meta.name,
          kind: 'ppt',
          extension: 'pptx',
          presentation,
          dirty: false,
        });
      }
    } catch (err) {
      console.error(err);
      showToast('Gagal membuka dokumen', 'error');
    } finally {
      setBusy(false);
    }
  };

  const handleOpenFromDevice = async () => {
    const picked = await openSystemFilePicker();
    if (picked) {
      await openPickedFile(picked);
    }
  };

  const handleExportDevice = async () => {
    if (!activeDoc) return;
    setSaving(true);
    try {
      const base64 = await serializeDocToBase64(activeDoc);
      const mime = getMimeTypeForKind(activeDoc.kind);
      const fileName = ensureExtension(activeDoc.name, activeDoc.extension);
      const res = await saveToDeviceStorage(fileName, mime, base64);
      if (res) {
        showToast(`Berhasil diekspor: ${res.name}`, 'success');
      }
    } catch (err) {
      console.error(err);
      showToast('Gagal mengekspor file', 'error');
    } finally {
      setSaving(false);
    }
  };

  const handleExportCsv = async () => {
    if (!activeDoc?.workbook) return;
    try {
      const csv = exportSheetToCsv(activeDoc.workbook, activeDoc.workbook.activeSheetIndex);
      const bytes = new TextEncoder().encode(csv);
      const b64 = uint8ArrayToBase64(bytes);
      const csvName = `${activeDoc.name.replace(/\.[^.]+$/, '')}.csv`;
      const res = await saveToDeviceStorage(csvName, 'text/csv', b64);
      if (res) showToast(`CSV diekspor: ${res.name}`, 'success');
    } catch {
      showToast('Gagal mengekspor CSV', 'error');
    }
  };

  const handleExportPptPdf = async () => {
    if (!activeDoc?.presentation) return;
    setSaving(true);
    try {
      const pdfBase64 = exportPptToPdfBase64(activeDoc.presentation);
      const pdfName = `${activeDoc.name.replace(/\.[^.]+$/, '')}.pdf`;
      const res = await saveToDeviceStorage(pdfName, 'application/pdf', pdfBase64);
      if (res) {
        showToast(`PDF tersimpan: ${res.name}`, 'success');
      }
    } catch (err) {
      console.error(err);
      showToast('Gagal menyimpan PPT sebagai PDF', 'error');
    } finally {
      setSaving(false);
    }
  };

  const handleShareActive = async () => {
    if (!activeDoc) return;
    setSaving(true);
    try {
      const base64 = await serializeDocToBase64(activeDoc);
      const mime = getMimeTypeForKind(activeDoc.kind);
      const fileName = ensureExtension(activeDoc.name, activeDoc.extension);
      await shareFile(fileName, mime, base64);
    } catch {
      showToast('Gagal membagikan file', 'error');
    } finally {
      setSaving(false);
    }
  };

  const handleShareLocal = async (id: string) => {
    const record = await readLocalDoc(id);
    if (!record) return;
    const mime = getMimeTypeForKind(record.meta.kind);
    await shareFile(record.meta.name, mime, record.base64);
  };

  const handleDeleteLocal = async (id: string) => {
    await deleteLocalDoc(id);
    await refreshDocs();
    showToast('Salinan dokumen dihapus dari aplikasi', 'info');
  };

  const handleRenameLocal = async (id: string, newName: string) => {
    const target = docs.find((d) => d.id === id);
    const finalName = target ? ensureExtension(newName, target.extension) : newName;
    await renameLocalDoc(id, finalName);
    await refreshDocs();
    showToast('Nama dokumen diperbarui', 'success');
  };

  const handleRenameActive = async (newName: string) => {
    if (!activeDoc) return;
    const finalName = ensureExtension(newName, activeDoc.extension);
    setActiveDoc((prev) => (prev ? { ...prev, name: finalName, dirty: true } : prev));
    await renameLocalDoc(activeDoc.id, finalName);
    await refreshDocs();
  };

  return (
    <div className="h-full w-full relative overflow-hidden">
      {!activeDoc ? (
        <HomeView
          docs={docs}
          loading={loadingList}
          dark={dark}
          availableUpdate={availableUpdate}
          onToggleTheme={handleToggleTheme}
          onOpenAbout={() => setShowAbout(true)}
          onCreateDoc={handleCreateDoc}
          onOpenLocalDoc={handleOpenLocalDoc}
          onOpenFromDevice={handleOpenFromDevice}
          onDeleteDoc={handleDeleteLocal}
          onRenameDoc={handleRenameLocal}
          onShareLocalDoc={handleShareLocal}
        />
      ) : activeDoc.kind === 'word' ? (
        <WordEditor
          key={activeDoc.id}
          doc={activeDoc}
          onChangeHtml={(wordHtml) =>
            setActiveDoc((prev) => (prev ? { ...prev, wordHtml, dirty: true } : prev))
          }
          onSyncWordPreview={async () => {
            if (!activeDoc || activeDoc.kind !== 'word') return;
            const outB64 = await exportWordToBase64(activeDoc.wordHtml || '<p></p>');
            setActiveDoc((prev) =>
              prev && prev.id === activeDoc.id ? { ...prev, wordRawBase64: outB64 } : prev
            );
          }}
          onOpenFromDevice={handleOpenFromDevice}
          onRename={handleRenameActive}
          onBack={handleBackToHome}
          onSaveLocal={() => handleSaveLocal()}
          onExportDevice={handleExportDevice}
          onShare={handleShareActive}
          onPrint={() => printDocument(activeDoc.name)}
          saving={saving}
        />
      ) : activeDoc.kind === 'excel' ? (
        <ExcelEditor
          doc={activeDoc}
          onChangeWorkbook={(workbook: WorkbookModel) =>
            setActiveDoc((prev) => (prev ? { ...prev, workbook, dirty: true } : prev))
          }
          onRename={handleRenameActive}
          onBack={handleBackToHome}
          onSaveLocal={() => handleSaveLocal()}
          onExportDevice={handleExportDevice}
          onExportCsv={handleExportCsv}
          onShare={handleShareActive}
          onPrint={() => printDocument(activeDoc.name)}
          saving={saving}
        />
      ) : (
        <PptEditor
          doc={activeDoc}
          onChangePresentation={(presentation: PresentationModel) =>
            setActiveDoc((prev) => (prev ? { ...prev, presentation, dirty: true } : prev))
          }
          onRename={handleRenameActive}
          onBack={handleBackToHome}
          onSaveLocal={() => handleSaveLocal()}
          onExportDevice={handleExportDevice}
          onExportPdf={handleExportPptPdf}
          onShare={handleShareActive}
          onPrint={() => printDocument(activeDoc.name)}
          saving={saving}
        />
      )}

      {showAbout && (
        <AboutModal
          dark={dark}
          initialUpdateResult={availableUpdate}
          onUpdateResultChange={setAvailableUpdate}
          onClose={() => setShowAbout(false)}
          onNotify={showToast}
        />
      )}

      {busy && (
        <div
          role="status"
          aria-live="polite"
          className="fixed inset-0 z-50 bg-slate-900/45 flex items-center justify-center"
        >
          <div className="bg-white rounded-2xl px-5 py-4 shadow-xl border border-slate-200 flex items-center gap-3">
            <div className="w-5 h-5 border-2 border-slate-900 border-t-transparent rounded-full animate-spin" />
            <span className="text-sm font-semibold text-slate-900">Memproses dokumen...</span>
          </div>
        </div>
      )}

      <Toast toast={toast} />
    </div>
  );
};
