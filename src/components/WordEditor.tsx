import React, { useEffect, useMemo, useRef, useState } from 'react';
import { useEditor, EditorContent } from '@tiptap/react';
import StarterKit from '@tiptap/starter-kit';
import Underline from '@tiptap/extension-underline';
import TextAlign from '@tiptap/extension-text-align';
import TextStyle from '@tiptap/extension-text-style';
import Color from '@tiptap/extension-color';
import Highlight from '@tiptap/extension-highlight';
import Table from '@tiptap/extension-table';
import TableRow from '@tiptap/extension-table-row';
import TableCell from '@tiptap/extension-table-cell';
import TableHeader from '@tiptap/extension-table-header';
import Image from '@tiptap/extension-image';
import Placeholder from '@tiptap/extension-placeholder';
import { renderAsync } from 'docx-preview';
import {
  ArrowLeft,
  Save,
  Eye,
  Pencil,
  MoreVertical,
  Undo2,
  Redo2,
  Bold,
  Italic,
  Underline as UnderlineIcon,
  Strikethrough,
  AlignLeft,
  AlignCenter,
  AlignRight,
  List,
  ListOrdered,
  Quote,
  Table as TableIcon,
  ImagePlus,
  Highlighter,
  Search,
  Share2,
  Download,
  Printer,
  X,
  Plus,
  Trash2,
  SeparatorHorizontal,
  BookOpen,
} from 'lucide-react';
import { OpenedDocument } from '../types/office';
import { usePinchZoom, ZoomControls } from '../utils/usePinchZoom';
import { WordPageBreak } from '../utils/wordPageBreak';
import { base64ToUint8Array } from '../utils/fileHelpers';
import { sanitizeRenderedDocxContainer } from '../engines/wordEngine';

interface WordEditorProps {
  doc: OpenedDocument;
  onChangeHtml: (html: string) => void;
  onSyncWordPreview: () => Promise<void>;
  onRename: (name: string) => void;
  onBack: () => void;
  onSaveLocal: () => Promise<void>;
  onExportDevice: () => Promise<void>;
  onShare: () => Promise<void>;
  onPrint: () => void;
  saving: boolean;
}

const TEXT_COLORS = ['#0F172A', '#DC2626', '#2563EB', '#059669', '#D97706', '#7C3AED', '#64748B'];

export const WordEditor: React.FC<WordEditorProps> = ({
  doc,
  onChangeHtml,
  onSyncWordPreview,
  onRename,
  onBack,
  onSaveLocal,
  onExportDevice,
  onShare,
  onPrint,
  saving,
}) => {
  const canUseDocxPreview = Boolean(doc.wordRawBase64);
  const [readMode, setReadMode] = useState<boolean>(() => Boolean(doc.initialReadMode && doc.wordRawBase64));
  const [zoom, setZoom] = useState(100);
  const [previewZoom, setPreviewZoom] = useState(100);
  const [previewFitZoom, setPreviewFitZoom] = useState(100);
  const [previewPages, setPreviewPages] = useState(1);
  const [previewLoading, setPreviewLoading] = useState(false);
  const [previewFailed, setPreviewFailed] = useState(false);
  const [pageView, setPageView] = useState(true);
  const [fontFamily, setFontFamily] = useState<'sans' | 'serif'>('sans');
  const [paperSize, setPaperSize] = useState({ width: 0, height: 0 });
  const [showMenu, setShowMenu] = useState(false);
  const [showColors, setShowColors] = useState(false);
  const [showFind, setShowFind] = useState(false);
  const [findText, setFindText] = useState('');
  const [replaceText, setReplaceText] = useState('');
  const [editingTitle, setEditingTitle] = useState(false);
  const [titleDraft, setTitleDraft] = useState(doc.name);

  const imgInputRef = useRef<HTMLInputElement | null>(null);
  const scrollContainerRef = useRef<HTMLElement | null>(null);
  const paperRef = useRef<HTMLDivElement | null>(null);
  const previewBodyRef = useRef<HTMLDivElement | null>(null);
  const previewStyleRef = useRef<HTMLDivElement | null>(null);

  const usingRichPreview = readMode && canUseDocxPreview && !previewFailed;

  usePinchZoom({
    ref: scrollContainerRef,
    zoom: usingRichPreview ? previewZoom : zoom,
    setZoom: usingRichPreview ? setPreviewZoom : setZoom,
    min: 35,
    max: 200,
  });

  useEffect(() => {
    setTitleDraft(doc.name);
  }, [doc.name]);

  // Observe paper size in Edit mode for proportional A4 page guides
  useEffect(() => {
    const el = paperRef.current;
    if (!el || usingRichPreview) return;
    const ro = new ResizeObserver((entries) => {
      for (const entry of entries) {
        setPaperSize({
          width: entry.contentRect.width || 0,
          height: entry.contentRect.height || 0,
        });
      }
    });
    ro.observe(el);
    return () => ro.disconnect();
  }, [usingRichPreview]);

  // Render true paginated MS Word pages with docx-preview in Read mode
  useEffect(() => {
    if (!usingRichPreview || !doc.wordRawBase64) return;
    const bodyEl = previewBodyRef.current;
    const styleEl = previewStyleRef.current;
    if (!bodyEl || !styleEl) return;

    let cancelled = false;
    setPreviewLoading(true);
    setPreviewFailed(false);
    bodyEl.innerHTML = '';
    styleEl.innerHTML = '';

    const run = async () => {
      try {
        const bytes = base64ToUint8Array(doc.wordRawBase64!);
        const arrayBuffer = bytes.buffer.slice(
          bytes.byteOffset,
          bytes.byteOffset + bytes.byteLength
        ) as ArrayBuffer;

        await renderAsync(arrayBuffer, bodyEl, styleEl, {
          inWrapper: true,
          breakPages: true,
          ignoreLastRenderedPageBreak: false,
          ignoreWidth: false,
          ignoreHeight: false,
          ignoreFonts: true,
          renderHeaders: true,
          renderFooters: true,
          renderFootnotes: true,
          renderEndnotes: true,
          useBase64URL: true,
          className: 'docx-page',
        });

        if (cancelled) return;

        sanitizeRenderedDocxContainer(bodyEl);

        const sections = Array.from(bodyEl.querySelectorAll<HTMLElement>('section.docx-page'));
        let countedPages = Math.max(1, sections.length);

        // If a single long section has no explicit/rendered breaks in the source DOCX,
        // add clean non-intrusive visual A4 page guides so page boundaries are still clear.
        if (sections.length === 1) {
          const s = sections[0];
          const w = s.offsetWidth || 794;
          const h = s.scrollHeight || 0;
          const pageH = Math.round(w * 1.414);
          if (h > pageH + 100) {
            let idx = 2;
            for (let y = pageH; y < h - 80; y += pageH) {
              const marker = document.createElement('div');
              marker.style.position = 'absolute';
              marker.style.left = '0';
              marker.style.right = '0';
              marker.style.top = `${y}px`;
              marker.style.borderTop = '2px dashed rgba(100,116,139,0.75)';
              marker.style.pointerEvents = 'none';
              marker.style.zIndex = '10';
              const badge = document.createElement('span');
              badge.textContent = `Halaman ${idx}`;
              badge.style.position = 'absolute';
              badge.style.right = '8px';
              badge.style.top = '-10px';
              badge.style.background = '#f1f5f9';
              badge.style.color = '#334155';
              badge.style.border = '1px solid #94a3b8';
              badge.style.borderRadius = '9999px';
              badge.style.padding = '1px 8px';
              badge.style.fontSize = '10px';
              badge.style.fontWeight = '700';
              badge.style.fontFamily = 'Roboto, Arial, sans-serif';
              marker.appendChild(badge);
              s.appendChild(marker);
              idx++;
            }
            countedPages = idx - 1;
          }
        }

        setPreviewPages(countedPages);

        // Compute auto-fit zoom for the phone screen width
        const viewportW = scrollContainerRef.current?.clientWidth || window.innerWidth;
        const firstPageW = sections[0]?.offsetWidth || 794;
        if (firstPageW > 0 && viewportW > 0) {
          const fit = Math.max(38, Math.min(100, Math.floor(((viewportW - 24) / firstPageW) * 100)));
          setPreviewFitZoom(fit);
          setPreviewZoom(fit);
        }
      } catch (err) {
        console.error('docx-preview render failed, falling back to HTML view:', err);
        if (!cancelled) {
          setPreviewFailed(true);
        }
      } finally {
        if (!cancelled) {
          setPreviewLoading(false);
        }
      }
    };

    run();
    return () => {
      cancelled = true;
    };
  }, [usingRichPreview, doc.wordRawBase64]);

  // Register WordPageBreak BEFORE StarterKit so StarterKit's HorizontalRule never swallows page breaks
  const editor = useEditor({
    extensions: [
      WordPageBreak,
      StarterKit.configure({
        heading: { levels: [1, 2, 3] },
      }),
      Underline,
      TextStyle,
      Color,
      Highlight.configure({ multicolor: true }),
      TextAlign.configure({ types: ['heading', 'paragraph'] }),
      Table.configure({ resizable: false }),
      TableRow,
      TableHeader,
      TableCell,
      Image.configure({ allowBase64: true }),
      Placeholder.configure({
        placeholder: 'Mulai mengetik dokumen Anda di sini...',
      }),
    ],
    content: doc.wordHtml || '<p></p>',
    editable: !readMode,
    onUpdate: ({ editor: ed }) => {
      onChangeHtml(ed.getHTML());
    },
  });

  useEffect(() => {
    if (editor) {
      editor.setEditable(!readMode);
    }
  }, [editor, readMode]);

  const handleToggleReadMode = async () => {
    if (!readMode) {
      if (doc.dirty) {
        await onSyncWordPreview();
      }
      setPreviewFailed(false);
      setReadMode(true);
    } else {
      setReadMode(false);
    }
  };

  const explicitBreakCount = useMemo(() => {
    const html = doc.wordHtml || '';
    const matches = html.match(/data-page-break="true"/gi);
    return matches ? matches.length : 0;
  }, [doc.wordHtml]);

  // Proportional A4 page height based on current paper width (297/210 = 1.414)
  const autoPageBreakOffsets = useMemo(() => {
    if (usingRichPreview || !pageView || explicitBreakCount > 0) {
      return [] as number[];
    }
    const pageH = paperSize.width > 200 ? Math.round(paperSize.width * 1.414) : 560;
    if (paperSize.height <= pageH + 100) return [] as number[];
    const offsets: number[] = [];
    for (let y = pageH; y < paperSize.height - 60; y += pageH) {
      offsets.push(y);
    }
    return offsets;
  }, [usingRichPreview, pageView, explicitBreakCount, paperSize.width, paperSize.height]);

  const totalPages = useMemo(() => {
    if (usingRichPreview) return previewPages;
    if (explicitBreakCount > 0) return explicitBreakCount + 1;
    if (autoPageBreakOffsets.length > 0) return autoPageBreakOffsets.length + 1;
    return 1;
  }, [usingRichPreview, previewPages, explicitBreakCount, autoPageBreakOffsets.length]);

  const stats = useMemo(() => {
    const text = editor?.getText() || '';
    const words = text.trim() ? text.trim().split(/\s+/).length : 0;
    return { words, chars: text.length };
  }, [doc.wordHtml, editor]);

  const handleInsertImage = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file || !editor) return;
    const reader = new FileReader();
    reader.onload = () => {
      const src = String(reader.result || '');
      if (src) {
        editor.chain().focus().setImage({ src }).run();
      }
    };
    reader.readAsDataURL(file);
    e.target.value = '';
  };

  const findMatchCount = useMemo(() => {
    const q = findText.trim();
    if (!q || !editor) return 0;
    const text = editor.getText();
    const escaped = q.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    return (text.match(new RegExp(escaped, 'gi')) || []).length;
  }, [findText, doc.wordHtml, editor]);

  const replaceInHtmlTextNodes = (html: string, needle: string, replacement: string, replaceAll: boolean): string => {
    const parsed = new DOMParser().parseFromString(html, 'text/html');
    const escaped = needle.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const walker = document.createTreeWalker(parsed.body, NodeFilter.SHOW_TEXT);
    let replacedOne = false;
    let node: Node | null = walker.nextNode();
    while (node) {
      const val = node.nodeValue || '';
      const regex = new RegExp(escaped, replaceAll ? 'gi' : 'i');
      if (regex.test(val)) {
        node.nodeValue = val.replace(regex, replacement);
        replacedOne = true;
        if (!replaceAll) break;
      }
      node = walker.nextNode();
    }
    return replacedOne ? parsed.body.innerHTML : html;
  };

  const handleReplaceOne = () => {
    if (!editor || !findText.trim() || readMode) return;
    const updated = replaceInHtmlTextNodes(editor.getHTML(), findText.trim(), replaceText, false);
    editor.commands.setContent(updated, true);
  };

  const handleReplaceAll = () => {
    if (!editor || !findText.trim() || readMode) return;
    const updated = replaceInHtmlTextNodes(editor.getHTML(), findText.trim(), replaceText, true);
    editor.commands.setContent(updated, true);
  };

  const commitTitle = () => {
    setEditingTitle(false);
    if (titleDraft.trim() && titleDraft.trim() !== doc.name) {
      onRename(titleDraft.trim());
    } else {
      setTitleDraft(doc.name);
    }
  };

  const isInTable = editor?.isActive('table') ?? false;
  const activeZoom = usingRichPreview ? previewZoom : zoom;
  const handleZoomChange = (next: number) => {
    if (usingRichPreview) {
      setPreviewZoom(next === 100 && previewFitZoom < 95 ? previewFitZoom : next);
    } else {
      setZoom(next);
    }
  };

  return (
    <div className="flex flex-col h-full bg-slate-100">
      {/* Top Bar */}
      <header className="no-print bg-blue-700 text-white px-2 py-1.5 flex items-center gap-1.5 shadow-sm shrink-0">
        <button
          type="button"
          onClick={onBack}
          aria-label="Kembali"
          className="w-11 h-11 rounded-xl active:bg-white/15 flex items-center justify-center shrink-0"
        >
          <ArrowLeft className="w-5 h-5" aria-hidden="true" />
        </button>

        <div className="flex-1 min-w-0">
          {editingTitle ? (
            <input
              type="text"
              value={titleDraft}
              onChange={(e) => setTitleDraft(e.target.value)}
              onBlur={commitTitle}
              onKeyDown={(e) => e.key === 'Enter' && commitTitle()}
              autoFocus
              className="w-full bg-blue-800 text-white text-sm font-semibold px-2 py-1 rounded-lg border border-blue-300 focus:outline-none"
            />
          ) : (
            <button
              type="button"
              onClick={() => setEditingTitle(true)}
              className="text-left w-full truncate"
            >
              <p className="text-sm font-bold truncate leading-tight">
                {doc.name}
                {doc.dirty ? ' *' : ''}
              </p>
              <p className="text-[11px] text-blue-100 leading-tight">
                Word • {readMode ? 'Mode Baca (Halaman)' : 'Mode Edit'}
              </p>
            </button>
          )}
        </div>

        <button
          type="button"
          onClick={() => setShowFind((v) => !v)}
          aria-label="Cari dan Ganti"
          className={`w-10 h-10 rounded-xl flex items-center justify-center shrink-0 ${
            showFind ? 'bg-white text-blue-800' : 'bg-white/15 active:bg-white/25'
          }`}
        >
          <Search className="w-4 h-4" aria-hidden="true" />
        </button>

        <button
          type="button"
          onClick={handleToggleReadMode}
          className="flex items-center gap-1 px-2.5 py-2 rounded-xl bg-white/15 active:bg-white/25 text-xs font-semibold shrink-0"
        >
          {readMode ? <Pencil className="w-3.5 h-3.5" /> : <Eye className="w-3.5 h-3.5" />}
          <span>{readMode ? 'Edit' : 'Baca'}</span>
        </button>

        <button
          type="button"
          onClick={onSaveLocal}
          disabled={saving}
          aria-label="Simpan"
          className="w-10 h-10 rounded-xl bg-white/15 active:bg-white/25 flex items-center justify-center shrink-0 disabled:opacity-50"
        >
          <Save className="w-4 h-4" />
        </button>

        <button
          type="button"
          onClick={() => setShowMenu((v) => !v)}
          aria-label="Opsi lainnya"
          className="w-10 h-10 rounded-xl active:bg-white/15 flex items-center justify-center shrink-0"
        >
          <MoreVertical className="w-5 h-5" />
        </button>
      </header>

      {/* Dropdown Menu */}
      {showMenu && (
        <div
          className="no-print fixed inset-0 z-40"
          onClick={() => setShowMenu(false)}
        >
          <div
            className="absolute right-3 top-14 w-60 bg-white rounded-2xl shadow-2xl border border-slate-200 py-1.5 z-50"
            onClick={(e) => e.stopPropagation()}
          >
            <button
              type="button"
              onClick={() => {
                setShowMenu(false);
                onExportDevice();
              }}
              className="w-full min-h-[44px] flex items-center gap-2.5 px-4 py-2.5 text-sm text-slate-700 active:bg-slate-100"
            >
              <Download className="w-4 h-4 text-blue-600" />
              <span>Ekspor .DOCX ke HP</span>
            </button>
            <button
              type="button"
              onClick={() => {
                setShowMenu(false);
                onShare();
              }}
              className="w-full min-h-[44px] flex items-center gap-2.5 px-4 py-2.5 text-sm text-slate-700 active:bg-slate-100"
            >
              <Share2 className="w-4 h-4 text-blue-600" />
              <span>Bagikan File</span>
            </button>
            <button
              type="button"
              onClick={() => {
                setShowMenu(false);
                onPrint();
              }}
              className="w-full min-h-[44px] flex items-center gap-2.5 px-4 py-2.5 text-sm text-slate-700 active:bg-slate-100"
            >
              <Printer className="w-4 h-4 text-blue-600" />
              <span>Cetak / Simpan PDF</span>
            </button>
            {!usingRichPreview && (
              <>
                <button
                  type="button"
                  onClick={() => {
                    setShowMenu(false);
                    setPageView((v) => !v);
                  }}
                  className="w-full min-h-[44px] flex items-center gap-2.5 px-4 py-2.5 text-sm text-slate-700 active:bg-slate-100"
                >
                  <BookOpen className="w-4 h-4 text-blue-600" aria-hidden="true" />
                  <span>{pageView ? 'Tata Letak Mengalir' : 'Tata Letak Halaman (A4)'}</span>
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setShowMenu(false);
                    setFontFamily((f) => (f === 'sans' ? 'serif' : 'sans'));
                  }}
                  className="w-full min-h-[44px] flex items-center gap-2.5 px-4 py-2.5 text-sm text-slate-700 active:bg-slate-100"
                >
                  <span className="w-4 text-center font-bold text-blue-600">Aa</span>
                  <span>Huruf: {fontFamily === 'sans' ? 'Sans (Jelas)' : 'Serif (Klasik)'}</span>
                </button>
              </>
            )}
            <button
              type="button"
              onClick={() => {
                setShowMenu(false);
                setShowFind((v) => !v);
              }}
              className="w-full min-h-[44px] flex items-center gap-2.5 px-4 py-2.5 text-sm text-slate-700 active:bg-slate-100"
            >
              <Search className="w-4 h-4 text-blue-600" />
              <span>Cari &amp; Ganti</span>
            </button>
            <div className="border-t border-slate-100 mt-1 pt-1.5 px-4 py-1 text-[11px] text-slate-500">
              {totalPages} hal • {stats.words} kata • {stats.chars} karakter
            </div>
          </div>
        </div>
      )}

      {/* Search & Replace Bar */}
      {showFind && (
        <div className="no-print bg-white border-b border-slate-200 px-3 py-2 space-y-2 shrink-0">
          <div className="flex items-center gap-1.5">
            <input
              type="text"
              value={findText}
              onChange={(e) => setFindText(e.target.value)}
              placeholder="Cari teks di dokumen..."
              className="flex-1 min-w-0 h-10 px-3 text-xs rounded-xl border border-slate-300"
            />
            <span className="text-[11px] font-bold text-slate-600 px-1.5 shrink-0">
              {findMatchCount} cocok
            </span>
            <button
              type="button"
              aria-label="Tutup pencarian"
              onClick={() => setShowFind(false)}
              className="w-9 h-9 rounded-lg text-slate-600 flex items-center justify-center"
            >
              <X className="w-4 h-4" aria-hidden="true" />
            </button>
          </div>
          {!readMode && (
            <div className="flex items-center gap-1.5">
              <input
                type="text"
                value={replaceText}
                onChange={(e) => setReplaceText(e.target.value)}
                placeholder="Ganti dengan..."
                className="flex-1 min-w-0 h-10 px-3 text-xs rounded-xl border border-slate-300"
              />
              <button
                type="button"
                disabled={findMatchCount === 0}
                onClick={handleReplaceOne}
                className="h-10 px-3 rounded-xl bg-slate-800 text-white text-xs font-bold disabled:opacity-35"
              >
                Ganti
              </button>
              <button
                type="button"
                disabled={findMatchCount === 0}
                onClick={handleReplaceAll}
                className="h-10 px-3 rounded-xl bg-blue-700 text-white text-xs font-bold disabled:opacity-35"
              >
                Semua
              </button>
            </div>
          )}
        </div>
      )}

      {/* Zoom & Status Bar */}
      <div className="no-print bg-white border-b border-slate-200 px-3 py-1.5 flex items-center justify-between gap-2 text-xs text-slate-700 shrink-0">
        <div className="flex items-center gap-2 min-w-0">
          <span className="font-semibold text-blue-800 bg-blue-50 border border-blue-200 px-2 py-0.5 rounded-md shrink-0">
            {totalPages} hal
          </span>
          <span className="truncate text-slate-600">
            {stats.words} kata
          </span>
        </div>
        <ZoomControls zoom={activeZoom} min={35} max={200} step={10} onChange={handleZoomChange} />
      </div>

      {/* Document Page Canvas */}
      <main
        ref={scrollContainerRef}
        className={`flex-1 overflow-auto ${usingRichPreview || pageView ? 'bg-slate-300 p-3 sm:p-6' : 'bg-white p-2 sm:p-4'}`}
      >
        {usingRichPreview ? (
          <div className="w-full min-h-full relative">
            {previewLoading && (
              <div className="py-12 flex items-center justify-center gap-2 text-xs font-semibold text-slate-700">
                <div className="w-4 h-4 border-2 border-blue-700 border-t-transparent rounded-full animate-spin" />
                <span>Menyiapkan tata letak halaman Word...</span>
              </div>
            )}
            <div ref={previewStyleRef} className="hidden" />
            <div
              ref={previewBodyRef}
              className="docx-preview-host"
              style={{ zoom: previewZoom / 100 }}
            />
          </div>
        ) : (
          <div
            ref={paperRef}
            className={
              pageView
                ? 'word-paper-container max-w-3xl mx-auto min-h-[82vh] px-5 py-6 sm:px-10 sm:py-10'
                : 'max-w-3xl mx-auto bg-white min-h-[75vh] px-3 py-4 sm:px-8 sm:py-6'
            }
            style={{ zoom: zoom / 100 }}
          >
            {pageView && (
              <div className="no-print flex items-center justify-between text-[10px] font-semibold text-slate-500 pb-3 mb-3 border-b border-slate-100 select-none">
                <span>Halaman 1</span>
                <span>{fontFamily === 'sans' ? 'Sans' : 'Serif'}</span>
              </div>
            )}

            <EditorContent
              editor={editor}
              className={`word-prose ${fontFamily === 'serif' ? 'word-prose-serif' : 'word-prose-sans'}`}
            />

            {/* Proportional A4 page guides for long documents without explicit Word page breaks */}
            {pageView &&
              autoPageBreakOffsets.map((offsetY, idx) => (
                <div
                  key={offsetY}
                  aria-hidden="true"
                  style={{ top: `${offsetY}px` }}
                  className="no-print pointer-events-none absolute left-0 right-0 z-10 border-t-2 border-dashed border-slate-400/80"
                >
                  <span className="absolute right-2 -top-2.5 bg-slate-100/95 text-slate-700 border border-slate-300 rounded-full px-2 py-0.5 text-[10px] font-bold leading-none shadow-2xs">
                    Halaman {idx + 2}
                  </span>
                </div>
              ))}
          </div>
        )}
      </main>

      {/* Hidden Image Input */}
      <input
        ref={imgInputRef}
        type="file"
        accept="image/*"
        className="hidden"
        onChange={handleInsertImage}
      />

      {/* Contextual Table Sub-Bar */}
      {!readMode && isInTable && editor && (
        <div className="no-print bg-blue-50 border-t border-blue-200 px-2 py-1.5 flex items-center gap-1.5 overflow-x-auto no-scrollbar shrink-0 text-xs">
          <span className="font-bold text-blue-700 px-1.5 shrink-0">Tabel:</span>
          <button
            type="button"
            onClick={() => editor.chain().focus().addRowAfter().run()}
            className="px-2.5 py-1 rounded-lg bg-white border border-blue-200 text-blue-800 font-medium shrink-0 flex items-center gap-1"
          >
            <Plus className="w-3 h-3" /> Baris
          </button>
          <button
            type="button"
            onClick={() => editor.chain().focus().addColumnAfter().run()}
            className="px-2.5 py-1 rounded-lg bg-white border border-blue-200 text-blue-800 font-medium shrink-0 flex items-center gap-1"
          >
            <Plus className="w-3 h-3" /> Kolom
          </button>
          <button
            type="button"
            onClick={() => editor.chain().focus().deleteRow().run()}
            className="px-2.5 py-1 rounded-lg bg-white border border-slate-200 text-slate-700 shrink-0"
          >
            Hapus Baris
          </button>
          <button
            type="button"
            onClick={() => editor.chain().focus().deleteColumn().run()}
            className="px-2.5 py-1 rounded-lg bg-white border border-slate-200 text-slate-700 shrink-0"
          >
            Hapus Kolom
          </button>
          <button
            type="button"
            onClick={() => editor.chain().focus().deleteTable().run()}
            className="px-2.5 py-1 rounded-lg bg-red-50 border border-red-200 text-red-600 shrink-0 flex items-center gap-1"
          >
            <Trash2 className="w-3 h-3" /> Hapus Tabel
          </button>
        </div>
      )}

      {/* Color Picker Popover Strip */}
      {!readMode && showColors && editor && (
        <div className="no-print bg-white border-t border-slate-200 px-3 py-2 flex items-center gap-2 shrink-0">
          <span className="text-xs font-semibold text-slate-500">Warna Teks:</span>
          {TEXT_COLORS.map((hex) => (
            <button
              key={hex}
              type="button"
              onClick={() => {
                editor.chain().focus().setColor(hex).run();
                setShowColors(false);
              }}
              className="w-7 h-7 rounded-full border-2 border-white shadow ring-1 ring-slate-300"
              style={{ backgroundColor: hex }}
            />
          ))}
        </div>
      )}

      {/* Bottom Mobile Formatting Toolbar */}
      {!readMode && editor && (
        <div className="no-print bg-white border-t border-slate-200 px-2 py-1.5 flex items-center gap-1 overflow-x-auto no-scrollbar shrink-0">
          <ToolbarBtn
            onClick={() => editor.chain().focus().undo().run()}
            disabled={!editor.can().undo()}
            label="Undo"
          >
            <Undo2 className="w-4 h-4" />
          </ToolbarBtn>
          <ToolbarBtn
            onClick={() => editor.chain().focus().redo().run()}
            disabled={!editor.can().redo()}
            label="Redo"
          >
            <Redo2 className="w-4 h-4" />
          </ToolbarBtn>

          <Divider />

          <ToolbarBtn
            active={editor.isActive('heading', { level: 1 })}
            onClick={() => editor.chain().focus().toggleHeading({ level: 1 }).run()}
            label="H1"
          >
            <span className="text-xs font-bold">H1</span>
          </ToolbarBtn>
          <ToolbarBtn
            active={editor.isActive('heading', { level: 2 })}
            onClick={() => editor.chain().focus().toggleHeading({ level: 2 }).run()}
            label="H2"
          >
            <span className="text-xs font-bold">H2</span>
          </ToolbarBtn>

          <Divider />

          <ToolbarBtn
            active={editor.isActive('bold')}
            onClick={() => editor.chain().focus().toggleBold().run()}
            label="Bold"
          >
            <Bold className="w-4 h-4" />
          </ToolbarBtn>
          <ToolbarBtn
            active={editor.isActive('italic')}
            onClick={() => editor.chain().focus().toggleItalic().run()}
            label="Italic"
          >
            <Italic className="w-4 h-4" />
          </ToolbarBtn>
          <ToolbarBtn
            active={editor.isActive('underline')}
            onClick={() => editor.chain().focus().toggleUnderline().run()}
            label="Underline"
          >
            <UnderlineIcon className="w-4 h-4" />
          </ToolbarBtn>
          <ToolbarBtn
            active={editor.isActive('strike')}
            onClick={() => editor.chain().focus().toggleStrike().run()}
            label="Strike"
          >
            <Strikethrough className="w-4 h-4" />
          </ToolbarBtn>
          <ToolbarBtn
            active={showColors}
            onClick={() => setShowColors((v) => !v)}
            label="Warna"
          >
            <span className="text-xs font-extrabold underline decoration-2 decoration-blue-600">A</span>
          </ToolbarBtn>
          <ToolbarBtn
            active={editor.isActive('highlight')}
            onClick={() => editor.chain().focus().toggleHighlight({ color: '#fef08a' }).run()}
            label="Highlight"
          >
            <Highlighter className="w-4 h-4" />
          </ToolbarBtn>

          <Divider />

          <ToolbarBtn
            active={editor.isActive({ textAlign: 'left' })}
            onClick={() => editor.chain().focus().setTextAlign('left').run()}
            label="Rata Kiri"
          >
            <AlignLeft className="w-4 h-4" />
          </ToolbarBtn>
          <ToolbarBtn
            active={editor.isActive({ textAlign: 'center' })}
            onClick={() => editor.chain().focus().setTextAlign('center').run()}
            label="Rata Tengah"
          >
            <AlignCenter className="w-4 h-4" />
          </ToolbarBtn>
          <ToolbarBtn
            active={editor.isActive({ textAlign: 'right' })}
            onClick={() => editor.chain().focus().setTextAlign('right').run()}
            label="Rata Kanan"
          >
            <AlignRight className="w-4 h-4" />
          </ToolbarBtn>

          <Divider />

          <ToolbarBtn
            active={editor.isActive('bulletList')}
            onClick={() => editor.chain().focus().toggleBulletList().run()}
            label="Bullet"
          >
            <List className="w-4 h-4" />
          </ToolbarBtn>
          <ToolbarBtn
            active={editor.isActive('orderedList')}
            onClick={() => editor.chain().focus().toggleOrderedList().run()}
            label="Number"
          >
            <ListOrdered className="w-4 h-4" />
          </ToolbarBtn>
          <ToolbarBtn
            active={editor.isActive('blockquote')}
            onClick={() => editor.chain().focus().toggleBlockquote().run()}
            label="Quote"
          >
            <Quote className="w-4 h-4" />
          </ToolbarBtn>

          <Divider />

          <ToolbarBtn
            onClick={() => editor.chain().focus().insertTable({ rows: 3, cols: 3, withHeaderRow: true }).run()}
            label="Tabel"
          >
            <TableIcon className="w-4 h-4" />
          </ToolbarBtn>
          <ToolbarBtn
            onClick={() => imgInputRef.current?.click()}
            label="Gambar"
          >
            <ImagePlus className="w-4 h-4" />
          </ToolbarBtn>
          <ToolbarBtn
            onClick={() => editor.chain().focus().setPageBreak().run()}
            label="Halaman Baru"
          >
            <SeparatorHorizontal className="w-4 h-4" />
          </ToolbarBtn>
        </div>
      )}
    </div>
  );
};

const Divider: React.FC = () => <div className="w-px h-5 bg-slate-200 mx-0.5 shrink-0" />;

const ToolbarBtn: React.FC<{
  active?: boolean;
  disabled?: boolean;
  onClick: () => void;
  label: string;
  children: React.ReactNode;
}> = ({ active, disabled, onClick, label, children }) => (
  <button
    type="button"
    title={label}
    aria-label={label}
    disabled={disabled}
    onClick={onClick}
    className={`w-11 h-11 rounded-xl flex items-center justify-center shrink-0 transition ${
      active
        ? 'bg-blue-100 text-blue-800'
        : 'text-slate-700 active:bg-slate-100'
    } disabled:opacity-35`}
  >
    {children}
  </button>
);
