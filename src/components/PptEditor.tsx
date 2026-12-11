import React, { useEffect, useRef, useState } from 'react';
import {
  ArrowLeft,
  Save,
  Play,
  Eye,
  Pencil,
  MoreVertical,
  Type,
  Square,
  Circle,
  ImagePlus,
  Trash2,
  Copy,
  Plus,
  Bold,
  Italic,
  AlignLeft,
  AlignCenter,
  AlignRight,
  ChevronLeft,
  ChevronRight,
  X,
  Download,
  Share2,
  Printer,
  StickyNote,
  Palette,
  FileDown,
  Search,
} from 'lucide-react';
import { OpenedDocument, PresentationModel, SlideData, SlideElement } from '../types/office';
import { uid } from '../utils/fileHelpers';
import { setSystemBarColors } from '../bridge/nativeBridge';
import { usePinchZoom, ZoomControls } from '../utils/usePinchZoom';

interface PptEditorProps {
  doc: OpenedDocument;
  onChangePresentation: (pres: PresentationModel) => void;
  onRename: (name: string) => void;
  onBack: () => void;
  onSaveLocal: () => Promise<void>;
  onExportDevice: () => Promise<void>;
  onExportPdf: () => Promise<void>;
  onShare: () => Promise<void>;
  onPrint: () => void;
  saving: boolean;
}

const SLIDE_BG_PRESETS = ['#FFFFFF', '#F8FAFC', '#0F172A', '#1E3A8A', '#064E3B', '#7C2D12', '#FEF3C7'];
const ELEMENT_COLORS = ['#0F172A', '#FFFFFF', '#2563EB', '#EA580C', '#059669', '#DC2626', '#FACC15'];

export const PptEditor: React.FC<PptEditorProps> = ({
  doc,
  onChangePresentation,
  onRename,
  onBack,
  onSaveLocal,
  onExportDevice,
  onExportPdf,
  onShare,
  onPrint,
  saving,
}) => {
  const pres = doc.presentation!;
  const activeSlide = pres.slides[pres.activeSlideIndex] || pres.slides[0];

  const [readMode, setReadMode] = useState(false);
  const [zoom, setZoom] = useState(100);
  const [presenting, setPresenting] = useState(false);
  const [selectedElId, setSelectedElId] = useState<string | null>(null);
  const [editingTextElId, setEditingTextElId] = useState<string | null>(null);
  const [showMenu, setShowMenu] = useState(false);
  const [showBgPicker, setShowBgPicker] = useState(false);
  const [showColorPicker, setShowColorPicker] = useState<'none' | 'text' | 'fill'>('none');
  const [showNotes, setShowNotes] = useState(false);
  const [showFind, setShowFind] = useState(false);
  const [findQuery, setFindQuery] = useState('');
  const [replaceQuery, setReplaceQuery] = useState('');
  const [matchCursor, setMatchCursor] = useState(0);
  const [editingTitle, setEditingTitle] = useState(false);
  const [titleDraft, setTitleDraft] = useState(doc.name);
  const [canvasWidth, setCanvasWidth] = useState(360);

  const canvasRef = useRef<HTMLDivElement | null>(null);
  const stageRef = useRef<HTMLElement | null>(null);
  const presentStageRef = useRef<HTMLDivElement | null>(null);
  const imgInputRef = useRef<HTMLInputElement | null>(null);

  usePinchZoom({ ref: stageRef, zoom, setZoom, min: 50, max: 200 });
  usePinchZoom({ ref: presentStageRef, zoom, setZoom, min: 50, max: 200 });
  const dragStateRef = useRef<{
    mode: 'move' | 'resize';
    elId: string;
    startClientX: number;
    startClientY: number;
    origX: number;
    origY: number;
    origW: number;
    origH: number;
  } | null>(null);
  const touchSwipeXRef = useRef<number | null>(null);

  useEffect(() => {
    setTitleDraft(doc.name);
  }, [doc.name]);

  useEffect(() => {
    if (presenting) {
      setSystemBarColors('#020617', '#020617', false);
    } else {
      setSystemBarColors('#C2410C', '#E2E8F0', true);
    }
  }, [presenting]);

  useEffect(() => {
    const el = canvasRef.current;
    if (!el) return;
    const ro = new ResizeObserver((entries) => {
      for (const entry of entries) {
        setCanvasWidth(entry.contentRect.width || 360);
      }
    });
    ro.observe(el);
    return () => ro.disconnect();
  }, [presenting]);

  const selectedEl = activeSlide.elements.find((e) => e.id === selectedElId) || null;
  const fontScale = canvasWidth / 960;

  const updateActiveSlide = (updater: (slide: SlideData) => SlideData) => {
    const nextSlides = pres.slides.map((s, idx) =>
      idx === pres.activeSlideIndex ? updater(s) : s
    );
    onChangePresentation({ ...pres, slides: nextSlides });
  };

  const updateElement = (elId: string, patch: Partial<SlideElement>) => {
    updateActiveSlide((slide) => ({
      ...slide,
      elements: slide.elements.map((el) => (el.id === elId ? { ...el, ...patch } : el)),
    }));
  };

  const addTextElement = () => {
    const isDark = ['#0F172A', '#1E3A8A', '#064E3B', '#7C2D12'].includes(activeSlide.background.toUpperCase());
    const el: SlideElement = {
      id: uid('el'),
      type: 'text',
      x: 14,
      y: 35,
      w: 72,
      h: 18,
      text: 'Ketuk untuk edit teks',
      fontSize: 22,
      bold: false,
      color: isDark ? '#FFFFFF' : '#0F172A',
      align: 'left',
    };
    updateActiveSlide((s) => ({ ...s, elements: [...s.elements, el] }));
    setSelectedElId(el.id);
    setEditingTextElId(el.id);
  };

  const addShapeElement = (shape: 'roundRect' | 'ellipse') => {
    const el: SlideElement = {
      id: uid('el'),
      type: 'shape',
      shape,
      x: 32,
      y: 32,
      w: 32,
      h: 28,
      bg: shape === 'ellipse' ? '#EA580C' : '#2563EB',
      text: 'Label',
      fontSize: 16,
      bold: true,
      color: '#FFFFFF',
      align: 'center',
    };
    updateActiveSlide((s) => ({ ...s, elements: [...s.elements, el] }));
    setSelectedElId(el.id);
  };

  const handleInsertImage = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = () => {
      const dataUrl = String(reader.result || '');
      if (!dataUrl) return;
      const el: SlideElement = {
        id: uid('img'),
        type: 'image',
        x: 22,
        y: 20,
        w: 52,
        h: 52,
        imageData: dataUrl,
      };
      updateActiveSlide((s) => ({ ...s, elements: [...s.elements, el] }));
      setSelectedElId(el.id);
    };
    reader.readAsDataURL(file);
    e.target.value = '';
  };

  const deleteSelectedElement = () => {
    if (!selectedElId) return;
    updateActiveSlide((s) => ({
      ...s,
      elements: s.elements.filter((e) => e.id !== selectedElId),
    }));
    setSelectedElId(null);
    setEditingTextElId(null);
  };

  const addSlide = () => {
    const newSlide: SlideData = {
      id: uid('slide'),
      background: '#FFFFFF',
      elements: [
        {
          id: uid('el'),
          type: 'text',
          x: 8,
          y: 12,
          w: 84,
          h: 15,
          text: `Judul Slide ${pres.slides.length + 1}`,
          fontSize: 28,
          bold: true,
          color: '#0F172A',
          align: 'left',
        },
        {
          id: uid('el'),
          type: 'text',
          x: 8,
          y: 32,
          w: 84,
          h: 48,
          text: '• Poin pertama\n• Poin kedua\n• Poin ketiga',
          fontSize: 18,
          color: '#334155',
          align: 'left',
        },
      ],
    };
    const nextSlides = [...pres.slides];
    nextSlides.splice(pres.activeSlideIndex + 1, 0, newSlide);
    onChangePresentation({
      slides: nextSlides,
      activeSlideIndex: pres.activeSlideIndex + 1,
    });
    setSelectedElId(null);
  };

  const duplicateSlide = () => {
    const copy: SlideData = {
      ...activeSlide,
      id: uid('slide'),
      elements: activeSlide.elements.map((e) => ({ ...e, id: uid('el') })),
    };
    const nextSlides = [...pres.slides];
    nextSlides.splice(pres.activeSlideIndex + 1, 0, copy);
    onChangePresentation({
      slides: nextSlides,
      activeSlideIndex: pres.activeSlideIndex + 1,
    });
  };

  const deleteSlide = () => {
    if (pres.slides.length <= 1) return;
    const nextSlides = pres.slides.filter((_, idx) => idx !== pres.activeSlideIndex);
    onChangePresentation({
      slides: nextSlides,
      activeSlideIndex: Math.max(0, pres.activeSlideIndex - 1),
    });
    setSelectedElId(null);
  };

  const startPointerDrag = (
    e: React.PointerEvent,
    el: SlideElement,
    mode: 'move' | 'resize'
  ) => {
    if (readMode || editingTextElId === el.id) return;
    e.stopPropagation();
    (e.currentTarget as HTMLElement).setPointerCapture(e.pointerId);
    setSelectedElId(el.id);
    dragStateRef.current = {
      mode,
      elId: el.id,
      startClientX: e.clientX,
      startClientY: e.clientY,
      origX: el.x,
      origY: el.y,
      origW: el.w,
      origH: el.h,
    };
  };

  const handlePointerMove = (e: React.PointerEvent) => {
    const drag = dragStateRef.current;
    const rect = canvasRef.current?.getBoundingClientRect();
    if (!drag || !rect) return;
    const dxPct = ((e.clientX - drag.startClientX) / rect.width) * 100;
    const dyPct = ((e.clientY - drag.startClientY) / rect.height) * 100;

    if (drag.mode === 'move') {
      updateElement(drag.elId, {
        x: Math.max(0, Math.min(95, Number((drag.origX + dxPct).toFixed(1)))),
        y: Math.max(0, Math.min(95, Number((drag.origY + dyPct).toFixed(1)))),
      });
    } else {
      updateElement(drag.elId, {
        w: Math.max(8, Math.min(100 - drag.origX, Number((drag.origW + dxPct).toFixed(1)))),
        h: Math.max(6, Math.min(100 - drag.origY, Number((drag.origH + dyPct).toFixed(1)))),
      });
    }
  };

  const endPointerDrag = () => {
    dragStateRef.current = null;
  };

  const commitTitle = () => {
    setEditingTitle(false);
    if (titleDraft.trim() && titleDraft.trim() !== doc.name) {
      onRename(titleDraft.trim());
    } else {
      setTitleDraft(doc.name);
    }
  };

  const goSlide = (delta: number) => {
    const next = Math.max(0, Math.min(pres.slides.length - 1, pres.activeSlideIndex + delta));
    onChangePresentation({ ...pres, activeSlideIndex: next });
    setSelectedElId(null);
    setEditingTextElId(null);
  };

  const pptMatches = React.useMemo(() => {
    const q = findQuery.trim().toLowerCase();
    if (!q) return [] as { slideIdx: number; elId: string }[];
    const res: { slideIdx: number; elId: string }[] = [];
    pres.slides.forEach((s, slideIdx) => {
      s.elements.forEach((el) => {
        if (el.text && el.text.toLowerCase().includes(q)) {
          res.push({ slideIdx, elId: el.id });
        }
      });
    });
    return res;
  }, [findQuery, pres.slides]);

  const jumpPptMatch = (idx: number) => {
    if (pptMatches.length === 0) return;
    const safe = ((idx % pptMatches.length) + pptMatches.length) % pptMatches.length;
    setMatchCursor(safe);
    const target = pptMatches[safe];
    onChangePresentation({ ...pres, activeSlideIndex: target.slideIdx });
    setSelectedElId(target.elId);
    setEditingTextElId(null);
  };

  const replaceCurrentPptMatch = () => {
    if (readMode || !findQuery.trim() || pptMatches.length === 0) return;
    const target = pptMatches[matchCursor % pptMatches.length];
    const escaped = findQuery.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const nextSlides = pres.slides.map((s, sIdx) =>
      sIdx !== target.slideIdx
        ? s
        : {
            ...s,
            elements: s.elements.map((el) =>
              el.id !== target.elId || !el.text
                ? el
                : { ...el, text: el.text.replace(new RegExp(escaped, 'i'), replaceQuery) }
            ),
          }
    );
    onChangePresentation({ ...pres, slides: nextSlides, activeSlideIndex: target.slideIdx });
  };

  const replaceAllPptMatches = () => {
    if (readMode || !findQuery.trim()) return;
    const escaped = findQuery.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const regex = new RegExp(escaped, 'gi');
    const nextSlides = pres.slides.map((s) => ({
      ...s,
      elements: s.elements.map((el) =>
        el.text ? { ...el, text: el.text.replace(regex, replaceQuery) } : el
      ),
    }));
    onChangePresentation({ ...pres, slides: nextSlides });
    setMatchCursor(0);
  };

  const renderSlideElement = (el: SlideElement, scale: number, interactive: boolean) => {
    const isSelected = interactive && selectedElId === el.id;
    const isEditingText = interactive && editingTextElId === el.id;
    const radiusClass =
      el.type === 'shape'
        ? el.shape === 'ellipse'
          ? 'rounded-full'
          : el.shape === 'roundRect'
            ? 'rounded-xl'
            : ''
        : 'rounded-md';

    const alignClass =
      el.align === 'center'
        ? 'text-center justify-center'
        : el.align === 'right'
          ? 'text-right justify-end'
          : 'text-left justify-start';

    return (
      <div
        key={el.id}
        onPointerDown={interactive ? (e) => startPointerDrag(e, el, 'move') : undefined}
        onDoubleClick={
          interactive && el.type !== 'image' && !readMode
            ? (e) => {
                e.stopPropagation();
                setSelectedElId(el.id);
                setEditingTextElId(el.id);
              }
            : undefined
        }
        style={{
          left: `${el.x}%`,
          top: `${el.y}%`,
          width: `${el.w}%`,
          height: `${el.h}%`,
          backgroundColor: el.bg || 'transparent',
          border: el.borderColor ? `1.5px solid ${el.borderColor}` : undefined,
          color: el.color || '#0F172A',
          fontSize: `${Math.max(7, (el.fontSize || 18) * scale)}px`,
          fontWeight: el.bold ? 700 : 400,
          fontStyle: el.italic ? 'italic' : 'normal',
          touchAction: interactive ? 'none' : 'auto',
        }}
        className={`absolute overflow-hidden ${radiusClass} ${
          isSelected ? 'ring-2 ring-orange-500 ring-offset-1 z-20' : 'z-10'
        }`}
      >
        {el.type === 'image' && el.imageData ? (
          <img
            src={el.imageData}
            alt=""
            draggable={false}
            className="w-full h-full object-contain pointer-events-none"
          />
        ) : isEditingText ? (
          <textarea
            value={el.text || ''}
            onChange={(e) => updateElement(el.id, { text: e.target.value })}
            onBlur={() => setEditingTextElId(null)}
            autoFocus
            className="w-full h-full bg-white/90 text-slate-900 p-1 resize-none focus:outline-none leading-snug"
            style={{
              fontSize: 'inherit',
              fontWeight: 'inherit',
              fontStyle: 'inherit',
              textAlign: el.align || 'left',
            }}
          />
        ) : (
          <div
            className={`w-full h-full flex ${el.type === 'shape' ? 'items-center' : 'items-start'} ${alignClass} p-1 whitespace-pre-wrap leading-snug break-words select-none`}
          >
            {el.text}
          </div>
        )}

        {/* Resize Handle */}
        {isSelected && !readMode && !isEditingText && (
          <div
            onPointerDown={(e) => startPointerDrag(e, el, 'resize')}
            className="absolute right-0 bottom-0 w-5 h-5 bg-orange-600 rounded-tl-lg flex items-center justify-center cursor-nwse-resize"
          >
            <div className="w-2 h-2 border-r-2 border-b-2 border-white" />
          </div>
        )}
      </div>
    );
  };

  // Fullscreen Presenter Mode
  if (presenting) {
    return (
      <div
        className="fixed inset-0 z-50 bg-slate-950 flex flex-col justify-between select-none"
        onTouchStart={(e) => {
          if (e.touches.length === 1 && zoom <= 105) {
            touchSwipeXRef.current = e.touches[0]?.clientX ?? null;
          } else {
            touchSwipeXRef.current = null;
          }
        }}
        onTouchEnd={(e) => {
          if (touchSwipeXRef.current === null || e.touches.length > 0) return;
          const dx = (e.changedTouches[0]?.clientX ?? 0) - touchSwipeXRef.current;
          if (dx < -55) goSlide(1);
          else if (dx > 55) goSlide(-1);
          touchSwipeXRef.current = null;
        }}
      >
        <div className="flex items-center justify-between px-4 py-3 text-white/90">
          <span className="text-xs font-semibold">
            Slide {pres.activeSlideIndex + 1} / {pres.slides.length}
          </span>
          <div className="flex items-center gap-2">
            <ZoomControls zoom={zoom} min={50} max={200} step={15} onChange={setZoom} dark />
            <button
              type="button"
              onClick={() => setPresenting(false)}
              className="p-2 rounded-full bg-white/15 active:bg-white/25 text-white"
            >
              <X className="w-5 h-5" />
            </button>
          </div>
        </div>

        <div ref={presentStageRef} className="flex-1 overflow-auto flex items-center justify-center p-2">
          <div
            ref={canvasRef}
            style={{
              backgroundColor: activeSlide.background || '#FFFFFF',
              width: `${zoom}%`,
            }}
            className="max-w-none shrink-0 aspect-video relative overflow-hidden rounded-lg shadow-2xl"
          >
            {activeSlide.elements.map((el) => renderSlideElement(el, fontScale, false))}
          </div>
        </div>

        {activeSlide.notes && (
          <div className="px-4 py-2 bg-white/10 text-slate-200 text-xs text-center truncate">
            Catatan: {activeSlide.notes}
          </div>
        )}

        <div className="flex items-center justify-center gap-6 px-4 py-4 text-white">
          <button
            type="button"
            disabled={pres.activeSlideIndex === 0}
            onClick={() => goSlide(-1)}
            className="px-5 py-2.5 rounded-full bg-white/15 active:bg-white/25 disabled:opacity-30 flex items-center gap-1 text-sm font-semibold"
          >
            <ChevronLeft className="w-4 h-4" /> Sebelumnya
          </button>
          <button
            type="button"
            disabled={pres.activeSlideIndex >= pres.slides.length - 1}
            onClick={() => goSlide(1)}
            className="px-5 py-2.5 rounded-full bg-orange-600 active:bg-orange-700 disabled:opacity-30 flex items-center gap-1 text-sm font-semibold"
          >
            Berikutnya <ChevronRight className="w-4 h-4" />
          </button>
        </div>
      </div>
    );
  }

  return (
    <div className="flex flex-col h-full bg-slate-100">
      {/* Top Bar */}
      <header className="no-print bg-orange-700 text-white px-2 py-1.5 flex items-center gap-1.5 shadow-sm shrink-0">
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
              className="w-full bg-orange-700 text-white text-sm font-semibold px-2 py-1 rounded-lg border border-orange-300 focus:outline-none"
            />
          ) : (
            <button type="button" onClick={() => setEditingTitle(true)} className="text-left w-full truncate">
              <p className="text-sm font-bold truncate leading-tight">
                {doc.name}
                {doc.dirty ? ' *' : ''}
              </p>
              <p className="text-[11px] text-orange-100 leading-tight">
                Slide {pres.activeSlideIndex + 1}/{pres.slides.length} • {readMode ? 'Mode Baca' : 'Mode Edit'}
              </p>
            </button>
          )}
        </div>

        <button
          type="button"
          onClick={() => setShowFind((v) => !v)}
          aria-label="Cari dan Ganti"
          className={`w-10 h-10 rounded-xl flex items-center justify-center shrink-0 ${
            showFind ? 'bg-white text-orange-800' : 'bg-white/15 active:bg-white/25'
          }`}
        >
          <Search className="w-4 h-4" aria-hidden="true" />
        </button>

        <button
          type="button"
          onClick={() => setPresenting(true)}
          aria-label="Presentasi"
          className="p-2 rounded-xl bg-white/20 active:bg-white/30 shrink-0"
        >
          <Play className="w-4 h-4 fill-white" />
        </button>

        <button
          type="button"
          onClick={() => {
            setReadMode((v) => !v);
            setSelectedElId(null);
            setEditingTextElId(null);
          }}
          className="p-2 rounded-xl bg-white/15 active:bg-white/25 shrink-0"
          title={readMode ? 'Edit' : 'Baca'}
        >
          {readMode ? <Pencil className="w-4 h-4" /> : <Eye className="w-4 h-4" />}
        </button>

        <button
          type="button"
          onClick={onSaveLocal}
          disabled={saving}
          aria-label="Simpan"
          className="p-2 rounded-xl bg-white/15 active:bg-white/25 shrink-0 disabled:opacity-50"
        >
          <Save className="w-4 h-4" />
        </button>

        <button
          type="button"
          onClick={() => setShowMenu((v) => !v)}
          aria-label="Opsi lainnya"
          className="p-2 rounded-xl active:bg-white/15 shrink-0"
        >
          <MoreVertical className="w-5 h-5" />
        </button>
      </header>

      {/* Dropdown Menu */}
      {showMenu && (
        <div className="no-print fixed inset-0 z-40" onClick={() => setShowMenu(false)}>
          <div
            className="absolute right-3 top-14 w-56 bg-white rounded-2xl shadow-2xl border border-slate-200 py-1.5 z-50"
            onClick={(e) => e.stopPropagation()}
          >
            <button
              type="button"
              onClick={() => {
                setShowMenu(false);
                onExportDevice();
              }}
              className="w-full min-h-[44px] flex items-center gap-2.5 px-4 py-2.5 text-sm text-slate-800 active:bg-slate-100"
            >
              <Download className="w-4 h-4 text-orange-700" aria-hidden="true" />
              <span>Simpan sebagai .PPTX</span>
            </button>
            <button
              type="button"
              onClick={() => {
                setShowMenu(false);
                onExportPdf();
              }}
              className="w-full min-h-[44px] flex items-center gap-2.5 px-4 py-2.5 text-sm font-semibold text-slate-800 active:bg-slate-100"
            >
              <FileDown className="w-4 h-4 text-red-700" aria-hidden="true" />
              <span>Simpan sebagai PDF (.pdf)</span>
            </button>
            <button
              type="button"
              onClick={() => {
                setShowMenu(false);
                onShare();
              }}
              className="w-full flex items-center gap-2.5 px-4 py-2.5 text-sm text-slate-700 active:bg-slate-100"
            >
              <Share2 className="w-4 h-4 text-orange-600" />
              <span>Bagikan File</span>
            </button>
            <button
              type="button"
              onClick={() => {
                setShowMenu(false);
                onPrint();
              }}
              className="w-full flex items-center gap-2.5 px-4 py-2.5 text-sm text-slate-700 active:bg-slate-100"
            >
              <Printer className="w-4 h-4 text-orange-600" />
              <span>Cetak / Simpan PDF</span>
            </button>
            <button
              type="button"
              onClick={() => {
                setShowMenu(false);
                setShowNotes((v) => !v);
              }}
              className="w-full flex items-center gap-2.5 px-4 py-2.5 text-sm text-slate-700 active:bg-slate-100"
            >
              <StickyNote className="w-4 h-4 text-orange-600" />
              <span>{showNotes ? 'Tutup Catatan' : 'Catatan Pembicara'}</span>
            </button>
          </div>
        </div>
      )}

      {/* Find & Replace across all slides */}
      {showFind && (
        <div className="no-print bg-white border-b border-slate-200 px-3 py-2 space-y-2 shrink-0">
          <div className="flex items-center gap-1.5">
            <input
              type="text"
              value={findQuery}
              onChange={(e) => {
                setFindQuery(e.target.value);
                setMatchCursor(0);
              }}
              onKeyDown={(e) => {
                if (e.key === 'Enter') jumpPptMatch(matchCursor + 1);
              }}
              placeholder="Cari teks di semua slide..."
              className="flex-1 min-w-0 h-10 px-3 text-xs rounded-xl border border-slate-300"
            />
            <span className="text-[11px] font-bold text-slate-600 min-w-[42px] text-center">
              {pptMatches.length > 0 ? `${(matchCursor % pptMatches.length) + 1}/${pptMatches.length}` : '0/0'}
            </span>
            <button
              type="button"
              aria-label="Hasil sebelumnya"
              disabled={pptMatches.length === 0}
              onClick={() => jumpPptMatch(matchCursor - 1)}
              className="w-9 h-9 rounded-lg bg-slate-100 flex items-center justify-center disabled:opacity-35"
            >
              <ChevronLeft className="w-4 h-4" aria-hidden="true" />
            </button>
            <button
              type="button"
              aria-label="Hasil berikutnya"
              disabled={pptMatches.length === 0}
              onClick={() => jumpPptMatch(matchCursor + 1)}
              className="w-9 h-9 rounded-lg bg-slate-100 flex items-center justify-center disabled:opacity-35"
            >
              <ChevronRight className="w-4 h-4" aria-hidden="true" />
            </button>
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
                value={replaceQuery}
                onChange={(e) => setReplaceQuery(e.target.value)}
                placeholder="Ganti dengan..."
                className="flex-1 min-w-0 h-10 px-3 text-xs rounded-xl border border-slate-300"
              />
              <button
                type="button"
                disabled={pptMatches.length === 0}
                onClick={replaceCurrentPptMatch}
                className="h-10 px-3 rounded-xl bg-slate-800 text-white text-xs font-bold disabled:opacity-35"
              >
                Ganti
              </button>
              <button
                type="button"
                disabled={pptMatches.length === 0}
                onClick={replaceAllPptMatches}
                className="h-10 px-3 rounded-xl bg-orange-700 text-white text-xs font-bold disabled:opacity-35"
              >
                Semua
              </button>
            </div>
          )}
        </div>
      )}

      {/* Zoom Bar */}
      <div className="no-print bg-white border-b border-slate-200 px-3 py-1.5 flex items-center justify-between text-xs text-slate-600 shrink-0">
        <span>Slide {pres.activeSlideIndex + 1} dari {pres.slides.length}</span>
        <ZoomControls zoom={zoom} min={50} max={200} step={10} onChange={setZoom} />
      </div>

      {/* Main Slide Canvas Area */}
      <main
        ref={stageRef}
        className="flex-1 overflow-auto p-3"
        onClick={() => {
          setSelectedElId(null);
          setEditingTextElId(null);
        }}
      >
        <div className="min-h-full min-w-full flex flex-col items-center justify-center">
          <div
            ref={canvasRef}
            onPointerMove={handlePointerMove}
            onPointerUp={endPointerDrag}
            onPointerCancel={endPointerDrag}
            style={{
              backgroundColor: activeSlide.background || '#FFFFFF',
              width: `${zoom}%`,
              maxWidth: zoom <= 100 ? '42rem' : 'none',
            }}
            className="shrink-0 aspect-video relative overflow-hidden rounded-xl shadow-lg border border-slate-300"
          >
            {activeSlide.elements.map((el) => renderSlideElement(el, fontScale, true))}
          </div>

          {/* Slide quick hint */}
          {!readMode && (
            <p className="no-print text-[11px] text-slate-500 mt-2 text-center">
              {selectedEl
                ? 'Seret untuk pindah, tarik sudut kanan bawah untuk ubah ukuran, ketuk 2x untuk edit teks.'
                : 'Cubitan 2 jari atau tombol −/+ di atas untuk zoom out / zoom in.'}
            </p>
          )}

          {/* Optional Speaker Notes */}
          {showNotes && (
            <div
              className="no-print w-full max-w-2xl mt-3 bg-white rounded-xl border border-slate-200 p-2.5"
              onClick={(e) => e.stopPropagation()}
            >
              <label className="text-[11px] font-bold text-slate-500 uppercase">Catatan Pembicara</label>
              <textarea
                readOnly={readMode}
                value={activeSlide.notes || ''}
                onChange={(e) => updateActiveSlide((s) => ({ ...s, notes: e.target.value }))}
                rows={2}
                placeholder="Tulis catatan untuk slide ini..."
                className="w-full mt-1 text-xs text-slate-800 focus:outline-none resize-none"
              />
            </div>
          )}
        </div>
      </main>

      <input
        ref={imgInputRef}
        type="file"
        accept="image/*"
        className="hidden"
        onChange={handleInsertImage}
      />

      {/* Slide Background Swatches */}
      {!readMode && showBgPicker && (
        <div className="no-print bg-white border-t border-slate-200 px-3 py-2 flex items-center gap-2 shrink-0">
          <span className="text-xs font-semibold text-slate-500">Latar Slide:</span>
          {SLIDE_BG_PRESETS.map((hex) => (
            <button
              key={hex}
              type="button"
              onClick={() => {
                updateActiveSlide((s) => ({ ...s, background: hex }));
                setShowBgPicker(false);
              }}
              className="w-7 h-7 rounded-full border border-slate-300 shadow-2xs"
              style={{ backgroundColor: hex }}
            />
          ))}
        </div>
      )}

      {/* Element Color Swatches */}
      {!readMode && selectedEl && showColorPicker !== 'none' && (
        <div className="no-print bg-white border-t border-slate-200 px-3 py-2 flex items-center gap-2 shrink-0">
          <span className="text-xs font-semibold text-slate-500">
            {showColorPicker === 'text' ? 'Warna Teks:' : 'Warna Isi:'}
          </span>
          {showColorPicker === 'fill' && (
            <button
              type="button"
              onClick={() => {
                updateElement(selectedEl.id, { bg: undefined });
                setShowColorPicker('none');
              }}
              className="w-7 h-7 rounded-full border border-slate-300 text-[10px] font-bold"
            >
              ✕
            </button>
          )}
          {ELEMENT_COLORS.map((hex) => (
            <button
              key={hex}
              type="button"
              onClick={() => {
                if (showColorPicker === 'text') updateElement(selectedEl.id, { color: hex });
                else updateElement(selectedEl.id, { bg: hex });
                setShowColorPicker('none');
              }}
              className="w-7 h-7 rounded-full border border-slate-300 shadow-2xs"
              style={{ backgroundColor: hex }}
            />
          ))}
        </div>
      )}

      {/* Context Toolbar (Selected Element vs Insert Tools) */}
      {!readMode && (
        <div className="no-print bg-white border-t border-slate-200 px-2 py-1.5 flex items-center gap-1 overflow-x-auto no-scrollbar shrink-0">
          {selectedEl ? (
            <>
              {selectedEl.type !== 'image' && (
                <>
                  <PptBtn onClick={() => setEditingTextElId(selectedEl.id)}>
                    <span className="text-xs font-bold px-1">Edit</span>
                  </PptBtn>
                  <PptBtn
                    onClick={() =>
                      updateElement(selectedEl.id, { fontSize: Math.max(10, (selectedEl.fontSize || 18) - 2) })
                    }
                  >
                    <span className="text-xs font-bold">A-</span>
                  </PptBtn>
                  <PptBtn
                    onClick={() =>
                      updateElement(selectedEl.id, { fontSize: Math.min(64, (selectedEl.fontSize || 18) + 2) })
                    }
                  >
                    <span className="text-xs font-bold">A+</span>
                  </PptBtn>
                  <PptBtn
                    active={selectedEl.bold}
                    onClick={() => updateElement(selectedEl.id, { bold: !selectedEl.bold })}
                  >
                    <Bold className="w-4 h-4" />
                  </PptBtn>
                  <PptBtn
                    active={selectedEl.italic}
                    onClick={() => updateElement(selectedEl.id, { italic: !selectedEl.italic })}
                  >
                    <Italic className="w-4 h-4" />
                  </PptBtn>
                  <PptBtn
                    active={selectedEl.align === 'left'}
                    onClick={() => updateElement(selectedEl.id, { align: 'left' })}
                  >
                    <AlignLeft className="w-4 h-4" />
                  </PptBtn>
                  <PptBtn
                    active={selectedEl.align === 'center'}
                    onClick={() => updateElement(selectedEl.id, { align: 'center' })}
                  >
                    <AlignCenter className="w-4 h-4" />
                  </PptBtn>
                  <PptBtn
                    active={selectedEl.align === 'right'}
                    onClick={() => updateElement(selectedEl.id, { align: 'right' })}
                  >
                    <AlignRight className="w-4 h-4" />
                  </PptBtn>
                  <PptBtn
                    active={showColorPicker === 'text'}
                    onClick={() => setShowColorPicker((v) => (v === 'text' ? 'none' : 'text'))}
                  >
                    <span className="text-xs font-extrabold underline decoration-2 decoration-orange-600">A</span>
                  </PptBtn>
                  <PptBtn
                    active={showColorPicker === 'fill'}
                    onClick={() => setShowColorPicker((v) => (v === 'fill' ? 'none' : 'fill'))}
                  >
                    <Palette className="w-4 h-4" />
                  </PptBtn>
                </>
              )}
              <PptBtn onClick={deleteSelectedElement} danger>
                <Trash2 className="w-4 h-4" />
              </PptBtn>
            </>
          ) : (
            <>
              <PptAction icon={<Type className="w-4 h-4" />} label="Teks" onClick={addTextElement} />
              <PptAction
                icon={<Square className="w-4 h-4" />}
                label="Kotak"
                onClick={() => addShapeElement('roundRect')}
              />
              <PptAction
                icon={<Circle className="w-4 h-4" />}
                label="Bulat"
                onClick={() => addShapeElement('ellipse')}
              />
              <PptAction
                icon={<ImagePlus className="w-4 h-4" />}
                label="Gambar"
                onClick={() => imgInputRef.current?.click()}
              />
              <PptAction
                icon={<Palette className="w-4 h-4" />}
                label="Latar"
                onClick={() => setShowBgPicker((v) => !v)}
              />
              <PptAction icon={<Copy className="w-4 h-4" />} label="Duplikat" onClick={duplicateSlide} />
              {pres.slides.length > 1 && (
                <PptAction icon={<Trash2 className="w-4 h-4 text-red-600" />} label="Hapus" onClick={deleteSlide} />
              )}
            </>
          )}
        </div>
      )}

      {/* Bottom Slide Filmstrip */}
      <div className="no-print bg-slate-200/80 border-t border-slate-300 px-2.5 py-2 flex items-center gap-2 overflow-x-auto no-scrollbar shrink-0">
        {pres.slides.map((s, idx) => {
          const active = idx === pres.activeSlideIndex;
          return (
            <button
              key={s.id}
              type="button"
              onClick={() => {
                onChangePresentation({ ...pres, activeSlideIndex: idx });
                setSelectedElId(null);
                setEditingTextElId(null);
              }}
              style={{ backgroundColor: s.background || '#FFFFFF' }}
              className={`w-24 aspect-video rounded-lg relative overflow-hidden shrink-0 border-2 shadow-xs transition ${
                active ? 'border-orange-600 ring-2 ring-orange-300' : 'border-slate-300'
              }`}
            >
              {s.elements.map((el) => renderSlideElement(el, 96 / 960, false))}
              <span className="absolute bottom-0.5 right-1 px-1 rounded bg-black/60 text-[9px] font-bold text-white z-20">
                {idx + 1}
              </span>
            </button>
          );
        })}

        {!readMode && (
          <button
            type="button"
            onClick={addSlide}
            className="w-14 aspect-video rounded-lg border-2 border-dashed border-slate-400 text-slate-600 flex flex-col items-center justify-center shrink-0 active:bg-slate-300"
          >
            <Plus className="w-4 h-4" />
            <span className="text-[9px] font-bold">Slide</span>
          </button>
        )}
      </div>
    </div>
  );
};

const PptBtn: React.FC<{
  active?: boolean;
  danger?: boolean;
  onClick: () => void;
  children: React.ReactNode;
}> = ({ active, danger, onClick, children }) => (
  <button
    type="button"
    onClick={onClick}
    className={`h-11 min-w-[44px] px-2.5 rounded-xl flex items-center justify-center shrink-0 transition ${
      danger
        ? 'bg-red-50 text-red-700'
        : active
          ? 'bg-orange-100 text-orange-800'
          : 'text-slate-700 active:bg-slate-100'
    }`}
  >
    {children}
  </button>
);

const PptAction: React.FC<{
  icon: React.ReactNode;
  label: string;
  onClick: () => void;
}> = ({ icon, label, onClick }) => (
  <button
    type="button"
    onClick={onClick}
    className="min-h-[44px] flex items-center gap-1.5 px-3.5 py-2 rounded-xl bg-slate-100 active:bg-slate-200 text-slate-800 text-xs font-semibold shrink-0"
  >
    {icon}
    <span>{label}</span>
  </button>
);
