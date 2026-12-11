import React, { useEffect, useRef, useState } from 'react';
import {
  ArrowLeft,
  Save,
  Eye,
  Pencil,
  MoreVertical,
  Bold,
  Italic,
  Underline,
  AlignLeft,
  AlignCenter,
  AlignRight,
  Plus,
  Trash2,
  Check,
  X,
  Download,
  Share2,
  Printer,
  FileSpreadsheet,
  Eraser,
  Search,
  ArrowUpAZ,
  ArrowDownZA,
  ChevronUp,
  ChevronDown,
} from 'lucide-react';
import { CellStyle, OpenedDocument, SheetData, WorkbookModel } from '../types/office';
import { colIndexToLetter, parseCellKey, toCellKey, uid } from '../utils/fileHelpers';
import { evaluateCellValue, formatCellDisplay } from '../engines/excelFormula';
import { usePinchZoom, ZoomControls } from '../utils/usePinchZoom';

interface ExcelEditorProps {
  doc: OpenedDocument;
  onChangeWorkbook: (wb: WorkbookModel) => void;
  onRename: (name: string) => void;
  onBack: () => void;
  onSaveLocal: () => Promise<void>;
  onExportDevice: () => Promise<void>;
  onExportCsv: () => Promise<void>;
  onShare: () => Promise<void>;
  onPrint: () => void;
  saving: boolean;
}

const CELL_BG_COLORS = ['', '#FEF9C3', '#DCFCE7', '#DBEAFE', '#FEE2E2', '#F3E8FF', '#F1F5F9'];
const CELL_TEXT_COLORS = ['#0F172A', '#DC2626', '#166534', '#1D4ED8', '#9A3412', '#64748B'];
const QUICK_FORMULAS = ['=SUM(', '=AVERAGE(', '=IF(', '=MIN(', '=MAX(', '=COUNT('];

export const ExcelEditor: React.FC<ExcelEditorProps> = ({
  doc,
  onChangeWorkbook,
  onRename,
  onBack,
  onSaveLocal,
  onExportDevice,
  onExportCsv,
  onShare,
  onPrint,
  saving,
}) => {
  const workbook = doc.workbook!;
  const activeSheet = workbook.sheets[workbook.activeSheetIndex] || workbook.sheets[0];

  const [readMode, setReadMode] = useState(false);
  const [zoom, setZoom] = useState(100);
  const [selectedKey, setSelectedKey] = useState('A1');
  const gridContainerRef = useRef<HTMLDivElement | null>(null);

  usePinchZoom({ ref: gridContainerRef, zoom, setZoom, min: 40, max: 180 });
  const [formulaDraft, setFormulaDraft] = useState('');
  const [editingFormula, setEditingFormula] = useState(false);
  const [showMenu, setShowMenu] = useState(false);
  const [showColorBar, setShowColorBar] = useState<'none' | 'bg' | 'text'>('none');
  const [showFind, setShowFind] = useState(false);
  const [findQuery, setFindQuery] = useState('');
  const [replaceQuery, setReplaceQuery] = useState('');
  const [matchCursor, setMatchCursor] = useState(0);
  const [sortKeepHeader, setSortKeepHeader] = useState(true);
  const [editingTitle, setEditingTitle] = useState(false);
  const [titleDraft, setTitleDraft] = useState(doc.name);
  const [renamingSheetIdx, setRenamingSheetIdx] = useState<number | null>(null);
  const [sheetNameDraft, setSheetNameDraft] = useState('');

  useEffect(() => {
    setTitleDraft(doc.name);
  }, [doc.name]);

  const currentCell = activeSheet.cells[selectedKey];
  const currentStyle = currentCell?.style || {};

  useEffect(() => {
    setFormulaDraft(activeSheet.cells[selectedKey]?.raw ?? '');
    setEditingFormula(false);
  }, [selectedKey, workbook.activeSheetIndex, activeSheet.cells]);

  const updateActiveSheet = (updater: (sheet: SheetData) => SheetData) => {
    const nextSheets = workbook.sheets.map((s, idx) =>
      idx === workbook.activeSheetIndex ? updater(s) : s
    );
    onChangeWorkbook({ ...workbook, sheets: nextSheets });
  };

  const commitFormula = (valueToSave = formulaDraft) => {
    if (readMode) return;
    updateActiveSheet((sheet) => {
      const nextCells = { ...sheet.cells };
      const prev = nextCells[selectedKey];
      if (valueToSave === '' && (!prev?.style || Object.keys(prev.style).length === 0)) {
        delete nextCells[selectedKey];
      } else {
        nextCells[selectedKey] = {
          raw: valueToSave,
          style: prev?.style,
        };
      }
      return { ...sheet, cells: nextCells };
    });
    setEditingFormula(false);
  };

  const updateCellStyle = (patch: Partial<CellStyle>) => {
    if (readMode) return;
    updateActiveSheet((sheet) => {
      const nextCells = { ...sheet.cells };
      const prev = nextCells[selectedKey] || { raw: '' };
      const nextStyle: CellStyle = { ...(prev.style || {}), ...patch };
      if (!nextStyle.bg) delete nextStyle.bg;
      if (!nextStyle.color) delete nextStyle.color;
      nextCells[selectedKey] = { ...prev, style: nextStyle };
      return { ...sheet, cells: nextCells };
    });
  };

  const addRow = () => {
    updateActiveSheet((sheet) => ({ ...sheet, rowCount: sheet.rowCount + 10 }));
  };

  const addCol = () => {
    updateActiveSheet((sheet) => ({ ...sheet, colCount: sheet.colCount + 4 }));
  };

  const insertRowAtSelection = () => {
    const parsed = parseCellKey(selectedKey);
    if (!parsed) return;
    updateActiveSheet((sheet) => {
      const nextCells: typeof sheet.cells = {};
      for (const [k, v] of Object.entries(sheet.cells)) {
        const p = parseCellKey(k);
        if (!p) continue;
        if (p.row >= parsed.row) {
          nextCells[toCellKey(p.col, p.row + 1)] = v;
        } else {
          nextCells[k] = v;
        }
      }
      return { ...sheet, cells: nextCells, rowCount: sheet.rowCount + 1 };
    });
  };

  const deleteRowAtSelection = () => {
    const parsed = parseCellKey(selectedKey);
    if (!parsed) return;
    updateActiveSheet((sheet) => {
      const nextCells: typeof sheet.cells = {};
      for (const [k, v] of Object.entries(sheet.cells)) {
        const p = parseCellKey(k);
        if (!p || p.row === parsed.row) continue;
        if (p.row > parsed.row) {
          nextCells[toCellKey(p.col, p.row - 1)] = v;
        } else {
          nextCells[k] = v;
        }
      }
      return { ...sheet, cells: nextCells };
    });
  };

  const sortBySelectedColumn = (direction: 'asc' | 'desc') => {
    if (readMode) return;
    const parsedSel = parseCellKey(selectedKey);
    const sortCol = parsedSel ? parsedSel.col : 0;
    const startRow = sortKeepHeader ? 1 : 0;

    updateActiveSheet((sheet) => {
      let maxUsedRow = -1;
      let maxUsedCol = -1;
      for (const [k, v] of Object.entries(sheet.cells)) {
        if (!v.raw && (!v.style || Object.keys(v.style).length === 0)) continue;
        const p = parseCellKey(k);
        if (!p) continue;
        if (p.row > maxUsedRow) maxUsedRow = p.row;
        if (p.col > maxUsedCol) maxUsedCol = p.col;
      }
      if (maxUsedRow < startRow) return sheet;

      interface RowEntry {
        origRow: number;
        sortVal: string | number;
        empty: boolean;
        cells: Record<number, typeof sheet.cells[string]>;
      }

      const entries: RowEntry[] = [];
      for (let r = startRow; r <= maxUsedRow; r++) {
        const rowCells: Record<number, typeof sheet.cells[string]> = {};
        let rowHasContent = false;
        for (let c = 0; c <= maxUsedCol; c++) {
          const cell = sheet.cells[toCellKey(c, r)];
          if (cell && (cell.raw !== '' || (cell.style && Object.keys(cell.style).length > 0))) {
            rowCells[c] = cell;
            if (cell.raw !== '') rowHasContent = true;
          }
        }
        if (!rowHasContent) continue;

        const keyCell = evaluateCellValue(workbook, workbook.activeSheetIndex, toCellKey(sortCol, r));
        const strVal = String(keyCell ?? '').trim();
        const numVal = strVal !== '' && !Number.isNaN(Number(strVal)) ? Number(strVal) : null;
        entries.push({
          origRow: r,
          sortVal: numVal !== null ? numVal : strVal.toLowerCase(),
          empty: strVal === '',
          cells: rowCells,
        });
      }

      entries.sort((a, b) => {
        if (a.empty && b.empty) return 0;
        if (a.empty) return 1;
        if (b.empty) return -1;
        let cmp = 0;
        if (typeof a.sortVal === 'number' && typeof b.sortVal === 'number') {
          cmp = a.sortVal - b.sortVal;
        } else {
          cmp = String(a.sortVal).localeCompare(String(b.sortVal), 'id', { numeric: true });
        }
        return direction === 'asc' ? cmp : -cmp;
      });

      const nextCells: typeof sheet.cells = {};
      // Preserve header rows before startRow
      for (const [k, v] of Object.entries(sheet.cells)) {
        const p = parseCellKey(k);
        if (p && p.row < startRow) {
          nextCells[k] = v;
        }
      }
      // Write sorted rows cleanly
      entries.forEach((entry, idx) => {
        const targetRow = startRow + idx;
        for (const [colStr, cellData] of Object.entries(entry.cells)) {
          nextCells[toCellKey(Number(colStr), targetRow)] = cellData;
        }
      });

      return { ...sheet, cells: nextCells };
    });
  };

  const findMatches = React.useMemo(() => {
    const q = findQuery.trim().toLowerCase();
    if (!q) return [] as string[];
    const matched: { key: string; row: number; col: number }[] = [];
    for (const [k, cell] of Object.entries(activeSheet.cells)) {
      const p = parseCellKey(k);
      if (!p) continue;
      const rawLower = (cell.raw || '').toLowerCase();
      const dispLower = formatCellDisplay(
        evaluateCellValue(workbook, workbook.activeSheetIndex, k),
        cell.style
      ).toLowerCase();
      if (rawLower.includes(q) || dispLower.includes(q)) {
        matched.push({ key: k, row: p.row, col: p.col });
      }
    }
    matched.sort((a, b) => (a.row !== b.row ? a.row - b.row : a.col - b.col));
    return matched.map((m) => m.key);
  }, [findQuery, activeSheet.cells, workbook]);

  const jumpToMatch = (nextIdx: number) => {
    if (findMatches.length === 0) return;
    const safeIdx = ((nextIdx % findMatches.length) + findMatches.length) % findMatches.length;
    setMatchCursor(safeIdx);
    const key = findMatches[safeIdx];
    setSelectedKey(key);
    const cellEl = gridContainerRef.current?.querySelector(`[data-cell-key="${key}"]`);
    cellEl?.scrollIntoView({ block: 'center', inline: 'center', behavior: 'smooth' });
  };

  const replaceCurrentMatch = () => {
    if (readMode || !findQuery.trim()) return;
    const targetKey = findMatches.length > 0 ? findMatches[matchCursor % findMatches.length] : selectedKey;
    const cell = activeSheet.cells[targetKey];
    if (!cell) return;
    const escaped = findQuery.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const updatedRaw = cell.raw.replace(new RegExp(escaped, 'i'), replaceQuery);
    updateActiveSheet((sheet) => ({
      ...sheet,
      cells: {
        ...sheet.cells,
        [targetKey]: { ...cell, raw: updatedRaw },
      },
    }));
  };

  const replaceAllMatches = () => {
    if (readMode || !findQuery.trim()) return;
    const escaped = findQuery.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const regex = new RegExp(escaped, 'gi');
    updateActiveSheet((sheet) => {
      const nextCells = { ...sheet.cells };
      for (const [k, cell] of Object.entries(nextCells)) {
        if (regex.test(cell.raw)) {
          nextCells[k] = { ...cell, raw: cell.raw.replace(regex, replaceQuery) };
        }
      }
      return { ...sheet, cells: nextCells };
    });
    setMatchCursor(0);
  };

  const addSheet = () => {
    const newIndex = workbook.sheets.length;
    const newSheet: SheetData = {
      id: uid('sheet'),
      name: `Sheet${newIndex + 1}`,
      cells: {},
      colWidths: {},
      rowCount: 40,
      colCount: 14,
    };
    onChangeWorkbook({
      sheets: [...workbook.sheets, newSheet],
      activeSheetIndex: newIndex,
    });
    setSelectedKey('A1');
  };

  const deleteCurrentSheet = () => {
    if (workbook.sheets.length <= 1) return;
    const nextSheets = workbook.sheets.filter((_, idx) => idx !== workbook.activeSheetIndex);
    onChangeWorkbook({
      sheets: nextSheets,
      activeSheetIndex: Math.max(0, workbook.activeSheetIndex - 1),
    });
    setSelectedKey('A1');
  };

  const commitSheetRename = () => {
    if (renamingSheetIdx === null) return;
    const trimmed = sheetNameDraft.trim();
    if (trimmed) {
      const nextSheets = workbook.sheets.map((s, idx) =>
        idx === renamingSheetIdx ? { ...s, name: trimmed.slice(0, 31) } : s
      );
      onChangeWorkbook({ ...workbook, sheets: nextSheets });
    }
    setRenamingSheetIdx(null);
  };

  const commitTitle = () => {
    setEditingTitle(false);
    if (titleDraft.trim() && titleDraft.trim() !== doc.name) {
      onRename(titleDraft.trim());
    } else {
      setTitleDraft(doc.name);
    }
  };

  const cols = Array.from({ length: activeSheet.colCount }, (_, i) => i);
  const rows = Array.from({ length: activeSheet.rowCount }, (_, i) => i);

  return (
    <div className="flex flex-col h-full bg-slate-100">
      {/* Top Bar */}
      <header className="no-print bg-emerald-700 text-white px-2 py-1.5 flex items-center gap-1.5 shadow-sm shrink-0">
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
              className="w-full bg-emerald-700 text-white text-sm font-semibold px-2 py-1 rounded-lg border border-emerald-300 focus:outline-none"
            />
          ) : (
            <button type="button" onClick={() => setEditingTitle(true)} className="text-left w-full truncate">
              <p className="text-sm font-bold truncate leading-tight">
                {doc.name}
                {doc.dirty ? ' *' : ''}
              </p>
              <p className="text-[11px] text-emerald-100 leading-tight">
                Excel • {activeSheet.name} • {readMode ? 'Mode Baca' : 'Mode Edit'}
              </p>
            </button>
          )}
        </div>

        <button
          type="button"
          onClick={() => setShowFind((v) => !v)}
          aria-label="Cari dan Ganti"
          className={`w-10 h-10 rounded-xl flex items-center justify-center shrink-0 ${
            showFind ? 'bg-white text-emerald-800' : 'bg-white/15 active:bg-white/25'
          }`}
        >
          <Search className="w-4 h-4" aria-hidden="true" />
        </button>

        <button
          type="button"
          onClick={() => setReadMode((v) => !v)}
          className="flex items-center gap-1 px-2.5 py-1.5 rounded-xl bg-white/15 active:bg-white/25 text-xs font-semibold shrink-0"
        >
          {readMode ? <Pencil className="w-3.5 h-3.5" /> : <Eye className="w-3.5 h-3.5" />}
          <span>{readMode ? 'Edit' : 'Baca'}</span>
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
              className="w-full flex items-center gap-2.5 px-4 py-2.5 text-sm text-slate-700 active:bg-slate-100"
            >
              <Download className="w-4 h-4 text-emerald-600" />
              <span>Ekspor .XLSX ke HP</span>
            </button>
            <button
              type="button"
              onClick={() => {
                setShowMenu(false);
                onExportCsv();
              }}
              className="w-full flex items-center gap-2.5 px-4 py-2.5 text-sm text-slate-700 active:bg-slate-100"
            >
              <FileSpreadsheet className="w-4 h-4 text-emerald-600" />
              <span>Ekspor Sheet ke .CSV</span>
            </button>
            <button
              type="button"
              onClick={() => {
                setShowMenu(false);
                onShare();
              }}
              className="w-full flex items-center gap-2.5 px-4 py-2.5 text-sm text-slate-700 active:bg-slate-100"
            >
              <Share2 className="w-4 h-4 text-emerald-600" />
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
              <Printer className="w-4 h-4 text-emerald-600" />
              <span>Cetak / Simpan PDF</span>
            </button>
            {!readMode && (
              <>
                <div className="border-t border-slate-100 my-1" />
                <button
                  type="button"
                  onClick={() => {
                    setShowMenu(false);
                    sortBySelectedColumn('asc');
                  }}
                  className="w-full min-h-[44px] flex items-center gap-2.5 px-4 py-2 text-sm text-slate-800 active:bg-slate-100"
                >
                  <ArrowUpAZ className="w-4 h-4 text-emerald-700" aria-hidden="true" />
                  <span>Urutkan Kolom {colIndexToLetter(parseCellKey(selectedKey)?.col ?? 0)} (A-Z)</span>
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setShowMenu(false);
                    sortBySelectedColumn('desc');
                  }}
                  className="w-full min-h-[44px] flex items-center gap-2.5 px-4 py-2 text-sm text-slate-800 active:bg-slate-100"
                >
                  <ArrowDownZA className="w-4 h-4 text-emerald-700" aria-hidden="true" />
                  <span>Urutkan Kolom {colIndexToLetter(parseCellKey(selectedKey)?.col ?? 0)} (Z-A)</span>
                </button>
                <label className="w-full min-h-[40px] flex items-center justify-between px-4 py-1.5 text-xs text-slate-600">
                  <span>Kunci Baris 1 (Header)</span>
                  <input
                    type="checkbox"
                    checked={sortKeepHeader}
                    onChange={(e) => setSortKeepHeader(e.target.checked)}
                    className="w-4 h-4 accent-emerald-700"
                  />
                </label>
                <div className="border-t border-slate-100 my-1" />
                <button
                  type="button"
                  onClick={() => {
                    setShowMenu(false);
                    setShowFind(true);
                  }}
                  className="w-full min-h-[44px] flex items-center gap-2.5 px-4 py-2 text-sm text-slate-800 active:bg-slate-100"
                >
                  <Search className="w-4 h-4 text-emerald-700" aria-hidden="true" />
                  <span>Cari &amp; Ganti</span>
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setShowMenu(false);
                    insertRowAtSelection();
                  }}
                  className="w-full flex items-center gap-2.5 px-4 py-2 text-sm text-slate-700 active:bg-slate-100"
                >
                  <Plus className="w-4 h-4 text-slate-500" />
                  <span>Sisipkan Baris di {selectedKey}</span>
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setShowMenu(false);
                    deleteRowAtSelection();
                  }}
                  className="w-full flex items-center gap-2.5 px-4 py-2 text-sm text-red-600 active:bg-red-50"
                >
                  <Trash2 className="w-4 h-4" />
                  <span>Hapus Baris Terpilih</span>
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setShowMenu(false);
                    addRow();
                  }}
                  className="w-full flex items-center gap-2.5 px-4 py-2 text-sm text-slate-700 active:bg-slate-100"
                >
                  <Plus className="w-4 h-4 text-slate-500" />
                  <span>Tambah +10 Baris</span>
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setShowMenu(false);
                    addCol();
                  }}
                  className="w-full flex items-center gap-2.5 px-4 py-2 text-sm text-slate-700 active:bg-slate-100"
                >
                  <Plus className="w-4 h-4 text-slate-500" />
                  <span>Tambah +4 Kolom</span>
                </button>
              </>
            )}
          </div>
        </div>
      )}

      {/* Find & Replace Bar */}
      {showFind && (
        <div className="no-print bg-white border-b border-slate-200 px-2.5 py-2 space-y-2 shrink-0">
          <div className="flex items-center gap-1.5">
            <input
              type="text"
              value={findQuery}
              onChange={(e) => {
                setFindQuery(e.target.value);
                setMatchCursor(0);
              }}
              onKeyDown={(e) => {
                if (e.key === 'Enter') jumpToMatch(matchCursor + 1);
              }}
              placeholder="Cari teks / angka di sheet..."
              className="flex-1 min-w-0 h-10 px-3 text-xs rounded-xl border border-slate-300"
            />
            <span className="text-[11px] font-bold text-slate-600 min-w-[42px] text-center">
              {findMatches.length > 0 ? `${(matchCursor % findMatches.length) + 1}/${findMatches.length}` : '0/0'}
            </span>
            <button
              type="button"
              aria-label="Hasil sebelumnya"
              disabled={findMatches.length === 0}
              onClick={() => jumpToMatch(matchCursor - 1)}
              className="w-9 h-9 rounded-lg bg-slate-100 flex items-center justify-center disabled:opacity-35"
            >
              <ChevronUp className="w-4 h-4" aria-hidden="true" />
            </button>
            <button
              type="button"
              aria-label="Hasil berikutnya"
              disabled={findMatches.length === 0}
              onClick={() => jumpToMatch(matchCursor + 1)}
              className="w-9 h-9 rounded-lg bg-slate-100 flex items-center justify-center disabled:opacity-35"
            >
              <ChevronDown className="w-4 h-4" aria-hidden="true" />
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
                disabled={findMatches.length === 0}
                onClick={replaceCurrentMatch}
                className="h-10 px-3 rounded-xl bg-slate-800 text-white text-xs font-bold disabled:opacity-35"
              >
                Ganti
              </button>
              <button
                type="button"
                disabled={findMatches.length === 0}
                onClick={replaceAllMatches}
                className="h-10 px-3 rounded-xl bg-emerald-700 text-white text-xs font-bold disabled:opacity-35"
              >
                Semua
              </button>
            </div>
          )}
        </div>
      )}

      {/* Formula Bar */}
      <div className="no-print bg-white border-b border-slate-200 px-2.5 py-2 flex items-center gap-2 shrink-0">
        <span className="px-2 py-1 rounded-lg bg-emerald-50 border border-emerald-200 text-emerald-800 text-xs font-bold min-w-[44px] text-center">
          {selectedKey}
        </span>
        <span className="text-xs font-serif italic font-bold text-slate-400">fx</span>
        <input
          type="text"
          readOnly={readMode}
          value={formulaDraft}
          onFocus={() => !readMode && setEditingFormula(true)}
          onChange={(e) => {
            setFormulaDraft(e.target.value);
            setEditingFormula(true);
          }}
          onKeyDown={(e) => {
            if (e.key === 'Enter') {
              commitFormula();
              const parsed = parseCellKey(selectedKey);
              if (parsed && parsed.row + 1 < activeSheet.rowCount) {
                setSelectedKey(toCellKey(parsed.col, parsed.row + 1));
              }
            } else if (e.key === 'Escape') {
              setFormulaDraft(activeSheet.cells[selectedKey]?.raw ?? '');
              setEditingFormula(false);
            }
          }}
          placeholder={readMode ? 'Mode baca' : 'Ketik nilai atau rumus (=SUM(A1:A5))'}
          className="flex-1 text-sm bg-slate-50 border border-slate-200 rounded-lg px-2.5 py-1.5 focus:outline-none focus:border-emerald-500 focus:bg-white"
        />
        {editingFormula && !readMode && (
          <>
            <button
              type="button"
              onClick={() => commitFormula()}
              className="p-1.5 rounded-lg bg-emerald-600 text-white"
            >
              <Check className="w-4 h-4" />
            </button>
            <button
              type="button"
              onClick={() => {
                setFormulaDraft(activeSheet.cells[selectedKey]?.raw ?? '');
                setEditingFormula(false);
              }}
              className="p-1.5 rounded-lg bg-slate-200 text-slate-700"
            >
              <X className="w-4 h-4" />
            </button>
          </>
        )}
      </div>

      {/* Quick Formula Helper Bar when typing */}
      {editingFormula && !readMode && (
        <div className="no-print bg-emerald-50/70 border-b border-emerald-100 px-2.5 py-1.5 flex items-center gap-1.5 overflow-x-auto no-scrollbar shrink-0">
          {QUICK_FORMULAS.map((fn) => (
            <button
              key={fn}
              type="button"
              onClick={() => setFormulaDraft((prev) => (prev.startsWith('=') ? prev + fn.slice(1) : fn))}
              className="px-2.5 py-1 rounded-lg bg-white border border-emerald-200 text-emerald-800 text-xs font-mono font-semibold shrink-0"
            >
              {fn}
            </button>
          ))}
        </div>
      )}

      {/* Spreadsheet Grid */}
      <div ref={gridContainerRef} className="flex-1 overflow-auto bg-white relative">
        <table className="border-collapse table-fixed w-max" style={{ zoom: zoom / 100 }}>
          <thead>
            <tr>
              <th className="sticky top-0 left-0 z-30 w-10 h-8 bg-slate-200 border border-slate-300 text-[11px] font-bold text-slate-500">
                #
              </th>
              {cols.map((c) => {
                const width = activeSheet.colWidths[c] || 104;
                return (
                  <th
                    key={c}
                    style={{ width }}
                    className="sticky top-0 z-20 h-8 bg-slate-100 border border-slate-300 text-xs font-bold text-slate-600 select-none"
                  >
                    {colIndexToLetter(c)}
                  </th>
                );
              })}
            </tr>
          </thead>
          <tbody>
            {rows.map((r) => (
              <tr key={r}>
                <td className="sticky left-0 z-10 w-10 h-9 bg-slate-100 border border-slate-300 text-[11px] font-semibold text-slate-500 text-center select-none">
                  {r + 1}
                </td>
                {cols.map((c) => {
                  const key = toCellKey(c, r);
                  const cell = activeSheet.cells[key];
                  const isSelected = key === selectedKey;
                  const evaluated = cell ? evaluateCellValue(workbook, workbook.activeSheetIndex, key) : '';
                  const display = cell ? formatCellDisplay(evaluated, cell.style) : '';
                  const style = cell?.style;
                  const isNumeric = typeof evaluated === 'number';
                  const alignClass =
                    style?.align === 'center'
                      ? 'text-center'
                      : style?.align === 'right' || (!style?.align && isNumeric)
                        ? 'text-right'
                        : 'text-left';

                  const isMatch = findQuery.trim() !== '' && findMatches.includes(key);
                  return (
                    <td
                      key={key}
                      data-cell-key={key}
                      onClick={() => {
                        if (editingFormula && selectedKey !== key) {
                          commitFormula();
                        }
                        setSelectedKey(key);
                      }}
                      onDoubleClick={() => {
                        if (!readMode) {
                          setSelectedKey(key);
                          setEditingFormula(true);
                        }
                      }}
                      style={{
                        backgroundColor: isMatch ? '#FEF08A' : style?.bg || undefined,
                        color: style?.color || '#0F172A',
                      }}
                      className={`h-9 px-2 border border-slate-200 text-xs truncate cursor-pointer select-none ${alignClass} ${
                        style?.bold ? 'font-bold' : ''
                      } ${style?.italic ? 'italic' : ''} ${style?.underline ? 'underline' : ''} ${
                        isSelected ? 'ring-2 ring-inset ring-emerald-600 z-10 relative' : ''
                      }`}
                    >
                      {display}
                    </td>
                  );
                })}
              </tr>
            ))}
          </tbody>
        </table>
      </div>

      {/* Color Picker Sub-bar */}
      {!readMode && showColorBar !== 'none' && (
        <div className="no-print bg-white border-t border-slate-200 px-3 py-2 flex items-center gap-2 shrink-0">
          <span className="text-xs font-semibold text-slate-500">
            {showColorBar === 'bg' ? 'Warna Sel:' : 'Warna Teks:'}
          </span>
          {(showColorBar === 'bg' ? CELL_BG_COLORS : CELL_TEXT_COLORS).map((hex, i) => (
            <button
              key={i}
              type="button"
              onClick={() => {
                if (showColorBar === 'bg') updateCellStyle({ bg: hex || undefined });
                else updateCellStyle({ color: hex });
                setShowColorBar('none');
              }}
              className="w-7 h-7 rounded-full border border-slate-300 flex items-center justify-center text-[10px] font-bold"
              style={{ backgroundColor: hex || '#FFFFFF' }}
            >
              {!hex ? '✕' : ''}
            </button>
          ))}
        </div>
      )}

      {/* Formatting Toolbar */}
      {!readMode && (
        <div className="no-print bg-white border-t border-slate-200 px-2 py-1.5 flex items-center gap-1 overflow-x-auto no-scrollbar shrink-0">
          <CellBtn active={currentStyle.bold} onClick={() => updateCellStyle({ bold: !currentStyle.bold })}>
            <Bold className="w-4 h-4" />
          </CellBtn>
          <CellBtn active={currentStyle.italic} onClick={() => updateCellStyle({ italic: !currentStyle.italic })}>
            <Italic className="w-4 h-4" />
          </CellBtn>
          <CellBtn
            active={currentStyle.underline}
            onClick={() => updateCellStyle({ underline: !currentStyle.underline })}
          >
            <Underline className="w-4 h-4" />
          </CellBtn>

          <div className="w-px h-5 bg-slate-200 mx-0.5 shrink-0" />

          <CellBtn active={currentStyle.align === 'left'} onClick={() => updateCellStyle({ align: 'left' })}>
            <AlignLeft className="w-4 h-4" />
          </CellBtn>
          <CellBtn active={currentStyle.align === 'center'} onClick={() => updateCellStyle({ align: 'center' })}>
            <AlignCenter className="w-4 h-4" />
          </CellBtn>
          <CellBtn active={currentStyle.align === 'right'} onClick={() => updateCellStyle({ align: 'right' })}>
            <AlignRight className="w-4 h-4" />
          </CellBtn>

          <div className="w-px h-5 bg-slate-200 mx-0.5 shrink-0" />

          <CellBtn
            active={currentStyle.format === 'currency'}
            onClick={() =>
              updateCellStyle({ format: currentStyle.format === 'currency' ? 'general' : 'currency' })
            }
          >
            <span className="text-xs font-bold">Rp</span>
          </CellBtn>
          <CellBtn
            active={currentStyle.format === 'percent'}
            onClick={() =>
              updateCellStyle({ format: currentStyle.format === 'percent' ? 'general' : 'percent' })
            }
          >
            <span className="text-xs font-bold">%</span>
          </CellBtn>
          <CellBtn
            active={currentStyle.format === 'number'}
            onClick={() =>
              updateCellStyle({ format: currentStyle.format === 'number' ? 'general' : 'number' })
            }
          >
            <span className="text-[11px] font-bold">1.2</span>
          </CellBtn>

          <div className="w-px h-5 bg-slate-200 mx-0.5 shrink-0" />

          <CellBtn
            active={showColorBar === 'bg'}
            onClick={() => setShowColorBar((v) => (v === 'bg' ? 'none' : 'bg'))}
          >
            <span className="w-4 h-4 rounded border border-slate-400 bg-yellow-200 inline-block" />
          </CellBtn>
          <CellBtn
            active={showColorBar === 'text'}
            onClick={() => setShowColorBar((v) => (v === 'text' ? 'none' : 'text'))}
          >
            <span className="text-xs font-extrabold underline decoration-2 decoration-emerald-600">A</span>
          </CellBtn>
          <CellBtn
            onClick={() => sortBySelectedColumn('asc')}
          >
            <ArrowUpAZ className="w-4 h-4" aria-hidden="true" />
          </CellBtn>
          <CellBtn
            onClick={() => sortBySelectedColumn('desc')}
          >
            <ArrowDownZA className="w-4 h-4" aria-hidden="true" />
          </CellBtn>

          <div className="w-px h-5 bg-slate-200 mx-0.5 shrink-0" />

          <CellBtn
            onClick={() => {
              setFormulaDraft('');
              commitFormula('');
            }}
          >
            <Eraser className="w-4 h-4" />
          </CellBtn>
        </div>
      )}

      {/* Bottom Sheet Tabs + Zoom */}
      <div className="no-print bg-slate-100 border-t border-slate-200 px-2 py-1.5 flex items-center justify-between gap-2 shrink-0">
        <div className="flex items-center gap-1.5 overflow-x-auto no-scrollbar flex-1 min-w-0">
          {workbook.sheets.map((s, idx) => {
            const active = idx === workbook.activeSheetIndex;
            return (
              <div
                key={s.id}
                className={`flex items-center gap-1 px-3 py-1.5 rounded-lg text-xs font-semibold shrink-0 border ${
                  active
                    ? 'bg-white text-emerald-700 border-emerald-300 shadow-2xs'
                    : 'bg-slate-200/70 text-slate-600 border-transparent'
                }`}
              >
                <button
                  type="button"
                  onClick={() => {
                    if (active && !readMode) {
                      setRenamingSheetIdx(idx);
                      setSheetNameDraft(s.name);
                    } else {
                      onChangeWorkbook({ ...workbook, activeSheetIndex: idx });
                      setSelectedKey('A1');
                    }
                  }}
                >
                  {s.name}
                </button>
                {active && !readMode && workbook.sheets.length > 1 && (
                  <button
                    type="button"
                    onClick={deleteCurrentSheet}
                    className="text-slate-400 active:text-red-600 ml-1"
                  >
                    <X className="w-3 h-3" />
                  </button>
                )}
              </div>
            );
          })}
          {!readMode && (
            <button
              type="button"
              onClick={addSheet}
              className="p-1.5 rounded-lg bg-white border border-slate-300 text-slate-700 active:bg-slate-200 shrink-0"
              title="Tambah Sheet"
            >
              <Plus className="w-4 h-4" />
            </button>
          )}
        </div>
        <ZoomControls zoom={zoom} min={40} max={180} step={10} onChange={setZoom} />
      </div>

      {/* Rename Sheet Modal */}
      {renamingSheetIdx !== null && (
        <div
          className="fixed inset-0 z-50 bg-black/50 flex items-center justify-center p-4"
          onClick={() => setRenamingSheetIdx(null)}
        >
          <div
            className="w-full max-w-xs bg-white rounded-2xl p-4 shadow-2xl space-y-3"
            onClick={(e) => e.stopPropagation()}
          >
            <h3 className="text-sm font-bold text-slate-900">Ubah Nama Sheet</h3>
            <input
              type="text"
              value={sheetNameDraft}
              onChange={(e) => setSheetNameDraft(e.target.value)}
              autoFocus
              onKeyDown={(e) => e.key === 'Enter' && commitSheetRename()}
              className="w-full px-3 py-2 rounded-xl border border-slate-300 text-sm"
            />
            <div className="flex justify-end gap-2">
              <button
                type="button"
                onClick={() => setRenamingSheetIdx(null)}
                className="px-3 py-1.5 rounded-lg text-xs font-semibold bg-slate-100 text-slate-600"
              >
                Batal
              </button>
              <button
                type="button"
                onClick={commitSheetRename}
                className="px-3 py-1.5 rounded-lg text-xs font-semibold bg-emerald-600 text-white"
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

const CellBtn: React.FC<{
  active?: boolean;
  onClick: () => void;
  children: React.ReactNode;
}> = ({ active, onClick, children }) => (
  <button
    type="button"
    onClick={onClick}
    className={`w-11 h-11 rounded-xl flex items-center justify-center shrink-0 transition ${
      active ? 'bg-emerald-100 text-emerald-800' : 'text-slate-700 active:bg-slate-100'
    }`}
  >
    {children}
  </button>
);
