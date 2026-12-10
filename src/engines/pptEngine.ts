import JSZip from 'jszip';
import PptxGenJS from 'pptxgenjs';
import { jsPDF } from 'jspdf';
import { PresentationModel, ShapeKind, SlideData, SlideElement } from '../types/office';
import { base64ToUint8Array, uid } from '../utils/fileHelpers';

const DEFAULT_SLIDE_CX = 9144000; // 10 inches in EMUs
const DEFAULT_SLIDE_CY = 5143500; // 5.625 inches (16:9) in EMUs

function getFirstByLocalName(parent: Element | Document, localName: string): Element | null {
  const list = parent.getElementsByTagNameNS('*', localName);
  return list.length > 0 ? list[0] : null;
}

function getAllByLocalName(parent: Element | Document, localName: string): Element[] {
  return Array.from(parent.getElementsByTagNameNS('*', localName));
}

function readSolidColor(el: Element | null): string | undefined {
  if (!el) return undefined;
  const srgb = getFirstByLocalName(el, 'srgbClr');
  const val = srgb?.getAttribute('val');
  if (val && /^[0-9A-Fa-f]{6}$/.test(val)) return `#${val.toUpperCase()}`;
  const scheme = getFirstByLocalName(el, 'schemeClr');
  const sval = scheme?.getAttribute('val');
  if (sval === 'bg1' || sval === 'lt1') return '#FFFFFF';
  if (sval === 'tx1' || sval === 'dk1') return '#0F172A';
  if (sval === 'accent1') return '#2563EB';
  if (sval === 'accent2') return '#EA580C';
  return undefined;
}

function mapPresetGeometry(prst: string | null): ShapeKind {
  switch (prst) {
    case 'roundRect':
      return 'roundRect';
    case 'ellipse':
      return 'ellipse';
    case 'triangle':
    case 'rtTriangle':
      return 'triangle';
    case 'line':
    case 'straightConnector1':
      return 'line';
    default:
      return 'rect';
  }
}

function guessImageMime(path: string): string {
  const lower = path.toLowerCase();
  if (lower.endsWith('.png')) return 'image/png';
  if (lower.endsWith('.gif')) return 'image/gif';
  if (lower.endsWith('.webp')) return 'image/webp';
  if (lower.endsWith('.svg')) return 'image/svg+xml';
  return 'image/jpeg';
}

function resolveZipTarget(basePath: string, target: string): string {
  const cleaned = target.replace(/^\/+/, '');
  if (target.startsWith('/')) return cleaned;
  const baseParts = basePath.split('/').slice(0, -1);
  const targetParts = cleaned.split('/');
  for (const part of targetParts) {
    if (part === '..') baseParts.pop();
    else if (part !== '.' && part !== '') baseParts.push(part);
  }
  return baseParts.join('/');
}

async function parseRels(zip: JSZip, relsPath: string): Promise<Record<string, string>> {
  const map: Record<string, string> = {};
  const xmlText = await zip.file(relsPath)?.async('string');
  if (!xmlText) return map;
  const doc = new DOMParser().parseFromString(xmlText, 'application/xml');
  for (const rel of getAllByLocalName(doc, 'Relationship')) {
    const id = rel.getAttribute('Id');
    const target = rel.getAttribute('Target');
    if (id && target) map[id] = target;
  }
  return map;
}

export async function importPptFromBase64(base64: string): Promise<PresentationModel> {
  const bytes = base64ToUint8Array(base64);
  const zip = await JSZip.loadAsync(bytes);

  let slideCx = DEFAULT_SLIDE_CX;
  let slideCy = DEFAULT_SLIDE_CY;
  const slidePaths: string[] = [];

  const presXmlText = await zip.file('ppt/presentation.xml')?.async('string');
  const presRels = await parseRels(zip, 'ppt/_rels/presentation.xml.rels');

  if (presXmlText) {
    const presDoc = new DOMParser().parseFromString(presXmlText, 'application/xml');
    const sldSz = getFirstByLocalName(presDoc, 'sldSz');
    if (sldSz) {
      const cx = parseInt(sldSz.getAttribute('cx') || '', 10);
      const cy = parseInt(sldSz.getAttribute('cy') || '', 10);
      if (cx > 0 && cy > 0) {
        slideCx = cx;
        slideCy = cy;
      }
    }
    for (const sldId of getAllByLocalName(presDoc, 'sldId')) {
      const rId =
        sldId.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id') ||
        sldId.getAttribute('r:id');
      if (rId && presRels[rId]) {
        slidePaths.push(resolveZipTarget('ppt/presentation.xml', presRels[rId]));
      }
    }
  }

  // Fallback slide discovery if sldIdLst wasn't resolved
  if (slidePaths.length === 0) {
    Object.keys(zip.files)
      .filter((p) => /^ppt\/slides\/slide\d+\.xml$/i.test(p))
      .sort((a, b) => {
        const na = parseInt(/\d+/.exec(a)?.[0] || '0', 10);
        const nb = parseInt(/\d+/.exec(b)?.[0] || '0', 10);
        return na - nb;
      })
      .forEach((p) => slidePaths.push(p));
  }

  const slides: SlideData[] = [];

  for (const slidePath of slidePaths) {
    const xmlText = await zip.file(slidePath)?.async('string');
    if (!xmlText) continue;

    const slideDoc = new DOMParser().parseFromString(xmlText, 'application/xml');
    const slideName = slidePath.split('/').pop()!;
    const relsPath = `ppt/slides/_rels/${slideName}.rels`;
    const rels = await parseRels(zip, relsPath);

    let background = '#FFFFFF';
    const bgEl = getFirstByLocalName(slideDoc, 'bg');
    if (bgEl) {
      const bgFill = getFirstByLocalName(bgEl, 'solidFill');
      const color = readSolidColor(bgFill);
      if (color) background = color;
    }

    const elements: SlideElement[] = [];
    const spTree = getFirstByLocalName(slideDoc, 'spTree');

    if (spTree) {
      for (const child of Array.from(spTree.children)) {
        const local = child.localName;

        if (local === 'sp') {
          const spPr = getFirstByLocalName(child, 'spPr');
          const xfrm = spPr ? getFirstByLocalName(spPr, 'xfrm') : null;
          const off = xfrm ? getFirstByLocalName(xfrm, 'off') : null;
          const ext = xfrm ? getFirstByLocalName(xfrm, 'ext') : null;

          const x = off ? (parseInt(off.getAttribute('x') || '0', 10) / slideCx) * 100 : 8;
          const y = off ? (parseInt(off.getAttribute('y') || '0', 10) / slideCy) * 100 : 12;
          const w = ext ? (parseInt(ext.getAttribute('cx') || '0', 10) / slideCx) * 100 : 84;
          const h = ext ? (parseInt(ext.getAttribute('cy') || '0', 10) / slideCy) * 100 : 18;

          const txBody = getFirstByLocalName(child, 'txBody');
          const paragraphs = txBody ? getAllByLocalName(txBody, 'p') : [];
          const lines: string[] = [];
          let fontSize = 18;
          let bold = false;
          let italic = false;
          let color = '#0F172A';
          let align: 'left' | 'center' | 'right' = 'left';

          paragraphs.forEach((p, pIdx) => {
            if (pIdx === 0) {
              const pPr = getFirstByLocalName(p, 'pPr');
              const algn = pPr?.getAttribute('algn');
              if (algn === 'ctr') align = 'center';
              else if (algn === 'r') align = 'right';
            }
            const runs = getAllByLocalName(p, 'r');
            const lineText = runs
              .map((r, rIdx) => {
                if (pIdx === 0 && rIdx === 0) {
                  const rPr = getFirstByLocalName(r, 'rPr');
                  if (rPr) {
                    const sz = parseInt(rPr.getAttribute('sz') || '', 10);
                    if (sz > 0) fontSize = Math.max(10, Math.min(60, Math.round(sz / 100)));
                    if (rPr.getAttribute('b') === '1') bold = true;
                    if (rPr.getAttribute('i') === '1') italic = true;
                    const rFill = getFirstByLocalName(rPr, 'solidFill');
                    const rc = readSolidColor(rFill);
                    if (rc) color = rc;
                  }
                }
                return getFirstByLocalName(r, 't')?.textContent || '';
              })
              .join('');
            lines.push(lineText);
          });

          const text = lines.join('\n').trim();
          const prstGeom = spPr ? getFirstByLocalName(spPr, 'prstGeom') : null;
          const prst = prstGeom?.getAttribute('prst') || null;
          const solidFill = spPr
            ? Array.from(spPr.children).find((c) => c.localName === 'solidFill') || null
            : null;
          const fillBg = readSolidColor(solidFill);
          const ln = spPr ? getFirstByLocalName(spPr, 'ln') : null;
          const borderColor = readSolidColor(ln ? getFirstByLocalName(ln, 'solidFill') : null);

          if (!text && !fillBg && !borderColor) continue;

          const isShape = Boolean(fillBg || (prst && prst !== 'rect'));
          elements.push({
            id: uid('el'),
            type: isShape && !text ? 'shape' : 'text',
            x: Math.max(0, Math.min(95, Number(x.toFixed(1)))),
            y: Math.max(0, Math.min(95, Number(y.toFixed(1)))),
            w: Math.max(6, Math.min(100, Number((w || 40).toFixed(1)))),
            h: Math.max(6, Math.min(100, Number((h || 14).toFixed(1)))),
            text,
            fontSize,
            bold,
            italic,
            color,
            align,
            bg: fillBg,
            borderColor,
            shape: mapPresetGeometry(prst),
          });
        } else if (local === 'pic') {
          const blip = getFirstByLocalName(child, 'blip');
          const rId =
            blip?.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'embed') ||
            blip?.getAttribute('r:embed');
          if (!rId || !rels[rId]) continue;
          const mediaPath = resolveZipTarget(slidePath, rels[rId]);
          const mediaBase64 = await zip.file(mediaPath)?.async('base64');
          if (!mediaBase64) continue;

          const spPr = getFirstByLocalName(child, 'spPr');
          const xfrm = spPr ? getFirstByLocalName(spPr, 'xfrm') : null;
          const off = xfrm ? getFirstByLocalName(xfrm, 'off') : null;
          const ext = xfrm ? getFirstByLocalName(xfrm, 'ext') : null;

          const x = off ? (parseInt(off.getAttribute('x') || '0', 10) / slideCx) * 100 : 15;
          const y = off ? (parseInt(off.getAttribute('y') || '0', 10) / slideCy) * 100 : 15;
          const w = ext ? (parseInt(ext.getAttribute('cx') || '0', 10) / slideCx) * 100 : 40;
          const h = ext ? (parseInt(ext.getAttribute('cy') || '0', 10) / slideCy) * 100 : 40;

          elements.push({
            id: uid('img'),
            type: 'image',
            x: Math.max(0, Math.min(92, Number(x.toFixed(1)))),
            y: Math.max(0, Math.min(92, Number(y.toFixed(1)))),
            w: Math.max(8, Math.min(100, Number((w || 35).toFixed(1)))),
            h: Math.max(8, Math.min(100, Number((h || 35).toFixed(1)))),
            imageData: `data:${guessImageMime(mediaPath)};base64,${mediaBase64}`,
          });
        }
      }
    }

    // Speaker notes if present
    let notes = '';
    const notesRelTarget = Object.values(rels).find((t) => t.includes('notesSlide'));
    if (notesRelTarget) {
      const notesPath = resolveZipTarget(slidePath, notesRelTarget);
      const notesXml = await zip.file(notesPath)?.async('string');
      if (notesXml) {
        const notesDoc = new DOMParser().parseFromString(notesXml, 'application/xml');
        notes = getAllByLocalName(notesDoc, 't')
          .map((t) => t.textContent || '')
          .join(' ')
          .trim();
      }
    }

    slides.push({
      id: uid('slide'),
      background,
      elements,
      notes,
    });
  }

  if (slides.length === 0) {
    slides.push({
      id: uid('slide'),
      background: '#FFFFFF',
      elements: [
        {
          id: uid('el'),
          type: 'text',
          x: 8,
          y: 32,
          w: 84,
          h: 20,
          text: 'Judul Presentasi',
          fontSize: 32,
          bold: true,
          color: '#0F172A',
          align: 'center',
        },
      ],
    });
  }

  return { slides, activeSlideIndex: 0 };
}

export async function exportPptToBase64(presentation: PresentationModel): Promise<string> {
  const pptx = new PptxGenJS();
  pptx.layout = 'LAYOUT_16x9'; // 10 x 5.625 inches

  for (const slideData of presentation.slides) {
    const slide = pptx.addSlide();
    const bgHex = (slideData.background || '#FFFFFF').replace('#', '');
    slide.background = { color: bgHex };

    for (const el of slideData.elements) {
      const x = (el.x / 100) * 10;
      const y = (el.y / 100) * 5.625;
      const w = Math.max(0.4, (el.w / 100) * 10);
      const h = Math.max(0.3, (el.h / 100) * 5.625);

      if (el.type === 'image' && el.imageData) {
        slide.addImage({
          data: el.imageData,
          x,
          y,
          w,
          h,
        });
      } else if (el.type === 'shape') {
        const shapeMap: Record<ShapeKind, PptxGenJS.ShapeType> = {
          rect: pptx.ShapeType.rect,
          roundRect: pptx.ShapeType.roundRect,
          ellipse: pptx.ShapeType.ellipse,
          triangle: pptx.ShapeType.triangle,
          line: pptx.ShapeType.line,
        };
        slide.addShape(shapeMap[el.shape || 'rect'], {
          x,
          y,
          w,
          h,
          fill: el.bg ? { color: el.bg.replace('#', '') } : undefined,
          line: el.borderColor ? { color: el.borderColor.replace('#', ''), pt: 1.5 } : undefined,
        });
        if (el.text) {
          slide.addText(el.text, {
            x,
            y,
            w,
            h,
            fontSize: el.fontSize || 16,
            bold: el.bold,
            italic: el.italic,
            color: (el.color || '#0F172A').replace('#', ''),
            align: el.align || 'center',
            valign: 'middle',
          });
        }
      } else {
        slide.addText(el.text || '', {
          x,
          y,
          w,
          h,
          fontSize: el.fontSize || 18,
          bold: el.bold,
          italic: el.italic,
          color: (el.color || '#0F172A').replace('#', ''),
          align: el.align || 'left',
          valign: 'top',
          fill: el.bg ? { color: el.bg.replace('#', '') } : undefined,
          line: el.borderColor ? { color: el.borderColor.replace('#', ''), pt: 1 } : undefined,
          margin: 4,
        });
      }
    }

    if (slideData.notes) {
      slide.addNotes(slideData.notes);
    }
  }

  const out = await pptx.write({ outputType: 'base64' });
  return String(out);
}

function hexToRgb(hex: string | undefined, fallback: [number, number, number]): [number, number, number] {
  if (!hex) return fallback;
  const clean = hex.replace(/^#/, '').trim();
  if (!/^[0-9A-Fa-f]{6}$/.test(clean)) return fallback;
  return [
    parseInt(clean.slice(0, 2), 16),
    parseInt(clean.slice(2, 4), 16),
    parseInt(clean.slice(4, 6), 16),
  ];
}

function detectPdfImageFormat(dataUrl: string): 'PNG' | 'JPEG' | 'WEBP' {
  const lower = dataUrl.slice(0, 40).toLowerCase();
  if (lower.includes('image/png')) return 'PNG';
  if (lower.includes('image/webp')) return 'WEBP';
  return 'JPEG';
}

export function exportPptToPdfBase64(presentation: PresentationModel): string {
  const pageW = 960;
  const pageH = 540;
  const pdf = new jsPDF({
    orientation: 'landscape',
    unit: 'pt',
    format: [pageW, pageH],
    compress: true,
  });

  presentation.slides.forEach((slide, slideIdx) => {
    if (slideIdx > 0) {
      pdf.addPage([pageW, pageH], 'landscape');
    }

    const [bgR, bgG, bgB] = hexToRgb(slide.background, [255, 255, 255]);
    pdf.setFillColor(bgR, bgG, bgB);
    pdf.rect(0, 0, pageW, pageH, 'F');

    for (const el of slide.elements) {
      const x = (el.x / 100) * pageW;
      const y = (el.y / 100) * pageH;
      const w = Math.max(16, (el.w / 100) * pageW);
      const h = Math.max(12, (el.h / 100) * pageH);

      if (el.type === 'image' && el.imageData) {
        try {
          const fmt = detectPdfImageFormat(el.imageData);
          pdf.addImage(el.imageData, fmt, x, y, w, h, undefined, 'FAST');
        } catch {
          // Skip unsupported image encoding gracefully
        }
        continue;
      }

      const hasFill = Boolean(el.bg);
      const hasStroke = Boolean(el.borderColor);
      if (hasFill) {
        const [fr, fg, fb] = hexToRgb(el.bg, [241, 245, 249]);
        pdf.setFillColor(fr, fg, fb);
      }
      if (hasStroke) {
        const [sr, sg, sb] = hexToRgb(el.borderColor, [148, 163, 184]);
        pdf.setDrawColor(sr, sg, sb);
        pdf.setLineWidth(1.5);
      }

      const drawMode = hasFill && hasStroke ? 'FD' : hasFill ? 'F' : hasStroke ? 'D' : '';

      if (el.type === 'shape' && drawMode) {
        if (el.shape === 'ellipse') {
          pdf.ellipse(x + w / 2, y + h / 2, w / 2, h / 2, drawMode);
        } else if (el.shape === 'roundRect') {
          pdf.roundedRect(x, y, w, h, 14, 14, drawMode);
        } else if (el.shape === 'triangle') {
          pdf.triangle(x + w / 2, y, x, y + h, x + w, y + h, drawMode);
        } else if (el.shape === 'line') {
          pdf.line(x, y + h / 2, x + w, y + h / 2);
        } else {
          pdf.rect(x, y, w, h, drawMode);
        }
      } else if (el.type === 'text' && drawMode) {
        pdf.roundedRect(x, y, w, h, 4, 4, drawMode);
      }

      const rawText = (el.text || '').trim();
      if (rawText) {
        const fontStyle =
          el.bold && el.italic
            ? 'bolditalic'
            : el.bold
              ? 'bold'
              : el.italic
                ? 'italic'
                : 'normal';
        const fontSize = Math.max(9, Math.min(72, Math.round((el.fontSize || 18) * 1.1)));
        const [tr, tg, tb] = hexToRgb(el.color, [15, 23, 42]);
        pdf.setFont('helvetica', fontStyle);
        pdf.setFontSize(fontSize);
        pdf.setTextColor(tr, tg, tb);

        const pad = 8;
        const maxTextW = Math.max(24, w - pad * 2);
        const lines = pdf.splitTextToSize(rawText, maxTextW) as string[];
        const lineHeight = fontSize * 1.28;
        const align = el.align || (el.type === 'shape' ? 'center' : 'left');
        const textX =
          align === 'center' ? x + w / 2 : align === 'right' ? x + w - pad : x + pad;

        const blockHeight = lines.length * lineHeight;
        const startY =
          el.type === 'shape'
            ? y + Math.max(fontSize, (h - blockHeight) / 2 + fontSize * 0.82)
            : y + pad + fontSize * 0.85;

        lines.forEach((line, idx) => {
          const ly = startY + idx * lineHeight;
          if (ly <= y + h + lineHeight) {
            pdf.text(line, textX, ly, { align });
          }
        });
      }
    }
  });

  const dataUri = pdf.output('datauristring');
  const idx = dataUri.indexOf('base64,');
  return idx >= 0 ? dataUri.slice(idx + 7) : dataUri;
}
