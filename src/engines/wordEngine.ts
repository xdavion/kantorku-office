import mammoth from 'mammoth';
import JSZip from 'jszip';
import {
  AlignmentType,
  BorderStyle,
  Document,
  HeadingLevel,
  ImageRun,
  Packer,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableRow,
  TextRun,
  UnderlineType,
  WidthType,
} from 'docx';
import { base64ToUint8Array, blobToBase64 } from '../utils/fileHelpers';

function escapeHtml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

function rgbToHex(color: string | null | undefined): string | undefined {
  if (!color) return undefined;
  const trimmed = color.trim();
  if (trimmed.startsWith('#')) {
    const hex = trimmed.slice(1);
    if (hex.length === 3) {
      return hex
        .split('')
        .map((c) => c + c)
        .join('')
        .toUpperCase();
    }
    if (hex.length === 6) return hex.toUpperCase();
  }
  const m = /rgba?\((\d+),\s*(\d+),\s*(\d+)/i.exec(trimmed);
  if (m) {
    return [m[1], m[2], m[3]]
      .map((n) => parseInt(n, 10).toString(16).padStart(2, '0'))
      .join('')
      .toUpperCase();
  }
  return undefined;
}

export async function importWordFromBase64(base64: string, filename: string): Promise<string> {
  const lower = filename.toLowerCase();
  const bytes = base64ToUint8Array(base64);

  if (lower.endsWith('.txt') || lower.endsWith('.md')) {
    const text = new TextDecoder('utf-8').decode(bytes);
    const lines = text.split(/\r?\n/);
    return lines.map((line) => `<p>${line ? escapeHtml(line) : '<br />'}</p>`).join('');
  }

  if (lower.endsWith('.html') || lower.endsWith('.htm')) {
    const html = new TextDecoder('utf-8').decode(bytes);
    const doc = new DOMParser().parseFromString(html, 'text/html');
    return doc.body?.innerHTML || '<p></p>';
  }

  // Primary DOCX import via Mammoth
  try {
    const arrayBuffer = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
    const result = await mammoth.convertToHtml(
      { arrayBuffer },
      {
        convertImage: mammoth.images.imgElement(async (image) => {
          const imgBase64 = await image.read('base64');
          return { src: `data:${image.contentType};base64,${imgBase64}` };
        }),
      }
    );
    if (result.value && result.value.trim().length > 0) {
      return result.value;
    }
  } catch {
    // Fallback to raw OOXML XML extraction below
  }

  // Fallback DOCX raw XML reader via JSZip
  try {
    const zip = await JSZip.loadAsync(bytes);
    const docXml = await zip.file('word/document.xml')?.async('string');
    if (docXml) {
      const xml = new DOMParser().parseFromString(docXml, 'application/xml');
      const paragraphs = Array.from(xml.getElementsByTagNameNS('*', 'p'));
      const htmlParts = paragraphs.map((p) => {
        const texts = Array.from(p.getElementsByTagNameNS('*', 't'))
          .map((t) => t.textContent || '')
          .join('');
        return `<p>${texts ? escapeHtml(texts) : '<br />'}</p>`;
      });
      if (htmlParts.length > 0) {
        return htmlParts.join('');
      }
    }
  } catch {
    // Final text fallback for legacy binary .doc
  }

  const fallbackText = new TextDecoder('utf-8', { fatal: false })
    .decode(bytes)
    .replace(/[^\x20-\x7E\r\n\t\u00A0-\u024F]/g, '')
    .trim();
  if (fallbackText) {
    return fallbackText
      .split(/\r?\n+/)
      .slice(0, 300)
      .map((line) => `<p>${escapeHtml(line)}</p>`)
      .join('');
  }
  return '<p></p>';
}

interface InlineStyle {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string;
  highlight?: string;
}

function collectRuns(node: Node, inherited: InlineStyle = {}): (TextRun | ImageRun)[] {
  const runs: (TextRun | ImageRun)[] = [];

  if (node.nodeType === Node.TEXT_NODE) {
    const text = node.textContent || '';
    if (text.length > 0) {
      runs.push(
        new TextRun({
          text,
          bold: inherited.bold,
          italics: inherited.italic,
          strike: inherited.strike,
          underline: inherited.underline ? { type: UnderlineType.SINGLE } : undefined,
          color: inherited.color,
          shading: inherited.highlight
            ? { type: ShadingType.CLEAR, color: 'auto', fill: inherited.highlight }
            : undefined,
        })
      );
    }
    return runs;
  }

  if (node.nodeType !== Node.ELEMENT_NODE) return runs;
  const el = node as HTMLElement;
  const tag = el.tagName.toLowerCase();

  if (tag === 'br') {
    runs.push(new TextRun({ break: 1 }));
    return runs;
  }

  if (tag === 'img') {
    const src = el.getAttribute('src') || '';
    const match = /^data:image\/(png|jpeg|jpg|gif|bmp|webp);base64,(.+)$/i.exec(src);
    if (match) {
      const ext = match[1].toLowerCase();
      const type = ext === 'png' ? 'png' : ext === 'gif' ? 'gif' : ext === 'bmp' ? 'bmp' : 'jpg';
      try {
        const data = base64ToUint8Array(match[2]);
        runs.push(
          new ImageRun({
            data,
            type,
            transformation: { width: 420, height: 260 },
          })
        );
      } catch {
        // skip invalid image
      }
    }
    return runs;
  }

  const nextStyle: InlineStyle = { ...inherited };
  if (tag === 'strong' || tag === 'b') nextStyle.bold = true;
  if (tag === 'em' || tag === 'i') nextStyle.italic = true;
  if (tag === 'u') nextStyle.underline = true;
  if (tag === 's' || tag === 'del' || tag === 'strike') nextStyle.strike = true;
  if (tag === 'mark') {
    nextStyle.highlight = rgbToHex(el.style.backgroundColor) || 'FEF08A';
  }
  const color = rgbToHex(el.style.color);
  if (color) nextStyle.color = color;
  const bg = rgbToHex(el.style.backgroundColor);
  if (bg && tag !== 'mark') nextStyle.highlight = bg;

  Array.from(el.childNodes).forEach((child) => {
    runs.push(...collectRuns(child, nextStyle));
  });

  return runs;
}

function getAlignment(el: HTMLElement): (typeof AlignmentType)[keyof typeof AlignmentType] | undefined {
  const align = (el.style.textAlign || '').toLowerCase();
  if (align === 'center') return AlignmentType.CENTER;
  if (align === 'right') return AlignmentType.RIGHT;
  if (align === 'justify') return AlignmentType.JUSTIFIED;
  if (align === 'left') return AlignmentType.LEFT;
  return undefined;
}

function buildTable(tableEl: HTMLElement): Table {
  const rowEls = Array.from(tableEl.querySelectorAll('tr'));
  const rows = rowEls.map((tr) => {
    const cellEls = Array.from(tr.children).filter(
      (c) => c.tagName.toLowerCase() === 'td' || c.tagName.toLowerCase() === 'th'
    ) as HTMLElement[];

    const cells = cellEls.map((cell) => {
      const isHeader = cell.tagName.toLowerCase() === 'th';
      const cellParagraphs: Paragraph[] = [];
      const blockChildren = Array.from(cell.children).filter((c) =>
        ['p', 'h1', 'h2', 'h3', 'div'].includes(c.tagName.toLowerCase())
      ) as HTMLElement[];

      if (blockChildren.length > 0) {
        blockChildren.forEach((child) => {
          cellParagraphs.push(
            new Paragraph({
              alignment: getAlignment(child),
              children: collectRuns(child, isHeader ? { bold: true } : {}),
            })
          );
        });
      } else {
        cellParagraphs.push(
          new Paragraph({
            children: collectRuns(cell, isHeader ? { bold: true } : {}),
          })
        );
      }

      return new TableCell({
        shading: isHeader
          ? { type: ShadingType.CLEAR, color: 'auto', fill: 'E2E8F0' }
          : undefined,
        margins: { top: 80, bottom: 80, left: 120, right: 120 },
        children: cellParagraphs.length > 0 ? cellParagraphs : [new Paragraph('')],
      });
    });

    return new TableRow({
      children: cells.length > 0 ? cells : [new TableCell({ children: [new Paragraph('')] })],
    });
  });

  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    borders: {
      top: { style: BorderStyle.SINGLE, size: 1, color: 'CBD5E1' },
      bottom: { style: BorderStyle.SINGLE, size: 1, color: 'CBD5E1' },
      left: { style: BorderStyle.SINGLE, size: 1, color: 'CBD5E1' },
      right: { style: BorderStyle.SINGLE, size: 1, color: 'CBD5E1' },
      insideHorizontal: { style: BorderStyle.SINGLE, size: 1, color: 'CBD5E1' },
      insideVertical: { style: BorderStyle.SINGLE, size: 1, color: 'CBD5E1' },
    },
    rows: rows.length > 0 ? rows : [new TableRow({ children: [new TableCell({ children: [new Paragraph('')] })] })],
  });
}

function buildDocChildren(container: HTMLElement): (Paragraph | Table)[] {
  const children: (Paragraph | Table)[] = [];

  Array.from(container.childNodes).forEach((node) => {
    if (node.nodeType === Node.TEXT_NODE) {
      const txt = (node.textContent || '').trim();
      if (txt) {
        children.push(new Paragraph({ children: [new TextRun(txt)] }));
      }
      return;
    }

    if (node.nodeType !== Node.ELEMENT_NODE) return;
    const el = node as HTMLElement;
    const tag = el.tagName.toLowerCase();

    if (tag === 'h1' || tag === 'h2' || tag === 'h3') {
      const heading =
        tag === 'h1'
          ? HeadingLevel.HEADING_1
          : tag === 'h2'
            ? HeadingLevel.HEADING_2
            : HeadingLevel.HEADING_3;
      children.push(
        new Paragraph({
          heading,
          alignment: getAlignment(el),
          spacing: { before: 200, after: 120 },
          children: collectRuns(el, { bold: true }),
        })
      );
      return;
    }

    if (tag === 'ul' || tag === 'ol') {
      const isOrdered = tag === 'ol';
      const items = Array.from(el.children).filter((c) => c.tagName.toLowerCase() === 'li') as HTMLElement[];
      items.forEach((li, idx) => {
        const runs = collectRuns(li);
        if (isOrdered) {
          children.push(
            new Paragraph({
              indent: { left: 480 },
              spacing: { after: 80 },
              children: [new TextRun({ text: `${idx + 1}. `, bold: true }), ...runs],
            })
          );
        } else {
          children.push(
            new Paragraph({
              bullet: { level: 0 },
              spacing: { after: 80 },
              children: runs,
            })
          );
        }
      });
      return;
    }

    if (tag === 'blockquote') {
      children.push(
        new Paragraph({
          indent: { left: 480 },
          border: {
            left: { style: BorderStyle.SINGLE, size: 12, color: '2563EB', space: 10 },
          },
          spacing: { before: 120, after: 120 },
          children: collectRuns(el, { italic: true, color: '475569' }),
        })
      );
      return;
    }

    if (tag === 'table') {
      children.push(buildTable(el));
      children.push(new Paragraph({ text: '' }));
      return;
    }

    if (tag === 'hr') {
      children.push(
        new Paragraph({
          border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: 'CBD5E1' } },
          spacing: { before: 120, after: 120 },
        })
      );
      return;
    }

    // Default paragraph/div
    const runs = collectRuns(el);
    children.push(
      new Paragraph({
        alignment: getAlignment(el),
        spacing: { after: 120 },
        children: runs.length > 0 ? runs : [new TextRun('')],
      })
    );
  });

  return children.length > 0 ? children : [new Paragraph({ children: [new TextRun('')] })];
}

export async function exportWordToBase64(html: string): Promise<string> {
  const parsed = new DOMParser().parseFromString(html || '<p></p>', 'text/html');
  const children = buildDocChildren(parsed.body);

  const doc = new Document({
    sections: [
      {
        properties: {
          page: {
            margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 },
          },
        },
        children,
      },
    ],
  });

  const blob = await Packer.toBlob(doc);
  return blobToBase64(blob);
}
