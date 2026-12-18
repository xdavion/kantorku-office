import mammoth from 'mammoth';
import JSZip from 'jszip';
import CFB from 'cfb';
import {
  AlignmentType,
  BorderStyle,
  Document,
  HeadingLevel,
  ImageRun,
  Packer,
  PageBreak,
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

const PAGE_BREAK_TOKEN = '__KANTORKU_PAGE_BREAK_TOKEN__';
const PAGE_BREAK_HTML = '<div data-page-break="true" class="word-page-break"></div>';

function escapeHtml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

/**
 * Normalize legacy Wingdings/Symbol Private Use Area (U+F000..U+F0FF) characters
 * and strip stray control characters that render as garbled glyphs on Android WebView.
 */
const PUA_SYMBOL_MAP: Record<number, string> = {
  0xf020: ' ',
  0xf02a: '*',
  0xf02d: '-',
  0xf03e: '>',
  0xf06e: '▪',
  0xf06f: '▫',
  0xf070: '□',
  0xf071: '❑',
  0xf075: '❖',
  0xf076: '❖',
  0xf077: '◆',
  0xf0a7: '▪',
  0xf0a8: '□',
  0xf0ae: '→',
  0xf0af: '↓',
  0xf0b0: '°',
  0xf0b1: '±',
  0xf0b2: '≥',
  0xf0b3: '≤',
  0xf0b4: '×',
  0xf0b7: '•',
  0xf0b8: '÷',
  0xf0b9: '≠',
  0xf0d8: '➢',
  0xf0de: '⇒',
  0xf0e0: '→',
  0xf0e8: '→',
  0xf0fc: '✓',
  0xf0fd: '☒',
  0xf0fe: '☑',
};

export function sanitizeDocumentText(text: string): string {
  let out = '';
  for (let i = 0; i < text.length; i++) {
    const code = text.charCodeAt(i);
    if (code >= 0xf000 && code <= 0xf0ff) {
      out += PUA_SYMBOL_MAP[code] ?? '•';
      continue;
    }
    // Skip replacement character, BOM, inline object anchors (\x01, \x08), and control chars
    if (
      code === 0xfffd ||
      code === 0xfeff ||
      (code < 0x20 && code !== 0x09 && code !== 0x0a && code !== 0x0d) ||
      (code >= 0x7f && code <= 0x9f)
    ) {
      continue;
    }
    out += text[i];
  }
  return out;
}

/**
 * Detect if an already-saved local document contains raw binary .doc garbage
 * imported by an older app version (e.g. "bjbj", "CJOJQJ", "gdpw").
 */
export function looksLikeCorruptedOldDocImport(text: string): boolean {
  if (!text) return false;
  const sample = text.slice(0, 6000);
  const hasBjbj = /bjbj/i.test(sample.slice(0, 400));
  const hasFkp = /CJOJQJ|a\$gdpw|mH!sH!/i.test(text);
  return hasBjbj || hasFkp;
}

/**
 * Clean garbled PUA/Wingdings/Symbol glyphs and override missing Windows symbol fonts
 * in a docx-preview rendered DOM container so text is always crisp on Android WebView.
 */
export function sanitizeRenderedDocxContainer(container: HTMLElement): void {
  const walker = document.createTreeWalker(container, NodeFilter.SHOW_TEXT);
  let node: Node | null = walker.nextNode();
  while (node) {
    if (node.nodeValue) {
      const cleaned = sanitizeDocumentText(node.nodeValue);
      if (cleaned !== node.nodeValue) {
        node.nodeValue = cleaned;
      }
    }
    node = walker.nextNode();
  }

  container.querySelectorAll<HTMLElement>('[style*="font-family"]').forEach((el) => {
    const ff = (el.style.fontFamily || '').toLowerCase();
    if (ff.includes('wingdings') || ff.includes('webdings') || ff.includes('symbol') || ff.includes('mt extra')) {
      el.style.fontFamily = '"Roboto", "Noto Sans", sans-serif';
    }
  });
}

function sanitizeHtmlTextNodes(html: string): string {
  const parsed = new DOMParser().parseFromString(html, 'text/html');
  const walker = document.createTreeWalker(parsed.body, NodeFilter.SHOW_TEXT);
  let node: Node | null = walker.nextNode();
  while (node) {
    if (node.nodeValue) {
      node.nodeValue = sanitizeDocumentText(node.nodeValue);
    }
    node = walker.nextNode();
  }
  return parsed.body.innerHTML;
}

function normalizePageBreakMarkers(html: string): string {
  // Replace paragraph-level markers and legacy <hr data-page-break="true"> cleanly
  let cleaned = html
    .replace(
      new RegExp(`<p[^>]*>\\s*(?:<[^>]+>\\s*)*${PAGE_BREAK_TOKEN}(?:\\s*</[^>]+>)*\\s*</p>`, 'g'),
      PAGE_BREAK_HTML
    )
    .replace(new RegExp(PAGE_BREAK_TOKEN, 'g'), '')
    .replace(/<hr\s+[^>]*data-page-break="true"[^>]*\/?>/gi, PAGE_BREAK_HTML);

  const pbPattern = '(?:<div\\s+data-page-break="true"[^>]*>\\s*</div>)';
  cleaned = cleaned
    .replace(new RegExp(`(${pbPattern}\\s*){2,}`, 'gi'), PAGE_BREAK_HTML)
    .replace(new RegExp(`^(?:\\s|<p>\\s*(?:<br\\s*/?>)?\\s*</p>)*${pbPattern}`, 'i'), '')
    .replace(new RegExp(`${pbPattern}(?:\\s|<p>\\s*(?:<br\\s*/?>)?\\s*</p>)*$`, 'i'), '');

  return cleaned.trim() || '<p></p>';
}

function decodeTextWithEncoding(bytes: Uint8Array): string {
  if (bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe) {
    return new TextDecoder('utf-16le').decode(bytes.subarray(2));
  }
  if (bytes.length >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) {
    return new TextDecoder('utf-16be').decode(bytes.subarray(2));
  }
  if (bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
    return new TextDecoder('utf-8').decode(bytes.subarray(3));
  }
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(bytes);
  } catch {
    try {
      return new TextDecoder('windows-1252').decode(bytes);
    } catch {
      return new TextDecoder('utf-8', { fatal: false }).decode(bytes);
    }
  }
}

function decodeCp1252(bytes: Uint8Array): string {
  try {
    return new TextDecoder('windows-1252').decode(bytes);
  } catch {
    let s = '';
    for (let i = 0; i < bytes.length; i++) {
      s += String.fromCharCode(bytes[i]);
    }
    return s;
  }
}

function isZipSignature(bytes: Uint8Array): boolean {
  return bytes.length >= 4 && bytes[0] === 0x50 && bytes[1] === 0x4b && bytes[2] === 0x03 && bytes[3] === 0x04;
}

function isOle2Signature(bytes: Uint8Array): boolean {
  return (
    bytes.length >= 8 &&
    bytes[0] === 0xd0 &&
    bytes[1] === 0xcf &&
    bytes[2] === 0x11 &&
    bytes[3] === 0xe0 &&
    bytes[4] === 0xa1 &&
    bytes[5] === 0xb1 &&
    bytes[6] === 0x1a &&
    bytes[7] === 0xe1
  );
}

/**
 * Strip Word binary field codes (\x13 ... \x14 visible text \x15)
 * so HYPERLINK, TOC, PAGE, MERGEFIELD instructions don't leak into visible text.
 */
function stripBinaryWordFields(raw: string): string {
  let out = '';
  let fieldDepth = 0;
  let inResult = false;
  const resultStack: boolean[] = [];

  for (let i = 0; i < raw.length; i++) {
    const ch = raw.charCodeAt(i);
    if (ch === 0x13) {
      resultStack.push(inResult);
      fieldDepth++;
      inResult = false;
      continue;
    }
    if (ch === 0x14 && fieldDepth > 0) {
      inResult = true;
      continue;
    }
    if (ch === 0x15 && fieldDepth > 0) {
      fieldDepth--;
      inResult = resultStack.pop() ?? false;
      continue;
    }
    if (fieldDepth === 0 || inResult) {
      out += raw[i];
    }
  }
  return out;
}

function convertBinaryWordTextToHtml(rawText: string): string {
  const cleaned = stripBinaryWordFields(rawText);
  const parts: string[] = [];
  let tableRows: string[][] = [];
  let currentCells: string[] = [];
  let currentLine = '';

  const flushTable = () => {
    if (tableRows.length === 0) return;
    const maxCols = Math.max(...tableRows.map((r) => r.length), 1);
    const rowsHtml = tableRows
      .map((row, rowIdx) => {
        const tag = rowIdx === 0 ? 'th' : 'td';
        const cells = Array.from({ length: maxCols }, (_, c) => {
          const val = sanitizeDocumentText(row[c] || '').trim();
          return `<${tag}>${val ? escapeHtml(val) : '<br />'}</${tag}>`;
        }).join('');
        return `<tr>${cells}</tr>`;
      })
      .join('');
    parts.push(`<table>${rowsHtml}</table>`);
    tableRows = [];
  };

  const flushParagraph = () => {
    flushTable();
    const text = sanitizeDocumentText(currentLine).replace(/\u000b/g, '\n');
    currentLine = '';
    if (text.trim().length === 0) {
      parts.push('<p><br /></p>');
    } else {
      const htmlLine = text
        .split('\n')
        .map((seg) => escapeHtml(seg))
        .join('<br />');
      parts.push(`<p>${htmlLine}</p>`);
    }
  };

  for (let i = 0; i < cleaned.length; i++) {
    const ch = cleaned.charCodeAt(i);
    if (ch === 0x07) {
      // Cell mark or end-of-row mark in binary .doc
      if (currentLine.length === 0 && currentCells.length > 0) {
        tableRows.push(currentCells);
        currentCells = [];
      } else {
        currentCells.push(currentLine);
        currentLine = '';
      }
      continue;
    }
    if (ch === 0x0c) {
      // Page break / Section break
      if (currentLine.trim().length > 0) flushParagraph();
      else flushTable();
      parts.push(PAGE_BREAK_HTML);
      continue;
    }
    if (ch === 0x0d || ch === 0x0a) {
      if (ch === 0x0d && cleaned.charCodeAt(i + 1) === 0x0a) i++;
      if (currentCells.length > 0) {
        if (currentLine.trim().length > 0) currentCells.push(currentLine);
        tableRows.push(currentCells);
        currentCells = [];
        currentLine = '';
      } else {
        flushParagraph();
      }
      continue;
    }
    if (ch === 0x0b) {
      currentLine += '\n';
      continue;
    }
    if (ch === 0x09) {
      currentLine += '    ';
      continue;
    }
    if (ch >= 0x20 || ch === 0x09) {
      currentLine += cleaned[i];
    }
  }

  if (currentCells.length > 0) {
    if (currentLine.trim().length > 0) currentCells.push(currentLine);
    tableRows.push(currentCells);
  }
  flushTable();
  if (currentLine.trim().length > 0) {
    flushParagraph();
  }

  return normalizePageBreakMarkers(parts.join(''));
}

/**
 * Parse legacy Word 97-2003 binary .doc (OLE2 Compound File Binary Format)
 * using FIB + Clx Piece Table (PlcPcd) so text is extracted cleanly without garbled bytes.
 */
function parseBinaryDocToHtml(bytes: Uint8Array): string | null {
  try {
    const container = CFB.read(bytes, { type: 'array' });
    const wordEntry = CFB.find(container, '/WordDocument');
    if (!wordEntry || !wordEntry.content) return null;

    const wordBuf = new Uint8Array(wordEntry.content as Uint8Array);
    if (wordBuf.length < 0x200) return null;

    const view = new DataView(wordBuf.buffer, wordBuf.byteOffset, wordBuf.byteLength);
    const wIdent = view.getUint16(0x0000, true);
    if (wIdent !== 0xa5ec && wIdent !== 0xa5dc) return null;

    const nFib = view.getUint16(0x0002, true);
    const flags = view.getUint16(0x000a, true);
    const isEncrypted = (flags & 0x0100) !== 0;
    if (isEncrypted) {
      return '<p>Dokumen .doc ini terenkripsi/dilindungi kata sandi sehingga tidak dapat dibaca langsung.</p>';
    }

    const use1Table = (flags & 0x0200) !== 0;
    const tableCandidates = [
      CFB.find(container, use1Table ? '/1Table' : '/0Table'),
      CFB.find(container, use1Table ? '/0Table' : '/1Table'),
    ].filter((e): e is NonNullable<typeof e> => Boolean(e && e.content));

    // Dynamically compute FIB offsets from csw and cslw (works across Word 97/2000/2002/2003)
    const csw = view.getUint16(0x0020, true);
    const fibRgLwStart = 0x0022 + csw * 2;
    const cslw = fibRgLwStart + 2 <= wordBuf.length ? view.getUint16(fibRgLwStart, true) : 22;
    const ccpTextOffset = fibRgLwStart + 2 + 3 * 4;
    const fibRgFcLcbStart = fibRgLwStart + 2 + cslw * 4;
    const fcClxOffset = fibRgFcLcbStart + 2 + 33 * 8;

    const ccpText = ccpTextOffset + 4 <= wordBuf.length ? view.getUint32(ccpTextOffset, true) : 0;
    const fcClx =
      fcClxOffset + 8 <= wordBuf.length ? view.getUint32(fcClxOffset, true) : view.getUint32(0x01a2, true);
    const lcbClx =
      fcClxOffset + 8 <= wordBuf.length ? view.getUint32(fcClxOffset + 4, true) : view.getUint32(0x01a6, true);

    for (const tableEntry of tableCandidates) {
      const tableBuf = new Uint8Array(tableEntry.content as Uint8Array);
      const tableView = new DataView(tableBuf.buffer, tableBuf.byteOffset, tableBuf.byteLength);

      if (lcbClx > 0 && fcClx + lcbClx <= tableBuf.length) {
        let pos = fcClx;
        const clxEnd = fcClx + lcbClx;

        // Skip optional Prc structures (clxt == 0x01)
        while (pos < clxEnd && tableBuf[pos] === 0x01) {
          pos += 1;
          if (pos + 2 > clxEnd) break;
          const cbGrpprl = tableView.getInt16(pos, true);
          pos += 2 + Math.max(0, cbGrpprl);
        }

        // Pcdt structure (clxt == 0x02)
        if (pos < clxEnd && tableBuf[pos] === 0x02 && pos + 5 <= clxEnd) {
          pos += 1;
          const lcbPcdt = tableView.getUint32(pos, true);
          pos += 4;

          if (lcbPcdt >= 12 && pos + lcbPcdt <= tableBuf.length) {
            const pieceCount = Math.floor((lcbPcdt - 4) / 12);
            const pcdStart = pos + (pieceCount + 1) * 4;
            let extracted = '';

            for (let i = 0; i < pieceCount; i++) {
              const cpStart = tableView.getUint32(pos + i * 4, true);
              const cpEnd = tableView.getUint32(pos + (i + 1) * 4, true);
              if (cpEnd <= cpStart) continue;
              if (ccpText > 0 && cpStart >= ccpText) break;

              const effectiveEnd = ccpText > 0 ? Math.min(cpEnd, ccpText) : cpEnd;
              const charLen = effectiveEnd - cpStart;
              const pcdOffset = pcdStart + i * 8;
              if (pcdOffset + 6 > tableBuf.length) break;

              const fcRaw = tableView.getUint32(pcdOffset + 2, true);
              const isCompressed = (fcRaw & 0x40000000) !== 0;

              if (isCompressed) {
                const byteOffset = (fcRaw & 0x3fffffff) >>> 1;
                const byteEnd = Math.min(wordBuf.length, byteOffset + charLen);
                if (byteOffset < wordBuf.length) {
                  extracted += decodeCp1252(wordBuf.subarray(byteOffset, byteEnd));
                }
              } else {
                const byteOffset = fcRaw & 0x3fffffff;
                const byteEnd = Math.min(wordBuf.length, byteOffset + charLen * 2);
                if (byteOffset < wordBuf.length) {
                  extracted += new TextDecoder('utf-16le').decode(wordBuf.subarray(byteOffset, byteEnd));
                }
              }
            }

            if (extracted.trim().length > 0) {
              return convertBinaryWordTextToHtml(extracted);
            }
          }
        }
      }
    }

    // Only use fcMin..fcMac direct text slice for genuinely old Word 6/95 files (nFib < 0x00C0).
    // In Word 97-2003 (nFib >= 0x00C0), 0x0018 is lKey (0) and 0x001C is NOT fcMac!
    if (nFib < 0x00c0) {
      const fcMin = view.getUint32(0x0018, true);
      const fcMac = view.getUint32(0x001c, true);
      if (fcMin >= 0x100 && fcMac > fcMin && fcMac <= wordBuf.length) {
        const slice = wordBuf.subarray(fcMin, fcMac);
        const raw = decodeCp1252(slice);
        if (raw.trim().length > 0) {
          return convertBinaryWordTextToHtml(raw);
        }
      }
    }
  } catch {
    // fall through
  }
  return null;
}

/**
 * Clean RTF-to-HTML parser for .rtf files (or .doc files that are actually RTF).
 */
function parseRtfToHtml(rtf: string): string {
  const SKIP_DESTINATIONS = new Set([
    'fonttbl',
    'colortbl',
    'stylesheet',
    'info',
    'pict',
    'object',
    'header',
    'footer',
    'headerl',
    'headerr',
    'headerf',
    'footerl',
    'footerr',
    'footerf',
    'listtable',
    'listoverridetable',
    'revtbl',
    'rsidtbl',
    'mmathPr',
    'fldinst',
    'datafield',
    'themedata',
    'colorschememapping',
    'latentstyles',
    'datastore',
    'xmlnstbl',
  ]);

  interface RtfState {
    skip: boolean;
    uc: number;
    bold: boolean;
    italic: boolean;
    underline: boolean;
  }

  const stack: RtfState[] = [];
  let state: RtfState = { skip: false, uc: 1, bold: false, italic: false, underline: false };
  const paragraphs: string[] = [];
  let currentPara = '';

  const pushText = (txt: string) => {
    if (state.skip || !txt) return;
    const clean = sanitizeDocumentText(txt);
    if (!clean) return;
    let wrapped = escapeHtml(clean);
    if (state.underline) wrapped = `<u>${wrapped}</u>`;
    if (state.italic) wrapped = `<em>${wrapped}</em>`;
    if (state.bold) wrapped = `<strong>${wrapped}</strong>`;
    currentPara += wrapped;
  };

  const flushPara = () => {
    paragraphs.push(`<p>${currentPara || '<br />'}</p>`);
    currentPara = '';
  };

  let i = 0;
  const len = rtf.length;
  while (i < len) {
    const ch = rtf[i];
    if (ch === '{') {
      stack.push({ ...state });
      i++;
      continue;
    }
    if (ch === '}') {
      state = stack.pop() || { skip: false, uc: 1, bold: false, italic: false, underline: false };
      i++;
      continue;
    }
    if (ch === '\r' || ch === '\n') {
      i++;
      continue;
    }
    if (ch === '\\') {
      i++;
      if (i >= len) break;
      const next = rtf[i];

      // Ignorable destination \*
      if (next === '*') {
        state.skip = true;
        i++;
        continue;
      }
      // Hex escape \'hh (Windows-1252)
      if (next === "'" && i + 2 < len) {
        const hex = rtf.slice(i + 1, i + 3);
        const byteVal = parseInt(hex, 16);
        if (!Number.isNaN(byteVal)) {
          pushText(decodeCp1252(new Uint8Array([byteVal])));
        }
        i += 3;
        continue;
      }
      // Escaped literal characters
      if (next === '\\' || next === '{' || next === '}') {
        pushText(next);
        i++;
        continue;
      }
      if (next === '~') {
        pushText('\u00A0');
        i++;
        continue;
      }
      if (next === '_' || next === '-') {
        pushText('-');
        i++;
        continue;
      }
      if (next === '\r' || next === '\n') {
        if (!state.skip) flushPara();
        i++;
        continue;
      }

      // Control word
      if (/[a-zA-Z]/.test(next)) {
        let word = '';
        while (i < len && /[a-zA-Z]/.test(rtf[i])) {
          word += rtf[i++];
        }
        let paramStr = '';
        if (i < len && (rtf[i] === '-' || /[0-9]/.test(rtf[i]))) {
          if (rtf[i] === '-') paramStr += rtf[i++];
          while (i < len && /[0-9]/.test(rtf[i])) {
            paramStr += rtf[i++];
          }
        }
        if (i < len && rtf[i] === ' ') i++;

        const param = paramStr ? parseInt(paramStr, 10) : null;

        if (SKIP_DESTINATIONS.has(word)) {
          state.skip = true;
        } else if (word === 'uc' && param !== null) {
          state.uc = Math.max(0, param);
        } else if (word === 'u' && param !== null) {
          const codePoint = param < 0 ? param + 65536 : param;
          pushText(String.fromCharCode(codePoint));
          // Skip fallback characters according to \ucN
          let skipped = 0;
          while (skipped < state.uc && i < len) {
            if (rtf[i] === '\\' && rtf[i + 1] === "'" && i + 3 < len) {
              i += 4;
            } else if (rtf[i] !== '{' && rtf[i] !== '}') {
              i++;
            } else {
              break;
            }
            skipped++;
          }
        } else if (!state.skip) {
          if (word === 'par') flushPara();
          else if (word === 'line') currentPara += '<br />';
          else if (word === 'tab') pushText('    ');
          else if (word === 'page') {
            if (currentPara) flushPara();
            paragraphs.push(PAGE_BREAK_HTML);
          } else if (word === 'b') state.bold = param !== 0;
          else if (word === 'i') state.italic = param !== 0;
          else if (word === 'ul') state.underline = param !== 0;
          else if (word === 'ulnone') state.underline = false;
          else if (word === 'plain') {
            state.bold = false;
            state.italic = false;
            state.underline = false;
          }
        }
        continue;
      }

      i++;
      continue;
    }

    pushText(ch);
    i++;
  }

  if (currentPara) flushPara();
  return normalizePageBreakMarkers(paragraphs.join(''));
}

function decodeQuotedPrintable(input: string): string {
  const unfolded = input.replace(/=\r?\n/g, '');
  const bytes: number[] = [];
  for (let i = 0; i < unfolded.length; i++) {
    if (unfolded[i] === '=' && i + 2 < unfolded.length && /^[0-9A-Fa-f]{2}$/.test(unfolded.slice(i + 1, i + 3))) {
      bytes.push(parseInt(unfolded.slice(i + 1, i + 3), 16));
      i += 2;
    } else {
      bytes.push(unfolded.charCodeAt(i) & 0xff);
    }
  }
  return decodeTextWithEncoding(new Uint8Array(bytes));
}

function parseHtmlDocumentToCleanHtml(rawHtml: string): string {
  let html = rawHtml;
  if (/MIME-Version:\s*1\.0/i.test(html.slice(0, 500))) {
    const htmlPartIdx = html.search(/Content-Type:\s*text\/html/i);
    if (htmlPartIdx >= 0) {
      const part = html.slice(htmlPartIdx);
      const isQp = /Content-Transfer-Encoding:\s*quoted-printable/i.test(part.slice(0, 400));
      const bodyStart = part.search(/\r?\n\r?\n/);
      if (bodyStart >= 0) {
        let body = part.slice(bodyStart + 2);
        const nextBoundary = body.search(/\r?\n------=_/);
        if (nextBoundary > 0) body = body.slice(0, nextBoundary);
        html = isQp ? decodeQuotedPrintable(body) : body;
      }
    }
  }

  const doc = new DOMParser().parseFromString(html, 'text/html');
  doc.querySelectorAll('script, style, meta, link, title, xml, o\\:p').forEach((el) => {
    if (el.tagName.toLowerCase() === 'o:p') {
      el.replaceWith(...Array.from(el.childNodes));
    } else {
      el.remove();
    }
  });

  // Preserve CSS page breaks from Word-exported HTML
  doc.querySelectorAll('*').forEach((el) => {
    const style = (el.getAttribute('style') || '').toLowerCase();
    if (style.includes('page-break-before:always') || style.includes('page-break-before: always')) {
      const hr = doc.createElement('hr');
      hr.setAttribute('data-page-break', 'true');
      el.parentNode?.insertBefore(hr, el);
    }
  });

  const bodyHtml = doc.body?.innerHTML || '<p></p>';
  return normalizePageBreakMarkers(sanitizeHtmlTextNodes(bodyHtml));
}

/**
 * Preprocess word/document.xml inside a .docx ZIP so explicit and last-rendered
 * Word page breaks survive Mammoth conversion as visible page separators.
 */
async function preprocessDocxWithPageBreaks(bytes: Uint8Array): Promise<ArrayBuffer> {
  const zip = await JSZip.loadAsync(bytes);
  const docFile = zip.file('word/document.xml');
  if (!docFile) {
    return bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
  }

  const xmlText = await docFile.async('string');
  const parser = new DOMParser();
  const xml = parser.parseFromString(xmlText, 'application/xml');
  const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

  const makeBreakParagraph = (): Element => {
    const p = xml.createElementNS(W_NS, 'w:p');
    const r = xml.createElementNS(W_NS, 'w:r');
    const t = xml.createElementNS(W_NS, 'w:t');
    t.textContent = PAGE_BREAK_TOKEN;
    r.appendChild(t);
    p.appendChild(r);
    return p;
  };

  const isInsideTable = (el: Element): boolean => {
    let cur: Node | null = el.parentNode;
    while (cur && cur.nodeType === Node.ELEMENT_NODE) {
      if ((cur as Element).localName === 'tbl') return true;
      cur = cur.parentNode;
    }
    return false;
  };

  const findAncestorParagraph = (el: Element): Element | null => {
    let cur: Node | null = el.parentNode;
    while (cur && cur.nodeType === Node.ELEMENT_NODE) {
      if ((cur as Element).localName === 'p') return cur as Element;
      cur = cur.parentNode;
    }
    return null;
  };

  // Convert <w:sym w:char="F0B7"/> symbols into standard Unicode <w:t> runs
  const symNodes = Array.from(xml.getElementsByTagNameNS('*', 'sym'));
  symNodes.forEach((sym) => {
    const hex = sym.getAttributeNS(W_NS, 'char') || sym.getAttribute('w:char') || sym.getAttribute('char') || '';
    const code = parseInt(hex, 16);
    if (!Number.isNaN(code)) {
      const mapped = PUA_SYMBOL_MAP[code] || PUA_SYMBOL_MAP[0xf000 | (code & 0xff)] || '•';
      const t = xml.createElementNS(W_NS, 'w:t');
      t.textContent = mapped;
      sym.parentNode?.replaceChild(t, sym);
    }
  });

  // 1. Paragraphs with <w:pageBreakBefore/> or section breaks in <w:pPr><w:sectPr>
  const paragraphs = Array.from(xml.getElementsByTagNameNS('*', 'p'));
  paragraphs.forEach((p) => {
    if (isInsideTable(p)) return;
    const pPr = Array.from(p.children).find((c) => c.localName === 'pPr');
    if (!pPr) return;

    const pbb = Array.from(pPr.children).find((c) => c.localName === 'pageBreakBefore');
    if (pbb) {
      const val = (pbb.getAttributeNS(W_NS, 'val') || pbb.getAttribute('w:val') || '').toLowerCase();
      if (val !== '0' && val !== 'false') {
        p.parentNode?.insertBefore(makeBreakParagraph(), p);
      }
    }

    const sectPr = Array.from(pPr.children).find((c) => c.localName === 'sectPr');
    if (sectPr) {
      const typeEl = Array.from(sectPr.children).find((c) => c.localName === 'type');
      const sectType = (typeEl?.getAttributeNS(W_NS, 'val') || typeEl?.getAttribute('w:val') || '').toLowerCase();
      if (sectType !== 'continuous') {
        p.parentNode?.insertBefore(makeBreakParagraph(), p.nextSibling);
      }
    }
  });

  // 2. Explicit <w:br w:type="page"/> -> insert clean paragraph break after its paragraph (or before if at start)
  const brNodes = Array.from(xml.getElementsByTagNameNS('*', 'br'));
  brNodes.forEach((br) => {
    const brType = (br.getAttributeNS(W_NS, 'type') || br.getAttribute('w:type') || '').toLowerCase();
    if (brType !== 'page' || isInsideTable(br)) return;
    const para = findAncestorParagraph(br);
    if (para && para.parentNode) {
      para.parentNode.insertBefore(makeBreakParagraph(), para.nextSibling);
    }
  });

  // 3. Automatic Word <w:lastRenderedPageBreak/> -> insert clean paragraph break before its paragraph
  const lrpbNodes = Array.from(xml.getElementsByTagNameNS('*', 'lastRenderedPageBreak'));
  const lrpbSeen = new Set<Element>();
  lrpbNodes.forEach((lrpb) => {
    if (isInsideTable(lrpb)) return;
    const para = findAncestorParagraph(lrpb);
    if (para && para.parentNode && !lrpbSeen.has(para)) {
      lrpbSeen.add(para);
      para.parentNode.insertBefore(makeBreakParagraph(), para);
    }
  });

  const serialized = new XMLSerializer().serializeToString(xml);
  zip.file('word/document.xml', serialized);
  return zip.generateAsync({ type: 'arraybuffer' });
}

function parseWordXmlToHtml(xmlText: string): string {
  const xml = new DOMParser().parseFromString(xmlText, 'application/xml');
  const body = xml.getElementsByTagNameNS('*', 'body')[0] || xml.documentElement;
  const parts: string[] = [];

  Array.from(body.children).forEach((child) => {
    const local = child.localName;
    if (local === 'p') {
      const hasBreakBefore = Array.from(child.getElementsByTagNameNS('*', 'pageBreakBefore')).length > 0;
      if (hasBreakBefore) parts.push(PAGE_BREAK_HTML);

      const hasInlinePageBreak =
        Array.from(child.getElementsByTagNameNS('*', 'br')).some(
          (b) => (b.getAttribute('w:type') || b.getAttribute('type') || '').toLowerCase() === 'page'
        ) || child.getElementsByTagNameNS('*', 'lastRenderedPageBreak').length > 0;

      const texts = Array.from(child.getElementsByTagNameNS('*', 't'))
        .map((t) => t.textContent || '')
        .join('');
      const clean = sanitizeDocumentText(texts);

      if (hasInlinePageBreak && !clean.trim()) {
        parts.push(PAGE_BREAK_HTML);
      } else {
        if (hasInlinePageBreak) parts.push(PAGE_BREAK_HTML);
        parts.push(`<p>${clean ? escapeHtml(clean) : '<br />'}</p>`);
      }
    } else if (local === 'tbl') {
      const trs = Array.from(child.children).filter((c) => c.localName === 'tr');
      const rowsHtml = trs
        .map((tr, rIdx) => {
          const tcs = Array.from(tr.children).filter((c) => c.localName === 'tc');
          const tag = rIdx === 0 ? 'th' : 'td';
          const cells = tcs
            .map((tc) => {
              const cellText = sanitizeDocumentText(
                Array.from(tc.getElementsByTagNameNS('*', 't'))
                  .map((t) => t.textContent || '')
                  .join('')
              );
              return `<${tag}>${cellText ? escapeHtml(cellText) : '<br />'}</${tag}>`;
            })
            .join('');
          return `<tr>${cells}</tr>`;
        })
        .join('');
      parts.push(`<table>${rowsHtml}</table>`);
    }
  });

  return normalizePageBreakMarkers(parts.join(''));
}

export async function importWordFromBase64(base64: string, filename: string): Promise<string> {
  const lower = filename.toLowerCase();
  const bytes = base64ToUint8Array(base64);

  // Peek header string for magic format sniffing (handles misnamed .doc files that are RTF/HTML/XML)
  const headText = new TextDecoder('utf-8', { fatal: false }).decode(bytes.subarray(0, Math.min(bytes.length, 1024))).trimStart();

  // 1. Plain text / Markdown
  if (lower.endsWith('.txt') || lower.endsWith('.md')) {
    const text = sanitizeDocumentText(decodeTextWithEncoding(bytes));
    const lines = text.split(/\r?\n/);
    return lines.map((line) => `<p>${line ? escapeHtml(line) : '<br />'}</p>`).join('');
  }

  // 2. RTF (even if saved with .doc extension)
  if (lower.endsWith('.rtf') || headText.startsWith('{\\rtf')) {
    const rtfText = decodeCp1252(bytes);
    return parseRtfToHtml(rtfText);
  }

  // 3. HTML / MHTML (even if saved with .doc extension)
  if (
    lower.endsWith('.html') ||
    lower.endsWith('.htm') ||
    /^<!doctype\s+html/i.test(headText) ||
    /^<html[\s>]/i.test(headText) ||
    /^MIME-Version:\s*1\.0/i.test(headText)
  ) {
    return parseHtmlDocumentToCleanHtml(decodeTextWithEncoding(bytes));
  }

  // 4. Word 2003 XML (.xml / WordprocessingML saved as .doc)
  if (headText.startsWith('<?xml') && headText.includes('wordDocument')) {
    return parseWordXmlToHtml(decodeTextWithEncoding(bytes));
  }

  // 5. Binary Word 97-2003 (.doc OLE2 CFBF)
  if (isOle2Signature(bytes)) {
    const docHtml = parseBinaryDocToHtml(bytes);
    if (docHtml && docHtml.trim().length > 0) {
      return docHtml;
    }
  }

  // 6. Standard OOXML .docx (ZIP) via Mammoth + Page Break preservation
  if (isZipSignature(bytes) || lower.endsWith('.docx')) {
    try {
      const processedBuffer = await preprocessDocxWithPageBreaks(bytes);
      const result = await mammoth.convertToHtml(
        { arrayBuffer: processedBuffer },
        {
          convertImage: mammoth.images.imgElement(async (image) => {
            const imgBase64 = await image.read('base64');
            return { src: `data:${image.contentType};base64,${imgBase64}` };
          }),
        }
      );
      if (result.value && result.value.trim().length > 0) {
        return normalizePageBreakMarkers(sanitizeHtmlTextNodes(result.value));
      }
    } catch {
      // Fallback to direct raw OOXML XML extraction below
    }

    try {
      const zip = await JSZip.loadAsync(bytes);
      const docXml = await zip.file('word/document.xml')?.async('string');
      if (docXml) {
        return parseWordXmlToHtml(docXml);
      }
    } catch {
      // fall through
    }
  }

  // 7. Safe fallback: avoid dumping raw binary garbage as garbled characters
  if (isOle2Signature(bytes) || isZipSignature(bytes)) {
    return '<p>Format dokumen biner ini tidak dapat diekstrak sepenuhnya. Coba simpan ulang dokumen sebagai .docx di Microsoft Word lalu buka kembali.</p>';
  }
  const fallbackText = sanitizeDocumentText(decodeTextWithEncoding(bytes)).trim();
  if (fallbackText) {
    return fallbackText
      .split(/\r?\n+/)
      .slice(0, 400)
      .map((line) => `<p>${escapeHtml(line)}</p>`)
      .join('');
  }
  return '<p></p>';
}

export function isDocxBase64(base64: string): boolean {
  try {
    const bytes = base64ToUint8Array(base64.slice(0, 16));
    return isZipSignature(bytes);
  } catch {
    return false;
  }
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

    if (el.getAttribute('data-page-break') === 'true') {
      children.push(new Paragraph({ children: [new PageBreak()] }));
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
