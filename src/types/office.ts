export type DocKind = 'word' | 'excel' | 'ppt';

export interface StoredDocMeta {
  id: string;
  name: string;
  kind: DocKind;
  extension: string;
  updatedAt: number;
  size: number;
  sourceUri?: string;
}

export interface CellStyle {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  color?: string;
  bg?: string;
  align?: 'left' | 'center' | 'right';
  format?: 'general' | 'number' | 'currency' | 'percent';
}

export interface CellData {
  raw: string;
  style?: CellStyle;
}

export interface SheetData {
  id: string;
  name: string;
  cells: Record<string, CellData>;
  colWidths: Record<number, number>;
  rowCount: number;
  colCount: number;
}

export interface WorkbookModel {
  sheets: SheetData[];
  activeSheetIndex: number;
}

export type SlideElementType = 'text' | 'shape' | 'image';
export type ShapeKind = 'rect' | 'roundRect' | 'ellipse' | 'triangle' | 'line';

export interface SlideElement {
  id: string;
  type: SlideElementType;
  /** Position and size in percentage of 16:9 canvas (0..100) */
  x: number;
  y: number;
  w: number;
  h: number;
  text?: string;
  fontSize?: number;
  bold?: boolean;
  italic?: boolean;
  color?: string;
  align?: 'left' | 'center' | 'right';
  bg?: string;
  borderColor?: string;
  shape?: ShapeKind;
  imageData?: string;
}

export interface SlideData {
  id: string;
  background: string;
  backgroundImage?: string;
  elements: SlideElement[];
  notes?: string;
}

export interface PresentationModel {
  slides: SlideData[];
  activeSlideIndex: number;
}

export interface OpenedDocument {
  id: string;
  name: string;
  kind: DocKind;
  extension: string;
  sourceUri?: string;
  wordHtml?: string;
  wordRawBase64?: string;
  initialReadMode?: boolean;
  workbook?: WorkbookModel;
  presentation?: PresentationModel;
  dirty?: boolean;
}

export interface NativePickedFile {
  name: string;
  mimeType: string;
  uri: string;
  base64: string;
}

export interface ToastMessage {
  id: string;
  text: string;
  tone?: 'info' | 'success' | 'error';
}
