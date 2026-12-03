/**
 * src/types/documentModel.ts - Kontrak tipe TypeScript inti untuk AI DocBuilder DocumentModel,
 * Tiptap/ProseMirror JSON Bridge, dan AutoRecover Version History.
 */

export type PaperSize = 'a4' | 'f4' | 'letter' | 'legal';
export type PaperOrientation = 'portrait' | 'landscape';
export type TextAlignment = 'left' | 'center' | 'right' | 'both' | 'justify';
export type TableBorderStyle = 'grid' | 'sppd' | 'box' | 'horizontal' | 'header-only' | 'none';
export type TableBorderLine = 'solid' | 'dashed' | 'dotted' | 'double';
export type TableAlign = 'left' | 'center' | 'right';
export type CellPaddingMode = 'compact' | 'normal' | 'relaxed';
export type VerticalAlign = 'top' | 'middle' | 'bottom';
export type WrapMode = 'inline' | 'square' | 'top_bottom' | 'behind' | 'front';
export type SignatureMode = 'manual' | 'digital' | 'qr';

export interface PageMarginsCm {
  top: number;
  right: number;
  bottom: number;
  left: number;
}

export interface TextRun {
  text: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string;
  highlight?: string;
  fontSize?: number;
  fontFamily?: string;
  href?: string;
  superscript?: boolean;
  subscript?: boolean;
}

export interface SchoolProfileModel {
  unitId?: 'smk' | 'smp' | string;
  schoolName?: string;
  schoolCode?: string;
  npsn?: string;
  address?: string;
  city?: string;
  phone?: string;
  email?: string;
  website?: string;
  principalName?: string;
  principalTitle?: string;
  principalNip?: string;
  principalRank?: string;
  principalSignatureImage?: string;
  tuName?: string;
  tuTitle?: string;
  tuNip?: string;
  adminFinanceLead?: string;
  adminFinanceTitle?: string;
  adminFinanceName?: string;
  adminFinanceSignatureImage?: string;
  kopImage?: string;
  logoImage?: string;
  [key: string]: unknown;
}

export interface CellBorderSide {
  style?: TableBorderLine | 'none';
  width?: number;
  color?: string;
}

export interface CellBordersMap {
  top?: boolean | CellBorderSide;
  right?: boolean | CellBorderSide;
  bottom?: boolean | CellBorderSide;
  left?: boolean | CellBorderSide;
}

export interface RichCellParagraph {
  text?: string;
  runs?: TextRun[];
  alignment?: TextAlignment;
  qrSlot?: boolean;
  qrCaption?: string;
}

export interface TableCellObject {
  text?: string;
  runs?: TextRun[];
  paragraphs?: RichCellParagraph[];
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  alignment?: TextAlignment;
  vAlign?: VerticalAlign;
  colspan?: number;
  rowspan?: number;
  shading?: string;
  shade?: string;
  bgColor?: string;
  borders?: CellBordersMap;
  qrSlot?: boolean;
  qrCaption?: string;
  isHeader?: boolean;
}

export type TableCellInput = string | TableCellObject;

export interface LetterKopBlock {
  type: 'letterKop';
  school?: SchoolProfileModel;
  image?: string;
  showKop?: boolean;
}

export interface LetterTitleBlock {
  type: 'letterTitle';
  title: string;
  nomor?: string;
  underline?: boolean;
  alignment?: TextAlignment;
}

export interface LetterMetaRecipientBlock {
  type: 'letterMetaRecipient';
  nomor?: string;
  sifat?: string;
  lampiran?: string;
  hal?: string;
  perihal?: string;
  recipientLines?: string[];
  recipient?: string;
  dateText?: string;
}

export interface IdentityRow {
  label: string;
  value: string;
  runs?: TextRun[];
}

export interface IdentityTableBlock {
  type: 'identityTable';
  rows: IdentityRow[];
  labelWidthPct?: number;
  indentCm?: number;
}

export interface ParagraphBlock {
  type: 'paragraph';
  text?: string;
  runs?: TextRun[];
  style?: string;
  alignment?: TextAlignment;
  firstLineIndent?: number;
  leftIndent?: number;
  spaceBefore?: number;
  spaceAfter?: number;
  qrSlot?: boolean;
  qrCaption?: string;
}

export interface HeadingBlock {
  type: 'heading';
  level: 1 | 2 | 3 | 4;
  text: string;
  runs?: TextRun[];
  alignment?: TextAlignment;
}

export interface ListBlock {
  type: 'list';
  ordered: boolean;
  listStyle?: 'decimal' | 'lower-alpha' | 'upper-alpha' | 'lower-roman' | 'upper-roman' | 'disc' | string;
  items: Array<string | { text?: string; runs?: TextRun[] }>;
}

export interface TableBlock {
  type: 'table';
  rows: TableCellInput[][];
  headerRow?: boolean;
  headerBold?: boolean;
  headerShading?: string;
  borderStyle?: TableBorderStyle;
  borderLine?: TableBorderLine;
  borderColor?: string;
  borderWidth?: number;
  colWidthsPct?: number[];
  tableAlign?: TableAlign;
  tableWidthPct?: number;
  cellPadding?: CellPaddingMode;
  rowMinHeightsCm?: Array<number | null>;
}

export interface ImageBlock {
  type: 'image';
  src: string;
  alt?: string;
  caption?: string;
  widthCm?: number;
  alignment?: TextAlignment;
  wrapMode?: WrapMode;
  offsetXCm?: number;
  offsetYCm?: number;
}

export interface CalloutBlock {
  type: 'callout';
  text?: string;
  runs?: TextRun[];
  title?: string;
}

export interface DividerBlock {
  type: 'divider';
}

export interface PageBreakBlock {
  type: 'pageBreak';
}

export interface LetterSignatureBlock {
  type: 'letterSignature';
  showLeftAdminSig?: boolean;
  useAdminSigImage?: boolean;
  leftLead?: string;
  leftTitle?: string;
  leftName?: string;
  leftNip?: string;
  leftSignatureImage?: string;
  showRightKepsekSig?: boolean;
  city?: string;
  date?: string;
  title?: string;
  name: string;
  nip?: string;
  rank?: string;
  signerRole?: 'kepala_sekolah' | 'tata_usaha' | string;
  signatureMode?: SignatureMode;
  qrImage?: string;
  rightSignatureImage?: string;
  qrSizeCm?: number;
  adminSigWidthCm?: number;
  kepsekSigWidthCm?: number;
  rightSigWidthCm?: number;
  sigGapPct?: number;
  leftColPct?: number;
  adminWrapMode?: WrapMode;
  adminOffsetXCm?: number;
  adminOffsetYCm?: number;
  kepsekWrapMode?: WrapMode;
  kepsekOffsetXCm?: number;
  kepsekOffsetYCm?: number;
  qrWrapMode?: WrapMode;
  qrOffsetXCm?: number;
  qrOffsetYCm?: number;
  verificationUrl?: string;
  qrCaption?: string;
  qrSubCaption?: string;
}

export interface GenericDocumentBlock {
  type: string;
  [key: string]: unknown;
}

export type DocumentBlock =
  | LetterKopBlock
  | LetterTitleBlock
  | LetterMetaRecipientBlock
  | IdentityTableBlock
  | ParagraphBlock
  | HeadingBlock
  | ListBlock
  | TableBlock
  | ImageBlock
  | CalloutBlock
  | DividerBlock
  | PageBreakBlock
  | LetterSignatureBlock
  | GenericDocumentBlock;

export interface QrPlacement {
  pageIndex?: number;
  xCm?: number;
  yCm?: number;
  sizeCm?: number;
  wrapMode?: 'front' | 'behind' | string;
  hidden?: boolean;
  customPositioned?: boolean;
}

export interface DocumentModel {
  profile: string;
  targetUnitId?: string;
  paperSize?: PaperSize;
  orientation?: PaperOrientation;
  customMargins?: PageMarginsCm;
  fontFamily?: string;
  fontSize?: number | string;
  lineSpacing?: number | string;
  pageSetup?: Record<string, unknown>;
  meta: {
    title: string;
    author?: string;
    createdAt?: string;
    [key: string]: unknown;
  };
  letterData?: {
    templateId?: string;
    schoolProfile?: SchoolProfileModel;
    kopImage?: string;
    qrImage?: string;
    qrPlacement?: QrPlacement;
    options?: Record<string, unknown>;
    formData?: Record<string, unknown>;
    [key: string]: unknown;
  };
  blocks: DocumentBlock[];
}

export interface ProseMirrorNodeJson {
  type: string;
  attrs?: Record<string, unknown>;
  content?: ProseMirrorNodeJson[];
  marks?: Array<{ type: string; attrs?: Record<string, unknown> }>;
  text?: string;
}

export interface AutoRecoverSnapshot {
  id: string;
  docKey: string;
  title: string;
  reason: 'auto' | 'manual' | 'before_ai' | 'before_import';
  savedAt: string;
  wordCount: number;
  pageCount: number;
  pages: Array<{ id: string; html: string; isManualBreak?: boolean }>;
  docModel?: DocumentModel | null;
  letterOptions?: Record<string, unknown> | null;
}
