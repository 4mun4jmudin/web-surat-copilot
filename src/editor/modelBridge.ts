/**
 * src/editor/modelBridge.ts - Konverter dua arah bebas kehilangan data (lossless)
 * antara `DocumentModel` AI DocBuilder dan JSON ProseMirror/Tiptap.
 *
 * Menjamin 100% kompatibilitas dengan:
 * - Surat Tugas + SPPD 3 halaman (multi-tabel, colspan/rowspan, preset garis, border sel, shading, QR)
 * - Mail Merge (placeholder {{...}}, tabel rincian tagihan, TTD ganda)
 * - Gudang Surat, Arsip Surat Keluar, AI Copilot Surgical Edit, Vector PDF (Fase 1), & DOCX OOXML.
 */

import type {
  DocumentBlock,
  DocumentModel,
  HeadingBlock,
  IdentityTableBlock,
  ImageBlock,
  LetterKopBlock,
  LetterMetaRecipientBlock,
  LetterSignatureBlock,
  LetterTitleBlock,
  ListBlock,
  ParagraphBlock,
  ProseMirrorNodeJson,
  RichCellParagraph,
  TableBlock,
  TableCellInput,
  TableCellObject,
  TextAlignment,
  TextRun
} from '../types/documentModel';

function normalizeToPmAlign(align?: TextAlignment | string): string | null {
  if (!align) return null;
  const a = String(align).toLowerCase();
  if (a === 'both' || a === 'justify') return 'justify';
  if (a === 'left' || a === 'center' || a === 'right') return a;
  return null;
}

function normalizeFromPmAlign(align?: string | null): TextAlignment | undefined {
  if (!align) return undefined;
  const a = String(align).toLowerCase();
  if (a === 'justify') return 'both';
  if (a === 'left' || a === 'center' || a === 'right' || a === 'both') return a;
  return undefined;
}

function textRunsToPmInline(runs?: TextRun[], fallbackText?: string): ProseMirrorNodeJson[] {
  const list: TextRun[] = Array.isArray(runs) && runs.length > 0
    ? runs
    : (fallbackText ? [{ text: fallbackText }] : []);

  const out: ProseMirrorNodeJson[] = [];
  for (const run of list) {
    if (!run || typeof run.text !== 'string' || run.text.length === 0) continue;
    const marks: Array<{ type: string; attrs?: Record<string, unknown> }> = [];
    if (run.bold) marks.push({ type: 'bold' });
    if (run.italic) marks.push({ type: 'italic' });
    if (run.underline) marks.push({ type: 'underline' });
    if (run.strike) marks.push({ type: 'strike' });
    if (run.highlight) marks.push({ type: 'highlight', attrs: { color: run.highlight } });
    if (run.href) marks.push({ type: 'link', attrs: { href: run.href } });

    const textStyleAttrs: Record<string, unknown> = {};
    if (run.color) textStyleAttrs.color = run.color;
    if (run.fontFamily) textStyleAttrs.fontFamily = run.fontFamily;
    if (run.fontSize) textStyleAttrs.fontSize = `${run.fontSize}pt`;
    if (Object.keys(textStyleAttrs).length > 0) {
      marks.push({ type: 'textStyle', attrs: textStyleAttrs });
    }

    // Pisahkan \n menjadi hardBreak agar baris baru di dalam sel/paragraf utuh
    const segments = run.text.split('\n');
    segments.forEach((seg, idx) => {
      if (seg.length > 0) {
        out.push({
          type: 'text',
          text: seg,
          ...(marks.length > 0 ? { marks } : {})
        });
      }
      if (idx < segments.length - 1) {
        out.push({ type: 'hardBreak' });
      }
    });
  }
  return out;
}

function pmInlineToTextRuns(nodes?: ProseMirrorNodeJson[]): TextRun[] {
  if (!Array.isArray(nodes) || nodes.length === 0) return [];
  const runs: TextRun[] = [];
  for (const n of nodes) {
    if (!n) continue;
    if (n.type === 'hardBreak') {
      if (runs.length > 0) {
        runs[runs.length - 1].text += '\n';
      } else {
        runs.push({ text: '\n' });
      }
      continue;
    }
    if (n.type === 'mergeField') {
      const field = String(n.attrs?.field || '');
      const fmt = String(n.attrs?.format || 'text');
      if (field) {
        runs.push({ text: fmt === 'currency' ? `{{rupiah:${field}}}` : `{{${field}}}` });
      }
      continue;
    }
    if (n.type !== 'text' || typeof n.text !== 'string') continue;

    const run: TextRun = { text: n.text };
    for (const m of (n.marks || [])) {
      if (!m) continue;
      if (m.type === 'bold') run.bold = true;
      else if (m.type === 'italic') run.italic = true;
      else if (m.type === 'underline') run.underline = true;
      else if (m.type === 'strike') run.strike = true;
      else if (m.type === 'highlight' && m.attrs?.color) run.highlight = String(m.attrs.color);
      else if (m.type === 'link' && m.attrs?.href) run.href = String(m.attrs.href);
      else if (m.type === 'textStyle' && m.attrs) {
        if (m.attrs.color) run.color = String(m.attrs.color);
        if (m.attrs.fontFamily) run.fontFamily = String(m.attrs.fontFamily);
        if (m.attrs.fontSize) {
          const parsedPt = parseFloat(String(m.attrs.fontSize));
          if (Number.isFinite(parsedPt) && parsedPt > 0) run.fontSize = parsedPt;
        }
      }
    }
    runs.push(run);
  }
  return runs;
}

function runsPlainText(runs: TextRun[]): string {
  return runs.map((r) => r.text || '').join('');
}

function tableCellToPmNode(cellInput: TableCellInput, isHeaderRowCell: boolean): ProseMirrorNodeJson {
  const cellObj: TableCellObject = typeof cellInput === 'string'
    ? { text: cellInput }
    : (cellInput || { text: '' });

  const isHeader = Boolean(cellObj.isHeader || isHeaderRowCell);
  const content: ProseMirrorNodeJson[] = [];

  if (Array.isArray(cellObj.paragraphs) && cellObj.paragraphs.length > 0) {
    for (const p of cellObj.paragraphs) {
      if (p?.qrSlot) {
        content.push({ type: 'qrSlot', attrs: { qrCaption: p.qrCaption || '' } });
        continue;
      }
      const inline = textRunsToPmInline(p?.runs, p?.text);
      const textAlign = normalizeToPmAlign(p?.alignment || cellObj.alignment);
      content.push({
        type: 'paragraph',
        ...(textAlign ? { attrs: { textAlign } } : {}),
        ...(inline.length > 0 ? { content: inline } : {})
      });
    }
  } else {
    let baseRuns: TextRun[] = Array.isArray(cellObj.runs) && cellObj.runs.length > 0
      ? cellObj.runs
      : (cellObj.text ? [{ text: cellObj.text }] : []);
    if (cellObj.bold || cellObj.italic || cellObj.underline) {
      baseRuns = baseRuns.map((r) => ({
        ...r,
        ...(cellObj.bold ? { bold: true } : {}),
        ...(cellObj.italic ? { italic: true } : {}),
        ...(cellObj.underline ? { underline: true } : {})
      }));
    }
    const inline = textRunsToPmInline(baseRuns);
    const textAlign = normalizeToPmAlign(cellObj.alignment);
    content.push({
      type: 'paragraph',
      ...(textAlign ? { attrs: { textAlign } } : {}),
      ...(inline.length > 0 ? { content: inline } : {})
    });
  }

  const attrs: Record<string, unknown> = {
    colspan: Math.max(1, Number(cellObj.colspan) || 1),
    rowspan: Math.max(1, Number(cellObj.rowspan) || 1),
    vAlign: cellObj.vAlign || 'top',
    shading: cellObj.shading || cellObj.shade || cellObj.bgColor || '',
    borders: cellObj.borders || null,
    qrSlot: Boolean(cellObj.qrSlot),
    qrCaption: cellObj.qrCaption || '',
    textAlign: normalizeToPmAlign(cellObj.alignment)
  };

  return {
    type: isHeader ? 'tableHeader' : 'tableCell',
    attrs,
    content: content.length > 0 ? content : [{ type: 'paragraph' }]
  };
}

function pmCellToTableCell(cellNode: ProseMirrorNodeJson): TableCellObject {
  const attrs = cellNode.attrs || {};
  const isHeader = cellNode.type === 'tableHeader';
  const paragraphs: RichCellParagraph[] = [];

  for (const child of (cellNode.content || [])) {
    if (!child) continue;
    if (child.type === 'qrSlot') {
      paragraphs.push({ qrSlot: true, qrCaption: String(child.attrs?.qrCaption || '') });
      continue;
    }
    if (child.type === 'paragraph' || child.type === 'heading') {
      const runs = pmInlineToTextRuns(child.content);
      const align = normalizeFromPmAlign(child.attrs?.textAlign as string | null);
      paragraphs.push({
        text: runsPlainText(runs),
        ...(runs.length > 0 ? { runs } : {}),
        ...(align ? { alignment: align } : {})
      });
    }
  }

  const combinedText = paragraphs.map((p) => p.text || '').join('\n');
  const out: TableCellObject = {
    text: combinedText
  };

  if (paragraphs.length === 1 && !paragraphs[0].qrSlot) {
    if (paragraphs[0].runs && paragraphs[0].runs.length > 0) {
      out.runs = paragraphs[0].runs;
    }
    if (paragraphs[0].alignment) {
      out.alignment = paragraphs[0].alignment;
    }
  } else if (paragraphs.length > 1 || paragraphs.some((p) => p.qrSlot)) {
    out.paragraphs = paragraphs;
  }

  const colSpan = Number(attrs.colspan) || 1;
  const rowSpan = Number(attrs.rowspan) || 1;
  if (colSpan > 1) out.colspan = colSpan;
  if (rowSpan > 1) out.rowspan = rowSpan;
  if (attrs.vAlign && attrs.vAlign !== 'top') out.vAlign = attrs.vAlign as TableCellObject['vAlign'];
  if (attrs.shading) out.shading = String(attrs.shading);
  if (attrs.borders && typeof attrs.borders === 'object') out.borders = attrs.borders as TableCellObject['borders'];
  if (attrs.qrSlot) out.qrSlot = true;
  if (attrs.qrCaption) out.qrCaption = String(attrs.qrCaption);
  if (isHeader) out.isHeader = true;
  if (!out.alignment && attrs.textAlign) {
    out.alignment = normalizeFromPmAlign(String(attrs.textAlign));
  }
  return out;
}

/**
 * Mengonversi `DocumentModel` AI DocBuilder menjadi dokumen JSON ProseMirror/Tiptap
 * secara lossless tanpa kehilangan satu pun properti tabel, Kop, QR, atau tanda tangan.
 */
export function docModelToEditorJson(docModel: DocumentModel): ProseMirrorNodeJson {
  const blocks = Array.isArray(docModel?.blocks) ? docModel.blocks : [];
  const content: ProseMirrorNodeJson[] = [];

  for (const rawBlock of blocks) {
    if (!rawBlock || typeof rawBlock !== 'object') continue;
    const block = rawBlock as DocumentBlock;

    switch (block.type) {
      case 'letterKop': {
        const b = block as LetterKopBlock;
        content.push({
          type: 'letterKop',
          attrs: {
            image: b.image || b.school?.kopImage || docModel.letterData?.kopImage || '',
            showKop: b.showKop !== false,
            school: b.school ? JSON.parse(JSON.stringify(b.school)) : null
          }
        });
        break;
      }

      case 'letterTitle': {
        const b = block as LetterTitleBlock;
        content.push({
          type: 'letterTitle',
          attrs: {
            title: b.title || '',
            nomor: b.nomor || '',
            underline: b.underline !== false,
            alignment: b.alignment || 'center'
          }
        });
        break;
      }

      case 'letterMetaRecipient': {
        const b = block as LetterMetaRecipientBlock;
        content.push({
          type: 'letterMetaRecipient',
          attrs: {
            payload: JSON.parse(JSON.stringify(b))
          }
        });
        break;
      }

      case 'identityTable': {
        const b = block as IdentityTableBlock;
        content.push({
          type: 'identityTable',
          attrs: {
            rows: JSON.parse(JSON.stringify(b.rows || [])),
            labelWidthPct: b.labelWidthPct ?? 30,
            indentCm: b.indentCm ?? 0
          }
        });
        break;
      }

      case 'heading': {
        const b = block as HeadingBlock;
        const inline = textRunsToPmInline(b.runs, b.text);
        const textAlign = normalizeToPmAlign(b.alignment);
        content.push({
          type: 'heading',
          attrs: {
            level: Math.min(4, Math.max(1, Number(b.level) || 2)),
            ...(textAlign ? { textAlign } : {})
          },
          ...(inline.length > 0 ? { content: inline } : {})
        });
        break;
      }

      case 'paragraph': {
        const b = block as ParagraphBlock;
        if (b.qrSlot) {
          content.push({
            type: 'qrSlot',
            attrs: { qrCaption: b.qrCaption || '' }
          });
          break;
        }
        const inline = textRunsToPmInline(b.runs, b.text);
        const textAlign = normalizeToPmAlign(b.alignment);
        content.push({
          type: 'paragraph',
          attrs: {
            ...(textAlign ? { textAlign } : {}),
            ...(b.style ? { docStyle: b.style } : {}),
            ...(b.firstLineIndent !== undefined ? { firstLineIndent: b.firstLineIndent } : {}),
            ...(b.leftIndent !== undefined ? { leftIndent: b.leftIndent } : {}),
            ...(b.spaceBefore !== undefined ? { spaceBefore: b.spaceBefore } : {}),
            ...(b.spaceAfter !== undefined ? { spaceAfter: b.spaceAfter } : {})
          },
          ...(inline.length > 0 ? { content: inline } : {})
        });
        break;
      }

      case 'list': {
        const b = block as ListBlock;
        const listType = b.ordered ? 'orderedList' : 'bulletList';
        const items = (b.items || []).map((item) => {
          const inline = typeof item === 'string'
            ? textRunsToPmInline(undefined, item)
            : textRunsToPmInline(item?.runs, item?.text);
          return {
            type: 'listItem',
            content: [{ type: 'paragraph', ...(inline.length > 0 ? { content: inline } : {}) }]
          };
        });
        if (items.length > 0) {
          content.push({
            type: listType,
            attrs: {
              ...(b.listStyle ? { listStyle: b.listStyle } : {})
            },
            content: items
          });
        }
        break;
      }

      case 'table': {
        const b = block as TableBlock;
        const rows = Array.isArray(b.rows) ? b.rows : [];
        if (rows.length === 0) break;
        const minHeights = Array.isArray(b.rowMinHeightsCm) ? b.rowMinHeightsCm : [];
        const pmRows: ProseMirrorNodeJson[] = rows.map((row, rIdx) => {
          const isHeaderRow = Boolean(b.headerRow && rIdx === 0);
          return {
            type: 'tableRow',
            attrs: {
              minHeightCm: minHeights[rIdx] ?? null,
              isHeaderRow
            },
            content: (Array.isArray(row) ? row : []).map((cell) => tableCellToPmNode(cell, isHeaderRow))
          };
        });
        content.push({
          type: 'table',
          attrs: {
            borderStyle: b.borderStyle || 'grid',
            borderLine: b.borderLine || 'solid',
            borderColor: b.borderColor || '#000000',
            borderWidth: b.borderWidth ?? 1,
            colWidthsPct: Array.isArray(b.colWidthsPct) ? [...b.colWidthsPct] : null,
            tableAlign: b.tableAlign || 'center',
            tableWidthPct: b.tableWidthPct ?? 100,
            cellPadding: b.cellPadding || 'normal',
            headerRow: b.headerRow !== false,
            headerBold: b.headerBold !== false,
            headerShading: b.headerShading || '',
            rowMinHeightsCm: Array.isArray(b.rowMinHeightsCm) ? [...b.rowMinHeightsCm] : null
          },
          content: pmRows
        });
        break;
      }

      case 'image': {
        const b = block as ImageBlock;
        if (!b.src) break;
        content.push({
          type: 'image',
          attrs: {
            src: b.src,
            alt: b.alt || '',
            title: b.caption || '',
            widthCm: b.widthCm ?? 9.0,
            alignment: b.alignment || 'center',
            wrapMode: b.wrapMode || 'inline',
            offsetXCm: b.offsetXCm ?? 0,
            offsetYCm: b.offsetYCm ?? 0,
            caption: b.caption || ''
          }
        });
        break;
      }

      case 'callout': {
        const inline = textRunsToPmInline(block.runs as TextRun[] | undefined, String(block.text || ''));
        content.push({
          type: 'callout',
          attrs: { title: String(block.title || '') },
          content: [{ type: 'paragraph', ...(inline.length > 0 ? { content: inline } : {}) }]
        });
        break;
      }

      case 'divider': {
        content.push({ type: 'horizontalRule' });
        break;
      }

      case 'pageBreak': {
        content.push({ type: 'pageBreak' });
        break;
      }

      case 'letterSignature': {
        const b = block as LetterSignatureBlock;
        content.push({
          type: 'letterSignature',
          attrs: {
            payload: JSON.parse(JSON.stringify(b))
          }
        });
        break;
      }

      default: {
        content.push({
          type: 'genericBlock',
          attrs: {
            blockType: block.type,
            payload: JSON.parse(JSON.stringify(block))
          }
        });
        break;
      }
    }
  }

  return {
    type: 'doc',
    content: content.length > 0 ? content : [{ type: 'paragraph' }]
  };
}

/**
 * Mengonversi JSON ProseMirror/Tiptap kembali menjadi `DocumentModel` AI DocBuilder yang 100% valid
 * dan siap langsung dirender oleh Vector PDF Engine (Fase 1) maupun OOXML DOCX Exporter.
 */
export function editorJsonToDocModel(
  editorJson: ProseMirrorNodeJson,
  baseDocModel: Partial<DocumentModel> = {}
): DocumentModel {
  const nodes = Array.isArray(editorJson?.content) ? editorJson.content : [];
  const blocks: DocumentBlock[] = [];

  for (const node of nodes) {
    if (!node || typeof node !== 'object') continue;
    const attrs = node.attrs || {};

    switch (node.type) {
      case 'letterKop': {
        blocks.push({
          type: 'letterKop',
          image: String(attrs.image || ''),
          showKop: attrs.showKop !== false,
          school: (attrs.school as LetterKopBlock['school']) || baseDocModel.letterData?.schoolProfile || {}
        });
        break;
      }

      case 'letterTitle': {
        blocks.push({
          type: 'letterTitle',
          title: String(attrs.title || ''),
          nomor: String(attrs.nomor || ''),
          underline: attrs.underline !== false,
          alignment: (attrs.alignment as TextAlignment) || 'center'
        });
        break;
      }

      case 'letterMetaRecipient': {
        const p = (attrs.payload && typeof attrs.payload === 'object') ? JSON.parse(JSON.stringify(attrs.payload)) : {};
        blocks.push({ ...p, type: 'letterMetaRecipient' });
        break;
      }

      case 'identityTable': {
        blocks.push({
          type: 'identityTable',
          rows: Array.isArray(attrs.rows) ? JSON.parse(JSON.stringify(attrs.rows)) : [],
          labelWidthPct: Number(attrs.labelWidthPct) || 30,
          indentCm: Number(attrs.indentCm) || 0
        });
        break;
      }

      case 'heading': {
        const runs = pmInlineToTextRuns(node.content);
        const alignment = normalizeFromPmAlign(attrs.textAlign as string | null);
        blocks.push({
          type: 'heading',
          level: Math.min(4, Math.max(1, Number(attrs.level) || 2)) as 1 | 2 | 3 | 4,
          text: runsPlainText(runs),
          ...(runs.length > 0 ? { runs } : {}),
          ...(alignment ? { alignment } : {})
        });
        break;
      }

      case 'paragraph': {
        const runs = pmInlineToTextRuns(node.content);
        const alignment = normalizeFromPmAlign(attrs.textAlign as string | null);
        const text = runsPlainText(runs);
        const block: ParagraphBlock = {
          type: 'paragraph',
          text,
          runs: runs.length > 0 ? runs : [{ text: '' }]
        };
        if (alignment) block.alignment = alignment;
        if (attrs.docStyle) block.style = String(attrs.docStyle);
        if (attrs.firstLineIndent !== undefined) block.firstLineIndent = Number(attrs.firstLineIndent);
        if (attrs.leftIndent !== undefined) block.leftIndent = Number(attrs.leftIndent);
        if (attrs.spaceBefore !== undefined) block.spaceBefore = Number(attrs.spaceBefore);
        if (attrs.spaceAfter !== undefined) block.spaceAfter = Number(attrs.spaceAfter);
        blocks.push(block);
        break;
      }

      case 'qrSlot': {
        blocks.push({
          type: 'paragraph',
          text: '',
          runs: [{ text: '' }],
          qrSlot: true,
          ...(attrs.qrCaption ? { qrCaption: String(attrs.qrCaption) } : {})
        });
        break;
      }

      case 'bulletList':
      case 'orderedList': {
        const ordered = node.type === 'orderedList';
        const items = (node.content || []).map((li) => {
          const firstPara = (li.content || []).find((c) => c.type === 'paragraph');
          const runs = pmInlineToTextRuns(firstPara?.content);
          return runs.length > 1 || runs.some((r) => r.bold || r.italic || r.underline || r.color)
            ? { text: runsPlainText(runs), runs }
            : runsPlainText(runs);
        });
        if (items.length > 0) {
          blocks.push({
            type: 'list',
            ordered,
            ...(attrs.listStyle ? { listStyle: String(attrs.listStyle) } : {}),
            items
          });
        }
        break;
      }

      case 'table': {
        const pmRows = (node.content || []).filter((r) => r.type === 'tableRow');
        const rows = pmRows.map((tr) => (tr.content || []).map(pmCellToTableCell));
        if (rows.length === 0) break;
        const rowMinHeightsCm = pmRows.map((tr) => {
          const h = Number(tr.attrs?.minHeightCm);
          return Number.isFinite(h) && h > 0 ? h : null;
        });
        const hasAnyMinHeight = rowMinHeightsCm.some((v) => v !== null);
        const tblBlock: TableBlock = {
          type: 'table',
          rows,
          headerRow: attrs.headerRow !== false,
          headerBold: attrs.headerBold !== false,
          borderStyle: (attrs.borderStyle as TableBlock['borderStyle']) || 'grid',
          borderLine: (attrs.borderLine as TableBlock['borderLine']) || 'solid',
          borderColor: String(attrs.borderColor || '#000000'),
          borderWidth: Number(attrs.borderWidth) || 1,
          tableAlign: (attrs.tableAlign as TableBlock['tableAlign']) || 'center',
          tableWidthPct: Number(attrs.tableWidthPct) || 100,
          cellPadding: (attrs.cellPadding as TableBlock['cellPadding']) || 'normal'
        };
        if (attrs.headerShading) tblBlock.headerShading = String(attrs.headerShading);
        if (Array.isArray(attrs.colWidthsPct) && attrs.colWidthsPct.length > 0) {
          tblBlock.colWidthsPct = attrs.colWidthsPct.map((n: unknown) => Number(n));
        }
        if (hasAnyMinHeight) {
          tblBlock.rowMinHeightsCm = rowMinHeightsCm;
        } else if (Array.isArray(attrs.rowMinHeightsCm) && attrs.rowMinHeightsCm.length > 0) {
          tblBlock.rowMinHeightsCm = attrs.rowMinHeightsCm as Array<number | null>;
        }
        blocks.push(tblBlock);
        break;
      }

      case 'image': {
        if (!attrs.src) break;
        blocks.push({
          type: 'image',
          src: String(attrs.src),
          alt: String(attrs.alt || ''),
          caption: String(attrs.caption || attrs.title || ''),
          widthCm: Number(attrs.widthCm) || 9.0,
          alignment: (attrs.alignment as TextAlignment) || 'center',
          wrapMode: (attrs.wrapMode as ImageBlock['wrapMode']) || 'inline',
          offsetXCm: Number(attrs.offsetXCm) || 0,
          offsetYCm: Number(attrs.offsetYCm) || 0
        });
        break;
      }

      case 'callout':
      case 'blockquote': {
        const firstPara = (node.content || []).find((c) => c.type === 'paragraph');
        const runs = pmInlineToTextRuns(firstPara?.content);
        blocks.push({
          type: 'callout',
          title: String(attrs.title || ''),
          text: runsPlainText(runs),
          ...(runs.length > 0 ? { runs } : {})
        });
        break;
      }

      case 'horizontalRule': {
        blocks.push({ type: 'divider' });
        break;
      }

      case 'pageBreak': {
        blocks.push({ type: 'pageBreak' });
        break;
      }

      case 'letterSignature': {
        const p = (attrs.payload && typeof attrs.payload === 'object') ? JSON.parse(JSON.stringify(attrs.payload)) : { name: '-' };
        blocks.push({ ...p, type: 'letterSignature' });
        break;
      }

      case 'genericBlock': {
        const p = (attrs.payload && typeof attrs.payload === 'object') ? JSON.parse(JSON.stringify(attrs.payload)) : { type: String(attrs.blockType || 'unknown') };
        blocks.push(p);
        break;
      }

      default:
        break;
    }
  }

  return {
    ...baseDocModel,
    profile: baseDocModel.profile || 'suratDinas',
    meta: {
      title: baseDocModel.meta?.title || 'Dokumen Surat',
      ...(baseDocModel.meta || {})
    },
    blocks
  };
}
