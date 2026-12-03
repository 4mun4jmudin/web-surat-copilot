/**
 * src/editor/schemaExtensions.ts - Ekstensi ProseMirror/Tiptap v3 kustom khusus
 * dokumen persuratan dinas Indonesia (AI DocBuilder).
 *
 * Mempertahankan 100% atribut resmi dokumen:
 * - Tabel 6 preset border, warna/tebal/gaya garis, colspan/rowspan, lebar kolom %, shading sel,
 *   vertical align, border kustom per-sel (JSON), tinggi baris minimal, dan slot QR dalam sel.
 * - Blok khas surat dinas: Kop Surat, Judul & Nomor, Meta Penerima, Tabel Identitas,
 *   Blok Tanda Tangan (Admin Kiri + Kepsek/QR Kanan), Page Break, Callout, Gambar Wrap,
 *   dan Merge Field ({{Nama_Siswa}} / {{rupiah:SPP}}) untuk Mail Merge.
 */

import { Node, mergeAttributes } from '@tiptap/core';
import StarterKit from '@tiptap/starter-kit';
import { Table, TableRow, TableHeader, TableCell } from '@tiptap/extension-table';
import TextAlign from '@tiptap/extension-text-align';
import { TextStyle, Color, FontFamily, FontSize, LineHeight } from '@tiptap/extension-text-style';
import Image from '@tiptap/extension-image';
import Highlight from '@tiptap/extension-highlight';

function parseJsonAttr<T>(raw: string | null | undefined, fallback: T): T {
  if (!raw) return fallback;
  try {
    return JSON.parse(raw) as T;
  } catch {
    return fallback;
  }
}

export const DocTable = Table.extend({
  addAttributes() {
    return {
      ...this.parent?.(),
      borderStyle: {
        default: 'grid',
        parseHTML: (el) => el.getAttribute('data-border-style') || 'grid',
        renderHTML: (attrs) => attrs.borderStyle ? { 'data-border-style': String(attrs.borderStyle) } : {}
      },
      borderLine: {
        default: 'solid',
        parseHTML: (el) => el.getAttribute('data-border-line') || 'solid',
        renderHTML: (attrs) => attrs.borderLine ? { 'data-border-line': String(attrs.borderLine) } : {}
      },
      borderColor: {
        default: '#000000',
        parseHTML: (el) => el.getAttribute('data-border-color') || '#000000',
        renderHTML: (attrs) => attrs.borderColor ? { 'data-border-color': String(attrs.borderColor) } : {}
      },
      borderWidth: {
        default: 1,
        parseHTML: (el) => Number(el.getAttribute('data-border-width') || 1) || 1,
        renderHTML: (attrs) => attrs.borderWidth ? { 'data-border-width': String(attrs.borderWidth) } : {}
      },
      colWidthsPct: {
        default: null,
        parseHTML: (el) => {
          const raw = el.getAttribute('data-col-widths');
          if (!raw) return null;
          const nums = raw.split(',').map((n) => Number(n.trim())).filter((n) => Number.isFinite(n) && n > 0);
          return nums.length > 0 ? nums : null;
        },
        renderHTML: (attrs) => Array.isArray(attrs.colWidthsPct) && attrs.colWidthsPct.length > 0
          ? { 'data-col-widths': attrs.colWidthsPct.join(',') }
          : {}
      },
      tableAlign: {
        default: 'center',
        parseHTML: (el) => el.getAttribute('data-table-align') || 'center',
        renderHTML: (attrs) => attrs.tableAlign ? { 'data-table-align': String(attrs.tableAlign) } : {}
      },
      tableWidthPct: {
        default: 100,
        parseHTML: (el) => Number(el.getAttribute('data-table-width-pct') || 100) || 100,
        renderHTML: (attrs) => attrs.tableWidthPct ? { 'data-table-width-pct': String(attrs.tableWidthPct) } : {}
      },
      cellPadding: {
        default: 'normal',
        parseHTML: (el) => el.getAttribute('data-cell-padding') || 'normal',
        renderHTML: (attrs) => attrs.cellPadding ? { 'data-cell-padding': String(attrs.cellPadding) } : {}
      },
      headerRow: {
        default: true,
        parseHTML: (el) => el.getAttribute('data-header-row') !== 'false',
        renderHTML: (attrs) => ({ 'data-header-row': attrs.headerRow === false ? 'false' : 'true' })
      },
      headerBold: {
        default: true,
        parseHTML: (el) => el.getAttribute('data-header-bold') !== 'false',
        renderHTML: (attrs) => ({ 'data-header-bold': attrs.headerBold === false ? 'false' : 'true' })
      },
      headerShading: {
        default: '',
        parseHTML: (el) => el.getAttribute('data-header-shading') || '',
        renderHTML: (attrs) => attrs.headerShading ? { 'data-header-shading': String(attrs.headerShading) } : {}
      },
      rowMinHeightsCm: {
        default: null,
        parseHTML: (el) => parseJsonAttr<Array<number | null> | null>(el.getAttribute('data-row-min-heights'), null),
        renderHTML: (attrs) => Array.isArray(attrs.rowMinHeightsCm)
          ? { 'data-row-min-heights': JSON.stringify(attrs.rowMinHeightsCm) }
          : {}
      }
    };
  }
});

export const DocTableRow = TableRow.extend({
  addAttributes() {
    return {
      ...this.parent?.(),
      minHeightCm: {
        default: null,
        parseHTML: (el) => {
          const v = Number(el.getAttribute('data-min-height') || '');
          return Number.isFinite(v) && v > 0 ? v : null;
        },
        renderHTML: (attrs) => attrs.minHeightCm ? { 'data-min-height': String(attrs.minHeightCm) } : {}
      },
      isHeaderRow: {
        default: false,
        parseHTML: (el) => el.getAttribute('data-header') === 'true',
        renderHTML: (attrs) => attrs.isHeaderRow ? { 'data-header': 'true' } : {}
      }
    };
  }
});

const sharedCellExtraAttrs = {
  vAlign: {
    default: 'top',
    parseHTML: (el: HTMLElement) => el.getAttribute('data-v-align') || el.style?.verticalAlign || 'top',
    renderHTML: (attrs: Record<string, unknown>) => attrs.vAlign ? { 'data-v-align': String(attrs.vAlign) } : {}
  },
  shading: {
    default: '',
    parseHTML: (el: HTMLElement) => el.getAttribute('data-cell-shade') || '',
    renderHTML: (attrs: Record<string, unknown>) => attrs.shading
      ? { 'data-cell-shade': String(attrs.shading), style: `background-color: ${String(attrs.shading)};` }
      : {}
  },
  borders: {
    default: null,
    parseHTML: (el: HTMLElement) => parseJsonAttr<Record<string, unknown> | null>(el.getAttribute('data-cell-borders'), null),
    renderHTML: (attrs: Record<string, unknown>) => attrs.borders
      ? { 'data-cell-borders': JSON.stringify(attrs.borders) }
      : {}
  },
  qrSlot: {
    default: false,
    parseHTML: (el: HTMLElement) => el.getAttribute('data-qr-slot') === 'true',
    renderHTML: (attrs: Record<string, unknown>) => attrs.qrSlot ? { 'data-qr-slot': 'true' } : {}
  },
  qrCaption: {
    default: '',
    parseHTML: (el: HTMLElement) => el.getAttribute('data-qr-caption') || '',
    renderHTML: (attrs: Record<string, unknown>) => attrs.qrCaption ? { 'data-qr-caption': String(attrs.qrCaption) } : {}
  },
  textAlign: {
    default: null,
    parseHTML: (el: HTMLElement) => el.style?.textAlign || null,
    renderHTML: (attrs: Record<string, unknown>) => attrs.textAlign ? { style: `text-align: ${String(attrs.textAlign)};` } : {}
  }
};

export const DocTableCell = TableCell.extend({
  addAttributes() {
    return {
      ...this.parent?.(),
      ...sharedCellExtraAttrs
    };
  }
});

export const DocTableHeader = TableHeader.extend({
  addAttributes() {
    return {
      ...this.parent?.(),
      ...sharedCellExtraAttrs
    };
  }
});

export const LetterKopNode = Node.create({
  name: 'letterKop',
  group: 'block',
  atom: true,
  draggable: false,
  addAttributes() {
    return {
      image: { default: '' },
      showKop: { default: true },
      school: { default: null }
    };
  },
  parseHTML() {
    return [{ tag: 'div[data-smart-role="kop"]' }];
  },
  renderHTML({ HTMLAttributes }) {
    const src = String(HTMLAttributes.image || '');
    return [
      'div',
      mergeAttributes({ class: 'sheet-kop-container', 'data-smart-role': 'kop', contenteditable: 'false' }),
      src ? ['img', { src, alt: 'Kop Surat', class: 'sheet-kop-image' }] : ['span', 'Kop Surat']
    ];
  }
});

export const LetterTitleNode = Node.create({
  name: 'letterTitle',
  group: 'block',
  atom: true,
  addAttributes() {
    return {
      title: { default: 'SURAT KETERANGAN' },
      nomor: { default: '' },
      underline: { default: true },
      alignment: { default: 'center' }
    };
  },
  parseHTML() {
    return [{ tag: 'div[data-smart-role="letter-title-block"]' }];
  },
  renderHTML({ HTMLAttributes }) {
    const title = String(HTMLAttributes.title || '');
    const nomor = String(HTMLAttributes.nomor || '');
    return [
      'div',
      mergeAttributes({ class: 'smart-letter-title-wrap', 'data-smart-role': 'letter-title-block' }),
      ['h2', { class: 'smart-doc-title', 'data-smart-role': 'title' }, title],
      ...(nomor ? [['p', { class: 'smart-doc-nomor', 'data-smart-role': 'nomor' }, nomor]] : [])
    ];
  }
});

export const LetterMetaRecipientNode = Node.create({
  name: 'letterMetaRecipient',
  group: 'block',
  atom: true,
  addAttributes() {
    return {
      payload: { default: null }
    };
  },
  parseHTML() {
    return [{ tag: 'div[data-smart-role="meta-recipient-block"]' }];
  },
  renderHTML({ HTMLAttributes }) {
    const p = (HTMLAttributes.payload || {}) as Record<string, unknown>;
    return [
      'div',
      mergeAttributes({
        class: 'smart-meta-recipient-block',
        'data-smart-role': 'meta-recipient-block',
        'data-payload': JSON.stringify(p)
      }),
      ['p', `Nomor: ${String(p.nomor || '-')}`],
      ['p', `Hal: ${String(p.hal || p.perihal || '-')}`]
    ];
  }
});

export const IdentityTableNode = Node.create({
  name: 'identityTable',
  group: 'block',
  atom: true,
  addAttributes() {
    return {
      rows: { default: [] },
      labelWidthPct: { default: 30 },
      indentCm: { default: 0 }
    };
  },
  parseHTML() {
    return [{ tag: 'table[data-smart-role="identity"]' }];
  },
  renderHTML({ HTMLAttributes }) {
    const rows = Array.isArray(HTMLAttributes.rows) ? HTMLAttributes.rows : [];
    return [
      'table',
      mergeAttributes({
        class: 'smart-identity-table',
        'data-smart-role': 'identity',
        'data-rows': JSON.stringify(rows)
      }),
      [
        'tbody',
        ...rows.map((r: { label?: string; value?: string }) => [
          'tr',
          ['td', String(r?.label || '')],
          ['td', ':'],
          ['td', String(r?.value || '')]
        ])
      ]
    ];
  }
});

export const LetterSignatureNode = Node.create({
  name: 'letterSignature',
  group: 'block',
  atom: true,
  addAttributes() {
    return {
      payload: { default: null }
    };
  },
  parseHTML() {
    return [{ tag: 'table[data-smart-role="signature"]' }];
  },
  renderHTML({ HTMLAttributes }) {
    const p = (HTMLAttributes.payload || {}) as Record<string, unknown>;
    return [
      'table',
      mergeAttributes({
        class: 'smart-sig-table',
        'data-smart-role': 'signature',
        'data-payload': JSON.stringify(p)
      }),
      [
        'tbody',
        [
          'tr',
          [
            'td',
            { class: 'smart-sig-cell' },
            `${String(p.city || 'Garut')}, ${String(p.date || '')} — ${String(p.title || 'Kepala Sekolah')} (${String(p.name || '')})`
          ]
        ]
      ]
    ];
  }
});

export const QrSlotNode = Node.create({
  name: 'qrSlot',
  group: 'block',
  atom: true,
  addAttributes() {
    return {
      qrCaption: { default: '' }
    };
  },
  parseHTML() {
    return [{ tag: 'p[data-qr-slot="true"]' }];
  },
  renderHTML({ HTMLAttributes }) {
    return [
      'p',
      mergeAttributes({
        class: 'smart-qr-slot',
        'data-qr-slot': 'true',
        ...(HTMLAttributes.qrCaption ? { 'data-qr-caption': String(HTMLAttributes.qrCaption) } : {})
      })
    ];
  }
});

export const PageBreakNode = Node.create({
  name: 'pageBreak',
  group: 'block',
  atom: true,
  parseHTML() {
    return [{ tag: 'div[data-page-break="true"]' }, { tag: 'hr[data-page-break="true"]' }];
  },
  renderHTML() {
    return ['div', { class: 'unified-page-break', 'data-page-break': 'true', contenteditable: 'false' }, '— Batas Halaman Baru —'];
  }
});

export const CalloutNode = Node.create({
  name: 'callout',
  group: 'block',
  content: 'block+',
  addAttributes() {
    return {
      title: { default: '' }
    };
  },
  parseHTML() {
    return [{ tag: 'blockquote.doc-callout-box' }, { tag: 'div[data-smart-role="callout"]' }];
  },
  renderHTML({ HTMLAttributes }) {
    return ['blockquote', mergeAttributes(HTMLAttributes, { class: 'doc-callout-box', 'data-smart-role': 'callout' }), 0];
  }
});

export const MergeFieldNode = Node.create({
  name: 'mergeField',
  group: 'inline',
  inline: true,
  atom: true,
  addAttributes() {
    return {
      field: {
        default: '',
        parseHTML: (el) => el.getAttribute('data-mm-field') || el.textContent?.replace(/^\{\{|\}\}$/g, '').trim() || ''
      },
      format: {
        default: 'text',
        parseHTML: (el) => el.getAttribute('data-mm-format') || 'text'
      }
    };
  },
  parseHTML() {
    return [{ tag: 'span[data-mm-field]' }];
  },
  renderHTML({ HTMLAttributes }) {
    const field = String(HTMLAttributes.field || '');
    const fmt = String(HTMLAttributes.format || 'text');
    const token = fmt === 'currency' ? `{{rupiah:${field}}}` : `{{${field}}}`;
    return [
      'span',
      mergeAttributes({
        class: `mm-inline-token ${fmt === 'currency' ? 'is-currency' : ''}`.trim(),
        'data-mm-field': field,
        'data-mm-format': fmt,
        contenteditable: 'false'
      }),
      token
    ];
  }
});

export const DocImageNode = Image.extend({
  addAttributes() {
    return {
      ...this.parent?.(),
      widthCm: {
        default: 9.0,
        parseHTML: (el) => Number(el.getAttribute('data-width-cm') || 9.0) || 9.0,
        renderHTML: (attrs) => ({ 'data-width-cm': String(attrs.widthCm || 9.0) })
      },
      alignment: {
        default: 'center',
        parseHTML: (el) => el.getAttribute('data-align') || 'center',
        renderHTML: (attrs) => ({ 'data-align': String(attrs.alignment || 'center') })
      },
      wrapMode: {
        default: 'inline',
        parseHTML: (el) => el.getAttribute('data-wrap-mode') || 'inline',
        renderHTML: (attrs) => ({ 'data-wrap-mode': String(attrs.wrapMode || 'inline') })
      },
      offsetXCm: { default: 0 },
      offsetYCm: { default: 0 },
      caption: { default: '' }
    };
  }
});

export const GenericBlockNode = Node.create({
  name: 'genericBlock',
  group: 'block',
  atom: true,
  addAttributes() {
    return {
      blockType: { default: 'unknown' },
      payload: { default: null }
    };
  },
  parseHTML() {
    return [{ tag: 'div[data-generic-block]' }];
  },
  renderHTML({ HTMLAttributes }) {
    return [
      'div',
      mergeAttributes({
        'data-generic-block': String(HTMLAttributes.blockType || 'unknown'),
        'data-payload': JSON.stringify(HTMLAttributes.payload || {})
      })
    ];
  }
});

/**
 * Menghasilkan daftar lengkap ekstensi Tiptap/ProseMirror v3 untuk AI DocBuilder.
 */
export function createUnifiedEditorExtensions({ historyDepth = 150 }: { historyDepth?: number } = {}) {
  return [
    StarterKit.configure({
      undoRedo: {
        depth: historyDepth
      },
      heading: {
        levels: [1, 2, 3, 4]
      },
      link: {
        openOnClick: false,
        autolink: true,
        HTMLAttributes: {
          rel: 'noopener noreferrer',
          target: '_blank'
        }
      }
    }),
    TextStyle,
    Color,
    FontFamily,
    FontSize,
    LineHeight,
    Highlight.configure({ multicolor: true }),
    TextAlign.configure({
      types: ['heading', 'paragraph']
    }),
    DocTable.configure({
      resizable: true,
      allowTableNodeSelection: true
    }),
    DocTableRow,
    DocTableHeader,
    DocTableCell,
    DocImageNode.configure({
      inline: false,
      allowBase64: true
    }),
    LetterKopNode,
    LetterTitleNode,
    LetterMetaRecipientNode,
    IdentityTableNode,
    LetterSignatureNode,
    QrSlotNode,
    PageBreakNode,
    CalloutNode,
    MergeFieldNode,
    GenericBlockNode
  ];
}
