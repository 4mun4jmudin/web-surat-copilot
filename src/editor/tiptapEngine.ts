/**
 * src/editor/tiptapEngine.ts - Mesin Editor Terpadu berbasis Tiptap / ProseMirror v3.
 * Menyediakan transactional editing deterministik, Undo/Redo stabil (150 langkah),
 * perintah format & tabel lengkap tanpa `document.execCommand`, serta sinkronisasi
 * langsung dengan `DocumentModel` AI DocBuilder.
 */

import { Editor, getSchema } from '@tiptap/core';
import type { DocumentModel, ProseMirrorNodeJson } from '../types/documentModel';
import { createUnifiedEditorExtensions } from './schemaExtensions';
import { docModelToEditorJson, editorJsonToDocModel } from './modelBridge';

export interface UnifiedEditorMountOptions {
  element: HTMLElement;
  initialDocModel?: DocumentModel | null;
  initialHtml?: string;
  editable?: boolean;
  historyDepth?: number;
  onUpdate?: (info: { html: string; json: ProseMirrorNodeJson; wordCount: number }) => void;
  onSelectionUpdate?: (activeState: UnifiedEditorActiveState) => void;
}

export interface UnifiedEditorActiveState {
  bold: boolean;
  italic: boolean;
  underline: boolean;
  strike: boolean;
  align: 'left' | 'center' | 'right' | 'justify';
  headingLevel: number | null;
  bulletList: boolean;
  orderedList: boolean;
  inTable: boolean;
  canUndo: boolean;
  canRedo: boolean;
}

/**
 * Memvalidasi apakah sebuah JSON ProseMirror valid terhadap schema AI DocBuilder
 * (berjalan murni tanpa DOM, ideal untuk unit test Node.js maupun validasi sebelum simpan).
 */
export function validateEditorJsonWithSchema(json: ProseMirrorNodeJson): {
  valid: boolean;
  nodeCount: number;
  error?: string;
} {
  try {
    const schema = getSchema(createUnifiedEditorExtensions());
    const doc = schema.nodeFromJSON(json);
    doc.check();
    let count = 0;
    doc.descendants(() => {
      count++;
      return true;
    });
    return { valid: true, nodeCount: count };
  } catch (err) {
    return {
      valid: false,
      nodeCount: 0,
      error: err instanceof Error ? err.message : String(err)
    };
  }
}

export class UnifiedTiptapEditor {
  public readonly editor: Editor;
  private baseDocModel: Partial<DocumentModel>;

  constructor(options: UnifiedEditorMountOptions) {
    this.baseDocModel = options.initialDocModel ? { ...options.initialDocModel } : {};
    const initialContent = options.initialDocModel
      ? docModelToEditorJson(options.initialDocModel)
      : (options.initialHtml || '<p></p>');

    this.editor = new Editor({
      element: options.element,
      editable: options.editable !== false,
      extensions: createUnifiedEditorExtensions({ historyDepth: options.historyDepth ?? 150 }),
      content: initialContent,
      onUpdate: ({ editor }) => {
        if (!options.onUpdate) return;
        const json = editor.getJSON() as ProseMirrorNodeJson;
        options.onUpdate({
          html: editor.getHTML(),
          json,
          wordCount: this.getWordCount()
        });
      },
      onSelectionUpdate: () => {
        if (!options.onSelectionUpdate) return;
        options.onSelectionUpdate(this.getActiveState());
      }
    });
  }

  getActiveState(): UnifiedEditorActiveState {
    const e = this.editor;
    const align: UnifiedEditorActiveState['align'] = e.isActive({ textAlign: 'center' })
      ? 'center'
      : e.isActive({ textAlign: 'right' })
        ? 'right'
        : e.isActive({ textAlign: 'justify' })
          ? 'justify'
          : 'left';

    let headingLevel: number | null = null;
    for (const lvl of [1, 2, 3, 4] as const) {
      if (e.isActive('heading', { level: lvl })) {
        headingLevel = lvl;
        break;
      }
    }

    return {
      bold: e.isActive('bold'),
      italic: e.isActive('italic'),
      underline: e.isActive('underline'),
      strike: e.isActive('strike'),
      align,
      headingLevel,
      bulletList: e.isActive('bulletList'),
      orderedList: e.isActive('orderedList'),
      inTable: e.isActive('table'),
      canUndo: e.can().undo(),
      canRedo: e.can().redo()
    };
  }

  getHTML(): string {
    return this.editor.getHTML();
  }

  setHTML(html: string, emitUpdate = false): void {
    this.editor.commands.setContent(html || '<p></p>', { emitUpdate });
  }

  getJSON(): ProseMirrorNodeJson {
    return this.editor.getJSON() as ProseMirrorNodeJson;
  }

  getDocumentModel(): DocumentModel {
    return editorJsonToDocModel(this.getJSON(), this.baseDocModel);
  }

  setDocumentModel(docModel: DocumentModel, emitUpdate = false): void {
    this.baseDocModel = { ...docModel };
    const json = docModelToEditorJson(docModel);
    this.editor.commands.setContent(json, { emitUpdate });
  }

  getWordCount(): number {
    const txt = this.editor.getText().trim();
    return txt ? txt.split(/\s+/).length : 0;
  }

  focus(): void {
    this.editor.commands.focus();
  }

  undo(): boolean {
    return this.editor.chain().focus().undo().run();
  }

  redo(): boolean {
    return this.editor.chain().focus().redo().run();
  }

  toggleBold(): boolean {
    return this.editor.chain().focus().toggleBold().run();
  }

  toggleItalic(): boolean {
    return this.editor.chain().focus().toggleItalic().run();
  }

  toggleUnderline(): boolean {
    return this.editor.chain().focus().toggleUnderline().run();
  }

  toggleStrike(): boolean {
    return this.editor.chain().focus().toggleStrike().run();
  }

  setTextAlign(align: 'left' | 'center' | 'right' | 'justify'): boolean {
    return this.editor.chain().focus().setTextAlign(align).run();
  }

  setHeading(level: 1 | 2 | 3 | 4 | null): boolean {
    if (!level) return this.editor.chain().focus().setParagraph().run();
    return this.editor.chain().focus().toggleHeading({ level }).run();
  }

  toggleBulletList(): boolean {
    return this.editor.chain().focus().toggleBulletList().run();
  }

  toggleOrderedList(): boolean {
    return this.editor.chain().focus().toggleOrderedList().run();
  }

  setColor(hex: string): boolean {
    return this.editor.chain().focus().setColor(hex).run();
  }

  setHighlight(hex?: string): boolean {
    return hex
      ? this.editor.chain().focus().setHighlight({ color: hex }).run()
      : this.editor.chain().focus().unsetHighlight().run();
  }

  setFontFamily(fontFamily: string): boolean {
    return this.editor.chain().focus().setFontFamily(fontFamily).run();
  }

  insertTable(rows = 3, cols = 3, withHeaderRow = true): boolean {
    return this.editor.chain().focus().insertTable({ rows, cols, withHeaderRow }).run();
  }

  addRowAfter(): boolean {
    return this.editor.chain().focus().addRowAfter().run();
  }

  deleteRow(): boolean {
    return this.editor.chain().focus().deleteRow().run();
  }

  addColumnAfter(): boolean {
    return this.editor.chain().focus().addColumnAfter().run();
  }

  deleteColumn(): boolean {
    return this.editor.chain().focus().deleteColumn().run();
  }

  mergeCells(): boolean {
    return this.editor.chain().focus().mergeCells().run();
  }

  splitCell(): boolean {
    return this.editor.chain().focus().splitCell().run();
  }

  deleteTable(): boolean {
    return this.editor.chain().focus().deleteTable().run();
  }

  insertPageBreak(): boolean {
    return this.editor.chain().focus().insertContent({ type: 'pageBreak' }).run();
  }

  insertMergeField(field: string, format: 'text' | 'currency' = 'text'): boolean {
    return this.editor.chain().focus().insertContent({
      type: 'mergeField',
      attrs: { field, format }
    }).run();
  }

  destroy(): void {
    this.editor.destroy();
  }
}

export function createUnifiedEditor(options: UnifiedEditorMountOptions): UnifiedTiptapEditor {
  return new UnifiedTiptapEditor(options);
}
