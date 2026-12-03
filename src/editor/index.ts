/**
 * src/editor/index.ts - Public Entrypoint Unified Document Engine (Fase 3)
 * Dikompilasi oleh Vite + TypeScript menjadi `js/editor/unifiedEditor.bundle.js`
 * sehingga dapat dipakai langsung oleh Word Pro, Lembar Kerja, Mail Merge, dan Unit Tests.
 */

export {
  createUnifiedEditorExtensions,
  DocTable,
  DocTableRow,
  DocTableCell,
  DocTableHeader,
  LetterKopNode,
  LetterTitleNode,
  LetterMetaRecipientNode,
  IdentityTableNode,
  LetterSignatureNode,
  QrSlotNode,
  PageBreakNode,
  CalloutNode,
  MergeFieldNode,
  DocImageNode,
  GenericBlockNode
} from './schemaExtensions';

export {
  docModelToEditorJson,
  editorJsonToDocModel
} from './modelBridge';

export {
  UnifiedTiptapEditor,
  createUnifiedEditor,
  validateEditorJsonWithSchema
} from './tiptapEngine';

export {
  saveAutoRecoverSnapshot,
  listAutoRecoverSnapshots,
  getLatestAutoRecoverSnapshot,
  deleteAutoRecoverSnapshot,
  clearAutoRecoverHistory,
  createAutoRecoverController
} from './versionHistory';
