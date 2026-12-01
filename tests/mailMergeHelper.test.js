import test from 'node:test';
import assert from 'node:assert/strict';
import {
  extractTemplatePlaceholders,
  syncFieldMappings,
  autoMapAllFields,
  validateFieldMappings,
  buildAliasedRecordsForRender,
  categorizeMergeFields,
  pickSidebarPreviewColumns,
  analyzeMailMergeQuality,
  stripEditorPlaceholderSpans,
  formatDynamicOutputFilename
} from '../js/ui/mailMergeHelper.js';

test('mailMergeHelper: ekstraksi placeholder, auto-mapping sinonim, validasi, & alias resolusi data', () => {
  const tpl = {
    masterMode: 'canvas_html',
    masterPages: [
      {
        id: 'p1',
        html: '<p>Kepada {{NAMA}}, NIS {{NIS}}, Kelas {{KELAS}}, Tagihan {{JUMLAH}}, {{UNKNOWN_COL}}, {{Nomor_Surat}}</p>'
      }
    ],
    recipientField: 'Nama_Siswa'
  };
  const headers = ['Nama_Siswa', 'NIS', 'Kelas', 'SPP', 'Total_Tagihan', 'Kolom_Kosong'];
  const records = [
    { _rowId: 'r1', _rowNum: 1, _included: true, Nama_Siswa: 'Ahmad Fauzi', NIS: '1001', Kelas: 'X ATPH', SPP: '250000', Total_Tagihan: '250000', Kolom_Kosong: '' },
    { _rowId: 'r2', _rowNum: 2, _included: true, Nama_Siswa: 'Siti Nurhaliza', NIS: '1002', Kelas: 'X DKV', SPP: 'tiga ratus ribu', Total_Tagihan: '350000', Kolom_Kosong: '' },
    { _rowId: 'r3', _rowNum: 3, _included: true, Nama_Siswa: 'Ahmad Fauzi', NIS: '1001', Kelas: 'X ATPH', SPP: '250000', Total_Tagihan: '250000', Kolom_Kosong: '' }
  ];

  const phs = extractTemplatePlaceholders(tpl);
  assert.ok(phs.includes('NAMA'));
  assert.ok(phs.includes('UNKNOWN_COL'));
  assert.ok(phs.includes('Nomor_Surat'));

  let maps = syncFieldMappings([], tpl, headers);
  maps = autoMapAllFields(maps, headers);
  assert.equal(maps.find(m => m.placeholder === 'NAMA')?.column, 'Nama_Siswa');
  assert.equal(maps.find(m => m.placeholder === 'JUMLAH')?.column, 'Total_Tagihan');

  const val = validateFieldMappings(tpl, maps, headers);
  assert.equal(val.isComplete, false);
  assert.deepEqual(val.unmappedPlaceholders, ['UNKNOWN_COL']);

  const aliased = buildAliasedRecordsForRender(records, maps);
  assert.equal(aliased[0].NAMA, 'Ahmad Fauzi');
  assert.equal(aliased[0].JUMLAH, '250000');

  const cats = categorizeMergeFields(headers, maps);
  assert.ok(cats.Identitas.length > 0);
  assert.ok(cats.Keuangan.length > 0);
  assert.ok(cats.Surat.length > 0);

  const cols = pickSidebarPreviewColumns(headers, tpl);
  assert.equal(cols[0], 'Nama_Siswa');
  assert.ok(cols.includes('Kelas'));

  const q = analyzeMailMergeQuality({ headers, records }, tpl, maps);
  assert.equal(q.ok, false);
  assert.ok(q.emptyColumns.includes('Kolom_Kosong'));
  assert.equal(q.duplicateCount, 1);
  assert.ok(q.inconsistentCols.includes('SPP'));

  const stripped = stripEditorPlaceholderSpans('<p>Halo <span class="mm-ph-token" data-mm-token="1">{{NAMA}}</span>!</p>');
  assert.equal(stripped, '<p>Halo {{NAMA}}!</p>');

  const fname = formatDynamicOutputFilename('Surat_Tagihan_{{NAMA}}_{{Kelas}}', { row: aliased[0], index: 0, ext: 'docx' });
  assert.equal(fname, 'Surat-Tagihan-Ahmad-Fauzi-X-ATPH.docx');
});
