/**
 * mailMerge.test.js - Verifikasi parser Excel (.xlsx/CSV/TSV), skema tabel bebas, & ekspor massal
 */

import test from 'node:test';
import assert from 'node:assert/strict';

import {
  SAMPLE_TAGIHAN_ROWS,
  MAIL_MERGE_PRESETS,
  cloneMailMergeTemplate,
  parseSpreadsheetInput,
  heuristicAnalyzeColumns,
  buildRecipientUnits,
  buildRecipientDocModel,
  buildCombinedMailMergeDocModel,
  buildSampleXlsxBytes,
  normalizeAiMailMergeResult,
  formatCurrencyId,
  renderTemplateText,
  stripZeroPlaceholderTableRows,
  convertTemplateSourceToMailMerge,
  renderHtmlTemplateForRecipient,
  buildRecipientVerificationEntry,
  syncSignatureInCanvasPages,
  adaptMailMergeSessionToUnit,
  compactCombinedMailMergeMedia,
  hydrateCombinedMailMergeMedia,
  cleanMailMergePerihal,
  buildMailMergeVerificationSummaryList
} from '../js/letters/mailMerge.js';
import { createZipPackage, readZipPackage } from '../js/utils/zip.js';
import { renderDocx } from '../js/docx/render.js';
import { buildDocModelFromSmartPagesData, docModelToSmartPages, renderTableBlockToHtml, renderSignatureTableHtml } from '../js/ui/smartWordCanvas.js';
import { DEFAULT_SCHOOL_PROFILE } from '../js/letters/schoolProfile.js';
import { store } from '../js/state.js';

test('buildSampleXlsxBytes & parseSpreadsheetInput parses multi-row .xlsx correctly', async () => {
  const bytes = await buildSampleXlsxBytes(SAMPLE_TAGIHAN_ROWS, 'uint8array');
  assert.ok(bytes instanceof Uint8Array && bytes.length > 500, 'File .xlsx contoh harus valid');

  const parsed = await parseSpreadsheetInput(bytes, 'Contoh_Tagihan.xlsx');
  assert.equal(parsed.sourceType, 'xlsx');
  assert.equal(parsed.sheets.length, 1);
  const sheet = parsed.sheets[0];
  assert.equal(sheet.records.length, SAMPLE_TAGIHAN_ROWS.length);
  assert.ok(sheet.headers.includes('Nama_Siswa'));
  assert.ok(sheet.headers.includes('Total_Tagihan'));
  assert.equal(sheet.records[0].Nama_Siswa, 'Ahmad Fauzi Ramadhan');
  assert.equal(sheet.records[2].Kelas, 'VIII A (SMP)');
});

test('parseSpreadsheetInput reads multi-sheet .xlsx with sharedStrings, sparse cells, banner title row, and serial dates', async () => {
  const multiSheetBytes = await createZipPackage({
    '[Content_Types].xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
</Types>`,
    '_rels/.rels': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`,
    'xl/_rels/workbook.xml.rels': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
</Relationships>`,
    'xl/workbook.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Rekap_SPP" sheetId="1" r:id="rId1"/>
    <sheet name="Undangan" sheetId="2" r:id="rId2"/>
  </sheets>
</workbook>`,
    'xl/sharedStrings.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="4" uniqueCount="4">
  <si><t>REKAP TAGIHAN NOVEMBER 2026</t></si>
  <si><t>Nama</t></si>
  <si><t>SPP</t></si>
  <si><t>Tanggal</t></si>
</sst>`,
    'xl/styles.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <cellXfs count="2">
    <xf numFmtId="0"/>
    <xf numFmtId="14"/>
  </cellXfs>
</styleSheet>`,
    'xl/worksheets/sheet1.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1" t="s"><v>0</v></c></row>
    <row r="3"><c r="A3" t="s"><v>1</v></c><c r="C3" t="s"><v>2</v></c><c r="D3" t="s"><v>3</v></c></row>
    <row r="4"><c r="A4" t="inlineStr"><is><t>Nadia Putri</t></is></c><c r="C4"><v>350000</v></c><c r="D4" s="1"><v>46354</v></c></row>
  </sheetData>
</worksheet>`,
    'xl/worksheets/sheet2.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1" t="inlineStr"><is><t>Nama</t></is></c><c r="B1" t="inlineStr"><is><t>Agenda</t></is></c></row>
    <row r="2"><c r="A2" t="inlineStr"><is><t>Bapak Agus</t></is></c><c r="B2" t="inlineStr"><is><t>Rapat Komite</t></is></c></row>
  </sheetData>
</worksheet>`
  }, 'uint8array');

  const parsed = await parseSpreadsheetInput(multiSheetBytes, 'MultiSheet.xlsx');
  assert.equal(parsed.sheets.length, 2);
  const s1 = parsed.sheets[0];
  assert.equal(s1.name, 'Rekap_SPP');
  assert.deepEqual(s1.headers, ['Nama', 'SPP', 'Tanggal']);
  assert.equal(s1.records.length, 1);
  assert.equal(s1.records[0].Nama, 'Nadia Putri');
  assert.equal(s1.records[0].SPP, '350000');
  assert.match(s1.records[0].Tanggal, /\d{1,2}\s+[A-Za-z]+\s+2026/, 'Serial date Excel terkonversi menjadi tanggal Indonesia');
});

test('parseSpreadsheetInput handles semicolon CSV & pasted TSV tables cleanly', async () => {
  const csvSemicolon = 'Nama_Siswa;Kelas;Uang_SPP;Total\n"Budi Santoso";"X DKV";250000;250000\n"Sari Dewi";"IX B";200000;200000';
  const parsedCsv = await parseSpreadsheetInput(csvSemicolon, 'tagihan.csv');
  assert.equal(parsedCsv.sheets[0].records.length, 2);
  assert.equal(parsedCsv.sheets[0].records[0].Nama_Siswa, 'Budi Santoso');
  assert.equal(parsedCsv.sheets[0].records[1].Kelas, 'IX B');

  const tsvPaste = 'Nama\tItem\tNominal\nRina\tSeragam\t150000\nRina\tLKS\t100000';
  const parsedPaste = await parseSpreadsheetInput(tsvPaste);
  assert.equal(parsedPaste.sourceType, 'paste');
  assert.equal(parsedPaste.sheets[0].records.length, 2);
});

test('formatCurrencyId & renderTemplateText format Rupiah placeholders accurately', () => {
  assert.equal(formatCurrencyId('1600000'), 'Rp 1.600.000');
  assert.equal(formatCurrencyId('Rp 450.000'), 'Rp 450.000');
  const out = renderTemplateText(
    'Ananda {{Nama_Siswa}} tagihan {{rupiah:Total_Tagihan}} nomor {{Nomor_Surat}}',
    SAMPLE_TAGIHAN_ROWS[0],
    { Nomor_Surat: '421/001/PBR.SMKITA/XI/2026' }
  );
  assert.equal(out, 'Ananda Ahmad Fauzi Ramadhan tagihan Rp 1.600.000 nomor 421/001/PBR.SMKITA/XI/2026');
});

test('heuristicAnalyzeColumns + grouped multi-row recipient & all unlocked table modes generate valid multi-page DOCX', async () => {
  // 1. Auto SMK & SMP unit switching + breakdown_rows skipping Rp 0 items + combined DOCX
  const parsed = heuristicAnalyzeColumns(Object.keys(SAMPLE_TAGIHAN_ROWS[0]), SAMPLE_TAGIHAN_ROWS);
  assert.equal(parsed.tableConfig.mode, 'breakdown_rows');
  const units = buildRecipientUnits(SAMPLE_TAGIHAN_ROWS, parsed);
  assert.equal(units.length, 3);

  const smkDoc = buildRecipientDocModel(parsed, units[0], 0, {
    schoolProfile: DEFAULT_SCHOOL_PROFILE,
    startSequence: 10
  });
  const smpDoc = buildRecipientDocModel(parsed, units[2], 2, {
    schoolProfile: DEFAULT_SCHOOL_PROFILE,
    startSequence: 10
  });
  assert.equal(smkDoc.targetUnitId, 'smk');
  assert.match(smkDoc.letterData.formData.nomorSurat, /010\/PBR\.SMKITA/);
  assert.equal(smpDoc.targetUnitId, 'smp');
  assert.match(smpDoc.letterData.formData.nomorSurat, /012\/PBR\.SMPITA/);

  // Siti Aisyah (index 1) punya Uang_Gedung = 0 -> harus ter-skip di tabel breakdown!
  const sitiDoc = buildRecipientDocModel(parsed, units[1], 1, {
    schoolProfile: DEFAULT_SCHOOL_PROFILE,
    startSequence: 10
  });
  const sitiTable = sitiDoc.blocks.find(b => b.type === 'table');
  assert.ok(sitiTable, 'Tabel rincian Siti harus terbentuk');
  const flatTableText = JSON.stringify(sitiTable);
  assert.ok(!flatTableText.includes('Uang Gedung'), 'Item bernilai 0 harus otomatis dilewati sesuai skipZeroOrEmpty');
  assert.ok(flatTableText.includes('Rp 700.000'), 'Baris Total harus menampilkan Rp 700.000');

  // Render Combined DOCX (3 surat dalam 1 file)
  const combinedModel = buildCombinedMailMergeDocModel(parsed, units, {
    schoolProfile: DEFAULT_SCHOOL_PROFILE,
    startSequence: 10
  });
  const docxBytes = await renderDocx(combinedModel, 'uint8array');
  const zip = await readZipPackage(docxBytes);
  const docXml = await zip.file('word/document.xml').async('string');
  const breakMatches = docXml.match(/<w:br w:type="page"\/>/g) || [];
  assert.equal(breakMatches.length, 2, 'Harus ada tepat 2 page break untuk 3 surat gabungan');
  assert.ok(docXml.includes('Ahmad Fauzi Ramadhan'));
  assert.ok(docXml.includes('Muhammad Rizky Pratama'));
  assert.ok(docXml.includes('SMP IT AL-HAWARI - CIBIUK'));

  // 2. Mode columns_grid dengan groupByField (banyak baris Excel untuk 1 siswa)
  const multiRowRecords = [
    { _rowId: 'r1', _included: true, Nama_Siswa: 'Zahra Aulia', Kelas: 'XI DKV', Item_Bayar: 'SPP Oktober', Nominal: '250000' },
    { _rowId: 'r2', _included: true, Nama_Siswa: 'Zahra Aulia', Kelas: 'XI DKV', Item_Bayar: 'SPP November', Nominal: '250000' },
    { _rowId: 'r3', _included: true, Nama_Siswa: 'Fajar Sidik', Kelas: 'XII MM', Item_Bayar: 'SPP November', Nominal: '300000' }
  ];
  const { template: aiTemplate } = normalizeAiMailMergeResult({
    letterTitle: 'SURAT PEMBERITAHUAN TAGIHAN KEUANGAN',
    kodeJenisSurat: 'PBR',
    recipientField: 'Nama_Siswa',
    groupByField: 'Nama_Siswa',
    tableConfig: {
      mode: 'columns_grid',
      sourceMode: 'grouped_rows',
      showNoCol: true,
      showTotalRow: true,
      totalLabel: 'TOTAL KEWAJIBAN',
      columns: [
        { header: 'Uraian Tagihan', field: 'Item_Bayar', format: 'text', align: 'left' },
        { header: 'Jumlah Tagihan', field: 'Nominal', format: 'currency', align: 'right' }
      ]
    }
  }, ['Nama_Siswa', 'Kelas', 'Item_Bayar', 'Nominal'], MAIL_MERGE_PRESETS.tagihan_keuangan);

  const groupedUnits = buildRecipientUnits(multiRowRecords, aiTemplate);
  assert.equal(groupedUnits.length, 2, '3 baris milik 2 siswa harus tergabung menjadi 2 surat');
  const zahraDoc = buildRecipientDocModel(aiTemplate, groupedUnits[0], 0, { schoolProfile: DEFAULT_SCHOOL_PROFILE });
  const zahraTbl = zahraDoc.blocks.find(b => b.type === 'table');
  assert.equal(zahraTbl.rows.length, 4, '1 header + 2 baris item Zahra + 1 baris Total = 4 rows');
  assert.ok(JSON.stringify(zahraTbl).includes('Rp 500.000'), 'Total otomatis Zahra harus 250.000 + 250.000 = Rp 500.000');

  // 3. Mode identity_kv
  const undanganDoc = buildRecipientDocModel(MAIL_MERGE_PRESETS.undangan_personal, {
    primaryRow: { Nama_Siswa: 'Dika Pratama', Kelas: 'X ATPH', Nama_Wali: 'Bapak Hendra', Tanggal: '5 Desember 2026', Waktu: '09.00 WIB', Tempat: 'Aula SMK', Agenda: 'Rapat PKL' },
    rows: []
  }, 0, { schoolProfile: DEFAULT_SCHOOL_PROFILE });
  assert.ok(undanganDoc.blocks.some(b => b.type === 'identityTable'), 'Preset undangan harus memakai identityTable fleksibel');
});

test('ES Module link check: mailMergeView & smartNaming exports resolve cleanly without SyntaxError', async () => {
  const [viewMod, namingMod] = await Promise.all([
    import('../js/ui/mailMergeView.js'),
    import('../js/letters/smartNaming.js')
  ]);
  assert.equal(typeof viewMod.renderMailMergeView, 'function');
  assert.equal(typeof viewMod.importDocumentToMailMergeSession, 'function');
  assert.equal(typeof namingMod.sanitizeFilenamePart, 'function');
  assert.equal(namingMod.sanitizeFilenamePart('Tagihan / SPP XI', 'Surat'), 'Tagihan-SPP-XI');
});

test('convertTemplateSourceToMailMerge & stripZeroPlaceholderTableRows preserve F4 layout, Catatan, skip Rp 0 rows, and export combined DOCX', async () => {
  const sampleHtml = `
    <h2 class="smart-doc-title" data-smart-role="title" style="text-align: center;">SURAT PEMBERITAHUAN TAGIHAN KEUANGAN SEKOLAH</h2>
    <p class="smart-doc-nomor" data-smart-role="nomor" style="text-align: center;">Nomor: 421/019/PBR.SMKITA/XI/2026</p>
    <p>Nama : {{Nama_Siswa}}<br>Kelas : {{Kelas}}</p>
    <table class="smart-word-table" data-col-widths="10,60,30">
      <thead><tr data-header="true"><th>No</th><th>Jenis Tagihan</th><th>Nominal</th></tr></thead>
      <tbody>
        <tr><td>1</td><td>SPP Kelas XI</td><td>{{rupiah:SPP_XI}}</td></tr>
        <tr><td>2</td><td>SPP Kelas XII</td><td>{{rupiah:SPP_XII}}</td></tr>
        <tr><td>3</td><td>PKL</td><td>{{rupiah:PKL}}</td></tr>
        <tr><td colspan="2"><strong>JUMLAH TOTAL TAGIHAN</strong></td><td><strong>{{rupiah:Total}}</strong></td></tr>
      </tbody>
    </table>
    <p><strong>Catatan :</strong> Harap segera melakukan konfirmasi ke bagian TU.</p>
  `;

  const tpl = convertTemplateSourceToMailMerge({
    sourceType: 'wordpro',
    smartDocument: {
      pages: [{ id: 'p1', html: sampleHtml }],
      meta: { title: 'SURAT PEMBERITAHUAN TAGIHAN KEUANGAN SEKOLAH' },
      schoolProfile: DEFAULT_SCHOOL_PROFILE
    },
    docModelToSmartPagesFn: docModelToSmartPages,
    letterOptions: {
      paperSize: 'f4',
      orientation: 'portrait',
      margins: { top: 1.5, bottom: 1.4, left: 1.8, right: 1.5 }
    },
    schoolProfile: DEFAULT_SCHOOL_PROFILE
  });

  assert.equal(tpl.masterMode, 'canvas_html');
  assert.equal(tpl.pageSetup.paperSize, 'f4');
  assert.equal(tpl.pageSetup.margins.top, 1.5);

  const studentRows = [
    { _rowId: 's1', _included: true, Nama_Siswa: 'AHMAD FAHRI', Kelas: 'XII ATPH', SPP_XI: '80000', SPP_XII: '300000', PKL: '1500000', Total: '1880000' },
    { _rowId: 's2', _included: true, Nama_Siswa: 'AKMAL MARDIANSYAH', Kelas: 'XII ATPH', SPP_XI: '0', SPP_XII: '300000', PKL: '1500000', Total: '1800000' }
  ];

  // Akmal punya SPP_XI = 0 -> baris 1 otomatis hilang & SPP Kelas XII dinomori ulang menjadi 1!
  const mergedAkmal = renderHtmlTemplateForRecipient(tpl, { primaryRow: studentRows[1], rows: [studentRows[1]] }, 1, {
    schoolProfile: DEFAULT_SCHOOL_PROFILE,
    startSequence: 19,
    renderTableBlockHtmlFn: renderTableBlockToHtml
  });
  const akmalHtml = mergedAkmal.pages[0].html;
  assert.ok(!akmalHtml.includes('>SPP Kelas XI<'), 'Baris tagihan Rp 0 harus tersembunyi otomatis');
  assert.ok(akmalHtml.includes('<td>1</td><td>SPP Kelas XII</td>'), 'Nomor urut harus dirapikan ulang ke 1');
  assert.ok(akmalHtml.includes('AKMAL MARDIANSYAH'));
  assert.ok(akmalHtml.includes('Catatan :'), 'Catatan kaki Word Pro wajib tetap utuh');
  assert.ok(akmalHtml.includes('020/PBR.SMKITA'), 'Nomor surat urut ke-2 harus menjadi 020');

  // Ekspor 1 DOCX gabungan mempertahankan F4 & page break per siswa
  const units = buildRecipientUnits(studentRows, tpl);
  const combinedDoc = buildCombinedMailMergeDocModel(tpl, units, {
    schoolProfile: DEFAULT_SCHOOL_PROFILE,
    startSequence: 19,
    buildDocModelFromPages: buildDocModelFromSmartPagesData,
    renderTableBlockHtmlFn: renderTableBlockToHtml
  });
  assert.equal(combinedDoc.profile, 'suratDinasF4');
  const docxBytes = await renderDocx(combinedDoc, 'uint8array');
  const zip = await readZipPackage(docxBytes);
  const docXml = await zip.file('word/document.xml').async('string');
  assert.equal((docXml.match(/<w:br w:type="page"\/>/g) || []).length, 1);
  assert.ok(docXml.includes('AHMAD FAHRI'));
  assert.ok(docXml.includes('AKMAL MARDIANSYAH'));
  assert.ok(docXml.includes('Catatan :'));
});

test('Profil Sekolah: TTD digital Administrasi Keuangan SMK & SMP tersimpan terpisah dan tidak saling menimpa', async () => {
  const {
    normalizeSchoolProfileNaming,
    resolveSchoolProfileForUnit,
    getDefaultSchoolProfileForUnit
  } = await import('../js/letters/schoolProfile.js');

  const smkAdminSig = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
  const smpAdminSig = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAYAAABytg0kAAAAD0lEQVR42mNk+M9QzwAEAAgPAQG7X6sOAAAAAElFTkSuQmCC';

  const savedUnified = normalizeSchoolProfileNaming({
    ...getDefaultSchoolProfileForUnit('smk'),
    adminFinanceLead: 'Hormat kami',
    adminFinanceTitle: 'Bagian Administrasi',
    adminFinanceName: 'Tanti Nurkomalasari, S.Pd',
    adminFinanceSignatureImage: smkAdminSig,
    smpAdminFinanceSignatureImage: smpAdminSig,
    smpProfile: {
      ...getDefaultSchoolProfileForUnit('smp'),
      adminFinanceLead: 'Hormat kami',
      adminFinanceTitle: 'Bagian Administrasi SMP',
      adminFinanceName: 'Bendahara SMP Test',
      adminFinanceSignatureImage: smpAdminSig
    }
  });

  const resolvedSmk = resolveSchoolProfileForUnit('smk', savedUnified);
  const resolvedSmp = resolveSchoolProfileForUnit('smp', savedUnified);
  assert.equal(resolvedSmk.adminFinanceSignatureImage, smkAdminSig);
  assert.equal(resolvedSmk.adminFinanceName, 'Tanti Nurkomalasari, S.Pd');
  assert.equal(resolvedSmp.adminFinanceSignatureImage, smpAdminSig);
  assert.equal(resolvedSmp.adminFinanceName, 'Bendahara SMP Test');

  // Re-normalize after saving again: both SMK and SMP admin signatures remain isolated & intact
  const afterSaveAgain = normalizeSchoolProfileNaming({
    ...savedUnified,
    smpProfile: {
      ...savedUnified.smpProfile,
      adminFinanceName: 'Bendahara SMP Updated'
    }
  });
  const smkAfter = resolveSchoolProfileForUnit('smk', afterSaveAgain);
  const smpAfter = resolveSchoolProfileForUnit('smp', afterSaveAgain);
  assert.equal(smkAfter.adminFinanceSignatureImage, smkAdminSig);
  assert.equal(smkAfter.adminFinanceName, 'Tanti Nurkomalasari, S.Pd');
  assert.equal(smpAfter.adminFinanceSignatureImage, smpAdminSig);
  assert.equal(smpAfter.adminFinanceName, 'Bendahara SMP Updated');
});

test('Mail Merge: Dual TTD (Kiri Admin Keuangan + Kanan Barcode QR Unik per Halaman) & Toggle On/Off pada Terstruktur & Word Pro HTML -> DOCX', async () => {
  const {
    SAMPLE_TAGIHAN_ROWS,
    MAIL_MERGE_PRESETS,
    cloneMailMergeTemplate,
    buildRecipientUnits,
    buildRecipientVerificationEntry,
    buildRecipientDocModel,
    buildCombinedMailMergeDocModel,
    renderHtmlTemplateForRecipient
  } = await import('../js/letters/mailMerge.js');
  const {
    normalizeSchoolProfileNaming,
    getDefaultSchoolProfileForUnit
  } = await import('../js/letters/schoolProfile.js');
  const {
    renderSignatureTableHtml,
    renderTableBlockToHtml,
    buildDocModelFromSmartPagesData
  } = await import('../js/ui/smartWordCanvas.js');

  const adminSigPng = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
  const kepsekSigPng = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAYAAABytg0kAAAAD0lEQVR42mNk+M9QzwAEAAgPAQG7X6sOAAAAAElFTkSuQmCC';

  const schoolProfile = normalizeSchoolProfileNaming({
    ...getDefaultSchoolProfileForUnit('smk'),
    adminFinanceLead: 'Hormat kami',
    adminFinanceTitle: 'Bagian Administrasi',
    adminFinanceName: 'Tanti Nurkomalasari, S.Pd',
    adminFinanceSignatureImage: adminSigPng,
    principalSignatureImage: kepsekSigPng
  });

  const tpl = cloneMailMergeTemplate(MAIL_MERGE_PRESETS.tagihan_keuangan);
  tpl.signatureConfig = {
    showLeftAdminSig: true,
    useAdminSigImage: true,
    leftLead: 'Hormat kami',
    leftTitle: 'Bagian Administrasi',
    leftName: 'Tanti Nurkomalasari, S.Pd',
    showRightKepsekSig: true,
    rightQrMode: 'qr'
  };

  const units = buildRecipientUnits(SAMPLE_TAGIHAN_ROWS.slice(0, 2), tpl);
  assert.equal(units.length, 2);

  const verif0 = buildRecipientVerificationEntry(tpl, units[0], 0, {
    schoolProfile,
    startSequence: 19,
    letterDateText: '28 November 2026',
    verificationOrigin: 'https://copilot-dokumen-alhawari.netlify.app'
  });
  const verif1 = buildRecipientVerificationEntry(tpl, units[1], 1, {
    schoolProfile,
    startSequence: 19,
    letterDateText: '28 November 2026',
    verificationOrigin: 'https://copilot-dokumen-alhawari.netlify.app'
  });

  assert.notEqual(verif0.verificationId, verif1.verificationId);
  assert.notEqual(verif0.qrDataUrl, verif1.qrDataUrl);
  assert.notEqual(verif0.payload.nomorSurat, verif1.payload.nomorSurat);
  assert.notEqual(verif0.payload.recipientName, verif1.payload.recipientName);

  // 1. Structured mode -> Combined DOCX with deduplicated left admin PNG + unique per-page QR PNGs
  const combinedStructured = buildCombinedMailMergeDocModel(tpl, units, {
    schoolProfile,
    startSequence: 19,
    letterDateText: '28 November 2026',
    verificationEntries: [verif0, verif1]
  });

  const sigBlocks = combinedStructured.blocks.filter(b => b.type === 'letterSignature');
  assert.equal(sigBlocks.length, 2);
  assert.equal(sigBlocks[0].showLeftAdminSig, true);
  assert.equal(sigBlocks[0].leftSignatureImage, adminSigPng);
  assert.equal(sigBlocks[0].signatureMode, 'qr');
  assert.equal(sigBlocks[0].qrImage, verif0.qrDataUrl);
  assert.equal(sigBlocks[1].qrImage, verif1.qrDataUrl);

  const structuredBytes = await renderDocx(combinedStructured, 'uint8array');
  const structuredZip = await readZipPackage(structuredBytes);
  const structuredRels = await structuredZip.file('word/_rels/document.xml.rels').async('string');
  const structuredXml = await structuredZip.file('word/document.xml').async('string');

  assert.ok(structuredZip.file('word/media/qr.png'));
  assert.ok(structuredZip.file('word/media/sig_qr_1.png'));
  assert.ok(structuredZip.file('word/media/sig_admin_1.png'));
  assert.equal(structuredZip.file('word/media/sig_admin_2.png'), null, 'Admin PNG yang identik harus dideduplikasi');

  const qrBytes1 = Buffer.from(await structuredZip.file('word/media/qr.png').async('uint8array'));
  const qrBytes2 = Buffer.from(await structuredZip.file('word/media/sig_qr_1.png').async('uint8array'));
  assert.equal(qrBytes1.equals(qrBytes2), false, 'Tiap halaman Mail Merge wajib menghasilkan gambar QR yang unik');

  assert.ok(structuredRels.includes('Id="rIdQr"'));
  assert.ok(structuredRels.includes('Id="rIdSigQr_1"'));
  assert.ok(structuredRels.includes('Id="rIdSigAdmin_1"'));
  assert.ok(structuredXml.includes('rIdQr'));
  assert.ok(structuredXml.includes('rIdSigQr_1'));
  assert.ok(structuredXml.includes('rIdSigAdmin_1'));
  assert.ok(structuredXml.includes('Tanti Nurkomalasari, S.Pd'));

  // 2. Word Pro canvas_html template -> HTML preview + Combined DOCX
  const canvasTpl = cloneMailMergeTemplate(tpl);
  canvasTpl.masterMode = 'canvas_html';
  canvasTpl.masterPages = [{
    id: 'canvas-p1',
    isManualBreak: false,
    html: '<h2 style="text-align:center;">SURAT PEMBERITAHUAN TAGIHAN</h2><p style="text-align:center;">Nomor: {{Nomor_Surat}}</p><p>Nama: {{Nama_Siswa}}</p><p>[[TABEL_MAIL_MERGE]]</p><table class="smart-sig-table" data-smart-role="signature"><tbody><tr><td>Kepala Sekolah</td></tr></tbody></table>'
  }];

  const mergedHtml = renderHtmlTemplateForRecipient(canvasTpl, units[0], 0, {
    schoolProfile,
    startSequence: 19,
    letterDateText: '28 November 2026',
    renderTableBlockHtmlFn: renderTableBlockToHtml,
    renderSignatureTableHtmlFn: renderSignatureTableHtml,
    verificationEntry: verif0
  });
  const htmlStr = mergedHtml.pages[0].html;
  assert.ok(htmlStr.includes('smart-sig-left'));
  assert.ok(htmlStr.includes('smart-sig-admin-img'));
  assert.ok(htmlStr.includes('smart-sig-qr-img'));
  assert.ok(htmlStr.includes('Tanti Nurkomalasari, S.Pd'));

  const combinedCanvas = buildCombinedMailMergeDocModel(canvasTpl, units, {
    schoolProfile,
    startSequence: 19,
    letterDateText: '28 November 2026',
    buildDocModelFromPages: buildDocModelFromSmartPagesData,
    renderTableBlockHtmlFn: renderTableBlockToHtml,
    renderSignatureTableHtmlFn: renderSignatureTableHtml,
    verificationEntries: [verif0, verif1]
  });

  assert.equal(combinedCanvas.blocks.filter(b => b.type === 'letterSignature').length, 2, 'Setiap siswa harus punya tepat 1 blok TTD di Word Pro Mail Merge');

  const canvasDocxBytes = await renderDocx(combinedCanvas, 'uint8array');
  const canvasZip = await readZipPackage(canvasDocxBytes);
  const canvasXml = await canvasZip.file('word/document.xml').async('string');
  assert.ok(canvasZip.file('word/media/qr.png'));
  assert.ok(canvasZip.file('word/media/sig_qr_1.png'));
  assert.ok(canvasZip.file('word/media/sig_admin_1.png'));
  assert.ok(canvasXml.includes('Ahmad Fauzi Ramadhan'));
  assert.ok(canvasXml.includes('Siti Aisyah Putri'));
  assert.ok(canvasXml.includes('SPP / Iuran Bulanan'));
  assert.ok(canvasXml.includes('Tanti Nurkomalasari, S.Pd'));

  // 3. Toggle Off both signatures -> removed cleanly in Structured & Canvas HTML
  const offStructuredTpl = cloneMailMergeTemplate(tpl);
  offStructuredTpl.signatureConfig = { ...tpl.signatureConfig, showLeftAdminSig: false, showRightKepsekSig: false };
  const offDoc = buildRecipientDocModel(offStructuredTpl, units[0], 0, { schoolProfile, startSequence: 19 });
  assert.equal(offDoc.blocks.filter(b => b.type === 'letterSignature').length, 0);

  const offCanvasTpl = cloneMailMergeTemplate(canvasTpl);
  offCanvasTpl.signatureConfig = { ...offStructuredTpl.signatureConfig };
  const offHtml = renderHtmlTemplateForRecipient(offCanvasTpl, units[0], 0, {
    schoolProfile,
    startSequence: 19,
    renderTableBlockHtmlFn: renderTableBlockToHtml,
    renderSignatureTableHtmlFn: renderSignatureTableHtml
  });
  assert.equal(/data-smart-role=["']signature["']/i.test(offHtml.pages[0].html), false);
});

test('Verify Endpoint: Batch POST Mail Merge QR mendaftarkan banyak halaman dan GET mengembalikan detail unik per siswa', async () => {
  const { handleVerifyRequest } = await import('../netlify/functions/verify-letter.mjs');
  const {
    SAMPLE_TAGIHAN_ROWS,
    MAIL_MERGE_PRESETS,
    buildRecipientUnits,
    buildRecipientVerificationEntry
  } = await import('../js/letters/mailMerge.js');
  const { getDefaultSchoolProfileForUnit } = await import('../js/letters/schoolProfile.js');

  const tpl = MAIL_MERGE_PRESETS.tagihan_keuangan;
  const units = buildRecipientUnits(SAMPLE_TAGIHAN_ROWS.slice(0, 2), tpl);
  const schoolProfile = getDefaultSchoolProfileForUnit('smk');

  const verif0 = buildRecipientVerificationEntry(tpl, units[0], 0, { schoolProfile, startSequence: 19 });
  const verif1 = buildRecipientVerificationEntry(tpl, units[1], 1, { schoolProfile, startSequence: 19 });

  const memMap = new Map();
  const mockStore = {
    async get(key, options = {}) {
      if (!memMap.has(key)) return null;
      const val = memMap.get(key);
      return options?.type === 'json' ? JSON.parse(val) : val;
    },
    async setJSON(key, value, options = {}) {
      if (options?.onlyIfNew && memMap.has(key)) return { modified: false, etag: 'existing' };
      memMap.set(key, JSON.stringify(value));
      return { modified: true, etag: 'etag-1' };
    }
  };
  const factory = () => mockStore;

  const postRes = await handleVerifyRequest(
    new Request('https://example.netlify.app/verify-letter', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ batch: true, items: [verif0.payload, verif1.payload] })
    }),
    {},
    factory
  );
  assert.equal(postRes.status, 201);
  const postJson = await postRes.json();
  assert.equal(postJson.ok, true);
  assert.equal(postJson.count, 2);

  const getRes0 = await handleVerifyRequest(
    new Request(`https://example.netlify.app/verify-letter?v=${encodeURIComponent(verif0.verificationId)}`, { method: 'GET' }),
    {},
    factory
  );
  const getRes1 = await handleVerifyRequest(
    new Request(`https://example.netlify.app/verify-letter?v=${encodeURIComponent(verif1.verificationId)}`, { method: 'GET' }),
    {},
    factory
  );
  assert.equal(getRes0.status, 200);
  assert.equal(getRes1.status, 200);

  const json0 = await getRes0.json();
  const json1 = await getRes1.json();
  assert.equal(json0.verification.recipientName, verif0.payload.recipientName);
  assert.equal(json1.verification.recipientName, verif1.payload.recipientName);
  assert.notEqual(json0.verification.nomorSurat, json1.verification.nomorSurat);
  assert.equal(json0.verification.summary, verif0.payload.summary);
  assert.equal(json1.verification.summary, verif1.payload.summary);
});

test('Mail Merge Default & Quick Toggle: Preset standar aktifkan Barcode QR Unik siap cetak & tersedia kontrol cepat', async () => {
  const { MAIL_MERGE_PRESETS, heuristicAnalyzeColumns, SAMPLE_TAGIHAN_ROWS } = await import('../js/letters/mailMerge.js');
  const fs = await import('node:fs');

  assert.equal(MAIL_MERGE_PRESETS.tagihan_keuangan.signatureConfig.rightQrMode, 'qr');
  assert.equal(MAIL_MERGE_PRESETS.undangan_personal.signatureConfig.rightQrMode, 'qr');
  assert.equal(MAIL_MERGE_PRESETS.rincian_kolom_bebas.signatureConfig.rightQrMode, 'qr');

  const analyzed = heuristicAnalyzeColumns(Object.keys(SAMPLE_TAGIHAN_ROWS[0]), SAMPLE_TAGIHAN_ROWS);
  assert.equal(analyzed.signatureConfig.rightQrMode, 'qr');

  const viewSrc = fs.readFileSync(new URL('../js/ui/mailMergeView.js', import.meta.url), 'utf8');
  assert.ok(viewSrc.includes('mm-quick-right-mode'));
  assert.ok(viewSrc.includes('mm-btn-sahkan'));
  assert.ok(viewSrc.includes('mm-quick-left-admin-toggle'));
  assert.ok(viewSrc.includes('mm-range-qr-size'));
  assert.ok(viewSrc.includes('mm-range-sig-gap'));
});

test('Mail Merge Sahkan Digital Kepsek, Custom Ukuran QR/TTD, Geser Posisi, & Preservasi Edit Kanvas Word', async () => {
  const {
    SAMPLE_TAGIHAN_ROWS,
    MAIL_MERGE_PRESETS,
    cloneMailMergeTemplate,
    buildRecipientUnits,
    buildRecipientDocModel,
    buildCombinedMailMergeDocModel,
    renderHtmlTemplateForRecipient,
    syncSignatureInCanvasPages
  } = await import('../js/letters/mailMerge.js');
  const { getDefaultSchoolProfileForUnit, normalizeSchoolProfileNaming } = await import('../js/letters/schoolProfile.js');
  const {
    renderSignatureTableHtml,
    renderTableBlockToHtml,
    buildDocModelFromSmartPagesData
  } = await import('../js/ui/smartWordCanvas.js');

  const adminSigPng = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
  const kepsekSigPng = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAYAAABytg0kAAAAD0lEQVR42mNk+M9QzwAEAAgPAQG7X6sOAAAAAElFTkSuQmCC';

  const schoolProfile = normalizeSchoolProfileNaming({
    ...getDefaultSchoolProfileForUnit('smk'),
    adminFinanceSignatureImage: adminSigPng,
    principalSignatureImage: kepsekSigPng
  });

  // 1. Mode Pengesahan "digital" -> menempelkan TTD Digital Kepsek langsung di HTML & .docx
  const digitalTpl = cloneMailMergeTemplate(MAIL_MERGE_PRESETS.tagihan_keuangan);
  digitalTpl.signatureConfig = {
    showLeftAdminSig: true,
    useAdminSigImage: true,
    showRightKepsekSig: true,
    rightQrMode: 'digital',
    sigImgWidthCm: 3.5,
    sigGapPct: 22
  };
  const units = buildRecipientUnits(SAMPLE_TAGIHAN_ROWS.slice(0, 2), digitalTpl);
  const digitalDoc = buildCombinedMailMergeDocModel(digitalTpl, units, { schoolProfile, startSequence: 10 });
  const sigBlks = digitalDoc.blocks.filter(b => b.type === 'letterSignature');
  assert.equal(sigBlks[0].signatureMode, 'digital');
  assert.equal(sigBlks[0].rightSignatureImage, kepsekSigPng);
  assert.equal(sigBlks[0].sigGapPct, 22);

  const digitalDocx = await renderDocx(digitalDoc, 'uint8array');
  const digitalZip = await readZipPackage(digitalDocx);
  assert.ok(digitalZip.file('word/media/sig_admin_1.png'));
  assert.ok(digitalZip.file('word/media/sig_right_1.png'), 'TTD Digital Kepala Sekolah wajib disematkan ke word/media/sig_right_1.png');
  assert.equal(digitalZip.file('word/media/sig_right_2.png'), null, 'TTD Digital Kepsek identik harus dideduplikasi');

  // 2. Ukuran Barcode QR kustom (3.0 cm -> 1080000 EMU) pada structured & canvas_html -> DOCX
  const qrSizeTpl = cloneMailMergeTemplate(MAIL_MERGE_PRESETS.tagihan_keuangan);
  qrSizeTpl.signatureConfig = {
    showLeftAdminSig: true,
    useAdminSigImage: true,
    showRightKepsekSig: true,
    rightQrMode: 'qr',
    qrSizeCm: 3.0,
    sigGapPct: 24
  };
  const qrDoc = buildRecipientDocModel(qrSizeTpl, units[0], 0, { schoolProfile, startSequence: 5 });
  const qrBytes = await renderDocx(qrDoc, 'uint8array');
  const qrZip = await readZipPackage(qrBytes);
  const qrXml = await qrZip.file('word/document.xml').async('string');
  assert.ok(qrXml.includes('cx="1080000" cy="1080000"'), 'Ukuran custom QR 3.0 cm wajib menjadi 1080000 EMU di DOCX');

  // 3. Sinkron ke Edit Kanvas Word & Preservasi Edit User saat kembali ke Pratinjau Merge
  const canvasTpl = cloneMailMergeTemplate(qrSizeTpl);
  canvasTpl.masterMode = 'canvas_html';
  canvasTpl.masterPages = syncSignatureInCanvasPages(
    [{ id: 'p1', html: '<p>Kepada {{Nama_Siswa}}</p><p>[[TABEL_MAIL_MERGE]]</p><p>Penutup.</p>' }],
    canvasTpl,
    schoolProfile,
    { renderSignatureTableHtmlFn: renderSignatureTableHtml, previewQrDataUrl: kepsekSigPng, preserveLayout: false }
  );
  assert.ok(canvasTpl.masterPages[0].html.includes('smart-sig-left'), 'Edit Kanvas Word wajib langsung menampilkan TTD Admin Kiri');
  assert.ok(canvasTpl.masterPages[0].html.includes('smart-sig-qr-img'), 'Edit Kanvas Word wajib menampilkan preview ukuran QR');

  // Simulasikan user mengedit posisi sel kanan & teks jabatan di Edit Kanvas Word
  canvasTpl.masterPages[0].html = canvasTpl.masterPages[0].html
    .replace('class="smart-sig-cell" style="width: 38%; text-align: left; vertical-align: top;"', 'class="smart-sig-cell" style="width: 38%; padding-left: 36px; text-align: right; vertical-align: top;"')
    .replace('Kepala Sekolah', 'Kepala SMK Custom Posisi');

  const mergedAfterUserEdit = renderHtmlTemplateForRecipient(canvasTpl, units[0], 0, {
    schoolProfile,
    startSequence: 5,
    renderTableBlockHtmlFn: renderTableBlockToHtml,
    renderSignatureTableHtmlFn: renderSignatureTableHtml
  });
  const finalHtml = mergedAfterUserEdit.pages[0].html;
  assert.ok(finalHtml.includes('padding-left: 36px; text-align: right'), 'Gaya/posisi TTD yang dirapikan di Edit Kanvas Word wajib tetap bertahan saat Pratinjau Merge');
  assert.ok(finalHtml.includes('Kepala SMK Custom Posisi'), 'Edit teks TTD dari Edit Kanvas Word wajib tetap bertahan');
  assert.ok(finalHtml.includes('smart-sig-qr-img'), 'Slot QR unik siswa wajib tetap terpasang ke struktur TTD yang sudah dirapikan');

  // Pastikan buildDocModelFromSmartPagesData menangkap custom QR size & gap ke DOCX
  const reparsedDoc = buildCombinedMailMergeDocModel(canvasTpl, units, {
    schoolProfile,
    startSequence: 5,
    buildDocModelFromPages: buildDocModelFromSmartPagesData,
    renderTableBlockHtmlFn: renderTableBlockToHtml,
    renderSignatureTableHtmlFn: renderSignatureTableHtml
  });
  const reparsedSig = reparsedDoc.blocks.find(b => b.type === 'letterSignature');
  assert.equal(reparsedSig.qrSizeCm, 3.0);
  assert.equal(reparsedSig.sigGapPct, 24);
});

test('Parser Excel Kebal: Prefix <x:row>/<x:c>, Target ../xl/..., Sheet1 kosong -> auto pilih Sheet2, inlineStr, & HTML .xls', async () => {
  const { parseSpreadsheetInput } = await import('../js/letters/mailMerge.js');
  const { createZipPackage } = await import('../js/utils/zip.js');

  const xlsxFiles = {
    '[Content_Types].xml': `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"></Types>`,
    '_rels/.rels': `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Target="xl/workbook.xml"/></Relationships>`,
    'xl/workbook.xml': `<?xml version="1.0" encoding="UTF-8"?><x:workbook xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><x:sheets><x:sheet name="Sampul_Kosong" sheetId="1" r:id="rId1"/><x:sheet name="Tagihan_2026" sheetId="2" r:id="rId2"/></x:sheets></x:workbook>`,
    'xl/_rels/workbook.xml.rels': `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Target="/xl/worksheets/sheet1.xml"/><Relationship Id="rId2" Target="../xl/worksheets/sheet2.xml"/><Relationship Id="rId3" Target="sharedStrings.xml"/></Relationships>`,
    'xl/SharedStrings.xml': `<?xml version="1.0" encoding="UTF-8"?><x:sst xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:si><x:t>NAMA_SISWA</x:t></x:si><x:si><x:t>KELAS</x:t></x:si><x:si><x:t>SPP_X</x:t></x:si><x:si><x:t>JUMLAH</x:t></x:si><x:si><x:t>AHMAD FAHRI</x:t></x:si></x:sst>`,
    'xl/worksheets/sheet1.xml': `<?xml version="1.0" encoding="UTF-8"?><x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:sheetData/></x:worksheet>`,
    'xl/worksheets/sheet2.xml': `<?xml version="1.0" encoding="UTF-8"?><x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
      <x:sheetData>
        <x:row r="1"><x:c r="A1" t="inlineStr"><x:is><x:t>REKAP TAGIHAN SMP &amp; SMK 2026</x:t></x:is></x:c></x:row>
        <x:row r="3"><x:c r="A3" t="s"><x:v>0</x:v></x:c><x:c r="B3" t="s"><x:v>1</x:v></x:c><x:c r="C3" t="s"><x:v>2</x:v></x:c><x:c r="D3" t="s"><x:v>3</x:v></x:c></x:row>
        <x:row r="4"><x:c r="A4" t="s"><x:v>4</x:v></x:c><x:c r="B4" t="inlineStr"><x:is><x:t>XII ATPH</x:t></x:is></x:c><x:c r="C4"><x:v>80000</x:v></x:c><x:c r="D4"><x:v>80000</x:v></x:c></x:row>
        <x:row r="5"><x:c r="A5" t="inlineStr"><x:is><x:t>BUDI SANTOSO</x:t></x:is></x:c><x:c r="B5" t="inlineStr"><x:is><x:t>VIII A</x:t></x:is></x:c><x:c r="C5"><x:v>150000</x:v></x:c><x:c r="D5"><x:v>150000</x:v></x:c></x:row>
      </x:sheetData>
    </x:worksheet>`
  };
  const zipBytes = await createZipPackage(xlsxFiles, 'uint8array');
  const parsedXlsx = await parseSpreadsheetInput(zipBytes, 'Mail_Merge_Tagihan_SMP_SMK_2026.xlsx');

  assert.equal(parsedXlsx.activeSheetName, 'Tagihan_2026', 'Otomatis memilih sheet yang berisi data, bukan sheet1 yang kosong');
  const activeSheet = parsedXlsx.sheets.find(s => s.name === parsedXlsx.activeSheetName);
  assert.deepEqual(activeSheet.headers, ['NAMA_SISWA', 'KELAS', 'SPP_X', 'JUMLAH']);
  assert.equal(activeSheet.records.length, 2);
  assert.equal(activeSheet.records[0].NAMA_SISWA, 'AHMAD FAHRI');
  assert.equal(activeSheet.records[1].NAMA_SISWA, 'BUDI SANTOSO');
  assert.equal(activeSheet.records[1].KELAS, 'VIII A');

  // HTML table exported as .xls
  const htmlXls = `<html><body><table><tr><th>NAMA_SISWA</th><th>KELAS</th><th>JUMLAH</th></tr><tr><td>SITI AMINAH</td><td>XI DKV</td><td>300000</td></tr></table></body></html>`;
  const fakeFile = {
    name: 'ekspor_tagihan.xls',
    type: 'application/vnd.ms-excel',
    async arrayBuffer() { return new TextEncoder().encode(htmlXls).buffer; },
    async text() { return htmlXls; }
  };
  const parsedXls = await parseSpreadsheetInput(fakeFile, 'ekspor_tagihan.xls');
  assert.equal(parsedXls.sheets[0].records.length, 1);
  assert.equal(parsedXls.sheets[0].records[0].NAMA_SISWA, 'SITI AMINAH');
  assert.equal(parsedXls.sheets[0].records[0].JUMLAH, '300000');
});

test('AI Petakan Placeholder Cepat & Pintar: Masking Base64/TTD agar payload ringan, sinkron tabel Excel [[TABEL_MAIL_MERGE]], & fallback lokal instan', async () => {
  const {
    extractAndMaskCanvasForAi,
    heuristicMapCanvasWithExcel
  } = await import('../js/letters/mailMerge.js');
  const { mapPlaceholdersToCanvasTemplateWithAi } = await import('../js/ai/client.js');

  const hugeFakeBase64 = 'data:image/png;base64,' + 'A'.repeat(25000);
  const sampleCanvasHtml = `
    <div class="sheet-kop-container"><img src="${hugeFakeBase64}" class="sheet-kop-image"/></div>
    <h2 data-smart-role="title">SURAT PEMBERITAHUAN TAGIHAN</h2>
    <p data-smart-role="nomor">Nomor: 421/019/PBR.SMKITA/XI/2026</p>
    <p>Kepada Orang Tua/Wali dari <strong>AHMAD FAHRI</strong> (Kelas <span>XII ATPH</span>)</p>
    <table class="smart-word-table">
      <thead><tr><th>No</th><th>Jenis Tagihan / Rincian</th><th>Nominal</th></tr></thead>
      <tbody>
        <tr><td>1</td><td>SPP Kelas X</td><td>Rp 80.000</td></tr>
        <tr><td colspan="2">JUMLAH TOTAL TAGIHAN</td><td>Rp 1.880.000</td></tr>
      </tbody>
    </table>
    <p><strong>Catatan :</strong> Harap konfirmasi ke Bagian Keuangan.</p>
    <table class="smart-sig-table" data-smart-role="signature"><tbody><tr><td class="smart-sig-left"><img src="${hugeFakeBase64}"/></td><td class="smart-sig-cell"><img src="${hugeFakeBase64}"/>Dian Nurhamdani</td></tr></tbody></table>
  `;

  // 1. Masking memangkas >95% payload Base64/Kop/TTD sebelum ke AI
  const { maskedHtml, detailTable } = extractAndMaskCanvasForAi(sampleCanvasHtml);
  assert.ok(maskedHtml.length < 1500, 'Payload ke AI wajib ringkas tanpa base64 gambar');
  assert.equal(maskedHtml.includes('AAAA'), false);
  assert.deepEqual(detailTable.headers, ['No', 'Jenis Tagihan / Rincian', 'Nominal']);

  const headers = ['NAMA_SISWA', 'KELAS_JURUSAN', 'SERAGAM', 'SPP_X', 'PKL', 'JUMLAH'];
  const sampleRows = [
    { NAMA_SISWA: 'AHMAD FAHRI', KELAS_JURUSAN: 'XII ATPH', SERAGAM: '250000', SPP_X: '80000', PKL: '1550000', JUMLAH: '1880000' }
  ];

  // 2. Uji mapPlaceholdersToCanvasTemplateWithAi dengan respons JSON ringkas + auto-restore signature & kop
  const origFetch = globalThis.fetch;
  let capturedReqBody = '';
  try {
    globalThis.fetch = async (_url, init) => {
      capturedReqBody = String(init?.body || '');
      return new Response(JSON.stringify({
        candidates: [{
          content: {
            parts: [{
              text: JSON.stringify({
                recipientField: 'NAMA_SISWA',
                groupByField: '',
                useDynamicTable: true,
                textReplacements: [
                  { find: 'AHMAD FAHRI', replace: '{{NAMA_SISWA}}' },
                  { find: 'XII ATPH', replace: '{{KELAS_JURUSAN}}' }
                ],
                tableConfig: {
                  mode: 'breakdown_rows',
                  totalField: 'JUMLAH',
                  breakdownItems: [
                    { label: 'Seragam Sekolah', field: 'SERAGAM', format: 'currency' },
                    { label: 'SPP Kelas X', field: 'SPP_X', format: 'currency' },
                    { label: 'Biaya PKL', field: 'PKL', format: 'currency' }
                  ]
                },
                analysisNote: 'Pemetaan & sinkron tabel 3 item berhasil.'
              })
            }]
          }
        }]
      }), { status: 200, headers: { 'Content-Type': 'application/json' } });
    };

    const aiRes = await mapPlaceholdersToCanvasTemplateWithAi({
      masterHtml: sampleCanvasHtml,
      headers,
      sampleRows
    });

    assert.equal(capturedReqBody.includes('AAAA'), false, 'Request ke server AI tidak boleh mengirim string Base64 gambar');
    assert.ok(aiRes.html.includes('{{NAMA_SISWA}}'));
    assert.ok(aiRes.html.includes('{{KELAS_JURUSAN}}'));
    // Wajib menimpa tabel yang SUDAH ADA secara in-place (TIDAK membuat tabel baru / mengganti dengan [[TABEL_MAIL_MERGE]])
    assert.equal((aiRes.html.match(/<table\b/gi) || []).length, 2, 'Jumlah <table> wajib tetap 2 (1 tabel rincian asli + 1 tabel TTD), dilarang membuat tabel baru');
    assert.equal(aiRes.html.includes('[[TABEL_MAIL_MERGE]]'), false, 'Tabel contoh yang sudah ada wajib ditimpa in-place, bukan diganti marker baru');
    assert.ok(aiRes.html.includes('{{rupiah:SPP_X}}'), 'Baris SPP pada tabel asli wajib tertimpa {{rupiah:SPP_X}}');
    assert.ok(aiRes.html.includes('{{rupiah:SERAGAM}}'), 'Kolom Excel tambahan wajib disisipkan di DALAM tabel yang sama');
    assert.ok(aiRes.html.includes('{{rupiah:PKL}}'), 'Kolom PKL wajib disisipkan di DALAM tabel yang sama');
    assert.ok(aiRes.html.includes('{{rupiah:JUMLAH}}'), 'Baris JUMLAH TOTAL wajib tertimpa {{rupiah:JUMLAH}}');
    assert.ok(aiRes.html.includes('Catatan :'), 'Catatan kaki wajib utuh');
    assert.ok(aiRes.html.includes('data-smart-role="signature"'), 'Blok TTD asli wajib dipulihkan utuh');
    assert.ok(aiRes.html.includes(hugeFakeBase64), 'Gambar Base64 Kop/TTD wajib dipulihkan utuh');
    assert.equal(aiRes.tableConfig.breakdownItems.length, 3);
    assert.equal(aiRes.tableConfig.totalField, 'JUMLAH');

    // 3. Fallback heuristik lokal bila jaringan error -> tetap sukses cepat & menimpa tabel asli in-place
    globalThis.fetch = async () => { throw new Error('Network down'); };
    const fallbackRes = await mapPlaceholdersToCanvasTemplateWithAi({
      masterHtml: sampleCanvasHtml,
      headers,
      sampleRows
    });
    assert.ok(fallbackRes.html.includes('{{NAMA_SISWA}}'));
    assert.equal((fallbackRes.html.match(/<table\b/gi) || []).length, 2, 'Fallback lokal wajib menjaga jumlah tabel tetap sama');
    assert.ok(fallbackRes.html.includes('{{rupiah:SPP_X}}'));
    assert.ok(fallbackRes.html.includes('{{rupiah:SERAGAM}}'));
    assert.ok(fallbackRes.html.includes('{{rupiah:JUMLAH}}'));
    assert.ok(fallbackRes.tableConfig.breakdownItems.some(i => i.field === 'SERAGAM'));
  } finally {
    globalThis.fetch = origFetch;
  }

  // Direct heuristic verification (termasuk skenario 2 tabel: Identitas KV + Rincian + TTD + Kunci QR sebelum SAH)
  const localDirect = heuristicMapCanvasWithExcel({ masterHtml: sampleCanvasHtml, headers, sampleRows });
  assert.equal(localDirect.recipientField, 'NAMA_SISWA');
  assert.equal(localDirect.tableConfig.colLabelHeader, 'Jenis Tagihan / Rincian');

  const multiTableHtml = `
    <table class="smart-identity-table"><tbody>
      <tr><td>Nama Siswa</td><td>:</td><td>Contoh Nama</td></tr>
      <tr><td>Kelas</td><td>:</td><td>X RPL</td></tr>
    </tbody></table>
    <table class="smart-word-table" data-border-style="grid">
      <thead><tr><th>No</th><th>Uraian</th><th>Nominal</th></tr></thead>
      <tbody>
        <tr><td>1</td><td>SPP</td><td>Rp 50.000</td></tr>
        <tr><td colspan="2">Total</td><td>Rp 50.000</td></tr>
      </tbody>
    </table>
    <table class="smart-sig-table" data-smart-role="signature"><tbody><tr><td class="smart-sig-cell"><div class="smart-sig-qr-wrap"><img class="smart-sig-qr-img" src="data:image/png;base64,OLDQR" alt="Barcode QR Pengesahan Surat" /></div></td></tr></tbody></table>
  `;
  const multiMapped = heuristicMapCanvasWithExcel({ masterHtml: multiTableHtml, headers, sampleRows });
  assert.equal((multiMapped.html.match(/<table\b/gi) || []).length, 3, 'Wajib menimpa kedua tabel in-place tanpa menambah tabel baru');
  assert.ok(multiMapped.html.includes('<td>{{NAMA_SISWA}}</td>'), 'Tabel Identitas KV wajib terpetakan in-place');
  assert.ok(multiMapped.html.includes('<td>{{KELAS_JURUSAN}}</td>'), 'Tabel Identitas Kelas wajib terpetakan in-place');
  assert.ok(multiMapped.html.includes('{{rupiah:SPP_X}}'), 'Tabel rincian wajib terpetakan in-place');

  // Kunci QR sebelum SAH: syncSignatureInCanvasPages tanpa previewQrDataUrl wajib menghapus QR lama
  const { syncSignatureInCanvasPages, renderHtmlTemplateForRecipient } = await import('../js/letters/mailMerge.js');
  const { renderSignatureTableHtml } = await import('../js/ui/smartWordCanvas.js');
  const lockedPages = syncSignatureInCanvasPages(
    [{ id: 'p1', html: multiMapped.html }],
    { signatureConfig: { showLeftAdminSig: false, showRightKepsekSig: true, rightQrMode: 'qr' } },
    { schoolName: 'SMK IT Al-Hawari', principalName: 'Ahmad Fauzi' },
    { renderSignatureTableHtmlFn: renderSignatureTableHtml, previewQrDataUrl: '' }
  );
  assert.equal(lockedPages[0].html.includes('smart-sig-qr-img'), false, 'QR Code DILARANG tampil di kanvas sebelum disahkan');
  assert.equal(lockedPages[0].html.includes('OLDQR'), false, 'QR lama pada template wajib dibersihkan sebelum disahkan');

  const unauthRender = renderHtmlTemplateForRecipient(
    {
      masterMode: 'canvas_html',
      masterPages: [{ id: 'p1', html: multiMapped.html }],
      recipientField: 'NAMA_SISWA',
      signatureConfig: { showLeftAdminSig: false, showRightKepsekSig: true, rightQrMode: 'qr' }
    },
    { key: 'AHMAD FAHRI', primaryRow: sampleRows[0], rows: [sampleRows[0]] },
    0,
    {
      schoolProfile: { schoolName: 'SMK IT Al-Hawari', principalName: 'Ahmad Fauzi' },
      renderSignatureTableHtmlFn: renderSignatureTableHtml,
      requireExplicitVerification: true,
      verificationEntry: null
    }
  );
  assert.equal(unauthRender.pages[0].html.includes('smart-sig-qr-img'), false, 'Pratinjau sebelum SAH dilarang menampilkan QR Code');
  assert.equal(unauthRender.pages[0].html.includes('OLDQR'), false, 'QR lama tidak boleh bocor saat pratinjau belum SAH');
});

test('Ukuran TTD Administrasi Keuangan independen vs TTD Kepsek & tata letak full-width Mail Merge', async () => {
  const {
    SAMPLE_TAGIHAN_ROWS,
    MAIL_MERGE_PRESETS,
    cloneMailMergeTemplate,
    normalizeSignatureConfig,
    buildRecipientUnits,
    buildCombinedMailMergeDocModel,
    syncSignatureInCanvasPages
  } = await import('../js/letters/mailMerge.js');
  const { getDefaultSchoolProfileForUnit, normalizeSchoolProfileNaming } = await import('../js/letters/schoolProfile.js');
  const {
    renderSignatureTableHtml,
    buildDocModelFromSmartPagesData
  } = await import('../js/ui/smartWordCanvas.js');
  const fs = await import('node:fs');

  const adminSigPng = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
  const kepsekSigPng = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAYAAABytg0kAAAAD0lEQVR42mNk+M9QzwAEAAgPAQG7X6sOAAAAAElFTkSuQmCC';

  const schoolProfile = normalizeSchoolProfileNaming({
    ...getDefaultSchoolProfileForUnit('smk'),
    adminFinanceSignatureImage: adminSigPng,
    principalSignatureImage: kepsekSigPng
  });

  // 1. Normalisasi memisahkan ukuran Admin vs Kepsek (fallback ke sigImgWidthCm jika hanya satu yang diisi)
  const norm = normalizeSignatureConfig({
    showLeftAdminSig: true,
    rightQrMode: 'digital',
    adminSigWidthCm: 4.2,
    kepsekSigWidthCm: 2.3,
    sigImgWidthCm: 3.1
  });
  assert.equal(norm.adminSigWidthCm, 4.2);
  assert.equal(norm.kepsekSigWidthCm, 2.3);

  // 2. DOCX Export memakai EMU berbeda (4.2cm -> 1512000 EMU, 2.3cm -> 828000 EMU)
  const tpl = cloneMailMergeTemplate(MAIL_MERGE_PRESETS.tagihan_keuangan);
  tpl.signatureConfig = norm;
  const units = buildRecipientUnits(SAMPLE_TAGIHAN_ROWS.slice(0, 1), tpl);
  const docModel = buildCombinedMailMergeDocModel(tpl, units, { schoolProfile, startSequence: 1 });
  const docxBytes = await renderDocx(docModel, 'uint8array');
  const docxZip = await readZipPackage(docxBytes);
  const docXml = await docxZip.file('word/document.xml').async('string');
  assert.ok(docXml.includes('cx="1512000"'), 'TTD Admin 4.2 cm wajib menjadi 1512000 EMU di DOCX');
  assert.ok(docXml.includes('cx="828000"'), 'TTD Kepsek 2.3 cm wajib menjadi 828000 EMU di DOCX');

  // 3. Canvas HTML round-trip menjaga kedua ukuran terpisah saat diparse kembali ke DocModel
  const pages = syncSignatureInCanvasPages(
    [{ id: 'p1', html: '<p>Yth. {{Nama_Siswa}}</p><p>[[TABEL_MAIL_MERGE]]</p>' }],
    tpl,
    schoolProfile,
    { renderSignatureTableHtmlFn: renderSignatureTableHtml, preserveLayout: false }
  );
  const canvasHtml = pages[0].html;
  assert.ok(canvasHtml.includes('data-admin-cm="4.2"'), 'HTML Kanvas wajib mencantumkan data-admin-cm="4.2"');
  assert.ok(canvasHtml.includes('data-kepsek-cm="2.3"'), 'HTML Kanvas wajib mencantumkan data-kepsek-cm="2.3"');
  assert.ok(canvasHtml.includes('width: 4.2cm;'), 'Gambar TTD Admin wajib memakai width: 4.2cm');
  assert.ok(canvasHtml.includes('width: 2.3cm;'), 'Gambar TTD Kepsek wajib memakai width: 2.3cm');

  const reparsedDoc = buildDocModelFromSmartPagesData({
    pages,
    schoolProfile,
    fallbackKopUnit: 'smk'
  });
  const sigBlock = reparsedDoc.blocks.find(b => b.type === 'letterSignature');
  assert.ok(sigBlock, 'Blok letterSignature harus terdeteksi setelah round-trip HTML');
  assert.equal(sigBlock.adminSigWidthCm, 4.2);
  assert.equal(sigBlock.kepsekSigWidthCm, 2.3);

  // 4. UI Slider independen, tata letak full-width, & cache-buster
  const viewSrc = fs.readFileSync(new URL('../js/ui/mailMergeView.js', import.meta.url), 'utf8');
  const cssSrc = fs.readFileSync(new URL('../css/app.css', import.meta.url), 'utf8');
  assert.ok(viewSrc.includes('mm-range-admin-img'));
  assert.ok(viewSrc.includes('mm-range-kepsek-img'));
  assert.ok(viewSrc.includes('mm-tab-range-admin-img'));
  assert.ok(viewSrc.includes('mm-tab-range-kepsek-img'));
  assert.ok(viewSrc.includes('mm-shell-full'));
  assert.ok(viewSrc.includes('mm-top-commandbar'));
  assert.ok(cssSrc.includes('.mm-shell-full'));
  assert.ok(cssSrc.includes('.mm-top-commandbar'));
});

test('Tombol Cetak tanpa unsur pengesahan, QR hanya muncul setelah Sahkan sukses, & progres loading 1-100%', async () => {
  const {
    SAMPLE_TAGIHAN_ROWS,
    MAIL_MERGE_PRESETS,
    cloneMailMergeTemplate,
    buildRecipientUnits,
    buildRecipientDocModel,
    buildCombinedMailMergeDocModel,
    buildRecipientVerificationEntry,
    renderHtmlTemplateForRecipient
  } = await import('../js/letters/mailMerge.js');
  const { registerBatchVerificationsInCloud } = await import('../js/letters/verification.js');
  const { createSahkanProgressController } = await import('../js/ui/printChoiceModal.js');
  const { getDefaultSchoolProfileForUnit } = await import('../js/letters/schoolProfile.js');
  const { renderTableBlockToHtml, renderSignatureTableHtml } = await import('../js/ui/smartWordCanvas.js');
  const fs = await import('node:fs');

  const schoolProfile = getDefaultSchoolProfileForUnit('smk');
  const tpl = cloneMailMergeTemplate(MAIL_MERGE_PRESETS.tagihan_keuangan);
  tpl.signatureConfig = {
    showLeftAdminSig: true,
    showRightKepsekSig: true,
    rightQrMode: 'qr'
  };
  const units = buildRecipientUnits(SAMPLE_TAGIHAN_ROWS.slice(0, 2), tpl);

  // 1. Sebelum disahkan (requireExplicitVerification: true & tanpa verificationEntry) -> TANPA Barcode QR di DOCX & HTML
  const unauthDoc = buildCombinedMailMergeDocModel(tpl, units, {
    schoolProfile,
    startSequence: 1,
    requireExplicitVerification: true
  });
  const unauthSig = unauthDoc.blocks.filter(b => b.type === 'letterSignature');
  assert.equal(unauthSig.length, 2);
  assert.equal(unauthSig[0].signatureMode, 'manual');
  assert.equal(unauthSig[0].qrImage || '', '');

  const unauthBytes = await renderDocx(unauthDoc, 'uint8array');
  const unauthZip = await readZipPackage(unauthBytes);
  assert.equal(unauthZip.file('word/media/qr.png'), null, 'Dokumen cetak sebelum Sahkan TIDAK boleh memiliki word/media/qr.png');

  const canvasTplWithPreviewQr = cloneMailMergeTemplate(tpl);
  canvasTplWithPreviewQr.masterMode = 'canvas_html';
  canvasTplWithPreviewQr.masterPages = [{
    id: 'p1',
    html: '<p>Kepada {{Nama_Siswa}}</p><table class="smart-sig-table" data-smart-role="signature"><tbody><tr><td class="smart-sig-cell"><div class="smart-sig-qr-wrap" data-sig-role="qr"><img class="smart-sig-qr-img" src="data:image/png;base64,AAAA" /><div class="smart-sig-qr-cap">Disahkan</div></div>Kepala Sekolah</td></tr></tbody></table>'
  }];
  const unauthCanvasHtml = renderHtmlTemplateForRecipient(canvasTplWithPreviewQr, units[0], 0, {
    schoolProfile,
    startSequence: 1,
    renderTableBlockHtmlFn: renderTableBlockToHtml,
    renderSignatureTableHtmlFn: renderSignatureTableHtml,
    requireExplicitVerification: true
  });
  assert.equal(unauthCanvasHtml.pages[0].html.includes('smart-sig-qr-img'), false, 'HTML cetak sebelum Sahkan harus membersihkan slot QR');

  // 2. Setelah Sahkan sukses (verificationEntry diteruskan) -> Barcode QR muncul saat dicetak / ekspor
  const verif0 = buildRecipientVerificationEntry(tpl, units[0], 0, { schoolProfile, startSequence: 1 });
  const authCanvasHtml = renderHtmlTemplateForRecipient(canvasTplWithPreviewQr, units[0], 0, {
    schoolProfile,
    startSequence: 1,
    renderTableBlockHtmlFn: renderTableBlockToHtml,
    renderSignatureTableHtmlFn: renderSignatureTableHtml,
    requireExplicitVerification: false,
    verificationEntry: verif0
  });
  assert.ok(authCanvasHtml.pages[0].html.includes('smart-sig-qr-img'), 'Setelah Sahkan sukses, QR harus muncul di hasil cetak HTML');

  const authDoc = buildRecipientDocModel(tpl, units[0], 0, {
    schoolProfile,
    startSequence: 1,
    requireExplicitVerification: false,
    verificationEntry: verif0
  });
  const authBytes = await renderDocx(authDoc, 'uint8array');
  const authZip = await readZipPackage(authBytes);
  assert.ok(authZip.file('word/media/qr.png'), 'Setelah Sahkan sukses, QR wajib ikut terpasang di DOCX');

  // 3. Callback progress 1-100% di registerBatchVerificationsInCloud berjalan per chunk
  const origFetch = globalThis.fetch;
  const ticks = [];
  try {
    globalThis.fetch = async (_url, init) => {
      const parsed = JSON.parse(init.body);
      return {
        ok: true,
        status: 201,
        async text() {
          return JSON.stringify({ ok: true, count: parsed.items.length, items: parsed.items });
        }
      };
    };
    const batchRes = await registerBatchVerificationsInCloud(
      [{ id: 1 }, { id: 2 }, { id: 3 }, { id: 4 }, { id: 5 }],
      {
        chunkSize: 2,
        onProgress: (info) => ticks.push(info.processed)
      }
    );
    assert.equal(batchRes.ok, true);
    assert.equal(batchRes.registeredCount, 5);
    assert.deepEqual(ticks, [0, 2, 4, 5]);
  } finally {
    globalThis.fetch = origFetch;
  }

  // Controller progress aman dipanggil di Node (tanpa DOM)
  const noDomCtrl = createSahkanProgressController({ title: 'Uji' });
  noDomCtrl.update(50, 'Halfway', 1);
  await noDomCtrl.complete();

  // 4. Verifikasi sumber UI: Print tidak memanggil pengesahan & modal 1-100% tersedia
  const viewSrc = fs.readFileSync(new URL('../js/ui/mailMergeView.js', import.meta.url), 'utf8');
  const smartSrc = fs.readFileSync(new URL('../js/ui/smartWordCanvas.js', import.meta.url), 'utf8');
  const wordSrc = fs.readFileSync(new URL('../js/ui/wordCanvas.js', import.meta.url), 'utf8');
  const modalSrc = fs.readFileSync(new URL('../js/ui/printChoiceModal.js', import.meta.url), 'utf8');
  const cssSrc = fs.readFileSync(new URL('../css/app.css', import.meta.url), 'utf8');

  assert.equal(viewSrc.includes('ensureBatchQrRegistered'), false, 'Mail Merge tidak boleh auto-mendaftarkan QR di luar tombol Sahkan');
  assert.ok(viewSrc.includes('authorizeBatchWithProgress'));
  assert.ok(viewSrc.includes('isCurrentBatchAuthorized'));
  assert.ok(modalSrc.includes('sahkan-prog-pct'));
  assert.ok(modalSrc.includes('sahkan-prog-fill'));
  assert.ok(cssSrc.includes('.sahkan-progress-overlay'));
  assert.equal(/triggerSmartCanvasPrintWithChoice[\s\S]{0,1200}openPrintSignatureChoiceModal/.test(smartSrc), false, 'Cetak Word Pro tidak boleh membuka modal pengesahan');
  assert.equal(/triggerWordCanvasPrintWithChoice[\s\S]{0,1200}openPrintSignatureChoiceModal/.test(wordSrc), false, 'Cetak Lembar Kerja tidak boleh membuka modal pengesahan');
});

// Tiny valid 1x1 PNG fixtures (repeated padding/chunks safe base64 > 256 chars for media deduplication too)
const TINY_PNG_RED = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8DwHwAFBQIAX8jx0gAAAABJRU5ErkJggg==';
const TINY_PNG_BLUE = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkWPjfDwAEfQHzbpFsPDAAAAAElFTkSuQmCC';

test('Multi-unit combined .docx & ZIP export preserve custom Kop PNGs per SMK/SMP recipient', async () => {
  const mixedRecords = [
    { Nama_Siswa: 'Rina SMK', Kelas: 'XII RPL', Total_Tagihan: '500000', _included: true },
    { Nama_Siswa: 'Budi SMP', Kelas: 'VIII A (SMP)', Total_Tagihan: '400000', _included: true }
  ];
  const tpl = cloneMailMergeTemplate(MAIL_MERGE_PRESETS.tagihan_keuangan);
  tpl.unitMode = 'auto';

  const baseProfile = {
    ...DEFAULT_SCHOOL_PROFILE,
    unitId: 'smk',
    kopImage: TINY_PNG_RED,
    smkProfile: { ...(DEFAULT_SCHOOL_PROFILE.smkProfile || {}), kopImage: TINY_PNG_RED },
    smpProfile: { ...(DEFAULT_SCHOOL_PROFILE.smpProfile || {}), kopImage: TINY_PNG_BLUE }
  };

  const units = buildRecipientUnits(mixedRecords, tpl);
  assert.equal(units.length, 2);

  const combinedDoc = buildCombinedMailMergeDocModel(tpl, units, {
    schoolProfile: baseProfile,
    fallbackUnitId: 'smk',
    startSequence: 10
  });

  const combinedBytes = await renderDocx(combinedDoc, 'uint8array');
  const zip = await readZipPackage(combinedBytes);
  const docXml = await zip.file('word/document.xml').async('string');
  const relsXml = await zip.file('word/_rels/document.xml.rels').async('string');

  assert.ok(zip.file('word/media/kop.png'), 'Harus menyematkan gambar Kop SMK ke word/media/kop.png');
  assert.ok(zip.file('word/media/kop_2.png'), 'Harus menyematkan gambar Kop SMP ke word/media/kop_2.png');
  assert.ok(relsXml.includes('Id="rIdKop"'), 'Relasi rIdKop harus ada');
  assert.ok(relsXml.includes('Id="rIdKop_2"'), 'Relasi rIdKop_2 harus ada');
  assert.ok(docXml.includes('r:embed="rIdKop"'), 'Dokumen harus menampilkan Kop SMK');
  assert.ok(docXml.includes('r:embed="rIdKop_2"'), 'Dokumen harus menampilkan Kop SMP');
});

test('Free cursor drag & Word Wrap Text modes (behind/front/top_bottom) emit OOXML wp:anchor XML', async () => {
  const htmlWithWrapModes = `
    <h2 class="smart-doc-title" data-smart-role="title">SURAT EDARAN</h2>
    <p class="smart-doc-nomor" data-smart-role="nomor">Nomor: 421.3/001/EDR.SMKITA/XI/2026</p>
    <p>Kepada Yth. Orang Tua / Wali Siswa</p>
    <figure class="doc-img-block align-center wrap-top_bottom" data-width-cm="8" data-align="center" data-wrap-mode="top_bottom" data-ox-cm="1.2" data-oy-cm="0.5">
      <div class="doc-img-frame"><img src="${TINY_PNG_BLUE}" alt="Foto" /></div>
    </figure>
    <table class="smart-sig-table" data-smart-role="signature" data-sig-layout="dual"
      data-admin-wrap="behind" data-admin-ox="-1.25" data-admin-oy="0.4"
      data-qr-wrap="front" data-qr-ox="1.5" data-qr-oy="-0.6">
      <tbody>
        <tr>
          <td class="smart-sig-left" data-sig-left="1" style="width: 38%;">
            <strong>Hormat kami</strong><br><span>Bagian Administrasi</span><br>
            <div class="smart-sig-admin-wrap wrap-behind" data-sig-role="admin" data-wrap-mode="behind" data-ox-cm="-1.25" data-oy-cm="0.4">
              <img src="${TINY_PNG_RED}" class="smart-sig-admin-img" data-sig-role="admin" data-admin-cm="3.2" />
            </div>
            <div><strong><u>Tanti Nurkomalasari, S.Pd</u></strong></div>
          </td>
          <td class="smart-sig-gap" style="width: 18%;"></td>
          <td class="smart-sig-cell" style="width: 44%;">
            Garut, 28 November 2026<br>Kepala Sekolah<br>
            <div class="smart-sig-qr-wrap wrap-front" data-sig-role="qr" data-wrap-mode="front" data-ox-cm="1.5" data-oy-cm="-0.6">
              <img src="${TINY_PNG_BLUE}" class="smart-sig-qr-img" data-sig-role="qr" data-qr-cm="2.4" />
              <div class="smart-sig-qr-cap">Disahkan secara elektronik</div>
            </div>
            <div><strong><u>Dian Nurhamdani, S.Pd.</u></strong><br>NIP. -</div>
          </td>
        </tr>
      </tbody>
    </table>
  `;

  const parsedModel = buildDocModelFromSmartPagesData({
    pages: [{ id: 'p1', html: htmlWithWrapModes }],
    schoolProfile: { ...DEFAULT_SCHOOL_PROFILE, kopImage: TINY_PNG_RED },
    letterOptions: { showKop: true, paperSize: 'a4' }
  });

  const imgBlk = parsedModel.blocks.find(b => b.type === 'image');
  assert.equal(imgBlk?.wrapMode, 'top_bottom');
  assert.equal(imgBlk?.offsetXCm, 1.2);
  assert.equal(imgBlk?.offsetYCm, 0.5);

  const sigBlk = parsedModel.blocks.find(b => b.type === 'letterSignature');
  assert.equal(sigBlk?.adminWrapMode, 'behind');
  assert.equal(sigBlk?.adminOffsetXCm, -1.25);
  assert.equal(sigBlk?.qrWrapMode, 'front');
  assert.equal(sigBlk?.qrOffsetXCm, 1.5);

  const bytes = await renderDocx(parsedModel, 'uint8array');
  const zip = await readZipPackage(bytes);
  const docXml = await zip.file('word/document.xml').async('string');

  assert.ok(docXml.includes('<wp:anchor '), 'Gambar wrap mengambang harus menghasilkan OOXML <wp:anchor>');
  assert.ok(docXml.includes('behindDoc="1"'), 'TTD Admin di belakang teks harus memiliki behindDoc="1"');
  assert.ok(docXml.includes('<wp:wrapTopAndBottom/>'), 'Gambar Antara Teks harus memakai <wp:wrapTopAndBottom/>');
  assert.ok(docXml.includes('<wp:wrapNone/>'), 'TTD/QR Depan atau Belakang teks harus memakai <wp:wrapNone/>');
  assert.ok(docXml.includes(`<wp:posOffset>${Math.round(1.5 * 360000)}</wp:posOffset>`), 'Offset geser X QR harus tersimpan akurat dalam EMU');
});

test('adaptMailMergeSessionToUnit adapts SMK document, Kop, Kepsek, Admin & body text to SMP in 1 click', () => {
  const session = {
    template: {
      ...cloneMailMergeTemplate(MAIL_MERGE_PRESETS.tagihan_keuangan),
      masterMode: 'canvas_html',
      unitMode: 'smk',
      sourceUnitId: 'smk',
      sourceKopImage: TINY_PNG_RED,
      letterTitle: 'SURAT TAGIHAN SMK IT AL-HAWARI',
      openingText: 'Sehubungan dengan keuangan di SMK IT Al-Hawari, disampaikan oleh Dian Nurhamdani, S.Pd. & Tanti Nurkomalasari, S.Pd (421.3/019/PBR.SMKITA/XI/2026).',
      masterPages: [{
        id: 'p1',
        html: '<p>Nomor: 421.3/019/PBR.SMKITA/XI/2026</p><p>Kepada orang tua siswa SMK IT Al-Hawari.</p><p>Kepala Sekolah: Dian Nurhamdani, S.Pd. / Bagian Adm: Tanti Nurkomalasari, S.Pd</p>'
      }],
      signatureConfig: {
        showLeftAdminSig: true,
        leftName: 'Tanti Nurkomalasari, S.Pd',
        showRightKepsekSig: true,
        rightQrMode: 'qr'
      }
    },
    verificationCache: { row0: { verificationId: 'OLD' } }
  };

  const smpProfile = {
    ...DEFAULT_SCHOOL_PROFILE,
    unitId: 'smk',
    kopImage: TINY_PNG_RED,
    smkProfile: { ...(DEFAULT_SCHOOL_PROFILE.smkProfile || {}), kopImage: TINY_PNG_RED },
    smpProfile: { ...(DEFAULT_SCHOOL_PROFILE.smpProfile || {}), kopImage: TINY_PNG_BLUE }
  };

  const switched = adaptMailMergeSessionToUnit(session, 'smp', {
    schoolProfile: smpProfile,
    renderSignatureTableHtmlFn: renderSignatureTableHtml
  });

  assert.equal(switched.template.unitMode, 'smp');
  assert.equal(switched.template.sourceUnitId, 'smp');
  assert.equal(switched.template.sourceKopImage, TINY_PNG_BLUE);
  assert.ok(switched.template.letterTitle.includes('SMP IT AL-HAWARI'));
  assert.ok(switched.template.openingText.includes('SMP IT Al-Hawari'));
  assert.ok(switched.template.openingText.includes('Yangyang Budiman, S.Pd.'));
  assert.ok(switched.template.openingText.includes('Yoga Yudistira'));
  assert.ok(switched.template.openingText.includes('421.2/019/PBR.SMPITA/XI/2026'));
  assert.ok(switched.template.masterPages[0].html.includes('SMPITA'));
  assert.ok(switched.template.masterPages[0].html.includes('Yangyang Budiman'));
  assert.ok(switched.template.signatureConfig.leftName.includes('Yoga Yudistira'));
  assert.deepEqual(switched.verificationCache, {}, 'Cache QR lama harus direset agar sesuai unit baru');
});

test('Combined Mail Merge compact/hydrate sharedMedia & single Surat Keluar entry preserves all students', () => {
  const bigKop = `data:image/png;base64,${'A'.repeat(400)}`;
  const rawPages = [
    { id: 'mm-1', html: `<p>Siswa 1</p><img src="${bigKop}" />`, showKop: true, kopImage: bigKop, targetUnitId: 'smk' },
    { id: 'mm-2', html: `<p>Siswa 2</p><img src="${bigKop}" />`, showKop: true, kopImage: bigKop, targetUnitId: 'smk' }
  ];

  const { pages, sharedMedia } = compactCombinedMailMergeMedia(rawPages);
  assert.equal(Object.keys(sharedMedia).length, 1, 'Gambar berulang identik harus dideduplikasi menjadi 1 entri sharedMedia');
  assert.ok(pages[0].html.includes('__MM_MEDIA_0__'));
  assert.equal(pages[0].kopImage, '__MM_MEDIA_0__');
  assert.equal(pages[1].kopImage, '__MM_MEDIA_0__');

  const hydrated = hydrateCombinedMailMergeMedia(pages, sharedMedia);
  assert.equal(hydrated[0].kopImage, bigKop);
  assert.ok(hydrated[1].html.includes(bigKop));

  const saved = store.addOutgoingLetter({
    sequenceNumber: 1,
    typeCode: 'PBR',
    nomorSurat: '421.3/001/PBR.SMKITA/XI/2026 s.d. #002 (2 Surat)',
    title: 'SURAT PEMBERITAHUAN (Gabungan 2 Surat)',
    recipientName: 'Gabungan 2 Penerima (Siswa 1, Siswa 2)',
    perihal: 'Tagihan Keuangan',
    isCombinedMailMerge: true,
    showKopEachPage: true,
    mergeCount: 2,
    sourceMode: 'mail_merge_combined',
    smartPagesSnapshot: { pages, sharedMedia, letterOptions: { paperSize: 'f4', showKop: true } },
    skipAutoAdvanceNumber: true
  });

  assert.equal(saved.isCombinedMailMerge, true);
  assert.equal(saved.mergeCount, 2);
  assert.equal(saved.showKopEachPage, true);
  assert.equal(store.getOutgoingLetters().filter(x => x.id === saved.id).length, 1, 'Seluruh data mail merge tersimpan sebagai 1 entri gabungan di Surat Keluar');
  store.removeOutgoingLetter(saved.id);
});

test('Custom Admin Name (Tanti in SMP) & dragged/aligned TTD layout persist across sync, resize sliders & Pratinjau Merge', () => {
  const tpl = cloneMailMergeTemplate(MAIL_MERGE_PRESETS.tagihan_keuangan);
  tpl.masterMode = 'canvas_html';
  tpl.unitMode = 'smp';
  tpl.sourceUnitId = 'smk';
  tpl.signatureConfig = {
    showLeftAdminSig: true,
    useAdminSigImage: true,
    leftLead: 'Hormat kami',
    leftTitle: 'Bagian Administrasi',
    leftName: 'Tanti Nurkomalasari, S.Pd',
    leftNameCustom: true,
    showRightKepsekSig: true,
    rightQrMode: 'qr',
    adminSigWidthCm: 3.4,
    qrSizeCm: 2.6,
    sigGapPct: 20,
    leftColPct: 38,
    adminWrapMode: 'front',
    adminOffsetXCm: 0.45,
    adminOffsetYCm: -0.35
  };
  tpl.masterPages = [{
    id: 'p1',
    html: `
      <p>Kepada {{Nama_Siswa}} di SMK IT Al-Hawari</p>
      <table class="smart-sig-table" data-smart-role="signature" data-sig-layout="dual"
        data-left-col-pct="38" data-gap-pct="20" data-admin-cm="3.4" data-qr-cm="2.6"
        data-admin-wrap="front" data-admin-ox="0.45" data-admin-oy="-0.35">
        <tbody>
          <tr>
            <td class="smart-sig-left" data-sig-left="1" style="width: 38%; padding-top: 12px; text-align: center;">
              <br><strong>Hormat kami</strong><br><span>Bagian Administrasi</span><br>
              <div class="smart-sig-admin-wrap wrap-front" data-sig-role="admin" data-wrap-mode="front" data-ox-cm="0.45" data-oy-cm="-0.35" style="position: relative; left: 0.45cm; top: -0.35cm; z-index: 25;">
                <img src="${TINY_PNG_RED}" class="smart-sig-admin-img" data-sig-role="admin" data-admin-cm="3.4" style="width: 3.4cm;" />
              </div>
              <div><strong><u>Tanti Nurkomalasari, S.Pd</u></strong></div>
            </td>
            <td class="smart-sig-gap" data-sig-gap="1" style="width: 20%;"></td>
            <td class="smart-sig-cell" style="width: 42%;">
              Garut, 29 November 2026<br>Kepala Sekolah<br>
              <div class="smart-sig-manual-space"><br><br><br></div>
              <div><strong><u>Dian Nurhamdani, S.Pd.</u></strong><br>NIP. -</div>
            </td>
          </tr>
        </tbody>
      </table>
    `
  }];

  const smpProfile = {
    ...DEFAULT_SCHOOL_PROFILE,
    unitId: 'smk',
    adminFinanceSignatureImage: TINY_PNG_RED,
    smpProfile: {
      ...(DEFAULT_SCHOOL_PROFILE.smpProfile || {}),
      adminFinanceSignatureImage: TINY_PNG_RED,
      kopImage: TINY_PNG_BLUE
    }
  };

  // 1. Setelah ubah slider ukuran / sinkronisasi ulang dengan preserveLayout: true -> spasi, padding, koordinat drag, & Tanti tetap utuh
  tpl.signatureConfig.adminSigWidthCm = 4.0;
  tpl.masterPages = syncSignatureInCanvasPages(tpl.masterPages, tpl, smpProfile, {
    renderSignatureTableHtmlFn: renderSignatureTableHtml,
    formattedDate: '29 November 2026',
    preserveLayout: true,
    updateRightSigner: false
  });
  const syncedHtml = tpl.masterPages[0].html;
  assert.ok(syncedHtml.includes('padding-top: 12px'), 'Gaya spasi sejajar user tidak boleh terhapus saat ubah ukuran');
  assert.ok(syncedHtml.includes('<br><strong>Hormat kami</strong>'), 'Spasi baris manual user tidak boleh terhapus');
  assert.ok(syncedHtml.includes('left: 0.45cm; top: -0.35cm'), 'Koordinat drag TTD Admin harus bertahan');
  assert.ok(syncedHtml.includes('width: 4cm'), 'Ukuran TTD Admin baru (4 cm) harus diterapkan');
  assert.ok(syncedHtml.includes('Tanti Nurkomalasari, S.Pd'), 'Nama Admin kustom tetap Tanti');

  // 2. Render Pratinjau Merge (unit SMP, sumber SMK) -> body beradaptasi ke SMP, Kepsek jadi Yangyang, namun Nama Admin TETAP Tanti & posisi TETAP utuh
  const units = buildRecipientUnits([{ Nama_Siswa: 'Lutfira Zulaika', Kelas: 'VIII B', _included: true }], tpl);
  const verif0 = buildRecipientVerificationEntry(tpl, units[0], 0, { schoolProfile: smpProfile, startSequence: 19 });
  const preview = renderHtmlTemplateForRecipient(tpl, units[0], 0, {
    schoolProfile: smpProfile,
    startSequence: 19,
    renderTableBlockHtmlFn: renderTableBlockToHtml,
    renderSignatureTableHtmlFn: renderSignatureTableHtml,
    verificationEntry: verif0
  });
  const mergedHtml = preview.pages[0].html;
  assert.ok(mergedHtml.includes('SMP IT Al-Hawari'), 'Isi badan surat harus menyesuaikan SMP');
  assert.ok(mergedHtml.includes('Yangyang Budiman, S.Pd.'), 'Kepsek harus menyesuaikan ke Yangyang Budiman, S.Pd.');
  assert.ok(mergedHtml.includes('Tanti Nurkomalasari, S.Pd'), 'Nama Admin Tanti TIDAK boleh berubah kembali ke Yoga Yudistira di Pratinjau Merge');
  assert.equal(mergedHtml.includes('Yoga Yudistira'), false, 'Yoga Yudistira tidak boleh menggantikan nama kustom Tanti');
  assert.ok(mergedHtml.includes('padding-top: 12px'), 'Tata letak sejajar Admin tetap terjaga di Pratinjau Merge');
  assert.ok(mergedHtml.includes('left: 0.45cm; top: -0.35cm'), 'Koordinat drag TTD Admin tetap terjaga di Pratinjau Merge');
});

test('Combined Mail Merge cleanMailMergePerihal, lightweight verification summary, & cross-unit Admin store upsert', () => {
  const cleanedMulti = cleanMailMergePerihal('Pemberitahuan Rincian Keuangan Siswa a.n. {{NAMA}}', 'SURAT PEMBERITAHUAN', 132);
  assert.equal(cleanedMulti, 'Pemberitahuan Rincian Keuangan Siswa (132 Penerima)');
  assert.equal(/\{\{/.test(cleanedMulti), false);

  const cleanedSingle = cleanMailMergePerihal('Undangan {{NAMA}}', 'UNDANGAN', 1, 'Undangan Rapat Ahmad');
  assert.equal(cleanedSingle, 'Undangan Rapat Ahmad');

  const tpl = cloneMailMergeTemplate(MAIL_MERGE_PRESETS.tagihan_keuangan);
  const units = buildRecipientUnits([
    { Nama_Siswa: 'Muhamad Andika', Kelas: 'VII A', _included: true },
    { Nama_Siswa: 'Naila Sapa', Kelas: 'VIII B', _included: true }
  ], tpl);
  const entries = units.map((u, idx) => {
    const e = buildRecipientVerificationEntry(tpl, u, idx, { schoolProfile: DEFAULT_SCHOOL_PROFILE, startSequence: 19 });
    e.registered = true;
    return e;
  });

  const summaryList = buildMailMergeVerificationSummaryList(entries, 'smp');
  assert.equal(summaryList.length, 2);
  assert.equal(summaryList[0].index, 1);
  assert.ok(summaryList[0].verificationId);
  assert.equal(summaryList[0].qrDataUrl, undefined, 'Metadata arsip tidak boleh membawa PNG dataURL besar');
  assert.equal(summaryList[1].recipientName, 'Naila Sapa');

  const prevAuthUser = store.state.authUser;
  const prevUnit = store.state.activeUnitId;
  const prevOutgoing = [...store.getOutgoingLetters()];
  try {
    store.setState({ authUser: { id: 'usr_admin_1', role: 'admin', unitId: 'all' }, activeUnitId: 'smk' }, false);
    const added = store.addOutgoingLetter({
      sequenceNumber: 19,
      typeCode: 'PBR',
      nomorSurat: '421/019/PBR.SMPITA/XI/2026 s.d. #020 (2 Surat)',
      title: 'SURAT PEMBERITAHUAN (Gabungan 2 Surat)',
      perihal: cleanedMulti,
      isVerifiedSah: true,
      verificationStatus: 'sah',
      isCombinedMailMerge: true,
      mergeCount: 2,
      verificationMode: 'qr',
      mailMergeVerifications: summaryList,
      cloudSynced: true,
      unitId: 'smk'
    });
    assert.equal(added.verificationMode, 'qr');
    assert.equal(added.mailMergeVerifications.length, 2);

    const smpCloudItem = {
      id: 'out-smp-cloud-test-19',
      unitId: 'smp',
      sequenceNumber: 19,
      year: 2026,
      typeCode: 'PBR',
      nomorSurat: '421/019/PBR.SMPITA/XI/2026',
      title: 'SURAT PEMBERITAHUAN SMP',
      isCombinedMailMerge: true,
      isVerifiedSah: true,
      verificationStatus: 'sah',
      mailMergeVerifications: summaryList
    };
    store.upsertOutgoingLetterFromCloud(smpCloudItem);
    assert.ok(store.getOutgoingLetters().some(x => x.id === 'out-smp-cloud-test-19'), 'Admin lintas unit (all) harus menerima upsert Surat Keluar SMP di state SMK gabungan');

    // Simulasikan item lokal yg gagal sync server (pendingCloudSync: true) + item eksternal sudah di-hydrate
    store.addOutgoingLetter({
      id: 'out-pending-local-20',
      sequenceNumber: 20,
      typeCode: 'PBR',
      nomorSurat: '421/020/PBR.SMKITA/XI/2026',
      title: 'Arsip Belum Terunggah',
      cloudSynced: false,
      pendingCloudSync: true,
      cloudSyncError: 'Offline',
      unitId: 'smk'
    });
    store.upsertOutgoingLetterFromCloud({
      id: 'out-ext-cached-18',
      unitId: 'smk',
      sequenceNumber: 18,
      year: 2026,
      hasExternalSnapshot: true,
      smartPagesSnapshot: { pages: [{ id: 'p1', html: '<p>Cached Page</p>' }], sharedMedia: {} }
    });
    store.applyLiveWorkspaceDelta({
      ok: true,
      changed: true,
      unitId: 'smk',
      rev: 999999,
      workspace: {
        unitId: 'smk',
        outgoingLetters: [{
          id: 'out-ext-cached-18',
          unitId: 'smk',
          sequenceNumber: 18,
          year: 2026,
          hasExternalSnapshot: true,
          smartPagesSnapshot: null
        }]
      }
    });
    const afterDelta = store.getOutgoingLetters();
    assert.ok(afterDelta.some(x => x.id === 'out-pending-local-20' && x.pendingCloudSync === true), 'Pending cloud item lokal tidak boleh terhapus saat delta/bootstrap');
    const cached18 = afterDelta.find(x => x.id === 'out-ext-cached-18');
    assert.equal(cached18?.smartPagesSnapshot?.pages?.length, 1, 'Snapshot yg sudah di-hydrate di memori harus bertahan meski poll membawa ringkasan smartPagesSnapshot: null');
  } finally {
    store.setState({ authUser: prevAuthUser, activeUnitId: prevUnit, outgoingLetters: prevOutgoing }, false);
  }
});

test('Mail Merge mengikuti numberingPattern kustom yang diubah di Pengaturan (termasuk 421.3 SMP & SMP-SMK + QR + HTML Canvas)', async () => {
  const {
    MAIL_MERGE_PRESETS,
    cloneMailMergeTemplate,
    buildRecipientUnits,
    buildRecipientDocModel,
    renderHtmlTemplateForRecipient,
    buildRecipientVerificationEntry
  } = await import('../js/letters/mailMerge.js');
  const { resolveSchoolProfileForUnit } = await import('../js/letters/schoolProfile.js');
  const refDec = new Date('2026-12-09T12:00:00Z');

  // Skenario 1: User mengedit pola SMP dari default 421.2 -> 421.3 dan/atau format gabung SMP-SMK
  const editedProfile = {
    ...DEFAULT_SCHOOL_PROFILE,
    numberingPattern: '{kode}/{urut}/{jenis}.SMKITA/{bulan}/{tahun}',
    numberingPatternCustomized: true,
    smpProfile: {
      unitId: 'smp',
      schoolCode: 'SMPITA',
      numberingPattern: '421.3/{urut}/{jenis}.SMP-SMK/{bulanRomawi}/{tahun}',
      numberingPatternCustomized: true
    }
  };

  const smpTpl = cloneMailMergeTemplate(MAIL_MERGE_PRESETS.tagihan_keuangan);
  smpTpl.kodeJenisSurat = 'KEU';
  smpTpl.unitMode = 'smp';
  smpTpl.masterMode = 'canvas_html';
  smpTpl.masterPages = [
    {
      id: 'p-cust-1',
      html: '<h2 style="text-align:center;">SURAT TAGIHAN SMP IT AL-HAWARI</h2><p class="smart-doc-nomor" data-smart-role="nomor" style="text-align:center;">Nomor: {{Nomor_Surat}}</p><p>Kepada {{Nama_Siswa}} (SMK IT Al-Hawari)</p>'
    }
  ];

  const units = buildRecipientUnits(SAMPLE_TAGIHAN_ROWS, smpTpl);
  const commonOpts = {
    schoolProfile: editedProfile,
    fallbackUnitId: 'smk',
    startSequence: 7,
    dateObj: refDec
  };

  const smpDoc = buildRecipientDocModel(smpTpl, units[0], 0, commonOpts);
  assert.equal(smpDoc.letterData.formData.nomorSurat, '421.3/007/KEU.SMP-SMK/XII/2026');

  const smpHtmlRes = renderHtmlTemplateForRecipient(smpTpl, units[0], 0, commonOpts);
  assert.equal(smpHtmlRes.nomorSurat, '421.3/007/KEU.SMP-SMK/XII/2026');
  assert.ok(
    smpHtmlRes.pages[0].html.includes('421.3/007/KEU.SMP-SMK/XII/2026'),
    'HTML Canvas Mail Merge tidak boleh menimpa kembali awalan 421.3 milik SMP menjadi 421.2'
  );

  const smpVerif = buildRecipientVerificationEntry(smpTpl, units[0], 0, {
    ...commonOpts,
    renderedPages: smpHtmlRes.pages
  });
  assert.equal(smpVerif.payload.nomorSurat, '421.3/007/KEU.SMP-SMK/XII/2026');

  // Skenario 2: User mengedit pola SMP menjadi '421.3/{urut}/SMPITA/{bulanRomawi}/{tahun}' (mengubah 421.2 -> 421.3 saja)
  const smp4213Profile = {
    ...DEFAULT_SCHOOL_PROFILE,
    smpProfile: {
      unitId: 'smp',
      schoolCode: 'SMPITA',
      numberingPattern: '421.3/{urut}/SMPITA/{bulanRomawi}/{tahun}'
    }
  };
  const smp4213Html = renderHtmlTemplateForRecipient(smpTpl, units[0], 0, {
    schoolProfile: smp4213Profile,
    startSequence: 3,
    dateObj: refDec
  });
  assert.equal(smp4213Html.nomorSurat, '421.3/003/SMPITA/XII/2026');

  // Skenario 3: Unit SMK dengan pola bulan numerik {kode}/{urut}/{jenis}.SMKITA/{bulan}/{tahun}
  const smkTpl = cloneMailMergeTemplate(MAIL_MERGE_PRESETS.tagihan_keuangan);
  smkTpl.kodeJenisSurat = 'PIP';
  smkTpl.unitMode = 'smk';
  const smkDoc = buildRecipientDocModel(smkTpl, units[0], 0, {
    schoolProfile: editedProfile,
    startSequence: 5,
    dateObj: refDec
  });
  assert.equal(smkDoc.letterData.formData.nomorSurat, '421.3/005/PIP.SMKITA/12/2026');

  // Skenario 4: Pola default yang tidak disentuh tetap menghasilkan format standar lama agar kompatibel
  const untouchedSmp = resolveSchoolProfileForUnit('smp', DEFAULT_SCHOOL_PROFILE, []);
  const untouchedKeuDoc = buildRecipientDocModel(smpTpl, units[0], 0, {
    schoolProfile: DEFAULT_SCHOOL_PROFILE,
    startSequence: 1,
    dateObj: refDec
  });
  const untouchedPbrTpl = cloneMailMergeTemplate(MAIL_MERGE_PRESETS.tagihan_keuangan);
  untouchedPbrTpl.unitMode = 'smp';
  const untouchedPbrDoc = buildRecipientDocModel(untouchedPbrTpl, units[0], 0, {
    schoolProfile: DEFAULT_SCHOOL_PROFILE,
    startSequence: 1,
    dateObj: refDec
  });
  assert.equal(untouchedSmp.numberingPattern, '421.2/{urut}/SMPITA/{bulanRomawi}/{tahun}');
  assert.equal(untouchedKeuDoc.letterData.formData.nomorSurat, '900/001/KEU.SMPITA/XII/2026');
  assert.equal(untouchedPbrDoc.letterData.formData.nomorSurat, '421/001/PBR.SMPITA/XII/2026');
});

test('Ekspor PDF Gabungan & ZIP PDF Mail Merge memastikan seluruh Kop Surat ter-rasterisasi untuk Worker & punya fallback valid', async () => {
  const { prepareDocModelForVectorPdfWorker } = await import('../js/letters/imageMedia.js');
  const { preRasterizeEntriesForWorker } = await import('../js/workers/workerClient.js');
  const { generateQrPngDataUrl } = await import('../js/letters/verification.js');

  const pngKop = generateQrPngDataUrl('KOP-PNG-TEST');
  const preparedList = await preRasterizeEntriesForWorker([{
    docModel: {
      blocks: [{ type: 'letterKop', school: { schoolName: 'SMK IT AL-HAWARI', kopImage: pngKop }, image: pngKop }],
      letterData: { schoolProfile: { schoolName: 'SMK IT AL-HAWARI', kopImage: pngKop } }
    },
    options: { schoolProfile: { schoolName: 'SMK IT AL-HAWARI', kopImage: pngKop } }
  }]);
  assert.equal(preparedList.length, 1);
  assert.equal(preparedList[0].docModel.blocks[0].image, pngKop);
  assert.equal(typeof prepareDocModelForVectorPdfWorker, 'function');

  const fsMod = await import('node:fs');
  const mmViewSrc = fsMod.readFileSync(new URL('../js/ui/mailMergeView.js', import.meta.url), 'utf8');
  assert.ok(mmViewSrc.includes('resolvedKopImg'), 'runExportPdf dan runExportZipPdf harus memiliki fallback resolvedKopImg');

  const wcSrc = fsMod.readFileSync(new URL('../js/workers/workerClient.js', import.meta.url), 'utf8');
  assert.ok(wcSrc.includes('prepareDocModelForVectorPdfWorker'), 'workerClient wajib memakai prepareDocModelForVectorPdfWorker sebelum Worker PDF');
});
