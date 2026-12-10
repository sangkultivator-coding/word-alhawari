import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import {
  SCHOOL_UNITS,
  detectTargetUnitFromText,
  resolveSchoolProfileForUnit,
  adaptDocumentModelForUnit,
  adaptTextForSchoolUnit
} from '../js/letters/schoolProfile.js';
import { DEFAULT_KOP_DATA_URL, DEFAULT_SMP_KOP_DATA_URL } from '../js/letters/defaultKop.js';
import {
  formatSmartNomorSurat,
  buildOrderedNomorSurat,
  normalizeLegacySuratTugasNomor,
  LETTER_TYPE_CODES
} from '../js/letters/numbering.js';
import { buildChatCopilotUserPrompt, normalizeAiChatResponse } from '../js/ai/chatEngine.js';
import { callAiChatTurn } from '../js/ai/client.js';
import { buildSignerSelectionInfo, buildVerificationPayload } from '../js/letters/verification.js';
import { store, DEFAULT_LETTER_VAULT } from '../js/state.js';

test('Deteksi Otomatis Unit SMP vs SMK & 2 Pejabat Kepala Sekolah', () => {
  assert.equal(detectTargetUnitFromText('Buatkan surat keterangan siswa aktif untuk SMP'), 'smp');
  assert.equal(detectTargetUnitFromText('Buat surat tugas PKL untuk siswa XII DKV SMK'), 'smk');
  assert.equal(detectTargetUnitFromText('Surat undangan rapat ditandatangani oleh Yangyang Budiman, S.Pd.'), 'smp');
  assert.equal(detectTargetUnitFromText('Surat tugas kepala sekolah Dian Nurhamdani, S.Pd.'), 'smk');
  // Frasa target eksplisit mengalahkan penyebutan unit sumber sebelumnya
  assert.equal(detectTargetUnitFromText('Ubah template surat SMK ini untuk SMP pakai kop dan kepsek SMP'), 'smp');
  assert.equal(detectTargetUnitFromText('Sesuaikan surat SMP tersebut ke unit SMK'), 'smk');
  assert.equal(detectTargetUnitFromText('Buat surat undangan rapat guru besok', 'smk'), 'smk');
});

test('Penomoran & Adaptor Dokumen Gudang Surat ke SMP vs SMK + Kepsek Otomatis', () => {
  assert.equal(
    formatSmartNomorSurat({
      rawNomor: '421.3/085/KET.SMKITA/XI/2026',
      forcedTypeCode: 'KET',
      schoolCode: 'SMPITA'
    }),
    '421.2/085/KET.SMPITA/XI/2026'
  );

  // Surat Tugas (ST) tidak lagi memakai angka 800; pakai 421.2 (SMP) & 421.3 (SMK), jenis lain tetap
  const refNov = new Date('2026-11-23T12:00:00Z');
  assert.equal(
    buildOrderedNomorSurat({ typeCode: 'ST', sequenceNumber: 16, schoolCode: 'SMPITA', date: refNov }),
    '421.2/016/ST.SMPITA/XI/2026'
  );
  assert.equal(
    buildOrderedNomorSurat({ typeCode: 'ST', sequenceNumber: 16, schoolCode: 'SMKITA', date: refNov }),
    '421.3/016/ST.SMKITA/XI/2026'
  );
  assert.equal(
    formatSmartNomorSurat({ rawNomor: '800/016/ST.SMPITA/XI/2026', forcedTypeCode: 'ST', schoolCode: 'SMPITA' }),
    '421.2/016/ST.SMPITA/XI/2026'
  );
  assert.equal(
    formatSmartNomorSurat({ rawNomor: '800/016/ST.SMKITA/XI/2026', forcedTypeCode: 'ST', schoolCode: 'SMKITA' }),
    '421.3/016/ST.SMKITA/XI/2026'
  );
  assert.equal(normalizeLegacySuratTugasNomor('Nomor: 800/016/ST.SMPITA/XI/2026', 'smp'), 'Nomor: 421.2/016/ST.SMPITA/XI/2026');
  assert.equal(adaptTextForSchoolUnit('800/016/ST.SMKITA/XI/2026', 'smp'), '421.2/016/ST.SMPITA/XI/2026');
  assert.equal(LETTER_TYPE_CODES.ST.prefix, '421.3');
  assert.equal(LETTER_TYPE_CODES.UND.prefix, '005');
  assert.equal(LETTER_TYPE_CODES.KEP.prefix, '421');

  // Uji adaptasi template SKB (vault-ref-001) & Surat Tugas SPPD 3 halaman (vault-ref-004)
  const skbVault = DEFAULT_LETTER_VAULT.find(v => v.id === 'vault-ref-001');
  const sppdVault = DEFAULT_LETTER_VAULT.find(v => v.id === 'vault-ref-004');
  assert.ok(skbVault?.document);
  assert.ok(sppdVault?.document);

  const smpSkb = adaptDocumentModelForUnit(skbVault.document, 'smp');
  assert.equal(smpSkb.targetUnitId, 'smp');
  const smpKop = smpSkb.blocks.find(b => b.type === 'letterKop');
  const smpTitle = smpSkb.blocks.find(b => b.type === 'letterTitle');
  const smpSig = smpSkb.blocks.find(b => b.type === 'letterSignature');
  assert.equal(smpKop.school.npsn, '20279898');
  assert.equal(smpKop.image, DEFAULT_SMP_KOP_DATA_URL);
  assert.ok(smpTitle.nomor.includes('421.2') && smpTitle.nomor.includes('SMPITA'));
  assert.equal(smpSig.name, 'Yangyang Budiman, S.Pd.');

  const smkSkb = adaptDocumentModelForUnit(smpSkb, 'smk');
  assert.equal(smkSkb.targetUnitId, 'smk');
  const smkKop = smkSkb.blocks.find(b => b.type === 'letterKop');
  const smkTitle = smkSkb.blocks.find(b => b.type === 'letterTitle');
  const smkSig = smkSkb.blocks.find(b => b.type === 'letterSignature');
  assert.equal(smkKop.school.npsn, '69758993');
  assert.equal(smkKop.image, DEFAULT_KOP_DATA_URL);
  assert.ok(smkTitle.nomor.includes('421.3') && smkTitle.nomor.includes('SMKITA'));
  assert.equal(smkSig.name, 'Dian Nurhamdani, S.Pd.');

  // Verifikasi QR Payload memakai pejabat yang terpilih otomatis untuk SMP
  const smpSigner = buildSignerSelectionInfo(smpSkb.letterData.schoolProfile, 'kepala_sekolah');
  assert.equal(smpSigner.signerName, 'Yangyang Budiman, S.Pd.');
  const payload = buildVerificationPayload({
    entry: {
      nomorSurat: smpTitle.nomor.replace(/^Nomor:\s*/i, ''),
      title: 'SURAT KETERANGAN SISWA AKTIF',
      recipientName: 'Ahmad Fauzi',
      typeCode: 'KET',
      year: '2026',
      documentSnapshot: smpSkb
    },
    school: smpSkb.letterData.schoolProfile,
    signerRole: 'kepala_sekolah'
  });
  assert.equal(payload.schoolName, 'SMP IT AL-HAWARI - CIBIUK');
  assert.equal(payload.signerName, 'Yangyang Budiman, S.Pd.');

  // Uji adaptasi SPPD 3 halaman ke SMP mengganti teks SMK & Kepsek di dalam sel tabel
  const smpSppd = adaptDocumentModelForUnit(sppdVault.document, 'smp');
  assert.equal(smpSppd.targetUnitId, 'smp');
  assert.equal(smpSppd.letterData.schoolProfile.principalName, 'Yangyang Budiman, S.Pd.');
  const serializedSppd = JSON.stringify(smpSppd.blocks);
  assert.ok(serializedSppd.includes('Yangyang Budiman, S.Pd.'));
  assert.ok(serializedSppd.includes('SMPITA'));
  assert.equal(/Dian Nurh/i.test(serializedSppd), false);
});

test('StateStore.loadLetterToCanvas Memilih Unit SMP/SMK & Menjaga Konteks Dokumen Aktif', () => {
  // Workspace default SMK, tapi user membuka file Gudang untuk SMP
  store.setState({
    activeUnitId: 'smk',
    schoolProfile: resolveSchoolProfileForUnit('smk')
  }, false);

  const loadedSmp = store.loadLetterToCanvas('vault-ref-001', { targetUnitId: 'smp' });
  assert.equal(loadedSmp, true);
  const docAfterSmp = store.getState().document;
  assert.equal(docAfterSmp.targetUnitId, 'smp');
  const sigSmp = docAfterSmp.blocks.find(b => b.type === 'letterSignature');
  assert.equal(sigSmp.name, 'Yangyang Budiman, S.Pd.');
  const effectiveSmp = store.getEffectiveSchoolForDocument(docAfterSmp);
  assert.equal(effectiveSmp.unitId, 'smp');
  assert.equal(effectiveSmp.principalName, 'Yangyang Budiman, S.Pd.');

  // Sekarang buka file SPPD dari Gudang untuk SMK -> kembali otomatis Dian Nurhamdani, S.Pd.
  const loadedSppdSmk = store.loadLetterToCanvas('vault-ref-004', { targetUnitId: 'smk' });
  assert.equal(loadedSppdSmk, true);
  const smartState = store.getState().smartDocument;
  assert.equal(smartState.targetUnitId, 'smk');
  assert.equal(smartState.schoolProfile.principalName, 'Dian Nurhamdani, S.Pd.');
});

test('Prompt Builder & AI Turn Detection Mengunci Kepsek SMP vs SMK Sesuai Perintah AI', async () => {
  const smpPrompt = buildChatCopilotUserPrompt({
    userMessage: 'Buatkan surat undangan rapat guru SMP',
    schoolName: SCHOOL_UNITS.smp.schoolName,
    principalName: SCHOOL_UNITS.smp.principalName,
    schoolCode: 'SMPITA',
    unitId: 'smp'
  });
  assert.ok(smpPrompt.includes('Yangyang Budiman, S.Pd.'));
  assert.ok(smpPrompt.includes('SMPITA'));
  assert.ok(smpPrompt.includes('UNIT TARGET TERDETEKSI: SMP'));

  // Simulasi LLM yang keliru mengisi Kepsek SMK pada perintah SMP -> normalisasi mengoreksi deterministik
  const correctedSmp = normalizeAiChatResponse({
    intent: 'create_letter',
    reply: 'Surat undangan untuk SMP sudah dibuat.',
    letterDraft: {
      title: 'Undangan Rapat SMP',
      letterTitle: 'SURAT UNDANGAN RAPAT',
      kodeJenisSurat: 'UND',
      nomorSurat: '005/010/UND.SMKITA/XI/2026',
      blocks: [{ type: 'paragraph', text: 'Dengan hormat...' }],
      signer: { title: 'Kepala Sekolah', name: 'Dian Nurhamdani, S.Pd.' }
    }
  }, {
    userMessage: 'Buatkan surat undangan rapat untuk SMP',
    targetUnitId: 'smp',
    targetSchoolProfile: resolveSchoolProfileForUnit('smp')
  });
  assert.equal(correctedSmp.letterDraft.targetUnit, 'smp');
  assert.equal(correctedSmp.letterDraft.signer.name, 'Yangyang Budiman, S.Pd.');
  assert.equal(correctedSmp.letterDraft.nomorSurat, '005/010/UND.SMPITA/XI/2026');

  // Uji integrasi callAiChatTurn (mock fetch & API vault lokal) dari workspace SMK meminta surat SMP
  store.setState({
    activeUnitId: 'smk',
    schoolProfile: resolveSchoolProfileForUnit('smk')
  }, false);

  const prevFetch = globalThis.fetch;
  let capturedApiBodyText = '';
  globalThis.fetch = async (_url, init = {}) => {
    capturedApiBodyText = String(init.body || '');
    return new Response(JSON.stringify({
      candidates: [{
        content: {
          parts: [{
            text: JSON.stringify({
              intent: 'create_letter',
              reply: 'Berikut surat keterangan SMP yang telah dibuat.',
              checklist: ['Menggunakan Kop SMP IT Al-Hawari', 'TTD Kepala Sekolah Yangyang Budiman, S.Pd.'],
              letterDraft: {
                targetUnit: 'smp',
                title: 'Surat Keterangan SMP',
                letterTitle: 'SURAT KETERANGAN SISWA AKTIF',
                kodeJenisSurat: 'KET',
                nomorSurat: '421.2/001/KET.SMPITA/XI/2026',
                blocks: [{ type: 'paragraph', text: 'Kepala SMP IT Al-Hawari menerangkan bahwa siswa tersebut aktif.' }],
                signer: { title: 'Kepala Sekolah', name: 'Dian Nurhamdani, S.Pd.' }
              }
            })
          }]
        }
      }]
    }), { status: 200, headers: { 'Content-Type': 'application/json' } });
  };

  try {
    const aiRes = await callAiChatTurn({
      userMessage: 'Tolong buatkan surat keterangan aktif untuk siswa kelas 8 SMP',
      preferredApiId: 'gemini-auto',
      executionMode: 'direct_apply'
    });
    assert.equal(aiRes.targetUnitId, 'smp');
    assert.equal(aiRes.schoolProfile.principalName, 'Yangyang Budiman, S.Pd.');
    assert.ok(capturedApiBodyText.includes('Yangyang Budiman, S.Pd.'));
    assert.ok(capturedApiBodyText.includes('SMPITA'));
    assert.equal(aiRes.letterDraft.signer.name, 'Yangyang Budiman, S.Pd.');
    assert.equal(adaptTextForSchoolUnit('Kepala SMK IT AL-HAWARI', 'smp'), 'Kepala SMP IT AL-HAWARI - CIBIUK');
  } finally {
    globalThis.fetch = prevFetch;
  }
});

test('Gudang Surat & Salin Surat Keluar Mendukung Pilihan Editor (Halaman Kerja vs Word Pro) Tanpa Merusak Format', () => {
  const prevState = JSON.parse(JSON.stringify(store.state));
  try {
    const smkSchool = resolveSchoolProfileForUnit('smk');
    const richDocModel = {
      templateId: 'surat-tugas-sppd',
      targetUnitId: 'smk',
      pageSize: 'F4',
      customMargins: { top: 1134, bottom: 1134, left: 1418, right: 1134 },
      meta: { title: 'Surat Tugas Uji Format' },
      metadata: {
        title: 'Surat Tugas Uji Format',
        fontFamily: 'Bookman Old Style',
        fontSizePt: 11,
        lineSpacing: 1.15
      },
      blocks: [
        { type: 'letterKop', schoolName: smkSchool.schoolName },
        { type: 'letterTitle', title: 'SURAT TUGAS', nomor: 'Nomor: 421.3/001/ST.SMKITA/XI/2026' },
        { type: 'paragraph', text: 'Kepala SMKS IT Al-Hawari menugaskan guru pendamping.' },
        { type: 'letterSignature', city: 'Garut', title: 'Kepala SMKS IT Al-Hawari', name: smkSchool.principalName },
        { type: 'pageBreak' },
        { type: 'paragraph', text: 'Lampiran SPPD Halaman 2' }
      ]
    };

    const vaultId = 'test_vault_dual_editor_1';
    store.setState({
      activeUnitId: 'smk',
      schoolProfile: smkSchool,
      letterVault: [
        ...DEFAULT_LETTER_VAULT.slice(0, 1),
        {
          id: vaultId,
          title: 'Template SPPD SMK Uji',
          category: 'Surat Tugas',
          perihal: 'Pendampingan Siswa',
          preferSmartCanvas: true,
          document: JSON.parse(JSON.stringify(richDocModel)),
          smartPagesSnapshot: {
            pages: [
              { id: 'sp-1', html: '<h2 style="text-align:center;">SURAT TUGAS</h2><p style="text-align:center;">Nomor: 421.3/001/ST.SMKITA/XI/2026</p><p>Kepala SMKS IT Al-Hawari menugaskan.</p>' },
              { id: 'sp-2', html: '<p>Lampiran SPPD Halaman 2</p>' }
            ],
            letterOptions: {
              paperSize: 'f4',
              margins: { top: 2.0, bottom: 2.0, left: 2.5, right: 2.0 },
              fontFamily: 'Bookman Old Style',
              fontSize: 11,
              lineSpacing: 1.15
            }
          }
        }
      ]
    }, false);

    // 1. Buka dokumen Gudang ke Halaman Kerja sambil switch konteks surat ke SMP (tanpa mutasi workspace aktif)
    const okCanvas = store.loadLetterToCanvas(vaultId, { targetUnitId: 'smp', targetEditor: 'canvas' });
    assert.equal(okCanvas, true);
    assert.equal(store.state.activeUnitId, 'smk');
    assert.equal(store.state.document.targetUnitId, 'smp');
    assert.equal(store.state.activeVaultId, vaultId);
    assert.equal(store.state.letterOptions.paperSize, 'f4');
    assert.equal(store.state.letterOptions.margins.left, 2.5);
    assert.equal(store.state.letterOptions.margins.top, 2.0);
    assert.equal(store.state.document.blocks.find(b => b.type === 'letterSignature')?.name, 'Yangyang Budiman, S.Pd.');
    assert.ok(store.state.document.blocks.find(b => b.type === 'letterTitle')?.nomor.includes('SMPITA'));
    // Entri Gudang asli tetap utuh (tidak termutasi)
    const untouchedVault = store.state.letterVault.find(v => v.id === vaultId);
    assert.equal(untouchedVault.document.blocks.find(b => b.type === 'letterSignature')?.name, 'Dian Nurhamdani, S.Pd.');

    // 2. Buka dokumen Gudang yang sama ke Word Pro pada SMK
    const okSmart = store.loadLetterToCanvas(vaultId, { targetUnitId: 'smk', targetEditor: 'smart' });
    assert.equal(okSmart, true);
    assert.equal(store.state.smartDocument.targetUnitId, 'smk');
    assert.equal(store.state.activeSmartVaultId, vaultId);
    assert.equal(store.state.smartDocument.pages.length, 2);
    assert.equal(store.state.letterOptions.paperSize, 'f4');

    // 3. Salin Surat Keluar ke Halaman Kerja vs Word Pro tanpa mengubah arsip terkunci
    const outId = 'test_out_dual_editor_1';
    const lockedOutgoing = {
      id: outId,
      sequenceNumber: 1,
      year: String(new Date().getFullYear()),
      typeCode: 'ST',
      title: 'Surat Tugas PKL SMK',
      perihal: 'PKL Industri',
      nomorSurat: '421.3/001/ST.SMKITA/XI/2026',
      sourceMode: 'smart',
      targetUnitId: 'smk',
      documentSnapshot: JSON.parse(JSON.stringify(richDocModel)),
      smartPagesSnapshot: {
        pages: [
          { id: 'op-1', html: '<h2 style="text-align:center;">SURAT TUGAS</h2><p>Nomor: 421.3/001/ST.SMKITA/XI/2026</p><div data-floating-qr="true">QR</div>' },
          { id: 'op-2', html: '<p>SPPD Hal 2</p>' }
        ],
        letterOptions: { paperSize: 'f4', margins: { top: 2.0, bottom: 2.0, left: 2.5, right: 2.0 } }
      }
    };
    store.setState({ outgoingLetters: [lockedOutgoing] }, false);

    const clonedCanvas = store.cloneOutgoingToNewDraft(outId, { targetEditor: 'canvas' });
    assert.equal(clonedCanvas, true);
    assert.equal(store.state.activeVaultId, null);
    assert.equal(store.state.letterOptions.paperSize, 'f4');
    assert.equal(store.state.letterOptions.margins.left, 2.5);
    assert.match(store.state.document.blocks.find(b => b.type === 'letterTitle')?.nomor || '', /\/002\/ST\.SMKITA\//);

    const clonedSmart = store.cloneOutgoingToNewDraft(outId, { targetEditor: 'smart' });
    assert.equal(clonedSmart, true);
    assert.equal(store.state.activeSmartVaultId, null);
    assert.equal(store.state.smartDocument.pages.length, 2);
    assert.ok(!store.state.smartDocument.pages[0].html.includes('data-qr-floating'), 'QR mengambang arsip lama tidak terbawa ke draf salinan baru');
    assert.match(store.state.smartDocument.meta.nomorSurat, /\/002\/ST\.SMKITA\//);
    assert.equal(store.state.outgoingLetters[0].nomorSurat, '421.3/001/ST.SMKITA/XI/2026');

    // 4. Pastikan Vault & Surat Keluar langsung mengarah ke editor tunggal Word Pro (tanpa modal pemilih 2 kanvas lagi)
    const vaultSrc = fs.readFileSync(path.resolve('js/ui/vaultView.js'), 'utf8');
    const outSrc = fs.readFileSync(path.resolve('js/ui/outgoingLettersView.js'), 'utf8');
    assert.ok(vaultSrc.includes('data-pick-editor="smart"') && !vaultSrc.includes('data-pick-editor="canvas"'));
    assert.ok(outSrc.includes("targetEditor: 'smart'") && !outSrc.includes('data-clone-editor="canvas"'));
  } finally {
    store.setState(prevState, false);
  }
});

test('Gudang Surat membuka surat pindah / non-SPPD tidak terbawa SPPD lama & mendukung updateSchoolProfile SMP terpadu', () => {
  const prevState = {
    schoolProfile: store.state.schoolProfile,
    document: store.state.document,
    smartDocument: store.state.smartDocument,
    activeVaultId: store.state.activeVaultId,
    activeSmartVaultId: store.state.activeSmartVaultId,
    activeUploadedDocx: store.state.activeUploadedDocx,
    docxViewMode: store.state.docxViewMode,
    letterVault: store.state.letterVault,
    kopGallery: store.state.kopGallery
  };
  try {
    // 1. Buka SPPD terlebih dahulu agar state SPPD aktif di memory
    const sppdVault = DEFAULT_LETTER_VAULT.find(v => v.id === 'vault-ref-004');
    assert.ok(sppdVault, 'vault-ref-004 SPPD harus tersedia');
    const suratPindahNoDoc = {
      id: 'vault-test-pindah-nodoc',
      title: 'SURAT KETERANGAN PINDAH SEKOLAH',
      nomorSurat: '421.2/011/KET.SMPITA/XI/2026',
      tanggalSurat: '28 November 2026',
      category: 'Surat Keterangan',
      unitId: 'smp',
      targetPerson: 'Siti Aisyah (Kelas VIII A)',
      perihal: 'Permohonan Pindah Sekolah / Mutasi Siswa SMP IT Al-Hawari',
      summary: 'Menerangkan pindah sekolah siswa Kelas VIII A ke sekolah tujuan di Kabupaten Bandung.',
      source: 'builder'
    };
    const suratPindahDocx = {
      id: 'vault-test-pindah-docx',
      title: 'SURAT PINDAH DOCX ASLI',
      nomorSurat: '421.3/012/KET.SMKITA/XI/2026',
      category: 'Surat Keterangan',
      unitId: 'smk',
      source: 'upload',
      uploadedDocx: {
        fileName: 'Surat_Pindah_Siswa.docx',
        rawBytes: { 0: 80, 1: 75, 2: 3, 3: 4 },
        paragraphs: [
          { role: 'title', currentText: 'SURAT KETERANGAN PINDAH SEKOLAH' },
          { role: 'body', currentText: 'Menerangkan siswa atas nama Ahmad pindah sekolah.' }
        ],
        parsedMeta: { title: 'SURAT KETERANGAN PINDAH SEKOLAH', nomor: '421.3/012/KET.SMKITA/XI/2026' }
      }
    };

    store.setState({
      letterVault: [suratPindahNoDoc, suratPindahDocx, ...DEFAULT_LETTER_VAULT],
      docxViewMode: 'native'
    }, false);

    assert.equal(store.loadLetterToCanvas('vault-ref-004', { targetEditor: 'smart' }), true);
    assert.equal(store.state.activeSmartVaultId, 'vault-ref-004');

    // 2. Buka Surat Pindah yang tidak punya .document -> TIDAK boleh me-reuse SPPD
    assert.equal(store.loadLetterToCanvas('vault-test-pindah-nodoc', { targetUnitId: 'smp', targetEditor: 'canvas' }), true);
    assert.equal(store.state.activeVaultId, 'vault-test-pindah-nodoc');
    assert.equal(store.state.activeSmartVaultId, null);
    assert.equal(store.state.smartDocument, null);
    assert.equal(store.state.docxViewMode, 'canvas');
    const titleBlockPindah = store.state.document.blocks.find(b => b.type === 'letterTitle');
    assert.equal(titleBlockPindah?.title, 'SURAT KETERANGAN PINDAH SEKOLAH');
    assert.equal(store.state.document.targetUnitId, 'smp');

    // 3. Buka Surat Undangan bawaan (vault-ref-003) -> membuka Surat Undangan, bukan SPPD
    assert.equal(store.loadLetterToCanvas('vault-ref-003', { targetEditor: 'canvas' }), true);
    assert.equal(store.state.activeVaultId, 'vault-ref-003');
    const titleUnd = store.state.document.blocks.find(b => b.type === 'letterTitle');
    assert.equal(titleUnd?.title, 'SURAT UNDANGAN');

    // 4. Buka Vault .docx impor dengan rawBytes plain-object -> rawBytes harus dipulihkan jadi Uint8Array
    assert.equal(store.loadLetterToCanvas('vault-test-pindah-docx', { targetEditor: 'canvas' }), true);
    assert.equal(store.state.activeVaultId, 'vault-test-pindah-docx');
    assert.equal(store.state.activeUploadedDocx?.rawBytes instanceof Uint8Array, true);
    assert.equal(store.state.activeUploadedDocx.rawBytes[0], 80);

    // 5. Uji ruang kerja terpadu: updateSchoolProfile SMP tidak menimpa SMK
    const smpSig = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAYAAABytg0kAAAAD0lEQVR42mNk+M9QzwAEAAgPAQG7X6sOAAAAAElFTkSuQmCC';
    store.updateSchoolProfile({ principalSignatureImage: smpSig, signatureUpdatedAt: '2026-11-28T06:00:00Z' }, 'smp');
    assert.equal(store.state.schoolProfile.unitId, 'smk');
    assert.equal(store.state.schoolProfile.smpPrincipalSignatureImage, smpSig);
    const resolvedSmp = store.getEffectiveSchoolForDocument({ targetUnitId: 'smp' });
    assert.equal(resolvedSmp.unitId, 'smp');
    assert.equal(resolvedSmp.principalName, 'Yangyang Budiman, S.Pd.');
    assert.equal(resolvedSmp.principalSignatureImage, smpSig);
    const resolvedSmk = store.getEffectiveSchoolForDocument({ targetUnitId: 'smk' });
    assert.equal(resolvedSmk.unitId, 'smk');
    assert.equal(resolvedSmk.principalName, 'Dian Nurhamdani, S.Pd.');
  } finally {
    store.setState(prevState, false);
  }
});

test('Semua template Kop SVG bawaan valid XML tanpa karakter & mentah & legacy SVG otomatis diperbaiki', async () => {
  const { getUnifiedKopGallery, sanitizeSvgKopDataUrl } = await import('../js/letters/defaultKop.js');
  const allKops = getUnifiedKopGallery('smk');
  assert.equal(allKops.length >= 7, true);
  for (const k of allKops) {
    assert.ok(String(k.dataUrl || '').startsWith('data:image/svg+xml;charset=utf-8,'));
    const xmlText = decodeURIComponent(k.dataUrl.slice('data:image/svg+xml;charset=utf-8,'.length));
    const bareAmp = /&(?!(amp|lt|gt|quot|apos|#\d+|#x[0-9a-f]+);)/i.test(xmlText);
    assert.equal(bareAmp, false, `Kop ${k.id} tidak boleh mengandung & mentah yang merusak XML`);
  }

  const brokenLegacy = `data:image/svg+xml;charset=utf-8,${encodeURIComponent('<svg xmlns="http://www.w3.org/2000/svg"><text>AKTA NOTARIS & KEMENKUMHAM RI</text></svg>')}`;
  const healed = sanitizeSvgKopDataUrl(brokenLegacy);
  const healedXml = decodeURIComponent(healed.slice('data:image/svg+xml;charset=utf-8,'.length));
  assert.ok(healedXml.includes('AKTA NOTARIS &amp; KEMENKUMHAM RI'));
});

test('Katalog Lengkap Kode Jenis Surat (PIP, Mutasi, PPDB, SKL, BOS, Keuangan, dll) & UI Dinamis', async () => {
  const {
    LETTER_TYPE_CODES,
    LETTER_CLASSIFICATION_CODES,
    detectLetterTypeCode,
    getUnitAwarePrefix,
    getNumberingPatternPresets,
    generateLetterNumber
  } = await import('../js/letters/numbering.js');

  const requiredCodes = [
    'UND', 'TU', 'KEP', 'KET', 'ST', 'PGL', 'PBR', 'PRM', 'DISP', 'BA', 'REK', 'PKL', 'KUR', 'KES',
    'PIP', 'BEAS', 'MUT', 'PPDB', 'SKL', 'SKKB', 'IZIN', 'SP', 'SPPD', 'GTK', 'BOS', 'KEU', 'KWT',
    'SAR', 'MOU', 'HUM', 'YYS', 'NOT', 'DH', 'SERT', 'LAP', 'PROP', 'SOP'
  ];
  for (const c of requiredCodes) {
    assert.ok(LETTER_TYPE_CODES[c], `Kode jenis surat ${c} harus tersedia di LETTER_TYPE_CODES`);
  }
  assert.ok(Object.keys(LETTER_TYPE_CODES).length >= 37);
  assert.equal(LETTER_CLASSIFICATION_CODES.surat_pip, '421.3');
  assert.equal(LETTER_CLASSIFICATION_CODES.surat_bos, '900');

  // Prefix unit-aware untuk PIP & kode kesiswaan (421.2 SMP vs 421.3 SMK) serta kode non-421 tetap baku
  assert.equal(getUnitAwarePrefix('PIP', 'SMPITA'), '421.2');
  assert.equal(getUnitAwarePrefix('PIP', 'SMKITA'), '421.3');
  assert.equal(getUnitAwarePrefix('SKL', 'SMPITA'), '421.2');
  assert.equal(getUnitAwarePrefix('MUT', 'SMPITA'), '421.2');
  assert.equal(getUnitAwarePrefix('BOS', 'SMPITA'), '900');
  assert.equal(getUnitAwarePrefix('SPPD', 'SMPITA'), '090');

  // Deteksi spesifik kode jenis surat (PIP tidak tertimpa KET, ST+SPPD tetap ST)
  assert.equal(detectLetterTypeCode('KETERANGAN SISWA AKTIF PIP 2025'), 'PIP');
  assert.equal(detectLetterTypeCode('Surat Keterangan Pencairan KIP Kuliah / PIP'), 'PIP');
  assert.equal(detectLetterTypeCode('Surat Keterangan Lulus Siswa Kelas XII'), 'SKL');
  assert.equal(detectLetterTypeCode('Surat Keterangan Kelakuan Baik SKKB'), 'SKKB');
  assert.equal(detectLetterTypeCode('Surat Mutasi Pindah Sekolah Siswa'), 'MUT');
  assert.equal(detectLetterTypeCode('Surat Edaran Pendaftaran PPDB / SPMB 2026'), 'PPDB');
  assert.equal(detectLetterTypeCode('Laporan Penggunaan Dana BOS Triwulan 2'), 'BOS');
  assert.equal(detectLetterTypeCode('Pemberitahuan Tagihan SPP & Keuangan Sekolah'), 'KEU');
  assert.equal(detectLetterTypeCode('Surat Tugas dan SPPD Workshop Guru'), 'ST');
  assert.equal(detectLetterTypeCode('SPPD Perjalanan Dinas Kepala Sekolah'), 'SPPD');

  const refDec = new Date('2026-12-09T12:00:00Z');
  assert.equal(
    formatSmartNomorSurat({ contextText: 'Keterangan Siswa Aktif PIP 2025', sequenceNumber: 5, schoolCode: 'SMPITA', date: refDec }),
    '421.2/005/PIP.SMPITA/XII/2026'
  );
  assert.equal(
    formatSmartNomorSurat({ contextText: 'Keterangan Siswa Aktif PIP 2025', sequenceNumber: 5, schoolCode: 'SMKITA', date: refDec }),
    '421.3/005/PIP.SMKITA/XII/2026'
  );

  // Generator pola penomoran & preset
  const presets = getNumberingPatternPresets('SMKITA');
  assert.ok(presets.length >= 4);
  assert.equal(
    generateLetterNumber({ pattern: presets[0].pattern, counter: 12, typeCode: 'PIP', schoolCode: 'SMKITA', date: refDec }),
    '421.3/012/PIP.SMKITA/XII/2026'
  );

  // Pastikan schoolProfileView merender katalog kode secara dinamis dari LETTER_TYPE_CODES (tidak hardcode 13 kode)
  const spvSrc = fs.readFileSync(path.resolve('js/ui/schoolProfileView.js'), 'utf8');
  assert.ok(spvSrc.includes('LETTER_TYPE_CODES'));
  assert.ok(spvSrc.includes('getNumberingPatternPresets'));
  assert.ok(spvSrc.includes('renderLetterCodeCatalogBodyHtml'));
});
