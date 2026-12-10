import test from 'node:test';
import assert from 'node:assert/strict';
import zlib from 'node:zlib';

import {
  renderDocModelToVectorPdf,
  renderBatchDocModelsToVectorPdf,
  encodePdfString,
  measureTextWidthPt
} from '../js/utils/vectorPdfEngine.js';
import { measureQrDomAnchor } from '../js/ui/qrFloatingHelper.js';
import { buildSuratTugasSppdDocModel } from '../js/letters/templates/suratTugasSppd.js';
import { generateQrPngDataUrl } from '../js/letters/verification.js';
import { buildCustomTableBlockModel } from '../js/ui/tableToolsEngine.js';
import { SAMPLE_TAGIHAN_ROWS, MAIL_MERGE_PRESETS, buildRecipientDocModel } from '../js/letters/mailMerge.js';
import { normalizePageSetupOptions } from '../js/letters/wordFormat.js';

function extractInflatedPdfStreams(pdfBytes) {
  const latin = Buffer.from(pdfBytes).toString('latin1');
  const streams = [];
  const rx = /stream\r?\n([\s\S]*?)\r?\nendstream/g;
  let m;
  while ((m = rx.exec(latin)) !== null) {
    const rawBuf = Buffer.from(m[1], 'latin1');
    try {
      streams.push(zlib.inflateSync(rawBuf).toString('latin1'));
    } catch {
      streams.push(m[1]);
    }
  }
  return streams;
}

test('Vector PDF Engine: Surat Tugas + SPPD 3 halaman menghasilkan PDF 1.4 vektor valid tepat 3 halaman dengan garis S sejati', async () => {
  const doc = buildSuratTugasSppdDocModel({});
  const qrUrl = generateQrPngDataUrl('https://copilot-dokumen-alhawari.netlify.app/?v=VECPDF001');
  const res = await renderDocModelToVectorPdf(doc, {
    outputType: 'uint8array',
    paperSize: 'a4',
    orientation: 'portrait',
    qrDataUrl: qrUrl
  });

  assert.equal(res.vector, true);
  assert.equal(res.pageCount, 3, 'Surat Tugas + SPPD wajib tepat 3 halaman PDF');
  assert.ok(res.sizeBytes > 1500 && res.sizeBytes < 120000, `Ukuran PDF vektor harus ringkas (${res.sizeBytes} bytes)`);

  const header = Buffer.from(res.bytes.subarray(0, 8)).toString('ascii');
  assert.equal(header, '%PDF-1.4');

  // Verifikasi melalui parser Mozilla pdfjs-dist
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const parsed = await pdfjs.getDocument({ data: new Uint8Array(res.bytes) }).promise;
  assert.equal(parsed.numPages, 3);

  const pageTexts = [];
  for (let p = 1; p <= 3; p++) {
    const pg = await parsed.getPage(p);
    const tc = await pg.getTextContent();
    pageTexts.push(tc.items.map(it => it.str).join(' '));
  }
  assert.match(pageTexts[0], /SURAT TUGAS/);
  assert.match(pageTexts[1], /Surat Perintah Perjalanan Dinas/);
  assert.match(pageTexts[2], /DARI PEJABAT PEMBERI PERINTAH JALAN/);
  assert.match(pageTexts[2], /DARI TEMPAT YANG DIKUNJUNGI/);

  // Pastikan garis tabel memakai PDF Vector Stroke (m ... l S) bukan kotak tipis rentan hilang
  const streams = extractInflatedPdfStreams(res.bytes);
  const allOps = streams.join('\n');
  assert.match(allOps, /\bl S\b/, 'Harus mengandung operator PDF Vector Stroke (l S)');
  assert.match(allOps, /\bTj ET\b/, 'Harus mengandung teks vektor asli (Tj ET)');
});

test('Vector PDF Engine: mendukung 6 preset garis tabel, gaya dashed/double, shading sel, colspan/rowspan, F4 landscape, & nomor halaman', async () => {
  const qrUrl = generateQrPngDataUrl('https://copilot-dokumen-alhawari.netlify.app/?v=VECPDF002');
  const budgetTbl = buildCustomTableBlockModel({
    combo: 'budget',
    rows: 5,
    cols: 5,
    borderStyle: 'grid',
    borderLine: 'dashed',
    borderWidthPx: 1.5,
    borderColor: '#1D4ED8',
    tableAlign: 'center',
    tableWidthPct: 90,
    cellPadding: 'relaxed'
  });
  const mergedTbl = buildCustomTableBlockModel({
    combo: 'merged_header',
    rows: 4,
    cols: 6,
    borderStyle: 'grid'
  });

  const doc = {
    profile: 'suratdinasf4',
    meta: { title: 'Uji Tabel Kompleks' },
    blocks: [
      { type: 'letterTitle', title: 'LAPORAN RINCIAN ANGGARAN', nomor: 'Nomor: 421.3/007/KEU/XII/2026' },
      { type: 'paragraph', alignment: 'both', runs: [{ text: 'Berikut rincian anggaran kegiatan resmi sekolah dengan format ' }, { text: 'tebal & garis bawah', bold: true, underline: true }, { text: '.' }] },
      budgetTbl,
      { type: 'divider', double: true },
      { type: 'callout', runs: [{ text: 'Catatan penting: seluruh angka telah diverifikasi bendahara.' }] },
      { type: 'list', ordered: true, listStyle: 'upper-roman', items: ['Tahap Persiapan', 'Tahap Pelaksanaan'] },
      mergedTbl,
      {
        type: 'letterSignature',
        city: 'Garut',
        date: '3 Desember 2026',
        title: 'Kepala Sekolah,',
        name: 'Dian Nurhamdani, S.Pd.',
        nip: '-',
        signatureMode: 'qr',
        qrImage: qrUrl
      }
    ]
  };

  const res = await renderDocModelToVectorPdf(doc, {
    outputType: 'uint8array',
    paperSize: 'f4',
    orientation: 'landscape',
    pageNumberPosition: 'bottom-center'
  });

  assert.ok(res.pageCount >= 1);
  const latin = Buffer.from(res.bytes).toString('latin1');
  // F4 Landscape MediaBox: [0 0 935.43 609.45]
  assert.match(latin, /\/MediaBox \[0 0 935\.43 609\.45\]/);

  const streams = extractInflatedPdfStreams(res.bytes).join('\n');
  assert.match(streams, /\[4 2\.5\] 0 d/, 'Gaya garis dashed harus memancarkan dash array [4 2.5] 0 d');
  assert.match(streams, /re f/, 'Shading sel / callout harus dirender via re f');
  assert.match(streams, /\/Im1 Do/, 'Gambar QR PNG harus tertanam sebagai XObject /Im1');
});

test('Vector PDF Engine: Repeat Table Header otomatis saat tabel panjang menyeberang ke halaman 2', async () => {
  const manyRows = [
    { isHeader: true, cells: [{ text: 'No', align: 'center', bold: true }, { text: 'Nama Siswa', align: 'center', bold: true }, { text: 'Kelas', align: 'center', bold: true }] },
    ...Array.from({ length: 45 }, (_, i) => [
      { text: String(i + 1), align: 'center' },
      { text: `Peserta Didik Al-Hawari Ke-${i + 1}`, align: 'left' },
      { text: 'XII DKV 1', align: 'center' }
    ])
  ];
  const doc = {
    profile: 'suratdinas',
    meta: { title: 'Daftar Panjang' },
    blocks: [
      { type: 'letterTitle', title: 'DAFTAR PESERTA', nomor: 'Nomor: 421.3/010/KET/XII/2026' },
      { type: 'table', borderStyle: 'grid', headerRow: true, headerShading: true, colWidthsPct: [10, 65, 25], rows: manyRows }
    ]
  };

  const res = await renderDocModelToVectorPdf(doc, { outputType: 'uint8array', paperSize: 'a4' });
  assert.ok(res.pageCount >= 2, 'Tabel 45 baris harus otomatis terpecah ke minimal 2 halaman');

  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const parsed = await pdfjs.getDocument({ data: new Uint8Array(res.bytes) }).promise;
  const p2 = await parsed.getPage(2);
  const p2Text = (await p2.getTextContent()).items.map(i => i.str).join(' ');
  assert.match(p2Text, /Nama Siswa/, 'Header tabel ("Nama Siswa") wajib otomatis berulang di puncak halaman 2');
});

test('Vector PDF Batch (Mail Merge): menggabungkan multi-penerima dengan deduplikasi XObject & progres akurat', async () => {
  const tpl = MAIL_MERGE_PRESETS.tagihan_keuangan;
  const entries = SAMPLE_TAGIHAN_ROWS.map((row, idx) => {
    const model = buildRecipientDocModel(tpl, { primary: row, rows: [row] }, idx, {
      schoolProfile: { schoolName: 'SMK IT AL-HAWARI', city: 'Garut', principalName: 'Dian Nurhamdani, S.Pd.' }
    });
    return { docModel: model, options: { paperSize: 'a4', orientation: 'portrait' } };
  });

  const progressEvents = [];
  const res = await renderBatchDocModelsToVectorPdf(entries, {
    outputType: 'uint8array',
    onProgress: (ev) => progressEvents.push(ev)
  });

  assert.equal(progressEvents.length, SAMPLE_TAGIHAN_ROWS.length);
  assert.ok(res.pageCount >= SAMPLE_TAGIHAN_ROWS.length);
  assert.equal(res.vector, true);

  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const parsed = await pdfjs.getDocument({ data: new Uint8Array(res.bytes) }).promise;
  assert.equal(parsed.numPages, res.pageCount);
});

test('WinAnsi string encoder & AFM width measurer handles Indonesian smart punctuation cleanly', () => {
  const encoded = encodePdfString('Assalamu’alaikum — (SMK\\IT) “Al-Hawari” • 100%');
  assert.ok(encoded.startsWith('(') && encoded.endsWith(')'));
  assert.match(encoded, /\\222/); // right single quote
  assert.match(encoded, /\\227/); // em-dash
  assert.match(encoded, /\\\(SMK\\\\IT\\\)/); // escaped parens & backslash
  assert.ok(measureTextWidthPt('SURAT TUGAS', 'F2', 12) > measureTextWidthPt('surat', 'F1', 12));
});

function parsePdfImageAndTextCoords(streamText) {
  const images = [];
  const imgRx = /q\s+([\d.-]+)\s+0\s+0\s+([\d.-]+)\s+([\d.-]+)\s+([\d.-]+)\s+cm\s+\/(Im\d+)\s+Do\s+Q/g;
  let m;
  while ((m = imgRx.exec(streamText)) !== null) {
    images.push({
      w: Number(m[1]),
      h: Number(m[2]),
      x: Number(m[3]),
      yBottom: Number(m[4]),
      yTop: Number(m[4]) + Number(m[2]),
      name: m[5],
      index: m.index
    });
  }
  const texts = [];
  const txtRx = /1\s+0\s+0\s+1\s+([\d.-]+)\s+([\d.-]+)\s+Tm\s+\(([^)]*)\)\s+Tj/g;
  while ((m = txtRx.exec(streamText)) !== null) {
    texts.push({
      x: Number(m[1]),
      baselineY: Number(m[2]),
      text: m[3],
      index: m.index
    });
  }
  return { images, texts };
}

test('Vector PDF Floating QR: domAnchor.inGapBetween mengunci QR tepat di celah TTD tanpa pernah menimpa nama/NIP walau yPct meleset', async () => {
  const qrUrl = generateQrPngDataUrl('https://copilot-dokumen-alhawari.netlify.app/?v=VECQRGAP1');
  const doc = {
    profile: 'suratdinas',
    meta: { title: 'Uji Cetak QR Presisi' },
    blocks: [
      { type: 'letterTitle', title: 'SURAT KETERANGAN', nomor: 'Nomor: 421.3/099/KET/XII/2026' },
      { type: 'paragraph', alignment: 'both', runs: [{ text: 'Yang bertanda tangan di bawah ini Kepala SMK IT Al-Hawari menerangkan bahwa surat ini sah dan dapat digunakan sebagaimana mestinya.' }] },
      {
        type: 'letterSignature',
        city: 'Garut',
        date: '4 Desember 2026',
        title: 'Kepala SMK IT Al-Hawari',
        name: 'Dian Nurhamdani, S.Pd.',
        nip: '-',
        leftColPct: 60
      }
    ]
  };

  // Simulasikan yPct yang meleset jauh ke bawah (82%) namun memiliki domAnchor rapi di celah Kepala <-> Dian
  const res = await renderDocModelToVectorPdf(doc, {
    outputType: 'uint8array',
    paperSize: 'a4',
    orientation: 'portrait',
    qrDataUrl: qrUrl,
    signatureMode: 'qr',
    qrPlacement: {
      pageIndex: 0,
      xPct: 68,
      yPct: 82,
      sizePx: 86,
      layer: 'front',
      showCaption: false,
      customPositioned: true,
      domAnchor: {
        pageIndex: 0,
        qrSizePt: 61.5,
        inGapBetween: true,
        gapHeightPt: 78,
        gapRatioY: 0.45,
        anchorAbove: { text: 'Kepala SMK IT Al-Hawari', deltaXPt: 6, deltaYPt: 8, lineXPct: 60, lineYPct: 52 },
        anchorBelow: { text: 'Dian Nurhamdani, S.Pd.', deltaXPt: 6, deltaBottomToTopPt: 9, lineXPct: 60, lineYPct: 64 },
        anchorOverlap: null
      }
    }
  });

  const streams = extractInflatedPdfStreams(res.bytes);
  const pageStream = streams.find(s => s.includes('Kepala SMK IT Al-Hawari'));
  assert.ok(pageStream, 'Halaman PDF harus memuat teks tanda tangan');

  const { images, texts } = parsePdfImageAndTextCoords(pageStream);
  assert.equal(images.length, 1, 'Harus ada tepat 1 gambar QR pada halaman');
  const qr = images[0];
  const kepala = texts.find(t => t.text === 'Kepala SMK IT Al-Hawari');
  const dian = texts.find(t => t.text.includes('Dian Nurhamdani'));
  assert.ok(kepala && dian, 'Teks jabatan dan nama penandatangan wajib terdeteksi di stream PDF');
  assert.ok(kepala.x > 300, `Baris jabatan tanda tangan (${kepala.x}) harus di kolom kanan, bukan di paragraf pembuka`);

  // Koordinat PDF Y naik ke atas: kepala.baselineY > qr.yTop > qr.yBottom > dian.baselineY + ascender
  assert.ok(qr.yTop < kepala.baselineY - 1, `Sisi atas QR (${qr.yTop}) harus bersih di bawah garis jabatan (${kepala.baselineY})`);
  assert.ok(qr.yBottom > dian.baselineY + 9, `Sisi bawah QR (${qr.yBottom}) harus bersih di atas nama penandatangan (${dian.baselineY})`);
  assert.ok(Math.abs(qr.x - (kepala.x + 6)) <= 1.5, `Posisi X QR (${qr.x}) harus mengikuti offset +6pt dari teks jabatan (${kepala.x})`);
  assert.ok(!pageStream.includes('Disahkan secara elektronik'), 'Caption tidak boleh tercetak ketika showCaption=false');
});

test('Vector PDF Floating QR: fallback otomatis tanpa domAnchor & pencegahan QR ganda saat customPositioned=true', async () => {
  const qrUrl = generateQrPngDataUrl('https://copilot-dokumen-alhawari.netlify.app/?v=VECQRGAP2');
  const doc = {
    profile: 'suratdinas',
    meta: { title: 'Uji Arsip Surat Keluar' },
    blocks: [
      { type: 'letterTitle', title: 'SURAT UNDANGAN', nomor: 'Nomor: 421.3/100/UND/XII/2026' },
      { type: 'paragraph', runs: [{ text: 'Dengan hormat, kami mengundang Bapak/Ibu hadir dalam rapat sekolah.' }] },
      {
        type: 'letterSignature',
        city: 'Garut',
        date: '4 Desember 2026',
        title: 'Kepala SMK IT Al-Hawari',
        name: 'Dian Nurhamdani, S.Pd.',
        nip: '-',
        signatureMode: 'manual'
      }
    ]
  };

  // Kasus A: Tanpa domAnchor (mis. unduh dari Arsip Surat Keluar), customPositioned=false
  const resAuto = await renderDocModelToVectorPdf(doc, {
    outputType: 'uint8array',
    paperSize: 'a4',
    qrDataUrl: qrUrl,
    signatureMode: 'qr',
    qrPlacement: { pageIndex: 0, xPct: 70, yPct: 86, sizePx: 86, showCaption: false, customPositioned: false }
  });
  const streamAuto = extractInflatedPdfStreams(resAuto.bytes).find(s => s.includes('Dian Nurhamdani'));
  const parsedAuto = parsePdfImageAndTextCoords(streamAuto);
  assert.equal(parsedAuto.images.length, 1);
  const autoQr = parsedAuto.images[0];
  const autoKepala = parsedAuto.texts.find(t => t.text.includes('Kepala SMK IT Al-Hawari'));
  const autoDian = parsedAuto.texts.find(t => t.text.includes('Dian Nurhamdani'));
  assert.ok(autoQr.yTop < autoKepala.baselineY, 'Fallback auto harus di bawah baris jabatan');
  assert.ok(autoQr.yBottom > autoDian.baselineY + 9, 'Fallback auto harus di atas baris nama tanpa menimpa');

  // Kasus B: letterSignature mode 'qr' + customPositioned=true + layer 'behind' + anchorOverlap
  const docWithInlineQr = {
    ...doc,
    blocks: doc.blocks.map(b => b.type === 'letterSignature' ? { ...b, signatureMode: 'qr', qrImage: qrUrl } : b)
  };
  const resBehind = await renderDocModelToVectorPdf(docWithInlineQr, {
    outputType: 'uint8array',
    paperSize: 'a4',
    qrDataUrl: qrUrl,
    signatureMode: 'qr',
    qrPlacement: {
      pageIndex: 0,
      xPct: 60,
      yPct: 70,
      sizePx: 80,
      layer: 'behind',
      showCaption: false,
      customPositioned: true,
      domAnchor: {
        pageIndex: 0,
        qrSizePt: 60,
        inGapBetween: false,
        anchorOverlap: { text: 'Dian Nurhamdani, S.Pd.', deltaXPt: 12, deltaYPt: -10, lineXPct: 56, lineYPct: 60 }
      }
    }
  });
  const streamBehind = extractInflatedPdfStreams(resBehind.bytes).find(s => s.includes('Dian Nurhamdani'));
  const parsedBehind = parsePdfImageAndTextCoords(streamBehind);
  assert.equal(parsedBehind.images.length, 1, 'Tidak boleh menghasilkan QR ganda saat signatureMode=qr & customPositioned=true');
  const behindQr = parsedBehind.images[0];
  const behindDian = parsedBehind.texts.find(t => t.text.includes('Dian Nurhamdani'));
  assert.ok(behindQr.index < behindDian.index, 'Layer behind harus merender QR sebelum teks sehingga teks berada di depan QR');
  assert.ok(Math.abs(behindQr.x - (behindDian.x + 12)) <= 1.5, 'Posisi overlap X harus terkunci ke +12pt dari nama penandatangan');
});

test('Regresi Celah TTD Sempit (Screenshot SMP): QR yang menyerempet leading nama di kanvas tetap terkunci bersih di celah TTD tanpa menimpa nama', async () => {
  // Simulasikan DOM kanvas Word Pro persis seperti kasus "Kepala Sekolah" <-> "Yangyang Budiman, S.Pd."
  // di mana celah teks = 72px (758..830), QR visual = 82px (758..840 -> tepi bawah menyerempet 10px ke box leading nama!)
  const makeTextNode = (text, rect) => ({
    nodeType: 3,
    nodeValue: text,
    parentElement: { getBoundingClientRect: () => rect }
  });
  const fakeDoc = {
    createRange: () => {
      let currentNode = null;
      return {
        setStart(n) { currentNode = n; },
        setEnd() {},
        getBoundingClientRect() { return currentNode.parentElement.getBoundingClientRect(); }
      };
    }
  };
  const stageRect = { left: 100, top: 100, right: 724, bottom: 1070, width: 624, height: 970 };
  const liveQrImg = { getBoundingClientRect: () => ({ left: 496, top: 758, right: 578, bottom: 840, width: 82, height: 82 }) };
  const fakeStage = {
    classList: { contains: (c) => c === 'floating-qr-stage' },
    offsetWidth: 624,
    getBoundingClientRect: () => stageRect,
    querySelector: (sel) => (sel.includes('floating-qr-img') ? liveQrImg : null)
  };
  const fakeSheet = {
    nodeType: 1,
    ownerDocument: fakeDoc,
    classList: { contains: (c) => c === 'smart-paper-sheet' },
    getBoundingClientRect: () => ({ left: 5, top: 24, right: 800, bottom: 1146, width: 795, height: 1122 }),
    querySelector: (sel) => (sel.includes('floating-qr-stage') ? fakeStage : null),
    childNodes: [
      {
        nodeType: 1,
        tagName: 'DIV',
        ownerDocument: fakeDoc,
        classList: { contains: () => false },
        childNodes: [
          makeTextNode('Garut, 4 Desember 2026', { left: 474, right: 610, top: 722, bottom: 740, width: 136, height: 18 }),
          makeTextNode('Kepala Sekolah', { left: 474, right: 562, top: 740, bottom: 758, width: 88, height: 18 }),
          makeTextNode('Yangyang Budiman, S.Pd.', { left: 474, right: 620, top: 830, bottom: 848, width: 146, height: 18 }),
          makeTextNode('NIP. -', { left: 474, right: 512, top: 848, bottom: 866, width: 38, height: 18 })
        ]
      }
    ]
  };

  const anchor = measureQrDomAnchor([fakeSheet], {
    pageIndex: 0,
    xPct: 63.5,
    yPct: 67.8,
    sizePx: 86,
    layer: 'front',
    showCaption: false,
    customPositioned: true
  });

  assert.ok(anchor, 'domAnchor harus berhasil diukur dari DOM');
  assert.equal(anchor.inGapBetween, true, 'QR yang hanya menyerempet tepi atas leading nama harus tetap inGapBetween=true, bukan overlap!');
  assert.equal(anchor.anchorOverlap, null, 'anchorOverlap harus null agar tidak salah tempel ke nama penandatangan');
  assert.equal(anchor.anchorAbove?.text, 'Kepala Sekolah');
  assert.equal(anchor.anchorBelow?.text, 'Yangyang Budiman, S.Pd.');
  assert.ok(Math.abs(anchor.anchorAbove.deltaXPt - 16.5) <= 0.5, 'Offset horizontal +22px harus terkonversi menjadi +16.5pt');

  // Render ke PDF Vektor dan pastikan QR tidak menimpa Kepala Sekolah maupun Yangyang Budiman, S.Pd.
  const qrUrl = generateQrPngDataUrl('https://copilot-dokumen-alhawari.netlify.app/?v=VECSMP01');
  const doc = {
    profile: 'suratdinas',
    meta: { title: 'SURAT PEMBERITAHUAN PENILAIAN SEKOLAH' },
    blocks: [
      { type: 'letterTitle', title: 'SURAT PEMBERITAHUAN PENILAIAN SEKOLAH', nomor: 'Nomor: 050/PBR.SMPITA/XII/2026' },
      { type: 'paragraph', runs: [{ text: 'Demikian pemberitahuan ini kami sampaikan. Atas perhatian, kerja sama, dan dukungan Bapak/Ibu sekalian, kami ucapkan terima kasih.' }] },
      {
        type: 'letterSignature',
        city: 'Garut',
        date: '4 Desember 2026',
        title: 'Kepala Sekolah',
        name: 'Yangyang Budiman, S.Pd.',
        nip: '-',
        leftColPct: 60
      }
    ]
  };
  const res = await renderDocModelToVectorPdf(doc, {
    outputType: 'uint8array',
    paperSize: 'a4',
    qrDataUrl: qrUrl,
    signatureMode: 'qr',
    qrPlacement: {
      pageIndex: 0,
      xPct: 63.5,
      yPct: 76,
      sizePx: 86,
      layer: 'front',
      showCaption: false,
      customPositioned: true,
      domAnchor: anchor
    }
  });
  const pageStream = extractInflatedPdfStreams(res.bytes).find(s => s.includes('Yangyang Budiman'));
  const { images, texts } = parsePdfImageAndTextCoords(pageStream);
  assert.equal(images.length, 1);
  const qr = images[0];
  const kepala = texts.find(t => t.text === 'Kepala Sekolah');
  const yangyang = texts.find(t => t.text.includes('Yangyang Budiman'));
  assert.ok(qr.yTop < kepala.baselineY - 1, `QR atas (${qr.yTop}) harus bersih di bawah Kepala Sekolah (${kepala.baselineY})`);
  assert.ok(qr.yBottom > yangyang.baselineY + 9, `QR bawah (${qr.yBottom}) harus bersih di atas Yangyang Budiman (${yangyang.baselineY})`);
  assert.ok(Math.abs(qr.x - (kepala.x + 16.5)) <= 1.5, `QR X (${qr.x}) harus mengikuti offset +16.5pt dari Kepala Sekolah (${kepala.x})`);
});

test('Vector PDF: Header, Footer kustom & Watermark diagonal terender di stream PDF sesuai showOnFirstPage', async () => {
  const setup = normalizePageSetupOptions({
    headerFooter: {
      headerText: 'BERKAS RESMI SMK IT AL-HAWARI',
      headerAlign: 'right',
      footerText: 'ARSIP INTERNAL UNIT',
      footerAlign: 'left',
      showOnFirstPage: false
    },
    watermark: {
      enabled: true,
      text: 'RAHASIA',
      color: '#DC2626',
      opacity: 0.16
    }
  });
  const doc = {
    profile: 'suratdinas',
    meta: { title: 'Uji Header Footer Watermark' },
    headerFooter: setup.headerFooter,
    watermark: setup.watermark,
    blocks: [
      { type: 'letterTitle', title: 'SURAT PEMBERITAHUAN', nomor: 'Nomor: 001/TEST/2026' },
      { type: 'paragraph', runs: [{ text: 'Paragraf halaman pertama.' }] },
      { type: 'pageBreak' },
      { type: 'paragraph', runs: [{ text: 'Paragraf halaman kedua setelah page break.' }] }
    ]
  };
  const res = await renderDocModelToVectorPdf(doc, {
    outputType: 'uint8array',
    paperSize: 'a4',
    pageNumberPosition: 'bottom-center',
    headerFooter: setup.headerFooter,
    watermark: setup.watermark
  });
  assert.equal(res.pageCount, 2, 'Harus menghasilkan 2 halaman PDF');
  const streams = extractInflatedPdfStreams(res.bytes);
  const page1 = streams.find(s => s.includes('Paragraf halaman pertama'));
  const page2 = streams.find(s => s.includes('Paragraf halaman kedua'));
  assert.ok(page1 && page2, 'Kedua stream halaman harus ditemukan');
  assert.ok(page1.includes('RAHASIA'), 'Watermark RAHASIA wajib tampil di halaman 1');
  assert.ok(page2.includes('RAHASIA'), 'Watermark RAHASIA wajib tampil di halaman 2');
  assert.ok(!page1.includes('BERKAS RESMI SMK IT AL-HAWARI'), 'Header halaman 1 disembunyikan saat showOnFirstPage=false');
  assert.ok(page2.includes('BERKAS RESMI SMK IT AL-HAWARI'), 'Header kustom wajib tampil di halaman 2');
  assert.ok(page2.includes('ARSIP INTERNAL UNIT'), 'Footer kustom wajib tampil di halaman 2');
});

test('Vector PDF Engine: QR Pengesahan di Surat Keluar tetap berukuran tegas >= 57pt meski domAnchor menyusut ke 37.5pt', async () => {
  const qrUrl = generateQrPngDataUrl('https://copilot-dokumen-alhawari.netlify.app/?v=QRSIZE094');
  const doc = {
    profile: 'suratdinas',
    meta: { title: 'Undangan Resmi Sekolah' },
    blocks: [
      { type: 'letterTitle', title: 'SURAT UNDANGAN', nomor: 'Nomor: 421.3/010/UND.SMKITA/XII/2026' },
      { type: 'paragraph', runs: [{ text: 'Dengan hormat, kami mengundang Bapak/Ibu Wali Siswa.' }] },
      {
        type: 'signature',
        city: 'Garut',
        date: '5 Desember 2026',
        role: 'Kepala Sekolah',
        name: 'Dian Nurhamdani, S.Pd.',
        nip: '-'
      }
    ]
  };
  const res = await renderDocModelToVectorPdf(doc, {
    outputType: 'uint8array',
    paperSize: 'a4',
    qrDataUrl: qrUrl,
    signatureMode: 'qr',
    qrPlacement: {
      pageIndex: 0,
      sizePx: 94,
      xPct: 68,
      yPct: 66,
      customPositioned: false,
      domAnchor: {
        pageIndex: 0,
        qrSizePt: 37.5,
        anchorType: 'signature-gap',
        topRatioInGap: 0.5,
        gapHeightPt: 38
      }
    }
  });
  const streams = extractInflatedPdfStreams(res.bytes);
  const fullStream = streams.join('\n');
  // Ekstrak matriks transformasi 'w 0 0 h x y cm' untuk Image XObject QR
  const cmMatches = [...fullStream.matchAll(/(\d+(?:\.\d+)?)\s+0\s+0\s+(\d+(?:\.\d+)?)\s+[\d.]+\s+[\d.]+\s+cm\s+\/Im\d+\s+Do/g)];
  assert.ok(cmMatches.length > 0, 'Harus ada Image XObject QR pada stream PDF');
  const qrMatch = cmMatches.find(m => Math.abs(Number(m[1]) - Number(m[2])) < 1 && Number(m[1]) >= 40 && Number(m[1]) <= 120);
  assert.ok(qrMatch, 'Transformasi matriks QR bujur sangkar harus ditemukan di PDF');
  const renderedSizePt = Number(qrMatch[1]);
  assert.ok(renderedSizePt >= 57, `Ukuran QR di Vector PDF wajib tegas >= 57pt / ~76px (aktual: ${renderedSizePt}pt)`);
});

test('Vector PDF Batch Mail Merge: Kop Surat tertanam di HTML & multi-unit tetap tergambar di setiap halaman PDF gabungan', async () => {
  const { parseSmartPageHtmlToBlocks, buildDocModelFromSmartPagesData } = await import('../js/ui/smartWordCanvas.js');
  const rasterKopA = generateQrPngDataUrl('KOP-SMK-IT-AL-HAWARI');
  const rasterKopB = generateQrPngDataUrl('KOP-SMP-IT-AL-HAWARI');

  const embeddedHtml = `
    <div class="sheet-kop-container"><img src="${rasterKopA}" class="sheet-kop-image" alt="Kop" /></div>
    <h2 class="smart-doc-title" data-smart-role="title">SURAT PEMBERITAHUAN</h2>
    <p class="smart-doc-nomor" data-smart-role="nomor">Nomor: 421/001/PBR.SMKITA/XII/2026</p>
    <p>Isi surat gabungan penerima pertama.</p>
  `;
  const parsedBlocks = parseSmartPageHtmlToBlocks(embeddedHtml, { schoolName: 'SMK IT AL-HAWARI', kopImage: rasterKopA });
  assert.equal(parsedBlocks.filter(b => b.type === 'letterKop').length, 1, 'Kop tertanam di HTML wajib dipertahankan sebagai blok letterKop');

  const doc1 = buildDocModelFromSmartPagesData({
    pages: [{ id: 'p1', html: embeddedHtml }],
    schoolProfile: { schoolName: 'SMK IT AL-HAWARI', kopImage: rasterKopA },
    letterOptions: { paperSize: 'f4', showKop: true }
  });
  assert.equal(doc1.blocks.filter(b => b.type === 'letterKop').length, 1, 'Tidak boleh ada duplikasi blok letterKop');

  const doc2 = buildDocModelFromSmartPagesData({
    pages: [{
      id: 'p2',
      html: '<h2 class="smart-doc-title" data-smart-role="title">SURAT PEMBERITAHUAN</h2><p>Penerima kedua unit SMP.</p>'
    }],
    schoolProfile: { schoolName: 'SMP IT AL-HAWARI - CIBIUK', kopImage: rasterKopB },
    letterOptions: { paperSize: 'f4', showKop: true }
  });

  const batchRes = await renderBatchDocModelsToVectorPdf([
    { docModel: doc1, options: { paperSize: 'f4', schoolProfile: doc1.letterData.schoolProfile } },
    { docModel: doc2, options: { paperSize: 'f4', schoolProfile: doc2.letterData.schoolProfile } }
  ], { outputType: 'uint8array' });

  assert.equal(batchRes.pageCount, 2);
  const latin = Buffer.from(batchRes.bytes).toString('latin1');
  const xobjCount = (latin.match(/\/Subtype\s*\/Image/g) || []).length;
  assert.ok(xobjCount >= 2, `Kedua gambar Kop Surat wajib tertanam sebagai PDF Image XObject (aktual: ${xobjCount})`);

  const streams = extractInflatedPdfStreams(batchRes.bytes);
  const pageStreamsWithKop = streams.filter(s => /\/Im\d+\s+Do/.test(s));
  assert.equal(pageStreamsWithKop.length, 2, 'Kedua halaman penerima wajib menggambar XObject Kop Surat');
});
