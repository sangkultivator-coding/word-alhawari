import test from 'node:test';
import assert from 'node:assert/strict';

import {
  damerauLevenshtein,
  smartSearchAndRank,
  scoreSmartRecord,
  matchesSmartQuery
} from '../js/utils/smartSearch.js';
import { filterAndSortGeneralDocs, scoreGeneralDocMatch } from '../js/letters/generalDocs.js';
import { scoreIncomingMatch } from '../js/letters/incoming.js';
import { filterChatSessions, CHAT_FOLDERS, createChatSession, createChatMessage } from '../js/ai/chatEngine.js';

test('smartSearch.js: typo tertukar, fonetik Indonesia, sinonim kode/berkas, & proteksi angka kode', () => {
  assert.equal(damerauLevenshtein('surta', 'surat'), 1);
  assert.equal(damerauLevenshtein('undnagan', 'undangan'), 1);

  const docs = [
    { id: '1', title: 'Surat Undangan Rapat Orang Tua', code: 'UND', nomor: '005/001/UND.SMKITA/XII/2026' },
    { id: '2', title: 'Surat Keterangan Berkelakuan Baik', code: 'KET', nomor: '421.3/002/KET.SMKITA/XII/2026' },
    { id: '3', title: 'Laporan Rapor Semester Ganjil', code: 'RPR', nomor: '421.3/003/PBR.SMKITA/XII/2026' },
    { id: '4', title: 'Data Penerima Ijazah SMK', code: 'IJZ', nomor: '421.5/004/IJZ.SMKITA/XII/2026' }
  ];

  const getFields = (d) => [
    { value: d.title, weight: 4.5, isPrimary: true },
    { value: d.code, weight: 2.5 },
    { value: d.nomor, weight: 2.8 }
  ];

  // Typo huruf tertukar + kurang huruf
  const r1 = smartSearchAndRank(docs, 'udnagan ortu', getFields);
  assert.equal(r1[0]?.item.id, '1');

  // Fonetik / ejaan ganda / sinonim Indonesia ("raport" -> "Rapor", "ijasah" -> "Ijazah", "skb" -> "Berkelakuan Baik")
  assert.equal(smartSearchAndRank(docs, 'raport', getFields)[0]?.item.id, '3');
  assert.equal(smartSearchAndRank(docs, 'ijasah', getFields)[0]?.item.id, '4');
  assert.equal(smartSearchAndRank(docs, 'skb', getFields)[0]?.item.id, '2');

  // Subsequence singkatan ("ktrngn" -> "Keterangan")
  assert.equal(smartSearchAndRank(docs, 'ktrngn', getFields)[0]?.item.id, '2');

  // Proteksi angka/kode surat: mencari 001 tidak boleh meloloskan 002/003/004
  const rNum = smartSearchAndRank(docs, '001', getFields);
  assert.deepEqual(rNum.map(x => x.item.id), ['1']);
});

test('Gudang File & Surat Masuk: pencarian cerdas lintas judul, folder, jenis file, & kode ketat', () => {
  const generalDocs = [
    { id: 'gd-1', kodeDokumen: 'DOK-001', judul: 'Laporan Akreditasi Sekolah', folder: 'Akreditasi 2026', kategori: 'Akreditasi & Mutu', fileName: 'laporan_akreditasi.docx', fileKind: 'word', typeGroup: 'document' },
    { id: 'gd-2', kodeDokumen: 'DOK-002', judul: 'Rekap Nilai Siswa Kelas XII', folder: 'Kurikulum', kategori: 'Kurikulum & RPP', fileName: 'nilai_xii.xlsx', fileKind: 'excel', typeGroup: 'spreadsheet' }
  ];

  // Typo pada folder/judul & sinonim format file
  assert.equal(filterAndSortGeneralDocs(generalDocs, { query: 'lprn akredtasi' })[0]?.id, 'gd-1');
  assert.equal(filterAndSortGeneralDocs(generalDocs, { query: 'excel nilay' })[0]?.id, 'gd-2');
  assert.ok(scoreGeneralDocMatch(generalDocs[0], 'DOK-001') > 0);
  assert.equal(scoreGeneralDocMatch(generalDocs[1], 'DOK-001'), 0);

  const incoming = [
    { id: 'in-1', kodeSurat: 'SM-001', namaSurat: 'Undangan Rapat Cabang Dinas', pengirim: 'KCD Wilayah XI' },
    { id: 'in-2', kodeSurat: 'SM-002', namaSurat: 'Surat Edaran Libur Semester', pengirim: 'Dinas Pendidikan' }
  ];
  assert.ok(scoreIncomingMatch(incoming[0], 'udnagn cabdn') > 0);
  assert.ok(scoreIncomingMatch(incoming[0], 'SM-001') > 0);
  assert.equal(scoreIncomingMatch(incoming[1], 'SM-001'), 0);
});

test('AI Asisten filterChatSessions & matchesSmartQuery toleran typo untuk pencarian teks bebas', () => {
  const s1 = createChatSession({
    id: 'chat-1',
    title: 'Surat Pemberitahuan Study Tour',
    messages: [createChatMessage({ role: 'user', text: 'Buatkan pemberitahuan untuk orang tua kelas XI' })]
  });
  const s2 = createChatSession({
    id: 'chat-2',
    title: 'Surat Tugas Lomba Pramuka',
    messages: [createChatMessage({ role: 'user', text: 'Surat tugas pembina pramuka ke kabupaten' })]
  });

  const found = filterChatSessions([s1, s2], { folder: CHAT_FOLDERS.ALL, query: 'pmbritahuan studitour' });
  assert.deepEqual(found.map(s => s.id), ['chat-1']);
  assert.ok(matchesSmartQuery('Dian Nurhamdani, S.Pd. Kepala Sekolah', 'dian nurhmdani') > 0);
  assert.ok(scoreSmartRecord({ nama: 'Ahmad Fauzi' }, 'ahamd fauzy', x => [{ value: x.nama, weight: 4, isPrimary: true }]) > 0);
});
