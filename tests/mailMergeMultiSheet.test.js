import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';

import { parseSpreadsheetInput } from '../js/letters/mailMerge.js';
import { createZipPackage } from '../js/utils/zip.js';

function buildMinimalMultiSheetXlsx(sheetsSpec = []) {
  const sharedStrings = [];
  const strIdxMap = new Map();
  const internStr = (val) => {
    const s = String(val ?? '');
    if (strIdxMap.has(s)) return strIdxMap.get(s);
    const idx = sharedStrings.length;
    sharedStrings.push(s);
    strIdxMap.set(s, idx);
    return idx;
  };
  const escXml = (s = '') => String(s)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
  const colName = (idx) => {
    let n = idx + 1;
    let out = '';
    while (n > 0) {
      const rem = (n - 1) % 26;
      out = String.fromCharCode(65 + rem) + out;
      n = Math.floor((n - 1) / 26);
    }
    return out;
  };

  const files = {
    '[Content_Types].xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
  ${sheetsSpec.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('\n  ')}
</Types>`,
    '_rels/.rels': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`,
    'xl/workbook.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    ${sheetsSpec.map((s, i) => `<sheet name="${escXml(s.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('\n    ')}
  </sheets>
</workbook>`,
    'xl/_rels/workbook.xml.rels': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${sheetsSpec.map((_, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('\n  ')}
  <Relationship Id="rIdSS" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
</Relationships>`
  };

  sheetsSpec.forEach((sheet, idx) => {
    const rowsXml = (sheet.rows || []).map((row, rIdx) => {
      const cellsXml = row.map((val, cIdx) => {
        const ref = `${colName(cIdx)}${rIdx + 1}`;
        if (typeof val === 'number') {
          return `<c r="${ref}"><v>${val}</v></c>`;
        }
        const sIdx = internStr(val);
        return `<c r="${ref}" t="s"><v>${sIdx}</v></c>`;
      }).join('');
      return `<row r="${rIdx + 1}">${cellsXml}</row>`;
    }).join('');
    files[`xl/worksheets/sheet${idx + 1}.xml`] = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>${rowsXml}</sheetData>
</worksheet>`;
  });

  files['xl/sharedStrings.xml'] = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${sharedStrings.length}" uniqueCount="${sharedStrings.length}">
  ${sharedStrings.map(s => `<si><t>${escXml(s)}</t></si>`).join('')}
</sst>`;

  return createZipPackage(files, 'uint8array');
}

test('Mail Merge Multi-Sheet (.xlsx): mendeteksi seluruh sheet beserta kolom dan baris per sheet', async () => {
  const xlsxBytes = await buildMinimalMultiSheetXlsx([
    {
      name: 'Rekap_Kosong',
      rows: [['Catatan']]
    },
    {
      name: 'X_DKV',
      rows: [
        ['Nama Siswa', 'NIS', 'SPP'],
        ['Ahmad Fauzi', '2025001', 250000],
        ['Siti Aisyah', '2025002', 250000]
      ]
    },
    {
      name: 'XI_RPL',
      rows: [
        ['Nama Siswa', 'NIS', 'Tagihan PKL'],
        ['Budi Santoso', '2024010', 400000],
        ['Citra Lestari', '2024011', 400000],
        ['Deni Kurniawan', '2024012', 400000]
      ]
    }
  ]);

  const parsed = await parseSpreadsheetInput(xlsxBytes, 'Tagihan_Gabungan.xlsx');
  assert.equal(parsed.sourceType, 'xlsx');
  assert.equal(parsed.sheets.length, 3);
  assert.deepEqual(parsed.sheets.map(s => s.name), ['Rekap_Kosong', 'X_DKV', 'XI_RPL']);
  assert.equal(parsed.activeSheetName, 'XI_RPL', 'Otomatis memilih sheet dengan baris terbanyak');
  assert.equal(parsed.sheets[1].records.length, 2);
  assert.equal(parsed.sheets[1].records[0]['Nama Siswa'], 'Ahmad Fauzi');
  assert.equal(parsed.sheets[2].records.length, 3);
  assert.equal(parsed.sheets[2].records[2]['Tagihan PKL'], '400000');
});

test('Mail Merge Multi-Sheet (.xls SpreadsheetML XML): mendeteksi multi <Worksheet> per sheet', async () => {
  const xmlXls = `<?xml version="1.0"?>
<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">
  <Worksheet ss:Name="Kelas_VII">
    <Table>
      <Row><Cell><Data ss:Type="String">Nama</Data></Cell><Cell><Data ss:Type="String">Kelas</Data></Cell></Row>
      <Row><Cell><Data ss:Type="String">Rafi Pratama</Data></Cell><Cell><Data ss:Type="String">VII A</Data></Cell></Row>
    </Table>
  </Worksheet>
  <Worksheet ss:Name="Kelas_VIII">
    <Table>
      <Row><Cell><Data ss:Type="String">Nama</Data></Cell><Cell><Data ss:Type="String">Kelas</Data></Cell></Row>
      <Row><Cell><Data ss:Type="String">Nadia Putri</Data></Cell><Cell><Data ss:Type="String">VIII B</Data></Cell></Row>
      <Row><Cell><Data ss:Type="String">Farhan Ali</Data></Cell><Cell><Data ss:Type="String">VIII C</Data></Cell></Row>
    </Table>
  </Worksheet>
</Workbook>`;

  const parsed = await parseSpreadsheetInput(new TextEncoder().encode(xmlXls), 'Siswa_SMP.xls');
  assert.equal(parsed.sourceType, 'xls');
  assert.equal(parsed.sheets.length, 2);
  assert.deepEqual(parsed.sheets.map(s => s.name), ['Kelas_VII', 'Kelas_VIII']);
  assert.equal(parsed.activeSheetName, 'Kelas_VIII');
  assert.equal(parsed.sheets[0].records[0].Nama, 'Rafi Pratama');
  assert.equal(parsed.sheets[1].records.length, 2);
});

test('Mail Merge UI: tersedia tab pratinjau per sheet, switcher di bar Pratinjau Hasil, & sinkron kanvas aman', () => {
  const src = fs.readFileSync(path.resolve('js/ui/mailMergeView.js'), 'utf8');
  assert.match(src, /function|const switchActiveSpreadsheetSheet/);
  assert.match(src, /mm-sheet-tabs-bar/);
  assert.match(src, /data-fg-sheet/);
  assert.match(src, /mm-fg-use-sheet/);
  assert.match(src, /mm-fg-use-preview-letter/);
  assert.match(src, /mm-select-preview-sheet/);
  assert.match(src, /mm-btn-preview-sheets/);
});
