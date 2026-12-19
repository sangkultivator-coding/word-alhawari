/**
 * builder.js - Mesin Penyusun Komponen OOXML Surat Dinas Sekolah
 * Mendukung Kop Surat Gambar Banner, Kop Surat Tabel Profil, Judul Surat, Tabel Identitas, dan Blok TTD.
 */

import { escapeXml, buildTextElement } from '../utils/xml.js';

/**
 * Mengonversi base64 data URL menjadi Uint8Array
 * @param {string} dataUrl 
 * @returns {{ bytes: Uint8Array, extension: string, mime: string }|null}
 */
export function parseBase64Image(dataUrl) {
  if (!dataUrl || typeof dataUrl !== 'string') return null;

  const match = dataUrl.match(/^data:(image\/([a-zA-Z0-9+]+));base64,(.+)$/);
  if (match) {
    const mime = match[1];
    let extension = match[2].toLowerCase();
    if (extension === 'jpeg') extension = 'jpg';
    const base64Str = match[3];

    let binaryStr;
    if (typeof atob !== 'undefined') {
      binaryStr = atob(base64Str);
    } else {
      binaryStr = Buffer.from(base64Str, 'base64').toString('binary');
    }

    const len = binaryStr.length;
    const bytes = new Uint8Array(len);
    for (let i = 0; i < len; i++) {
      bytes[i] = binaryStr.charCodeAt(i);
    }
    return { bytes, extension, mime };
  }

  if (dataUrl.startsWith('data:image/svg+xml')) {
    const base64Index = dataUrl.indexOf(';base64,');
    if (base64Index !== -1) {
      const b64 = dataUrl.slice(base64Index + 8);
      const binaryStr = typeof atob !== 'undefined' ? atob(b64) : Buffer.from(b64, 'base64').toString('binary');
      const bytes = new Uint8Array(binaryStr.length);
      for (let i = 0; i < binaryStr.length; i++) bytes[i] = binaryStr.charCodeAt(i);
      return { bytes, extension: 'svg', mime: 'image/svg+xml' };
    }
  }

  return null;
}

/**
 * Membaca dimensi piksel alami PNG/JPEG dari buffer biner untuk menjaga proporsi Kop & Gambar di Word (.docx).
 */
export function getRasterImageDimensions(bytes) {
  if (!(bytes instanceof Uint8Array) || bytes.length < 24) return null;
  // PNG: signature 89 50 4E 47 + IHDR width (bytes 16..19), height (bytes 20..23)
  if (bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4e && bytes[3] === 0x47) {
    const w = (bytes[16] << 24) | (bytes[17] << 16) | (bytes[18] << 8) | bytes[19];
    const h = (bytes[20] << 24) | (bytes[21] << 16) | (bytes[22] << 8) | bytes[23];
    if (w > 0 && h > 0) return { width: w >>> 0, height: h >>> 0 };
  }
  // JPEG: scan SOF0..SOF3 markers (0xFF 0xC0..0xC3)
  if (bytes[0] === 0xff && bytes[1] === 0xd8) {
    let i = 2;
    while (i + 9 < bytes.length) {
      if (bytes[i] !== 0xff) { i++; continue; }
      const marker = bytes[i + 1];
      if (marker === 0xc0 || marker === 0xc1 || marker === 0xc2 || marker === 0xc3) {
        const h = (bytes[i + 5] << 8) | bytes[i + 6];
        const w = (bytes[i + 7] << 8) | bytes[i + 8];
        if (w > 0 && h > 0) return { width: w, height: h };
        break;
      }
      if (marker === 0xd8 || marker === 0xd9 || marker === 0x01 || (marker >= 0xd0 && marker <= 0xd7)) {
        i += 2;
      } else {
        const segLen = (bytes[i + 2] << 8) | bytes[i + 3];
        if (segLen < 2) break;
        i += 2 + segLen;
      }
    }
  }
  return null;
}

/**
 * Menghasilkan DrawingML <wp:inline> atau <wp:anchor> sesuai mode pembungkusan MS Word:
 * - 'in_line' (Sejajar teks)
 * - 'top_bottom' (Atas & Bawah Teks)
 * - 'behind' (Di Belakang Teks)
 * - 'front' (Di Depan Teks)
 */
export function buildPictureDrawingXml({
  relId = 'rIdImg',
  widthCm = 3.0,
  heightCm = 3.0,
  docPrId = 100,
  name = 'Gambar Dokumen',
  fileName = 'gambar.png',
  wrapMode = 'in_line',
  offsetXCm = 0,
  offsetYCm = 0,
  align = 'left',
  borderXml = ''
} = {}) {
  const cx = Math.max(180000, Math.round(Number(widthCm || 3.0) * 360000));
  const cy = Math.max(180000, Math.round(Number(heightCm || 3.0) * 360000));
  const normWrap = String(wrapMode || 'in_line').toLowerCase();
  const isAnchored = normWrap === 'front' || normWrap === 'behind' || normWrap === 'top_bottom';
  const graphicXml = `
    <a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
      <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
        <pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
          <pic:nvPicPr>
            <pic:cNvPr id="${docPrId}" name="${escapeXml(fileName)}"/>
            <pic:cNvPicPr/>
          </pic:nvPicPr>
          <pic:blipFill>
            <a:blip r:embed="${escapeXml(relId)}"/>
            <a:stretch><a:fillRect/></a:stretch>
          </pic:blipFill>
          <pic:spPr>
            <a:xfrm>
              <a:off x="0" y="0"/>
              <a:ext cx="${cx}" cy="${cy}"/>
            </a:xfrm>
            <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
            ${borderXml}
          </pic:spPr>
        </pic:pic>
      </a:graphicData>
    </a:graphic>
  `.trim();

  if (!isAnchored) {
    return `
      <w:drawing>
        <wp:inline distT="0" distB="0" distL="0" distR="0">
          <wp:extent cx="${cx}" cy="${cy}"/>
          <wp:docPr id="${docPrId}" name="${escapeXml(name)}"/>
          ${graphicXml}
        </wp:inline>
      </w:drawing>
    `.trim();
  }

  const posX = Math.round((Number(offsetXCm) || 0) * 360000);
  const posY = Math.round((Number(offsetYCm) || 0) * 360000);
  const behindAttr = normWrap === 'behind' ? '1' : '0';
  const relHeight = normWrap === 'behind' ? '251658240' : '251660288';
  const wrapTag = normWrap === 'top_bottom' ? '<wp:wrapTopAndBottom/>' : '<wp:wrapNone/>';
  const useCenteredAlign = posX === 0 && (align === 'center' || align === 'right');
  const posHInner = useCenteredAlign
    ? `<wp:align>${escapeXml(align)}</wp:align>`
    : `<wp:posOffset>${posX}</wp:posOffset>`;

  return `
    <w:drawing>
      <wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="${relHeight}" behindDoc="${behindAttr}" locked="0" layoutInCell="1" allowOverlap="1">
        <wp:simplePos x="0" y="0"/>
        <wp:positionH relativeFrom="column">
          ${posHInner}
        </wp:positionH>
        <wp:positionV relativeFrom="paragraph">
          <wp:posOffset>${posY}</wp:posOffset>
        </wp:positionV>
        <wp:extent cx="${cx}" cy="${cy}"/>
        <wp:effectExtent l="0" t="0" r="0" b="0"/>
        ${wrapTag}
        <wp:docPr id="${docPrId}" name="${escapeXml(name)}"/>
        <wp:cNvGraphicFramePr>
          <a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/>
        </wp:cNvGraphicFramePr>
        ${graphicXml}
      </wp:anchor>
    </w:drawing>
  `.trim();
}

/**
 * Menghasilkan DrawingML untuk Logo di Kop Surat
 */
export function buildLogoDrawingXml(relId = 'rIdLogo', widthCm = 2.1, heightCm = 2.1) {
  const cx = Math.round(widthCm * 360000);
  const cy = Math.round(heightCm * 360000);

  return `
    <w:drawing>
      <wp:inline distT="0" distB="0" distL="0" distR="0">
        <wp:extent cx="${cx}" cy="${cy}"/>
        <wp:docPr id="1" name="Logo Sekolah"/>
        <a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
          <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
            <pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
              <pic:nvPicPr>
                <pic:cNvPr id="1" name="logo.png"/>
                <pic:cNvPicPr/>
              </pic:nvPicPr>
              <pic:blipFill>
                <a:blip r:embed="${relId}"/>
                <a:stretch><a:fillRect/></a:stretch>
              </pic:blipFill>
              <pic:spPr>
                <a:xfrm>
                  <a:off x="0" y="0"/>
                  <a:ext cx="${cx}" cy="${cy}"/>
                </a:xfrm>
                <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
              </pic:spPr>
            </pic:pic>
          </a:graphicData>
        </a:graphic>
      </wp:inline>
    </w:drawing>
  `.trim();
}

/**
 * Menghasilkan DrawingML untuk Kop Surat Gambar Banner
 * Lebar standar: 16.5 cm (5,940,000 EMUs), Tinggi proporsional ~3.3 cm (1,188,000 EMUs)
 */
export function buildKopBannerDrawingXml(relId = 'rIdKop', widthCm = 16.5, heightCm = 3.3) {
  const cx = Math.round(widthCm * 360000);
  const cy = Math.round(heightCm * 360000);

  return `
    <w:p>
      <w:pPr>
        <w:jc w:val="center"/>
        <w:spacing w:before="0" w:after="180" w:line="240" w:lineRule="auto"/>
      </w:pPr>
      <w:r>
        <w:drawing>
          <wp:inline distT="0" distB="0" distL="0" distR="0">
            <wp:extent cx="${cx}" cy="${cy}"/>
            <wp:docPr id="1" name="Kop Surat"/>
            <a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
                <pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
                  <pic:nvPicPr>
                    <pic:cNvPr id="1" name="kop.png"/>
                    <pic:cNvPicPr/>
                  </pic:nvPicPr>
                  <pic:blipFill>
                    <a:blip r:embed="${relId}"/>
                    <a:stretch><a:fillRect/></a:stretch>
                  </pic:blipFill>
                  <pic:spPr>
                    <a:xfrm>
                      <a:off x="0" y="0"/>
                      <a:ext cx="${cx}" cy="${cy}"/>
                    </a:xfrm>
                    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                  </pic:spPr>
                </pic:pic>
              </a:graphicData>
            </a:graphic>
          </wp:inline>
        </w:drawing>
      </w:r>
    </w:p>
  `.trim();
}

/**
 * Menghasilkan OOXML untuk Kop Surat Berbasis Profil Sekolah
 */
export function buildKopSuratXml(school, hasLogo = true) {
  const gov = school.government || 'PEMERINTAH DAERAH PROVINSI JAWA BARAT';
  const dept = school.department || 'DINAS PENDIDIKAN';
  const sub = school.subOffice || 'CABANG DINAS PENDIDIKAN WILAYAH XI';
  const name = school.schoolName || 'SMK IT AL-HAWARI';
  const addr = school.address || '';
  const city = school.city ? `${school.city} ${school.postalCode || ''}` : '';
  const contact = `Telp. ${school.phone || '-'} | Email: ${school.email || '-'} | Web: ${school.website || '-'}`;

  const logoColWidth = hasLogo ? 1600 : 0;
  const textColWidth = hasLogo ? 8200 : 9800;

  return `
    <w:tbl>
      <w:tblPr>
        <w:tblW w:w="0" w:type="auto"/>
        <w:tblBorders>
          <w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>
        </w:tblBorders>
        <w:jc w:val="center"/>
      </w:tblPr>
      <w:tr>
        ${hasLogo ? `
        <w:tc>
          <w:tcPr><w:tcW w:w="${logoColWidth}" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>
          <w:p>
            <w:pPr><w:jc w:val="center"/><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>
            <w:r>${buildLogoDrawingXml('rIdLogo', 2.1, 2.1)}</w:r>
          </w:p>
        </w:tc>` : ''}
        <w:tc>
          <w:tcPr><w:tcW w:w="${textColWidth}" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>
          <w:p>
            <w:pPr><w:jc w:val="center"/><w:spacing w:after="20" w:line="240" w:lineRule="auto"/></w:pPr>
            <w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/><w:b/></w:rPr><w:t>${escapeXml(gov.toUpperCase())}</w:t></w:r>
          </w:p>
          <w:p>
            <w:pPr><w:jc w:val="center"/><w:spacing w:after="20" w:line="240" w:lineRule="auto"/></w:pPr>
            <w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/><w:b/></w:rPr><w:t>${escapeXml(dept.toUpperCase())}</w:t></w:r>
          </w:p>
          ${sub ? `
          <w:p>
            <w:pPr><w:jc w:val="center"/><w:spacing w:after="20" w:line="240" w:lineRule="auto"/></w:pPr>
            <w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="22"/><w:b/></w:rPr><w:t>${escapeXml(sub.toUpperCase())}</w:t></w:r>
          </w:p>` : ''}
          <w:p>
            <w:pPr><w:jc w:val="center"/><w:spacing w:after="40" w:line="240" w:lineRule="auto"/></w:pPr>
            <w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="28"/><w:b/></w:rPr><w:t>${escapeXml(name.toUpperCase())}</w:t></w:r>
          </w:p>
          <w:p>
            <w:pPr><w:jc w:val="center"/><w:spacing w:after="0" w:line="220" w:lineRule="auto"/></w:pPr>
            <w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="18"/></w:rPr><w:t>${escapeXml(addr)}, ${escapeXml(city)}</w:t></w:r>
          </w:p>
          <w:p>
            <w:pPr><w:jc w:val="center"/><w:spacing w:after="0" w:line="220" w:lineRule="auto"/></w:pPr>
            <w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="18"/></w:rPr><w:t>${escapeXml(contact)}</w:t></w:r>
          </w:p>
        </w:tc>
      </w:tr>
    </w:tbl>
    <w:p>
      <w:pPr>
        <w:pBdr><w:bottom w:val="double" w:sz="18" w:space="4" w:color="000000"/></w:pBdr>
        <w:spacing w:before="60" w:after="240" w:line="240" w:lineRule="auto"/>
      </w:pPr>
      <w:r><w:t></w:t></w:r>
    </w:p>
  `.trim();
}

/**
 * Menghasilkan OOXML untuk Judul Surat & Nomor Surat
 */
export function buildLetterTitleXml(title, nomor, metaRecipient = null) {
  return `
    <w:p>
      <w:pPr>
        <w:jc w:val="center"/>
        <w:spacing w:before="120" w:after="20" w:line="240" w:lineRule="auto"/>
      </w:pPr>
      <w:r>
        <w:rPr>
          <w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>
          <w:b/>
          <w:u w:val="single"/>
          <w:sz w:val="28"/>
        </w:rPr>
        <w:t>${escapeXml(title)}</w:t>
      </w:r>
    </w:p>
    ${nomor ? `
    <w:p>
      <w:pPr>
        <w:jc w:val="center"/>
        <w:spacing w:before="0" w:after="180" w:line="240" w:lineRule="auto"/>
      </w:pPr>
      <w:r>
        <w:rPr>
          <w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>
          <w:sz w:val="24"/>
        </w:rPr>
        <w:t>${escapeXml(nomor)}</w:t>
      </w:r>
    </w:p>` : ''}
    ${metaRecipient ? buildLetterMetaRecipientXml(metaRecipient) : ''}
  `.trim();
}

/**
 * Menghasilkan OOXML untuk Blok Sifat, Perihal & Kepada Yth (Di Tempat)
 */
export function buildLetterMetaRecipientXml(block = {}) {
  if (!block || block.isDeleted) return '';

  const fallbackRows = (!Array.isArray(block.metaRows) || block.metaRows.length === 0)
    ? [
        ...(block.sifat ? [{ label: 'Sifat', value: String(block.sifat) }] : []),
        ...(block.lampiran ? [{ label: 'Lampiran', value: String(block.lampiran) }] : []),
        ...((block.perihal || block.hal) ? [{ label: 'Perihal', value: String(block.perihal || block.hal) }] : [])
      ]
    : [];
  const metaRows = (Array.isArray(block.metaRows) && block.metaRows.length > 0 ? block.metaRows : fallbackRows)
    .filter(r => (r.label && r.label.trim()) || (r.value && r.value.trim()));
  const recipientLines = Array.isArray(block.recipientLines) ? block.recipientLines.filter(l => typeof l === 'string' && l.trim().length > 0) : [];

  if (metaRows.length === 0 && recipientLines.length === 0) return '';

  const parts = [];

  if (metaRows.length > 0) {
    const rowsXml = metaRows.map(r => {
      const lbl = (r.label || '').trim();
      const val = (r.value || '').trim().replace(/^:\s*/, '');
      const isPerihal = /^(perihal|hal)$/i.test(lbl);
      return `
        <w:tr>
          <w:trPr><w:cantSplit/></w:trPr>
          <w:tc>
            <w:tcPr>
              <w:tcW w:w="1450" w:type="dxa"/>
              <w:tcMar><w:top w:w="20" w:type="dxa"/><w:bottom w:w="20" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:right w:w="40" w:type="dxa"/></w:tcMar>
            </w:tcPr>
            <w:p>
              <w:pPr><w:jc w:val="left"/><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>
              <w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>${escapeXml(lbl)}</w:t></w:r>
            </w:p>
          </w:tc>
          <w:tc>
            <w:tcPr>
              <w:tcW w:w="240" w:type="dxa"/>
              <w:tcMar><w:top w:w="20" w:type="dxa"/><w:bottom w:w="20" w:type="dxa"/><w:left w:w="20" w:type="dxa"/><w:right w:w="40" w:type="dxa"/></w:tcMar>
            </w:tcPr>
            <w:p>
              <w:pPr><w:jc w:val="left"/><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>
              <w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>:</w:t></w:r>
            </w:p>
          </w:tc>
          <w:tc>
            <w:tcPr>
              <w:tcW w:w="7710" w:type="dxa"/>
              <w:tcMar><w:top w:w="20" w:type="dxa"/><w:bottom w:w="20" w:type="dxa"/><w:left w:w="20" w:type="dxa"/><w:right w:w="40" w:type="dxa"/></w:tcMar>
            </w:tcPr>
            <w:p>
              <w:pPr><w:jc w:val="left"/><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>
              <w:r>
                <w:rPr>
                  <w:sz w:val="24"/>
                  ${isPerihal ? '<w:b/><w:i/>' : ''}
                </w:rPr>
                <w:t>${escapeXml(val)}</w:t>
              </w:r>
            </w:p>
          </w:tc>
        </w:tr>
      `;
    }).join('');

    parts.push(`
      <w:tbl>
        <w:tblPr>
          <w:tblW w:w="9400" w:type="dxa"/>
          <w:tblLayout w:type="fixed"/>
          <w:tblInd w:w="0" w:type="dxa"/>
          <w:tblBorders>
            <w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>
          </w:tblBorders>
        </w:tblPr>
        <w:tblGrid><w:gridCol w:w="1450"/><w:gridCol w:w="240"/><w:gridCol w:w="7710"/></w:tblGrid>
        ${rowsXml}
      </w:tbl>
    `);
  }

  if (recipientLines.length > 0) {
    recipientLines.forEach((line, idx) => {
      const trimmed = line.trim();
      const isDi = /^di$/i.test(trimmed);
      const isLast = idx === recipientLines.length - 1;
      const beforeTwips = (idx === 0 && metaRows.length > 0) ? 140 : (isDi ? 120 : 0);
      const afterTwips = isLast ? 160 : 20;

      parts.push(`
        <w:p>
          <w:pPr>
            <w:jc w:val="left"/>
            <w:spacing w:before="${beforeTwips}" w:after="${afterTwips}" w:line="240" w:lineRule="auto"/>
          </w:pPr>
          <w:r>
            <w:rPr>
              <w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>
              <w:sz w:val="24"/>
            </w:rPr>
            <w:t>${escapeXml(trimmed)}</w:t>
          </w:r>
        </w:p>
      `);
    });
  } else if (metaRows.length > 0) {
    parts.push(`<w:p><w:pPr><w:spacing w:before="60" w:after="100"/></w:pPr></w:p>`);
  }

  return parts.join('\n').trim();
}

/**
 * Menghasilkan OOXML untuk Tabel Identitas Siswa/Pegawai (tanpa border, indent rapi)
 */
export function buildIdentityTableXml(rows = [], colWidthsPct = null) {
  const tableTotalW = 8800;
  const hasCustomW = Array.isArray(colWidthsPct) && colWidthsPct.length >= 2;
  const p0 = hasCustomW ? Math.max(10, Math.min(80, Number(colWidthsPct[0]) || 28)) : 28;
  const w0 = hasCustomW ? Math.round(tableTotalW * (p0 / 100)) : 2500;
  const w1 = hasCustomW ? Math.max(1200, tableTotalW - w0) : (tableTotalW - 2500);

  const rowsXml = rows.map(r => `
    <w:tr>
      <w:trPr><w:cantSplit/></w:trPr>
      <w:tc>
        <w:tcPr>
          <w:tcW w:w="${w0}" w:type="dxa"/>
          <w:tcMar><w:top w:w="40" w:type="dxa"/><w:bottom w:w="40" w:type="dxa"/><w:left w:w="80" w:type="dxa"/><w:right w:w="40" w:type="dxa"/></w:tcMar>
        </w:tcPr>
        <w:p>
          <w:pPr><w:jc w:val="left"/><w:spacing w:after="0" w:line="260" w:lineRule="auto"/></w:pPr>
          <w:r><w:rPr><w:sz w:val="24"/></w:rPr>${buildTextElement(r.label)}</w:r>
        </w:p>
      </w:tc>
      <w:tc>
        <w:tcPr>
          <w:tcW w:w="${w1}" w:type="dxa"/>
          <w:tcMar><w:top w:w="40" w:type="dxa"/><w:bottom w:w="40" w:type="dxa"/><w:left w:w="40" w:type="dxa"/><w:right w:w="80" w:type="dxa"/></w:tcMar>
        </w:tcPr>
        <w:p>
          <w:pPr><w:jc w:val="left"/><w:spacing w:after="0" w:line="260" w:lineRule="auto"/></w:pPr>
          <w:r><w:rPr><w:sz w:val="24"/><w:b/></w:rPr>${buildTextElement(r.value)}</w:r>
        </w:p>
      </w:tc>
    </w:tr>
  `).join('');

  return `
    <w:tbl>
      <w:tblPr>
        <w:tblW w:w="${tableTotalW}" w:type="dxa"/>
        <w:tblLayout w:type="fixed"/>
        <w:tblInd w:w="567" w:type="dxa"/>
        <w:tblBorders>
          <w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>
        </w:tblBorders>
      </w:tblPr>
      <w:tblGrid><w:gridCol w:w="${w0}"/><w:gridCol w:w="${w1}"/></w:tblGrid>
      ${rowsXml}
    </w:tbl>
    <w:p><w:pPr><w:spacing w:before="60" w:after="60"/></w:pPr></w:p>
  `.trim();
}

/**
 * Menghasilkan OOXML drawing untuk Barcode QR Pengesahan Surat Keluar
 */
export function buildQrDrawingXml(relId = 'rIdQr', widthCm = 2.4, heightCm = 2.4, opts = {}) {
  const wrapMode = String(opts?.wrapMode || 'in_line').toLowerCase();
  const align = opts?.align || 'left';
  const isFloatingOverlay = wrapMode === 'front' || wrapMode === 'behind';
  const reserveAfterTwips = isFloatingOverlay ? Math.max(240, Math.round((Number(heightCm) || 2.4) * 567) - 120) : 40;
  const drawing = buildPictureDrawingXml({
    relId,
    widthCm,
    heightCm,
    docPrId: 99,
    name: 'QR Pengesahan Surat',
    fileName: 'qr.png',
    wrapMode,
    offsetXCm: opts?.offsetXCm || 0,
    offsetYCm: opts?.offsetYCm || 0,
    align
  });
  return `
    <w:p>
      <w:pPr><w:jc w:val="${escapeXml(align)}"/><w:spacing w:before="80" w:after="${reserveAfterTwips}" w:line="240" w:lineRule="auto"/></w:pPr>
      <w:r>${drawing}</w:r>
    </w:p>
  `.trim();
}

/**
 * Menghasilkan OOXML drawing untuk Gambar TTD Digital (Admin Keuangan / Kepala Sekolah)
 */
export function buildSignatureImageDrawingXml(
  relId = 'rIdSigAdmin',
  widthCm = 3.1,
  heightCm = 1.45,
  docPrId = 98,
  fileName = 'ttd_digital.png',
  align = 'center',
  opts = {}
) {
  const wrapMode = String(opts?.wrapMode || 'in_line').toLowerCase();
  const isFloatingOverlay = wrapMode === 'front' || wrapMode === 'behind';
  const reserveAfterTwips = isFloatingOverlay ? Math.max(240, Math.round((Number(heightCm) || 1.45) * 567) - 120) : 40;
  const jcXml = `<w:jc w:val="${escapeXml(align || 'left')}"/>`;
  const drawing = buildPictureDrawingXml({
    relId,
    widthCm: widthCm || 3.1,
    heightCm: heightCm || 1.45,
    docPrId,
    name: fileName,
    fileName,
    wrapMode,
    offsetXCm: opts?.offsetXCm || 0,
    offsetYCm: opts?.offsetYCm || 0,
    align
  });
  return `
    <w:p>
      <w:pPr>${jcXml}<w:spacing w:before="40" w:after="${reserveAfterTwips}" w:line="240" w:lineRule="auto"/></w:pPr>
      <w:r>${drawing}</w:r>
    </w:p>
  `.trim();
}

export function buildAdminSignatureDrawingXml(relId = 'rIdSigAdmin', widthCm = 3.1, heightCm = 1.45) {
  return buildSignatureImageDrawingXml(relId, widthCm, heightCm, 98, 'ttd_admin.png', 'center');
}

/**
 * Menghasilkan OOXML untuk Blok Tanda Tangan Resmi (Dual Kiri Administrasi Keuangan + Kanan Kepsek QR/Digital/Manual).
 */
export function buildLetterSignatureXml(sig, options = {}) {
  const showLeft = Boolean(sig.showLeftAdminSig);
  const showRight = sig.showRightKepsekSig !== false;
  if (!showLeft && !showRight) return '';

  const city = sig.city || 'Garut';
  const date = sig.date || '';
  const title = sig.title || 'Kepala Sekolah';
  const name = sig.name || 'Dian Nurhadian, S.Pd.';
  const rawNip = String(sig.nip ?? '').trim();
  const nip = (!rawNip || rawNip === '-')
    ? 'NIP. -'
    : (/^NIP\b/i.test(rawNip) ? rawNip : `NIP. ${rawNip}`);

  const resolvedQrRelId = options?.qrRelId || (options?.hasQrImage ? 'rIdQr' : '');
  const resolvedRightSigRelId = options?.rightSigRelId || '';
  const useQr = sig.signatureMode === 'qr' && Boolean(resolvedQrRelId);
  const useDigitalRight = !useQr && sig.signatureMode === 'digital' && Boolean(resolvedRightSigRelId);
  const qrCm = Math.max(1.6, Math.min(3.8, Number(sig.qrSizeCm) || 2.4));
  const adminImgW = Math.max(1.8, Math.min(5.0, Number(sig.adminSigWidthCm) || Number(sig.sigImgWidthCm) || 3.1));
  const adminImgH = Number((adminImgW * 0.47).toFixed(2));
  const rightImgW = Math.max(1.8, Math.min(5.0, Number(sig.rightSigWidthCm) || Number(sig.kepsekSigWidthCm) || Number(sig.sigImgWidthCm) || 3.1));
  const rightImgH = Number((rightImgW * 0.47).toFixed(2));

  const qrCaption = sig.qrCaption || 'Disahkan secara elektronik';
  const qrSubCaption = String(sig.qrSubCaption || '').trim();

  const signatureBodyXml = useQr
    ? `
          ${buildQrDrawingXml(resolvedQrRelId, qrCm, qrCm, {
            wrapMode: sig.qrWrapMode || 'in_line',
            offsetXCm: sig.qrOffsetXCm || 0,
            offsetYCm: sig.qrOffsetYCm || 0,
            align: 'left'
          })}
          <w:p>
            <w:pPr><w:jc w:val="left"/><w:spacing w:before="0" w:after="${qrSubCaption ? '10' : '40'}" w:line="200" w:lineRule="auto"/></w:pPr>
            <w:r><w:rPr><w:sz w:val="16"/><w:i/><w:color w:val="166534"/></w:rPr><w:t>${escapeXml(qrCaption)}</w:t></w:r>
          </w:p>
          ${qrSubCaption ? `
          <w:p>
            <w:pPr><w:jc w:val="left"/><w:spacing w:before="0" w:after="40" w:line="200" w:lineRule="auto"/></w:pPr>
            <w:r><w:rPr><w:sz w:val="17"/><w:b/><w:color w:val="166534"/></w:rPr><w:t>${escapeXml(qrSubCaption)}</w:t></w:r>
          </w:p>` : ''}
          <w:p>
            <w:pPr><w:jc w:val="left"/><w:spacing w:before="40" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>
            <w:r>
              <w:rPr><w:sz w:val="24"/><w:b/><w:u w:val="single"/></w:rPr>
              <w:t>${escapeXml(name)}</w:t>
            </w:r>
          </w:p>
    `
    : (useDigitalRight
      ? `
          ${buildSignatureImageDrawingXml(resolvedRightSigRelId, rightImgW, rightImgH, 97, 'ttd_kepsek.png', 'left', {
            wrapMode: sig.kepsekWrapMode || 'in_line',
            offsetXCm: sig.kepsekOffsetXCm || 0,
            offsetYCm: sig.kepsekOffsetYCm || 0
          })}
          <w:p>
            <w:pPr><w:jc w:val="left"/><w:spacing w:before="40" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>
            <w:r>
              <w:rPr><w:sz w:val="24"/><w:b/><w:u w:val="single"/></w:rPr>
              <w:t>${escapeXml(name)}</w:t>
            </w:r>
          </w:p>
      `
      : `
          <w:p>
            <w:pPr><w:jc w:val="left"/><w:spacing w:before="720" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>
            <w:r>
              <w:rPr><w:sz w:val="24"/><w:b/><w:u w:val="single"/></w:rPr>
              <w:t>${escapeXml(name)}</w:t>
            </w:r>
          </w:p>
      `);

  const leftSigRelId = options?.leftSigRelId || '';
  const leftLead = String(sig.leftLead ?? 'Hormat kami').trim();
  const leftTitle = String(sig.leftTitle || 'Bagian Administrasi').trim();
  const leftName = String(sig.leftName || 'Tanti Nurkomalasari, S.Pd').trim();

  const leftCellInnerXml = showLeft
    ? `
      ${leftLead ? `
      <w:p>
        <w:pPr><w:jc w:val="center"/><w:spacing w:before="180" w:after="20" w:line="240" w:lineRule="auto"/></w:pPr>
        <w:r><w:rPr><w:sz w:val="24"/><w:b/></w:rPr><w:t>${escapeXml(leftLead)}</w:t></w:r>
      </w:p>` : ''}
      <w:p>
        <w:pPr><w:jc w:val="center"/><w:spacing w:before="${leftLead ? '0' : '180'}" w:after="20" w:line="240" w:lineRule="auto"/></w:pPr>
        <w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>${escapeXml(leftTitle)}</w:t></w:r>
      </w:p>
      ${leftSigRelId && sig.useAdminSigImage !== false
        ? buildSignatureImageDrawingXml(leftSigRelId, adminImgW, adminImgH, 98, 'ttd_admin.png', 'center', {
            wrapMode: sig.adminWrapMode || 'in_line',
            offsetXCm: sig.adminOffsetXCm || 0,
            offsetYCm: sig.adminOffsetYCm || 0
          })
        : `<w:p><w:pPr><w:jc w:val="center"/><w:spacing w:before="720" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:p>`
      }
      <w:p>
        <w:pPr><w:jc w:val="center"/><w:spacing w:before="40" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>
        <w:r>
          <w:rPr><w:sz w:val="24"/><w:b/><w:u w:val="single"/></w:rPr>
          <w:t>${escapeXml(leftName)}</w:t>
        </w:r>
      </w:p>
    `
    : `<w:p><w:pPr><w:jc w:val="left"/></w:pPr><w:r><w:t></w:t></w:r></w:p>`;

  const rightCellInnerXml = showRight
    ? `
      <w:p>
        <w:pPr><w:jc w:val="left"/><w:spacing w:before="180" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>
        <w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>${escapeXml(city)}, ${escapeXml(date)}</w:t></w:r>
      </w:p>
      <w:p>
        <w:pPr><w:jc w:val="left"/><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>
        <w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>${escapeXml(title)},</w:t></w:r>
      </w:p>
      ${signatureBodyXml}
      ${nip ? `
      <w:p>
        <w:pPr><w:jc w:val="left"/><w:spacing w:after="0" w:line="220" w:lineRule="auto"/></w:pPr>
        <w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>${escapeXml(nip)}</w:t></w:r>
      </w:p>` : ''}
    `
    : `<w:p><w:pPr><w:jc w:val="left"/></w:pPr><w:r><w:t></w:t></w:r></w:p>`;

  const totalTwips = Math.max(7500, Math.round(Number(options?.printableTwips) || 9400));
  const gapPctRaw = Number(sig.sigGapPct);
  const hasExplicitLayout = Number.isFinite(gapPctRaw) || Number.isFinite(Number(sig.leftColPct));

  if (showLeft && showRight) {
    const leftPct = Math.max(28, Math.min(48, Number(sig.leftColPct) || 38));
    const gapPct = Math.max(6, Math.min(28, Number.isFinite(gapPctRaw) ? gapPctRaw : 18));
    const leftColW = Math.round((totalTwips * leftPct) / 100);
    const gapColW = Math.round((totalTwips * gapPct) / 100);
    const rightColW = Math.max(3000, totalTwips - leftColW - gapColW);

    return `
      <w:tbl>
        <w:tblPr>
          <w:tblW w:w="${leftColW + gapColW + rightColW}" w:type="dxa"/>
          <w:tblLayout w:type="fixed"/>
          <w:jc w:val="center"/>
          <w:tblBorders>
            <w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>
          </w:tblBorders>
        </w:tblPr>
        <w:tblGrid><w:gridCol w:w="${leftColW}"/><w:gridCol w:w="${gapColW}"/><w:gridCol w:w="${rightColW}"/></w:tblGrid>
        <w:tr>
          <w:trPr><w:cantSplit/></w:trPr>
          <w:tc>
            <w:tcPr><w:tcW w:w="${leftColW}" w:type="dxa"/></w:tcPr>
            ${leftCellInnerXml}
          </w:tc>
          <w:tc>
            <w:tcPr><w:tcW w:w="${gapColW}" w:type="dxa"/></w:tcPr>
            <w:p><w:pPr><w:jc w:val="left"/></w:pPr><w:r><w:t></w:t></w:r></w:p>
          </w:tc>
          <w:tc>
            <w:tcPr><w:tcW w:w="${rightColW}" w:type="dxa"/></w:tcPr>
            ${rightCellInnerXml}
          </w:tc>
        </w:tr>
      </w:tbl>
    `.trim();
  }

  const singleGapPct = hasExplicitLayout
    ? Math.max(40, Math.min(64, 42 + (Number.isFinite(gapPctRaw) ? gapPctRaw : 16)))
    : 56;
  const leftColW = Math.round((totalTwips * singleGapPct) / 100);
  const rightColW = Math.max(3000, totalTwips - leftColW);

  return `
    <w:tbl>
      <w:tblPr>
        <w:tblW w:w="${leftColW + rightColW}" w:type="dxa"/>
        <w:tblLayout w:type="fixed"/>
        <w:jc w:val="center"/>
        <w:tblBorders>
          <w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>
        </w:tblBorders>
      </w:tblPr>
      <w:tblGrid><w:gridCol w:w="${leftColW}"/><w:gridCol w:w="${rightColW}"/></w:tblGrid>
      <w:tr>
        <w:trPr><w:cantSplit/></w:trPr>
        <w:tc>
          <w:tcPr><w:tcW w:w="${leftColW}" w:type="dxa"/></w:tcPr>
          ${leftCellInnerXml}
        </w:tc>
        <w:tc>
          <w:tcPr><w:tcW w:w="${rightColW}" w:type="dxa"/></w:tcPr>
          ${rightCellInnerXml}
        </w:tc>
      </w:tr>
    </w:tbl>
  `.trim();
}
