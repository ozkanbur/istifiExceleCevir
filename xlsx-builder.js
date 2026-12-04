// xlsx-builder.js (v2.0)
// - Tüm PDF'leri tek Excel çalışma kitabında birleştirir:
//   * 1. Sekme ("TUM_ISTIFLER"): Tüm kayıtlar birleşik liste + PNG Barkodlar + Genel Toplam
//   * Diğer Sekmeler: Her PDF için ayrı çalışma sayfası (üstte özet bilgi kartı + PNG Barkodlar)
// - Barkodlar font bağımlılığı olmadan numarasız Code 128 PNG olarak hücre içine gömülür.

(function (root) {
  'use strict';

  function xmlEsc(s) {
    return String(s == null ? '' : s)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&apos;');
  }

  // Excel çalışma sayfası adı kuralları (max 31 karakter, yasaklı karakter temizliği, benzersizlik)
  function makeSheetName(rawName, usedNames) {
    let base = String(rawName || 'Istif')
      .replace(/\.pdf$/i, '')
      .replace(/[\\/?*\[\]:]/g, '_')
      .replace(/^'+|'+$/g, '')
      .trim() || 'Istif';

    if (base.length > 31) base = base.slice(0, 31).trim();
    let candidate = base;
    let counter = 2;
    while (usedNames.has(candidate.toLowerCase())) {
      const suffix = ` (${counter++})`;
      candidate = base.slice(0, 31 - suffix.length) + suffix;
    }
    usedNames.add(candidate.toLowerCase());
    return candidate;
  }

  // Metinsiz (displayValue: false) yüksek çözünürlüklü PNG barkod üretici
  function createBarcodeGenerator() {
    const cache = new Map(); // barkod -> { bytes: Uint8Array, mediaIndex: number }
    const mediaList = [];    // [{ index, bytes }]
    const canvas = document.createElement('canvas');

    function getOrCreate(code) {
      const clean = String(code || '').trim();
      if (!clean) return null;
      if (cache.has(clean)) return cache.get(clean);

      JsBarcode(canvas, clean, {
        format: 'CODE128',
        displayValue: false, // Barkod altında yazı OLMASIN
        width: 2,
        height: 54,
        margin: 6,
        background: '#ffffff',
        lineColor: '#000000'
      });

      const dataUrl = canvas.toDataURL('image/png');
      const b64 = dataUrl.split(',')[1];
      const bin = atob(b64);
      const bytes = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);

      const mediaIndex = mediaList.length + 1;
      const entry = { index: mediaIndex, bytes };
      mediaList.push(entry);
      cache.set(clean, entry);
      return entry;
    }

    return { getOrCreate, mediaList };
  }

  // Stiller (styles.xml):
  // 0: Normal
  // 1: Ana Başlık Bandı (Çam Yeşili arka plan, beyaz kalın yazı)
  // 2: Tablo Başlık Satırı (Krem-bej dolgu, koyu yazı, alt-üst kenarlık)
  // 3: Metin Hücresi (Ortalanmış, ince kenarlık)
  // 4: Tam Sayı Hücresi (Sağa yaslı, #,##0)
  // 5: Ondalık Boy Hücresi (Sağa yaslı, 0.00)
  // 6: Hacim Hücresi (Sağa yaslı, 0.000)
  // 7: Barkod Hücresi (Beyaz zemin, ince kenarlık)
  // 8: Toplam Satırı Etiket (Kalın, gri-yeşil dolgu)
  // 9: Toplam Satırı Adet (Kalın, #,##0)
  // 10: Toplam Satırı Hacim (Kalın, 0.000)
  // 11: Üst Bilgi Kartı Etiket (Soluk bej, kalın)
  // 12: Üst Bilgi Kartı Değer (Beyaz, sola yaslı)
  function buildStylesXml() {
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="3">
    <numFmt numFmtId="164" formatCode="#,##0"/>
    <numFmt numFmtId="165" formatCode="0.00"/>
    <numFmt numFmtId="166" formatCode="0.000"/>
  </numFmts>
  <fonts count="4">
    <font><sz val="11"/><color rgb="FF1F2A24"/><name val="Calibri"/></font>
    <font><b/><sz val="13"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FF1C332A"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FF1F2A24"/><name val="Calibri"/></font>
  </fonts>
  <fills count="6">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF2C4A3B"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFEDE7D5"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFE4ECE6"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF7F4EB"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="3">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFD0C8B6"/></left>
      <right style="thin"><color rgb="FFD0C8B6"/></right>
      <top style="thin"><color rgb="FFD0C8B6"/></top>
      <bottom style="thin"><color rgb="FFD0C8B6"/></bottom>
      <diagonal/>
    </border>
    <border>
      <left style="thin"><color rgb="FF2C4A3B"/></left>
      <right style="thin"><color rgb="FF2C4A3B"/></right>
      <top style="medium"><color rgb="FF2C4A3B"/></top>
      <bottom style="double"><color rgb="FF2C4A3B"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="13">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="1"/></xf>
    <xf numFmtId="0" fontId="2" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="165" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="166" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="3" fillId="4" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="164" fontId="3" fillId="4" borderId="2" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="166" fontId="3" fillId="4" borderId="2" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="0" fontId="2" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="1"/></xf>
  </cellXfs>
</styleSheet>`;
  }

  // Drawing XML (bir çalışma sayfasındaki tüm barkod PNG görsellerini hücrelere sabitler)
  function buildDrawingXml(anchors) {
    // anchors: [{ rId, col, row }] (0-tabanlı sütun ve satır indeksleri)
    const items = anchors.map((a, idx) => `
  <xdr:twoCellAnchor editAs="oneCell">
    <xdr:from>
      <xdr:col>${a.col}</xdr:col>
      <xdr:colOff>63500</xdr:colOff>
      <xdr:row>${a.row}</xdr:row>
      <xdr:rowOff>44450</xdr:rowOff>
    </xdr:from>
    <xdr:to>
      <xdr:col>${a.col + 1}</xdr:col>
      <xdr:colOff>-63500</xdr:colOff>
      <xdr:row>${a.row + 1}</xdr:row>
      <xdr:rowOff>-44450</xdr:rowOff>
    </xdr:to>
    <xdr:pic>
      <xdr:nvPicPr>
        <xdr:cNvPr id="${idx + 2}" name="Barkod_${idx + 1}"/>
        <xdr:cNvPicPr><a:picLocks noChangeAspect="0"/></xdr:cNvPicPr>
      </xdr:nvPicPr>
      <xdr:blipFill>
        <a:blip r:embed="${a.rId}"/>
        <a:stretch><a:fillRect/></a:stretch>
      </xdr:blipFill>
      <xdr:spPr>
        <a:xfrm><a:off x="0" y="0"/><a:ext cx="1905000" cy="480000"/></a:xfrm>
        <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
      </xdr:spPr>
    </xdr:pic>
    <xdr:clientData/>
  </xdr:twoCellAnchor>`).join('');

    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
          xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">${items}
</xdr:wsDr>`;
  }

  function buildDrawingRelsXml(relEntries) {
    const rels = relEntries.map(r =>
      `<Relationship Id="${r.rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image${r.mediaIndex}.png"/>`
    ).join('');
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels}</Relationships>`;
  }

  // Tekil İstif Sayfası XML üretimi (A:G sütunları, G sütunu PNG Barkod)
  function buildSingleIstifSheetXml(item, barcodeGen, hasDrawing) {
    const records = item.records;
    const meta = item.meta || {};
    const toplamAdet = records.reduce((s, r) => s + r.adet, 0);
    const toplamHacim = Math.round(records.reduce((s, r) => s + r.hacim, 0) * 1000) / 1000;

    const anchors = [];
    const mediaRelMap = new Map(); // mediaIndex -> rId
    const relEntries = [];

    function registerBarcode(barkod, row0Based, col0Based) {
      const m = barcodeGen.getOrCreate(barkod);
      if (!m) return;
      let rId = mediaRelMap.get(m.index);
      if (!rId) {
        rId = 'rId' + (relEntries.length + 1);
        mediaRelMap.set(m.index, rId);
        relEntries.push({ rId, mediaIndex: m.index });
      }
      anchors.push({ rId, col: col0Based, row: row0Based });
    }

    let rowsXml = '';
    // Satır 1: Başlık Bandı
    rowsXml += `<row r="1" ht="30" customHeight="1">
      <c r="A1" s="1" t="inlineStr"><is><t>ORBİS İSTİF EBAT LİSTESİ — ${xmlEsc(item.fileName)}</t></is></c>
      <c r="B1" s="1"/><c r="C1" s="1"/><c r="D1" s="1"/><c r="E1" s="1"/><c r="F1" s="1"/><c r="G1" s="1"/>
    </row>`;

    // Satır 2: Üst Bilgi Kartı 1
    rowsXml += `<row r="2" ht="22" customHeight="1">
      <c r="A2" s="11" t="inlineStr"><is><t>İstif Tarihi:</t></is></c>
      <c r="B2" s="12" t="inlineStr"><is><t>${xmlEsc(meta.date || '-')}</t></is></c>
      <c r="C2" s="11" t="inlineStr"><is><t>Ağaç / Emval:</t></is></c>
      <c r="D2" s="12" t="inlineStr"><is><t>${xmlEsc([meta.agac, meta.emval].filter(Boolean).join(' / ') || '-')}</t></is></c>
      <c r="E2" s="11" t="inlineStr"><is><t>Toplam Adet:</t></is></c>
      <c r="F2" s="9"><v>${toplamAdet}</v></c>
      <c r="G2" s="10"><v>${toplamHacim}</v></c>
    </row>`;

    // Satır 3: Boş ayırıcı satır
    rowsXml += `<row r="3" ht="8" customHeight="1"/>`;

    // Satır 4: Tablo Başlıkları
    rowsXml += `<row r="4" ht="26" customHeight="1">
      <c r="A4" s="2" t="inlineStr"><is><t>İstif No</t></is></c>
      <c r="B4" s="2" t="inlineStr"><is><t>Barkod No</t></is></c>
      <c r="C4" s="2" t="inlineStr"><is><t>Çap (cm)</t></is></c>
      <c r="D4" s="2" t="inlineStr"><is><t>Boy (m)</t></is></c>
      <c r="E4" s="2" t="inlineStr"><is><t>Adet</t></is></c>
      <c r="F4" s="2" t="inlineStr"><is><t>Hacim (m³)</t></is></c>
      <c r="G4" s="2" t="inlineStr"><is><t>Barkod Görseli</t></is></c>
    </row>`;

    // Satır 5+: Veri satırları (barkod okunabilirliği için yükseklik 46pt)
    const startRow = 5;
    records.forEach((rec, i) => {
      const r = startRow + i;
      registerBarcode(rec.barkod, r - 1, 6); // 6 = G sütunu (0-tabanlı)
      rowsXml += `<row r="${r}" ht="46" customHeight="1">
        <c r="A${r}" s="3" t="inlineStr"><is><t>${xmlEsc(rec.istifNo)}</t></is></c>
        <c r="B${r}" s="3" t="inlineStr"><is><t>${xmlEsc(rec.barkod)}</t></is></c>
        <c r="C${r}" s="4"><v>${rec.cap}</v></c>
        <c r="D${r}" s="5"><v>${rec.boy}</v></c>
        <c r="E${r}" s="4"><v>${rec.adet}</v></c>
        <c r="F${r}" s="6"><v>${rec.hacim}</v></c>
        <c r="G${r}" s="7"/>
      </row>`;
    });

    const endDataRow = startRow + records.length - 1;
    const totalRow = endDataRow + 1;
    rowsXml += `<row r="${totalRow}" ht="26" customHeight="1">
      <c r="A${totalRow}" s="8" t="inlineStr"><is><t>GENEL TOPLAM</t></is></c>
      <c r="B${totalRow}" s="8" t="inlineStr"><is><t>${records.length} Satır</t></is></c>
      <c r="C${totalRow}" s="8"/>
      <c r="D${totalRow}" s="8"/>
      <c r="E${totalRow}" s="9"><f>SUM(E${startRow}:E${endDataRow})</f><v>${toplamAdet}</v></c>
      <c r="F${totalRow}" s="10"><f>SUM(F${startRow}:F${endDataRow})</f><v>${toplamHacim}</v></c>
      <c r="G${totalRow}" s="8"/>
    </row>`;

    const drawingTag = (hasDrawing && anchors.length) ? `<drawing r:id="rId1"/>` : '';

    const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
           xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <dimension ref="A1:G${totalRow}"/>
  <sheetViews><sheetView workbookViewId="0"><pane ySplit="4" topLeftCell="A5" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>
  <sheetFormatPr defaultRowHeight="20"/>
  <cols>
    <col min="1" max="1" width="15" customWidth="1"/>
    <col min="2" max="2" width="18" customWidth="1"/>
    <col min="3" max="3" width="12" customWidth="1"/>
    <col min="4" max="4" width="12" customWidth="1"/>
    <col min="5" max="5" width="12" customWidth="1"/>
    <col min="6" max="6" width="15" customWidth="1"/>
    <col min="7" max="7" width="32" customWidth="1"/>
  </cols>
  <sheetData>${rowsXml}</sheetData>
  <mergeCells count="1">
    <mergeCell ref="A1:G1"/>
  </mergeCells>
  <pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/>
  ${drawingTag}
</worksheet>`;

    return { xml, anchors, relEntries };
  }

  // Tüm PDF'lerin toplandığı Birleşik Özet Sayfası XML üretimi (A:H sütunları, H sütunu PNG Barkod)
  function buildMasterSummarySheetXml(allItems, barcodeGen) {
    const anchors = [];
    const mediaRelMap = new Map();
    const relEntries = [];

    function registerBarcode(barkod, row0Based, col0Based) {
      const m = barcodeGen.getOrCreate(barkod);
      if (!m) return;
      let rId = mediaRelMap.get(m.index);
      if (!rId) {
        rId = 'rId' + (relEntries.length + 1);
        mediaRelMap.set(m.index, rId);
        relEntries.push({ rId, mediaIndex: m.index });
      }
      anchors.push({ rId, col: col0Based, row: row0Based });
    }

    let totalRows = 0;
    let totalAdet = 0;
    let totalHacim = 0;
    allItems.forEach(it => {
      totalRows += it.records.length;
      it.records.forEach(r => {
        totalAdet += r.adet;
        totalHacim += r.hacim;
      });
    });
    totalHacim = Math.round(totalHacim * 1000) / 1000;

    let rowsXml = '';
    rowsXml += `<row r="1" ht="30" customHeight="1">
      <c r="A1" s="1" t="inlineStr"><is><t>TÜM İSTİFLER BİRLEŞİK LİSTE (${allItems.length} PDF · ${totalRows} Satır)</t></is></c>
      <c r="B1" s="1"/><c r="C1" s="1"/><c r="D1" s="1"/><c r="E1" s="1"/><c r="F1" s="1"/><c r="G1" s="1"/><c r="H1" s="1"/>
    </row>`;

    rowsXml += `<row r="2" ht="26" customHeight="1">
      <c r="A2" s="2" t="inlineStr"><is><t>Kaynak PDF</t></is></c>
      <c r="B2" s="2" t="inlineStr"><is><t>İstif No</t></is></c>
      <c r="C2" s="2" t="inlineStr"><is><t>Barkod No</t></is></c>
      <c r="D2" s="2" t="inlineStr"><is><t>Çap (cm)</t></is></c>
      <c r="E2" s="2" t="inlineStr"><is><t>Boy (m)</t></is></c>
      <c r="F2" s="2" t="inlineStr"><is><t>Adet</t></is></c>
      <c r="G2" s="2" t="inlineStr"><is><t>Hacim (m³)</t></is></c>
      <c r="H2" s="2" t="inlineStr"><is><t>Barkod Görseli</t></is></c>
    </row>`;

    let r = 3;
    const startRow = 3;
    allItems.forEach(item => {
      const pdfLabel = item.fileName.replace(/\.pdf$/i, '');
      item.records.forEach(rec => {
        registerBarcode(rec.barkod, r - 1, 7); // 7 = H sütunu
        rowsXml += `<row r="${r}" ht="46" customHeight="1">
          <c r="A${r}" s="12" t="inlineStr"><is><t>${xmlEsc(pdfLabel)}</t></is></c>
          <c r="B${r}" s="3" t="inlineStr"><is><t>${xmlEsc(rec.istifNo)}</t></is></c>
          <c r="C${r}" s="3" t="inlineStr"><is><t>${xmlEsc(rec.barkod)}</t></is></c>
          <c r="D${r}" s="4"><v>${rec.cap}</v></c>
          <c r="E${r}" s="5"><v>${rec.boy}</v></c>
          <c r="F${r}" s="4"><v>${rec.adet}</v></c>
          <c r="G${r}" s="6"><v>${rec.hacim}</v></c>
          <c r="H${r}" s="7"/>
        </row>`;
        r++;
      });
    });

    const endDataRow = r - 1;
    const totalRow = r;
    rowsXml += `<row r="${totalRow}" ht="26" customHeight="1">
      <c r="A${totalRow}" s="8" t="inlineStr"><is><t>GENEL TOPLAM</t></is></c>
      <c r="B${totalRow}" s="8" t="inlineStr"><is><t>${allItems.length} İstif</t></is></c>
      <c r="C${totalRow}" s="8" t="inlineStr"><is><t>${totalRows} Satır</t></is></c>
      <c r="D${totalRow}" s="8"/>
      <c r="E${totalRow}" s="8"/>
      <c r="F${totalRow}" s="9"><f>SUM(F${startRow}:F${endDataRow})</f><v>${totalAdet}</v></c>
      <c r="G${totalRow}" s="10"><f>SUM(G${startRow}:G${endDataRow})</f><v>${totalHacim}</v></c>
      <c r="H${totalRow}" s="8"/>
    </row>`;

    const drawingTag = anchors.length ? `<drawing r:id="rId1"/>` : '';

    const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
           xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <dimension ref="A1:H${totalRow}"/>
  <sheetViews><sheetView tabSelected="1" workbookViewId="0"><pane ySplit="2" topLeftCell="A3" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>
  <sheetFormatPr defaultRowHeight="20"/>
  <cols>
    <col min="1" max="1" width="24" customWidth="1"/>
    <col min="2" max="2" width="15" customWidth="1"/>
    <col min="3" max="3" width="18" customWidth="1"/>
    <col min="4" max="4" width="12" customWidth="1"/>
    <col min="5" max="5" width="12" customWidth="1"/>
    <col min="6" max="6" width="12" customWidth="1"/>
    <col min="7" max="7" width="15" customWidth="1"/>
    <col min="8" max="8" width="32" customWidth="1"/>
  </cols>
  <sheetData>${rowsXml}</sheetData>
  <autoFilter ref="A2:G${endDataRow}"/>
  <mergeCells count="1">
    <mergeCell ref="A1:H1"/>
  </mergeCells>
  <pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/>
  ${drawingTag}
</worksheet>`;

    return { xml, anchors, relEntries };
  }

  // Ana giriş noktası: items = [{ fileName, records, meta }]
  async function buildUnifiedWorkbook(items, onProgress) {
    if (typeof JSZip === 'undefined') throw new Error('JSZip kütüphanesi yüklenemedi.');
    if (typeof JsBarcode === 'undefined') throw new Error('JsBarcode kütüphanesi yüklenemedi.');

    const zip = new JSZip();
    const barcodeGen = createBarcodeGenerator();
    const usedSheetNames = new Set();
    const sheetsMeta = []; // [{ name, sheetIndex, hasDrawing }]

    // 1. Sekme: Tüm PDF'lerin toplandığı birleşik sayfa
    const masterSheetName = makeSheetName('TUM_ISTIFLER', usedSheetNames);
    const masterData = buildMasterSummarySheetXml(items, barcodeGen);
    sheetsMeta.push({ name: masterSheetName, sheetIndex: 1, hasDrawing: masterData.anchors.length > 0 });
    zip.file('xl/worksheets/sheet1.xml', masterData.xml);
    if (masterData.anchors.length > 0) {
      zip.file('xl/worksheets/_rels/sheet1.xml.rels',
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>`);
      zip.file('xl/drawings/drawing1.xml', buildDrawingXml(masterData.anchors));
      zip.file('xl/drawings/_rels/drawing1.xml.rels', buildDrawingRelsXml(masterData.relEntries));
    }

    // 2..N Sekmeler: Her PDF için ayrı çalışma sayfası
    for (let i = 0; i < items.length; i++) {
      const item = items[i];
      const sheetIndex = i + 2;
      const sheetName = makeSheetName(item.fileName, usedSheetNames);
      const sData = buildSingleIstifSheetXml(item, barcodeGen, true);
      const hasDrw = sData.anchors.length > 0;

      sheetsMeta.push({ name: sheetName, sheetIndex, hasDrawing: hasDrw });
      zip.file(`xl/worksheets/sheet${sheetIndex}.xml`, sData.xml);

      if (hasDrw) {
        zip.file(`xl/worksheets/_rels/sheet${sheetIndex}.xml.rels`,
          `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing${sheetIndex}.xml"/></Relationships>`);
        zip.file(`xl/drawings/drawing${sheetIndex}.xml`, buildDrawingXml(sData.anchors));
        zip.file(`xl/drawings/_rels/drawing${sheetIndex}.xml.rels`, buildDrawingRelsXml(sData.relEntries));
      }

      if (onProgress && i % 10 === 0) {
        onProgress(i + 1, items.length);
        await new Promise(r => setTimeout(r, 0));
      }
    }

    // Üretilen tüm benzersiz PNG barkodları xl/media/ altına ekle
    for (const m of barcodeGen.mediaList) {
      zip.file(`xl/media/image${m.index}.png`, m.bytes, { binary: true });
    }

    // [Content_Types].xml
    const sheetOverrides = sheetsMeta.map(s =>
      `<Override PartName="/xl/worksheets/sheet${s.sheetIndex}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`
    ).join('');
    const drawingOverrides = sheetsMeta.filter(s => s.hasDrawing).map(s =>
      `<Override PartName="/xl/drawings/drawing${s.sheetIndex}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`
    ).join('');

    zip.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  ${sheetOverrides}
  ${drawingOverrides}
</Types>`);

    // _rels/.rels
    zip.file('_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`);

    // xl/workbook.xml
    const sheetsXml = sheetsMeta.map(s =>
      `<sheet name="${xmlEsc(s.name)}" sheetId="${s.sheetIndex}" r:id="rId${s.sheetIndex}"/>`
    ).join('');
    zip.file('xl/workbook.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>${sheetsXml}</sheets>
  <calcPr calcId="191029" fullCalcOnLoad="1"/>
</workbook>`);

    // xl/_rels/workbook.xml.rels
    const wbRels = sheetsMeta.map(s =>
      `<Relationship Id="rId${s.sheetIndex}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${s.sheetIndex}.xml"/>`
    ).join('');
    const styleRelId = `rId${sheetsMeta.length + 1}`;
    zip.file('xl/_rels/workbook.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${wbRels}
  <Relationship Id="${styleRelId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`);

    // xl/styles.xml
    zip.file('xl/styles.xml', buildStylesXml());

    const blob = await zip.generateAsync({
      type: 'blob',
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      compression: 'DEFLATE',
      compressionOptions: { level: 6 }
    });

    return {
      blob,
      sheetCount: sheetsMeta.length,
      uniqueBarcodes: barcodeGen.mediaList.length
    };
  }

  root.buildUnifiedWorkbook = buildUnifiedWorkbook;
})(typeof window !== 'undefined' ? window : globalThis);
