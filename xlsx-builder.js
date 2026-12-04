// xlsx-builder.js (v2.4) — ExcelJS tabanlı tam uyumlu .xlsx ve PNG barkod üretici
(function (root) {
  'use strict';

  function makeSheetName(rawName, usedNames) {
    let base = String(rawName || 'Istif')
      .replace(/\.pdf$/i, '')
      .replace(/\s*\/\s*/g, '-')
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

  function createBarcodeManager(workbook) {
    const cache = new Map();
    const canvas = document.createElement('canvas');

    function getImageId(code) {
      const clean = String(code || '').trim();
      if (!clean) return null;
      if (cache.has(clean)) return cache.get(clean);

      JsBarcode(canvas, clean, {
        format: 'CODE128',
        displayValue: false,
        width: 2,
        height: 48,
        margin: 4,
        background: '#ffffff',
        lineColor: '#000000'
      });

      const base64 = canvas.toDataURL('image/png');
      const imageId = workbook.addImage({
        base64: base64,
        extension: 'png'
      });
      cache.set(clean, imageId);
      return imageId;
    }

    return {
      getImageId,
      get count() { return cache.size; }
    };
  }

  const thinBorder = {
    top: { style: 'thin', color: { argb: 'FFD0C8B6' } },
    left: { style: 'thin', color: { argb: 'FFD0C8B6' } },
    bottom: { style: 'thin', color: { argb: 'FFD0C8B6' } },
    right: { style: 'thin', color: { argb: 'FFD0C8B6' } }
  };

  const totalBorder = {
    top: { style: 'medium', color: { argb: 'FF2C4A3B' } },
    left: { style: 'thin', color: { argb: 'FF2C4A3B' } },
    bottom: { style: 'double', color: { argb: 'FF2C4A3B' } },
    right: { style: 'thin', color: { argb: 'FF2C4A3B' } }
  };

  function addMasterSummarySheet(workbook, sheetName, allItems, barcodeMgr) {
    const ws = workbook.addWorksheet(sheetName, {
      views: [{ state: 'frozen', ySplit: 2 }]
    });

    ws.columns = [
      { width: 28 },
      { width: 15 },
      { width: 18 },
      { width: 12 },
      { width: 12 },
      { width: 12 },
      { width: 15 },
      { width: 32 }
    ];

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

    // Satır 1: Başlık
    const r1 = ws.getRow(1);
    r1.height = 30;
    ws.mergeCells('A1:H1');
    const cA1 = ws.getCell('A1');
    cA1.value = `TÜM İSTİFLER BİRLEŞİK LİSTE (${allItems.length} İstif · ${totalRows} Satır)`;
    cA1.font = { name: 'Calibri', size: 13, bold: true, color: { argb: 'FFFFFFFF' } };
    cA1.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF2C4A3B' } };
    cA1.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };

    // Satır 2: Tablo Başlıkları
    const headers = ['Cinsi - Nevi', 'İstif No', 'Barkod No', 'Çap (cm)', 'Boy (m)', 'Adet', 'Hacim (m³)', 'Barkod Görseli'];
    const r2 = ws.getRow(2);
    r2.height = 26;
    headers.forEach((h, i) => {
      const cell = r2.getCell(i + 1);
      cell.value = h;
      cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF1C332A' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEDE7D5' } };
      cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
      cell.border = thinBorder;
    });

    // Veri satırları
    let rowIdx = 3;
    const startDataRow = 3;
    allItems.forEach(item => {
      const cinsiLabel = (item.meta && item.meta.cinsiNevi) || item.fileName.replace(/\.pdf$/i, '');
      item.records.forEach(rec => {
        const row = ws.getRow(rowIdx);
        row.height = 46;

        row.getCell(1).value = cinsiLabel;
        row.getCell(1).alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };

        row.getCell(2).value = rec.istifNo;
        row.getCell(2).alignment = { vertical: 'middle', horizontal: 'center' };

        row.getCell(3).value = rec.barkod;
        row.getCell(3).alignment = { vertical: 'middle', horizontal: 'center' };

        row.getCell(4).value = rec.cap;
        row.getCell(4).numFmt = '#,##0';
        row.getCell(4).alignment = { vertical: 'middle', horizontal: 'right' };

        row.getCell(5).value = rec.boy;
        row.getCell(5).numFmt = '0.00';
        row.getCell(5).alignment = { vertical: 'middle', horizontal: 'right' };

        row.getCell(6).value = rec.adet;
        row.getCell(6).numFmt = '#,##0';
        row.getCell(6).alignment = { vertical: 'middle', horizontal: 'right' };

        row.getCell(7).value = rec.hacim;
        row.getCell(7).numFmt = '0.000';
        row.getCell(7).alignment = { vertical: 'middle', horizontal: 'right' };

        for (let col = 1; col <= 8; col++) {
          const cell = row.getCell(col);
          cell.font = { name: 'Calibri', size: 11, color: { argb: 'FF1F2A24' } };
          cell.border = thinBorder;
        }

        const imgId = barcodeMgr.getImageId(rec.barkod);
        if (imgId !== null) {
          ws.addImage(imgId, {
            tl: { col: 7.05, row: rowIdx - 1 + 0.1 },
            ext: { width: 195, height: 48 }
          });
        }

        rowIdx++;
      });
    });

    const endDataRow = rowIdx - 1;
    if (endDataRow >= startDataRow) {
      ws.autoFilter = `A2:G${endDataRow}`;
    }

    // Genel Toplam Satırı
    const totRow = ws.getRow(rowIdx);
    totRow.height = 26;
    totRow.getCell(1).value = 'GENEL TOPLAM';
    totRow.getCell(2).value = `${allItems.length} İstif`;
    totRow.getCell(3).value = `${totalRows} Satır`;
    totRow.getCell(6).value = { formula: `SUM(F${startDataRow}:F${endDataRow})`, result: totalAdet };
    totRow.getCell(6).numFmt = '#,##0';
    totRow.getCell(7).value = { formula: `SUM(G${startDataRow}:G${endDataRow})`, result: totalHacim };
    totRow.getCell(7).numFmt = '0.000';

    for (let col = 1; col <= 8; col++) {
      const cell = totRow.getCell(col);
      cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF1F2A24' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE4ECE6' } };
      cell.border = totalBorder;
      cell.alignment = { vertical: 'middle', horizontal: col >= 6 ? 'right' : 'center' };
    }
  }

  function addSingleIstifSheet(workbook, sheetName, item, barcodeMgr) {
    const ws = workbook.addWorksheet(sheetName, {
      views: [{ state: 'frozen', ySplit: 4 }]
    });

    ws.columns = [
      { width: 15 },
      { width: 18 },
      { width: 12 },
      { width: 12 },
      { width: 12 },
      { width: 15 },
      { width: 32 }
    ];

    const records = item.records;
    const meta = item.meta || {};
    const toplamAdet = records.reduce((s, r) => s + r.adet, 0);
    const toplamHacim = Math.round(records.reduce((s, r) => s + r.hacim, 0) * 1000) / 1000;
    const bannerTitle = meta.cinsiNevi || item.fileName.replace(/\.pdf$/i, '');

    // Satır 1: Birleştirilmiş "Cinsi - Nevi" Başlığı
    const r1 = ws.getRow(1);
    r1.height = 30;
    ws.mergeCells('A1:G1');
    const cA1 = ws.getCell('A1');
    cA1.value = bannerTitle;
    cA1.font = { name: 'Calibri', size: 13, bold: true, color: { argb: 'FFFFFFFF' } };
    cA1.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF2C4A3B' } };
    cA1.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };

    // Satır 2: İstif Tarihi ve Toplamlar (C2 ve D2 boş bırakıldı)
    const r2 = ws.getRow(2);
    r2.height = 22;

    r2.getCell(1).value = 'İstif Tarihi:';
    r2.getCell(1).font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF1C332A' } };
    r2.getCell(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF7F4EB' } };
    r2.getCell(1).alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
    r2.getCell(1).border = thinBorder;

    r2.getCell(2).value = meta.date || '-';
    r2.getCell(2).font = { name: 'Calibri', size: 11, color: { argb: 'FF1F2A24' } };
    r2.getCell(2).alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
    r2.getCell(2).border = thinBorder;

    r2.getCell(5).value = 'Toplam Adet:';
    r2.getCell(5).font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF1C332A' } };
    r2.getCell(5).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF7F4EB' } };
    r2.getCell(5).alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
    r2.getCell(5).border = thinBorder;

    r2.getCell(6).value = toplamAdet;
    r2.getCell(6).numFmt = '#,##0';
    r2.getCell(6).font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF1F2A24' } };
    r2.getCell(6).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE4ECE6' } };
    r2.getCell(6).alignment = { vertical: 'middle', horizontal: 'right' };
    r2.getCell(6).border = thinBorder;

    r2.getCell(7).value = toplamHacim;
    r2.getCell(7).numFmt = '0.000';
    r2.getCell(7).font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF1F2A24' } };
    r2.getCell(7).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE4ECE6' } };
    r2.getCell(7).alignment = { vertical: 'middle', horizontal: 'right' };
    r2.getCell(7).border = thinBorder;

    // Satır 3: Boş ayırıcı
    ws.getRow(3).height = 8;

    // Satır 4: Tablo Başlıkları
    const headers = ['İstif No', 'Barkod No', 'Çap (cm)', 'Boy (m)', 'Adet', 'Hacim (m³)', 'Barkod Görseli'];
    const r4 = ws.getRow(4);
    r4.height = 26;
    headers.forEach((h, i) => {
      const cell = r4.getCell(i + 1);
      cell.value = h;
      cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF1C332A' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEDE7D5' } };
      cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
      cell.border = thinBorder;
    });

    // Satır 5+: Veri satırları (A5 ilk satırın İstif No değerini içerir)
    let rowIdx = 5;
    const startDataRow = 5;
    records.forEach(rec => {
      const row = ws.getRow(rowIdx);
      row.height = 46;

      row.getCell(1).value = rec.istifNo;
      row.getCell(1).alignment = { vertical: 'middle', horizontal: 'center' };

      row.getCell(2).value = rec.barkod;
      row.getCell(2).alignment = { vertical: 'middle', horizontal: 'center' };

      row.getCell(3).value = rec.cap;
      row.getCell(3).numFmt = '#,##0';
      row.getCell(3).alignment = { vertical: 'middle', horizontal: 'right' };

      row.getCell(4).value = rec.boy;
      row.getCell(4).numFmt = '0.00';
      row.getCell(4).alignment = { vertical: 'middle', horizontal: 'right' };

      row.getCell(5).value = rec.adet;
      row.getCell(5).numFmt = '#,##0';
      row.getCell(5).alignment = { vertical: 'middle', horizontal: 'right' };

      row.getCell(6).value = rec.hacim;
      row.getCell(6).numFmt = '0.000';
      row.getCell(6).alignment = { vertical: 'middle', horizontal: 'right' };

      for (let col = 1; col <= 7; col++) {
        const cell = row.getCell(col);
        cell.font = { name: 'Calibri', size: 11, color: { argb: 'FF1F2A24' } };
        cell.border = thinBorder;
      }

      const imgId = barcodeMgr.getImageId(rec.barkod);
      if (imgId !== null) {
        ws.addImage(imgId, {
          tl: { col: 6.05, row: rowIdx - 1 + 0.1 },
          ext: { width: 195, height: 48 }
        });
      }

      rowIdx++;
    });

    const endDataRow = rowIdx - 1;
    const totRow = ws.getRow(rowIdx);
    totRow.height = 26;
    totRow.getCell(1).value = 'GENEL TOPLAM';
    totRow.getCell(2).value = `${records.length} Satır`;
    totRow.getCell(5).value = { formula: `SUM(E${startDataRow}:E${endDataRow})`, result: toplamAdet };
    totRow.getCell(5).numFmt = '#,##0';
    totRow.getCell(6).value = { formula: `SUM(F${startDataRow}:F${endDataRow})`, result: toplamHacim };
    totRow.getCell(6).numFmt = '0.000';

    for (let col = 1; col <= 7; col++) {
      const cell = totRow.getCell(col);
      cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF1F2A24' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE4ECE6' } };
      cell.border = totalBorder;
      cell.alignment = { vertical: 'middle', horizontal: col >= 5 ? 'right' : 'center' };
    }
  }

  async function buildUnifiedWorkbook(items, onProgress) {
    if (typeof ExcelJS === 'undefined') throw new Error('ExcelJS kütüphanesi yüklenemedi.');
    if (typeof JsBarcode === 'undefined') throw new Error('JsBarcode kütüphanesi yüklenemedi.');

    const workbook = new ExcelJS.Workbook();
    workbook.creator = 'İstif Ebat Listesi Dönüştürücü';
    workbook.created = new Date();

    const barcodeMgr = createBarcodeManager(workbook);
    const usedSheetNames = new Set();

    // 1. Sekme: Tüm PDF'lerin birleşik listesi
    const masterSheetName = makeSheetName('TUM_ISTIFLER', usedSheetNames);
    addMasterSummarySheet(workbook, masterSheetName, items, barcodeMgr);

    // 2..N Sekmeler: Sayfa adı A5 hücresindeki İstif No değerinden alınır
    for (let i = 0; i < items.length; i++) {
      const item = items[i];
      const a5Value = (item.records[0] && item.records[0].istifNo) || item.fileName;
      const sheetName = makeSheetName(a5Value, usedSheetNames);
      addSingleIstifSheet(workbook, sheetName, item, barcodeMgr);

      if (onProgress && i % 10 === 0) {
        onProgress(i + 1, items.length);
        await new Promise(r => setTimeout(r, 0));
      }
    }

    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    });

    return {
      blob,
      sheetCount: workbook.worksheets.length,
      uniqueBarcodes: barcodeMgr.count
    };
  }

  root.buildUnifiedWorkbook = buildUnifiedWorkbook;
})(typeof window !== 'undefined' ? window : globalThis);
