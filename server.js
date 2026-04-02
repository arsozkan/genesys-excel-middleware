const express = require('express');
const ExcelJS = require('exceljs');
const PDFDocument = require('pdfkit');
const { v4: uuidv4 } = require('uuid');
const path = require('path');
const fs = require('fs');

const app = express();
app.use(express.json({ limit: '10mb' }));

const TMP_DIR = path.join(__dirname, 'tmp');
if (!fs.existsSync(TMP_DIR)) fs.mkdirSync(TMP_DIR);

const FILE_TTL_MS = parseInt(process.env.FILE_TTL_MINUTES || '10') * 60 * 1000;

function prepareData(data, excludeKeys = [], dateFields = []) {
  return data.map(row => {
    const clean = {};
    for (const [k, v] of Object.entries(row)) {
      if (excludeKeys.includes(k)) continue;
      if (dateFields.includes(k) && typeof v === 'string') {
        const d = new Date(v);
        const pad = n => String(n).padStart(2, '0');
        clean[k] = isNaN(d)
          ? v
          : `${d.getFullYear()}-${pad(d.getMonth()+1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}`;
      } else {
        clean[k] = v;
      }
    }
    return clean;
  });
}

async function generateXlsx(data, columns, filename, sheetName, fileId) {
  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'TAV Excel Service';
  workbook.created = new Date();

  const sheet = workbook.addWorksheet(sheetName);

  sheet.columns = columns && columns.length
    ? columns.map(c => ({ header: c.header, key: c.key, width: c.width || 20 }))
    : Object.keys(data[0]).map(key => ({ header: key, key, width: 20 }));

  const headerRow = sheet.getRow(1);
  headerRow.eachCell(cell => {
    cell.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 11 };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF2F5496' } };
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.border = { bottom: { style: 'thin', color: { argb: 'FFAAAAAA' } } };
  });
  headerRow.height = 22;

  data.forEach((rowData, i) => {
    const row = sheet.addRow(rowData);
    // Uzun text icin wrap
    row.eachCell(cell => {
      cell.alignment = { wrapText: true, vertical: 'middle' };
    });
    if (i % 2 === 1) {
      row.eachCell(cell => {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF2F7FF' } };
      });
    }
  });

  sheet.views = [{ state: 'frozen', ySplit: 1 }];
  sheet.autoFilter = {
    from: { row: 1, column: 1 },
    to:   { row: 1, column: sheet.columns.length }
  };

  const filePath = path.join(TMP_DIR, `${fileId}.xlsx`);
  await workbook.xlsx.writeFile(filePath);
  return filePath;
}

function generatePdf(data, columns, filename, sheetName, fileId) {
  return new Promise((resolve, reject) => {
    const filePath = path.join(TMP_DIR, `${fileId}.pdf`);
    const doc = new PDFDocument({ margin: 40, size: 'A4', layout: 'portrait' });
    const stream = fs.createWriteStream(filePath);

    doc.pipe(stream);

    // Baslik
    doc.fontSize(14).font('Helvetica-Bold')
       .fillColor('#2F5496')
       .text(sheetName, { align: 'center' });
    doc.moveDown(0.3);

    // Tarih
    const now = new Date();
    const pad = n => String(n).padStart(2, '0');
    const dateStr = `${now.getFullYear()}-${pad(now.getMonth()+1)}-${pad(now.getDate())} ${pad(now.getHours())}:${pad(now.getMinutes())}`;
    doc.fontSize(8).font('Helvetica').fillColor('#888888')
       .text(dateStr, { align: 'center' });
    doc.moveDown(0.8);

    const cols = columns && columns.length
      ? columns
      : Object.keys(data[0]).map(key => ({ header: key, key, width: 20 }));

    const pageWidth  = doc.page.width - 80;
    const totalWeight = cols.reduce((s, c) => s + (c.width || 20), 0);
    const colWidths   = cols.map(c => ((c.width || 20) / totalWeight) * pageWidth);

    const FONT_SIZE   = 8;
    const CELL_PAD_X  = 5;
    const CELL_PAD_Y  = 5;
    const MIN_ROW_H   = 20;
    const HEADER_H    = 22;
    const startX      = 40;

    // Satir icin gereken yuksekligi hesapla
    function calcRowHeight(rowData) {
      let maxH = MIN_ROW_H;
      cols.forEach((col, i) => {
        const val = rowData[col.key] !== undefined && rowData[col.key] !== null
          ? String(rowData[col.key]) : '';
        const innerW = colWidths[i] - CELL_PAD_X * 2;
        // Tahmini satir sayisi
        const avgCharW = FONT_SIZE * 0.5;
        const charsPerLine = Math.max(1, Math.floor(innerW / avgCharW));
        const lines = Math.ceil(val.length / charsPerLine) || 1;
        const h = lines * (FONT_SIZE + 3) + CELL_PAD_Y * 2;
        if (h > maxH) maxH = h;
      });
      return maxH;
    }

    let y = doc.y;

    // Header
    doc.rect(startX, y, pageWidth, HEADER_H).fill('#2F5496');
    let x = startX;
    cols.forEach((col, i) => {
      doc.fontSize(9).font('Helvetica-Bold').fillColor('#FFFFFF')
         .text(col.header, x + CELL_PAD_X, y + 6, {
           width: colWidths[i] - CELL_PAD_X * 2,
           lineBreak: false,
           ellipsis: true
         });
      x += colWidths[i];
    });
    y += HEADER_H;

    // Veri satirlari
    data.forEach((row, rowIdx) => {
      const rowH = calcRowHeight(row);

      // Sayfa sonu kontrolu
      if (y + rowH > doc.page.height - 50) {
        doc.addPage();
        y = 40;
        // Yeni sayfada header tekrar
        doc.rect(startX, y, pageWidth, HEADER_H).fill('#2F5496');
        let hx = startX;
        cols.forEach((col, i) => {
          doc.fontSize(9).font('Helvetica-Bold').fillColor('#FFFFFF')
             .text(col.header, hx + CELL_PAD_X, y + 6, {
               width: colWidths[i] - CELL_PAD_X * 2,
               lineBreak: false,
               ellipsis: true
             });
          hx += colWidths[i];
        });
        y += HEADER_H;
      }

      // Zebra arka plan
      if (rowIdx % 2 === 1) {
        doc.rect(startX, y, pageWidth, rowH).fill('#F2F7FF');
      }

      // Satir kenarligi
      doc.rect(startX, y, pageWidth, rowH).stroke('#DDDDDD');

      // Dikey kolon cizgileri
      let lx = startX;
      cols.forEach((col, i) => {
        if (i > 0) {
          doc.moveTo(lx, y).lineTo(lx, y + rowH).stroke('#DDDDDD');
        }
        lx += colWidths[i];
      });

      // Hucre icerikleri — line break aktif, uzun text wrap olur
      x = startX;
      cols.forEach((col, i) => {
        const val = row[col.key] !== undefined && row[col.key] !== null
          ? String(row[col.key]) : '';
        doc.fontSize(FONT_SIZE).font('Helvetica').fillColor('#222222')
           .text(val, x + CELL_PAD_X, y + CELL_PAD_Y, {
             width: colWidths[i] - CELL_PAD_X * 2,
             height: rowH - CELL_PAD_Y * 2,
             lineBreak: true,
             ellipsis: false
           });
        x += colWidths[i];
      });

      y += rowH;
    });

    // Footer
    doc.fontSize(7).fillColor('#AAAAAA')
       .text(`Toplam ${data.length} kayit`, 40, doc.page.height - 35, { align: 'left' });

    doc.end();
    stream.on('finish', () => resolve(filePath));
    stream.on('error', reject);
  });
}

app.post('/generate-excel', async (req, res) => {
  try {
    let { data, columns, filename = 'rapor', sheetName = 'Sayfa1' } = req.body;

    if (typeof data === 'string') {
      try { data = JSON.parse(data); } catch {
        return res.status(400).json({ error: '"data" alani gecerli bir JSON array degil' });
      }
    }

    if (!Array.isArray(data) || data.length === 0) {
      return res.status(400).json({ error: '"data" alani bos veya eksik' });
    }

    const excludeKeys  = req.body.exclude || [];
    const dateFields   = req.body.dateFields || [];
    const cleanData    = prepareData(data, excludeKeys, dateFields);
    const fileId       = uuidv4();
    const safeFilename = filename.replace(/[^a-zA-Z0-9_\-]/g, '_');
    const baseUrl      = process.env.BASE_URL || `http://localhost:${process.env.PORT || 3000}`;

    await Promise.all([
      generateXlsx(cleanData, columns, safeFilename, sheetName, fileId),
      generatePdf(cleanData, columns, safeFilename, sheetName, fileId)
    ]);

    setTimeout(() => {
      fs.unlink(path.join(TMP_DIR, `${fileId}.xlsx`), () => {});
      fs.unlink(path.join(TMP_DIR, `${fileId}.pdf`),  () => {});
    }, FILE_TTL_MS);

    console.log(`[generate] fileId=${fileId} rows=${cleanData.length} ttl=${FILE_TTL_MS / 60000}min`);

    res.json({
      xlsxUrl:   `${baseUrl}/download/${fileId}/${safeFilename}.xlsx`,
      pdfUrl:    `${baseUrl}/download/${fileId}/${safeFilename}.pdf`,
      fileId,
      expiresIn: `${FILE_TTL_MS / 60000} dakika`
    });

  } catch (err) {
    console.error('[generate] error:', err);
    res.status(500).json({ error: err.message });
  }
});

app.get('/download/:fileId/:filename', (req, res) => {
  const { fileId, filename } = req.params;
  const ext      = path.extname(filename).toLowerCase();
  const filePath = path.join(TMP_DIR, `${fileId}${ext}`);

  if (!fs.existsSync(filePath)) {
    return res.status(404).json({ error: 'Dosya bulunamadi veya suresi doldu' });
  }

  const mime = ext === '.pdf'
    ? 'application/pdf'
    : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

  res.setHeader('Content-Disposition', `attachment; filename="${filename}"`);
  res.setHeader('Content-Type', mime);
  res.sendFile(filePath);
});

app.get('/download/:fileId', (req, res) => {
  const filePath = path.join(TMP_DIR, `${req.params.fileId}.xlsx`);
  if (!fs.existsSync(filePath)) {
    return res.status(404).json({ error: 'Dosya bulunamadi veya suresi doldu' });
  }
  const filename = req.query.filename || 'rapor';
  res.setHeader('Content-Disposition', `attachment; filename="${filename}.xlsx"`);
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.sendFile(filePath);
});

app.get('/health', (req, res) => {
  const files = fs.readdirSync(TMP_DIR).length;
  res.json({ status: 'ok', tmpFiles: files, uptime: process.uptime() });
});

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => console.log(`Excel service listening on port ${PORT}`));
