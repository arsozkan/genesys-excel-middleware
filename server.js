const express = require('express');
const ExcelJS = require('exceljs');
const { v4: uuidv4 } = require('uuid');
const path = require('path');
const fs = require('fs');

const app = express();
app.use(express.json({ limit: '10mb' }));

const TMP_DIR = path.join(__dirname, 'tmp');
if (!fs.existsSync(TMP_DIR)) fs.mkdirSync(TMP_DIR);

const FILE_TTL_MS = parseInt(process.env.FILE_TTL_MINUTES || '10') * 60 * 1000;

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

    const excludeKeys = req.body.exclude || [];
    const dateFields  = req.body.dateFields || [];

    if (excludeKeys.length || dateFields.length) {
      data = data.map(row => {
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

    const fileId = uuidv4();
    const safeFilename = filename.replace(/[^a-zA-Z0-9_\-]/g, '_');
    const filePath = path.join(TMP_DIR, `${fileId}.xlsx`);
    await workbook.xlsx.writeFile(filePath);

    setTimeout(() => fs.unlink(filePath, () => {}), FILE_TTL_MS);

    const baseUrl = process.env.BASE_URL || `http://localhost:${process.env.PORT || 3000}`;
    const downloadUrl = `${baseUrl}/download/${fileId}/${safeFilename}.xlsx`;

    console.log(`[generate] fileId=${fileId} rows=${data.length} ttl=${FILE_TTL_MS / 60000}min`);

    res.json({ url: downloadUrl, fileId, expiresIn: `${FILE_TTL_MS / 60000} dakika` });

  } catch (err) {
    console.error('[generate] error:', err);
    res.status(500).json({ error: err.message });
  }
});

// Genesys MakeFileFromUrl icin URL .xlsx ile bitmeli
app.get('/download/:fileId/:filename', (req, res) => {
  const filePath = path.join(TMP_DIR, `${req.params.fileId}.xlsx`);
  if (!fs.existsSync(filePath)) {
    return res.status(404).json({ error: 'Dosya bulunamadi veya suresi doldu' });
  }
  res.setHeader('Content-Disposition', `attachment; filename="${req.params.filename}"`);
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.sendFile(filePath);
});

// Geriye donuk uyumluluk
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
