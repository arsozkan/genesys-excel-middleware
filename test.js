const BASE_URL = process.argv[2] || 'http://localhost:3000';

const testData = {
  filename: 'talepler',
  sheetName: 'Talepler',
  columns: [
    { header: 'Request No',  key: 'id',         width: 14 },
    { header: 'Durum',       key: 'status',      width: 16 },
    { header: 'Kategori',    key: 'category',    width: 14 },
    { header: 'Konu',        key: 'subject',     width: 45 },
    { header: 'Guncelleme',  key: 'updated_at',  width: 18 }
  ],
  exclude: ['nodeID'],
  dateFields: ['updated_at'],
  data: [
    { id: 12615604, status: 'assigned', category: 'rfi', subject: 'Email not working since last night', updated_at: '2026-03-25T14:48:14+03:00', nodeID: 'NG1lLnFhL1JlcS8xMjYxNTYwNA' },
    { id: 12615659, status: 'assigned', category: 'rfi', subject: 'Access issue with OutSystems platform', updated_at: '2026-03-25T15:13:18+03:00', nodeID: 'NG1lLnFhL1JlcS8xMjYxNTY1OQ' },
    { id: 12615669, status: 'assigned', category: 'rfi', subject: 'Access issue with Outsystems', updated_at: '2026-03-25T15:18:02+03:00', nodeID: 'NG1lLnFhL1JlcS8xMjYxNTY2OQ' }
  ]
};

async function main() {
  console.log(`\nBaglanıyor: ${BASE_URL}\n`);

  // Health
  try {
    const h = await fetch(`${BASE_URL}/health`);
    const hj = await h.json();
    console.log('Health:', hj);
  } catch (e) {
    console.error('Health check basarisiz:', e.message);
    process.exit(1);
  }

  // Generate
  console.log('\nXLSX + PDF uretiliyor...');
  let result;
  try {
    const r = await fetch(`${BASE_URL}/generate-excel`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(testData)
    });
    result = await r.json();
    if (!r.ok) throw new Error(result.error);
    console.log('Basarili:', result);
  } catch (e) {
    console.error('generate-excel basarisiz:', e.message);
    process.exit(1);
  }

  // XLSX indir
  console.log('\nXLSX indiriliyor...');
  try {
    const d = await fetch(result.xlsxUrl);
    if (!d.ok) throw new Error(`HTTP ${d.status}`);
    const buf = await d.arrayBuffer();
    console.log(`XLSX OK — ${(buf.byteLength / 1024).toFixed(1)} KB`);
  } catch (e) {
    console.error('XLSX indirme basarisiz:', e.message);
  }

  // PDF indir
  console.log('\nPDF indiriliyor...');
  try {
    const d = await fetch(result.pdfUrl);
    if (!d.ok) throw new Error(`HTTP ${d.status}`);
    const buf = await d.arrayBuffer();
    console.log(`PDF OK — ${(buf.byteLength / 1024).toFixed(1)} KB`);
  } catch (e) {
    console.error('PDF indirme basarisiz:', e.message);
  }

  console.log('\nTum testler tamamlandi.\n');
}

main();
