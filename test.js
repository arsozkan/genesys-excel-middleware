// test.js — Lokal veya Railway'e karşı test çalıştır
// Kullanım: node test.js [BASE_URL]
// Örnek:    node test.js https://tav-excel-service.railway.app

const BASE_URL = process.argv[2] || 'http://localhost:3000';

const testData = {
  filename: 'talepler',
  sheetName: 'Talepler',
  columns: [
    { header: 'Request No',  key: 'id',         width: 14 },
    { header: 'Durum',       key: 'status',      width: 16 },
    { header: 'Kategori',    key: 'category',    width: 14 },
    { header: 'Konu',        key: 'subject',     width: 45 },
    { header: 'Güncelleme',  key: 'updated_at',  width: 18 }
  ],
  exclude: ['nodeID'],
  dateFields: ['updated_at'],
  data: [
    {
      id: 12615604,
      status: 'assigned',
      category: 'rfi',
      subject: 'Email not working since last night',
      updated_at: '2026-03-25T14:48:14+03:00',
      nodeID: 'NG1lLnFhL1JlcS8xMjYxNTYwNA'
    },
    {
      id: 12615659,
      status: 'assigned',
      category: 'rfi',
      subject: 'Access issue with OutSystems platform',
      updated_at: '2026-03-25T15:13:18+03:00',
      nodeID: 'NG1lLnFhL1JlcS8xMjYxNTY1OQ'
    },
    {
      id: 12615669,
      status: 'assigned',
      category: 'rfi',
      subject: 'Access issue with Outsystems',
      updated_at: '2026-03-25T15:18:02+03:00',
      nodeID: 'NG1lLnFhL1JlcS8xMjYxNTY2OQ'
    }
  ]
};

async function main() {
  console.log(`\n🔗 Bağlanıyor: ${BASE_URL}\n`);

  // 1. Health check
  try {
    const h = await fetch(`${BASE_URL}/health`);
    const hj = await h.json();
    console.log('✅ Health:', hj);
  } catch (e) {
    console.error('❌ Health check başarısız:', e.message);
    process.exit(1);
  }

  // 2. Excel üret
  console.log('\n📊 Excel üretiliyor...');
  let downloadUrl;
  try {
    const r = await fetch(`${BASE_URL}/generate-excel`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(testData)
    });
    const j = await r.json();
    if (!r.ok) throw new Error(j.error);
    console.log('✅ Başarılı:', j);
    downloadUrl = j.url;
  } catch (e) {
    console.error('❌ generate-excel başarısız:', e.message);
    process.exit(1);
  }

  // 3. İndir ve boyut kontrol et
  console.log('\n📥 Dosya indiriliyor...');
  try {
    const d = await fetch(downloadUrl);
    if (!d.ok) throw new Error(`HTTP ${d.status}`);
    const buf = await d.arrayBuffer();
    console.log(`✅ İndirme başarılı — boyut: ${(buf.byteLength / 1024).toFixed(1)} KB`);
  } catch (e) {
    console.error('❌ İndirme başarısız:', e.message);
  }

  // 4. Genesys string payload testi (data string olarak gelirse)
  console.log('\n🔁 String payload testi (Genesys senaryosu)...');
  try {
    const r = await fetch(`${BASE_URL}/generate-excel`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ ...testData, data: JSON.stringify(testData.data) })
    });
    const j = await r.json();
    if (!r.ok) throw new Error(j.error);
    console.log('✅ String payload da çalışıyor:', j.url);
  } catch (e) {
    console.error('❌ String payload testi başarısız:', e.message);
  }

  console.log('\n🎉 Tüm testler tamamlandı.\n');
}

main();
