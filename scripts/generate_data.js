/**
 * Generator Dataset Kotor & Dataset Bersih (Excel-Ready dengan Kolom Terpisah & Tanpa "_")
 */
const fs = require('fs');
const path = require('path');

function createRNG(seed = 20261106) {
    return function() {
        let t = seed += 0x6D2B79F5;
        t = Math.imul(t ^ t >>> 15, t | 1);
        t ^= t + Math.imul(t ^ t >>> 7, t | 61);
        return ((t ^ t >>> 14) >>> 0) / 4294967296;
    };
}

const rng = createRNG(42);
const randInt = (min, max) => Math.floor(rng() * (max - min + 1)) + min;
const randChoice = arr => arr[Math.floor(rng() * arr.length)];

const TOTAL_UNIQUE_ROWS = 535;
const DUPLICATE_ROWS_COUNT = 25; // Total initial rows = 560

const metodePembayaranVariants = [
    'TUNAI', 'tunai', 'Tunai', '  tunai ', 'TUNAI ',
    'TRANSFER', 'transfer', 'Transfer', ' transfer ',
    'E-WALLET', 'e-wallet', 'E-Wallet', 'e-Wallet',
    'KREDIT', 'kredit', 'Kredit'
];

const kategoriVariants = [
    'ELEKTRONIK', 'elektronik', 'Elektronik',
    'FASHION', 'fashion', 'Fashion',
    'KEBUTUHAN RUMAH', 'kebutuhan rumah', 'Kebutuhan Rumah',
    'KESEHATAN', 'kesehatan', 'Kesehatan'
];

const statusMemberVariants = [
    'REGULER', 'reguler', 'Reguler',
    'SILVER', 'silver', 'Silver',
    'GOLD', 'gold', 'Gold',
    'PLATINUM', 'platinum', 'Platinum'
];

const kasirNames = ['Budi S.', 'Siti A.', 'Andi P.', 'Dewi L.', 'Rudi H.', 'Maya K.'];
const catatanList = ['Transaksi normal', 'Promo akhir pekan', 'Pelanggan lama', 'Diskon voucher', 'Pembelian grosir', '-'];

const baseRows = [];
for (let i = 1; i <= TOTAL_UNIQUE_ROWS; i++) {
    const idTransaksi = `TRX-${String(10000 + i)}`;
    const tanggal = `2026-${String(randInt(1, 10)).padStart(2, '0')}-${String(randInt(1, 28)).padStart(2, '0')}`;
    const namaKasir = randChoice(kasirNames);
    const lotNumber = `LOT-${randInt(100, 999)}-${randChoice(['A', 'B', 'C'])}`;
    const usia = randInt(19, 64);
    const kategori = randChoice(kategoriVariants);
    const metode = randChoice(metodePembayaranVariants);
    const statusMember = randChoice(statusMemberVariants);
    const jumlahBarang = randInt(1, 10);

    const baseHargaIdr = randInt(20, 900) * 5000;
    const pendapatanJuta = Number((randInt(30, 320) / 10).toFixed(1));

    const unitRoll = rng();
    let satuanHarga = 'IDR';
    let nilaiHargaTertulis = baseHargaIdr;

    if (unitRoll < 0.25) {
        satuanHarga = 'JUTA IDR';
        nilaiHargaTertulis = Number((baseHargaIdr / 1000000).toFixed(3));
    } else if (unitRoll < 0.50) {
        satuanHarga = 'RIBU IDR';
        nilaiHargaTertulis = Number((baseHargaIdr / 1000).toFixed(0));
    } else if (unitRoll < 0.65) {
        satuanHarga = 'USD';
        nilaiHargaTertulis = Number((baseHargaIdr / 16000).toFixed(2));
    } else {
        satuanHarga = 'IDR';
        nilaiHargaTertulis = baseHargaIdr;
    }

    const skorLoyalitas = Number((rng() * 80 + 20).toFixed(1));
    const catatanInternal = randChoice(catatanList);

    baseRows.push({
        'ID Transaksi': idTransaksi,
        'Tanggal Transaksi': tanggal,
        'Nama Kasir': namaKasir,
        'Lot Number': lotNumber,
        'Usia Pembeli': usia,
        'Kategori Produk': kategori,
        'Metode Pembayaran': metode,
        'Status Member': statusMember,
        'Jumlah Barang': jumlahBarang,
        'Satuan Harga': satuanHarga,
        'Harga Satuan': nilaiHargaTertulis,
        'Pendapatan Juta': pendapatanJuta,
        'Skor Loyalitas': skorLoyalitas,
        'Catatan Internal': catatanInternal
    });
}

// 1. Kolom Lot Number menumpuk NaN (~81.3%)
for (let i = 0; i < TOTAL_UNIQUE_ROWS; i++) {
    if (i < 435) baseRows[i]['Lot Number'] = '';
}

// 2. Baris NaN minor (< 10 baris)
const minorNanMetodeIdx = [11, 47, 123, 233, 411];
const minorNanUsiaIdx = [77, 193, 353];
minorNanMetodeIdx.forEach(idx => { baseRows[idx]['Metode Pembayaran'] = ''; });
minorNanUsiaIdx.forEach(idx => { baseRows[idx]['Usia Pembeli'] = ''; });

// 3. Imputasi NaN (~20%)
const minorSet = new Set([...minorNanMetodeIdx, ...minorNanUsiaIdx]);
let countPendapatanNan = 0;
let countSkorNan = 0;
for (let i = 0; i < TOTAL_UNIQUE_ROWS; i++) {
    if (minorSet.has(i)) continue;
    if (i % 5 === 0 && countPendapatanNan < 105) {
        baseRows[i]['Pendapatan Juta'] = '';
        countPendapatanNan++;
    }
    if ((i + 2) % 5 === 0 && countSkorNan < 100) {
        baseRows[i]['Skor Loyalitas'] = '';
        countSkorNan++;
    }
}

// 4. Tambahkan 25 baris duplikat persis
const allRows = [...baseRows];
let dupAdded = 0;
for (let i = 1; i < TOTAL_UNIQUE_ROWS && dupAdded < DUPLICATE_ROWS_COUNT; i += 17) {
    if (!minorSet.has(i)) {
        allRows.push({ ...baseRows[i] });
        dupAdded++;
    }
}

const rawHeaders = [
    'ID Transaksi',
    'Tanggal Transaksi',
    'Nama Kasir',
    'Lot Number',
    'Usia Pembeli',
    'Kategori Produk',
    'Metode Pembayaran',
    'Status Member',
    'Jumlah Barang',
    'Satuan Harga',
    'Harga Satuan',
    'Pendapatan Juta',
    'Skor Loyalitas',
    'Catatan Internal'
];

// Simpan dataset_kotor.csv menggunakan titik koma (;) agar jika dibuka di Excel Indonesia juga terpisah per kolom,
// dan parser aplikasi tetap mendukung ; maupun , secara otomatis.
const rootDir = path.resolve(__dirname, '..');
const dataDir = path.join(rootDir, 'data');
const jsDir = path.join(rootDir, 'assets', 'js');

const dirtyCsvLines = [rawHeaders.join(';')];
for (const r of allRows) {
    dirtyCsvLines.push(rawHeaders.map(h => r[h] === undefined || r[h] === null ? '' : String(r[h])).join(';'));
}
const dirtyCsvContent = '\uFEFF' + dirtyCsvLines.join('\r\n');
fs.writeFileSync(path.join(dataDir, 'dataset_kotor.csv'), dirtyCsvContent, 'utf8');
fs.writeFileSync(path.join(jsDir, 'dataset_embedded.js'), 'window.DEFAULT_DIRTY_CSV = ' + JSON.stringify(dirtyCsvLines.join('\n')) + ';\n', 'utf8');

// Eksekusi Pipeline untuk menghasilkan dataset_bersih.csv & dataset_bersih.xls
const seen = new Set();
const step3Rows = [];
for (const r of allRows) {
    const key = rawHeaders.map(h => String(r[h])).join('|');
    if (!seen.has(key)) {
        seen.add(key);
        step3Rows.push({ ...r });
    }
}

const step4Rows = step3Rows.filter(r => r['Metode Pembayaran'] !== '' && r['Usia Pembeli'] !== '').map(r => {
    const copy = { ...r };
    delete copy['Lot Number'];
    return copy;
});

function calcMedian(arr) {
    const sorted = [...arr].sort((a, b) => a - b);
    const mid = Math.floor(sorted.length / 2);
    return sorted.length % 2 !== 0 ? sorted[mid] : Number(((sorted[mid - 1] + sorted[mid]) / 2).toFixed(2));
}
function calcMean(arr) {
    return Number((arr.reduce((a, b) => a + b, 0) / arr.length).toFixed(1));
}

const validPendapatan = step4Rows.filter(r => r['Pendapatan Juta'] !== '').map(r => Number(r['Pendapatan Juta']));
const validSkor = step4Rows.filter(r => r['Skor Loyalitas'] !== '').map(r => Number(r['Skor Loyalitas']));
const medianPendapatan = calcMedian(validPendapatan);
const meanSkor = calcMean(validSkor);

step4Rows.forEach(r => {
    r['Usia Pembeli'] = Number(r['Usia Pembeli']);
    r['Jumlah Barang'] = Number(r['Jumlah Barang']);
    r['Harga Satuan'] = Number(r['Harga Satuan']);
    r['Pendapatan Juta'] = r['Pendapatan Juta'] === '' ? medianPendapatan : Number(r['Pendapatan Juta']);
    r['Skor Loyalitas'] = r['Skor Loyalitas'] === '' ? meanSkor : Number(r['Skor Loyalitas']);
});

const step5Rows = step4Rows.map(r => {
    const copy = { ...r };
    copy['Kategori Produk'] = String(copy['Kategori Produk']).trim().toUpperCase();
    copy['Metode Pembayaran'] = String(copy['Metode Pembayaran']).trim().toUpperCase();
    copy['Status Member'] = String(copy['Status Member']).trim().toUpperCase();

    let factor = 1;
    const unit = String(copy['Satuan Harga']).trim().toUpperCase();
    if (unit.includes('JUTA')) factor = 1000000;
    else if (unit.includes('RIBU')) factor = 1000;
    else if (unit.includes('USD')) factor = 16000;

    copy['Harga Satuan IDR'] = Math.round(copy['Harga Satuan'] * factor);
    copy['Total Belanja IDR'] = copy['Harga Satuan IDR'] * copy['Jumlah Barang'];
    copy['Pendapatan Bulanan IDR'] = Math.round(copy['Pendapatan Juta'] * 1000000);
    return copy;
});

const belanjaList = step5Rows.map(r => r['Total Belanja IDR']);
const minBelanja = Math.min(...belanjaList), maxBelanja = Math.max(...belanjaList);
const pendapatanList = step5Rows.map(r => r['Pendapatan Bulanan IDR']);
const minPendapatan = Math.min(...pendapatanList), maxPendapatan = Math.max(...pendapatanList);

const step6Rows = step5Rows.map(r => {
    const copy = { ...r };
    const u = copy['Usia Pembeli'];
    copy['Kelas Usia Pembeli'] = u <= 25 ? 1 : u <= 38 ? 2 : u <= 50 ? 3 : 4;

    const p = copy['Pendapatan Bulanan IDR'];
    copy['Kelas Pendapatan Bulanan'] = p < 8000000 ? 1 : p < 16000000 ? 2 : p < 24000000 ? 3 : 4;

    const b = copy['Total Belanja IDR'];
    copy['Kelas Total Belanja'] = b < 2500000 ? 1 : b < 7500000 ? 2 : b < 15000000 ? 3 : 4;

    copy['Normalisasi Total Belanja'] = Number(((b - minBelanja) / (maxBelanja - minBelanja)).toFixed(4));
    copy['Normalisasi Pendapatan Bulanan'] = Number(((p - minPendapatan) / (maxPendapatan - minPendapatan)).toFixed(4));
    copy['Normalisasi Skor Loyalitas'] = Number(((copy['Skor Loyalitas'] - 20) / (100 - 20)).toFixed(4));
    return copy;
});

// Header bersih TANPA tanda "_" sama sekali
const cleanHeaders = [
    'Usia Pembeli',
    'Kelas Usia Pembeli',
    'Kategori Produk',
    'Metode Pembayaran',
    'Status Member',
    'Jumlah Barang',
    'Harga Satuan IDR',
    'Total Belanja IDR',
    'Kelas Total Belanja',
    'Normalisasi Total Belanja',
    'Pendapatan Bulanan IDR',
    'Kelas Pendapatan Bulanan',
    'Normalisasi Pendapatan Bulanan',
    'Skor Loyalitas',
    'Normalisasi Skor Loyalitas'
];

// 1. Simpan dataset_bersih.csv dengan pemisah titik koma (;) + UTF-8 BOM agar Excel langsung memisahkan kolom
const cleanCsvLines = [cleanHeaders.join(';')];
for (const r of step6Rows) {
    cleanCsvLines.push(cleanHeaders.map(h => String(r[h])).join(';'));
}
fs.writeFileSync(path.join(dataDir, 'dataset_bersih.csv'), '\uFEFF' + cleanCsvLines.join('\r\n'), 'utf8');

// 2. Simpan juga dataset_bersih_excel.xls (Format Tabel Excel Asli dengan kolom terpisah rapi)
const thHtml = cleanHeaders.map(h => `<th style="background:#1e293b;color:#ffffff;font-weight:bold;padding:8px 12px;border:1px solid #cbd5e1;">${h}</th>`).join('');
const trHtml = step6Rows.map(r => {
    const tds = cleanHeaders.map(h => `<td style="padding:6px 10px;border:1px solid #e2e8f0;">${r[h]}</td>`).join('');
    return `<tr>${tds}</tr>`;
}).join('\n');

const excelHtml = `<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel" xmlns="http://www.w3.org/TR/REC-html40">
<head><meta charset="UTF-8"><!--[if gte mso 9]><xml><x:ExcelWorkbook><x:ExcelWorksheets><x:ExcelWorksheet><x:Name>Data Bersih</x:Name><x:WorksheetOptions><x:DisplayGridlines/></x:WorksheetOptions></x:ExcelWorksheet></x:ExcelWorksheets></x:ExcelWorkbook></xml><![endif]--></head>
<body><table><thead><tr>${thHtml}</tr></thead><tbody>${trHtml}</tbody></table></body></html>`;

fs.writeFileSync(path.join(dataDir, 'dataset_bersih_excel.xls'), excelHtml, 'utf8');
console.log('Berhasil memperbarui data/dataset_kotor.csv, data/dataset_bersih.csv (kolom terpisah ;), dan data/dataset_bersih_excel.xls.');

