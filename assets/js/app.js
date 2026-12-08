/**
 * ============================================================================
 * SISTEM DYNAMIC DATA PREPROCESSING (GENERAL-PURPOSE CSV)
 * ============================================================================
 * - Menerima file CSV apa pun secara dinamis tanpa hardcode kolom.
 * - Merapikan nama kolom secara otomatis (menghilangkan tanda "_" menjadi spasi).
 * - Mengekspor ke Excel (.xls) & CSV titik koma (;) agar kolom langsung terpisah
 *   rapi di Microsoft Excel dan tidak menumpuk menjadi satu kolom berkoma.
 */

const state = {
    currentStage: 1,
    rawCsvText: '',
    sourceName: 'Transaksi Penjualan (dataset_kotor.csv)',
    rawHeaders: [],
    rawRows: [],

    config: {
        dedupExact: true,
        primaryKeyCol: '',
        nanMode: 'auto', // 'auto' | 'manual'
        autoDropColPct: 50,
        autoDropRowPct: 2,
        autoNumImpute: 'median',
        autoCatImpute: 'mode',
        manualNanActions: {},

        selectedTextCols: {},
        textCaseMode: 'UPPERCASE',
        scaleMultipliers: {},
        useUnitColumnRef: false,
        unitRefCol: '',
        unitTargetValCol: '',
        unitMapFactors: {},

        selectedBinningCols: {},
        binningFormat: 'number',
        selectedMinMaxCols: {},

        keptCols: {},
        touchedReduction: {}
    },

    pipeline: null
};

// Merapikan nama kolom agar bebas dari tanda "_" (underscore)
function cleanColumnHeader(name) {
    if (!name) return '';
    return String(name)
        .replace(/_+/g, ' ')
        .replace(/\s+/g, ' ')
        .trim();
}

function createRNG(seed = 42) {
    return function() {
        let t = seed += 0x6D2B79F5;
        t = Math.imul(t ^ t >>> 15, t | 1);
        t ^= t + Math.imul(t ^ t >>> 7, t | 61);
        return ((t ^ t >>> 14) >>> 0) / 4294967296;
    };
}

function generateTopicCSV(topic) {
    const rng = createRNG(2026);
    const pick = arr => arr[Math.floor(rng() * arr.length)];
    const rInt = (min, max) => Math.floor(rng() * (max - min + 1)) + min;
    const N = 530;

    if (topic === 'coffee') {
        const headers = [
            'Batch ID', 'Negara Asal', 'Varietas Kopi', 'Metode Proses',
            'Nomor Sertifikat Gudang', 'Ketinggian MDPL', 'Kadar Air Persen', 'Skor Keasaman',
            'Skor Aroma Rasa', 'Berat Karung Ton', 'Skor Total Cupping', 'Catatan Roaster'
        ];
        const rows = [];
        for (let i = 1; i <= N; i++) {
            rows.push([
                `CFB-${1000 + i}`,
                pick(['ETHIOPIA', 'ethiopia', 'Ethiopia ', 'COLOMBIA', 'colombia', 'BRAZIL', 'brazil', 'INDONESIA', 'indonesia']),
                pick(['Arabica', 'arabica', 'ARABICA', 'Robusta', 'robusta', 'Liberica']),
                (i === 12 || i === 55 || i === 130 || i === 290) ? '' : pick(['WASHED', 'washed', 'Washed ', 'NATURAL', 'natural', 'HONEY', 'honey']),
                i < 420 ? '' : `CERT-${i}`,
                (i === 24 || i === 88 || i === 310) ? '' : rInt(850, 2150),
                (i % 5 === 0 && i < 500) ? '' : (9.5 + rng() * 4.5).toFixed(2),
                ((i + 2) % 5 === 0 && i < 500) ? '' : (6.5 + rng() * 3.0).toFixed(2),
                (6.8 + rng() * 2.7).toFixed(2),
                (0.05 + rng() * 1.45).toFixed(3),
                (74.0 + rng() * 16.0).toFixed(2),
                pick(['Export Grade', 'Standard Batch', 'Specialty Lot', 'QC Passed'])
            ]);
        }
        for (let i = 10; i < 30; i++) rows.push([...rows[i]]);
        return [headers.join(';'), ...rows.map(r => r.join(';'))].join('\n');
    }

    if (topic === 'health') {
        const headers = [
            'ID Pasien', 'Jenis Kelamin', 'Status Merokok', 'Golongan Darah',
            'Kode Faks Asuransi Lama', 'Usia Pasien', 'Indeks Massa Tubuh', 'Tekanan Sistolik mmHg',
            'Kolesterol mg dL', 'Gula Darah g dL', 'Dokter Pemeriksa'
        ];
        const rows = [];
        for (let i = 1; i <= N; i++) {
            rows.push([
                `PAS-${2000 + i}`,
                pick(['LAKI-LAKI', 'laki-laki', 'Laki-Laki ', 'PEREMPUAN', 'perempuan', 'Perempuan']),
                (i === 15 || i === 65 || i === 180 || i === 390) ? '' : pick(['PEROKOK AKTIF', 'perokok aktif', 'TIDAK MEROKOK', 'tidak merokok', 'MANTAN PEROKOK']),
                pick(['A', 'a', 'B', 'b', 'AB', 'ab', 'O', 'o']),
                i < 430 ? '' : `FAX-${900 + i}`,
                (i === 33 || i === 101 || i === 255) ? '' : rInt(19, 76),
                (i % 5 === 0 && i < 490) ? '' : (17.5 + rng() * 18.0).toFixed(1),
                rInt(98, 175),
                ((i + 1) % 5 === 0 && i < 490) ? '' : rInt(135, 285),
                (0.07 + rng() * 0.16).toFixed(3),
                pick(['Dr. Andi', 'Dr. Siti', 'Dr. Budi', 'Dr. Maya'])
            ]);
        }
        for (let i = 5; i < 25; i++) rows.push([...rows[i]]);
        return [headers.join(';'), ...rows.map(r => r.join(';'))].join('\n');
    }

    if (topic === 'academic') {
        const headers = [
            'NIM Mahasiswa', 'Fakultas', 'Jalur Masuk', 'Status Beasiswa',
            'Kode Arsip SMA', 'Jam Belajar Mingguan', 'Persentase Kehadiran',
            'Nilai Tugas', 'Nilai UAS', 'IPK Skala 4', 'Dosen Pembimbing'
        ];
        const rows = [];
        for (let i = 1; i <= N; i++) {
            rows.push([
                `MHS-${3000 + i}`,
                pick(['ILMU KOMPUTER', 'ilmu komputer', 'Ilmu Komputer ', 'TEKNIK', 'teknik', 'EKONOMI', 'ekonomi']),
                (i === 9 || i === 49 || i === 149 || i === 249) ? '' : pick(['SNBP', 'snbp', 'SNBT', 'snbt', 'MANDIRI', 'mandiri']),
                pick(['BEASISWA', 'beasiswa', 'Beasiswa', 'REGULER', 'reguler']),
                i < 410 ? '' : `ARS-${i}`,
                (i % 5 === 0 && i < 480) ? '' : (3.0 + rng() * 32.0).toFixed(1),
                (60.0 + rng() * 40.0).toFixed(1),
                (i === 28 || i === 98 || i === 198) ? '' : (50.0 + rng() * 50.0).toFixed(1),
                (45.0 + rng() * 55.0).toFixed(1),
                ((i + 3) % 5 === 0 && i < 480) ? '' : (2.10 + rng() * 1.90).toFixed(2),
                pick(['Prof. Hendra', 'Dr. Rina', 'Ir. Wahyu', 'Dr. Dina'])
            ]);
        }
        for (let i = 12; i < 32; i++) rows.push([...rows[i]]);
        return [headers.join(';'), ...rows.map(r => r.join(';'))].join('\n');
    }

    return window.DEFAULT_DIRTY_CSV || '';
}

function parseCSVLine(line, delimiter = ',') {
    const result = [];
    let cur = '';
    let inQuotes = false;
    for (let i = 0; i < line.length; i++) {
        const ch = line[i];
        if (ch === '"') {
            if (inQuotes && line[i + 1] === '"') {
                cur += '"';
                i++;
            } else {
                inQuotes = !inQuotes;
            }
        } else if (ch === delimiter && !inQuotes) {
            result.push(cur);
            cur = '';
        } else {
            cur += ch;
        }
    }
    result.push(cur);
    return result;
}

function parseCSV(csvText) {
    const cleanText = csvText.replace(/^\uFEFF/, '').replace(/\r\n/g, '\n').replace(/\r/g, '\n');
    let lines = cleanText.split('\n').filter(l => l.trim().length > 0);
    if (lines.length === 0) return { headers: [], rows: [] };

    // Abaikan baris instruksi "sep=" jika ada di awal file CSV
    if (lines[0].toLowerCase().startsWith('sep=')) {
        lines = lines.slice(1);
    }

    const firstLine = lines[0];
    const commaCount = (firstLine.match(/,/g) || []).length;
    const semiCount = (firstLine.match(/;/g) || []).length;
    const tabCount = (firstLine.match(/\t/g) || []).length;
    let delimiter = ',';
    if (semiCount > commaCount && semiCount >= tabCount) delimiter = ';';
    else if (tabCount > commaCount && tabCount > semiCount) delimiter = '\t';

    // Bersihkan tanda "_" pada seluruh nama kolom saat pembacaan awal
    const rawHeadersParsed = parseCSVLine(lines[0], delimiter);
    const seenHeaderCount = {};
    const headers = rawHeadersParsed.map((h, idx) => {
        let cleaned = cleanColumnHeader(h) || `Kolom ${idx + 1}`;
        if (seenHeaderCount[cleaned]) {
            seenHeaderCount[cleaned]++;
            cleaned = `${cleaned} ${seenHeaderCount[cleaned]}`;
        } else {
            seenHeaderCount[cleaned] = 1;
        }
        return cleaned;
    });

    const rows = [];
    for (let i = 1; i < lines.length; i++) {
        const vals = parseCSVLine(lines[i], delimiter);
        const obj = {};
        headers.forEach((h, idx) => {
            obj[h] = vals[idx] !== undefined ? vals[idx] : '';
        });
        rows.push(obj);
    }
    return { headers, rows };
}

function isMissing(val) {
    if (val === null || val === undefined) return true;
    const s = String(val).trim();
    return s === '' || s.toLowerCase() === 'nan' || s.toLowerCase() === 'null' || s.toLowerCase() === 'none' || s.toLowerCase() === 'na';
}

function isNumericValue(val) {
    if (isMissing(val)) return false;
    const n = Number(String(val).trim());
    return !Number.isNaN(n) && Number.isFinite(n);
}

function detectDynamicSchema(headers, rows) {
    const numericCols = [];
    const categoricalCols = [];
    const colDetails = [];

    headers.forEach(col => {
        let nanCount = 0;
        let validCount = 0;
        let numValidCount = 0;
        let isAllInteger = true;
        const uniqueSet = new Set();

        rows.forEach(r => {
            const v = r[col];
            if (isMissing(v)) {
                nanCount++;
            } else {
                validCount++;
                const sTrim = String(v).trim();
                uniqueSet.add(sTrim);
                if (isNumericValue(sTrim)) {
                    numValidCount++;
                    if (!Number.isInteger(Number(sTrim))) isAllInteger = false;
                }
            }
        });

        const isNum = validCount > 0 && (numValidCount / validCount) >= 0.85;
        if (isNum) numericCols.push(col);
        else categoricalCols.push(col);

        const nanPct = rows.length > 0 ? Number(((nanCount / rows.length) * 100).toFixed(2)) : 0;
        colDetails.push({
            column: col,
            category: isNum ? 'Numerik' : 'Kategorikal / Teks',
            dtype: isNum ? (isAllInteger && nanCount === 0 ? 'int64' : 'float64') : 'object (string)',
            nanCount,
            nanPct,
            uniqueCount: uniqueSet.size,
            sampleValues: Array.from(uniqueSet).slice(0, 4)
        });
    });

    return { numericCols, categoricalCols, colDetails };
}

function calcMedian(arr) {
    if (!arr.length) return 0;
    const sorted = [...arr].sort((a, b) => a - b);
    const mid = Math.floor(sorted.length / 2);
    return sorted.length % 2 !== 0 ? sorted[mid] : Number(((sorted[mid - 1] + sorted[mid]) / 2).toFixed(4));
}

function calcMean(arr) {
    if (!arr.length) return 0;
    return Number((arr.reduce((a, b) => a + b, 0) / arr.length).toFixed(4));
}

function calcMode(arr) {
    if (!arr.length) return 'UNKNOWN';
    const counts = {};
    let bestVal = arr[0];
    let bestCount = 0;
    arr.forEach(v => {
        const k = String(v).trim();
        counts[k] = (counts[k] || 0) + 1;
        if (counts[k] > bestCount) {
            bestCount = counts[k];
            bestVal = v;
        }
    });
    return bestVal;
}

function initDynamicConfigForDataset(csvText, sourceLabel) {
    state.rawCsvText = csvText;
    state.sourceName = sourceLabel;
    const { headers, rows } = parseCSV(csvText);
    state.rawHeaders = headers;
    state.rawRows = rows;

    const schema = detectDynamicSchema(headers, rows);
    const cfg = state.config;

    cfg.dedupExact = true;
    cfg.primaryKeyCol = '';
    cfg.nanMode = 'auto';
    cfg.autoDropColPct = 50;
    cfg.autoDropRowPct = 2;
    cfg.autoNumImpute = 'median';
    cfg.autoCatImpute = 'mode';
    cfg.manualNanActions = {};

    schema.colDetails.forEach(cd => {
        let defAct = 'mode';
        if (cd.nanPct > 50) defAct = 'drop_col';
        else if (cd.nanCount > 0 && cd.nanPct < 2) defAct = 'drop_row';
        else if (cd.category === 'Numerik') defAct = 'median';
        else defAct = 'mode';

        cfg.manualNanActions[cd.column] = {
            action: defAct,
            customVal: cd.category === 'Numerik' ? '0' : 'UNKNOWN'
        };
    });

    cfg.selectedTextCols = {};
    schema.categoricalCols.forEach(c => { cfg.selectedTextCols[c] = true; });
    cfg.textCaseMode = 'UPPERCASE';

    cfg.scaleMultipliers = {};
    schema.numericCols.forEach(c => {
        const cl = c.toLowerCase();
        const isMillion = cl.includes('juta');
        const isThousand = cl.includes('ribu') || cl.includes('ton') || cl.includes('g dl');
        cfg.scaleMultipliers[c] = {
            enabled: isMillion || isThousand,
            factor: isMillion ? 1000000 : (isThousand ? 1000 : 1000),
            mode: 'new'
        };
    });

    const possibleUnitCol = schema.categoricalCols.find(c => c.toLowerCase().includes('satuan') || c.toLowerCase().includes('unit') || c.toLowerCase().includes('currency'));
    const possibleValCol = schema.numericCols.find(c => c.toLowerCase().includes('harga') || c.toLowerCase().includes('price') || c.toLowerCase().includes('nilai'));
    if (possibleUnitCol && possibleValCol) {
        cfg.useUnitColumnRef = true;
        cfg.unitRefCol = possibleUnitCol;
        cfg.unitTargetValCol = possibleValCol;
        cfg.unitMapFactors = {};
        const uniqUnits = new Set(rows.map(r => String(r[possibleUnitCol] || '').trim().toUpperCase()).filter(Boolean));
        uniqUnits.forEach(u => {
            if (u.includes('JUTA')) cfg.unitMapFactors[u] = 1000000;
            else if (u.includes('RIBU')) cfg.unitMapFactors[u] = 1000;
            else if (u.includes('USD')) cfg.unitMapFactors[u] = 16000;
            else cfg.unitMapFactors[u] = 1;
        });
    } else {
        cfg.useUnitColumnRef = false;
        cfg.unitRefCol = schema.categoricalCols[0] || '';
        cfg.unitTargetValCol = schema.numericCols[0] || '';
        cfg.unitMapFactors = {};
    }

    cfg.selectedBinningCols = {};
    cfg.selectedMinMaxCols = {};
    schema.numericCols.forEach((c, idx) => {
        cfg.selectedBinningCols[c] = idx < 3;
        cfg.selectedMinMaxCols[c] = idx < 3;
    });
    cfg.binningFormat = 'number';

    cfg.keptCols = {};
    cfg.touchedReduction = {};
}

function executeDynamicPipeline() {
    const rawHeaders = state.rawHeaders;
    const rawRows = state.rawRows;
    const cfg = state.config;

    const initialSchema = detectDynamicSchema(rawHeaders, rawRows);
    const initialRowCount = rawRows.length;
    const initialColCount = rawHeaders.length;
    const totalInitialNan = initialSchema.colDetails.reduce((s, c) => s + c.nanCount, 0);

    const seenRaw = new Set();
    let initialDuplicateCount = 0;
    rawRows.forEach(r => {
        const key = rawHeaders.map(h => String(r[h])).join('|');
        if (seenRaw.has(key)) initialDuplicateCount++;
        else seenRaw.add(key);
    });

    // TAHAP 1: DYNAMIC DATA CLEANING
    let step1Headers = [...rawHeaders];
    let step1Rows = rawRows.map(r => ({ ...r }));

    let exactDupRemoved = 0;
    if (cfg.dedupExact) {
        const seen = new Set();
        const filtered = [];
        step1Rows.forEach(r => {
            const key = step1Headers.map(h => String(r[h])).join('|');
            if (!seen.has(key)) {
                seen.add(key);
                filtered.push(r);
            }
        });
        exactDupRemoved = step1Rows.length - filtered.length;
        step1Rows = filtered;
    }

    let pkDupRemoved = 0;
    if (cfg.primaryKeyCol && step1Headers.includes(cfg.primaryKeyCol)) {
        const seenPK = new Set();
        const filteredPK = [];
        step1Rows.forEach(r => {
            const val = String(r[cfg.primaryKeyCol]).trim();
            if (isMissing(val) || !seenPK.has(val)) {
                if (!isMissing(val)) seenPK.add(val);
                filteredPK.push(r);
            }
        });
        pkDupRemoved = step1Rows.length - filteredPK.length;
        step1Rows = filteredPK;
    }

    const schemaAfterDedup = detectDynamicSchema(step1Headers, step1Rows);
    const nanLogs = [];

    if (cfg.nanMode === 'auto') {
        const colsToDrop = [];
        schemaAfterDedup.colDetails.forEach(cd => {
            if (cd.nanCount > 0 && cd.nanPct > cfg.autoDropColPct) {
                colsToDrop.push(cd.column);
                nanLogs.push({
                    column: cd.column,
                    category: cd.category,
                    nanCount: cd.nanCount,
                    nanPct: cd.nanPct,
                    ruleBadge: 'badge-drop-col',
                    ruleName: `> ${cfg.autoDropColPct}% NaN (Drop Kolom)`,
                    actionText: `Hapus Kolom '${cd.column}'`
                });
            }
        });

        if (colsToDrop.length > 0) {
            step1Headers = step1Headers.filter(h => !colsToDrop.includes(h));
            step1Rows.forEach(r => colsToDrop.forEach(c => delete r[c]));
        }

        const minorCols = [];
        step1Headers.forEach(col => {
            const cnt = step1Rows.filter(r => isMissing(r[col])).length;
            const pct = step1Rows.length > 0 ? Number(((cnt / step1Rows.length) * 100).toFixed(2)) : 0;
            if (cnt > 0 && pct < cfg.autoDropRowPct) {
                minorCols.push({ col, cnt, pct });
            }
        });

        if (minorCols.length > 0) {
            const beforeDrop = step1Rows.length;
            step1Rows = step1Rows.filter(r => minorCols.every(mc => !isMissing(r[mc.col])));
            const droppedCount = beforeDrop - step1Rows.length;
            minorCols.forEach(mc => {
                const isNum = schemaAfterDedup.numericCols.includes(mc.col);
                nanLogs.push({
                    column: mc.col,
                    category: isNum ? 'Numerik' : 'Kategorikal / Teks',
                    nanCount: mc.cnt,
                    nanPct: mc.pct,
                    ruleBadge: 'badge-drop-row',
                    ruleName: `< ${cfg.autoDropRowPct}% NaN (Drop Baris)`,
                    actionText: `Hapus Baris Kosong (${droppedCount} baris dihapus)`
                });
            });
        }

        step1Headers.forEach(col => {
            const cnt = step1Rows.filter(r => isMissing(r[col])).length;
            if (cnt > 0) {
                const pct = step1Rows.length > 0 ? Number(((cnt / step1Rows.length) * 100).toFixed(2)) : 0;
                const isNum = schemaAfterDedup.numericCols.includes(col);
                if (isNum) {
                    const validNums = step1Rows.filter(r => isNumericValue(r[col])).map(r => Number(r[col]));
                    const fillVal = cfg.autoNumImpute === 'mean' ? calcMean(validNums) : calcMedian(validNums);
                    const methodLabel = cfg.autoNumImpute === 'mean' ? 'Mean' : 'Median';
                    step1Rows.forEach(r => {
                        if (isMissing(r[col])) r[col] = fillVal;
                        else r[col] = Number(r[col]);
                    });
                    nanLogs.push({
                        column: col,
                        category: 'Numerik',
                        nanCount: cnt,
                        nanPct: pct,
                        ruleBadge: 'badge-impute',
                        ruleName: `${cfg.autoDropRowPct}%–${cfg.autoDropColPct}% NaN (Imputasi)`,
                        actionText: `Isi ${methodLabel} = ${fillVal}`
                    });
                } else {
                    const validStrs = step1Rows.filter(r => !isMissing(r[col])).map(r => String(r[col]).trim());
                    const fillVal = cfg.autoCatImpute === 'UNKNOWN' ? 'UNKNOWN' : calcMode(validStrs);
                    const methodLabel = cfg.autoCatImpute === 'UNKNOWN' ? 'Teks "UNKNOWN"' : 'Modus';
                    step1Rows.forEach(r => {
                        if (isMissing(r[col])) r[col] = fillVal;
                    });
                    nanLogs.push({
                        column: col,
                        category: 'Kategorikal / Teks',
                        nanCount: cnt,
                        nanPct: pct,
                        ruleBadge: 'badge-impute',
                        ruleName: `${cfg.autoDropRowPct}%–${cfg.autoDropColPct}% NaN (Imputasi)`,
                        actionText: `Isi ${methodLabel} = "${fillVal}"`
                    });
                }
            } else if (schemaAfterDedup.numericCols.includes(col)) {
                step1Rows.forEach(r => { if (isNumericValue(r[col])) r[col] = Number(r[col]); });
            }
        });
    } else {
        const colsWithNan = schemaAfterDedup.colDetails.filter(cd => cd.nanCount > 0);
        colsWithNan.forEach(cd => {
            const col = cd.column;
            const manualCfg = cfg.manualNanActions[col] || { action: 'mode', customVal: 'UNKNOWN' };
            const act = manualCfg.action;
            const isNum = cd.category === 'Numerik';

            if (act === 'drop_col') {
                step1Headers = step1Headers.filter(h => h !== col);
                step1Rows.forEach(r => delete r[col]);
                nanLogs.push({
                    column: col, category: cd.category, nanCount: cd.nanCount, nanPct: cd.nanPct,
                    ruleBadge: 'badge-drop-col', ruleName: 'Manual (Drop Kolom)', actionText: `Hapus Kolom '${col}'`
                });
            } else if (act === 'drop_row') {
                const bfr = step1Rows.length;
                step1Rows = step1Rows.filter(r => !isMissing(r[col]));
                nanLogs.push({
                    column: col, category: cd.category, nanCount: cd.nanCount, nanPct: cd.nanPct,
                    ruleBadge: 'badge-drop-row', ruleName: 'Manual (Drop Baris)', actionText: `Hapus ${bfr - step1Rows.length} Baris`
                });
            } else if (act === 'median' || act === 'mean') {
                const validNums = step1Rows.filter(r => isNumericValue(r[col])).map(r => Number(r[col]));
                const fillVal = act === 'mean' ? calcMean(validNums) : calcMedian(validNums);
                step1Rows.forEach(r => { if (isMissing(r[col])) r[col] = fillVal; else if (isNumericValue(r[col])) r[col] = Number(r[col]); });
                nanLogs.push({
                    column: col, category: cd.category, nanCount: cd.nanCount, nanPct: cd.nanPct,
                    ruleBadge: 'badge-impute', ruleName: `Manual (${act.toUpperCase()})`, actionText: `Isi ${act} = ${fillVal}`
                });
            } else if (act === 'mode') {
                const validVals = step1Rows.filter(r => !isMissing(r[col])).map(r => isNum && isNumericValue(r[col]) ? Number(r[col]) : String(r[col]).trim());
                const fillVal = calcMode(validVals);
                step1Rows.forEach(r => { if (isMissing(r[col])) r[col] = fillVal; });
                nanLogs.push({
                    column: col, category: cd.category, nanCount: cd.nanCount, nanPct: cd.nanPct,
                    ruleBadge: 'badge-impute', ruleName: 'Manual (Modus)', actionText: `Isi Modus = "${fillVal}"`
                });
            } else if (act === 'unknown') {
                step1Rows.forEach(r => { if (isMissing(r[col])) r[col] = 'UNKNOWN'; });
                nanLogs.push({
                    column: col, category: cd.category, nanCount: cd.nanCount, nanPct: cd.nanPct,
                    ruleBadge: 'badge-impute', ruleName: 'Manual ("UNKNOWN")', actionText: 'Isi Teks = "UNKNOWN"'
                });
            } else if (act === 'custom') {
                const rawCustom = manualCfg.customVal !== undefined ? manualCfg.customVal : (isNum ? '0' : 'UNKNOWN');
                const fillVal = isNum && isNumericValue(rawCustom) ? Number(rawCustom) : rawCustom;
                step1Rows.forEach(r => { if (isMissing(r[col])) r[col] = fillVal; });
                nanLogs.push({
                    column: col, category: cd.category, nanCount: cd.nanCount, nanPct: cd.nanPct,
                    ruleBadge: 'badge-impute', ruleName: 'Manual (Custom)', actionText: `Isi Custom = "${fillVal}"`
                });
            }
        });

        step1Headers.forEach(col => {
            if (schemaAfterDedup.numericCols.includes(col)) {
                step1Rows.forEach(r => { if (isNumericValue(r[col])) r[col] = Number(r[col]); });
            }
        });
    }

    // TAHAP 2: DYNAMIC DATA INTEGRATION (STANDARISASI TEKS & PENYETARAAN SKALA)
    const schemaStep2 = detectDynamicSchema(step1Headers, step1Rows);
    let step2Headers = [...step1Headers];
    let step2Rows = step1Rows.map(r => ({ ...r }));

    const textStandardizationLogs = [];
    schemaStep2.categoricalCols.forEach(col => {
        if (cfg.selectedTextCols[col]) {
            const beforeSet = new Set(step2Rows.map(r => String(r[col])));
            step2Rows.forEach(r => {
                let s = String(r[col] ?? '').trim().replace(/\s+/g, ' ');
                if (cfg.textCaseMode === 'UPPERCASE') s = s.toUpperCase();
                else if (cfg.textCaseMode === 'lowercase') s = s.toLowerCase();
                else if (cfg.textCaseMode === 'Title Case') {
                    s = s.toLowerCase().replace(/\b\w/g, ch => ch.toUpperCase());
                }
                r[col] = s;
            });
            const afterSet = new Set(step2Rows.map(r => String(r[col])));
            textStandardizationLogs.push({
                column: col,
                beforeCount: beforeSet.size,
                beforeSamples: Array.from(beforeSet).slice(0, 5),
                afterCount: afterSet.size,
                afterSamples: Array.from(afterSet).slice(0, 5)
            });
        }
    });

    // Penyetaraan Skala / Satuan Numerik (Nama kolom baru tanpa "_")
    const scaleLogs = [];
    if (cfg.useUnitColumnRef && cfg.unitRefCol && cfg.unitTargetValCol && step2Headers.includes(cfg.unitRefCol) && step2Headers.includes(cfg.unitTargetValCol)) {
        const newColName = cleanColumnHeader(`${cfg.unitTargetValCol} Setara`);
        if (!step2Headers.includes(newColName)) step2Headers.push(newColName);
        step2Rows.forEach(r => {
            const unitKey = String(r[cfg.unitRefCol] || '').trim().toUpperCase();
            const factor = Number(cfg.unitMapFactors[unitKey] ?? 1);
            r[newColName] = Number((Number(r[cfg.unitTargetValCol] || 0) * factor).toFixed(2));
        });
        scaleLogs.push({
            sourceCol: `${cfg.unitTargetValCol} × ${cfg.unitRefCol}`,
            targetCol: newColName,
            detail: `Dikonversi berdasarkan pemetaan satuan pada kolom '${cfg.unitRefCol}'`
        });
    }

    schemaStep2.numericCols.forEach(col => {
        const sc = cfg.scaleMultipliers[col];
        if (sc && sc.enabled) {
            const factor = Number(sc.factor || 1);
            const targetCol = sc.mode === 'overwrite' ? col : cleanColumnHeader(`${col} Setara`);
            if (!step2Headers.includes(targetCol)) step2Headers.push(targetCol);
            step2Rows.forEach(r => {
                r[targetCol] = Number((Number(r[col] || 0) * factor).toFixed(2));
            });
            scaleLogs.push({
                sourceCol: col,
                targetCol,
                detail: `Dikalikan faktor pengali × ${factor.toLocaleString('id-ID')}`
            });
        }
    });

    // TAHAP 3: DYNAMIC DATA TRANSFORMATION (INTERVAL BINNING 1-4 & MIN-MAX TANPA "_")
    const schemaStep3 = detectDynamicSchema(step2Headers, step2Rows);
    let step3Headers = [...step2Headers];
    let step3Rows = step2Rows.map(r => ({ ...r }));
    const transformationLogs = [];

    schemaStep3.numericCols.forEach(col => {
        if (cfg.selectedBinningCols[col] === undefined) cfg.selectedBinningCols[col] = col.endsWith('Setara');
        if (cfg.selectedMinMaxCols[col] === undefined) cfg.selectedMinMaxCols[col] = col.endsWith('Setara');
    });

    schemaStep3.numericCols.forEach(col => {
        const vals = step3Rows.map(r => Number(r[col] || 0));
        const minVal = vals.length ? Math.min(...vals) : 0;
        const maxVal = vals.length ? Math.max(...vals) : 0;
        const span = maxVal - minVal;

        if (cfg.selectedBinningCols[col]) {
            const kelasCol = cleanColumnHeader(`Kelas ${col}`);
            if (!step3Headers.includes(kelasCol)) step3Headers.push(kelasCol);
            const b1 = minVal + span * 0.25;
            const b2 = minVal + span * 0.50;
            const b3 = minVal + span * 0.75;
            const counts = { 1: 0, 2: 0, 3: 0, 4: 0 };

            step3Rows.forEach(r => {
                const v = Number(r[col] || 0);
                let k = 1;
                if (span > 0) {
                    if (v <= b1) k = 1;
                    else if (v <= b2) k = 2;
                    else if (v <= b3) k = 3;
                    else k = 4;
                }
                counts[k]++;
                if (cfg.binningFormat === 'label') {
                    const labels = { 1: '1 - Rendah', 2: '2 - Sedang', 3: '3 - Tinggi', 4: '4 - Sangat Tinggi' };
                    r[kelasCol] = labels[k];
                } else {
                    r[kelasCol] = k;
                }
            });

            transformationLogs.push({
                sourceCol: col,
                newCol: kelasCol,
                method: 'Interval Binning (Skala 1–4)',
                rangeInfo: `Min = ${minVal.toLocaleString('id-ID')} s/d Max = ${maxVal.toLocaleString('id-ID')}`,
                counts
            });
        }

        if (cfg.selectedMinMaxCols[col]) {
            const normCol = cleanColumnHeader(`Normalisasi ${col}`);
            if (!step3Headers.includes(normCol)) step3Headers.push(normCol);
            step3Rows.forEach(r => {
                const v = Number(r[col] || 0);
                r[normCol] = span > 0 ? Number(((v - minVal) / span).toFixed(4)) : 0.0;
            });

            transformationLogs.push({
                sourceCol: col,
                newCol: normCol,
                method: 'Min-Max Normalization [0.0 – 1.0]',
                rangeInfo: `[${minVal.toLocaleString('id-ID')}, ${maxVal.toLocaleString('id-ID')}] menjadi [0.0000, 1.0000]`,
                counts: null
            });
        }
    });

    // TAHAP 4: DYNAMIC DATA REDUCTION (SELEKSI ATRIBUT/KOLOM)
    step3Headers.forEach(col => {
        if (!cfg.touchedReduction[col]) {
            const cl = col.toLowerCase();
            const isCat = !schemaStep3.numericCols.includes(col) && !col.startsWith('Kelas ') && !col.startsWith('Normalisasi ');
            const uniqCount = new Set(step3Rows.map(r => String(r[col]))).size;
            const uniqRatio = step3Rows.length > 0 ? uniqCount / step3Rows.length : 0;

            const isLikelyIdOrNote = (
                cl.startsWith('id ') || cl.endsWith(' id') ||
                cl.includes('nim') || cl.includes('catatan') || cl.includes('note') ||
                cl.includes('kasir') || cl.includes('officer') || cl.includes('dosen') ||
                cl.includes('dokter') || (isCat && uniqRatio > 0.85)
            );
            cfg.keptCols[col] = !isLikelyIdOrNote;
        }
    });

    let cleanHeaders = step3Headers.filter(h => cfg.keptCols[h]);
    if (cleanHeaders.length === 0 && step3Headers.length > 0) {
        cleanHeaders = [...step3Headers];
    }

    const cleanRows = step3Rows.map(r => {
        const obj = {};
        cleanHeaders.forEach(h => { obj[h] = r[h]; });
        return obj;
    });

    let finalNanCount = 0;
    cleanRows.forEach(r => {
        cleanHeaders.forEach(h => {
            if (isMissing(r[h])) finalNanCount++;
        });
    });

    const seenFinal = new Set();
    let finalDupCount = 0;
    cleanRows.forEach(r => {
        const key = cleanHeaders.map(h => String(r[h])).join('|');
        if (seenFinal.has(key)) finalDupCount++;
        else seenFinal.add(key);
    });

    return {
        initialSchema,
        initialRowCount,
        initialColCount,
        totalInitialNan,
        initialDuplicateCount,
        exactDupRemoved,
        pkDupRemoved,
        nanLogs,
        step1Headers,
        step1Rows,
        schemaAfterDedup,
        schemaStep2,
        textStandardizationLogs,
        scaleLogs,
        step2Headers,
        step2Rows,
        schemaStep3,
        transformationLogs,
        step3Headers,
        step3Rows,
        cleanHeaders,
        cleanRows,
        finalNanCount,
        finalDupCount
    };
}

function escapeHtml(str) {
    return String(str ?? '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');
}

function escapeJsArg(str) {
    return String(str ?? '').replace(/\\/g, '\\\\').replace(/'/g, "\\'");
}

function showToast(message) {
    const container = document.getElementById('toast-container');
    if (!container) return;
    const toast = document.createElement('div');
    toast.className = 'toast';
    toast.textContent = message;
    container.appendChild(toast);
    requestAnimationFrame(() => toast.classList.add('show'));
    setTimeout(() => {
        toast.classList.remove('show');
        setTimeout(() => toast.remove(), 220);
    }, 2600);
}

window.copyPythonCode = function(btn) {
    const pre = btn?.closest('.code-box')?.querySelector('pre');
    if (!pre) return;
    const text = pre.textContent;
    if (navigator.clipboard && navigator.clipboard.writeText) {
        navigator.clipboard.writeText(text).then(() => {
            showToast('Kode Python disalin ke clipboard');
        }).catch(() => {});
    }
};

function syncStageNavUI() {
    document.querySelectorAll('.step-tab').forEach(el => {
        el.classList.toggle('active', Number(el.dataset.stage) === state.currentStage);
    });
    const allBtn = document.getElementById('btn-stage-all');
    if (allBtn) {
        const isAll = state.currentStage === 0;
        allBtn.classList.toggle('active', isAll);
        allBtn.textContent = isAll ? 'Mode Semua Tahap Aktif' : 'Tampilkan Semua Tahap';
    }
    const badgeEl = document.getElementById('active-source-badge');
    if (badgeEl) {
        badgeEl.textContent = state.sourceName;
    }
}

function renderStageFooter(stageNum) {
    if (state.currentStage === 0) return '';
    const stageNames = {
        1: '1. Deteksi Skema',
        2: '2. Data Cleaning',
        3: '3. Data Integration',
        4: '4. Transformation',
        5: '5. Data Reduction',
        6: '6. Ekspor Bersih'
    };
    const prevBtn = stageNum > 1
        ? `<button type="button" class="btn btn-outline" onclick="setStage(${stageNum - 1}, true)">&larr; ${stageNames[stageNum - 1]}</button>`
        : `<span></span>`;
    const nextBtn = stageNum < 6
        ? `<button type="button" class="btn btn-primary" onclick="setStage(${stageNum + 1}, true)">Lanjut: ${stageNames[stageNum + 1]} &rarr;</button>`
        : `<button type="button" class="btn btn-success" onclick="handleDownloadClean()">Unduh CSV Bersih &darr;</button>`;
    return `<div class="stage-footer-nav">${prevBtn}${nextBtn}</div>`;
}

function renderKPIs(p) {
    const el = document.getElementById('kpi-container');
    const totalDupRemoved = p.exactDupRemoved + p.pkDupRemoved;
    el.innerHTML = `
        <div class="kpi-card">
            <div class="kpi-label">Dimensi Baris</div>
            <div class="kpi-value">${p.initialRowCount} &rarr; ${p.cleanRows.length}</div>
            <span class="kpi-sub good">${p.initialSchema.numericCols.length} Numerik &middot; ${p.initialSchema.categoricalCols.length} Kategorikal</span>
        </div>
        <div class="kpi-card">
            <div class="kpi-label">Duplikat</div>
            <div class="kpi-value">${p.initialDuplicateCount} &rarr; ${p.finalDupCount}</div>
            <span class="kpi-sub ${p.finalDupCount === 0 ? 'good' : 'warn'}">Dihapus: ${totalDupRemoved} Baris</span>
        </div>
        <div class="kpi-card">
            <div class="kpi-label">Missing Value</div>
            <div class="kpi-value">${p.totalInitialNan} &rarr; ${p.finalNanCount}</div>
            <span class="kpi-sub ${p.finalNanCount === 0 ? 'good' : 'warn'}">${state.config.nanMode === 'auto' ? 'Otomatis (Rule-Based)' : 'Manual Per Kolom'}</span>
        </div>
        <div class="kpi-card">
            <div class="kpi-label">Kolom Akhir</div>
            <div class="kpi-value">${p.initialColCount} &rarr; ${p.cleanHeaders.length}</div>
            <span class="kpi-sub good">${p.transformationLogs.length} Fitur Transformasi</span>
        </div>
    `;
}

function renderStages(p) {
    const container = document.getElementById('stages-container');
    const s = state.currentStage;
    const cfg = state.config;
    const htmlBlocks = [];

    // STAGE 1: DYNAMIC SCHEMA & DATA INSPECTION
    if (s === 0 || s === 1) {
        const schemaRowsHtml = p.initialSchema.colDetails.map(cd => {
            let recBadge = '<span class="badge badge-ok">Lengkap (0 NaN)</span>';
            if (cd.nanPct > cfg.autoDropColPct) {
                recBadge = `<span class="badge badge-drop-col">&gt;${cfg.autoDropColPct}% NaN &rarr; Drop Kolom</span>`;
            } else if (cd.nanCount > 0 && cd.nanPct < cfg.autoDropRowPct) {
                recBadge = `<span class="badge badge-drop-row">&lt;${cfg.autoDropRowPct}% NaN &rarr; Drop Baris</span>`;
            } else if (cd.nanCount > 0) {
                recBadge = `<span class="badge badge-impute">${cd.nanPct}% NaN &rarr; Imputasi ${cd.category === 'Numerik' ? 'Median/Mean' : 'Modus/UNKNOWN'}</span>`;
            }

            const catBadge = cd.category === 'Numerik'
                ? '<span class="badge badge-impute">Numerik</span>'
                : '<span class="badge badge-ok">Kategorikal</span>';

            return `<tr>
                <td><strong>${escapeHtml(cd.column)}</strong></td>
                <td>${catBadge}</td>
                <td><code>${escapeHtml(cd.dtype)}</code></td>
                <td>${cd.uniqueCount}</td>
                <td class="${cd.nanCount > 0 ? 'cell-nan' : ''}">${cd.nanCount}</td>
                <td>${cd.nanPct}%</td>
                <td>${recBadge}</td>
            </tr>`;
        }).join('');

        htmlBlocks.push(`
        <section class="stage-panel" id="stage-1">
            <div class="stage-header">
                <div>
                    <h2>1. Dynamic Schema &amp; Data Inspection</h2>
                    <p>Deteksi kolom dan tipe data secara otomatis pada <strong>${escapeHtml(state.sourceName)}</strong> tanpa hardcode nama kolom.</p>
                </div>
                <span class="badge badge-ok">${p.initialRowCount} Baris &times; ${p.initialColCount} Kolom</span>
            </div>

            <div class="two-col">
                <div class="control-card no-mb">
                    <h4>Pengelompokan Tipe Kolom Otomatis</h4>
                    <div class="schema-group">
                        <div class="schema-group-label">
                            Kolom Numerik (int/float) &mdash; ${p.initialSchema.numericCols.length} Kolom
                        </div>
                        <div class="badge-group">
                            ${p.initialSchema.numericCols.map(c => `<span class="badge badge-impute">${escapeHtml(c)}</span>`).join('') || '<em>Tidak ada kolom numerik</em>'}
                        </div>
                    </div>
                    <div class="schema-group">
                        <div class="schema-group-label">
                            Kolom Kategorikal / Teks &mdash; ${p.initialSchema.categoricalCols.length} Kolom
                        </div>
                        <div class="badge-group">
                            ${p.initialSchema.categoricalCols.map(c => `<span class="badge badge-ok">${escapeHtml(c)}</span>`).join('') || '<em>Tidak ada kolom kategorikal</em>'}
                        </div>
                    </div>
                </div>

                <div class="code-box">
                    <div class="code-header">
                        <span>Python (pandas &amp; numpy)</span>
                        <button type="button" class="btn-copy-code" onclick="copyPythonCode(this)">Salin Kode</button>
                    </div>
                    <pre>import pandas as pd
import numpy as np

df = pd.read_csv('dataset.csv', sep=None, engine='python')
df.columns = [c.replace('_', ' ').strip() for c in df.columns]

kolom_numerik = df.select_dtypes(include=[np.number]).columns.tolist()
kolom_kategorikal = df.select_dtypes(exclude=[np.number]).columns.tolist()</pre>
                </div>
            </div>

            <h4 class="section-heading">Rincian Skema Kolom &amp; Persentase Missing Value (NaN/Null)</h4>
            <div class="table-wrap mb-md">
                <table class="data-table">
                    <thead>
                        <tr>
                            <th>Nama Kolom</th>
                            <th>Kelompok Tipe</th>
                            <th>Tipe Pandas</th>
                            <th>Nilai Unik</th>
                            <th>Jumlah NaN</th>
                            <th>% NaN</th>
                            <th>Rekomendasi Rule-Based</th>
                        </tr>
                    </thead>
                    <tbody>${schemaRowsHtml}</tbody>
                </table>
            </div>

            <h4 class="section-heading">Pratinjau 10 Baris Pertama Dataset Mentah</h4>
            ${renderDataTable(state.rawHeaders, state.rawRows.slice(0, 10))}
            ${renderStageFooter(1)}
        </section>`);
    }

    // STAGE 2: TAHAP 1 — DYNAMIC DATA CLEANING
    if (s === 0 || s === 2) {
        const pkOptionsHtml = `<option value="">(Tidak Digunakan — Cek Duplikat Seluruh Kolom)</option>` +
            state.rawHeaders.map(h => `<option value="${escapeHtml(h)}" ${cfg.primaryKeyCol === h ? 'selected' : ''}>Kolom: ${escapeHtml(h)}</option>`).join('');

        let step1RemainingNan = 0;
        p.step1Rows.forEach(r => {
            p.step1Headers.forEach(h => { if (isMissing(r[h])) step1RemainingNan++; });
        });

        let manualControlsHtml = '';
        if (cfg.nanMode === 'manual') {
            const colsWithNan = p.schemaAfterDedup.colDetails.filter(cd => cd.nanCount > 0);
            if (colsWithNan.length === 0) {
                manualControlsHtml = `<p class="cell-clean">Seluruh kolom pada dataset ini sudah memiliki 0 Missing Value (NaN).</p>`;
            } else {
                const rowsCtrl = colsWithNan.map(cd => {
                    const mCfg = cfg.manualNanActions[cd.column] || { action: 'mode', customVal: '' };
                    const isNum = cd.category === 'Numerik';
                    const colArg = escapeJsArg(cd.column);
                    return `<tr>
                        <td><strong>${escapeHtml(cd.column)}</strong></td>
                        <td>${escapeHtml(cd.category)}</td>
                        <td class="cell-nan">${cd.nanCount} (${cd.nanPct}%)</td>
                        <td>
                            <select class="form-select select-compact" onchange="updateManualNanAction('${colArg}', this.value)">
                                <option value="drop_col" ${mCfg.action === 'drop_col' ? 'selected' : ''}>Drop Kolom</option>
                                <option value="drop_row" ${mCfg.action === 'drop_row' ? 'selected' : ''}>Drop Baris</option>
                                ${isNum ? `<option value="median" ${mCfg.action === 'median' ? 'selected' : ''}>Isi Median</option>` : ''}
                                ${isNum ? `<option value="mean" ${mCfg.action === 'mean' ? 'selected' : ''}>Isi Mean</option>` : ''}
                                <option value="mode" ${mCfg.action === 'mode' ? 'selected' : ''}>Isi Modus</option>
                                ${!isNum ? `<option value="unknown" ${mCfg.action === 'unknown' ? 'selected' : ''}>Isi "UNKNOWN"</option>` : ''}
                                <option value="custom" ${mCfg.action === 'custom' ? 'selected' : ''}>Isi Custom...</option>
                            </select>
                        </td>
                        <td>
                            ${mCfg.action === 'custom'
                                ? `<input type="text" class="form-input input-compact" value="${escapeHtml(mCfg.customVal)}" placeholder="Nilai pengganti..." onchange="updateManualNanCustomVal('${colArg}', this.value)">`
                                : `<span class="cell-muted">Otomatis dihitung sistem</span>`}
                        </td>
                    </tr>`;
                }).join('');

                manualControlsHtml = `
                <div class="table-wrap">
                    <table class="data-table">
                        <thead>
                            <tr>
                                <th>Kolom Ber-NaN</th>
                                <th>Kategori</th>
                                <th>Jumlah NaN</th>
                                <th>Tindakan Manual</th>
                                <th>Nilai Custom</th>
                            </tr>
                        </thead>
                        <tbody>${rowsCtrl}</tbody>
                    </table>
                </div>`;
            }
        }

        const nanLogRowsHtml = p.nanLogs.length > 0 ? p.nanLogs.map(l => `
            <tr>
                <td><strong>${escapeHtml(l.column)}</strong></td>
                <td>${escapeHtml(l.category)}</td>
                <td class="cell-nan">${l.nanCount} (${l.nanPct}%)</td>
                <td><span class="badge ${l.ruleBadge}">${escapeHtml(l.ruleName)}</span></td>
                <td><strong>${escapeHtml(l.actionText)}</strong></td>
            </tr>
        `).join('') : `<tr><td colspan="5" class="cell-clean">Tidak ada Missing Value (0 NaN).</td></tr>`;

        htmlBlocks.push(`
        <section class="stage-panel" id="stage-2">
            <div class="stage-header">
                <div>
                    <h2>2. Tahap 1: Dynamic Data Cleaning (Duplikat &amp; Missing Value)</h2>
                    <p>Pembersihan baris duplikat serta penanganan nilai kosong secara otomatis (Rule-Based) maupun manual per kolom.</p>
                </div>
                <span class="badge ${step1RemainingNan === 0 ? 'badge-ok' : 'badge-drop-row'}">Baris Tersisa: ${p.step1Rows.length} &middot; Sisa NaN: ${step1RemainingNan}</span>
            </div>

            <div class="control-card">
                <h4>A. Pengaturan Pembersihan Duplikat</h4>
                <div class="form-grid">
                    <div class="form-group">
                        <label>Duplikat Seluruh Kolom (Exact Row)</label>
                        <div>
                            <label class="chk-item ${cfg.dedupExact ? 'checked' : ''}">
                                <input type="checkbox" ${cfg.dedupExact ? 'checked' : ''} onchange="toggleDedupExact(this.checked)">
                                <span>Hapus duplikat persis (${p.exactDupRemoved} baris dihapus)</span>
                            </label>
                        </div>
                    </div>
                    <div class="form-group">
                        <label>Deteksi Duplikat Primary Key (ID Unik)</label>
                        <select class="form-select" onchange="updatePrimaryKeyCol(this.value)">
                            ${pkOptionsHtml}
                        </select>
                    </div>
                </div>
            </div>

            <div class="control-card">
                <h4>
                    <span>B. Penanganan Missing Value (NaN/Null)</span>
                    <div class="mode-switch">
                        <button type="button" class="mode-btn ${cfg.nanMode === 'auto' ? 'active' : ''}" onclick="setNanMode('auto')">Otomatis (Rule-Based)</button>
                        <button type="button" class="mode-btn ${cfg.nanMode === 'manual' ? 'active' : ''}" onclick="setNanMode('manual')">Manual Per Kolom</button>
                    </div>
                </h4>

                ${cfg.nanMode === 'auto' ? `
                <div class="form-grid">
                    <div class="form-group">
                        <label>Ambang Hapus Kolom (&gt; % NaN)</label>
                        <input type="number" class="form-input" value="${cfg.autoDropColPct}" min="10" max="95" step="5" onchange="updateAutoNanParam('autoDropColPct', this.value)">
                    </div>
                    <div class="form-group">
                        <label>Ambang Hapus Baris Minor (&lt; % NaN)</label>
                        <input type="number" class="form-input" value="${cfg.autoDropRowPct}" min="0.5" max="15" step="0.5" onchange="updateAutoNanParam('autoDropRowPct', this.value)">
                    </div>
                    <div class="form-group">
                        <label>Imputasi Numerik (${cfg.autoDropRowPct}%&ndash;${cfg.autoDropColPct}%)</label>
                        <select class="form-select" onchange="updateAutoNanParam('autoNumImpute', this.value)">
                            <option value="median" ${cfg.autoNumImpute === 'median' ? 'selected' : ''}>Median (Nilai Tengah)</option>
                            <option value="mean" ${cfg.autoNumImpute === 'mean' ? 'selected' : ''}>Mean (Rata-rata)</option>
                        </select>
                    </div>
                    <div class="form-group">
                        <label>Imputasi Kategorikal (${cfg.autoDropRowPct}%&ndash;${cfg.autoDropColPct}%)</label>
                        <select class="form-select" onchange="updateAutoNanParam('autoCatImpute', this.value)">
                            <option value="mode" ${cfg.autoCatImpute === 'mode' ? 'selected' : ''}>Modus (Nilai Terbanyak)</option>
                            <option value="UNKNOWN" ${cfg.autoCatImpute === 'UNKNOWN' ? 'selected' : ''}>Teks "UNKNOWN"</option>
                        </select>
                    </div>
                </div>` : manualControlsHtml}
            </div>

            <h4 class="section-heading">Log Eksekusi Penanganan Missing Value</h4>
            <div class="table-wrap">
                <table class="data-table">
                    <thead>
                        <tr>
                            <th>Nama Kolom</th>
                            <th>Kategori</th>
                            <th>Jumlah NaN Awal</th>
                            <th>Aturan</th>
                            <th>Tindakan Sistem</th>
                        </tr>
                    </thead>
                    <tbody>${nanLogRowsHtml}</tbody>
                </table>
            </div>
            ${renderStageFooter(2)}
        </section>`);
    }

    // STAGE 3: TAHAP 2 — DYNAMIC DATA INTEGRATION
    if (s === 0 || s === 3) {
        const catCheckboxesHtml = p.schemaStep2.categoricalCols.map(col => {
            const checked = !!cfg.selectedTextCols[col];
            const colArg = escapeJsArg(col);
            return `
            <label class="chk-item ${checked ? 'checked' : ''}">
                <input type="checkbox" ${checked ? 'checked' : ''} onchange="toggleTextCol('${colArg}', this.checked)">
                <span>${escapeHtml(col)}</span>
            </label>`;
        }).join('');

        const textLogRowsHtml = p.textStandardizationLogs.map(t => `
            <tr>
                <td><strong>${escapeHtml(t.column)}</strong></td>
                <td class="cell-warn">${t.beforeCount} variasi (${escapeHtml(t.beforeSamples.join(', '))})</td>
                <td class="cell-clean">${t.afterCount} variasi (${escapeHtml(t.afterSamples.join(', '))})</td>
            </tr>
        `).join('');

        const numScaleRowsHtml = p.schemaStep2.numericCols.map(col => {
            const sc = cfg.scaleMultipliers[col] || { enabled: false, factor: 1000, mode: 'new' };
            const colArg = escapeJsArg(col);
            return `<tr>
                <td>
                    <label class="chk-item ${sc.enabled ? 'checked' : ''}">
                        <input type="checkbox" ${sc.enabled ? 'checked' : ''} onchange="updateScaleMultiplier('${colArg}', 'enabled', this.checked)">
                        <span>${escapeHtml(col)}</span>
                    </label>
                </td>
                <td>
                    <input type="number" class="form-input input-compact" value="${sc.factor}" step="100" onchange="updateScaleMultiplier('${colArg}', 'factor', this.value)">
                </td>
                <td>
                    <select class="form-select select-compact" onchange="updateScaleMultiplier('${colArg}', 'mode', this.value)">
                        <option value="new" ${sc.mode === 'new' ? 'selected' : ''}>Kolom Baru (${escapeHtml(col)} Setara)</option>
                        <option value="overwrite" ${sc.mode === 'overwrite' ? 'selected' : ''}>Timpa Kolom Asli</option>
                    </select>
                </td>
            </tr>`;
        }).join('');

        htmlBlocks.push(`
        <section class="stage-panel" id="stage-3">
            <div class="stage-header">
                <div>
                    <h2>3. Tahap 2: Dynamic Data Integration (Standarisasi Teks &amp; Skala)</h2>
                    <p>Menyeragamkan penulisan teks pada kolom kategorikal serta menyetarakan perbedaan skala satuan pada kolom numerik.</p>
                </div>
                <span class="badge badge-ok">Format Teks: ${escapeHtml(cfg.textCaseMode)}</span>
            </div>

            <div class="two-col" style="margin-bottom:0;">
                <div class="control-card no-mb">
                    <h4>
                        <span>A. Standarisasi Teks Kategorikal</span>
                        <select class="form-select select-compact" onchange="updateTextCaseMode(this.value)">
                            <option value="UPPERCASE" ${cfg.textCaseMode === 'UPPERCASE' ? 'selected' : ''}>UPPERCASE</option>
                            <option value="lowercase" ${cfg.textCaseMode === 'lowercase' ? 'selected' : ''}>lowercase</option>
                            <option value="Title Case" ${cfg.textCaseMode === 'Title Case' ? 'selected' : ''}>Title Case</option>
                        </select>
                    </h4>
                    <div class="checkbox-grid" style="margin-bottom:14px;">
                        ${catCheckboxesHtml || '<em class="cell-muted">Tidak ada kolom teks</em>'}
                    </div>
                    <div class="table-wrap">
                        <table class="data-table">
                            <thead>
                                <tr><th>Kolom</th><th>Sebelum</th><th>Sesudah</th></tr>
                            </thead>
                            <tbody>${textLogRowsHtml || '<tr><td colspan="3" class="cell-muted">Pilih minimal 1 kolom teks</td></tr>'}</tbody>
                        </table>
                    </div>
                </div>

                <div class="control-card no-mb">
                    <h4>B. Penyetaraan Satuan / Skala Numerik</h4>
                    <p class="control-desc">
                        Pilih kolom numerik yang memiliki perbedaan skala (misal Jutaan, Ribuan, atau Ton) untuk dikalikan faktor pengali.
                    </p>
                    <div class="table-wrap">
                        <table class="data-table">
                            <thead>
                                <tr>
                                    <th>Kolom Numerik</th>
                                    <th>Faktor Pengali</th>
                                    <th>Penyimpanan</th>
                                </tr>
                            </thead>
                            <tbody>${numScaleRowsHtml || '<tr><td colspan="3" class="cell-muted">Tidak ada kolom numerik</td></tr>'}</tbody>
                        </table>
                    </div>
                </div>
            </div>
            ${renderStageFooter(3)}
        </section>`);
    }

    // STAGE 4: TAHAP 3 — DYNAMIC DATA TRANSFORMATION
    if (s === 0 || s === 4) {
        const binCheckboxesHtml = p.schemaStep3.numericCols.map(col => {
            const checked = !!cfg.selectedBinningCols[col];
            const colArg = escapeJsArg(col);
            return `
            <label class="chk-item ${checked ? 'checked' : ''}">
                <input type="checkbox" ${checked ? 'checked' : ''} onchange="toggleTransformCol('binning', '${colArg}', this.checked)">
                <span>${escapeHtml(col)} &rarr; Kelas ${escapeHtml(col)}</span>
            </label>`;
        }).join('');

        const normCheckboxesHtml = p.schemaStep3.numericCols.map(col => {
            const checked = !!cfg.selectedMinMaxCols[col];
            const colArg = escapeJsArg(col);
            return `
            <label class="chk-item ${checked ? 'checked' : ''}">
                <input type="checkbox" ${checked ? 'checked' : ''} onchange="toggleTransformCol('minmax', '${colArg}', this.checked)">
                <span>${escapeHtml(col)} &rarr; Normalisasi ${escapeHtml(col)}</span>
            </label>`;
        }).join('');

        const transRowsHtml = p.transformationLogs.map(t => {
            let distText = '&ndash;';
            if (t.counts) {
                distText = `K1: ${t.counts[1]} &middot; K2: ${t.counts[2]} &middot; K3: ${t.counts[3]} &middot; K4: ${t.counts[4]}`;
            }
            return `<tr>
                <td><strong>${escapeHtml(t.sourceCol)}</strong></td>
                <td class="cell-clean"><strong>${escapeHtml(t.newCol)}</strong></td>
                <td><span class="badge badge-impute">${escapeHtml(t.method)}</span></td>
                <td>${escapeHtml(t.rangeInfo)}</td>
                <td>${distText}</td>
            </tr>`;
        }).join('');

        htmlBlocks.push(`
        <section class="stage-panel" id="stage-4">
            <div class="stage-header">
                <div>
                    <h2>4. Tahap 3: Dynamic Data Transformation (Interval 1&ndash;4 &amp; Min-Max)</h2>
                    <p>Mengubah nilai numerik kontinu menjadi Kelas Interval Berjenjang (1&ndash;4) serta Min-Max Normalization [0.0 &ndash; 1.0].</p>
                </div>
                <span class="badge badge-ok">${p.transformationLogs.length} Kolom Transformasi</span>
            </div>

            <div class="two-col">
                <div class="control-card no-mb">
                    <h4>
                        <span>a) Interval Binning (Kelas 1&ndash;4)</span>
                        <select class="form-select select-compact" onchange="updateBinningFormat(this.value)">
                            <option value="number" ${cfg.binningFormat === 'number' ? 'selected' : ''}>Angka 1, 2, 3, 4</option>
                            <option value="label" ${cfg.binningFormat === 'label' ? 'selected' : ''}>Label (1 - Rendah .. 4 - Sangat Tinggi)</option>
                        </select>
                    </h4>
                    <div class="checkbox-grid">
                        ${binCheckboxesHtml}
                    </div>
                </div>

                <div class="control-card no-mb">
                    <h4>b) Min-Max Normalization (0.0 &ndash; 1.0)</h4>
                    <div class="checkbox-grid">
                        ${normCheckboxesHtml}
                    </div>
                </div>
            </div>

            <h4 class="section-heading">Ringkasan Kolom Hasil Transformasi Numerik</h4>
            <div class="table-wrap">
                <table class="data-table">
                    <thead>
                        <tr>
                            <th>Kolom Asal</th>
                            <th>Kolom Baru</th>
                            <th>Metode</th>
                            <th>Rentang Nilai</th>
                            <th>Distribusi Kelas (1&ndash;4)</th>
                        </tr>
                    </thead>
                    <tbody>${transRowsHtml || '<tr><td colspan="5" class="cell-muted">Pilih minimal 1 kolom numerik di atas.</td></tr>'}</tbody>
                </table>
            </div>
            ${renderStageFooter(4)}
        </section>`);
    }

    // STAGE 5: TAHAP 4 — DYNAMIC DATA REDUCTION
    if (s === 0 || s === 5) {
        const allColsHtml = p.step3Headers.map(col => {
            const checked = !!cfg.keptCols[col];
            const colArg = escapeJsArg(col);
            return `
            <label class="chk-item ${checked ? 'checked' : ''}">
                <input type="checkbox" ${checked ? 'checked' : ''} onchange="toggleKeepCol('${colArg}', this.checked)">
                <span>${escapeHtml(col)}</span>
            </label>`;
        }).join('');

        const droppedList = p.step3Headers.filter(h => !cfg.keptCols[h]);

        htmlBlocks.push(`
        <section class="stage-panel" id="stage-5">
            <div class="stage-header">
                <div>
                    <h2>5. Tahap 4: Dynamic Data Reduction (Seleksi Atribut)</h2>
                    <p>Pilih atribut yang relevan untuk dipertahankan sesuai tujuan analisis dan buang kolom yang tidak diperlukan.</p>
                </div>
                <div class="stage-header-actions">
                    <button type="button" class="btn btn-outline btn-sm" onclick="selectAllReductionCols(true)">Pilih Semua</button>
                    <button type="button" class="btn btn-outline btn-sm" onclick="selectAllReductionCols(false)">Rekomendasi Otomatis</button>
                </div>
            </div>

            <div class="control-card">
                <h4>Daftar Atribut (${p.cleanHeaders.length} Dipertahankan &middot; ${droppedList.length} Dibuang)</h4>
                <div class="checkbox-grid tall">
                    ${allColsHtml}
                </div>
            </div>

            <div class="two-col" style="margin-bottom:0;">
                <div class="control-card no-mb">
                    <h4 style="color:var(--accent-teal);">Kolom Dipertahankan (${p.cleanHeaders.length})</h4>
                    <div class="badge-group">
                        ${p.cleanHeaders.map(c => `<span class="badge badge-ok">${escapeHtml(c)}</span>`).join('')}
                    </div>
                </div>
                <div class="control-card no-mb">
                    <h4 style="color:var(--accent-rose);">Kolom Dibuang (${droppedList.length})</h4>
                    <div class="badge-group">
                        ${droppedList.map(c => `<span class="badge badge-drop-col">${escapeHtml(c)}</span>`).join('') || '<em class="cell-muted">Tidak ada kolom yang dibuang</em>'}
                    </div>
                </div>
            </div>
            ${renderStageFooter(5)}
        </section>`);
    }

    // STAGE 6: VALIDASI AKHIR & EKSPOR EXCEL / CSV KOLOM TERPISAH
    if (s === 0 || s === 6) {
        htmlBlocks.push(`
        <section class="stage-panel" id="stage-6">
            <div class="stage-header">
                <div>
                    <h2>6. Validasi Akhir &amp; Ekspor Data Bersih</h2>
                    <p>Seluruh kolom sudah terpisah per atribut dan bersih tanpa tanda garis bawah (<code>_</code>).</p>
                </div>
                <div class="stage-header-actions">
                    <button type="button" class="btn btn-indigo btn-sm" onclick="handleDownloadExcel()">Unduh Excel (.xls)</button>
                    <button type="button" class="btn btn-success btn-sm" onclick="handleDownloadClean()">Unduh CSV Bersih (;)</button>
                </div>
            </div>

            <div class="table-wrap mb-md">
                <table class="data-table">
                    <thead>
                        <tr>
                            <th>Indikator Evaluasi</th>
                            <th>Sebelum Preprocessing</th>
                            <th>Sesudah Preprocessing</th>
                        </tr>
                    </thead>
                    <tbody>
                        <tr>
                            <td><strong>Sumber Dataset</strong></td>
                            <td>${escapeHtml(state.sourceName)}</td>
                            <td class="cell-clean">Siap Uji Algoritma Data Mining</td>
                        </tr>
                        <tr>
                            <td><strong>Total Baris Data</strong></td>
                            <td>${p.initialRowCount} baris</td>
                            <td class="cell-clean">${p.cleanRows.length} baris bersih</td>
                        </tr>
                        <tr>
                            <td><strong>Total Kolom / Atribut</strong></td>
                            <td>${p.initialColCount} kolom</td>
                            <td class="cell-clean">${p.cleanHeaders.length} kolom terpisah rapi</td>
                        </tr>
                        <tr>
                            <td><strong>Baris Duplikat</strong></td>
                            <td class="${p.initialDuplicateCount > 0 ? 'cell-nan' : ''}">${p.initialDuplicateCount} baris duplikat</td>
                            <td class="cell-clean">${p.finalDupCount} duplikat</td>
                        </tr>
                        <tr>
                            <td><strong>Missing Value (NaN/Null)</strong></td>
                            <td class="${p.totalInitialNan > 0 ? 'cell-nan' : ''}">${p.totalInitialNan} sel NaN</td>
                            <td class="cell-clean">${p.finalNanCount} sel NaN</td>
                        </tr>
                    </tbody>
                </table>
            </div>

            <div class="filter-bar">
                <h4>Pratinjau Tabel Data Bersih Akhir</h4>
                <div class="filter-controls">
                    <label for="clean-row-limit">Tampilkan:</label>
                    <select id="clean-row-limit" class="form-select select-compact" onchange="updateCleanTablePreview()">
                        <option value="15">15 Baris</option>
                        <option value="50">50 Baris</option>
                        <option value="100">100 Baris</option>
                        <option value="9999">Semua (${p.cleanRows.length} Baris)</option>
                    </select>
                </div>
            </div>
            <div id="clean-table-holder">
                ${renderDataTable(p.cleanHeaders, p.cleanRows.slice(0, 15))}
            </div>
            ${renderStageFooter(6)}
        </section>`);
    }

    container.innerHTML = htmlBlocks.join('');
    syncStageNavUI();
}

function renderDataTable(headers, rows) {
    if (!headers || headers.length === 0) return '<p class="cell-muted">Tidak ada kolom untuk ditampilkan.</p>';
    const ths = headers.map(h => `<th>${escapeHtml(h)}</th>`).join('');
    const trs = rows.map((r, idx) => {
        const tds = headers.map(h => {
            const val = r[h];
            if (isMissing(val)) return `<td class="cell-nan">NaN</td>`;
            return `<td>${escapeHtml(val)}</td>`;
        }).join('');
        return `<tr><td>${idx + 1}</td>${tds}</tr>`;
    }).join('');

    return `
    <div class="table-wrap">
        <table class="data-table">
            <thead><tr><th>No</th>${ths}</tr></thead>
            <tbody>${trs}</tbody>
        </table>
    </div>`;
}

function recomputeAndRender() {
    state.pipeline = executeDynamicPipeline();
    renderKPIs(state.pipeline);
    renderStages(state.pipeline);
}

window.setStage = function(stageNum, scrollIntoView = false) {
    state.currentStage = stageNum;
    syncStageNavUI();
    renderStages(state.pipeline);
    if (scrollIntoView) {
        const nav = document.querySelector('.pipeline-shell');
        if (nav) nav.scrollIntoView({ behavior: 'smooth', block: 'start' });
    }
};

window.toggleDedupExact = function(checked) {
    state.config.dedupExact = checked;
    recomputeAndRender();
};

window.updatePrimaryKeyCol = function(colName) {
    state.config.primaryKeyCol = colName;
    recomputeAndRender();
};

window.setNanMode = function(mode) {
    state.config.nanMode = mode;
    recomputeAndRender();
};

window.updateAutoNanParam = function(key, val) {
    if (key === 'autoDropColPct' || key === 'autoDropRowPct') {
        state.config[key] = Number(val);
    } else {
        state.config[key] = val;
    }
    recomputeAndRender();
};

window.updateManualNanAction = function(col, action) {
    if (!state.config.manualNanActions[col]) {
        state.config.manualNanActions[col] = { action, customVal: '0' };
    } else {
        state.config.manualNanActions[col].action = action;
    }
    recomputeAndRender();
};

window.updateManualNanCustomVal = function(col, val) {
    if (!state.config.manualNanActions[col]) {
        state.config.manualNanActions[col] = { action: 'custom', customVal: val };
    } else {
        state.config.manualNanActions[col].customVal = val;
    }
    recomputeAndRender();
};

window.toggleTextCol = function(col, checked) {
    state.config.selectedTextCols[col] = checked;
    recomputeAndRender();
};

window.updateTextCaseMode = function(mode) {
    state.config.textCaseMode = mode;
    recomputeAndRender();
};

window.updateScaleMultiplier = function(col, field, value) {
    if (!state.config.scaleMultipliers[col]) {
        state.config.scaleMultipliers[col] = { enabled: false, factor: 1000, mode: 'new' };
    }
    if (field === 'enabled') state.config.scaleMultipliers[col].enabled = Boolean(value);
    else if (field === 'factor') state.config.scaleMultipliers[col].factor = Number(value);
    else if (field === 'mode') state.config.scaleMultipliers[col].mode = value;
    recomputeAndRender();
};

window.toggleTransformCol = function(type, col, checked) {
    if (type === 'binning') state.config.selectedBinningCols[col] = checked;
    else state.config.selectedMinMaxCols[col] = checked;
    recomputeAndRender();
};

window.updateBinningFormat = function(fmt) {
    state.config.binningFormat = fmt;
    recomputeAndRender();
};

window.toggleKeepCol = function(col, checked) {
    state.config.touchedReduction[col] = true;
    state.config.keptCols[col] = checked;
    recomputeAndRender();
};

window.selectAllReductionCols = function(selectAll) {
    if (!state.pipeline) return;
    state.pipeline.step3Headers.forEach(col => {
        if (selectAll) {
            state.config.touchedReduction[col] = true;
            state.config.keptCols[col] = true;
        } else {
            state.config.touchedReduction[col] = false;
        }
    });
    recomputeAndRender();
};

window.updateCleanTablePreview = function() {
    const limit = Number(document.getElementById('clean-row-limit').value || 15);
    const holder = document.getElementById('clean-table-holder');
    if (holder && state.pipeline) {
        holder.innerHTML = renderDataTable(state.pipeline.cleanHeaders, state.pipeline.cleanRows.slice(0, limit));
    }
};

// Menghasilkan CSV dengan pemisah titik koma (;) + UTF-8 BOM agar saat dibuka di Microsoft Excel
// langsung terpisah rapi per kolom (tidak menumpuk di Kolom A dengan koma) dan tanpa tanda "_"
function toExcelReadyCSV(headers, rows) {
    const cleanedHeaders = headers.map(h => cleanColumnHeader(h));
    const lines = [cleanedHeaders.join(';')];
    rows.forEach(r => {
        const line = headers.map(h => {
            const v = r[h] === undefined || r[h] === null ? '' : String(r[h]);
            return v.includes(';') || v.includes('"') ? `"${v.replace(/"/g, '""')}"` : v;
        }).join(';');
        lines.push(line);
    });
    return '\uFEFF' + lines.join('\r\n');
}

// Menghasilkan file Spreadsheet Excel (.xls) asli dengan tabel terpisah per kolom
function toExcelWorkbookHTML(headers, rows) {
    const cleanedHeaders = headers.map(h => cleanColumnHeader(h));
    const thHtml = cleanedHeaders.map(h =>
        `<th style="background:#1e293b;color:#ffffff;font-weight:bold;padding:8px 12px;border:1px solid #cbd5e1;">${h}</th>`
    ).join('');
    const trHtml = rows.map(r => {
        const tds = headers.map(h =>
            `<td style="padding:6px 10px;border:1px solid #e2e8f0;">${r[h] === undefined || r[h] === null ? '' : r[h]}</td>`
        ).join('');
        return `<tr>${tds}</tr>`;
    }).join('\n');

    return `<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel" xmlns="http://www.w3.org/TR/REC-html40">
<head><meta charset="UTF-8"><!--[if gte mso 9]><xml><x:ExcelWorkbook><x:ExcelWorksheets><x:ExcelWorksheet><x:Name>Dataset Bersih</x:Name><x:WorksheetOptions><x:DisplayGridlines/></x:WorksheetOptions></x:ExcelWorksheet></x:ExcelWorksheets></x:ExcelWorkbook></xml><![endif]--></head>
<body><table><thead><tr>${thHtml}</tr></thead><tbody>${trHtml}</tbody></table></body></html>`;
}

function downloadBlob(filename, content, mimeType) {
    const blob = new Blob([content], { type: mimeType });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
}

window.handleDownloadClean = function() {
    if (!state.pipeline) return;
    const csv = toExcelReadyCSV(state.pipeline.cleanHeaders, state.pipeline.cleanRows);
    downloadBlob('dataset_bersih.csv', csv, 'text/csv;charset=utf-8;');
    showToast('File CSV bersih berhasil diunduh');
};

window.handleDownloadExcel = function() {
    if (!state.pipeline) return;
    const xls = toExcelWorkbookHTML(state.pipeline.cleanHeaders, state.pipeline.cleanRows);
    downloadBlob('dataset_bersih_excel.xls', xls, 'application/vnd.ms-excel;charset=utf-8;');
    showToast('File Excel (.xls) berhasil diunduh');
};

window.handleDownloadDirty = function() {
    if (!state.rawCsvText) return;
    downloadBlob('dataset_mentah.csv', state.rawCsvText, 'text/csv;charset=utf-8;');
};

window.handlePresetChange = async function(presetKey) {
    if (presetKey === 'sales') {
        let csvText = window.DEFAULT_DIRTY_CSV || '';
        if (!csvText) {
            try {
                const res = await fetch('data/dataset_kotor.csv');
                if (res.ok) csvText = await res.text();
            } catch (e) {}
        }
        initDynamicConfigForDataset(csvText, 'Transaksi Penjualan (data/dataset_kotor.csv)');
    } else if (presetKey === 'coffee') {
        initDynamicConfigForDataset(generateTopicCSV('coffee'), 'Kualitas Kopi (Coffee Quality Dataset)');
    } else if (presetKey === 'health') {
        initDynamicConfigForDataset(generateTopicCSV('health'), 'Kesehatan Pasien (Medical Checkup Dataset)');
    } else if (presetKey === 'academic') {
        initDynamicConfigForDataset(generateTopicCSV('academic'), 'Akademik Mahasiswa (Student Performance)');
    }
    recomputeAndRender();
    showToast(`Dataset dimuat: ${state.sourceName}`);
};

window.handleFileUpload = function(event) {
    const file = event.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = function(e) {
        initDynamicConfigForDataset(e.target.result, `${file.name} (File CSV Pengguna)`);
        recomputeAndRender();
        showToast(`Berhasil memuat ${file.name}`);
    };
    reader.readAsText(file);
};

async function initApp() {
    let csvText = '';
    try {
        const res = await fetch('data/dataset_kotor.csv');
        if (res.ok) csvText = await res.text();
    } catch (err) {}
    if (!csvText && window.DEFAULT_DIRTY_CSV) {
        csvText = window.DEFAULT_DIRTY_CSV;
    }
    initDynamicConfigForDataset(csvText, 'Transaksi Penjualan (data/dataset_kotor.csv)');
    recomputeAndRender();
}

document.addEventListener('DOMContentLoaded', initApp);

