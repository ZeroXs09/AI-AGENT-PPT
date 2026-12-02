import JSZip from 'jszip';

/**
 * Spreadsheet Analyzer (CSV & XLSX) untuk FlyPtx.
 * Mengekstrak baris/kolom, menghitung statistik ringkas (Sum, Avg, Min, Max),
 * dan menyiapkan dataset grafik agar AI menghasilkan slide chart & tabel yang akurat.
 */

function decodeXmlEntities(str) {
    return String(str || '')
        .replace(/&amp;/g, '&')
        .replace(/&lt;/g, '<')
        .replace(/&gt;/g, '>')
        .replace(/&quot;/g, '"')
        .replace(/&apos;/g, "'");
}

function parseNumericValue(raw) {
    if (typeof raw === 'number' && Number.isFinite(raw)) {
        return { num: raw, unit: '' };
    }
    const str = String(raw ?? '').trim();
    if (!str) return null;

    let unit = '';
    if (str.includes('%')) unit = '%';
    else if (/rp/i.test(str)) unit = 'Rp';
    else if (/usd|\$/i.test(str)) unit = 'USD';

    // Bersihkan simbol mata uang/persen dan spasi
    let cleaned = str.replace(/Rp|USD|\$|%|\s/gi, '');
    if (!/^-?[\d.,]+$/.test(cleaned)) return null;

    // Tangani pemisah ribuan vs desimal (heuristik Indonesia vs US)
    const dotCount = (cleaned.match(/\./g) || []).length;
    const commaCount = (cleaned.match(/,/g) || []).length;

    if (dotCount > 1 && commaCount === 0) {
        cleaned = cleaned.replace(/\./g, '');
    } else if (commaCount > 1 && dotCount === 0) {
        cleaned = cleaned.replace(/,/g, '');
    } else if (dotCount === 1 && commaCount === 1) {
        if (cleaned.lastIndexOf(',') > cleaned.lastIndexOf('.')) {
            cleaned = cleaned.replace(/\./g, '').replace(',', '.');
        } else {
            cleaned = cleaned.replace(/,/g, '');
        }
    } else if (commaCount === 1 && dotCount === 0) {
        const afterComma = cleaned.split(',')[1] || '';
        cleaned = afterComma.length === 3 ? cleaned.replace(',', '') : cleaned.replace(',', '.');
    } else if (dotCount === 1 && commaCount === 0) {
        const afterDot = cleaned.split('.')[1] || '';
        if (afterDot.length === 3 && cleaned.replace('.', '').length >= 4) {
            cleaned = cleaned.replace('.', '');
        }
    }

    const num = Number(cleaned);
    return Number.isFinite(num) ? { num, unit } : null;
}

export function parseCsvText(csvText) {
    const text = String(csvText || '').replace(/^\uFEFF/, '').trim();
    if (!text) return [];

    const firstLine = text.split(/\r?\n/)[0] || '';
    const commaCount = (firstLine.match(/,/g) || []).length;
    const semiCount = (firstLine.match(/;/g) || []).length;
    const tabCount = (firstLine.match(/\t/g) || []).length;
    const delimiter = tabCount > commaCount && tabCount > semiCount
        ? '\t'
        : semiCount > commaCount ? ';' : ',';

    const rows = [];
    let row = [];
    let cell = '';
    let inQuotes = false;

    for (let i = 0; i < text.length; i += 1) {
        const ch = text[i];
        const next = text[i + 1];
        if (ch === '"') {
            if (inQuotes && next === '"') {
                cell += '"';
                i += 1;
            } else {
                inQuotes = !inQuotes;
            }
        } else if (ch === delimiter && !inQuotes) {
            row.push(cell.trim());
            cell = '';
        } else if ((ch === '\n' || ch === '\r') && !inQuotes) {
            if (ch === '\r' && next === '\n') i += 1;
            row.push(cell.trim());
            if (row.some(c => c !== '')) rows.push(row);
            row = [];
            cell = '';
        } else {
            cell += ch;
        }
    }
    row.push(cell.trim());
    if (row.some(c => c !== '')) rows.push(row);

    return rows;
}

function colRefToIndex(ref) {
    const letters = String(ref || '').replace(/[0-9]/g, '').toUpperCase();
    let idx = 0;
    for (let i = 0; i < letters.length; i += 1) {
        idx = idx * 26 + (letters.charCodeAt(i) - 64);
    }
    return Math.max(0, idx - 1);
}

export async function extractXlsxRows(buffer) {
    const zip = await JSZip.loadAsync(buffer);

    // 1. Baca sharedStrings.xml jika ada
    const sharedStrings = [];
    const ssFile = zip.file('xl/sharedStrings.xml');
    if (ssFile) {
        const ssXml = await ssFile.async('string');
        const siMatches = [...ssXml.matchAll(/<si[^>]*>([\s\S]*?)<\/si>/gi)];
        for (const m of siMatches) {
            const tParts = [...m[1].matchAll(/<t[^>]*>([\s\S]*?)<\/t>/gi)].map(tm => decodeXmlEntities(tm[1]));
            sharedStrings.push(tParts.join('').trim());
        }
    }

    // 2. Cari sheet pertama
    const sheetPaths = Object.keys(zip.files)
        .filter(name => /^xl\/worksheets\/sheet\d+\.xml$/i.test(name))
        .sort();
    if (!sheetPaths.length) {
        throw new Error('File XLSX tidak memiliki worksheet yang valid.');
    }

    const sheetXml = await zip.file(sheetPaths[0]).async('string');
    const rowMatches = [...sheetXml.matchAll(/<row[^>]*>([\s\S]*?)<\/row>/gi)];
    const rows = [];

    for (const rm of rowMatches) {
        const rowArr = [];
        const cellMatches = [...rm[1].matchAll(/<c\b([^>]*)>([\s\S]*?)<\/c>/gi)];
        for (const cm of cellMatches) {
            const attrs = cm[1] || '';
            const body = cm[2] || '';
            const refMatch = attrs.match(/\br=["']([A-Z]+\d+)["']/i);
            const typeMatch = attrs.match(/\bt=["']([^"']+)["']/i);
            const colIdx = refMatch ? colRefToIndex(refMatch[1]) : rowArr.length;
            const cellType = typeMatch ? typeMatch[1] : '';

            let val = '';
            if (cellType === 'inlineStr') {
                const tMatch = body.match(/<t[^>]*>([\s\S]*?)<\/t>/i);
                val = tMatch ? decodeXmlEntities(tMatch[1]).trim() : '';
            } else {
                const vMatch = body.match(/<v[^>]*>([\s\S]*?)<\/v>/i);
                const rawVal = vMatch ? vMatch[1].trim() : '';
                if (cellType === 's') {
                    const idx = Number(rawVal);
                    val = Number.isInteger(idx) && sharedStrings[idx] !== undefined ? sharedStrings[idx] : rawVal;
                } else if (cellType === 'b') {
                    val = rawVal === '1' ? 'TRUE' : 'FALSE';
                } else {
                    val = decodeXmlEntities(rawVal);
                }
            }
            rowArr[colIdx] = val;
        }
        if (rowArr.some(c => c !== undefined && c !== '')) {
            rows.push(rowArr.map(c => (c === undefined ? '' : String(c))));
        }
    }

    return rows;
}

export function analyzeTabularData(rows, filename = 'data.csv') {
    if (!Array.isArray(rows) || rows.length < 2) {
        throw new Error('Data tabel kosong atau minimal harus memiliki 1 baris header dan 1 baris data.');
    }

    const headers = rows[0].map((h, i) => String(h || '').trim() || `Kolom ${i + 1}`);
    const dataRows = rows.slice(1).filter(r => r.some(c => String(c || '').trim() !== ''));
    if (!dataRows.length) {
        throw new Error('Tidak ada baris data yang ditemukan di spreadsheet.');
    }

    const colCount = headers.length;
    const numericCols = [];
    let labelColIdx = 0;

    for (let c = 0; c < colCount; c += 1) {
        let numCount = 0;
        let nonEmpty = 0;
        const nums = [];
        let detectedUnit = '';

        for (const r of dataRows) {
            const raw = r[c];
            if (raw === undefined || String(raw).trim() === '') continue;
            nonEmpty += 1;
            const parsed = parseNumericValue(raw);
            if (parsed) {
                numCount += 1;
                nums.push({ label: String(r[labelColIdx] ?? `Item ${nums.length + 1}`).trim(), value: parsed.num });
                if (!detectedUnit && parsed.unit) detectedUnit = parsed.unit;
            }
        }

        if (nonEmpty > 0 && numCount / nonEmpty >= 0.6 && nums.length >= 2) {
            const valuesOnly = nums.map(n => n.value);
            const sum = valuesOnly.reduce((a, b) => a + b, 0);
            const avg = sum / valuesOnly.length;
            const maxItem = nums.reduce((best, cur) => (cur.value > best.value ? cur : best), nums[0]);
            const minItem = nums.reduce((best, cur) => (cur.value < best.value ? cur : best), nums[0]);
            numericCols.push({
                index: c,
                name: headers[c],
                unit: detectedUnit,
                count: nums.length,
                sum: Math.round(sum * 100) / 100,
                avg: Math.round(avg * 100) / 100,
                min: minItem,
                max: maxItem,
                points: nums,
            });
        } else if (c === 0 || (labelColIdx === 0 && nonEmpty > 0 && numCount === 0)) {
            labelColIdx = c;
        }
    }

    // Buat dataset grafik siap pakai (maksimal 3 grafik, masing-masing maks 8 label)
    const chartDatasets = numericCols.slice(0, 3).map(col => {
        const sliced = dataRows.slice(0, 8);
        const labels = [];
        const values = [];
        for (let i = 0; i < sliced.length; i += 1) {
            const lbl = String(sliced[i][labelColIdx] || `Baris ${i + 1}`).trim().slice(0, 24);
            const parsed = parseNumericValue(sliced[i][col.index]);
            if (parsed) {
                labels.push(lbl);
                values.push(Math.round(parsed.num * 100) / 100);
            }
        }
        return {
            title: col.name,
            labels,
            values,
            unit: col.unit || '',
        };
    }).filter(ds => ds.labels.length >= 2);

    const lines = [];
    lines.push(`=== RINGKASAN DATA SPREADSHEET: ${filename} ===`);
    lines.push(`Total baris data: ${dataRows.length}, Total kolom: ${colCount}`);
    lines.push(`Kolom: ${headers.join(' | ')}`);
    lines.push('');

    if (numericCols.length) {
        lines.push('STATISTIK TERHITUNG (GUNAKAN ANGKA PERSIS INI):');
        numericCols.forEach(col => {
            const u = col.unit ? ` ${col.unit}` : '';
            lines.push(`- ${col.name}: Total=${col.sum}${u}, Rata-rata=${col.avg}${u}, Tertinggi=${col.max.value}${u} (${col.max.label}), Terendah=${col.min.value}${u} (${col.min.label})`);
        });
        lines.push('');
    }

    lines.push('TABEL DATA (MAKSIMAL 35 BARIS):');
    lines.push(headers.join(' | '));
    dataRows.slice(0, 35).forEach(r => {
        lines.push(headers.map((_, i) => String(r[i] ?? '').trim()).join(' | '));
    });

    if (chartDatasets.length) {
        lines.push('');
        lines.push(`[SUGGESTED_CHARTS_JSON]: ${JSON.stringify(chartDatasets)}`);
    }

    return {
        extractedText: lines.join('\n'),
        rowCount: dataRows.length,
        colCount,
        chartCount: chartDatasets.length,
    };
}
