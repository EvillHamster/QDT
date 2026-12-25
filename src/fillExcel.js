import ExcelJS from 'exceljs';

const PARAMS = [
  [17, 'ML 1+  4'],
  [19, 'Scorch Time @ Ts  5'],
  [20, 'Scorch Time @ Ts35'],
  [22, 'S` Min'],
  [23, 'S` Max'],
  [24, 'Scorch Time (TS  2)'],
  [25, 'TC 10'],
  [26, 'TC 50'],
  [27, 'TC 60'],
  [28, 'TC 90'],
];

const norm = (s) => String(s).replace(/\s+/g, ' ').trim();

function formatDate(iso) {
  if (!iso) return '';
  const m = String(iso).match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!m) return '';
  return `${m[3]}.${m[2]}.${m[1]}`;
}

function copyCellStyle(src, dst) {
  dst.style = JSON.parse(JSON.stringify(src.style || {}));
  dst.numFmt = src.numFmt;
}

function applyColStyle(ws, srcCol, dstCol, maxRow = 110) {
  for (let r = 1; r <= maxRow; r++) {
    copyCellStyle(ws.getCell(r, srcCol), ws.getCell(r, dstCol));
  }
  ws.getColumn(dstCol).width = ws.getColumn(srcCol).width;
}

function hasAvgTemplate(ws, r, srcAveCol) {
  const v = ws.getCell(r, srcAveCol).value;
  if (v == null) return false;
  if (typeof v === 'object' && v.formula) return true;
  return false;
}

export async function fillExcel(templateBuffer, jsonText) {
  const raw = JSON.parse(jsonText);

  const byAlt = new Map();
  for (const row of raw) {
    const alt = row['Pallets → Alt Code'];
    const sample = row['Samples → Sample Code Number'];
    if (!alt || sample == null) continue;

    if (!byAlt.has(alt)) byAlt.set(alt, new Map());
    const sm = byAlt.get(alt);
    const sampleKey = Number(sample);

    if (!sm.has(sampleKey)) {
      sm.set(sampleKey, {
        values: {},
        date: formatDate(row['Measure Timestamp'] || row['Samples → Sample Timestamp']),
      });
    }
    const rec = sm.get(sampleKey);
    {
      const v = row['Value (minutes)'];
      const n = Number(v);
      rec.values[norm(row['Tag Name'])] =
        v != null && Number.isFinite(n) ? Math.round(n * 100) / 100 : v;
    }
    if (!rec.date) {
      rec.date = formatDate(row['Measure Timestamp'] || row['Samples → Sample Timestamp']);
    }
  }

  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(templateBuffer);

  const ws = wb.getWorksheet('lab data') || wb.worksheets[0];
  ws.conditionalFormattings = [];

  const SRC_SAMPLE_COL = 10;
  const SRC_AVE_COL = 13;

  let lastNumCol = 9;
  const maxCol = Math.max(ws.columnCount, 20);
  for (let c = 10; c <= maxCol; c++) {
    const v = ws.getCell(5, c).value;
    const num = typeof v === 'number' ? v : Number(String(v ?? '').trim());
    if (String(v ?? '').trim() !== '' && Number.isFinite(num)) {
      lastNumCol = c;
    }
  }

  let col = lastNumCol >= 10 ? lastNumCol + 2 : 10;

  for (const [alt, sm] of byAlt.entries()) {
    const samples = [...sm.keys()].sort((a, b) => a - b);
    const n = samples.length;

    ws.getCell(2, col).value = alt;

    for (let i = 0; i < n; i++) {
      const c = col + i;
      if (c !== SRC_SAMPLE_COL) applyColStyle(ws, SRC_SAMPLE_COL, c);

      const s = samples[i];
      const rec = sm.get(s);

      ws.getCell(4, c).value = rec.date;
      ws.getCell(5, c).value = s;

      for (const [rowIdx, tag] of PARAMS) {
        const val = rec.values[norm(tag)];
        ws.getCell(rowIdx, c).value = val != null ? val : null;
      }
    }

    const aveCol = col + n;
    if (aveCol !== SRC_AVE_COL) applyColStyle(ws, SRC_AVE_COL, aveCol);

    ws.getCell(5, aveCol).value = 'AVE';

    const c1 = ws.getColumn(col).letter;
    const c2 = ws.getColumn(col + n - 1).letter;

    for (let r = 9; r <= 109; r++) {
      if (!hasAvgTemplate(ws, r, SRC_AVE_COL)) {
        ws.getCell(r, aveCol).value = null;
        continue;
      }
      ws.getCell(r, aveCol).value = { formula: `AVERAGE(${c1}${r}:${c2}${r})` };
    }

    col = aveCol + 1;
  }

  return await wb.xlsx.writeBuffer();
}
