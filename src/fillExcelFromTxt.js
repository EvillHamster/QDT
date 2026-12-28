import ExcelJS from 'exceljs';
import { txtToJson } from './txtToJson.js';

export const TXT_MAPPINGS = {
  '1420': [[30, 'ML'], [31, 'MH'], [32, 'ts1'], [33, 'ts2'], [34, 't10'], [35, 't50'], [36, 't90']],
  '1000': [[38, 'Mod. 50%'], [39, 'Mod. 100%'], [40, 'Mod. 200%'], [41, 'Mod. 300%'], [42, 'TS'], [43, 'E']],
  '1500': [[44, 'Hardness Med']],
  '1990': [[77, 'X mean'], [78, 'Y mean']],
  '51001': [[7, 'МB А'], [8, 'МB В'], [9, 'МB C'], [10, 'FB (PMDR)'], [11, 'FB (вулк.)']],
};

export const RHEOMETER_ROWS = TXT_MAPPINGS['1420'];

const RED = 'FFFF0000';
const BLACK = 'FF000000';

const round2 = (v) => {
  const n = Number(v);
  if (!Number.isFinite(n)) return v;
  return Math.round(n * 100) / 100;
};

function checkLimit(v, lower, upper) {
  if (lower != null && v < lower) return { out: true, arrow: '↓', diff: lower - v };
  if (upper != null && v > upper) return { out: true, arrow: '↑', diff: v - upper };
  return { out: false };
}

function toRawRows(records) {
  const map = new Map();

  for (const r of records) {
    const k = `${r.name}|${r.sampleCodeNumber}|${r.testcode}|${r.test}|${r.remark}|${r.status}`;

    if (!map.has(k)) {
      map.set(k, {
        name: r.name,
        sampleCodeNumber: r.sampleCodeNumber,
        testcode: r.testcode,
        test: r.test,
        status: r.status,
        remark: r.remark,
        values: {},
        limits: {},
      });
    }

    const row = map.get(k);
    row.values[r.tag] = r.value;
    row.limits[r.tag] = { lower: r.lower, upper: r.upper };
  }

  return [...map.values()];
}

function resolveTestcodeGroup(rows) {
  const passRow = rows.find((r) => /^pass$/i.test(r.status));

  if (passRow) {
    return { status: 'Pass', values: { ...passRow.values }, limits: passRow.limits };
  }

  const fails = rows.filter((r) => /^fail$/i.test(r.status));

  if (fails.length) {
    const limits = fails[0].limits || {};
    const values = {};
    const tags = new Set();

    fails.forEach((f) => Object.keys(f.values).forEach((t) => tags.add(t)));

    for (const tag of tags) {
      const limit = limits[tag] || {};
      const candidates = [];

      for (const f of fails) {
        const v = f.values[tag];
        if (v == null || v === '') continue;
        const num = Number(v);
        if (!Number.isFinite(num)) continue;
        candidates.push(num);
      }

      if (!candidates.length) continue;

      let chosen = candidates[0];

      if (limit.lower != null || limit.upper != null) {
        let bestDist = Infinity;

        for (const c of candidates) {
          let dist = Infinity;
          if (limit.lower != null) dist = Math.min(dist, Math.abs(c - limit.lower));
          if (limit.upper != null) dist = Math.min(dist, Math.abs(c - limit.upper));

          if (dist < bestDist) {
            bestDist = dist;
            chosen = c;
          }
        }
      }

      values[tag] = chosen;
    }

    return { status: 'Fail', values, limits };
  }

  return { status: rows[0].status, values: { ...rows[0].values }, limits: rows[0].limits };
}

const stripColorTags = (numFmt) => {
  if (typeof numFmt !== 'string') return numFmt;
  return numFmt.replace(/\[[^\]]+\]/g, '');
};

export async function fillExcelFromTxt(templateBuffer, txt) {
  const records = txtToJson(txt);
  const rawRows = toRawRows(records);

  const byTestcode = new Map();

  for (const r of rawRows) {
    if (r.sampleCodeNumber == null) continue;

    const key = `${r.name}|${r.sampleCodeNumber}|${r.testcode}`;

    if (!byTestcode.has(key)) {
      byTestcode.set(key, {
        name: r.name,
        sampleCodeNumber: r.sampleCodeNumber,
        testcode: r.testcode,
        rows: [],
      });
    }

    byTestcode.get(key).rows.push(r);
  }

  const bySample = new Map();

  for (const g of byTestcode.values()) {
    const resolved = resolveTestcodeGroup(g.rows);
    const sampleKey = `${g.name}|${g.sampleCodeNumber}`;

    if (!bySample.has(sampleKey)) {
      bySample.set(sampleKey, {
        name: g.name,
        sampleCodeNumber: g.sampleCodeNumber,
        tests: [],
      });
    }

    bySample.get(sampleKey).tests.push({
      testcode: g.testcode,
      status: resolved.status,
      values: resolved.values,
      limits: resolved.limits,
    });
  }

  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(templateBuffer);

  const ws = wb.getWorksheet('lab data') || wb.worksheets[0];
  ws.conditionalFormattings = [];

  // ---- лимиты C/D ----
  const globalLimits = new Map();

  for (const sampleGroup of bySample.values()) {
    for (const t of sampleGroup.tests) {
      const mapping = TXT_MAPPINGS[t.testcode];
      if (!mapping) continue;

      for (const [rowIdx, tag] of mapping) {
        const lim = t.limits?.[tag] || {};

        if (lim.lower != null || lim.upper != null) {
          if (!globalLimits.has(rowIdx)) globalLimits.set(rowIdx, { lower: null, upper: null });
          const g = globalLimits.get(rowIdx);
          if (g.lower == null && lim.lower != null) g.lower = lim.lower;
          if (g.upper == null && lim.upper != null) g.upper = lim.upper;
        }
      }
    }
  }

  const allRows = new Map();

  for (const mapping of Object.values(TXT_MAPPINGS)) {
    for (const [rowIdx, tag] of mapping) allRows.set(rowIdx, tag);
  }

  for (const [rowIdx] of allRows) {
    const g = globalLimits.get(rowIdx) || {};
    const fontSrc = ws.getCell(rowIdx, 1).font || ws.getCell(rowIdx, 2).font || {};
    const cCell = ws.getCell(rowIdx, 3);
    const dCell = ws.getCell(rowIdx, 4);

    cCell.value = g.lower != null ? round2(g.lower) : '-';
    dCell.value = g.upper != null ? round2(g.upper) : '-';

    cCell.font = { ...fontSrc, size: 11, color: { argb: BLACK } };
    dCell.font = { ...fontSrc, size: 11, color: { argb: BLACK } };
  }

  function findSampleCol(sampleCodeNumber) {
    const target = String(sampleCodeNumber ?? '').trim();
    if (!target) return null;

    const maxCol = Math.max(ws.columnCount, 30);

    for (let c = 10; c <= maxCol; c++) {
      const v = ws.getCell(5, c).value;
      if (v == null) continue;

      const s = typeof v === 'object' && v.result != null ? v.result : v;
      if (String(s).trim() === target) return c;
    }

    return null;
  }

  function findNextFreeSampleCol() {
    let last = 9;
    const maxCol = Math.max(ws.columnCount, 30);

    for (let c = 10; c <= maxCol; c++) {
      const v = ws.getCell(5, c).value;
      if (v != null && String(v).trim() !== '') last = c;
    }

    return last + 1;
  }

  function copyColStyle(srcCol, dstCol) {
    const maxRow = 110;

    for (let r = 1; r <= maxRow; r++) {
      const src = ws.getCell(r, srcCol);
      const dst = ws.getCell(r, dstCol);

      dst.style = JSON.parse(JSON.stringify(src.style || {}));
      dst.numFmt = stripColorTags(src.numFmt);
    }

    ws.getColumn(dstCol).width = ws.getColumn(srcCol).width;
  }

  // ---- значения ----
  for (const sampleGroup of bySample.values()) {
    let c = findSampleCol(sampleGroup.sampleCodeNumber);

    if (!c) {
      c = findNextFreeSampleCol();

      if (c !== 10) copyColStyle(10, c);

      ws.getCell(5, c).value = sampleGroup.sampleCodeNumber;
    }

    const isJName = /\s-\sJ\d+/i.test(sampleGroup.name);
    const curName = ws.getCell(2, c).value;

    if (isJName) {
      ws.getCell(2, c).value = sampleGroup.name;
    } else if (curName == null || String(curName).trim() === '') {
      ws.getCell(2, c).value = sampleGroup.name;
    }

    const testsByCode = new Map(sampleGroup.tests.map((t) => [t.testcode, t]));

    for (const [testcode, mapping] of Object.entries(TXT_MAPPINGS)) {
      const tc = testsByCode.get(testcode);

      for (const [rowIdx, tag] of mapping) {
        const raw = tc?.values?.[tag];
        const limit = tc?.limits?.[tag] || {};
        const cell = ws.getCell(rowIdx, c);

        if (raw == null || raw === '') {
          cell.value = '-';
          cell.font = { name: 'Calibri', size: 11, color: { argb: BLACK }, bold: false };
          continue;
        }

        const num = Number(raw);

        if (!Number.isFinite(num)) {
          cell.value = raw;
          cell.font = { name: 'Calibri', size: 11, color: { argb: BLACK }, bold: false };
          continue;
        }

        const rounded = round2(num);
        const chk = checkLimit(rounded, limit.lower, limit.upper);

        cell.numFmt = stripColorTags(cell.numFmt);

        if (chk.out) {
          cell.value = rounded;
          cell.font = { name: 'Calibri', size: 11, color: { argb: RED }, bold: true };
        } else {
          cell.value = rounded;
          cell.font = { name: 'Calibri', size: 11, color: { argb: BLACK }, bold: false };
        }
      }
    }
  }

  // ---- Условное форматирование по числовым лимитам (число < C или > D => красный) ----
  const lastCol = Math.max(ws.columnCount, 30);
  const lastColLetter = ws.getColumn(lastCol).letter;

  for (const [rowIdx, g] of globalLimits.entries()) {
    const rules = [];

    if (g.lower != null) {
      rules.push({
        type: 'cellIs',
        operator: 'lessThan',
        formulae: [`$C${rowIdx}`],
        priority: 1,
        style: { font: { color: { argb: RED }, bold: true } },
      });
    }

    if (g.upper != null) {
      rules.push({
        type: 'cellIs',
        operator: 'greaterThan',
        formulae: [`$D${rowIdx}`],
        priority: 2,
        style: { font: { color: { argb: RED }, bold: true } },
      });
    }

    if (rules.length) {
      ws.addConditionalFormatting({
        ref: `J${rowIdx}:${lastColLetter}${rowIdx}`,
        rules,
      });
    }
  }

  return await wb.xlsx.writeBuffer();
}

export const fillExcelFromTxtRheometer = fillExcelFromTxt;
