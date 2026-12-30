function transformCompound(s) {
  const t = String(s ?? '').trim();
  if (!t) return '';
  return t[0] === 'S' ? 'Z' + t.slice(1) : t;
}

function extractJAndSample(remark) {
  if (!remark) return { j: null, sample: null };
  const jm = String(remark).match(/[jJ][\s-]*(\d+)/);
  if (!jm) return { j: null, sample: null };
  const j = 'J' + jm[1];
  const nums = String(remark).match(/\d+/g) || [];
  const sample = nums.length ? Number(nums[nums.length - 1]) : null;
  return { j, sample };
}

function buildName(compound, j) {
  const base = transformCompound(compound);
  return j ? `${base} - ${j}` : base;
}

function splitCells(line) {
  const parts = line.split('\t');
  while (parts.length && parts[parts.length - 1] === '') parts.pop();
  return parts.map((c) => {
    let s = c.trim();
    if (s.startsWith('"') && s.endsWith('"')) s = s.slice(1, -1);
    return s;
  });
}

const isPageHeader = (l) => l.includes('OOO NOKIAN TYRES') && l.includes('Page:');
const isKeyCell = (cell) => {
  const parts = cell.split(';').map((s) => s.trim());
  return parts.length >= 3 && /^\d+$/.test(parts[0]) && /^\d+$/.test(parts[2]);
};

export function txtToJson(txt) {
  const lines = txt.split(/\r?\n/);
  let compound = null;
  let testcode = null;
  let test_name = null;
  let columns = null;
  let units = [];
  let waitingForUnits = false;
  const rows = [];
  const limitsMap = new Map();

  for (const rawLine of lines) {
    const line = rawLine.trimEnd();
    if (!line.trim()) { waitingForUnits = false; continue; }
    if (isPageHeader(line)) continue;

    let m;
    if ((m = line.match(/Compound\s*:\s*(\S+)/))) { compound = m[1]; continue; }
    if ((m = line.match(/Testcode\s*:\s*(\S+)\s+(.*)$/))) {
      testcode = m[1];
      let rest = m[2].trim();
      if (rest.startsWith('-')) rest = '';
      test_name = rest || null;
      continue;
    }
    if (/^(Order|Batchno|Date|Preparation|Ageing)\s*:/.test(line)) continue;

    if (/^"?Orderno\.\s*;/.test(line)) {
      columns = splitCells(line).slice(1);
      units = [];
      waitingForUnits = true;
      continue;
    }
    if (waitingForUnits) {
      const cells = splitCells(line);
      if (cells.length && cells[0] === '') {
        units = cells.slice(1);
        waitingForUnits = false;
        continue;
      }
      waitingForUnits = false;
    }

    if (/^(Lower|Upper) specification limit/.test(line)) {
      const isLower = /^Lower/.test(line);
      const cells = splitCells(line);
      if (columns) {
        const key = `${compound}|${testcode}`;
        if (!limitsMap.has(key)) limitsMap.set(key, {});
        const limMap = limitsMap.get(key);
        for (let i = 0; i < columns.length; i++) {
          const tag = columns[i];
          if (/^(status|remark)$/i.test(tag)) continue;
          const raw = cells[i + 1];
          if (raw === undefined || raw === '') continue;
          const num = Number(raw);
          if (!Number.isFinite(num)) continue;
          if (!limMap[tag]) limMap[tag] = {};
          if (isLower) limMap[tag].lower = num;
          else limMap[tag].upper = num;
        }
      }
      continue;
    }

    if (/^(Number of measurements|Testresults with|Warning limits|Other testresults|Minimum|Maximum|Mean value|Range|Standard deviation)/.test(line)) continue;

    if (!columns) continue;
    const cells = splitCells(line);
    if (!cells.length || !isKeyCell(cells[0])) continue;

    const keyParts = cells[0].split(';').map((s) => s.trim());
    const [order, batch, testStr] = keyParts;
    const test = Number(testStr);

    const statusIdx = columns.findIndex((c) => /^status$/i.test(c));
    const remarkIdx = columns.findIndex((c) => /^remark$/i.test(c));
    const status = statusIdx >= 0 ? cells[statusIdx + 1] ?? '' : '';
    const remark = remarkIdx >= 0 ? cells[remarkIdx + 1] ?? '' : '';

    const { j, sample } = extractJAndSample(remark);
    const name = buildName(compound, j);

    const values = {};
    columns.forEach((colName, i) => {
      if (/^(status|remark)$/i.test(colName)) return;
      const v = cells[i + 1];
      if (v === undefined || v === '') return;
      const num = Number(v);
      values[colName] = { value: Number.isFinite(num) ? num : v, unit: units[i] ?? '' };
    });

    rows.push({ compoundRaw: compound, name, sampleCodeNumber: sample, testcode, test_name, order, batch, test, status, remark, values });
  }

  const out = [];
  for (const r of rows) {
    const limMap = limitsMap.get(`${r.compoundRaw}|${r.testcode}`) || {};
    for (const [tag, { value, unit }] of Object.entries(r.values)) {
      const lim = limMap[tag] || {};
      out.push({
        name: r.name,
        sampleCodeNumber: r.sampleCodeNumber,
        testcode: r.testcode,
        test_name: r.test_name,
        order: r.order,
        batch: r.batch,
        test: r.test,
        status: r.status,
        remark: r.remark,
        tag,
        value,
        unit,
        lower: lim.lower ?? null,
        upper: lim.upper ?? null,
      });
    }
  }
  return out;
}
