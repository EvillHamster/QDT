export function extractJNumber(value) {
  const match = String(value ?? '').match(/[jJ][\\s-]*(\\d+)/);
  return match ? `J${match[1]}` : '';
}

export function makeSampleLabel(compound, jNumber) {
  const base = String(compound ?? '').trim();
  const j = String(jNumber ?? '').trim();
  return j ? `${base} - ${j}` : base;
}

function normalizeLabel(value) {
  return String(value ?? '')
    .toUpperCase()
    .replace(/\\s+/g, '')
    .replace(/[–—]/g, '-');
}

export function findExistingSampleColumn(ws, sampleCode, sampleLabel, compound) {
  const target = String(sampleCode ?? '').trim();
  if (!target) return null;

  const exact = normalizeLabel(sampleLabel);
  const base = normalizeLabel(compound);
  const maxCol = Math.max(ws.columnCount || 0, 30);
  const candidates = [];
  let activeLabel = '';

  for (let c = 10; c <= maxCol; c++) {
    const header = ws.getCell(5, c).value;
    const headerText = String(header ?? '').trim();

    if (headerText.toUpperCase() === 'AVE') {
      activeLabel = '';
      continue;
    }

    const labelValue = ws.getCell(2, c).value;
    if (labelValue != null && String(labelValue).trim() !== '') {
      activeLabel = String(labelValue).trim();
    }

    if (!headerText || headerText !== target) continue;
    candidates.push({ col: c, label: activeLabel });
  }

  const exactMatches = candidates.filter((item) => normalizeLabel(item.label) === exact);
  if (exactMatches.length === 1) return exactMatches[0].col;
  if (exactMatches.length > 1) return exactMatches[exactMatches.length - 1].col;

  // Backward compatibility: older JSON imports stored only the compound in row 2.
  // Use that legacy match only when it is unambiguous for this sample code.
  const legacyMatches = candidates.filter((item) => normalizeLabel(item.label) === base);
  if (legacyMatches.length === 1) return legacyMatches[0].col;

  return null;
}

export function findLastUsedDataColumn(ws) {
  let last = 9;
  const maxCol = Math.max(ws.columnCount || 0, 30);

  for (let c = 10; c <= maxCol; c++) {
    const value = ws.getCell(5, c).value;
    if (value != null && String(value).trim() !== '') last = c;
  }

  return last;
}
