export function extractJNumber(value) {
  const match = String(value ?? '').match(/[jJ][\s-]*(\d+)/);
  return match ? `J${match[1]}` : '';
}

export function makeSampleLabel(compound, jNumber) {
  const base = String(compound ?? '').trim();
  const j = String(jNumber ?? '').trim();
  return j ? `${base} - ${j}` : base;
}

function cellText(value) {
  if (value && typeof value === 'object' && value.result != null) {
    return String(value.result).trim();
  }
  return String(value ?? '').trim();
}

export function findExistingSampleColumn(ws, sampleCode) {
  const target = String(sampleCode ?? '').trim();
  if (!target) return null;

  const maxCol = Math.max(ws.columnCount || 0, 30);

  for (let col = 10; col <= maxCol; col++) {
    const value = cellText(ws.getCell(5, col).value);

    if (value && value.toUpperCase() !== 'AVE' && value === target) {
      return col;
    }
  }

  return null;
}

export function findLastUsedDataColumn(ws) {
  let lastCol = 9;
  const maxCol = Math.max(ws.columnCount || 0, 30);

  for (let col = 10; col <= maxCol; col++) {
    const value = cellText(ws.getCell(5, col).value);
    if (value) lastCol = col;
  }

  return lastCol;
}