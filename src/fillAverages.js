import ExcelJS from 'exceljs';

const round2 = (n) => Math.round(n * 100) / 100;

function getNumeric(cell) {
  const v = cell.value;
  if (typeof v === 'number') return v;
  if (v && typeof v === 'object' && typeof v.result === 'number') return v.result;
  return null;
}

export async function fillAverages(templateBuffer) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(templateBuffer);

  const ws = wb.getWorksheet('lab data') || wb.worksheets[0];
  if (!ws) return await wb.xlsx.writeBuffer();

  const maxColScan = Math.max(ws.columnCount || 0, 40);
  const maxRow = Math.max(ws.rowCount || 0, 110);

  // Ищем правые колонки AVE (правее эталонного блока, т.е. начиная с колонки 10)
  let aveCols = [];
  for (let c = 10; c <= maxColScan; c++) {
    const v = ws.getCell(5, c).value;
    if (v != null && String(v).trim().toUpperCase() === 'AVE') {
      aveCols.push(c);
    }
  }

  // Если правой AVE нет — создаём её после последней колонки образца
  if (aveCols.length === 0) {
    let lastSample = 9;
    for (let c = 10; c <= maxColScan; c++) {
      const v = ws.getCell(5, c).value;
      if (v != null && String(v).trim() !== '') lastSample = c;
    }

    if (lastSample >= 10) {
      const newAve = lastSample + 1;

      const srcHeader = ws.getCell(5, 5);
      const dstHeader = ws.getCell(5, newAve);
      dstHeader.value = 'AVE';
      dstHeader.style = JSON.parse(JSON.stringify(srcHeader.style || {}));
      dstHeader.numFmt = srcHeader.numFmt;

      for (let r = 1; r <= maxRow; r++) {
        if (r === 5) continue;
        const src = ws.getCell(r, lastSample);
        const dst = ws.getCell(r, newAve);
        dst.style = JSON.parse(JSON.stringify(src.style || {}));
        dst.numFmt = src.numFmt;
      }

      ws.getColumn(newAve).width = ws.getColumn(lastSample).width;
      aveCols = [newAve];
    }
  }

  if (aveCols.length === 0) return await wb.xlsx.writeBuffer();

  // Каждая правая AVE считает среднее по колонкам образцов слева от неё
  let startSample = 10;

  for (const aveCol of aveCols) {
    const endSample = aveCol - 1;

    if (endSample >= startSample) {
      const colLetter1 = ws.getColumn(startSample).letter;
      const colLetter2 = ws.getColumn(endSample).letter;

      for (let r = 6; r <= maxRow; r++) {
        const row = ws.getRow(r);
        const nums = [];

        for (let c = startSample; c <= endSample; c++) {
          const n = getNumeric(row.getCell(c));
          if (n != null) nums.push(n);
        }

        if (nums.length === 0) continue;

        const avg = round2(nums.reduce((a, b) => a + b, 0) / nums.length);

        row.getCell(aveCol).value = {
          formula: `AVERAGE(${colLetter1}${r}:${colLetter2}${r})`,
          result: avg,
        };
      }
    }

    startSample = aveCol + 1;
  }

  return await wb.xlsx.writeBuffer();
}
