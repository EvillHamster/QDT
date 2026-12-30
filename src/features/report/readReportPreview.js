
import ExcelJS from 'exceljs';

import {
  getTemplateSheet,
  inspectTemplate,
} from "../../shared/excel/templateMapping.js";

import {
  rpaFormats,
  numericCell,
} from "../rpa/fillExcelFromRpa.js";

const text = v =>
  String(v?.result ?? v ?? '').trim();

const missing = v => {
  const raw =
    v?.formula || v?.sharedFormula
      ? v.result
      : v;

  return (
    raw == null ||
    text(raw) === '' ||
    text(raw) === '-'
  );
};

function display(cell, n, format) {
  if (n == null) {
    return missing(cell.value)
      ? '-'
      : cell.text || text(cell.value);
  }

  if (format === '[m]:ss') {
    const sec = Math.round(n * 86400);

    return Math.floor(sec / 60) +
      ':' +
      String(sec % 60).padStart(2, '0');
  }

  if (format === '0') {
    return String(Math.round(n));
  }

  if (format === '0.000') {
    return n.toFixed(3);
  }

  const dec = String(
    cell.numFmt || ''
  ).match(/0\.(0+)/);

  return dec
    ? n.toFixed(Math.min(dec[1].length, 10))
    : String(Number(n.toFixed(3)));
}

export async function readReportPreview(buffer) {
  const wb = new ExcelJS.Workbook();

  await wb.xlsx.load(buffer);

  const ws = getTemplateSheet(wb);
  const layout = inspectTemplate(ws);
  const formats = rpaFormats(layout);

  const date1904 = Boolean(
    wb.properties.date1904
  );

  const cols = [];

  let name = '';

  for (let c = 10; c <= ws.columnCount; c++) {
    const header = text(
      ws.getCell(5, c).value
    );

    const ave =
      header.toUpperCase() === 'AVE';

    const stat =
      /^(STDEV|COUNT)$/i.test(header);

    if (
      !ave &&
      !stat &&
      !/^\d+$/.test(header)
    ) {
      continue;
    }

    if (ave || stat) {
      name = '';
    } else {
      name =
        text(ws.getCell(2, c).value) ||
        name;
    }

    cols.push({
      c,
      header,
      name,
      ave,
      stat,
    });
  }

  const dataRows = new Set(layout.dataRows);

  let section = '';
  let previous = 5;

  const rows = layout.dataRows.map(r => {
    for (let i = previous + 1; i < r; i++) {
      const label = text(
        ws.getCell(i, 1).value
      );

      if (label && !dataRows.has(i)) {
        section = label;
      }
    }

    previous = r;

    const format = formats.get(r);

    const num = cell =>
      numericCell(
        cell,
        format === '[m]:ss',
        date1904
      );

    const lo = ws.getCell(r, 3);
    const hi = ws.getCell(r, 4);

    const lower = num(lo);
    const upper = num(hi);

    const cells = cols.map(col => {
      const cell = ws.getCell(r, col.c);

      const count =
        col.header.toUpperCase() === 'COUNT';

      const n = count
        ? numericCell(cell) ?? 0
        : num(cell);

      const empty =
        !count && missing(cell.value);

      const out =
        !col.stat &&
        n != null &&
        (
          (lower != null && n < lower) ||
          (upper != null && n > upper)
        );

      return {
        label: display(
          cell,
          n,
          count ? '0' : format
        ),

        empty,
        out,
        numeric: n != null,
      };
    });

    return {
      r,
      section,

      label: text(
        ws.getCell(r, 1).value
      ),

      lower: display(lo, lower, format),
      upper: display(hi, upper, format),

      cells,

      active:
        lower != null ||
        upper != null ||
        cells.some(
          (c, i) => !cols[i].stat && !c.empty
        ),
    };
  });

  const active = rows.filter(r => r.active);

  let sampleOut = 0;
  let aveOut = 0;
  let empty = 0;

  for (const r of active) {
    r.cells.forEach((cell, i) => {
      if (cell.out) {
        if (cols[i].ave) aveOut++;
        else sampleOut++;
      }

      if (
        !cols[i].ave &&
        !cols[i].stat &&
        cell.empty
      ) {
        empty++;
      }
    });
  }

  return {
    cols,
    rows,

    summary: {
      samples: cols.filter(
        c => !c.ave && !c.stat
      ).length,

      sampleOut,
      aveOut,
      empty,
    },
  };
}
