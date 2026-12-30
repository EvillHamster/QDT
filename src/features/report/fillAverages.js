import { getTemplateSheet as qdtGetSheet, inspectTemplate as qdtInspect } from "../../shared/excel/templateMapping.js";
import ExcelJS from 'exceljs';
import {
  prepareStatistics,
  ensureStatisticsAfter,
  calculateStatistics,
} from './sampleStatistics.js';
import JSZip from 'jszip';

import {
  getTemplateSheet,
  inspectTemplate,
  copyColStyle,
} from "../../shared/excel/templateMapping.js";

import {
  rpaFormats,
  numericCell,
} from "../rpa/fillExcelFromRpa.js";

const RED = 'FFFF0000';
const BLACK = 'FF000000';
const GREEN = 'FF008000';

const LIGHT_RED = 'FFFFC7CE';
const LIGHT_GREEN = 'FFC6EFCE';

const FIRST_COL = 10;

const clone = v =>
  v == null ? v : structuredClone(v);

const text = v =>
  String(v?.result ?? v ?? '').trim();

const isAve = v =>
  text(v).toUpperCase() === 'AVE';

const isSample = v =>
  /^\d+$/.test(text(v));

const compare = (a, b) =>
  text(a).localeCompare(
    text(b),
    'en',
    { numeric: true }
  );

function stripColors(format) {
  return typeof format === 'string'
    ? format.replace(
        /\[(?:black|blue|cyan|green|magenta|red|white|yellow|color\s*\d+)\]/gi,
        ''
      )
    : format;
}

// Первоначальное форматирование ячейки.
function paint(cell, out, ave) {
  const ok = ave && !out;

  cell.style = {
    ...cell.style,

    numFmt: stripColors(cell.numFmt),

    font: {
      ...cell.font,

      color: {
        argb: out
          ? RED
          : ok
            ? GREEN
            : BLACK,
      },

      bold: out || ok,
    },

    ...(ave
      ? {
          fill: {
            type: 'pattern',
            pattern: 'solid',

            fgColor: {
              argb: out
                ? LIGHT_RED
                : LIGHT_GREEN,
            },
          },
        }
      : {}),
  };
}

// Сортировка образцов внутри блока.
function sortBlock(ws, cols) {
  const sorted = [...cols].sort((a, b) =>
    compare(
      ws.getCell(5, a).value,
      ws.getCell(5, b).value
    )
  );

  if (
    sorted.every((c, i) => c === cols[i])
  ) {
    return;
  }

  const rowCount = ws.rowCount;

  // Не перемещаем объединённые ячейки
  // и пользовательские формулы.
  if (
    cols.some(c =>
      Array.from(
        { length: rowCount },
        (_, i) => {
          const cell = ws.getCell(i + 1, c);

          return (
            cell.isMerged ||
            Boolean(
              cell.value?.formula ||
              cell.value?.sharedFormula
            )
          );
        }
      ).some(Boolean)
    )
  ) {
    return;
  }

  let currentName = '';

  for (const c of cols) {
    const cell = ws.getCell(2, c);

    if (text(cell.value)) {
      currentName = cell.value;
    } else if (currentName) {
      cell.value = currentName;
    }
  }

  const snapshots = sorted.map(c => ({
    width: ws.getColumn(c).width,
    hidden: ws.getColumn(c).hidden,

    cells: Array.from(
      { length: rowCount },
      (_, i) => {
        const cell = ws.getCell(i + 1, c);

        return {
          value: clone(cell.value),
          style: clone(cell.style),
          note: clone(cell.note),
        };
      }
    ),
  }));

  cols.forEach((c, i) => {
    const snapshot = snapshots[i];

    ws.getColumn(c).width = snapshot.width;
    ws.getColumn(c).hidden = snapshot.hidden;

    snapshot.cells.forEach((src, j) => {
      const dst = ws.getCell(j + 1, c);

      dst.value = src.value;
      dst.style = src.style;
      dst.note = src.note;
    });
  });
}

function createAve(ws, c) {
  copyColStyle(ws, 5, c);
  ws.getCell(5, c).value = 'AVE';
}

function calculateAve(
  ws,
  cols,
  aveCol,
  dataRows,
  formats,
  date1904
) {
  if (!cols.length) return;

  sortBlock(ws, cols);

  for (const r of dataRows) {
    const isTime =
      formats.get(r) === '[m]:ss';

    const nums = cols
      .map(c =>
        numericCell(
          ws.getCell(r, c),
          isTime,
          date1904
        )
      )
      .filter(v => v != null);

    const cell = ws.getCell(r, aveCol);

    if (!nums.length) {
      if (
        cell.value?.formula ||
        typeof cell.value === 'number'
      ) {
        cell.value = null;
      }

      continue;
    }

    // Ссылка только на реальные образцы.
    const addresses = [];

    for (let i = 0; i < cols.length; i++) {
      const first = cols[i];

      let last = first;

      while (
        i + 1 < cols.length &&
        cols[i + 1] === last + 1
      ) {
        last = cols[++i];
      }

      const a = ws.getCell(r, first).address;
      const b = ws.getCell(r, last).address;

      addresses.push(
        first === last ? a : `${a}:${b}`
      );
    }

    if (formats.has(r)) {
      cell.style = {
          ...cell.style,
          numFmt: formats.get(r),
        };
    }

    cell.value = {
      formula:
        `AVERAGE(${addresses.join(',')})`,

      result:
        nums.reduce(
          (sum, n) => sum + n,
          0
        ) / nums.length,
    };
  }
}

// Условное форматирование.
function addLimitFormatting(
  ws,
  lastCol,
  dataRows
) {
  // Удаляем предыдущие правила QDT.
  // Посторонние правила сохраняем.
  ws.conditionalFormattings = (
    ws.conditionalFormattings || []
  )
    .map(cf => ({
      ...cf,

      rules: cf.rules.filter(rule => {
        const f = String(
          rule.formulae?.[0] ?? ''
        );

        const dataRange =
          /^J\d+:[A-Z]+\d+$/i.test(cf.ref);

        return (
          !f.includes('QDT_CF') &&
          !(
            dataRange &&
            (
              (
                rule.type === 'cellIs' &&
                /^\$[CD]\d+$/.test(f)
              ) ||
              (
                rule.type === 'expression' &&
                /^AND\(ISNUMBER\(J\d+\),/i.test(f) &&
                /ISNUMBER\(\$C\d+\)/i.test(f) &&
                /ISNUMBER\(\$D\d+\)/i.test(f)
              )
            )
          )
        );
      }),
    }))
    .filter(cf => cf.rules.length);

  const existing = [
    ...ws.conditionalFormattings,
  ];

  let priority = 1;

  for (let c = FIRST_COL; c <= lastCol; c++) {
    const header = ws.getCell(5, c).value;
    const ave = isAve(header);

    if (!ave && !isSample(header)) {
      continue;
    }

    const start = c;

    // Объединяем соседние колонки образцов.
    while (
      !ave &&
      c < lastCol &&
      isSample(ws.getCell(5, c + 1).value)
    ) {
      c++;
    }

    const firstLetter =
      ws.getColumn(start).letter;

    const lastLetter =
      ws.getColumn(c).letter;

    for (let i = 0; i < dataRows.length; i++) {
      const first = dataRows[i];

      let end = first;

      while (
        i + 1 < dataRows.length &&
        dataRows[i + 1] === end + 1
      ) {
        end = dataRows[++i];
      }

      const ref = firstLetter + first;
      const lo = '$C' + first;
      const hi = '$D' + first;

      const out =
        `OR(` +
        `AND(ISNUMBER(${lo}),${ref}<${lo}),` +
        `AND(ISNUMBER(${hi}),${ref}>${hi})` +
        `)`;

      const rule = bad => ({
        type: 'expression',

        formulae: [
          `AND(` +
          `ISNUMBER(${ref}),` +
          `${bad ? out : 'NOT(' + out + ')'},` +
          `N("QDT_CF")=0` +
          `)`,
        ],

        priority: priority++,

        style: {
          font: {
            color: {
              argb: bad
                ? RED
                : ave
                  ? GREEN
                  : BLACK,
            },

            bold: bad || ave,
          },

          ...(ave
            ? {
                fill: {
                  type: 'pattern',

                  // Нативный цвет фона DXF.
                  bgColor: {
                    argb: bad
                      ? LIGHT_RED
                      : LIGHT_GREEN,
                  },
                },
              }
            : {}),
        },
      });

      ws.addConditionalFormatting({
        ref:
          `${ref}:${lastLetter}${end}`,

        rules: [
          rule(true),
          rule(false),
        ],
      });
    }
  }

  // Наши правила получают высший приоритет.
  for (const cf of existing) {
    for (const rule of cf.rules) {
      rule.priority = priority++;
    }
  }
}

// ExcelJS не записывает stopIfTrue.
// Добавляем параметр непосредственно в XLSX
// только для правил, созданных QDT.
async function finalizeFormatting(buffer) {
  const zip = await JSZip.loadAsync(buffer);

  for (const path of Object.keys(zip.files)) {
    if (
      !/^xl\/worksheets\/sheet\d+\.xml$/.test(path)
    ) {
      continue;
    }

    const xml = await zip
      .file(path)
      .async('string');

    const patched = xml.replace(
      /<cfRule\b[^>]*>[\s\S]*?<\/cfRule>/g,

      rule =>
        rule.includes('QDT_CF') &&
        !/\bstopIfTrue=/.test(rule)
          ? rule.replace(
              '<cfRule ',
              '<cfRule stopIfTrue="1" '
            )
          : rule
    );

    if (patched !== xml) {
      zip.file(path, patched);
    }
  }

  return zip.generateAsync({
    type: 'arraybuffer',
    compression: 'DEFLATE',
  });
}

export async function fillAverages(
  templateBuffer
) {
  const wb = new ExcelJS.Workbook();

  await wb.xlsx.load(templateBuffer);

  const ws = getTemplateSheet(wb);

  const layout = inspectTemplate(ws);
  const { dataRows } = layout;

  const formats = rpaFormats(layout);

  const date1904 = Boolean(
    wb.properties.date1904
  );

  let lastCol = prepareStatistics(ws, dataRows);

  let samples = [];

  for (let c = FIRST_COL; c <= lastCol; c++) {
    const header = ws.getCell(5, c).value;

    if (isSample(header)) {
      samples.push(c);
    } else if (isAve(header)) {
      calculateAve(
        ws,
        samples,
        c,
        dataRows,
        formats,
        date1904
      );
      calculateStatistics(
        ws,
        samples,
        c,
        dataRows,
        formats,
        date1904
      );

      samples = [];
    }
  }

  // Создаём AVE для последнего блока,
  // если его ещё нет.
  if (samples.length) {
    const c = ++lastCol;

    createAve(ws, c);
    ensureStatisticsAfter(ws, c);
    lastCol += 2;

    calculateAve(
      ws,
      samples,
      c,
      dataRows,
      formats,
      date1904
    );
      calculateStatistics(
        ws,
        samples,
        c,
        dataRows,
        formats,
        date1904
      );
  }

  if (lastCol < FIRST_COL) {
    return wb.xlsx.writeBuffer();
  }

  // Первоначальная окраска результатов.
  for (const r of dataRows) {
    const isTime =
      formats.get(r) === '[m]:ss';

    const lower = numericCell(
      ws.getCell(r, 3),
      isTime,
      date1904
    );

    const upper = numericCell(
      ws.getCell(r, 4),
      isTime,
      date1904
    );

    for (
      let c = FIRST_COL;
      c <= lastCol;
      c++
    ) {
      const header = ws.getCell(5, c).value;

      if (
        !isSample(header) &&
        !isAve(header)
      ) {
        continue;
      }

      const cell = ws.getCell(r, c);

      const n = numericCell(
        cell,
        isTime,
        date1904
      );

      if (n == null) continue;

      const out =
        (lower != null && n < lower) ||
        (upper != null && n > upper);

      paint(
        cell,
        out,
        isAve(header)
      );
      if (formats.has(r)) {
        cell.style = {
          ...cell.style,
          numFmt: formats.get(r),
        };
      }
    }
  }

  // Динамическая окраска при редактировании Excel.
  addLimitFormatting(
    ws,
    lastCol,
    dataRows
  );

  wb.calcProperties.fullCalcOnLoad = true;

  return finalizeFormatting(
    await qdtWriteWithUniformFonts(wb)
  );
}

// QDT: uniform result fonts
function qdtWriteWithUniformFonts(wb) {
  const ws = qdtGetSheet(wb);
  const { dataRows } = qdtInspect(ws);

  const cols = [3, 4];

  for (let c = 10; c <= ws.columnCount; c++) {
    const v = ws.getCell(5, c).value;
    const h = String(v?.result ?? v ?? '').trim();

    if (/^(\d+|AVE|STDEV|COUNT)$/i.test(h)) {
      cols.push(c);
    }
  }

  for (const r of dataRows) {
    for (const c of cols) {
      const cell = ws.getCell(r, c);

      const font = {
        ...cell.font,
        name: 'Calibri',
        size: 11
      };

      delete font.scheme;

      // Лимиты всегда жирные
      if (c === 3 || c === 4) {
        font.bold = true;
      }

      cell.style = {
        ...cell.style,
        font
      };
    }
  }

  return wb.xlsx.writeBuffer();
}
