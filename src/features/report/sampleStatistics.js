
import { copyColStyle } from "../../shared/excel/templateMapping.js";
import { numericCell } from "../rpa/fillExcelFromRpa.js";

const header = (ws, c) =>
  String(ws.getCell(5, c).value ?? '')
    .trim()
    .toUpperCase();

const stat = v =>
  v === 'STDEV' || v === 'COUNT';

function lastColumn(ws) {
  let last = 9;

  for (let c = 10; c <= ws.columnCount; c++) {
    if (header(ws, c)) last = c;
  }

  return last;
}

function colIndex(letters) {
  let index = 0;

  for (const letter of letters.toUpperCase()) {
    index =
      index * 26 +
      letter.charCodeAt(0) - 64;
  }

  return index;
}

// Подготавливаем колонки статистики.
export function prepareStatistics(ws, dataRows) {
  const last = lastColumn(ws);
  const avgs = [];

  for (let c = 10; c <= last; c++) {
    if (header(ws, c) === 'AVE') {
      avgs.push(c);
    }
  }

  const rowSet = new Set(dataRows);

  // Обрабатываем справа налево,
  // чтобы при вставке не смещались нужные индексы.
  for (const c of avgs.reverse()) {
    if (
      header(ws, c + 1) === 'STDEV' &&
      header(ws, c + 2) === 'COUNT'
    ) {
      continue;
    }

    if (stat(header(ws, c + 1))) {
      throw new Error(
        'Неполный блок STDEV/Count после AVE.'
      );
    }

    const occupied = [c + 1, c + 2].some(k => {
      for (let r = 1; r <= ws.rowCount; r++) {
        if (ws.getCell(r, k).value != null) {
          return true;
        }
      }

      return false;
    });

    if (occupied) {
      // Защита пользовательского шаблона.
      for (const range of ws.model.merges || []) {
        const end = range
          .split(':')
          .pop()
          .match(/^[A-Z]+/i)?.[0];

        if (end && colIndex(end) > c) {
          throw new Error(
            'Нельзя безопасно вставить STDEV/Count: ' +
            'справа от AVE есть объединённые ячейки.'
          );
        }
      }

      for (let k = c + 1; k <= ws.columnCount; k++) {
        const h = header(ws, k);

        for (let r = 1; r <= ws.rowCount; r++) {
          const v = ws.getCell(r, k).value;

          if (v?.formula || v?.sharedFormula) {
            if (
              (h === 'AVE' || stat(h)) &&
              rowSet.has(r)
            ) {
              continue;
            }

            throw new Error(
              'Нельзя безопасно вставить STDEV/Count: ' +
              'справа от AVE есть пользовательская формула.'
            );
          }
        }
      }

      // Проверяем формулы слева от вставки.
      for (let k = 1; k <= c; k++) {
        if (
          k >= 10 &&
          (
            header(ws, k) === 'AVE' ||
            stat(header(ws, k))
          )
        ) {
          continue;
        }

        for (let r = 1; r <= ws.rowCount; r++) {
          const formula = ws.getCell(r, k).formula;

          if (!formula) continue;

          for (
            const m of formula.matchAll(
              /\$?([A-Z]{1,3})\$?\d+/gi
            )
          ) {
            if (colIndex(m[1]) > c) {
              throw new Error(
                'Пользовательская формула ссылается ' +
                'на перемещаемые колонки.'
              );
            }
          }
        }
      }

      // Старые расчётные формулы будут созданы заново.
      for (let k = c + 1; k <= ws.columnCount; k++) {
        if (
          header(ws, k) === 'AVE' ||
          stat(header(ws, k))
        ) {
          for (const r of dataRows) {
            const cell = ws.getCell(r, k);

            if (
              cell.value?.formula ||
              cell.value?.sharedFormula
            ) {
              cell.value = null;
            }
          }
        }
      }

      ws.spliceColumns(c + 1, 0, [], []);
    }

    ensureStatisticsAfter(ws, c);
  }

  return lastColumn(ws);
}

// Создание STDEV и Count после AVE.
export function ensureStatisticsAfter(ws, c) {
  copyColStyle(ws, 6, c + 1);
  copyColStyle(ws, 7, c + 2);

  ws.getCell(5, c + 1).value = 'STDEV';
  ws.getCell(5, c + 2).value = 'Count';
}

// Расчёт статистики образцов.
export function calculateStatistics(
  ws,
  cols,
  aveCol,
  dataRows,
  formats,
  date1904
) {
  if (!cols.length) return;

  for (const r of dataRows) {
    const format = formats.get(r);

    const nums = cols
      .map(c =>
        numericCell(
          ws.getCell(r, c),
          format === '[m]:ss',
          date1904
        )
      )
      .filter(n => n != null);

    const ranges = [];

    for (let i = 0; i < cols.length; i++) {
      const a = cols[i];

      let b = a;

      while (
        i + 1 < cols.length &&
        cols[i + 1] === b + 1
      ) {
        b = cols[++i];
      }

      ranges.push(
        ws.getCell(r, a).address +
        (
          a === b
            ? ''
            : ':' + ws.getCell(r, b).address
        )
      );
    }

    const args = ranges.join(',');

    const n = nums.length;

    const mean = n
      ? nums.reduce((a, b) => a + b, 0) / n
      : 0;

    const sd = n > 1
      ? Math.sqrt(
          nums.reduce(
            (sum, v) => sum + (v - mean) ** 2,
            0
          ) / (n - 1)
        )
      : '-';

    const st = ws.getCell(r, aveCol + 1);
    const count = ws.getCell(r, aveCol + 2);

    st.style = {
      ...st.style,

      numFmt: format || '0.00',

      font: {
        ...st.font,
        color: { argb: 'FF000000' },
        bold: false,
      },
    };

    count.style = {
      ...count.style,

      numFmt: '0',

      font: {
        ...count.font,
        color: { argb: 'FF000000' },
        bold: false,
      },
    };

    st.value = {
      formula:
        'IF(COUNT(' + args + ')<2,"-",STDEV(' +
        args + '))',

      result: sd,
    };

    count.value = {
      formula: 'COUNT(' + args + ')',
      result: n,
    };
  }
}
