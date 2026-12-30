import JSZip from 'jszip';
import { SaxesParser } from 'saxes';
import * as XLSX from 'xlsx';
import { rpaDate } from './rpaDate.js';

// --------------------------------------------------
// Показатели RPA
// --------------------------------------------------

export const PARAMETERS = [
  ['MH', 'S` Max'],
  ['ML', 'S` Min'],
  ['Ts1', 'Scorch Time (TS  1)'],
  ['Ts2', 'Scorch Time (TS  2)'],
  ['T10', 'TC 10'],
  ['T25', 'TC 25'],
  ['T30', 'TC 30'],
  ['T50', 'TC 50'],
  ['T60', 'TC 60'],
  ['T90', 'TC 90'],
  ["G' 10%", "G'@StrainSweep1 Step05 [9,90 ]"],
  [
    'Tan delta 10%',
    'TanDelta@StrainSweep1 Step05 [9,90 ]',
  ],
];

const key = v =>
  String(v ?? '')
    .normalize('NFKC')
    .toUpperCase()
    .replace(/\s+/g, '');

const partyKey = v =>
  key(v).replace(/[-–—]/g, '');

const tag = name =>
  name.split(':').pop();

// --------------------------------------------------
// Потоковое чтение XML для XLSX
// --------------------------------------------------

function scanXml(
  entry,
  handlers,
  progress = () => {}
) {
  return new Promise((resolve, reject) => {
    const parser = new SaxesParser({
      xmlns: false,
    });

    const stream =
      entry.internalStream('string');

    let failed = false;

    function fail(error) {
      if (failed) return;

      failed = true;

      stream.pause();
      reject(error);
    }

    parser.on('opentag', node => {
      handlers.open?.(
        tag(node.name),
        node.attributes
      );
    });

    parser.on('text', value => {
      handlers.text?.(value);
    });

    parser.on('cdata', value => {
      handlers.text?.(value);
    });

    parser.on('closetag', node => {
      handlers.close?.(tag(node.name));
    });

    parser.on('error', fail);

    stream.on('data', (chunk, meta) => {
      if (failed) return;

      try {
        parser.write(chunk);

        progress(meta?.percent ?? 0);

      } catch (error) {
        fail(error);
      }
    });

    stream.on('error', fail);

    stream.on('end', () => {
      if (failed) return;

      try {
        parser.close();

        if (!failed) resolve();

      } catch (error) {
        fail(error);
      }
    });

    stream.resume();
  });
}

// --------------------------------------------------
// Чтение старого формата XLS
// --------------------------------------------------

async function openLegacy(buffer, progress) {
  progress({
    phase: 'Чтение Excel 97-2003 / другого формата',
    percent: null,
  });

  let workbook;

  try {
    workbook = XLSX.read(buffer, {
      type: 'array',

      dense: true,

      cellDates: false,
      cellStyles: false,
      cellNF: false,
      cellText: false,
      cellFormula: false,
    });

  } catch (error) {
    throw new Error(
      'Не удалось прочитать Excel: ' +
      error.message
    );
  }

  if (!workbook.SheetNames.length) {
    throw new Error(
      'В файле Excel нет листов.'
    );
  }

  return {
    legacy: true,
    workbook,
    XLSX,
    sheets: workbook.SheetNames,
    date1904: [true,1,"1","true"].includes(
      workbook.Workbook?.WBProps?.date1904
    ),
  };
}

// --------------------------------------------------
// Автоматическое определение формата Excel
// --------------------------------------------------

export async function openRpa(
  file,
  progress = () => {}
) {
  progress({
    phase: 'Открытие Excel',
    percent: null,
  });

  const buffer = await file.arrayBuffer();

  const bytes = new Uint8Array(buffer);

  // XLSX является ZIP-архивом.
  // Если сигнатура другая — используем SheetJS.

  if (
    bytes[0] !== 0x50 ||
    bytes[1] !== 0x4b
  ) {
    return openLegacy(
      buffer,
      progress
    );
  }

  // Современный формат XLSX.
  const zip = await JSZip.loadAsync(buffer);

  const sheets = Object.keys(zip.files).filter(
    p =>
      /^xl\/worksheets\/[^/]+\.xml$/i.test(p)
  );

  // Дополнительная обработка нестандартных
  // Excel-выгрузок.

  if (!sheets.length) {
    return openLegacy(
      buffer,
      progress
    );
  }

  const strings = [];

  const shared =
    zip.file('xl/sharedStrings.xml');

  // --------------------------------------------------
  // Чтение общих текстовых значений
  // --------------------------------------------------

  if (shared) {
    let value = '';
    let inText = false;
    let phonetic = false;

    await scanXml(
      shared,

      {
        open(name) {
          if (name === 'si') {
            value = '';
          }

          if (name === 'rPh') {
            phonetic = true;
          }

          if (name === 't' && !phonetic) {
            inText = true;
          }
        },

        text(v) {
          if (inText) {
            value += v;
          }
        },

        close(name) {
          if (name === 't') {
            inText = false;
          }

          if (name === 'rPh') {
            phonetic = false;
          }

          if (name === 'si') {
            strings.push(value);
          }
        },
      },

      percent =>
        progress({
          phase: 'Чтение строк Excel',
          percent,
        })
    );
  }

  const workbookXml =
    await zip.file('xl/workbook.xml')?.async('string') || '';

  const date1904 =
    /\bdate1904=["'](?:1|true)["']/i.test(workbookXml);

  return { zip, sheets, strings, date1904 };
}

// --------------------------------------------------
// Обработка параметров поиска
// --------------------------------------------------

function parseFilters({ compound, parties, samples, dateFrom, dateTo }) {
  const mix = key(compound);

  if (
    !mix ||
    !/^[\p{L}\p{N}-]+$/u.test(mix)
  ) {
    throw new Error(
      'Укажите одно корректное название смеси.'
    );
  }

  // Коды партий могут начинаться
  // с любой буквы.

  const codes = new Set(
    String(parties ?? '')
      .split(/[,;\n]+/)
      .flatMap(v =>
        v
          .trim()
          .replace(
            /([\p{L}]+)\s*[-–—]?\s*(\d+)/gu,
            '$1$2'
          )
          .split(/\s+/)
      )
      .filter(Boolean)
      .map(partyKey)
  );

  // Поддержка диапазонов образцов.
  const ranges = [];

  const input = String(samples ?? '')
    .trim()
    .replace(/\s*[-–—]\s*/g, '-');

  for (const token of input
    .split(/[,;\s]+/)
    .filter(Boolean)) {

    const m = token.match(
      /^(\d+)(?:-(\d+))?$/
    );

    if (!m) {
      throw new Error(
        'Номера образцов: 3844, 3850 или 3844-3902.'
      );
    }

    const a = Number(m[1]);
    const b = Number(m[2] ?? m[1]);

    if (
      !Number.isSafeInteger(a) ||
      !Number.isSafeInteger(b) ||
      a > b
    ) {
      throw new Error(
        'Некорректный диапазон образцов.'
      );
    }

    ranges.push([a, b]);
  }

  const from = dateFrom ? rpaDate(dateFrom) : null;
  const to = dateTo ? rpaDate(dateTo) : null;

  if (
    (dateFrom && from == null) ||
    (dateTo && to == null) ||
    (from != null && to != null && from > to)
  ) {
    throw new Error('Некорректный диапазон дат.');
  }

  if (
    !codes.size &&
    !ranges.length &&
    from == null &&
    to == null
  ) {
    throw new Error(
      'Укажите партии, образцы или период дат.'
    );
  }

  return { mix, codes, ranges, from, to };
}

// --------------------------------------------------
// Обработка числовых значений
// --------------------------------------------------

function asNumber(value) {
  if (
    value == null ||
    String(value).trim() === ''
  ) {
    return null;
  }

  const n = Number(
    String(value).replace(',', '.')
  );

  return Number.isFinite(n)
    ? n
    : null;
}

// --------------------------------------------------
// Перевод времени RPA в секунды
// --------------------------------------------------

// В присланном источнике минуты и секунды
// записаны в Excel-формате h:mm.

function asSeconds(value) {
  if (
    value == null ||
    value === ''
  ) {
    return null;
  }

  const m = String(value).match(
    /^(\d+):(\d{2})(?::00)?$/
  );

  if (m && Number(m[2]) < 60) {
    return (
      Number(m[1]) * 60 +
      Number(m[2])
    );
  }

  const serial = asNumber(value);

  return serial != null && serial >= 0
    ? Math.round(serial * 1440)
    : null;
}

// --------------------------------------------------
// Получение значения ячейки XLSX
// --------------------------------------------------

function readCell(cell, strings) {
  if (cell.type === 's') {
    return strings[Number(cell.value)] ?? '';
  }

  if (cell.type === 'inlineStr') {
    return cell.inline;
  }

  return cell.value;
}

// --------------------------------------------------
// Чтение листа старого формата XLS
// --------------------------------------------------

function scanLegacySheet(
  book,
  sheetName,
  consume,
  progress
) {
  const ws = book.workbook.Sheets[sheetName];

  if (!ws?.['!ref']) return;

  const range = book.XLSX.utils.decode_range(
    ws['!ref']
  );

  const dense =
    ws['!data'] ||
    (Array.isArray(ws) ? ws : null);

  const columnNames = [];

  // Определяем существующие столбцы.
  for (
    let c = range.s.c;
    c <= range.e.c;
    c++
  ) {
    columnNames[c] =
      book.XLSX.utils.encode_col(c);
  }

  const total =
    range.e.r - range.s.r + 1;

  // Читаем по одной строке,
  // не создавая дополнительную копию
  // всей таблицы в JSON.

  for (
    let r = range.s.r;
    r <= range.e.r;
    r++
  ) {
    const row = new Map();

    for (
      let c = range.s.c;
      c <= range.e.c;
      c++
    ) {
      const cell = dense
        ? dense[r]?.[c]
        : ws[columnNames[c] + (r + 1)];

      if (cell?.v != null) {
        row.set(
          columnNames[c],
          cell.v
        );
      }
    }

    consume(row);

    // Обновление индикатора обработки.
    if (
      r % 256 === 0 ||
      r === range.e.r
    ) {
      progress(
        (r - range.s.r + 1) /
        total * 100
      );
    }
  }
}

// --------------------------------------------------
// Основной поиск RPA
// --------------------------------------------------

export async function searchRpa(
  book,
  query,
  progress = () => {}
) {
  const { mix, codes, ranges, from, to } = parseFilters(query);

  const hits = [];

  let scanned = 0;
  let matched = 0;
  let validSheets = 0;

  const escaped = mix.replace(
    /[.*+?^${}()|[\]\\]/g,
    '\\$&'
  );

  const mixPattern = new RegExp(
    `^${escaped}(?=$|[^A-Z0-9]|ML\\d+\\b)`,
    'i'
  );

  // --------------------------------------------------
  // Перебор всех листов Excel
  // --------------------------------------------------

  for (
    let sheetIndex = 0;
    sheetIndex < book.sheets.length;
    sheetIndex++
  ) {
    let row = new Map();

    let cell = null;
    let field = '';
    let columns = null;

    let headerSeen = false;
    let missing = [];

    // ----------------------------------------------
    // Обработка отдельной строки
    // ----------------------------------------------

    function consumeRow() {
      // Определяем столбцы по заголовкам.

      if (!columns) {
        const headers = new Map(
          [...row].map(([col, value]) => [
            key(value),
            col,
          ])
        );

        if (
          !headers.has('ALLFINALCOMPOUNDS') ||
          !headers.has('REMARK')
        ) {
          return;
        }

        headerSeen = true;

        missing = PARAMETERS
          .filter(
            ([, name]) =>
              !headers.has(key(name))
          )
          .map(([, name]) => name);

        if (missing.length) {
          return;
        }

        columns = {
          compound:
            headers.get('ALLFINALCOMPOUNDS'),

          party:
            headers.get('REMARK'),

          date:
            headers.get('DATEANDTIME'),

          values:
            PARAMETERS.map(([, name]) =>
              headers.get(key(name))
            ),
        };

        validSheets++;

        return;
      }

      // Получаем смесь и номер образца.

      const source = String(
        row.get(columns.compound) ?? ''
      );

      const m = source.match(
        /^\s*All final compounds\s+\d+\s+(\d+)\s+\d+\s+(.+)$/i
      );

      // Пропускаем служебные строки.
      if (!m) return;

      scanned++;

      const id = Number(m[1]);
      const sample = id <= 1 ? null : id;

      const name = m[2].trim();

      if (
        !mixPattern.test(name) &&
        !mixPattern.test(name.replace(/^\d+\s+/, ''))
      ) return;

      const date = rpaDate(
        row.get(columns.date),
        book.date1904
      );

      if (
        (from != null || to != null) &&
        (
          date == null ||
          (from != null && date < from) ||
          (to != null && date >= to + 86400000)
        )
      ) return;

      // --------------------------------------------
      // Поиск кодов партий
      // --------------------------------------------

      const remark = String(
        row.get(columns.party) ?? ''
      );

      const foundCodes = (
        remark.match(
          /[\p{L}]+\s*[-–—]?\s*\d+(?:\/\d+)*/gu
        ) || []
      ).map(partyKey);

      if (
        codes.size &&
        !foundCodes.some(code =>
          (codes.has(code) || (code.includes('/') && codes.has(code.split('/')[0]))) /* QDT: party suffix */
        )
      ) {
        return;
      }

      // --------------------------------------------
      // Поиск номеров образцов
      // --------------------------------------------

      if (
    ranges.length &&
    (
      sample == null ||
      !ranges.some(([a,b]) =>
        sample >= a && sample <= b
      )
    )
  ) return;

      matched++;

      // Ограничиваем объём предпросмотра.
      if (hits.length >= 2000) return;

      // Получаем 12 показателей.
      const values = columns.values.map(
        (col, i) =>
          i >= 2 && i <= 9
            ? asSeconds(row.get(col))
            : asNumber(row.get(col))
      );

      hits.push({
        sample,
        remark,

        date: date == null ? '' : new Date(date).toISOString(),

        source,
        values,
      });
    }

    const report = percent =>
      progress({
        phase:
          `Поиск: лист ${sheetIndex + 1}/${book.sheets.length}`,

        percent,
        scanned,
        matched,
      });

    // ----------------------------------------------
    // Старый формат XLS
    // ----------------------------------------------

    if (book.legacy) {
      scanLegacySheet(
        book,

        book.sheets[sheetIndex],

        values => {
          row = values;
          consumeRow();
        },

        report
      );

    } else {

      // --------------------------------------------
      // Современный формат XLSX
      // --------------------------------------------

      await scanXml(
        book.zip.file(
          book.sheets[sheetIndex]
        ),

        {
          open(name, attrs) {
            if (name === 'row') {
              row = new Map();
            }

            if (name === 'c') {
              cell = {
                col: String(attrs.r ?? '')
                  .replace(/\d/g, ''),

                type: attrs.t,

                value: '',
                inline: '',
              };
            }

            if (
              cell &&
              (name === 'v' || name === 't')
            ) {
              field = name;
            }
          },

          text(value) {
            if (cell && field === 'v') {
              cell.value += value;
            }

            if (cell && field === 't') {
              cell.inline += value;
            }
          },

          close(name) {
            if (name === 'v' || name === 't') {
              field = '';
            }

            if (name === 'c' && cell) {
              row.set(
                cell.col,
                readCell(
                  cell,
                  book.strings
                )
              );

              cell = null;
            }

            if (name === 'row') {
              consumeRow();
            }
          },
        },

        report
      );
    }

    // Проверяем обязательные показатели.

    if (headerSeen && !columns) {
      throw new Error(
        'В таблице RPA отсутствуют столбцы: ' +
        missing.join(', ')
      );
    }
  }

  if (!validSheets) {
    throw new Error(
      'Не найдена таблица RPA с нужными заголовками.'
    );
  }

  // Сортируем по номерам образцов.

  hits.sort((a,b) =>
    (a.sample ?? Infinity) -
    (b.sample ?? Infinity) ||
    a.date.localeCompare(b.date)
  );

  return {
    rows: hits,
    scanned,
    matched,
  };
}