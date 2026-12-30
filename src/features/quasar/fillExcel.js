import ExcelJS from 'exceljs';

import {
  findExistingSampleColumn,
  findLastUsedDataColumn,
} from "../../shared/excel/sampleIdentity.js";

import {
  norm,
  compare,
  round2,
  number,
  spec,
  copyColStyle,
  writeLimit,
  getTemplateSheet,
  inspectTemplate,
  resolveMappings,
} from "../../shared/excel/templateMapping.js";

// --------------------------------------------------
// Раздел + показатель Excel + тег JSON
// --------------------------------------------------

const PARAMS = [
  [
    'mooney',
    'Mooney FB (ML 1+4)@100C',
    'ML 1+  4',
  ],
  [
    'scorch',
    'T5',
    'Scorch Time @ Ts  5',
  ],
  [
    'scorch',
    'T35',
    'Scorch Time @ Ts35',
  ],
  ['qc', 'ML, dNm', 'S` Min'],
  ['qc', 'MH, dNm', 'S` Max'],
  ['qc', 'ts2, min', 'Scorch Time (TS  2)'],
  ['qc', 'T10, min', 'TC 10'],
  ['qc', 'T50, min', 'TC 50'],
  ['qc', 'T60, min', 'TC 60'],
  ['qc', 'T90, min', 'TC 90'],
];

function formatDate(iso) {
  const m = String(iso ?? '').match(
    /^(\d{4})-(\d{2})-(\d{2})/
  );

  return m ? `${m[3]}.${m[2]}.${m[1]}` : '';
}

// --------------------------------------------------
// Основная функция
// --------------------------------------------------

export async function fillExcel(
  templateBuffer,
  jsonText,
  warnings = []
) {
  const raw = JSON.parse(jsonText);

  if (!Array.isArray(raw)) {
    throw new Error(
      'JSON должен содержать массив записей.'
    );
  }

  const groups = new Map();
  const limits = new Map();

  // --------------------------------------------------
  // Обработка JSON
  // --------------------------------------------------

  for (const row of raw) {
    const alt = norm(
      row['Pallets → Alt Code']
    );

    const sample = norm(
      row['Samples → Sample Code Number']
    );

    if (!alt || !sample) continue;

    if (!groups.has(alt)) {
      groups.set(alt, new Map());
    }

    const samples = groups.get(alt);

    if (!samples.has(sample)) {
      samples.set(sample, {
        date: '',
        values: new Map(),
      });
    }

    const rec = samples.get(sample);
    const tag = norm(row['Tag Name']);

    const n = number(row['Value (minutes)']);

    if (n != null) {
      rec.values.set(tag, round2(n));
    }

    const date = formatDate(
      row['Measure Timestamp'] ||
      row['Samples → Sample Timestamp']
    );

    if (!rec.date && date) {
      rec.date = date;
    }

    if (!limits.has(tag)) {
      limits.set(tag, {
        lower: null,
        upper: null,
      });
    }

    const lim = limits.get(tag);

    lim.lower ??= spec(
      row['Spec Low (minutes)']
    );

    lim.upper ??= spec(
      row['Spec High (minutes)']
    );
  }

  // --------------------------------------------------
  // Загрузка и анализ Excel
  // --------------------------------------------------

  const wb = new ExcelJS.Workbook();

  await wb.xlsx.load(templateBuffer);

  const ws = getTemplateSheet(wb);

  const mapping = resolveMappings(
    inspectTemplate(ws),
    PARAMS,
    warnings,
    tag => limits.has(norm(tag))
  );

  // --------------------------------------------------
  // Запись лимитов
  // --------------------------------------------------

  for (const [r, tag] of mapping) {
    const lim = limits.get(norm(tag));

    for (const [c, side] of [
      [3, 'lower'],
      [4, 'upper'],
    ]) {
      const cell = ws.getCell(r, c);

      writeLimit(
        cell,
        lim
          ? lim[side]
          : cell.value === ''
            ? null
            : cell.value
      );
    }
  }

  // --------------------------------------------------
  // Сортировка и заполнение образцов
  // --------------------------------------------------

  let next = findLastUsedDataColumn(ws) + 1;

  const sortedGroups = [...groups].sort(
    ([a], [b]) => compare(a, b)
  );

  for (const [alt, samples] of sortedGroups) {
    let added = false;

    const sortedSamples = [...samples].sort(
      ([a], [b]) => compare(a, b)
    );

    for (const [sample, rec] of sortedSamples) {
      let c = findExistingSampleColumn(
        ws,
        sample
      );

      // Если образец уже существует,
      // перезаписываем его значения.
      if (c == null) {
        c = next++;
        added = true;

        copyColStyle(ws, 10, c);

        ws.getCell(5, c).value = sample;
      }

      if (!ws.getCell(2, c).value) {
        ws.getCell(2, c).value = alt;
      }

      if (rec.date) {
        ws.getCell(4, c).value = rec.date;
      }

      // Используем только найденные строки.
      for (const [r, tag] of mapping) {
        const key = norm(tag);

        if (rec.values.has(key)) {
          ws.getCell(r, c).value =
            rec.values.get(key);
        }
      }
    }

    if (added) {
      copyColStyle(ws, 5, next);

      ws.getCell(5, next++).value = 'AVE';
    }
  }

  return wb.xlsx.writeBuffer();
}