import ExcelJS from 'exceljs';

import { txtToJson } from './txtToJson.js';

import {
  findExistingSampleColumn,
  findLastUsedDataColumn,
} from "../../shared/excel/sampleIdentity.js";

import {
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
// Исходная строка для совместимости,
// раздел, название показателя, тег TXT
// --------------------------------------------------

const DEFINITIONS = {
  '1420': [
    [30, 'stat', 'ML, dNm', 'ML'],
    [31, 'stat', 'MH, dNm', 'MH'],
    [32, 'stat', 'Ts1, min', 'ts1'],
    [33, 'stat', 'Ts2, min', 'ts2'],
    [34, 'stat', 'T10, min', 't10'],
    [35, 'stat', 'T50, min', 't50'],
    [36, 'stat', 'T90, min', 't90'],
  ],

  '1000': [
    [38, 'physical', 'M50, MPa', 'Mod. 50%'],
    [39, 'physical', 'M100, MPa', 'Mod. 100%'],
    [40, 'physical', 'M200, MPa', 'Mod. 200%'],
    [41, 'physical', 'M300, MPa', 'Mod. 300%'],
    [42, 'physical', 'TS, MPa', 'TS'],
    [43, 'physical', 'E, %', 'E'],
  ],

  '1500': [
    [44, 'physical', 'Sh.A @23C', 'Hardness Med'],
  ],

  '1990': [
    [77, 'dispergrader', 'X', 'X mean'],
    [78, 'dispergrader', 'Y', 'Y mean'],
  ],

  '51001': [
    [7, 'density', 'Density MB1', 'МB А'],
    [8, 'density', 'Density MB2', 'МB В'],
    [9, 'density', 'Density MB3', 'МB C'],

    [
      10,
      'density',
      'Density FB (после PMDR)',
      'FB (PMDR)',
    ],

    [
      11,
      'density',
      'Density FB (вулк)',
      'FB (вулк.)',
    ],
  ],
};

// Сохраняем предыдущие экспорты для совместимости.
// Для заполнения используем динамические строки.

export const TXT_MAPPINGS = Object.fromEntries(
  Object.entries(DEFINITIONS).map(
    ([code, entries]) => [
      code,
      entries.map(([r, , , tag]) => [r, tag]),
    ]
  )
);

export const RHEOMETER_ROWS =
  TXT_MAPPINGS['1420'];

// --------------------------------------------------
// Группировка исходных записей
// --------------------------------------------------

function toRawRows(records) {
  const map = new Map();

  for (const r of records) {
    const key = JSON.stringify([
      r.name,
      r.sampleCodeNumber,
      r.testcode,
      r.test,
      r.remark,
      r.status,
    ]);

    if (!map.has(key)) {
      map.set(key, {
        ...r,
        values: {},
        limits: {},
      });
    }

    const row = map.get(key);

    row.values[r.tag] = r.value;

    row.limits[r.tag] = {
      lower: spec(r.lower),
      upper: spec(r.upper),
    };
  }

  return [...map.values()];
}

// --------------------------------------------------
// Обработка Pass / Fail
// --------------------------------------------------

function resolveTestcodeGroup(rows) {
  const pass = rows.find(
    r => /^pass$/i.test(r.status)
  );

  if (pass) return pass;

  const fails = rows.filter(
    r => /^fail$/i.test(r.status)
  );

  if (!fails.length) {
    return rows[0];
  }

  const values = {};
  const limits = {};

  const tags = new Set(
    fails.flatMap(r => Object.keys(r.values))
  );

  for (const tag of tags) {
    const lim = {
      lower: null,
      upper: null,
    };

    const candidates = [];

    for (const r of fails) {
      lim.lower ??=
        r.limits[tag]?.lower ?? null;

      lim.upper ??=
        r.limits[tag]?.upper ?? null;

      const n = number(r.values[tag]);

      if (n != null) {
        candidates.push(n);
      }
    }

    limits[tag] = lim;

    if (!candidates.length) continue;

    const distance = n =>
      Math.min(
        lim.lower == null
          ? Infinity
          : Math.abs(n - lim.lower),

        lim.upper == null
          ? Infinity
          : Math.abs(n - lim.upper)
      );

    values[tag] = candidates.reduce(
      (best, n) =>
        distance(n) < distance(best)
          ? n
          : best
    );
  }

  return {
    status: 'Fail',
    values,
    limits,
  };
}

// --------------------------------------------------
// Основная функция
// --------------------------------------------------

export async function fillExcelFromTxt(
  templateBuffer,
  txt,
  warnings = []
) {
  const rawRows = toRawRows(txtToJson(txt));
  const tests = new Map();

  for (const r of rawRows) {
    if (
      r.sampleCodeNumber == null ||
      !DEFINITIONS[r.testcode]
    ) {
      continue;
    }

    const key = JSON.stringify([
      r.name,
      r.sampleCodeNumber,
      r.testcode,
    ]);

    if (!tests.has(key)) {
      tests.set(key, []);
    }

    tests.get(key).push(r);
  }

  const samples = new Map();
  const limitsByCode = new Map();

  // --------------------------------------------------
  // Группировка образцов и лимитов
  // --------------------------------------------------

  for (const rows of tests.values()) {
    const {
      name,
      sampleCodeNumber,
      testcode,
    } = rows[0];

    const resolved = resolveTestcodeGroup(rows);

    const key = JSON.stringify([
      name,
      sampleCodeNumber,
    ]);

    if (!samples.has(key)) {
      samples.set(key, {
        name,
        sampleCodeNumber,
        tests: [],
      });
    }

    samples.get(key).tests.push({
      testcode,
      ...resolved,
    });

    if (!limitsByCode.has(testcode)) {
      limitsByCode.set(testcode, new Map());
    }

    const limits = limitsByCode.get(testcode);

    for (const [, , , tag] of DEFINITIONS[testcode]) {
      if (!limits.has(tag)) {
        limits.set(tag, {
          lower: null,
          upper: null,
        });
      }

      const lim = limits.get(tag);

      lim.lower ??=
        resolved.limits[tag]?.lower ?? null;

      lim.upper ??=
        resolved.limits[tag]?.upper ?? null;
    }
  }

  // --------------------------------------------------
  // Загрузка и анализ Excel
  // --------------------------------------------------

  const wb = new ExcelJS.Workbook();

  await wb.xlsx.load(templateBuffer);

  const ws = getTemplateSheet(wb);

  const layout = inspectTemplate(ws);
  const mappings = new Map();

  // --------------------------------------------------
  // Поиск строк и заполнение лимитов
  // --------------------------------------------------

  for (const [code, definitions] of Object.entries(
    DEFINITIONS
  )) {
    const limits = limitsByCode.get(code);

    const mapping = resolveMappings(
      layout,

      definitions.map(
        ([, section, label, tag]) => [
          section,
          label,
          tag,
        ]
      ),

      warnings,

      () => Boolean(limits)
    );

    mappings.set(code, mapping);

    for (const [r, tag] of mapping) {
      const lim = limits?.get(tag);

      for (const [c, side] of [
        [3, 'lower'],
        [4, 'upper'],
      ]) {
        const cell = ws.getCell(r, c);

        writeLimit(
          cell,
          limits
            ? lim?.[side]
            : cell.value === ''
              ? null
              : cell.value
        );
      }
    }
  }

  // --------------------------------------------------
  // Сортировка образцов
  // --------------------------------------------------

  const sorted = [...samples.values()].sort(
    (a, b) =>
      compare(
        a.sampleCodeNumber,
        b.sampleCodeNumber
      ) || compare(a.name, b.name)
  );

  let next = findLastUsedDataColumn(ws) + 1;

  // --------------------------------------------------
  // Заполнение образцов
  // --------------------------------------------------

  for (const sample of sorted) {
    let c = findExistingSampleColumn(
      ws,
      sample.sampleCodeNumber
    );

    if (c == null) {
      c = next++;

      copyColStyle(ws, 10, c);

      ws.getCell(5, c).value =
        sample.sampleCodeNumber;
    }

    const current = ws.getCell(2, c);

    if (
      /\s-\sJ\d+/i.test(sample.name) ||
      !current.value
    ) {
      current.value = sample.name;
    }

    for (const test of sample.tests) {
      const mapping =
        mappings.get(test.testcode) || [];

      for (const [r, tag] of mapping) {
        const raw = test.values[tag];

        if (
          raw == null ||
          String(raw).trim() === ''
        ) {
          continue;
        }

        const n = number(raw);

        ws.getCell(r, c).value =
          n == null ? raw : round2(n);
      }
    }
  }

  return wb.xlsx.writeBuffer();
}

export const fillExcelFromTxtRheometer =
  fillExcelFromTxt;