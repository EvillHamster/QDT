const text = v =>
  String(v?.result ?? v ?? '').trim();

export const norm = v =>
  text(v)
    .normalize('NFKC')
    .replace(/\s+/g, ' ')
    .trim();

const key = v =>
  norm(v)
    .toLowerCase()
    .replace(/\s+/g, '');

// --------------------------------------------------
// Разделы тестирования
// --------------------------------------------------

const SECTIONS = {
  density: 'Density',

  mooney: 'Mooney',

  scorch: 'MV Scorch @127°C',

  qc: "MDR QC 3.5'/190°C (4100)",

  stat: "MDR Stat 25'/160°C (1420)",

  physical: "Ph.test 20'/150°C (1000/ 1500)",

  freq: 'FreqSweep RubberFS100',

  strain: 'StrainSweep RubberSS70',

  rpa170: 'RPA TanDelta 170C_10, 60',

  rpa60: 'RPA TanDelta 60C',

  dispergrader: 'Dispergrader 1990',

  rebound: 'Эластичность по отскоку',

  tear: 'Сопротивление раздиру',

  dma: 'DMA EPLEXOR 500 N (time/temp, Hz, degr)',

  dma3200: 'DMA3200 (time/temp, Hz, degr)',

  ozone:
    'Ozone ( деформации 20 %, концентрация озона - 50 pphm, температура - 40 °С)',

  adhesion: 'Adhesion',
};

const SECTION_KEYS = new Map(
  Object.entries(SECTIONS).map(
    ([id, label]) => [key(label), id]
  )
);

// --------------------------------------------------
// Проверка Excel-шаблона
// --------------------------------------------------

export function getTemplateSheet(wb) {
  const valid = ws =>
    ws &&
    key(ws.getCell('C1').value) === 'tol.-' &&
    key(ws.getCell('D1').value) === 'tol.+' &&
    ['AVE', 'STDEV', 'Count', 'Cp', 'CpK'].every(
      (v, i) =>
        key(ws.getCell(5, 5 + i).value) === key(v)
    );

  const named = wb.getWorksheet('lab data');

  if (named && valid(named)) {
    return named;
  }

  const candidates = named
    ? []
    : wb.worksheets.filter(valid);

  if (candidates.length === 1) {
    return candidates[0];
  }

  throw new Error(
    'Неподходящий шаблон: не найдена исходная шапка QDT ' +
    '(C1:D1 и E5:I5). Не удаляйте первые пять строк.'
  );
}

// --------------------------------------------------
// Анализ структуры шаблона
// --------------------------------------------------

export function inspectTemplate(ws) {
  const sections = new Map();
  const dataRows = [];

  let active = null;
  let sectionRows = null;

  for (let r = 6; r <= ws.rowCount; r++) {
    const cell = ws.getCell(r, 1);
    const label = key(cell.value);

    if (!label) continue;

    // Не обрабатываем область примечаний.
    if (label === key('Примечание')) {
      break;
    }

    const id = SECTION_KEYS.get(label);

    // Найден заголовок раздела.
    if (id) {
      active = id;
      sectionRows = new Map();

      if (!sections.has(id)) {
        sections.set(id, []);
      }

      sections.get(id).push(sectionRows);

      continue;
    }

    // Неизвестный зелёный заголовок:
    // считаем его границей нового раздела.
    const color =
      cell.fill?.fgColor?.argb?.toUpperCase();

    if (color === 'FF92D050') {
      active = null;
      sectionRows = null;

      continue;
    }

    dataRows.push(r);

    // Сохраняем номер строки каждого показателя.
    if (active && sectionRows) {
      if (!sectionRows.has(label)) {
        sectionRows.set(label, []);
      }

      sectionRows.get(label).push(r);
    }
  }

  return {
    dataRows,

    resolve(section, label) {
      const blocks = sections.get(section);

      if (!blocks) {
        return { reason: 'нет раздела' };
      }

      if (blocks.length !== 1) {
        return {
          reason: 'несколько одинаковых разделов',
        };
      }

      const rows = blocks[0].get(key(label));

      if (!rows) {
        return { reason: 'нет показателя' };
      }

      if (rows.length !== 1) {
        return {
          reason: 'несколько одинаковых показателей',
        };
      }

      return {
        row: rows[0],
      };
    },
  };
}

// --------------------------------------------------
// Динамическое сопоставление показателей
// --------------------------------------------------

export function resolveMappings(
  layout,
  definitions,
  warnings,
  shouldWarn = () => true
) {
  const result = [];

  for (const [section, label, tag] of definitions) {
    const match = layout.resolve(section, label);

    if (match.row != null) {
      result.push([match.row, tag]);
    } else if (shouldWarn(tag)) {
      warnings.push(
        `${SECTIONS[section]} — ${label}: ${match.reason}`
      );
    }
  }

  return result;
}

// --------------------------------------------------
// Общие вспомогательные функции
// --------------------------------------------------

export const compare = (a, b) =>
  String(a).localeCompare(String(b), 'en', {
    numeric: true,
  });

export const round2 = n =>
  Math.round(n * 100) / 100;

export function number(v) {
  if (
    v == null ||
    String(v).trim() === ''
  ) {
    return null;
  }

  const n = Number(v);

  return Number.isFinite(n) ? n : null;
}

export function spec(v) {
  const n = number(v);

  return n === 0 ? null : n;
}

// --------------------------------------------------
// Копирование стилей
// --------------------------------------------------

export function copyColStyle(ws, from, to) {
  if (from === to) return;

  const lastRow = ws.rowCount;

  for (let r = 1; r <= lastRow; r++) {
    ws.getCell(r, to).style = structuredClone(
      ws.getCell(r, from).style || {}
    );
  }

  ws.getColumn(to).width =
    ws.getColumn(from).width;
}

// --------------------------------------------------
// Запись лимитов
// --------------------------------------------------

export function writeLimit(cell, value) {
  cell.value = value ?? '-';

  cell.style = {
    ...cell.style,

    font: {
      ...cell.font,
      size: 11,
      bold: true,
      color: { argb: 'FF000000' },
    },
  };
}