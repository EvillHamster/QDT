
import { openRpa, searchRpa } from './rpaReader.js';

self.onmessage = async ({data}) => {
  const startedAt = Date.now();
  const total = data.files.length * 3;

  let lastTime = 0;
  let lastPhase = '';
  let lastPercent = 0;
  let scanned = 0;

  const sections = [];

  function emit(info, step, fraction = 0, force = false) {
    const now = Date.now();

    const percent = Math.max(
      lastPercent,
      Math.min(99, 100 * (step - 1 + fraction) / total)
    );

    if (
      force ||
      info.phase !== lastPhase ||
      now - lastTime >= 100
    ) {
      self.postMessage({
        type: 'progress',
        ...info,
        percent,
        step,
        total,
        startedAt,
        scanned: scanned + (info.scanned || 0)
      });

      lastTime = now;
      lastPhase = info.phase;
      lastPercent = percent;
    }
  }

  try {
    for (
      const [i, {file, section, label}]
      of data.files.entries()
    ) {
      const readStep = i * 3 + 1;
      const openStep = readStep + 1;
      const searchStep = openStep + 1;

      // Фактическое чтение байтов файла
      const raw = new Uint8Array(file.size);
      const reader = file.stream().getReader();

      let loaded = 0;

      const phase = label + ' — Загрузка файла';

      emit({
        phase,
        detailPercent: 0
      }, readStep, 0, true);

      while (true) {
        const {done, value} = await reader.read();

        if (done) break;

        raw.set(value, loaded);
        loaded += value.length;

        const fraction = file.size
          ? loaded / file.size
          : 1;

        emit({
          phase,
          detailPercent: fraction * 100
        }, readStep, fraction);
      }

      // Открытие Excel
      emit({
        phase: label + ' — Открытие Excel'
      }, openStep, 0, true);

      const book = await openRpa(
        {arrayBuffer: async () => raw.buffer},
        info => emit({
          phase: label + ' — ' + info.phase,
          detailPercent: info.percent
        }, openStep)
      );

      // Поиск по всем листам
      emit({
        phase: label + ' — Поиск'
      }, searchStep, 0, true);

      const result = await searchRpa(
        book,
        data.query,
        info => {
          const m = info.phase.match(
            /лист\s+(\d+)\s*\/\s*(\d+)/i
          );

          const local = Number.isFinite(info.percent)
            ? Math.max(0, Math.min(100, info.percent)) / 100
            : 0;

          const fraction = m
            ? (Number(m[1]) - 1 + local) / Number(m[2])
            : book.sheets.length === 1 ? local : 0;

          emit({
            ...info,
            phase: label + ' — ' + info.phase
          }, searchStep, fraction);
        }
      );

      sections.push({
        ...result,
        section,
        label,
        query: data.query
      });

      scanned += result.scanned;
    }

    const result = {
      sections,
      rows: sections.flatMap(s => s.rows),
      matched: sections.reduce((n, s) => n + s.matched, 0),
      scanned,
      query: data.query
    };

    self.postMessage({
      type: 'progress',
      phase: 'Поиск завершён',
      percent: 100,
      step: total,
      total,
      startedAt,
      scanned
    });

    self.postMessage({
      type: 'result',
      result
    });

  } catch (error) {
    self.postMessage({
      type: 'error',
      message: error.message || 'Ошибка чтения RPA'
    });
  }
};
