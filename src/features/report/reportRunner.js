import {log} from "../../shared/logger.js";

const labels = {
  template: 'Загрузка шаблона',
  json: 'Обработка JSON — Quasar',
  txt: 'Обработка TXT — Daisy',
  rpa: 'Заполнение RPA',
  averages: 'Расчёт AVE, STDEV, Count и лимитов',
  preview: 'Подготовка предпросмотра'
};

export function createReportRunner(steps, onProgress) {
  const worker = new Worker(
    new URL('./reportWorker.js', import.meta.url),
    {type: 'module'}
  );
  log('INFO','WORKER','Обработчик отчёта запущен');

  const startedAt = Date.now();
  const total = steps.length;

  let done = 0;
  let pending = null;
  let fatal = null;

  function emit(phase) {
    onProgress({
      phase,
      percent: 100 * done / total,
      step: Math.min(done + 1, total),
      total,
      startedAt
    });
  }

  function fail(error) {
    fatal = error;

    if (pending) {
      pending.reject(error);
      pending = null;
    }
  }

  worker.onerror = e => fail(
    new Error(e.message || 'Ошибка запуска обработчика Excel')
  );

  worker.onmessageerror = () => fail(
    new Error('Ошибка обмена с обработчиком Excel')
  );

  worker.onmessage = async ({data}) => {
    if (!pending) return;

    const job = pending;

    if (data.type === 'confirm') {
      log('WARN','RPA','Запрошено подтверждение добавления образцов: '+data.samples.length);
      try {
        const accepted = Boolean(
          await job.confirmAdd?.(data.samples)
        );

        if (pending === job) {
          worker.postMessage({
            type: 'confirmation',
            accepted
          });
        }
      } catch (error) {
        fail(error);
      }

      return;
    }

    pending = null;

    if (data.type === 'error') {
      job.reject(new Error(data.message));
    } else if (data.type === 'result') {
      if (job.warnings) {
        job.warnings.push(...data.warnings);
      }

      job.resolve(data.value);
    }
  };

  async function step(task, fn) {

      const modules = {
        template:'TEMPLATE',
        json:'JSON',
        txt:'TXT',
        rpa:'RPA',
        averages:'STATS/LIMITS',
        preview:'REPORT'
      };

      const module = modules[task] || 'REPORT';
      const started = performance.now();

      emit(labels[task]);

      log('INFO', module, labels[task] + ' — начало');

      try {
        const value = await fn();

        done++;

        log(
          'SUCCESS',
          module,
          'Завершено за ' +
          Math.round(performance.now() - started) +
          ' мс'
        );

        emit(
          done === total
            ? 'Отчёт готов'
            : labels[steps[done]]
        );

        return value;

      } catch (error) {
        log(
          'ERROR',
          module,
          'Сбой этапа: ' + labels[task]
        );

        throw error;
      }
    }

    

  function run(task, ...args) {
    return step(task, () => new Promise((resolve, reject) => {
      if (fatal) {
        reject(fatal);
        return;
      }

      const warnings = Array.isArray(args[2])
        ? args[2]
        : null;

      if (warnings) args[2] = [];

      let confirmAdd;

      if (task === 'rpa' && args[3]) {
        const {
          confirmAdd: callback,
          ...options
        } = args[3];

        confirmAdd = callback;
        args[3] = options;
      }

      pending = {
        resolve,
        reject,
        warnings,
        confirmAdd
      };

      try {
        worker.postMessage({
          task,
          args,
          confirm: !!confirmAdd
        });
      } catch (error) {
        pending = null;
        reject(error);
      }
    }));
  }

  return {
    step,
    run,
    close() {
      worker.terminate();log('INFO','WORKER','Обработчик отчёта остановлен');
    }
  };
}
