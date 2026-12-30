
import {fillExcel} from "../quasar/fillExcel.js";
import {fillExcelFromTxtRheometer}
  from "../daisy/fillExcelFromTxt.js";
import {fillExcelFromRpa} from "../rpa/fillExcelFromRpa.js";
import {fillAverages} from './fillAverages.js';
import {readReportPreview} from './readReportPreview.js';

const tasks = {
  json: fillExcel,
  txt: fillExcelFromTxtRheometer,
  rpa: fillExcelFromRpa,
  averages: fillAverages,
  preview: readReportPreview
};

let resolveConfirm;

self.onmessage = async ({data}) => {

  if (data.type === 'confirmation') {
    resolveConfirm?.(data.accepted);
    resolveConfirm = undefined;
    return;
  }

  try {
    const args = data.args;

    if (data.task === 'rpa' && data.confirm) {
      args[3] = {
        ...args[3],
        confirmAdd: samples => new Promise(resolve => {
          resolveConfirm = resolve;

          self.postMessage({
            type: 'confirm',
            samples
          });
        })
      };
    }

    const value = await tasks[data.task](...args);

    self.postMessage({
      type: 'result',
      value,
      warnings: Array.isArray(args[2]) ? args[2] : []
    });

  } catch (error) {
    self.postMessage({
      type: 'error',
      message: error.message || 'Ошибка формирования отчёта'
    });
  }
};
