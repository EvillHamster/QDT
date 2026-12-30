
import {log} from "./shared/logger.js";
import ProgressPanel from "./shared/components/ProgressPanel.jsx";
import {createReportRunner} from "./features/report/reportRunner.js";
import { useRef, useState } from 'react';

import { fillExcel } from "./features/quasar/fillExcel.js";
import {
  fillExcelFromTxtRheometer,
} from "./features/daisy/fillExcelFromTxt.js";

import { fillExcelFromRpa } from "./features/rpa/fillExcelFromRpa.js";
import { fillAverages } from "./features/report/fillAverages.js";

import RpaSearch from "./features/rpa/RpaSearch.jsx";
import {
  openReportTab,
  showReportTab,
  closeReportTab,
} from "./features/report/reportTab.jsx";
import { readReportPreview } from "./features/report/readReportPreview.js";

import "./styles/index.css";

const BUILTIN_TEMPLATE =
  `${import.meta.env.BASE_URL}templates/QDT-template.xlsx`;

const XLSX_TYPE =
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

// Проверка формата шаблона.
function validateXlsx(buffer, message) {
  const bytes = new Uint8Array(buffer);

  if (
    bytes.length < 4 ||
    bytes[0] !== 0x50 ||
    bytes[1] !== 0x4b ||
    bytes[2] !== 0x03 ||
    bytes[3] !== 0x04
  ) {
    throw new Error(message);
  }

  return buffer;
}

// Получение шаблона.
async function getTemplateBuffer(mode, file) {
  if (mode === 'custom') {
    if (!file) {
      throw new Error(
        'Выберите Excel-шаблон (.xlsx)'
      );
    }

    return validateXlsx(
      await file.arrayBuffer(),
      'Выбранный файл не является XLSX-файлом.'
    );
  }

  const response = await fetch(
    BUILTIN_TEMPLATE
  );

  if (!response.ok) {
    throw new Error(
      'Не удалось загрузить встроенный шаблон. ' +
      'Проверьте public/templates/QDT-template.xlsx.'
    );
  }

  return validateXlsx(
    await response.arrayBuffer(),
    'Встроенный шаблон не найден или повреждён.'
  );
}

// Универсальное поле выбора файла.
function FileField({
  label,
  accept,
  file,
  inputRef,
  onChange,
  onClear,
  disabled,
}) {
  return (
    <div className="field">

      <label className="field-label">
        {label}
      </label>

      <div className="file-box">

        <span
          className={`file-name ${
            file ? 'has-file' : ''
          }`}
          title={file?.name}
        >
          {file
            ? file.name
            : 'Файл не выбран'}
        </span>

        <div className="file-actions">

          {file && (
            <button
              type="button"
              className="btn-clear-item"
              onClick={onClear}
              disabled={disabled}
            >
              Очистить
            </button>
          )}

          <button
            type="button"
            className="btn-choose"
            disabled={disabled}
            onClick={() =>
              inputRef.current?.click()
            }
          >
            {file ? 'Заменить' : 'Выбрать'}
          </button>

        </div>

        <input
          ref={inputRef}
          type="file"
          accept={accept}
          className="hidden-input"
          aria-label={label}
          disabled={disabled}
          onChange={e => {
            const selected =
              e.target.files?.[0];

            if (selected) {
              onChange(selected);
            }

            e.target.value = '';
          }}
        />

      </div>

    </div>
  );
}

export default function App() {
  const [templateMode, setTemplateMode] =
    useState('auto');

  const [template, setTemplate] =
    useState(null);

  const [jsonFile, setJsonFile] =
    useState(null);

  const [txtFile, setTxtFile] =
    useState(null);

  const [status, setStatus] =
    useState('');

  const [error, setError] =
    useState('');

  const [warnings, setWarnings] =
    useState([]);

  const [loading, setLoading] =
    useState(false);
  const [reportProgress,setReportProgress]=useState(null);

  const [rpaKey, setRpaKey] =
    useState(0);

  const [hasRpa, setHasRpa] =
    useState(false);

  const [rpaResult, setRpaResult] =
    useState(null);

  const [rpaBusy, setRpaBusy] =
    useState(false);
  const [preview, setPreview] = useState(null);
  const [reportBuffer, setReportBuffer] = useState(null);

  const previewTab = useRef(null);
  const templateRef = useRef(null);
  const jsonRef = useRef(null);
  const txtRef = useRef(null);

  const hasAnyFile = Boolean(
    template ||
    jsonFile ||
    txtFile ||
    hasRpa
  );

  function clearMessages() {
    closeReportTab(previewTab.current);
    previewTab.current = null;
    setPreview(null);
    setReportBuffer(null);
    setStatus('');
    setError('');
    setWarnings([]);
  }

  function updateFile(setter, file) {
    setter(file);
    clearMessages();
  }

  function clearFile(setter, ref) {
    setter(null);

    if (ref.current) {
      ref.current.value = '';
    }

    clearMessages();
  }

  // Очистка всех источников.
  function handleClearAll() {
    setTemplate(null);
    setJsonFile(null);
    setTxtFile(null);

    setTemplateMode('auto');

    setHasRpa(false);
    setRpaResult(null);
    setRpaBusy(false);

    setRpaKey(k => k + 1);

    for (const ref of [
      templateRef,
      jsonRef,
      txtRef,
    ]) {
      if (ref.current) {
        ref.current.value = '';
      }
    }

    clearMessages();
  }

  // Основная обработка.
  async function handleProcess() {
    if (loading || rpaBusy) return;

    clearMessages();

    if (
      templateMode === 'custom' &&
      !template
    ) {
      setError(
        'Выберите Excel-шаблон (.xlsx)'
      );

      return;
    }

    if (
      hasRpa &&
      (
        !rpaResult ||
        rpaResult.matched > rpaResult.rows.length
      )
    ) {
      setError(
        'Выполните полный поиск RPA или уточните запрос.'
      );

      return;
    }

    if (
      !jsonFile &&
      !txtFile &&
      !rpaResult?.rows.length
    ) {
      setError(
        'Выберите JSON, TXT или найдите образцы RPA.'
      );

      return;
    }

    previewTab.current = openReportTab(null);
    setLoading(true);

    let runner;

    try {
      runner = createReportRunner([
        'template',
        ...(jsonFile ? ['json'] : []),
        ...(txtFile ? ['txt'] : []),
        ...(rpaResult ? ['rpa'] : []),
        'averages',
        'preview'
      ], info => {
        setReportProgress(info);

        const tab = previewTab.current;

        if (tab?.root && !tab.win.closed) {
          tab.root.render(
            <ProgressPanel info={info}/>
          );
        }
      });
      // 1. Получаем Excel-шаблон.
      let current = await runner.step('template',()=>getTemplateBuffer(templateMode,template));

      const skipped = [];

      // 2. Обработка Quasar JSON.
      if (jsonFile) {
        current = await runner.run('json',
          current,
          await jsonFile.text(),
          skipped
        );
      }

      // 3. Обработка Daisy TXT.
      if (txtFile) {
        const txt = new TextDecoder(
          'windows-1251'
        ).decode(
          await txtFile.arrayBuffer()
        );

        current = await runner.run('txt',
          current,
          txt,
          skipped
        );
      }

      // 4. Интеграция RPA.
      let rpaReport = null;

      if (rpaResult) {
        const imported = await runner.run('rpa',
          current,
          rpaResult,
          skipped,
          {
            standalone: !jsonFile && !txtFile,

            confirmAdd: samples =>
              (previewTab.current && !previewTab.current.win.closed
                ? previewTab.current.win
                : window).confirm(
                'В отчёте нет следующих образцов RPA:\n\n' +

                samples.slice(0, 30).join(', ') +

                (
                  samples.length > 30
                    ? ` и ещё ${samples.length - 30}`
                    : ''
                ) +

                '\n\nДобавить их в отчёт?'
              ),
          }
        );

        current = imported.buffer;
        rpaReport = imported.report;
      }

      // 5. Расчёт средних, сортировка,
      // проверка лимитов и форматирование.
      current = await runner.run('averages',current);

      // 6. Скачиваем результат.
      const ready = await runner.run('preview',current);
      setPreview(ready);
      setReportBuffer(current);
      showReportTab(
        previewTab.current,
        ready,
        current
      );

      setWarnings([...new Set(skipped)]);
      log('SUCCESS','REPORT','Отчёт сформирован. Предупреждений: '+new Set(skipped).size);

      let message =
        'Отчёт сформирован. Проверьте данные перед скачиванием.';

      if (rpaReport) {
        message +=
          ` RPA: обновлено — ${rpaReport.updated},` +
          ` добавлено — ${rpaReport.added},` +
          
          ` пропущено — ${rpaReport.skipped}.`;
      }

      setStatus(message);

    } catch (e) {
      closeReportTab(previewTab.current);
      previewTab.current = null;
      setError(
        e?.message ||
        'Ошибка обработки файлов'
      );

    } finally {
      runner?.close();
      setReportProgress(null);
      setLoading(false);
    }
  }

  return (
    <div className="page">

      <div className="card">

        <span className="badge">
          QUALITY DATA TEST
        </span>

        <h1 className="title">
          Заполнение шаблона
        </h1>

        <p className="subtitle">
          Выберите способ формирования
          отчёта и источники данных.
        </p>

        {/* 1. Выбор шаблона */}

        <fieldset
          className="field"
          disabled={loading}
          style={{
            marginInline: 0,
            padding: 0,
            border: 0,
            minWidth: 0,
          }}
        >

          <legend className="field-label">
            1. Excel-шаблон
          </legend>

          {[
            {
              value: 'auto',
              label:
                'Создать новый отчёт автоматически',
            },
            {
              value: 'custom',
              label:
                'Использовать свой Excel-шаблон',
            },
          ].map(option => (
            <label
              key={option.value}
              className="file-box"
              style={{
                cursor: loading
                  ? 'default'
                  : 'pointer',

                marginBottom: 8,
                borderStyle: 'solid',

                borderColor:
                  templateMode === option.value
                    ? '#28556d'
                    : '#c8d0d5',

                background:
                  templateMode === option.value
                    ? '#edf3f6'
                    : '#f8fafc',
              }}
            >

              <span
                style={{
                  fontSize: 14,
                  fontWeight: 600,
                }}
              >
                {option.label}
              </span>

              <input
                type="radio"
                name="templateMode"
                value={option.value}
                checked={
                  templateMode === option.value
                }
                onChange={() => {
                  setTemplateMode(option.value);
                  clearMessages();
                }}
                style={{
                  accentColor: '#28556d',
                  flexShrink: 0,
                }}
              />

            </label>
          ))}

          {templateMode === 'auto' && (
            <p
              style={{
                fontSize: 12,
                color: '#64748b',
                margin: '8px 0 0',
              }}
            >
              Используется встроенный пустой
              шаблон QDT-template.xlsx.
            </p>
          )}

        </fieldset>

        {templateMode === 'custom' && (
          <FileField
            label="Ваш Excel-шаблон (.xlsx)"
            accept=".xlsx"
            file={template}
            inputRef={templateRef}
            onChange={file =>
              updateFile(setTemplate, file)
            }
            onClear={() =>
              clearFile(setTemplate, templateRef)
            }
            disabled={loading}
          />
        )}

        {/* 2. Quasar */}

        <FileField
          label="2. JSON — Данные с Quasar (.json)"
          accept=".json"
          file={jsonFile}
          inputRef={jsonRef}
          onChange={file =>
            updateFile(setJsonFile, file)
          }
          onClear={() =>
            clearFile(setJsonFile, jsonRef)
          }
          disabled={loading}
        />

        {/* 3. Daisy */}

        <FileField
          label="3. TXT — Данные с Daisy (.txt)"
          accept=".txt"
          file={txtFile}
          inputRef={txtRef}
          onChange={file =>
            updateFile(setTxtFile, file)
          }
          onClear={() =>
            clearFile(setTxtFile, txtRef)
          }
          disabled={loading}
        />

        {/* 4. RPA */}

        <RpaSearch
          key={rpaKey}
          disabled={loading}
          onFileChange={setHasRpa}

          onResult={value => {
            setRpaResult(value);
            clearMessages();
          }}

          onBusyChange={setRpaBusy}
        />

        <button
          type="button"
          className="btn-primary"
          onClick={handleProcess}
          disabled={
            loading ||
            rpaBusy ||
            (
              hasRpa &&
              (
                !rpaResult ||
                rpaResult.matched >
                rpaResult.rows.length
              )
            )
          }
        >
          {loading
            ? 'Обработка...'
            : 'Сформировать отчёт'}
        </button>
        {loading && reportProgress && <ProgressPanel info={reportProgress}/>}

        {hasAnyFile && (
          <button
            type="button"
            className="btn-clear"
            onClick={handleClearAll}
            disabled={loading}
          >
            Очистить всё
          </button>
        )}

        {error && (
          <div
            role="alert"
            className="msg msg-error"
          >
            {error}
          </div>
        )}

        {status && (
          <div
            role="status"
            className="msg msg-success"
          >
            {status}
          </div>
        )}

        {warnings.length > 0 && (
          <div
            role="status"
            className="msg"
            style={{
              background: '#fffbeb',
              border: '1px solid #fcd34d',
              color: '#92400e',
              textAlign: 'left',
            }}
          >

            <strong>
              Предупреждений: {warnings.length}
            </strong>

            <ul
              style={{
                paddingLeft: 18,
                marginBottom: 0,
              }}
            >
              {warnings.map(message => (
                <li key={message}>
                  {message}
                </li>
              ))}
            </ul>

          </div>
        )}

        {preview && reportBuffer && (
          <button
            type="button"
            className="btn-primary"
            onClick={() => {
              previewTab.current = openReportTab(
                previewTab.current
              );

              const opened = showReportTab(
                previewTab.current,
                preview,
                reportBuffer
              );

              if (!opened) {
                setError(
                  'Разрешите всплывающие окна для QDT.'
                );
              }
            }}
          >
            Предпросмотр отчёта
          </button>
        )}

        
        <p className="footer-note">
          Все вычисления происходят
          локально в браузере и никуда не уходят
        </p>

      </div>

    </div>
  );
}