import { useRef, useState } from 'react';
import { fillExcel } from './fillExcel';
import { fillExcelFromTxtRheometer } from './fillExcelFromTxt';
import { fillAverages } from './fillAverages';
import './index.css';

export default function App() {
  const [template, setTemplate] = useState(null);
  const [jsonFile, setJsonFile] = useState(null);
  const [txtFile, setTxtFile] = useState(null);
  const [status, setStatus] = useState('');
  const [error, setError] = useState('');
  const [loading, setLoading] = useState(false);

  const templateRef = useRef(null);
  const jsonRef = useRef(null);
  const txtRef = useRef(null);

  // Кнопка "Очистить всё" показывается, как только выбран хотя бы один файл
  const hasAnyFile = Boolean(template || jsonFile || txtFile);

  const clearTemplate = () => {
    setTemplate(null);
    setStatus('');
    setError('');
    if (templateRef.current) templateRef.current.value = '';
  };

  const clearJson = () => {
    setJsonFile(null);
    setStatus('');
    setError('');
    if (jsonRef.current) jsonRef.current.value = '';
  };

  const clearTxt = () => {
    setTxtFile(null);
    setStatus('');
    setError('');
    if (txtRef.current) txtRef.current.value = '';
  };

  const handleClearAll = () => {
    setTemplate(null);
    setJsonFile(null);
    setTxtFile(null);
    setStatus('');
    setError('');
    if (templateRef.current) templateRef.current.value = '';
    if (jsonRef.current) jsonRef.current.value = '';
    if (txtRef.current) txtRef.current.value = '';
  };

  const handleProcess = async () => {
    setError('');
    setStatus('');

    if (!template) {
      setError('Выберите Excel-шаблон (.xlsx)');
      return;
    }
    if (!jsonFile && !txtFile) {
      setError('Выберите хотя бы один источник данных (JSON или TXT)');
      return;
    }

    setLoading(true);
    try {
      const buf = await template.arrayBuffer();
      let current = buf;

      if (jsonFile) {
        current = await fillExcel(current, await jsonFile.text());
      }

      if (txtFile) {
        const txt = new TextDecoder('windows-1251').decode(
          await txtFile.arrayBuffer()
        );
        current = await fillExcelFromTxtRheometer(current, txt);
      }

      // Автоматический расчёт AVE, STDEV, Count по всем заполненным колонкам образцов
      current = await fillAverages(current);

      const blob = new Blob([current], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = 'QDL.xlsx';
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(url);

      setStatus('Файл QDL.xlsx сформирован и скачан');
    } catch (e) {
      setError(e?.message || 'Ошибка обработки файлов');
    } finally {
      setLoading(false);
    }
  };

  return (
    <div className="page">
      <div className="card">
        <span className="badge">QUALITY DATA TEST</span>
        <h1 className="title">Заполнение шаблона</h1>
        <p className="subtitle">
          Загрузите Excel-шаблон и источники данных — JSON и/или TXT.
        </p>

        {/* 1. Excel-шаблон */}
        <div className="field">
          <label className="field-label">1. Excel-шаблон (.xlsx)</label>
          <div className="file-box">
            <span className={`file-name ${template ? 'has-file' : ''}`}>
              {template ? template.name : 'Файл не выбран'}
            </span>
            <div className="file-actions">
              {template && (
                <button
                  type="button"
                  className="btn-clear-item"
                  onClick={clearTemplate}
                  title="Очистить поле"
                >
                  Очистить
                </button>
              )}
              <button
                type="button"
                className="btn-choose"
                onClick={() => templateRef.current?.click()}
              >
                {template ? 'Заменить' : 'Выбрать'}
              </button>
            </div>
            <input
              ref={templateRef}
              type="file"
              accept=".xlsx"
              className="hidden-input"
              onChange={(e) => setTemplate(e.target.files?.[0] || null)}
            />
          </div>
        </div>

        {/* 2. JSON — Quasar */}
        <div className="field">
          <label className="field-label">2. JSON — Данные с Quasar (.json)</label>
          <div className="file-box">
            <span className={`file-name ${jsonFile ? 'has-file' : ''}`}>
              {jsonFile ? jsonFile.name : 'Файл не выбран'}
            </span>
            <div className="file-actions">
              {jsonFile && (
                <button
                  type="button"
                  className="btn-clear-item"
                  onClick={clearJson}
                  title="Очистить поле"
                >
                  Очистить
                </button>
              )}
              <button
                type="button"
                className="btn-choose"
                onClick={() => jsonRef.current?.click()}
              >
                {jsonFile ? 'Заменить' : 'Выбрать'}
              </button>
            </div>
            <input
              ref={jsonRef}
              type="file"
              accept=".json"
              className="hidden-input"
              onChange={(e) => setJsonFile(e.target.files?.[0] || null)}
            />
          </div>
        </div>

        {/* 3. TXT — Daisy */}
        <div className="field">
          <label className="field-label">3. TXT — Данные с Daisy (.txt)</label>
          <div className="file-box">
            <span className={`file-name ${txtFile ? 'has-file' : ''}`}>
              {txtFile ? txtFile.name : 'Файл не выбран'}
            </span>
            <div className="file-actions">
              {txtFile && (
                <button
                  type="button"
                  className="btn-clear-item"
                  onClick={clearTxt}
                  title="Очистить поле"
                >
                  Очистить
                </button>
              )}
              <button
                type="button"
                className="btn-choose"
                onClick={() => txtRef.current?.click()}
              >
                {txtFile ? 'Заменить' : 'Выбрать'}
              </button>
            </div>
            <input
              ref={txtRef}
              type="file"
              accept=".txt"
              className="hidden-input"
              onChange={(e) => setTxtFile(e.target.files?.[0] || null)}
            />
          </div>
        </div>

        <button
          type="button"
          className="btn-primary"
          onClick={handleProcess}
          disabled={loading}
        >
          {loading ? 'Обработка...' : 'Обработать и скачать'}
        </button>

        {hasAnyFile && (
          <button
            type="button"
            className="btn-clear"
            onClick={handleClearAll}
          >
            Очистить всё
          </button>
        )}

        {error && <div className="msg msg-error">{error}</div>}
        {status && <div className="msg msg-success">{status}</div>}

        <p className="footer-note">
          Все вычисления происходят локально в браузере и никуда не уходят
        </p>
      </div>
    </div>
  );
}