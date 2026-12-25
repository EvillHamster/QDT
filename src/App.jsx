import React, { useState } from 'react';
import { fillExcel } from './fillExcel.js';
import { fillExcelFromTxtRheometer } from './fillExcelFromTxt.js';

export default function App() {
  const [templateFile, setTemplateFile] = useState(null);
  const [jsonFile, setJsonFile] = useState(null);
  const [txtFile, setTxtFile] = useState(null);
  const [status, setStatus] = useState({ type: '', text: '' });
  const [busy, setBusy] = useState(false);

  const handleProcess = async () => {
    if (!templateFile) {
      setStatus({ type: 'info', text: 'Выберите Excel-шаблон.' });
      return;
    }
    if (!jsonFile && !txtFile) {
      setStatus({
        type: 'info',
        text: 'Выберите хотя бы один источник данных (JSON или TXT).',
      });
      return;
    }

    setBusy(true);
    setStatus({ type: 'info', text: 'Обработка данных...' });

    try {
      let buf = await templateFile.arrayBuffer();

      if (jsonFile) {
        const jsonText = await jsonFile.text();
        buf = await fillExcel(buf, jsonText);
      }

      if (txtFile) {
        const txtBuf = await txtFile.arrayBuffer();
        const txt = new TextDecoder('windows-1251').decode(txtBuf);
        buf = await fillExcelFromTxtRheometer(buf, txt);
      }

      const blob = new Blob([buf], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = 'QDL.xlsx';
      a.click();
      URL.revokeObjectURL(url);

      setStatus({ type: 'success', text: 'Готово! Файл QDL.xlsx скачан.' });
    } catch (e) {
      console.error(e);
      setStatus({ type: 'error', text: 'Ошибка: ' + e.message });
    } finally {
      setBusy(false);
    }
  };

  return (
    <div className="app-container">
      <div className="card">
        <div className="header">
          <span className="badge">Quality Data Test</span>
          <h1>Заполнение шаблона</h1>
          <p className="subtitle">
            Загрузите Excel-шаблон и источники данных — JSON и/или TXT.
          </p>
        </div>

        <div className="file-block">
          <label className="file-label">1. Excel-шаблон (.xlsx)</label>
          <label className="file-drop">
            <input
              type="file"
              accept=".xlsx"
              onChange={(e) => setTemplateFile(e.target.files?.[0] || null)}
            />
            {templateFile ? (
              <span className="file-name">{templateFile.name}</span>
            ) : (
              <span className="file-placeholder">Файл не выбран</span>
            )}
            <span className="choose-btn">Выбрать</span>
          </label>
        </div>

        <div className="file-block">
          <label className="file-label">2. JSON — Данные с Quasar (.json)</label>
          <label className="file-drop">
            <input
              type="file"
              accept=".json"
              onChange={(e) => setJsonFile(e.target.files?.[0] || null)}
            />
            {jsonFile ? (
              <span className="file-name">{jsonFile.name}</span>
            ) : (
              <span className="file-placeholder">Файл не выбран</span>
            )}
            <span className="choose-btn">Выбрать</span>
          </label>
        </div>

        <div className="file-block">
          <label className="file-label">3. TXT — Данные с Daisy (.txt)</label>
          <label className="file-drop">
            <input
              type="file"
              accept=".txt"
              onChange={(e) => setTxtFile(e.target.files?.[0] || null)}
            />
            {txtFile ? (
              <span className="file-name">{txtFile.name}</span>
            ) : (
              <span className="file-placeholder">Файл не выбран</span>
            )}
            <span className="choose-btn">Выбрать</span>
          </label>
        </div>

        <button className="process-btn" onClick={handleProcess} disabled={busy}>
          {busy ? 'Обработка...' : 'Обработать и скачать'}
        </button>

        {status.text && (
          <div className={`status ${status.type}`}>{status.text}</div>
        )}

        <div className="footer-note">
          Все вычисления происходят локально в браузере и никуда не уходят
        </div>
      </div>
    </div>
  );
}