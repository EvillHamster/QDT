import {log} from "../../shared/logger.js";
import ProgressPanel from "../../shared/components/ProgressPanel.jsx";
import DateRangePicker from "../../shared/components/DateRangePicker.jsx";
import {
  useEffect,
  useRef,
  useState
} from 'react';

const sources = [
  {
    section: 'rpa170',
    label: 'RPA170°C_10% | RPA160°C_10%'
  },
  {
    section: 'rpa60',
    label: 'RPA TanDelta 60°C'
  }
];

const HEADERS = [
  'MH','ML','Ts1','Ts2',
  'T10','T25','T30','T50',
  'T60','T90',"G' 10%",
  'Tan delta 10%'
];

const initial = {
  compound: '',
  parties: '',
  samples: '',
  dateFrom: '',
  dateTo: ''
};

const fieldStyle = {
  width: '100%',
  padding: 10,
  border: '1px solid #c8d0d5',
  borderRadius: 4,
  font: 'inherit'
};

const cellStyle = {
  border: '1px solid #c8d0d5',
  padding: 6,
  textAlign: 'center'
};

const format = (v,i) =>
  v == null
    ? '-'
    : i >= 2 && i <= 9
      ? Math.floor(v/60) + ':' +
        String(v%60).padStart(2,'0')
      : v.toFixed(3);

const dateLabel = v =>
  v
    ? v.slice(8,10) + '.' +
      v.slice(5,7) + '.' +
      v.slice(0,4) + ' ' +
      v.slice(11,16)
    : '-';

export default function RpaSearch({
  disabled,
  onFileChange,
  onResult,
  onBusyChange
}) {
  const worker = useRef(null);

  const [files,setFiles] = useState({});
  const [query,setQuery] = useState({...initial});
  const [busy,setBusy] = useState(false);
  const [result,setResult] = useState(null);
  const [progress,setProgress] = useState(null);
  const [error,setError] = useState('');

  useEffect(
    () => () => worker.current?.terminate(),
    []
  );

  const selected = sources
    .filter(s=>files[s.section])
    .map(s=>({...s,file:files[s.section]}));

  const locked = disabled || busy;

  function invalidate() {
    setResult(null);
    onResult(null);
    setError('');
  }

  function stop() {
    worker.current?.terminate();
    worker.current = null;

    setBusy(false);
    onBusyChange(false);
    setProgress(null);
  }

  function setFile(section,file) {
    const next = {...files,[section]:file};

    setFiles(next);
    onFileChange(Object.values(next).some(Boolean));
    invalidate();
  }

  function update(key,value) {
    setQuery(q=>({...q,[key]:value}));
    invalidate();
  }

  function clearFilters() {
    setQuery({...initial});
    invalidate();
  }

  function search() {
    if (locked || !selected.length) return;

    invalidate();

    setBusy(true);
    onBusyChange(true);

    setProgress({phase:'Подготовка',percent:0,startedAt:Date.now()});

    const w = new Worker(
      new URL('./rpaWorker.js',import.meta.url),
      {type:'module'}
    );

    worker.current = w;

    let lastLog = '';

    log(
      'INFO',
      'WORKER',
      'Запущен поиск RPA, файлов: ' + selected.length
    );

    // Отдельный обработчик диагностики.
    // Существующий обработчик прогресса не трогаем.

    w.addEventListener('message', ({data}) => {

      if (worker.current !== w || !data) return;

      if (data.type === 'progress') {

        const phase = String(data.phase || 'Поиск RPA');

        const percent = Number.isFinite(data.percent)
          ? Math.floor(data.percent)
          : null;

        const key =
          data.step + ':' +
          phase + ':' +
          Math.floor((percent || 0) / 10);

        if (key !== lastLog) {
          lastLog = key;

          const module =
            phase.startsWith('RPA TanDelta 60')
              ? 'RPA60'
              : phase.startsWith('RPA170')
                ? 'RPA170'
                : 'RPA';

          log(
            'INFO',
            module,
            phase +
            (percent === null ? '' : ' — ' + percent + '%') +
            (Number.isFinite(data.scanned)
              ? ', строк: ' + data.scanned
              : '')
          );
        }

      } else if (data.type === 'result') {

        log(
          'SUCCESS',
          'RPA',
          'Поиск завершён: ' +
          (data.result?.matched ?? 0) +
          ' совпадений, ' +
          (data.result?.scanned ?? 0) +
          ' строк'
        );

      } else if (data.type === 'error') {

        log('ERROR','RPA','Ошибка фонового поиска');

      }
    });

    w.addEventListener('error', () => {

      if (worker.current === w) {
        log('ERROR','WORKER','Сбой обработчика RPA');
      }

    });

    w.onmessage = ({data}) => {
      if (worker.current !== w) return;

      if (data.type === 'progress') {
        setProgress(data);
      }

      if (data.type === 'result') {
        setResult(data.result);
        onResult(data.result);
        stop();
      }

      if (data.type === 'error') {
        setError(data.message);
        stop();
      }
    };

    w.onerror = e => {
      if (worker.current !== w) return;
      setError(e.message || 'Ошибка поиска RPA');
      stop();
    };

    w.postMessage({files:selected,query});
  }

  return (
    <div className="field">

      <label className="field-label">
        4. Данные RPA
      </label>

      {sources.map(s=>(
        <div key={s.section} className="field">

          <label className="field-label">
            {s.label}
          </label>

          <div className="file-box">

            <span
              className={'file-name '+(
                files[s.section]?'has-file':''
              )}
              title={files[s.section]?.name}
            >
              {files[s.section]?.name ||
                'Файл не выбран'}
            </span>

            <div className="file-actions">

              {files[s.section] && (
                <button
                  type="button"
                  className="btn-clear-item"
                  disabled={locked}
                  onClick={()=>setFile(s.section,null)}
                >
                  Очистить
                </button>
              )}

              <button
                type="button"
                className="btn-choose"
                disabled={locked}
                onClick={()=>document.getElementById(
                  'qdt-'+s.section
                ).click()}
              >
                {files[s.section]
                  ? 'Заменить'
                  : 'Выбрать'}
              </button>

            </div>

            <input
              id={'qdt-'+s.section}
              type="file"
              accept=".xls,.xlsx"
              className="hidden-input"
              disabled={locked}
              onChange={e=>{
                if(e.target.files?.[0]) {
                  setFile(
                    s.section,
                    e.target.files[0]
                  );
                }

                e.target.value='';
              }}
            />

          </div>
        </div>
      ))}

      {selected.length>0 && (
        <div style={{
          display:'grid',
          gridTemplateColumns:'minmax(0,1fr)',
          gap:8
        }}>

          
      {[
        ['compound', 'Смесь (обязательно)', 'ZYMF7'],
        ['parties', 'Коды партий', 'J-1103 J-1104, G-115'],
        ['samples', 'Образцы', '3844-3902, 4000']
      ].map(([key, label, placeholder]) => (
        <div key={key}>
          <label
            className="field-label"
            htmlFor={'rpa-filter-' + key}
          >
            {label}
          </label>

          <div className="rpa-filter-control">
            <input
              id={'rpa-filter-' + key}
              style={{...fieldStyle, flex: 1, minWidth: 0, paddingRight: 42, boxSizing: 'border-box'}}
              value={query[key]}
              placeholder={placeholder}
              disabled={locked}
              onChange={e => update(key, e.target.value)}
            />

            {query[key] && (
        <button
          type="button"
          className="rpa-filter-reset"
          disabled={locked}
          title="Очистить"
          aria-label={'Очистить: ' + label}
          onClick={() => update(key, '')}
        >
          ×
        </button>
      )}
          </div>
        </div>
      ))}

      <DateRangePicker
        from={query.dateFrom}
        to={query.dateTo}
        disabled={locked}
        onChange={(from, to) => {
          setQuery(q => ({
            ...q,
            dateFrom: from,
            dateTo: to
          }));
          invalidate();
        }}
      />

      <button
            type="button"
            className="btn-clear"
            disabled={locked}
            onClick={clearFilters}
          >
            Очистить фильтры
          </button>

          <button
            type="button"
            className="btn-primary"
            disabled={locked}
            onClick={search}
          >
            Найти данные RPA
          </button>

          {busy && (
            <>
              <ProgressPanel info={progress}/>

              <button
                type="button"
                className="btn-clear"
                onClick={()=>{log('WARN','RPA','Поиск отменён пользователем');stop();}}
              >
                Отменить поиск
              </button>
            </>
          )}

          {error && (
            <div className="msg msg-error" role="alert">
              {error}
            </div>
          )}

          {result?.sections.map(s=>(
            <div key={s.section} style={{minWidth:0}}>

              <div className="msg msg-success">
                {s.label}: найдено {s.matched},
                проверено {s.scanned}.
              </div>

              {s.matched>s.rows.length && (
                <p>
                  Уточните поиск:
                  слишком много записей.
                </p>
              )}

              {s.rows.length>0 && (
                <div className="rpa-table-wrap">
                  <table className="rpa-table">

                    <thead>
                      <tr>
                        {[
                          'Образец',
                          'Партия',
                          'Дата',
                          ...HEADERS
                        ].map(h=>(
                          <th key={h} style={cellStyle}>
                            {h}
                          </th>
                        ))}
                      </tr>
                    </thead>

                    <tbody>
                      {s.rows.slice(0,100).map((r,i)=>(
                        <tr key={i}>
                          {[
                            r.sample??'Без номера',
                            r.remark||'-',
                            dateLabel(r.date),
                            ...r.values.map(format)
                          ].map((v,j)=>(
                            <td key={j} style={cellStyle}>
                              {v}
                            </td>
                          ))}
                        </tr>
                      ))}
                    </tbody>

                  </table>
                </div>
              )}

              {s.rows.length>100 && (
                <small>
                  Предпросмотр первых 100 записей.
                </small>
              )}

            </div>
          ))}

        </div>
      )}

    </div>
  );
}
