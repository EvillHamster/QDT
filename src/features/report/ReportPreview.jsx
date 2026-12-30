
export default function ReportPreview({
  data,
  onDownload
}) {
  const { cols, rows, summary } = data;
  const visible = rows.filter(r => r.active);

  return (
    <section className="qdt-report-preview">

      <header className="qdt-report-header">
        <div>
          <div className="qdt-report-brand">
            QDT / Quality Data Test
          </div>

          <h1>Предпросмотр отчёта</h1>
        </div>

        <button
          type="button"
          className="btn-primary"
          onClick={onDownload}
        >
          Скачать QDL.xlsx
        </button>
      </header>

      <dl className="qdt-report-summary">

        {[
          ['Образцов', summary.samples, '#242d34'],
          ['Вылетов образцов', summary.sampleOut, '#b91c1c'],
          ['Вылетов AVE', summary.aveOut, '#b91c1c'],
          ['Пустых ячеек*', summary.empty, '#92400e']
        ].map(([label, n, color]) => (

          <div key={label} className="qdt-report-stat">

            <dt>{label}</dt>

            <dd style={{
              color: n === 0 ? '#242d34' : color
            }}>
              {n}
            </dd>

          </div>

        ))}

      </dl>

      <p className="qdt-report-note">
        * Пустые ячейки образцов в строках с данными
        или лимитами.
        Не каждое испытание обязательно для каждого
        образца.
      </p>

      <div className="qdt-report-scroll">

        <table className="qdt-report-table">

          <thead>
            <tr>
              <th>Показатель</th>
              <th>Tol. −</th>
              <th>Tol. +</th>

              {cols.map(col => (

                <th key={col.c} title={col.name}>

                  {!col.ave && col.name && (
                    <div className="qdt-report-caption">
                      {col.name}
                    </div>
                  )}

                  {col.header}

                </th>

              ))}

            </tr>
          </thead>

          <tbody>

            {visible.map(r => (

              <tr key={r.r}>

                <td>

                  {r.section && (
                    <div className="qdt-report-caption">
                      {r.section}
                    </div>
                  )}

                  {r.label}

                </td>

                <td>{r.lower}</td>
                <td>{r.upper}</td>

                {r.cells.map((cell, i) => {

                  const ave = cols[i].ave;

                  const ok =
                    ave &&
                    cell.numeric &&
                    !cell.out;

                  return (

                    <td
                      key={cols[i].c}
                      style={{

                        fontWeight:
                          cell.out || ok ? 700 : 400,

                        color: cell.out
                          ? '#b91c1c'
                          : ok
                            ? '#008000'
                            : cell.empty
                              ? '#94a3b8'
                              : '#242d34',

                        background: ave && cell.out
                          ? '#ffc7ce'
                          : ok
                            ? '#c6efce'
                            : undefined

                      }}
                    >
                      {cell.label}
                    </td>

                  );

                })}

              </tr>

            ))}

            {!visible.length && (
              <tr>
                <td colSpan={cols.length + 3}>
                  Нет данных для отображения
                </td>
              </tr>
            )}

          </tbody>

        </table>

      </div>

    </section>
  );
}
