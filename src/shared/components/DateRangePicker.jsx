
import { useState, useEffect } from 'react';

const iso = d => [
  d.getFullYear(),
  String(d.getMonth() + 1).padStart(2, '0'),
  String(d.getDate()).padStart(2, '0')
].join('-');

const first = d =>
  new Date(d.getFullYear(), d.getMonth(), 1);

const monthOf = s => s
  ? new Date(+s.slice(0, 4), +s.slice(5, 7) - 1, 1)
  : first(new Date());

const fmt = s =>
  s ? s.split('-').reverse().join('.') : '';

const control = {
  border: '1px solid #c8d0d5',
  background: '#fff',
  color: '#1e293b',
  borderRadius: 4,
  padding: 10,
  font: 'inherit',
  cursor: 'pointer'
};

const nav = {
  ...control,
  padding: '6px 12px'
};

export default function DateRangePicker({
  from,
  to,
  disabled,
  onChange
}) {
  const [open, setOpen] = useState(false);
  const [month, setMonth] = useState(() => monthOf(from));
  const [anchor, setAnchor] = useState('');
  const [hover, setHover] = useState('');

  useEffect(() => {
    if (!from) {
      setAnchor('');
      setHover('');
    }
  }, [from]);

  const [lo, hi] = (
    anchor && hover
      ? [anchor, hover]
      : [from, to || from]
  ).sort();

  const y = month.getFullYear();
  const m = month.getMonth();

  const offset =
    (new Date(y, m, 1).getDay() + 6) % 7;

  const count =
    new Date(y, m + 1, 0).getDate();

  const today = iso(new Date());

  function pick(day) {
    if (!anchor) {
      setAnchor(day);
      setHover('');
      onChange(day, day);
    } else {
      const pair = [anchor, day].sort();

      onChange(pair[0], pair[1]);

      setAnchor('');
      setHover('');
    }
  }

  function finish() {
    setOpen(false);
    setAnchor('');
    setHover('');
  }

  function clear() {
    onChange('', '');
    setAnchor('');
    setHover('');
    setOpen(false);
  }

  function move(n) {
    setMonth(new Date(y, m + n, 1));
    setHover('');
  }

  return (
    <div>

      <label
        className="field-label"
        htmlFor="rpa-period"
      >
        Период испытаний
      </label>

      <div className="rpa-filter-control">

        <button
          id="rpa-period"
          type="button"
          style={{...control, flex: 1, minWidth: 0, textAlign: 'left', paddingRight: 42, boxSizing: 'border-box'}}
          disabled={disabled}
          aria-expanded={open}
          onClick={() => {
            if (open) {
              finish();
            } else {
              setMonth(monthOf(from));
              setOpen(true);
            }
          }}
        >
          {from
            ? from === to || !to
              ? fmt(from)
              : fmt(from) + ' — ' + fmt(to)
            : 'Выбрать дату или период'
          } ▾
        </button>

        {(from || to) && (
        <button
          type="button"
          className="rpa-filter-reset"
          disabled={disabled}
          title="Очистить период"
          aria-label="Очистить период"
          onClick={clear}
        >
          ×
        </button>
      )}

      </div>

      {open && !disabled && (
        <div style={{
          maxWidth: 350,
          marginTop: 8,
          padding: 12,
          border: '1px solid #c8d0d5',
          borderRadius: 4,
          background: '#fff',
          color: '#1e293b'
        }}>

          <div style={{
            display: 'flex',
            justifyContent: 'space-between',
            alignItems: 'center',
            gap: 5
          }}>

            <button
              type="button"
              style={nav}
              aria-label="Предыдущий месяц"
              onClick={() => move(-1)}
            >
              ‹
            </button>

            <strong style={{
              textTransform: 'capitalize',
              textAlign: 'center'
            }}>
              {month.toLocaleDateString('ru-RU', {
                month: 'long',
                year: 'numeric'
              })}
            </strong>

            <button
              type="button"
              style={nav}
              aria-label="Следующий месяц"
              onClick={() => move(1)}
            >
              ›
            </button>

          </div>

          <div
            style={{
              display: 'grid',
              gridTemplateColumns: 'repeat(7,minmax(0,1fr))',
              gap: 2,
              marginTop: 10,
              textAlign: 'center'
            }}
            onMouseLeave={() => setHover('')}
          >

            {['Пн','Вт','Ср','Чт','Пт','Сб','Вс'].map(d => (
              <span
                key={d}
                style={{
                  fontSize: 12,
                  color: '#64748b',
                  padding: 4
                }}
              >
                {d}
              </span>
            ))}

            {Array.from(
              { length: offset },
              (_, i) => <span key={'empty' + i}/>
            )}

            {Array.from({ length: count }, (_, i) => {
              const day = iso(new Date(y, m, i + 1));

              const endpoint =
                day === lo || day === hi;

              const selected =
                !!lo && day >= lo && day <= hi;

              return (
                <button
                  type="button"
                  key={day}
                  aria-label={fmt(day)}
                  aria-pressed={selected}
                  onMouseEnter={() =>
                    anchor && setHover(day)
                  }
                  onFocus={() =>
                    anchor && setHover(day)
                  }
                  onClick={() => pick(day)}
                  style={{
                    minWidth: 0,
                    height: 36,

                    border: day === today
                      ? '1px solid #28556d'
                      : '1px solid transparent',

                    borderRadius: endpoint ? 8 : 4,
                    padding: 0,
                    font: 'inherit',
                    cursor: 'pointer',

                    background: endpoint
                      ? '#28556d'
                      : selected
                        ? '#dce9ef'
                        : 'transparent',

                    color: endpoint
                      ? '#fff'
                      : selected
                        ? '#244b61'
                        : '#1e293b',

                    fontWeight: endpoint ? 700 : 400
                  }}
                >
                  {i + 1}
                </button>
              );
            })}

          </div>

          <div style={{
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'space-between',
            gap: 8,
            marginTop: 10
          }}>

            <span style={{
              fontSize: 12,
              color: '#64748b'
            }}>
              {anchor
                ? 'Выберите конец периода или нажмите «Готово»'
                : 'Выберите дату или начало периода'
              }
            </span>

            <button
              type="button"
              style={nav}
              onClick={finish}
            >
              Готово
            </button>

          </div>

        </div>
      )}

    </div>
  );
}
