
import { useEffect, useState } from 'react';

export default function ProgressPanel({info}) {
  const [now, setNow] = useState(Date.now);

  useEffect(() => {
    const id = setInterval(
      () => setNow(Date.now()), 1000
    );
    return () => clearInterval(id);
  }, []);

  const percent = Math.max(
    0, Math.min(100, Math.floor(info?.percent || 0))
  );

  const sec = Math.max(
    0, Math.floor((now - (info?.startedAt || now)) / 1000)
  );

  const time = Math.floor(sec / 60) + ':' +
    String(sec % 60).padStart(2, '0');

  return (
    <section
      role="status"
      aria-live="polite"
      style={{
        border: '1px solid #dce9ef',
        background: '#f8fafc',
        padding: 12,
        borderRadius: 4,
        margin: '8px 0',
        textAlign: 'left'
      }}
    >
      <div style={{
        display: 'flex',
        justifyContent: 'space-between',
        gap: 12,
        alignItems: 'center'
      }}>
        <strong style={{
          fontSize: 14,
          color: '#1e293b'
        }}>
          {info?.phase || 'Подготовка'}
        </strong>

        <strong style={{
          fontSize: 18,
          color: '#28556d',
          flexShrink: 0
        }}>
          {percent}%
        </strong>
      </div>

      <progress
        aria-label="Общий прогресс по этапам"
        max={100}
        value={percent}
        style={{
          width: '100%',
          height: 12,
          accentColor: '#28556d',
          margin: '8px 0'
        }}
      />

      <div style={{
        display: 'flex',
        justifyContent: 'space-between',
        flexWrap: 'wrap',
        gap: 6,
        fontSize: 12,
        color: '#64748b'
      }}>
        <span>
          {info?.total
            ? 'Этап ' + info.step + ' из ' + info.total
            : 'Подготовка'}

          {Number.isFinite(info?.detailPercent)
            ? ' · ' + Math.floor(info.detailPercent) + '% чтения'
            : ''}

          {info?.scanned != null
            ? ' · строк: ' + info.scanned.toLocaleString('ru-RU')
            : ''}
        </span>

        <span>Прошло: {time}</span>
      </div>
    </section>
  );
}
