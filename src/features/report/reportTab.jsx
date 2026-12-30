import reportCss from './report.css?inline';

import { createRoot } from 'react-dom/client';
import ReportPreview from './ReportPreview.jsx';

export function closeReportTab(handle) {
  if (!handle) return;

  handle.root.unmount();

  if (!handle.win.closed) {
    handle.win.close();
  }
}

export function openReportTab(old) {
  if (old && !old.win.closed) {
    old.win.focus();
    return old;
  }

  if (old) {
    old.root.unmount();
  }

  const win = window.open(
    'about:blank',
    '_blank'
  );

  if (!win) return null;

  const doc = win.document;

  doc.title = 'QDT — Предпросмотр отчёта';
  doc.documentElement.lang = 'ru';

  const style = doc.createElement('style');

  style.textContent =
    '*{box-sizing:border-box}' +

    'body{' +
      'margin:0;' +
      'padding:24px;' +
      'background:#f8fafc;' +
      'color:#0f172a;' +
      'font-family:Arial,sans-serif;' +
    '}' +

    '.report{' +
      'background:#fff;' +
      'border:1px solid #e2e8f0;' +
      'border-radius:12px;' +
      'padding:20px;' +
      'min-width:0;' +
    '}' +

    '.btn-primary{' +
      'display:block;' +
      'width:100%;' +
      'margin-top:16px;' +
      'border:0;' +
      'border-radius:10px;' +
      'padding:13px;' +
      'background:#2563eb;' +
      'color:#fff;' +
      'font-size:15px;' +
      'font-weight:700;' +
      'cursor:pointer;' +
    '}';

  style.textContent = reportCss;
  doc.head.appendChild(style);

  const el = doc.createElement('main');

  el.className = 'report';

  doc.body.replaceChildren(el);

  const root = createRoot(el);

  root.render(
    <p role="status">
      Формирование отчёта…
    </p>
  );

  return { win, root };
}

export function showReportTab(
  handle,
  data,
  buffer
) {
  if (!handle || handle.win.closed) {
    return false;
  }

  const { win, root } = handle;

  root.render(
    <ReportPreview
      data={data}
      onDownload={() => {
        const url = win.URL.createObjectURL(
          new Blob(
            [buffer],
            {
              type:
                'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
            }
          )
        );

        const a =
          win.document.createElement('a');

        a.href = url;
        a.download = 'QDL.xlsx';

        win.document.body.appendChild(a);

        a.click();
        a.remove();

        win.setTimeout(
          () => win.URL.revokeObjectURL(url),
          1000
        );
      }}
    />
  );

  win.focus();

  return true;
}
