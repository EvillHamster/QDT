
const enabled = Boolean(import.meta.env?.DEV);

export function log(level, module, message) {
  if (!enabled) return;

  const time = new Date().toLocaleTimeString('ru-RU');

  const method =
    level === 'ERROR' ? 'error' :
    level === 'WARN' ? 'warn' : 'log';

  console[method](
    '[' + time + '] [QDT] [' + level + '] [' +
    module + '] ' + message
  );
}

export function installGlobalDiagnostics() {
  if (!enabled || typeof window === 'undefined') {
    return () => {};
  }

  const onError = e => log(
    'ERROR',
    'SYSTEM',
    'Ошибка JavaScript — строка ' +
    (e.lineno || '?') +
    ', столбец ' + (e.colno || '?')
  );

  const onReject = () => log(
    'ERROR',
    'SYSTEM',
    'Необработанный отказ Promise'
  );

  window.addEventListener('error', onError);

  window.addEventListener(
    'unhandledrejection',
    onReject
  );

  log('INFO', 'SYSTEM', 'Диагностика запущена');

  return () => {
    window.removeEventListener('error', onError);

    window.removeEventListener(
      'unhandledrejection',
      onReject
    );
  };
}

if (enabled && typeof window !== 'undefined') {
  const dispose = installGlobalDiagnostics();
  import.meta.hot?.dispose(dispose);
}
