/* Simple structured logger wrapper */
const LEVELS = {
  info: 'INFO',
  warn: 'WARN',
  error: 'ERROR',
  debug: 'DEBUG'
};

function log(level, message, meta) {
  const timestamp = new Date().toISOString();
  const payload = {
    level: LEVELS[level] || LEVELS.info,
    timestamp,
    message
  };

  if (meta && Object.keys(meta).length > 0) {
    payload.meta = meta;
  }

  // eslint-disable-next-line no-console
  console.log(JSON.stringify(payload));
}

const logger = {
  info: (message, meta = {}) => log('info', message, meta),
  warn: (message, meta = {}) => log('warn', message, meta),
  error: (message, meta = {}) => log('error', message, meta),
  debug: (message, meta = {}) => log('debug', message, meta)
};

export default logger;

