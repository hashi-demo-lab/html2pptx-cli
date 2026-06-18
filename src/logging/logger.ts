import pino, { type Logger } from 'pino';

let rootLogger: Logger | null = null;

export interface LoggerOptions {
  jsonLogs?: boolean;
}

function humanDestination(): pino.DestinationStream {
  return {
    write(chunk: string): void {
      try {
        const rec = JSON.parse(chunk) as {
          level: number;
          msg?: string;
          [key: string]: unknown;
        };
        const stream = rec.level >= 40 ? process.stderr : process.stdout;
        const { level: _level, time: _time, pid: _pid, hostname: _hostname, msg, ...fields } = rec;
        const suffix = Object.keys(fields).length > 0 ? ` ${JSON.stringify(fields)}` : '';
        stream.write(`${msg ?? ''}${suffix}\n`);
      } catch {
        process.stdout.write(chunk);
      }
    },
  };
}

/** Configure process-wide structured logging (call once from CLI entry). */
export function initLogger(options: LoggerOptions = {}): Logger {
  const level = process.env.LOG_LEVEL ?? 'info';
  rootLogger = options.jsonLogs
    ? pino({ level })
    : pino({ level }, humanDestination());
  return rootLogger;
}

/** Root logger; lazily initializes human-readable mode when not configured. */
export function getLogger(): Logger {
  if (!rootLogger) {
    initLogger();
  }
  return rootLogger!;
}
