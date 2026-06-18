import pino, { type Logger } from 'pino';
import { DeckContractError } from '../validate/deck-contract.js';

let rootLogger: Logger | null = null;

export interface LoggerOptions {
  jsonLogs?: boolean;
}

/** Structured failure taxonomy aligned with OTel error recording conventions. */
export const ERROR_TYPE = {
  BROWSER_TIMEOUT: 'browser.timeout',
  BROWSER_LAUNCH: 'browser.launch',
  BROWSER_CLOSED: 'browser.closed',
  SUBPROCESS_LIBREOFFICE: 'subprocess.libreoffice',
  SUBPROCESS_GHOSTSCRIPT: 'subprocess.ghostscript',
  CONTRACT_DECK: 'contract.deck',
  CONTRACT_ASSET: 'contract.asset',
  CONTRACT_INPUT: 'contract.input',
  DIFF_THRESHOLD: 'diff.threshold',
  DIFF_CAPTURE: 'diff.capture',
  OOXML_SCHEMA: 'ooxml.schema',
  OOXML_STRUCTURE: 'ooxml.structure',
  CONVERSION: 'conversion.internal',
  IO_OUTPUT: 'io.output',
  IO_INPUT: 'io.input',
} as const;

export type ErrorType = (typeof ERROR_TYPE)[keyof typeof ERROR_TYPE];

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

function errorMessage(err: unknown): string {
  return err instanceof Error ? err.message : String(err);
}

function isAssetContractMessage(message: string): boolean {
  return /asset reference|broken asset/i.test(message);
}

/** Classify an error for structured `errorType` log fields and exit-code analytics. */
export function classifyError(err: unknown): ErrorType {
  if (err instanceof DeckContractError) {
    const message = err.message;
    if (/Input HTML not found/i.test(message)) {
      return ERROR_TYPE.CONTRACT_INPUT;
    }
    if (isAssetContractMessage(message)) {
      return ERROR_TYPE.CONTRACT_ASSET;
    }
    return ERROR_TYPE.CONTRACT_DECK;
  }

  const message = errorMessage(err);
  const name = err instanceof Error ? err.name : '';

  if (name === 'TimeoutError' || /timeout.*exceeded/i.test(message)) {
    return ERROR_TYPE.BROWSER_TIMEOUT;
  }

  if (/target (page|context|closed)/i.test(message)) {
    return ERROR_TYPE.BROWSER_CLOSED;
  }

  if (/Ghostscript|\bgs\b/i.test(message) && !/LibreOffice|soffice/i.test(message)) {
    return ERROR_TYPE.SUBPROCESS_GHOSTSCRIPT;
  }

  if (/LibreOffice|soffice/i.test(message)) {
    return ERROR_TYPE.SUBPROCESS_LIBREOFFICE;
  }

  if (/OOXML schema validation/i.test(message)) {
    return ERROR_TYPE.OOXML_SCHEMA;
  }

  if (/output PPTX failed validation|zip integrity|Content_Types|relationship|presentation/i.test(message)) {
    return ERROR_TYPE.OOXML_STRUCTURE;
  }

  if (/Deck contract|no <section class="slide">|slide count mismatch/i.test(message)) {
    if (isAssetContractMessage(message)) {
      return ERROR_TYPE.CONTRACT_ASSET;
    }
    return ERROR_TYPE.CONTRACT_DECK;
  }

  if (/diffPixelRatio|visual diff|pixel ratio|threshold/i.test(message)) {
    return ERROR_TYPE.DIFF_THRESHOLD;
  }

  if (/playwright|chromium|browser|#stage not found|navigation/i.test(message)
    || /Executable doesn't exist|Failed to launch|browserType\.launch/i.test(message)) {
    if (/launch/i.test(message)) {
      return ERROR_TYPE.BROWSER_LAUNCH;
    }
    if (/navigation/i.test(message)) {
      return ERROR_TYPE.BROWSER_TIMEOUT;
    }
    return ERROR_TYPE.BROWSER_LAUNCH;
  }

  if (/not writable|failed to write|ENOENT.*output/i.test(message)) {
    return ERROR_TYPE.IO_OUTPUT;
  }

  if (/not found.*\.html|HTML file not found/i.test(message)) {
    return ERROR_TYPE.IO_INPUT;
  }

  return ERROR_TYPE.CONVERSION;
}

/** Classify PPTX output validation failures from validatePptxOutput messages. */
export function classifyPptxValidationError(message: string): ErrorType {
  if (/OOXML schema validation/i.test(message)) {
    return ERROR_TYPE.OOXML_SCHEMA;
  }
  return ERROR_TYPE.OOXML_STRUCTURE;
}

/** Emit a structured error log line with `errorType`. */
export function logError(
  log: Logger,
  errorType: ErrorType,
  fields: Record<string, unknown>,
  message: string,
): void {
  log.error({ errorType, ...fields }, message);
}
