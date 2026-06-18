/** KTD12 exit code contract */
export const EXIT_CODES = {
  SUCCESS: 0,
  CONTRACT: 1,
  BROWSER: 2,
  CONVERSION: 3,
  DIFF: 4,
} as const;

export type ExitCode = (typeof EXIT_CODES)[keyof typeof EXIT_CODES];
