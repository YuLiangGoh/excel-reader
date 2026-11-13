declare module 'ssf' {
  export function format(fmt: string | number, val: unknown, opts?: unknown): string;
  export function is_date(fmt: string): boolean;
}
