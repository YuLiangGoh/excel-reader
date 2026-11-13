import { describe, expect, it } from 'vitest';
import { evaluate, FormulaError, FormulaUnsupported, parseFormula, type Scalar } from '../../src/model/formula';

// Grid: A1=10, B1=20, A2="Client", B2=TRUE, C1 = 46328 (2026-11-02), C2 = blank
const cells: Record<string, Scalar> = { '0,0': 10, '0,1': 20, '1,0': 'Client', '1,1': true, '0,2': 46328 };
const ctx = (dr = 0, dc = 0) => ({ get: (r: number, c: number) => cells[`${r},${c}`] ?? null, dr, dc, today: 46340, now: 46340.5 });
const run = (f: string, dr = 0, dc = 0) => evaluate(parseFormula(f), ctx(dr, dc));

describe('formula evaluator', () => {
  it('does arithmetic, precedence, percent and concatenation', () => {
    expect(run('1+2*3^2')).toBe(19);
    expect(run('-(A1+B1)/2')).toBe(-15);
    expect(run('50%*A1')).toBe(5);
    expect(run('A2&"-"&A1')).toBe('Client-10');
    expect(run('A1/0')).toBeInstanceOf(FormulaError);
  });

  it('compares like Excel (case-insensitive text, blanks as 0 or "")', () => {
    expect(run('A2="client"')).toBe(true);
    expect(run('C2=0')).toBe(true);
    expect(run('C2=""')).toBe(true);
    expect(run('A1<>B1')).toBe(true);
    expect(run('"a"<1')).toBe(false); // text sorts after numbers
  });

  it('resolves relative and absolute references from an anchor offset', () => {
    expect(run('A1', 0, 1)).toBe(20); // shifted one column right → B1
    expect(run('$A1', 0, 1)).toBe(10);
    expect(run('A$1', 1, 0)).toBe(10);
    expect(run('A1', 1, 0)).toBe('Client');
  });

  it('supports logic, dates and aggregates', () => {
    expect(run('AND(TODAY()>=C1,TODAY()<C1+30)')).toBe(true);
    expect(run('OR(A1>15,B2)')).toBe(true);
    expect(run('IF(NOT(B2),1,2)')).toBe(2);
    expect(run('WEEKDAY(C1)')).toBe(2); // Monday
    expect(run('WEEKDAY(C1,2)')).toBe(1);
    expect(run('DATE(2026,11,2)=C1')).toBe(true);
    expect(run('YEAR(C1)*100+MONTH(C1)')).toBe(202611);
    expect(run('SUM(A1:B1)+MAX(A1:B1)')).toBe(50);
    expect(run('ISBLANK(C2)')).toBe(true);
    expect(run('SEARCH("ien",A2)')).toBe(3);
    expect(run('MOD(-3,5)')).toBe(2);
  });

  it('rejects what it cannot evaluate', () => {
    expect(() => parseFormula('Sheet2!A1')).toThrow(FormulaUnsupported);
    expect(() => run('VLOOKUP(1,A1:B2,2)')).toThrow(FormulaUnsupported);
  });
});
