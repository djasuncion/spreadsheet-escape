// HyperFormula rounds the raw binary number, so ROUND(1.005,2) gives 1. Desktop Excel is expected to
// work from 15 significant digits (assumed, not yet confirmed in Excel). This replaces the three rounding functions on the engine side only. It works
// on decimal text and deliberately shares nothing with the rule evaluator.
import { FunctionArgumentType, FunctionPlugin, HyperFormula } from 'hyperformula';

type Mode = 'nearest' | 'up' | 'down';

export function roundDecimal(value: number, places: number, mode: Mode): number {
  const [mantissa = '0', exponent = '0'] = Math.abs(value).toExponential(14).split('e');
  const digits = mantissa.replace('.', '');
  // How many of the leading digits stay.
  const keep = Number(exponent) + 1 + Math.trunc(places);
  if (keep >= digits.length) return Number(`${Math.sign(value) < 0 ? '-' : ''}${mantissa}e${exponent}`);
  const kept = keep > 0 ? BigInt(digits.slice(0, keep)) : 0n;
  const dropped = keep >= 0 ? digits.slice(keep) : `0${digits}`;
  const carry =
    mode === 'up' ? /[1-9]/.test(dropped) : mode === 'nearest' ? (dropped[0] ?? '0') >= '5' : false;
  const result = Number(`${kept + (carry ? 1n : 0n)}e${-Math.trunc(places)}`);
  return value < 0 && result !== 0 ? -result : result;
}

type Run = FunctionPlugin['runFunction'];
type Ast = Parameters<Run>[0];
type State = Parameters<Run>[1];

class ExcelRounding extends FunctionPlugin {
  private apply(name: string, mode: Mode, ast: unknown, state: State) {
    const call = ast as { args: Ast };
    return this.runFunction(call.args, state, this.metadata(name), (value: number, places: number) =>
      roundDecimal(value, places, mode),
    );
  }
  round(ast: unknown, state: State) {
    return this.apply('ROUND', 'nearest', ast, state);
  }
  roundup(ast: unknown, state: State) {
    return this.apply('ROUNDUP', 'up', ast, state);
  }
  rounddown(ast: unknown, state: State) {
    return this.apply('ROUNDDOWN', 'down', ast, state);
  }
}

const parameters = [
  { argumentType: FunctionArgumentType.NUMBER },
  { argumentType: FunctionArgumentType.NUMBER, defaultValue: 0 },
];
ExcelRounding.implementedFunctions = {
  ROUND: { method: 'round', parameters },
  ROUNDUP: { method: 'roundup', parameters },
  ROUNDDOWN: { method: 'rounddown', parameters },
};
const names = { ROUND: 'ROUND', ROUNDUP: 'ROUNDUP', ROUNDDOWN: 'ROUNDDOWN' };

let installed = false;
export function installExcelRounding(): void {
  if (installed) return;
  installed = true;
  for (const name of Object.keys(names)) HyperFormula.unregisterFunction(name);
  HyperFormula.registerFunctionPlugin(ExcelRounding, { enGB: names });
}
