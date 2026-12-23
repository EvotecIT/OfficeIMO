import type { ProjectionColumn } from "./columns.js";

/** Shared numeric report totals. Count follows spreadsheet COUNT and ignores nonnumeric cells. */
export type TotalOperation = "sum" | "count" | "average" | "min" | "max";
const reduced = 2 ** -64;
/** Sums and averages use compensated (Neumaier) summation, so a small value survives between large ones and
 * the result does not collect one rounding error per row. */
export class NumericAggregate {
  count = 0;
  private sum = 0;
  private correction = 0;
  private magnitude = 0;
  // Values whose absolute sum leaves the finite range continue at a reduced scale.
  private scale = 1;
  private min = Infinity;
  private max = -Infinity;
  constructor(readonly operation: TotalOperation | undefined) {}
  accept(value: unknown): void {
    if (!this.operation || typeof value !== "number" || !Number.isFinite(value)) return;
    this.count++;
    if (this.operation === "sum" || this.operation === "average") {
      if (this.magnitude + Math.abs(value * this.scale) === Infinity) {
        this.scale = reduced; this.sum *= reduced; this.correction *= reduced; this.magnitude *= reduced;
      }
      const next = value * this.scale, sum = this.sum, total = sum + next;
      if (this.operation === "sum" && !Number.isFinite(total / this.scale)) throw new RangeError("Numeric total exceeds finite number range.");
      this.correction += Math.abs(sum) >= Math.abs(next) ? sum - total + next : next - total + sum;
      this.sum = total; this.magnitude += Math.abs(next);
    } else if (this.operation === "min") this.min = Math.min(this.min, value);
    else if (this.operation === "max") this.max = Math.max(this.max, value);
  }
  value(): number | null {
    if (this.operation === "count") return this.count;
    if (this.operation === "sum") return (this.sum + this.correction) / this.scale;
    if (!this.count) return null;
    if (this.operation === "average") {
      const average = (this.sum + this.correction) / this.count / this.scale;
      return Number.isFinite(average) ? average : Math.sign(average) * Number.MAX_VALUE;
    }
    return this.operation === "min" ? this.min : this.max;
  }
  /** Whether another producer's total over the same rows can differ from this one by rounding alone. Counts, minima
   * and maxima are exact. A sum of n doubles, added in any order or by group, is off by at most n - 1 roundings of the
   * summed absolute values; the rest covers operand conversion, averages recombined from group averages and this total. */
  matches(total: number): boolean {
    const own = this.value();
    if (own === null || own === total) return own === total;
    if (this.operation !== "sum" && this.operation !== "average") return false;
    const difference = Math.abs(total * this.scale - own * this.scale), bound = (this.count + 4) * (Number.EPSILON / 2) * this.magnitude;
    return difference <= (this.operation === "average" ? bound / this.count : bound);
  }
}
export function createTotals(columns: readonly ProjectionColumn[], totals: Readonly<Record<string, TotalOperation>> = {}): NumericAggregate[] {
  const keys = columns.map(c => c.key ?? c.header);
  for (const [key, operation] of Object.entries(totals)) {
    if (keys.filter(k => k === key).length !== 1) throw new TypeError("Totals need an unambiguous declared column key: " + key);
    if (!["sum", "count", "average", "min", "max"].includes(operation)) throw new TypeError("Invalid total operation.");
  }
  return keys.map(key => new NumericAggregate(Object.prototype.hasOwnProperty.call(totals, key) ? totals[key] : undefined));
}
