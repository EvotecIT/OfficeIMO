import type { ProjectionColumn } from "./columns.js";

/** Shared numeric report totals. Count follows spreadsheet COUNT and ignores nonnumeric cells. */
export type TotalOperation = "sum" | "count" | "average" | "min" | "max";
const reduced = 2 ** -64, halfUlp = Number.EPSILON / 2;
/** Sums and averages use compensated (Neumaier) summation, so a small value survives between large ones and
 * the result does not collect one rounding error per row. */
export class NumericAggregate {
  count = 0;
  private sum = 0;
  private correction = 0;
  // An average whose running sum leaves the finite range continues at a reduced scale. A sum never does.
  private scale = 1;
  // The sum of absolute values, which limits how much another way of adding them can differ.
  private magnitude = 0;
  private integral = true;
  private min = Infinity;
  private max = -Infinity;
  constructor(readonly operation: TotalOperation | undefined) {}
  accept(value: unknown): void {
    if (!this.operation || typeof value !== "number" || !Number.isFinite(value)) return;
    this.count++;
    if (this.operation === "sum" || this.operation === "average") {
      this.magnitude = Math.min(Number.MAX_VALUE, this.magnitude + Math.abs(value));
      if (this.integral && !Number.isInteger(value)) this.integral = false;
      let next = value * this.scale, total = this.sum + next;
      if (!Number.isFinite(total)) {
        if (this.operation === "sum") throw new RangeError("Numeric total exceeds finite number range.");
        this.scale = reduced; this.sum *= reduced; this.correction *= reduced;
        next = value * reduced; total = this.sum + next;
      }
      this.correction += Math.abs(this.sum) >= Math.abs(next) ? this.sum - total + next : next - total + this.sum;
      this.sum = total;
    } else if (this.operation === "min") this.min = Math.min(this.min, value);
    else if (this.operation === "max") this.max = Math.max(this.max, value);
  }
  value(): number | null {
    if (this.operation === "count") return this.count;
    if (this.operation === "sum" || this.operation === "average" && this.count) {
      const total = this.sum + this.correction;
      if (this.operation === "sum") {
        if (!Number.isFinite(total)) throw new RangeError("Numeric total exceeds finite number range.");
        return total;
      }
      // The correction alone can still carry an unscaled sum over the limit.
      const average = Number.isFinite(total) ? total / this.count / this.scale
        : (this.sum * reduced + this.correction * reduced) / this.count / reduced;
      return Number.isFinite(average) ? average : Math.sign(average) * Number.MAX_VALUE;
    }
    if (!this.count) return null;
    return this.operation === "min" ? this.min : this.max;
  }
  /** Whether another producer's total over the same rows can differ from this one by rounding alone. Counts, minima
   * and maxima are exact, and so are sums of integers within the safe range. Other sums of n doubles, added in any order
   * or by group, are off by at most n - 1 roundings of the summed absolute values; the rest covers operand conversion,
   * averages recombined from group averages and this total. An average of safe integers rounds only in its division and,
   * when the producer combined it from the averages of groups, in putting those groups' sums back together.
   * Near zero a division rounds by up to half of the smallest number; sums need no such allowance, being exact there. */
  matches(total: number, groups = 0, groupSums = 0): boolean {
    const own = this.value();
    if (own === null || own === total) return own === total;
    if (this.operation !== "sum" && this.operation !== "average") return false;
    const exact = this.integral && this.magnitude <= Number.MAX_SAFE_INTEGER, bound = (this.count + 4) * halfUlp * this.magnitude;
    if (this.operation === "sum") return !exact && Math.abs(total - own) <= bound;
    return Math.abs(total - own) <= (exact ? Math.abs(own) * Number.EPSILON + (groups + 2) * halfUlp * groupSums / this.count
      : bound / this.count + 2 * Number.MIN_VALUE);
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
