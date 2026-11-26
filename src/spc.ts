"use strict";

// ─── Control Chart: data reading and XmR arithmetic (pure: no DOM, no Power BI host) ────────
// One categorical DataView (capabilities.json):
//   Axis     (Grouping)  one row per point, in time order (a date, week or ordered period)
//   Values   (Measure)   the individual value charted
//   Phase    (Measure)   optional text: the phase each row belongs to. A phase starts wherever the
//                        label changes from the row before (in axis order). Typically
//                        Date[Phase] dragged in as "First", or SELECTEDVALUE(Phases[Phase]).
//   Tooltips (Measure)   extra hover fields
//
// This is an XmR (individuals and moving range) chart and nothing else. For one phase P with
// numeric values x and valid moving ranges MR (README.md "Formulas"):
//   mean    = average of P's numeric values
//   MR(i)   = |x(i) - x(i-1)|, only when row i and row i-1 are BOTH numeric and ADJACENT: a blank,
//             text or non-finite reading is a gap that breaks the range. In Stepped phase bands
//             a phase's first value starts fresh (limits are recomputed there); in the held
//             styles the limits are held, so the range across a phase boundary is drawn and judged
//   MRbar   = average of P's valid moving ranges
//   UCL     = mean + k/3 x 2.66 x MRbar  LCL = mean - k/3 x 2.66 x MRbar  (k = sigma multiplier,
//             default 3; floor option: no lower limit, nothing judged below)
//   MR UCL  = (1 + k/3 x 2.267) x MRbar  (2.66 = 3 / d2 and 3.267 = D4 at k = 3, d2 = 1.128 for n = 2)
//   A baseline or phase with MRbar = 0 (no variation) gets no limits and judges nothing.
//
// Policy 1180.2.4: blank, text, NaN and infinite readings are NEVER coerced to 0.

export const E2 = 2.66;
export const D4 = 3.267;
/** A phase needs at least this many numeric values AND MIN_RANGES valid moving ranges for limits. */
export const MIN_VALUES = 3;
export const MIN_RANGES = 2;

export type ValueState = "ok" | "blank" | "text" | "nonfinite";

export interface Reading { value: number | null; state: ValueState; raw: unknown; }

export interface ColumnIn {
    values: unknown[];
    displayName: string;
    format?: string | null;
    isDate?: boolean;
}

export interface Point {
    /** Original DataView row: selection ids and tooltips use THIS, never the sorted index. */
    row: number;
    axisRaw: unknown;
    t: number | null;
    reading: Reading;
    /** Forward-filled phase label (null when no Phase field is bound). */
    phase: string | null;
    /** True when this row's own phase reading was blank and the label was carried forward. */
    phaseFilled: boolean;
}

export interface ParseOut {
    points: Point[];
    dateAxis: boolean;
    blankAxisRows: number;
    textValues: number;
    nonFiniteValues: number;
    blankValues: number;
    numericCount: number;
    /** Rows whose phase reading was blank (the label before them was carried forward). */
    blankPhaseRows: number;
    /** Of blankPhaseRows, those BEFORE the first named phase: they join the first phase, not one before them. */
    blankPhaseLeading: number;
    /** A Phase field is bound AND carries at least one label. */
    hasPhase: boolean;
}

/** 1180.2.4: classify a measure reading without ever producing 0 for blank or text. */
export function readNumber(raw: unknown): Reading {
    if (raw === null || raw === undefined) return { value: null, state: "blank", raw };
    if (typeof raw === "string") {
        if (raw.trim() === "") return { value: null, state: "blank", raw };
        // A numeric-looking string from a text measure is still text: the model said it is text.
        return { value: null, state: "text", raw };
    }
    if (typeof raw === "number") {
        if (!Number.isFinite(raw)) return { value: null, state: "nonfinite", raw };
        return { value: raw, state: "ok", raw };
    }
    return { value: null, state: "text", raw };
}

/** A phase label: blank / whitespace is "no label"; numbers become their string. */
export function readLabel(raw: unknown): string | null {
    if (raw === null || raw === undefined) return null;
    if (typeof raw === "number") return Number.isFinite(raw) ? String(raw) : null;
    if (raw instanceof Date) return isNaN(raw.getTime()) ? null : raw.toISOString().slice(0, 10);
    const s = String(raw).trim();
    return s === "" ? null : s;
}

function asTime(raw: unknown): number | null {
    if (raw instanceof Date) { const t = raw.getTime(); return isNaN(t) ? null : t; }
    if (typeof raw === "string" && /^\d{4}-\d{2}-\d{2}/.test(raw)) {
        const t = new Date(raw.length === 10 ? raw + "T00:00:00" : raw).getTime();
        return isNaN(t) ? null : t;
    }
    return null;
}

export function parsePoints(axis: ColumnIn | undefined, value: ColumnIn | undefined, phase?: ColumnIn): ParseOut {
    const out: ParseOut = { points: [], dateAxis: false, blankAxisRows: 0, textValues: 0, nonFiniteValues: 0, blankValues: 0, numericCount: 0, blankPhaseRows: 0, blankPhaseLeading: 0, hasPhase: false };
    if (!axis || !value) return out;
    const dateAxis = !!axis.isDate;
    out.dateAxis = dateAxis;
    const raw: { row: number; axisRaw: unknown; t: number | null; reading: Reading; label: string | null }[] = [];
    for (let i = 0; i < axis.values.length; i++) {
        const axisRaw = axis.values[i];
        let t: number | null = null;
        if (dateAxis) {
            t = asTime(axisRaw);
            if (t === null) { out.blankAxisRows++; continue; }
        }
        raw.push({ row: i, axisRaw, t, reading: readNumber(value.values[i]), label: phase ? readLabel(phase.values[i]) : null });
    }
    // Power BI usually sends a date axis sorted, but an author can sort the visual by Values.
    // Chart in time order; `row` keeps the DataView index for identities (sort-desync rule).
    if (dateAxis) raw.sort((a, b) => (a.t as number) - (b.t as number) || a.row - b.row);
    const firstLabel = phase ? (raw.find(r => r.label !== null)?.label ?? null) : null;
    out.hasPhase = firstLabel !== null;
    let carry = firstLabel;
    let seenLabel = false;
    for (const r of raw) {
        const st = r.reading.state;
        if (st === "text") out.textValues++;
        else if (st === "nonfinite") out.nonFiniteValues++;
        else if (st === "blank") out.blankValues++;
        else out.numericCount++;
        let filled = false;
        if (out.hasPhase) {
            if (r.label === null) { filled = true; out.blankPhaseRows++; if (!seenLabel) out.blankPhaseLeading++; } else { carry = r.label; seenLabel = true; }
        }
        out.points.push({ row: r.row, axisRaw: r.axisRaw, t: r.t, reading: r.reading, phase: out.hasPhase ? carry : null, phaseFilled: filled });
    }
    return out;
}

// ─── Phases ─────────────────────────────────────────────────────────────────────────────────

export interface Segment {
    /** 0-based phase number in axis order. */
    index: number;
    label: string | null;
    /** Point indices [start, end). */
    start: number;
    end: number;
}

/** Maximal runs of consecutive points sharing a phase label. A label that recurs later after a
 *  different one starts a NEW phase (A, B, A is three phases). No Phase field: one segment. */
export function segmentsOf(points: Point[]): Segment[] {
    const out: Segment[] = [];
    for (let i = 0; i < points.length; i++) {
        const label = points[i].phase;
        const last = out[out.length - 1];
        if (last && last.label === label) last.end = i + 1;
        else out.push({ index: out.length, label, start: i, end: i + 1 });
    }
    return out;
}

/** segmentOf[i] = the index of the segment holding point i. */
export function segmentIndex(points: Point[], segs: Segment[]): number[] {
    const out = new Array<number>(points.length);
    for (const s of segs) for (let i = s.start; i < s.end; i++) out[i] = s.index;
    return out;
}

/** MR(i) per point: null next to a gap or when this value is not numeric; also null at a phase
 *  start when `breakAtPhase` (Stepped phase bands only: there each phase has its own limits). */
export function movingRanges(points: Point[], segs: Segment[], breakAtPhase = true): (number | null)[] {
    const seg = segmentIndex(points, segs);
    return points.map((p, i) => {
        if (i === 0) return null;
        const a = points[i - 1].reading, b = p.reading;
        if (a.state !== "ok" || b.state !== "ok" || (breakAtPhase && seg[i] !== seg[i - 1])) return null;
        return Math.abs((b.value as number) - (a.value as number));
    });
}

// ─── Limits ─────────────────────────────────────────────────────────────────────────────────

export type LimitStatus = "none" | "provisional" | "firm";

export interface Limits {
    /** Numeric values and valid moving ranges the limits were computed from. */
    n: number;
    nRanges: number;
    status: LimitStatus;
    mean: number;
    mrBar: number;
    ucl: number;
    /** mean - 2.66 MRbar before any floor. */
    lclRaw: number;
    /** The lower limit used to judge points: lclRaw, or 0 when floored. */
    lcl: number;
    /** The floor was applied (lclRaw < 0 and the floor is on): there is no lower limit, no LCL
     *  line, and nothing is judged below. */
    floored: boolean;
    /** Enough values and ranges, but every moving range is 0: no limits (status "none"). */
    flat: boolean;
    /** A derived limit (mean, MR-bar, UCL, LCL, MR UCL) is beyond Number's range: status "none",
     *  disclosed as "cannot be computed", nothing judged (fix round 4, item 1). */
    unrepresentable: boolean;
    /** Sigma multiplier the limits were drawn at (3 = the conventional 2.66 / 3.267). */
    k: number;
    mrUcl: number;
    /** One third of the limit distance (= 2.66 MRbar / 3 = MRbar / 1.128): the zone width. */
    sigma: number;
    /** Points [start, end) the limits were computed FROM. */
    start: number;
    end: number;
}

/** Sigma multiplier bounds (Control chart card); 3 is the convention. */
export const SIGMA_DEFAULT = 3;

/** Exact running sum of doubles (Shewchuk's partials, as Python's math.fsum): no residual is lost
 *  to cancellation (1e16 + 1 - 1e16 = 1). Inputs are pre-scaled by a power of two so no partial
 *  can overflow (fix round 4, item 1). */
export class ExactSum {
    private p: number[] = [];
    add(v: number): void {
        let x = v, i = 0;
        for (let j = 0; j < this.p.length; j++) {
            let y = this.p[j];
            if (Math.abs(x) < Math.abs(y)) { const t = x; x = y; y = t; }
            const hi = x + y;
            const lo = y - (hi - x);
            if (lo !== 0) this.p[i++] = lo;
            x = hi;
        }
        this.p.length = i;
        this.p.push(x);
    }
    value(): number {
        const p = this.p;
        let n = p.length;
        if (!n) return 0;
        let hi = p[--n], lo = 0;
        while (n > 0) {
            const x = hi, y = p[--n];
            hi = x + y;
            lo = y - (hi - x);
            if (lo !== 0) break;
        }
        // Round half to even across the remaining partials (CPython fsum).
        if (n > 0 && ((lo < 0 && p[n - 1] < 0) || (lo > 0 && p[n - 1] > 0))) {
            const y = lo * 2, x = hi + y;
            if (y === x - hi) hi = x;
        }
        return hi;
    }
}

/** A power of two that keeps |max| x scale far from overflow (and lifts a subnormal set into the
 *  normal range). Exact ONLY for inputs that stay representable after scaling: scaling down by
 *  2^-128 rounds away the low bits of a reading below about 2^-946 (1e-300 x 2^-128 is 0), so
 *  limitsFrom checks every reading and takes the exact path when one would lose bits (round 7). */
export function scaleFor(maxAbs: number): number {
    if (maxAbs >= Math.pow(2, 960)) return Math.pow(2, -128);
    if (maxAbs > 0 && maxAbs < Math.pow(2, -960)) return Math.pow(2, 128);
    return 1;
}

// ─── Exact path for mixed magnitudes (fix round 7, item 2) ─────────────────────────────────
// Every finite double is an integer multiple of 2^-1074. When one power-of-two scale cannot hold a
// set exactly (1e308 beside 1e-300), sums and moving ranges are taken as exact integers in units of
// 2^-1074 (BigInt), and the mean and MR-bar are the correctly rounded quotients: no reading and no
// residual is discarded. Only such sets take this path; every other set keeps the scaled sum.
const f64 = new DataView(new ArrayBuffer(8));
/** v (finite) as the exact integer v x 2^1074. */
export function toUnits(v: number): bigint {
    f64.setFloat64(0, v);
    const hi = f64.getUint32(0), lo = f64.getUint32(4);
    const exp = (hi >>> 20) & 0x7ff;
    let mant = (BigInt(hi & 0xfffff) << BigInt(32)) | BigInt(lo);
    let shift = 0;
    if (exp !== 0) { mant |= BigInt(1) << BigInt(52); shift = exp - 1; }
    const r = mant << BigInt(shift);
    return v < 0 ? -r : r;
}
const bitLength = (x: bigint): number => x === BigInt(0) ? 0 : x.toString(2).length;
/** num / den x 2^-1074, correctly rounded (half to even) to a double; den > 0. Beyond Number's
 *  range: +-Infinity. */
export function unitsRatio(num: bigint, den: bigint): number {
    const zero = BigInt(0), one = BigInt(1);
    if (num === zero) return 0;
    const neg = num < zero;
    const a = neg ? -num : num;
    const sh = Math.max(0, 66 - (bitLength(a) - bitLength(den)));
    const scaled = a << BigInt(sh);
    let q = scaled / den;
    const sticky = scaled - q * den !== zero;
    let e = -1074 - sh;                       // value = (q + fraction) x 2^e
    // Keep at most 53 significant bits and no bit below 2^-1074 (subnormal results round once).
    const drop = Math.max(bitLength(q) - 53, -1074 - e);
    if (drop > 0) {
        const d = BigInt(drop);
        const kept = q >> d, rest = q - (kept << d), half = one << (d - one);
        q = kept + (rest > half || (rest === half && (sticky || (kept & one) === one)) ? one : zero);
        e += drop;
    }
    // q x 2^e is now exactly representable (or overflows): power-of-two steps are exact.
    let x = Number(q);
    while (e > 0 && Number.isFinite(x)) { const st = Math.min(e, 1000); x *= Math.pow(2, st); e -= st; }
    while (e < 0) { const st = Math.min(-e, 1000); x /= Math.pow(2, st); e += st; }
    return neg ? -x : x;
}
/** m + c x r without an intermediate overflow, scaled by a power of two chosen from the LARGER of
 *  |m| and |r|: the smaller operand's lost low bits (below 2^-946) are far below the result's ulp. */
function combine(m: number, c: number, r: number): number {
    const s = scaleFor(Math.max(Math.abs(m), Math.abs(r)));
    return (m * s + c * (r * s)) / s;
}

export function limitsFrom(points: Point[], mr: (number | null)[], start: number, end: number, floor: boolean, firm: number, k: number = SIGMA_DEFAULT): Limits {
    let n = 0, nr = 0, maxAbs = 0;
    for (let i = start; i < end; i++) {
        const r = points[i].reading;
        if (r.state === "ok") { n++; maxAbs = Math.max(maxAbs, Math.abs(r.value as number)); }
        // The range ending at `start` belongs to the previous phase (movingRanges breaks it already),
        // but a held baseline cut by point count must not borrow a range from before `start`.
        if (i > start && mr[i] !== null) nr++;
    }
    // Fix round 4, item 1: means and moving ranges accumulate in a power-of-two-scaled domain with
    // an exact sum, so finite readings never give an infinite mean or MR-bar. Each range is the EXACT
    // difference (two-sum: rounded part + error term), not |b - a| rounded. That holds only while the
    // scale is exact for every reading: fix round 7, item 2 detects a reading the scale would round
    // (1e-300 beside 1e308) and takes the exact BigInt path below instead.
    const sc = scaleFor(maxAbs);
    const sum = new ExactSum(), rsum = new ExactSum();
    let lossy = false;
    for (let i = start; i < end; i++) {
        const r = points[i].reading;
        if (r.state === "ok") {
            const scaled = (r.value as number) * sc;
            if (scaled / sc !== r.value) lossy = true;
            sum.add(scaled);
        }
        if (i > start && mr[i] !== null) {
            const b = (points[i].reading.value as number) * sc, a = -(points[i - 1].reading.value as number) * sc;
            const hi = b + a, bb = hi - a, lo = (b - bb) + (a - (hi - bb));
            const neg = hi < 0 || (hi === 0 && lo < 0);
            rsum.add(neg ? -hi : hi);
            rsum.add(neg ? -lo : lo);
        }
    }
    const halfK = k === SIGMA_DEFAULT ? E2 : E2 * k / 3;
    const mrK = k === SIGMA_DEFAULT ? D4 : 1 + (D4 - 1) * k / 3;
    let mean: number, mrBar: number, ucl: number, lclRaw: number, mrUcl: number, sigma: number;
    if (!lossy) {
        const meanS = n ? sum.value() / n : NaN;
        const rbarS = nr ? rsum.value() / nr : NaN;
        const halfS = halfK * rbarS;
        const mrUclS = mrK * rbarS;
        // Back to the data's scale (a power of two: exact unless the result is beyond Number's range).
        const un = (v: number) => v / sc;
        mean = un(meanS); mrBar = un(rbarS); ucl = un(meanS + halfS); lclRaw = un(meanS - halfS);
        mrUcl = un(mrUclS); sigma = un((E2 * rbarS) / 3);
    } else {
        // Exact integers in units of 2^-1074: the mean and MR-bar are correctly rounded quotients.
        let total = BigInt(0), ranges = BigInt(0);
        for (let i = start; i < end; i++) {
            const r = points[i].reading;
            if (r.state === "ok") total += toUnits(r.value as number);
            if (i > start && mr[i] !== null) {
                const d = toUnits(points[i].reading.value as number) - toUnits(points[i - 1].reading.value as number);
                ranges += d < BigInt(0) ? -d : d;
            }
        }
        mean = n ? unitsRatio(total, BigInt(n)) : NaN;
        mrBar = nr ? unitsRatio(ranges, BigInt(nr)) : NaN;
        ucl = combine(mean, halfK, mrBar); lclRaw = combine(mean, -halfK, mrBar);
        mrUcl = combine(0, mrK, mrBar);
        const s = scaleFor(Math.abs(mrBar));
        sigma = ((E2 * (mrBar * s)) / 3) / s;
    }
    const short = n < MIN_VALUES || nr < MIN_RANGES;
    const flat = !short && mrBar === 0;
    const floored = floor && lclRaw < 0;
    // A derived limit beyond Number's range is DISCLOSED, never drawn or judged against.
    const unrepresentable = !short && !flat && ![mean, mrBar, ucl, mrUcl, sigma].concat(floored ? [] : [lclRaw]).every(Number.isFinite);
    const status: LimitStatus = (short || flat || unrepresentable) ? "none" : n < firm ? "provisional" : "firm";
    return {
        n, nRanges: nr, status, mean, mrBar, ucl, lclRaw, lcl: floored ? 0 : lclRaw, floored, flat, unrepresentable, k,
        mrUcl, sigma, start, end,
    };
}

/** Auto floor: only when no plotted value is negative (counts, durations, amounts). */
export function floorFor(mode: "auto" | "on" | "off", points: Point[]): boolean {
    if (mode === "on") return true;
    if (mode === "off") return false;
    return !points.some(p => p.reading.state === "ok" && (p.reading.value as number) < 0);
}

// ─── Baseline (held mode) ───────────────────────────────────────────────────────────────────

export interface Baseline {
    start: number;
    end: number;
    /** Phase label of the baseline when a Phase field drives it. */
    label: string | null;
    /** The named baseline phase was not found; the first phase was used instead. */
    nameMissing: boolean;
}

/** With phases: the first phase whose label equals `name` (case-insensitive, trimmed), else the
 *  first phase. Without: the first `count` points (clamped to the data). */
export function baselineOf(points: Point[], segs: Segment[], hasPhase: boolean, name: string, count: number): Baseline {
    if (hasPhase && segs.length) {
        const want = (name || "").trim().toLowerCase();
        if (want) {
            const hit = segs.find(s => (s.label || "").toLowerCase() === want);
            if (hit) return { start: hit.start, end: hit.end, label: hit.label, nameMissing: false };
            return { start: segs[0].start, end: segs[0].end, label: segs[0].label, nameMissing: true };
        }
        return { start: segs[0].start, end: segs[0].end, label: segs[0].label, nameMissing: false };
    }
    const c = Math.max(0, Math.min(points.length, Math.floor(count)));
    return { start: 0, end: c, label: null, nameMissing: false };
}

// ─── Signals ────────────────────────────────────────────────────────────────────────────────

export interface Rules { run: boolean; runLength: number; twoOfThree: boolean; fourOfFive: boolean; }

export interface Flags {
    /** Rule 1: beyond a limit. */
    beyond: "above" | "below" | null;
    /** Rule 2: completes a run of `runLength` or more on one side of the mean. */
    run: boolean;
    /** Rule 3: 2 of 3 successive values beyond mean +/- 2 sigma on the same side; this value is one. */
    twoOfThree: boolean;
    /** Rule 4: 4 of 5 successive values beyond mean +/- 1 sigma on the same side; this value is one. */
    fourOfFive: boolean;
    /** Rule 1 on the moving-range chart: MR(i) above MR UCL. */
    mrBeyond: boolean;
}

export interface Judged {
    flags: Flags[];
    /** Maximal runs (point indices, inclusive) that reached the run length: for C's run marker.
     *  `len` counts the PLOTTED values in it (a blank inside a run is skipped, not counted). */
    runs: { start: number; end: number; side: 1 | -1; len: number }[];
}

const NO_FLAGS = (): Flags => ({ beyond: null, run: false, twoOfThree: false, fourOfFive: false, mrBeyond: false });

/** `lim[i]` = the limits point i is judged against (null = not judged). Rules 2-4 look only at
 *  successive PLOTTED values in one "stretch": numeric points judged against the SAME limits
 *  object. A blank, text or non-finite reading in between is skipped (it is not a value; it still
 *  breaks the moving range and the drawn line); a change of limits (a new phase in B) or an
 *  unjudged numeric point ends the stretch. A floored lower limit judges nothing below. */
export function judge(points: Point[], mr: (number | null)[], lim: (Limits | null)[], rules: Rules): Judged {
    const flags = points.map(NO_FLAGS);
    const runs: Judged["runs"] = [];
    const v = (i: number) => points[i].reading.value as number;
    const judged = (i: number) => points[i].reading.state === "ok" && !!lim[i] && lim[i].status !== "none";
    // Rule 1, individuals and moving range.
    for (let i = 0; i < points.length; i++) {
        if (!judged(i)) continue;
        const L = lim[i];
        if (v(i) > L.ucl) flags[i].beyond = "above";
        else if (!L.floored && v(i) < L.lcl) flags[i].beyond = "below";   // floored: no lower limit
        if (mr[i] !== null && mr[i] > L.mrUcl) flags[i].mrBeyond = true;
    }
    // Stretches.
    let s = 0;
    while (s < points.length) {
        if (!judged(s)) { s++; continue; }
        const L = lim[s];
        // The stretch: plotted values judged against L, skipping non-numeric readings in between.
        const at: number[] = [s];
        let j = s + 1;
        for (; j < points.length; j++) {
            if (points[j].reading.state !== "ok") { if (lim[j] === L) continue; break; }
            if (!judged(j) || lim[j] !== L) break;
            at.push(j);
        }
        const side = (i: number) => v(i) > L.mean ? 1 : v(i) < L.mean ? -1 : 0;
        if (rules.run) {
            const need = Math.max(2, Math.floor(rules.runLength));
            let rs = 0, len = 0, sd = 0;
            const close = (endPos: number) => { if (len >= need) runs.push({ start: at[rs], end: at[endPos], side: sd as 1 | -1, len }); };
            for (let q = 0; q < at.length; q++) {
                const k = side(at[q]);
                if (k !== 0 && k === sd) len++;
                else { close(q - 1); sd = k; len = k === 0 ? 0 : 1; rs = q; }
                if (len >= need) flags[at[q]].run = true;
            }
            close(at.length - 1);
        }
        const zone = (i: number, k: number, d: number) => k > 0 ? v(i) > L.mean + d * L.sigma : v(i) < L.mean - d * L.sigma;
        const window = (size: number, need: number, d: number, key: "twoOfThree" | "fourOfFive") => {
            // The last `size` plotted values, or fewer at the stretch start (F5: the second point
            // of a stretch can already complete 2 of 3).
            for (let q = need - 1; q < at.length; q++) {
                for (const k of [1, -1]) {
                    if (!zone(at[q], k, d)) continue;
                    let c = 0;
                    for (let r = Math.max(0, q - size + 1); r <= q; r++) if (zone(at[r], k, d)) c++;
                    if (c >= need) flags[at[q]][key] = true;
                }
            }
        };
        if (rules.twoOfThree) window(3, 2, 2, "twoOfThree");
        if (rules.fourOfFive) window(5, 4, 1, "fourOfFive");
        s = j;
    }
    return { flags, runs };
}

export function isSignal(f: Flags): boolean {
    return !!f.beyond || f.run || f.twoOfThree || f.fourOfFive;
}

// ─── Model: everything the renderer needs ───────────────────────────────────────────────────

export interface ModelIn {
    mode: "held" | "phases";
    hasPhase: boolean;
    baselineName: string;
    baselineCount: number;
    floor: "auto" | "on" | "off";
    firm: number;
    rules: Rules;
    /** Sigma multiplier (default 3). */
    sigma?: number;
}

export interface PhaseOut { seg: Segment; limits: Limits; signals: number; }

export interface Model {
    segs: Segment[];
    mr: (number | null)[];
    /** Held mode: the baseline and its limits (applied to every point). */
    baseline: Baseline | null;
    held: Limits | null;
    /** Phases mode: one entry per segment. */
    phases: PhaseOut[];
    lim: (Limits | null)[];
    judged: Judged;
    floor: boolean;
    /** Points beyond a limit (rule 1, individuals). */
    beyondCount: number;
    /** Points flagged by any rule. */
    signalCount: number;
    mrBeyondCount: number;
}

export function buildModel(points: Point[], m: ModelIn): Model {
    const segs = segmentsOf(points);
    // M4: only Stepped phase bands recompute limits per phase, so only there does a phase's first
    // value start a fresh moving range. Held limits span the boundary: its range is drawn and judged.
    const mr = movingRanges(points, segs, m.mode === "phases");
    const k = typeof m.sigma === "number" && Number.isFinite(m.sigma) && m.sigma > 0 ? m.sigma : SIGMA_DEFAULT;
    const floor = floorFor(m.floor, points);
    let baseline: Baseline | null = null, held: Limits | null = null;
    const phases: PhaseOut[] = [];
    const lim: (Limits | null)[] = new Array(points.length).fill(null);
    if (m.mode === "held") {
        baseline = baselineOf(points, segs, m.hasPhase, m.baselineName, m.baselineCount);
        held = limitsFrom(points, mr, baseline.start, baseline.end, floor, m.firm, k);
        if (held.status !== "none") lim.fill(held);
    } else {
        for (const sg of segs) {
            const L = limitsFrom(points, mr, sg.start, sg.end, floor, m.firm, k);
            phases.push({ seg: sg, limits: L, signals: 0 });
            if (L.status !== "none") for (let i = sg.start; i < sg.end; i++) lim[i] = L;
        }
    }
    const judged = judge(points, mr, lim, m.rules);
    let beyondCount = 0, signalCount = 0, mrBeyondCount = 0;
    judged.flags.forEach(f => { if (f.beyond) beyondCount++; if (isSignal(f)) signalCount++; if (f.mrBeyond) mrBeyondCount++; });
    for (const ph of phases) for (let i = ph.seg.start; i < ph.seg.end; i++) if (judged.flags[i].beyond) ph.signals++;
    return { segs, mr, baseline, held, phases, lim, judged, floor, beyondCount, signalCount, mrBeyondCount };
}

// ─── Scales and text fitting ────────────────────────────────────────────────────────────────

export type Measure = (text: string) => number;
export interface NiceScale { lo: number; hi: number; step: number; ticks: number[]; }

/** A domain rounded out to a 1 / 2 / 2.5 / 5 x 10^k step. Zero is included only when every value
 *  is on one side of it and zero is near (min <= half of max): a count chart reads against zero, a
 *  process at 50 +/- 3 does not get squashed against an axis it never visits. */
export function niceDomain(min: number, max: number, targetTicks = 4): NiceScale {
    // Fix round 4, item 1: a non-finite bound is a caller defect, not a cue to draw 0..1; the
    // caller only passes finite values. Beyond 1e290 (or below 1e-290) the arithmetic runs in units
    // of 10^e so neither the span nor the step overflows or loses itself in subnormals.
    let lo = min, hi = max;
    if (!Number.isFinite(lo) || !Number.isFinite(hi)) throw new RangeError("niceDomain: non-finite bound");
    const big = Math.max(Math.abs(lo), Math.abs(hi));
    const e = big > 1e290 || (big > 0 && big < 1e-290) ? Math.floor(Math.log10(big)) : 0;
    if (e !== 0) {
        const d = niceDomain(pow10mul(lo, -e), pow10mul(hi, -e), targetTicks);
        const back = (v: number) => clampFinite(pow10mul(v, e));
        const ticks = d.ticks.map(back).filter(Number.isFinite);
        return { lo: back(d.lo), hi: back(d.hi), step: pow10mul(d.step, e), ticks };
    }
    if (lo >= 0 && lo <= hi / 2) lo = 0;
    if (hi <= 0 && hi >= lo / 2) hi = 0;
    if (lo === hi) { const d = Math.abs(lo) * 0.1 || 1; lo -= d; hi += d; }
    const raw = (hi - lo) / Math.max(1, targetTicks - 1);
    const mag = Math.pow(10, Math.floor(Math.log10(raw)));
    const norm = raw / mag;
    const unit = norm <= 1 ? 1 : norm <= 2 ? 2 : norm <= 2.5 ? 2.5 : norm <= 5 ? 5 : 10;
    const step = unit * mag;
    const nlo = Math.floor(lo / step + 1e-9) * step;
    const nhi = Math.ceil(hi / step - 1e-9) * step;
    const ticks: number[] = [];
    for (let v = nlo, k = 0; v <= nhi + step * 1e-6 && k < 60; v = nlo + (++k) * step) ticks.push(Math.abs(v) < step * 1e-9 ? 0 : v);
    return { lo: nlo, hi: nhi, step, ticks };
}

/** v x 10^k in two halves, so 10^k itself never overflows or underflows (|k| up to ~640). */
export function pow10mul(v: number, k: number): number {
    const a = Math.trunc(k / 2);
    return v * Math.pow(10, a) * Math.pow(10, k - a);
}

/** A bound rounded out past Number's range is held at the largest finite magnitude. */
export function clampFinite(v: number): number {
    return v > Number.MAX_VALUE ? Number.MAX_VALUE : v < -Number.MAX_VALUE ? -Number.MAX_VALUE : v;
}

/** Decimals a tick set needs: the smallest d (0..10) at which every tick, times `scale` (100 for
 *  a percent format, 1e-6 for millions), is exact to within a millionth of a step. */
export function stepDecimals(ticks: number[], step: number, scale = 1): number {
    const unit = Math.abs(step * scale);
    for (let d = 0; d <= 10; d++) {
        const q = Math.pow(10, d);
        if (ticks.every(v => Math.abs(Math.round(v * scale * q) - v * scale * q) <= unit * q * 1e-6)) return d;
    }
    return 10;
}

/** The model format string with every numeric section's fraction set to exactly `d` required
 *  digits ("#,0.00" at d 1 -> "#,0.0"; "0%" at d 2 -> "0.00%"; no format -> "#,0" + d digits).
 *  Axis ticks use it at the tick step's precision (1180.2.4: two ticks never read the same). */
export function withDecimals(format: string | null | undefined, d: number): string {
    const frac = d > 0 ? "." + "0".repeat(d) : "";
    const one = (sec: string): string => {
        if (/\.[0#]+/.test(sec)) return sec.replace(/\.[0#]+/, frac);
        const m = /[#0][#,0]*/.exec(sec);
        return m ? sec.slice(0, m.index + m[0].length) + frac + sec.slice(m.index + m[0].length) : sec;
    };
    const f = (format || "").trim() ? String(format) : "#,0";
    // Sections split on unquoted, unescaped ';' (the shared numericSections rule, simplified:
    // a literal ';' in a model format string is vanishingly rare).
    return f.split(";").map(one).join(";");
}

export function linear(d0: number, d1: number, r0: number, r1: number): (v: number) => number {
    // Fix round 4, item 1: a domain near Number's range (d1 - d0 overflows) maps in halves.
    if (Math.max(Math.abs(d0), Math.abs(d1)) > 1e300) {
        const h0 = d0 / 2, span = d1 / 2 - h0;
        return v => r0 + (span === 0 ? 0 : (v / 2 - h0) / span) * (r1 - r0);
    }
    // Fix round 4, item 3: normalise to the domain first, then multiply by the pixel span. The
    // old slope (r1 - r0) / (d1 - d0) is Infinity for a subnormal span (1e-321) and every
    // coordinate became NaN; (v - d0) / (d1 - d0) is a ratio of exact subnormal differences.
    const span = d1 - d0, out = r1 - r0;
    return v => r0 + (span === 0 ? 0 : (v - d0) / span) * out;
}

export function nearestIndex(xs: number[], x: number): number {
    if (xs.length === 0) return -1;
    let lo = 0, hi = xs.length - 1;
    while (hi - lo > 1) { const mid = (lo + hi) >> 1; if (xs[mid] <= x) lo = mid; else hi = mid; }
    return Math.abs(xs[lo] - x) <= Math.abs(xs[hi] - x) ? lo : hi;
}

/** User-perceived characters, so an ellipsis never splits an emoji, a flag or a combining mark. */
export function graphemes(s: string): string[] {
    const Seg = (Intl as unknown as { Segmenter?: new (l?: string, o?: { granularity: string }) => { segment(s: string): Iterable<{ segment: string }> } }).Segmenter;
    if (Seg) return Array.from(new Seg(undefined, { granularity: "grapheme" }).segment(s), x => x.segment);
    return Array.from(s);
}

export const ELLIPSIS = "…";

export function truncateToWidth(s: string, maxW: number, measure: Measure): { text: string; truncated: boolean } {
    if (measure(s) <= maxW) return { text: s, truncated: false };
    const g = graphemes(s);
    let lo = 0, hi = g.length;
    while (lo < hi) {
        const mid = (lo + hi + 1) >> 1;
        if (measure(g.slice(0, mid).join("").trimEnd() + ELLIPSIS) <= maxW) lo = mid; else hi = mid - 1;
    }
    if (lo === 0) return { text: measure(ELLIPSIS) <= maxW ? ELLIPSIS : "", truncated: true };
    return { text: g.slice(0, lo).join("").trimEnd() + ELLIPSIS, truncated: true };
}

/** Vertical label stacking: keep labels (sorted by wanted y) at least `gap` apart inside [lo, hi].
 *  Returns the placed y for each input, in input order. */
export function stackLabels(wanted: number[], gap: number, lo: number, hi: number): number[] {
    const order = wanted.map((y, i) => ({ y, i })).sort((a, b) => a.y - b.y || a.i - b.i);
    const ys = order.map(o => Math.max(lo, Math.min(hi, o.y)));
    for (let k = 1; k < ys.length; k++) if (ys[k] < ys[k - 1] + gap) ys[k] = ys[k - 1] + gap;
    if (ys.length && ys[ys.length - 1] > hi) {
        ys[ys.length - 1] = hi;
        for (let k = ys.length - 2; k >= 0; k--) if (ys[k] > ys[k + 1] - gap) ys[k] = ys[k + 1] - gap;
    }
    const out = new Array<number>(wanted.length);
    order.forEach((o, k) => { out[o.i] = ys[k]; });
    return out;
}

// ─── Date grain and labels ──────────────────────────────────────────────────────────────────

export type Grain = "year" | "month" | "day" | "time";

export function detectGrain(times: number[]): Grain {
    if (times.length === 0) return "day";
    let allMidnight = true, allFirst = true, allJan = true;
    for (const t of times) {
        const d = new Date(t);
        if (d.getHours() || d.getMinutes() || d.getSeconds() || d.getMilliseconds()) allMidnight = false;
        if (d.getDate() !== 1) allFirst = false;
        if (d.getMonth() !== 0) allJan = false;
    }
    if (!allMidnight) return "time";
    if (allFirst && allJan && times.length > 1) return "year";
    if (allFirst && times.length > 1) return "month";
    return "day";
}

export type Unit = "points" | "weeks" | "days" | "months";

/** The noun for one plotted row (headers and notices). Weeks: every step exactly 7 days. Days:
 *  every step exactly 1 day. Months: first-of-month dates, every step exactly 1 calendar month. Anything else (quarters, years, times, a numbered or text axis, repeated
 *  dates) stays "points". `times` are the sorted local-midnight axis times. */
export function unitOf(times: number[], dateAxis: boolean, grain: Grain): Unit {
    if (!dateAxis || times.length < 2 || grain === "time") return "points";
    const DAY = 86400000;
    const days: number[] = [];
    for (let i = 1; i < times.length; i++) {
        const d = (times[i] - times[i - 1]) / DAY, r = Math.round(d);
        if (r <= 0 || Math.abs(d - r) > 2 / 24) return "points";   // repeated date, or not whole days (DST moves 1 h)
        days.push(r);
    }
    // The noun claims a cadence, so EVERY step must be that cadence (fix round 3): fortnightly,
    // every-28-days, one missing week or month, business days and mixed gaps say "points".
    if (days.every(d => d === 7)) return "weeks";
    if (grain === "month") {
        for (let i = 1; i < times.length; i++) {
            const a = new Date(times[i - 1]), b = new Date(times[i]);
            if ((b.getFullYear() - a.getFullYear()) * 12 + b.getMonth() - a.getMonth() !== 1) return "points";
        }
        return "months";
    }
    if (grain === "day" && days.every(d => d === 1)) return "days";
    return "points";
}

/** Long label (tooltips, accessible names): always carries the year. */
export function dateLabelLong(t: number, grain: Grain, locale: string): string {
    const d = new Date(t);
    try {
        if (grain === "year") return String(d.getFullYear());
        if (grain === "month") return new Intl.DateTimeFormat(locale, { month: "long", year: "numeric" }).format(d);
        if (grain === "time") return new Intl.DateTimeFormat(locale, { day: "numeric", month: "short", year: "numeric", hour: "2-digit", minute: "2-digit" }).format(d);
        return new Intl.DateTimeFormat(locale, { day: "numeric", month: "short", year: "numeric" }).format(d);
    } catch {
        return d.toISOString().slice(0, 10);
    }
}

/** Short label: "5 Jan" (day), "Jan 2026" (month), "2026" (year). */
export function dateLabelShort(t: number, grain: Grain, locale: string): string {
    const d = new Date(t);
    try {
        if (grain === "year") return String(d.getFullYear());
        if (grain === "month") return new Intl.DateTimeFormat(locale, { month: "short", year: "numeric" }).format(d);
        return new Intl.DateTimeFormat(locale, { day: "numeric", month: "short" }).format(d);
    } catch {
        return d.toISOString().slice(0, 10);
    }
}

export interface Tick { i: number; text: string; }

/** Candidate tick sets for an index-spaced date axis, finest first: every point (day labels),
 *  each new month, each new quarter, half-year, year, then 2/5/10 years. A month tick that is
 *  also the first in a new year reads as the year. */
export function dateTickSets(times: number[], locale: string, grain: Grain, maxTicks = Infinity): Tick[][] {
    const sets: Tick[][] = [];
    if (times.length === 0) return sets;
    // One formatter per render, not one per label: at 30,000 rows a formatter per point cost ~5 s
    // (tests/timing.py, first run). A set with more ticks than can ever fit is skipped unformatted.
    const fmt = (opts: Intl.DateTimeFormatOptions) => { try { return new Intl.DateTimeFormat(locale, opts); } catch { return null; } };
    const monthFmt = fmt({ month: "short" }), dayFmt = fmt({ day: "numeric", month: "short" });
    const monthName = (d: Date) => monthFmt ? monthFmt.format(d) : String(d.getMonth() + 1);
    const multiYear = new Date(times[0]).getFullYear() !== new Date(times[times.length - 1]).getFullYear();
    if ((grain === "day" || grain === "time") && times.length <= maxTicks) {
        sets.push(times.map((t, i) => ({ i, text: dayFmt ? dayFmt.format(new Date(t)) : new Date(t).toISOString().slice(0, 10) })));
    }
    for (const step of [1, 3, 6]) {
        const at: { i: number; d: Date; year: boolean }[] = [];
        let prev = -1, prevY = -1;
        times.forEach((t, i) => {
            const d = new Date(t);
            const key = d.getFullYear() * 12 + d.getMonth();
            if (key !== prev && d.getMonth() % step === 0) {
                const newYear = d.getFullYear() !== prevY;
                at.push({ i, d, year: multiYear && newYear && (d.getMonth() === 0 || at.length === 0) });
                prevY = d.getFullYear();
            }
            prev = key;
        });
        if (at.length <= maxTicks) sets.push(at.map(a => ({ i: a.i, text: a.year ? String(a.d.getFullYear()) : monthName(a.d) })));
    }
    for (const step of [1, 2, 5, 10, 25]) {
        const out: Tick[] = [];
        let prev = -1;
        times.forEach((t, i) => { const y = new Date(t).getFullYear(); if (y !== prev && y % step === 0) out.push({ i, text: String(y) }); prev = y; });
        sets.push(out);
    }
    return sets;
}
