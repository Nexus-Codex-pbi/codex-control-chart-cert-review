"use strict";

import { formatModelNumber, numericSections } from "./shared/numberFormat";

// ─── The format string a number prints with (fix round 15, C5) ──────────────────────────────
// Owner ruling 2026-11-21 ("Yes shared format for numbers"): every number the visual prints goes
// through the shared formatModelNumber (src/shared/numberFormat.ts, a copy of the suite's file). This
// module writes no digits. It only decides WHICH format string formatModelNumber is given:
//
//   - the model's own string, as it is, where the visual needs nothing else (readings, tooltips);
//   - where the visual needs a precision the model's string does not give (decimals for value-axis
//     ticks and limits, significant digits for magnitudes past 15 digits), a string DERIVED from the
//     model's own: the same sections, grouping, literals and scaling as formatModelNumber reads them,
//     only the number of decimal places changed. Significant digits on a fixed-point section derive
//     its scientific form (the same literals, sections and % scale; a fixed-point text of 8e307 would
//     be 308 digits);
//   - the axis unit's suffix ("2.50M") as a quoted literal inside the derived string, after the
//     number's last digit, so it goes through the same sections and signs (ruling b).
//
// The number a printed text reads (shownDecimal) is read back from formatModelNumber's own output
// (ruling c), never recomputed from the value.
//
// Format-string forms Microsoft's recorded output never covers and formatModelNumber does not read
// keep the visual's reading, as a rewrite of the string (never as digits): a "[$€-407]" currency tag
// is the literal "€", other bracketed tokens without a digit placeholder ([Red], [>100]) print
// nothing, "_x" is one space, "*x" prints nothing, "?" is the optional digit "#". The predefined
// format names (Currency, Percent, Standard, Fixed, General Number, Scientific) stand for the
// patterns below; formatModelNumber would print their value unformatted.

const NAMED: Record<string, string> = {
    "percent": "0.00%",
    "standard": "#,0.00",
    "fixed": "0.00",
    "general number": "0.###############",
    "scientific": "0.00E+00",
};
const REGION_CURRENCY: Record<string, string> = {
    US: "USD", GB: "GBP", AU: "AUD", NZ: "NZD", CA: "CAD", IE: "EUR", IN: "INR", ZA: "ZAR", SG: "SGD", HK: "HKD",
    PH: "PHP", MY: "MYR", NG: "NGN", KE: "KES", PK: "PKR", JM: "JMD", MT: "EUR",
};
const currencyCache = new Map<string, string>();
/** "Currency" as a custom format for the locale: the symbol quoted where the locale writes it
 *  (the symbol only is read from Intl; no digits). */
function currencyFormat(locale: string): string {
    const hit = currencyCache.get(locale);
    if (hit !== undefined) return hit;
    let sym = "¤", before = true, gap = "";
    try {
        let region = "";
        try { region = new Intl.Locale(locale).maximize().region || ""; } catch { /* no Intl.Locale */ }
        const code = REGION_CURRENCY[region.toUpperCase()];
        if (code) {
            const parts = new Intl.NumberFormat(locale, { style: "currency", currency: code }).formatToParts(1);
            const ci = parts.findIndex(p => p.type === "currency"), ii = parts.findIndex(p => p.type === "integer");
            if (ci >= 0) {
                sym = parts[ci].value;
                before = ci < ii;
                const between = before ? parts.slice(ci + 1, ii) : parts.slice(parts.findIndex(p => p.type === "fraction") + 1, ci);
                gap = between.filter(p => p.type === "literal").map(p => p.value).join("");
            }
        }
    } catch { /* unknown locale: the generic sign */ }
    const q = (s: string) => "\"" + s.split("\"").join("") + "\"";
    const f = before ? q(sym + gap) + "#,0.00" : "#,0.00" + q(gap + sym);
    currencyCache.set(locale, f);
    return f;
}

/** The custom format a predefined format name stands for in `locale`, or null. */
export function namedFormat(format: string, locale?: string): string | null {
    const key = format.trim().toLowerCase();
    if (key === "currency") return currencyFormat(locale || "en-US");
    return Object.prototype.hasOwnProperty.call(NAMED, key) ? NAMED[key] : null;
}

/** The .NET standard strings N, F, P, C and E as the custom pattern each prints, used only where the
 *  visual must add a unit literal or significant digits (a standard string has no room for either):
 *  N2 "#,0.00", F2 "0.00", P2 "#,0.00 %", C2 the report locale's currency pattern with negatives in
 *  parentheses, E6 "0.000000E+000". */
function standardPattern(letter: string, digits: number, locale: string): string {
    const dec = digits > 0 ? "." + "0".repeat(digits) : "";
    switch (letter.toUpperCase()) {
        case "N": return "#,0" + dec;
        case "F": return "0" + dec;
        case "P": return "#,0" + dec + " %";
        case "E": return "0" + dec + letter + "+000";
        default: { const pos = currencyFormat(locale).replace("#,0.00", "#,0" + dec); return pos + ";(" + pos + ")"; }
    }
}

export interface FormatOptions {
    /** Exactly this many fraction digits in every numeric pattern (ticks and limits). */
    decimals?: number;
    /** Significant digits, in scientific form (literals and sections kept). */
    sig?: number;
    /** The axis unit's text with "{0}" for the number ("{0}M"): its text goes in as literals. */
    unit?: string;
}

// formatModelNumber's own reading of a format string (shared numberFormat.ts): sections split on ';'
// outside quotes and escapes; "…", '…' and \x are literals; every other character is itself.
// shared/numberFormat.ts exports only formatModelNumber, fractionDigitsFor and numericSections, so
// the symbol reading below follows its symbolsOf, customSection and scientificSection rules exactly.
interface Sym { c: string; lit: boolean }
const STANDARD_FORMAT = /^[a-z]\d{0,2}$/i;
const NAMED_FORMAT = /^ *(general( number)?|currency|fixed|standard|percent|scientific|yes\/no|true\/false|on\/off) *$/i;

function symbolsOf(section: string): Sym[] {
    const out: Sym[] = [];
    for (let i = 0; i < section.length; i++) {
        const c = section[i];
        if (c === "\\") {
            out.push({ c: i + 1 < section.length ? section[i + 1] : "", lit: true });
            i++;
        } else if (c === "\"" || c === "'") {
            const close = section.indexOf(c, i + 1);
            const end = close < 0 ? section.length : close;
            out.push({ c: section.slice(i + 1, end), lit: true });
            i = end;
        } else {
            out.push({ c, lit: false });
        }
    }
    return out;
}

const raw = (s: Sym | undefined, c: string): boolean => !!s && !s.lit && s.c === c;
const isPh = (s: Sym): boolean => !s.lit && (s.c === "0" || s.c === "#");
const lit = (c: string): Sym => ({ c, lit: true });

/** The visual's reading of forms the recorded output never covers (see the header), as symbols. */
function legacyRewrite(syms: Sym[]): Sym[] {
    const out: Sym[] = [];
    for (let i = 0; i < syms.length; i++) {
        const s = syms[i];
        if (s.lit) { out.push(s); continue; }
        if (s.c === "[") {
            let j = i + 1, body = "", ok = true;
            for (; j < syms.length && !raw(syms[j], "]"); j++) { if (syms[j].lit) { ok = false; break; } body += syms[j].c; }
            // A bracket with a digit placeholder inside ("0.0;[0.0]") is formatModelNumber's to read
            // (it prints the brackets, as the recorded output does).
            if (ok && j < syms.length && (body[0] === "$" || !/[0#?]/.test(body))) {
                if (body[0] === "$") { const sym = body.slice(1).split("-")[0]; if (sym) out.push(lit(sym)); }
                i = j;
                continue;
            }
            out.push(s);
        } else if (s.c === "_") { out.push(lit(" ")); i++; }
        else if (s.c === "*") { i++; }
        else if (s.c === "?") { out.push({ c: "#", lit: false }); }
        else out.push(s);
    }
    return out;
}

/** Symbols back to a format string formatModelNumber reads the same way. */
function serialise(syms: Sym[]): string {
    return syms.map(s => !s.lit ? s.c : s.c === "" ? "\"\"" : "\"" + s.c.split("\"").join("\"\\\"\"") + "\"").join("");
}

/** Index of the exponent letter (formatModelNumber's first /e[+-]*[0#]+/i over the symbols), or -1. */
function sciAt(syms: Sym[]): number {
    const m = /e[+-]*[0#]+/i.exec(syms.map(s => (s.lit ? "" : s.c)).join(""));
    return m ? m.index : -1;
}

/** The section's scale as a power of ten and its scaling commas, as formatModelNumber reads it: a
 *  % (once) is 2, a per mille (once) 3, each comma immediately left of the decimal point (or closing
 *  the section, or closing a parenthesised section) -3; in an exponent section only the mantissa's
 *  % / per mille count and the commas left of its point (or of the exponent letter). */
function scaleOf(syms: Sym[], at: number): { k: number; commas: Set<number> } {
    const count = syms.length;
    const mant = at >= 0 ? syms.slice(0, at) : syms;
    let k = 0;
    if (mant.some(s => raw(s, "%"))) k += 2;
    if (mant.some(s => raw(s, "‰"))) k += 3;
    let dot = -1;
    for (let i = 0; i < count && dot < 0; i++) if (raw(syms[i], ".")) dot = i;
    let anchor: number;
    if (at >= 0) anchor = dot >= 0 && dot < at ? dot : at;
    else {
        anchor = dot < 0 ? count : dot;
        if (dot < 0) {
            const space = (i: number) => !syms[i].lit && /\s/.test(syms[i].c);
            let first = 0, last = count - 1;
            while (first < count && space(first)) first++;
            while (last >= 0 && space(last)) last--;
            if (first < last && raw(syms[first], "(") && raw(syms[last], ")")) anchor = last;
        }
    }
    const commas = new Set<number>();
    for (let i = anchor - 1; i >= 0 && raw(syms[i], ","); i--) { commas.add(i); k -= 3; }
    return { k, commas };
}

/** The unit text split around its number: "{0}M" -> ["", "M"]. */
export function unitParts(unit: string | undefined): [string, string] {
    if (!unit) return ["", ""];
    const at = unit.indexOf("{0}");
    return at < 0 ? ["", unit] : [unit.slice(0, at), unit.slice(at + 3)];
}

/** One section with exactly `d` decimals (the mantissa's in an exponent section) and the unit text
 *  around its number. d === undefined keeps the section's own decimals. */
function withDecimals(syms: Sym[], d: number | undefined, pre: string, post: string): Sym[] {
    if (!syms.some(isPh)) return syms;
    const at = sciAt(syms);
    const end = at >= 0 ? at : syms.length;
    let out = syms.slice();
    let dot = -1;
    for (let i = 0; i < end && dot < 0; i++) if (raw(out[i], ".")) dot = i;
    // Where the number's text ends: after its fraction digits (fixed), after the exponent (scientific).
    let numEnd = -1;
    if (d !== undefined) {
        if (dot >= 0) {
            // Remove the fraction placeholders formatModelNumber counts as decimals, then write d zeros.
            const keep: Sym[] = [];
            for (let i = dot + 1; i < end; i++) if (!isPh(out[i])) keep.push(out[i]);
            out = out.slice(0, dot + 1).concat(Array.from({ length: d }, () => ({ c: "0", lit: false })), keep, out.slice(end));
            numEnd = dot + 1 + d;
        } else if (d > 0 || post) {
            // No point yet: it goes after the last integer placeholder and after the commas there that
            // scale (they stay left of the point, so they still scale); commas there that do not scale
            // print nothing, and would scale once left of a point, so they go.
            const { commas } = scaleOf(out, at);
            let last = -1;
            for (let i = 0; i < end; i++) if (isPh(out[i])) last = i;
            let j = last + 1;
            const kept = out.slice(0, j);
            while (j < end && raw(out[j], ",")) { if (commas.has(j)) kept.push(out[j]); j++; }
            const point: Sym[] = at >= 0 && d === 0 ? [] : [{ c: ".", lit: false }];
            out = kept.concat(point, Array.from({ length: d }, () => ({ c: "0", lit: false })), out.slice(j));
            numEnd = kept.length + point.length + d;
        }
    }
    if (post) {
        if (at >= 0 || numEnd < 0) { numEnd = -1; out.forEach((s, i) => { if (isPh(s)) numEnd = i + 1; }); }
        out.splice(numEnd, 0, lit(post));
    }
    if (pre) { const first = out.findIndex(isPh); out.splice(first, 0, lit(pre)); }
    return out;
}

/** One section at `sd` significant digits: the mantissa's decimals in an exponent section; a
 *  fixed-point section takes its scientific form, "0.00E-0" in place of its digits (literals, the
 *  scaling commas and the % / per mille kept, the exponent after the last % so that it still scales). */
function withSig(syms: Sym[], sd: number): Sym[] {
    if (!syms.some(isPh)) return syms;
    const at = sciAt(syms);
    if (at >= 0) return withDecimals(syms, sd - 1, "", "");
    const { commas } = scaleOf(syms, -1);
    let first = -1, last = -1, dot = -1;
    syms.forEach((s, i) => { if (isPh(s)) { if (first < 0) first = i; last = i; } if (dot < 0 && raw(s, ".")) dot = i; });
    let regionEnd = Math.max(last, dot);
    commas.forEach(i => { regionEnd = Math.max(regionEnd, i); });
    const inner = syms.slice(first, regionEnd + 1).filter(s => s.lit || !/[0#.,]/.test(s.c));
    const suffix = syms.slice(regionEnd + 1);
    let pct = -1;
    suffix.forEach((s, i) => { if (raw(s, "%") || raw(s, "‰")) pct = i; });
    const R = (c: string): Sym => ({ c, lit: false });
    const mant = [R("0")].concat(Array.from(commas, () => R(",")), sd > 1 ? [R(".")].concat(Array.from({ length: sd - 1 }, () => R("0"))) : []);
    return syms.slice(0, first).concat(mant, inner, suffix.slice(0, pct + 1), [R("E"), R("-"), R("0")], suffix.slice(pct + 1));
}

const clampDec = (d: number) => Math.max(0, Math.min(19, Math.floor(d)));
const clampSig = (d: number) => Math.max(1, Math.min(20, Math.floor(d)));

export interface ModelFormat {
    raw: string;
    /** No format, or "General": formatModelNumber's own unformatted text. */
    general: boolean;
    /** A predefined format name ("currency", "general number", ... lower case), or null. */
    named: string | null;
    /** The first section prints an exponent. */
    sci: boolean;
    /** The positive section's scale (100 for %, 0.001 per scaling comma). */
    mult: number;
    /** Fraction digits the positive section requires / permits. */
    frac: { min: number; max: number };
    /** Hexadecimal standard string: its text reads no decimal number. */
    hex: boolean;
    locale: string;
    /** "custom": sections (after the rewrite); "letter": a standard string; "general": none. */
    kind: "custom" | "letter" | "general";
    sections: Sym[][];
    /** The string handed to formatModelNumber with no option. */
    base: string | null;
    derived: Map<string, string | null>;
    masked: Map<string, string | null>;
}

const cache = new Map<string, ModelFormat>();

/** A bare "C" / "c" reads as this pattern (owner's Desktop pass 2026-11-24, Desktop 2.159: a measure
 *  formatted "C" at -431 prints "-431.00" in the built-in table, no symbol, no brackets; the shared
 *  formatter's c-prints-number). Read here as the custom pattern, so the decimals the visual derives
 *  for limits and ticks, and the axis unit, keep that reading ("C2" and the currency pattern would put
 *  "($431.00)" back). "C0".."C99" stay currency. */
const C_AS_PRINTED = "0.00";

/** A model format string read for `locale` (the locale matters only to the currency patterns). */
export function parseFormat(format: string | null | undefined, locale?: string): ModelFormat {
    const rawFmt = format == null ? "" : String(format);
    const loc = locale || "en-US";
    const key = rawFmt + "\u0000" + loc;
    const hit = cache.get(key);
    if (hit) return hit;
    const t = rawFmt.trim();
    const general = t === "" || /^general$/i.test(t);
    const eff = rawFmt === "C" || rawFmt === "c" ? C_AS_PRINTED : rawFmt;
    const named = general ? null : namedFormat(rawFmt, loc);
    const letter = !general && named === null && STANDARD_FORMAT.test(eff);
    const f: ModelFormat = {
        raw: rawFmt, general, named: named === null ? null : t.toLowerCase(), sci: false, mult: 1, frac: { min: 0, max: 0 },
        hex: letter && /^x/i.test(rawFmt), locale: loc, kind: general ? "general" : letter ? "letter" : "custom",
        sections: [], base: general ? (format == null ? null : rawFmt) : eff, derived: new Map(), masked: new Map(),
    };
    if (letter) {
        const L = rawFmt[0].toUpperCase(), given = rawFmt.length > 1 ? Number(rawFmt.slice(1)) : undefined;
        const digits = given !== undefined ? given : L === "E" ? 6 : 2;
        if ("NFPCE".includes(L)) { f.frac = { min: digits, max: digits }; f.sci = L === "E"; }
        if (L === "P") f.mult = 100;
        // "G" prints the number's own digits (formatModelNumber): like General, it declares no decimals.
        if (L === "G") f.general = true;
    } else if (!general) {
        const src = named !== null ? named : eff;
        const rawSecs = numericSections(src).map(symbolsOf);
        f.sections = rawSecs.map(legacyRewrite);
        const rewritten = f.sections.some((s, i) => serialise(s) !== serialise(rawSecs[i]));
        f.base = named !== null || rewritten ? f.sections.map(serialise).join(";") : eff;
        const s0 = f.sections[0], at = sciAt(s0);
        f.sci = at >= 0;
        f.mult = Math.pow(10, scaleOf(s0, at).k);
        let dot = -1;
        for (let i = 0; i < (at >= 0 ? at : s0.length) && dot < 0; i++) if (raw(s0[i], ".")) dot = i;
        if (dot >= 0) for (let i = dot + 1; i < (at >= 0 ? at : s0.length); i++) if (isPh(s0[i])) { f.frac.max++; if (s0[i].c === "0") f.frac.min++; }
    }
    if (cache.size > 200) cache.clear();
    cache.set(key, f);
    return f;
}

function asModel(format: string | null | undefined | ModelFormat, locale?: string): ModelFormat {
    return typeof format === "object" && format !== null ? format : parseFormat(format as string | null | undefined, locale);
}

export function multiplierOf(format: string | null | undefined | ModelFormat): number {
    return asModel(format).mult;
}

export function fractionOf(format: string | null | undefined | ModelFormat): { min: number; max: number } {
    return asModel(format).frac;
}

/** The format string formatModelNumber is given for `f` under `o` (memoised per format and option). */
export function formatFor(format: string | null | undefined | ModelFormat, o: FormatOptions = {}): string | null {
    const f = asModel(format);
    const key = (o.decimals === undefined ? "" : clampDec(o.decimals)) + "|" + (o.sig === undefined ? "" : clampSig(o.sig)) + "|" + (o.unit || "");
    const hit = f.derived.get(key);
    if (hit !== undefined) return hit;
    const out = derive(f, o);
    f.derived.set(key, out);
    return out;
}

// ─── One unit under the axis unit (Desktop fix round 1, item 1) ─────────────────────────────
// Owner report 2026-11-22: `#,0,,"M"` printed "1.58MM" and `#,0.0,,"M"` "1.58M,,M" on a value axis in
// millions: the axis unit was added to a format that already carries its own. Under display units the
// shared formatModelNumberInUnits makes the display unit the only unit (its withoutOwnUnits): every raw
// comma and every unit-named literal after the digits is dropped. The same rule as symbols, so the
// visual's own readback (shownDecimal) and its fallback strings read the format the shared printer
// prints. Lowercase m, b and t stay (metres, bytes, tonnes), as in the shared file.
const UNIT_LITERAL = /^(?:K|k|M|B|T|MM|bn|Bn|BN|mn|Mn|MN|tn|Tn)$/;

function stripOwnUnits(syms: Sym[], suffix: string): Sym[] {
    if (sciAt(syms) >= 0) return syms;   // the shared printer leaves an exponent section as it is
    let dot = -1;
    for (let i = 0; i < syms.length && dot < 0; i++) if (raw(syms[i], ".")) dot = i;
    const end = dot < 0 ? syms.length : dot;
    let lastWhole = -1, lastAny = -1;
    syms.forEach((s, i) => { if (!isPh(s)) return; lastAny = i; if (i < end) lastWhole = i; });
    const named = suffix.trim();
    return syms.filter((s, i) => {
        if (i <= lastWhole || (i > end && i < lastAny)) return true;
        if (!s.lit) return s.c !== ",";
        const text = s.c.trim();
        return text === "" || !(UNIT_LITERAL.test(text) || text === named);
    });
}

/** Any section prints an exponent ("0.00E+00;(0.0E+00)"): the shared printer would put the display
 *  unit after the whole text, outside a negative section's parentheses, so the visual keeps writing
 *  the unit inside the section itself (as before Desktop fix round 1; R82). */
export function hasExponent(format: string | null | undefined | ModelFormat): boolean {
    const f = asModel(format);
    return f.sci || f.sections.some(s => sciAt(s) >= 0);
}

/** `f` as the shared printer reads it under display units with `suffix`: its own scaling commas and
 *  unit literals after the digits dropped. Standard strings, names and no format are returned as they are. */
export function withoutOwnUnits(format: string | null | undefined | ModelFormat, suffix: string): ModelFormat {
    const f = asModel(format);
    if (f.kind !== "custom" || f.named !== null) return f;
    const secs = f.sections.map(s => stripOwnUnits(s, suffix));
    if (secs.every((s, i) => s.length === f.sections[i].length)) return f;
    return parseFormat(secs.map(serialise).join(";"), f.locale);
}

function derive(f: ModelFormat, o: FormatOptions): string | null {
    const d = o.decimals === undefined ? undefined : clampDec(o.decimals);
    const sd = o.sig === undefined ? undefined : clampSig(o.sig);
    const [pre, post] = unitParts(o.unit);
    if (d === undefined && sd === undefined && !pre && !post) return f.base;
    let secs: Sym[][];
    if (f.kind === "letter") {
        const L = f.raw[0], given = f.raw.length > 1 ? Number(f.raw.slice(1)) : undefined;
        if ("NFPCEnfpce".includes(L)) {
            // Decimals alone stay a standard string (formatModelNumber prints it as Power BI does).
            if (sd === undefined && !pre && !post) return L + String(d);
            const digits = given !== undefined ? given : L.toUpperCase() === "E" ? 6 : 2;
            secs = numericSections(standardPattern(L, d !== undefined ? d : digits, f.locale)).map(symbolsOf);
        } else {
            // D, G, R, X and other letters have no pattern to change: the unformatted form takes the option.
            secs = [symbolsOf("0")];
        }
    } else if (f.kind === "general") {
        secs = [symbolsOf("0")];
    } else {
        secs = f.sections;
    }
    const out = secs.map(s => sd !== undefined ? withDecimals(withSig(s, sd), undefined, pre, post) : withDecimals(s, d !== undefined ? d : undefined, pre, post));
    return out.map(serialise).join(";");
}

// ─── The number a printed text reads (fix round 8, item 1; fix round 15, C5 c) ─────────────
// A flagged reading must read strictly beyond the limit it is flagged against, as DISPLAYED. The
// number a text reads is taken from formatModelNumber's own output for that format and option: the
// same string with every literal replaced by one private-use character in its place (literal text
// can hold digits, points and letters; a literal never changes the digits formatModelNumber writes,
// and tests/formats.cjs checks that the tagged text with its literals put back is the printed text),
// in en-US marks. The digits, point and exponent are read back as an exact decimal coef x 10^exp in
// the value's own units: the section's scale (as formatModelNumber chose and applied it) taken off.

/** An exact decimal: (neg ? -1 : 1) x coef x 10^exp. */
export interface Dec { neg: boolean; coef: bigint; exp: number }

const ZERO_DEC: Dec = { neg: false, coef: BigInt(0), exp: 0 };
const TAG = "";

/** `fmt` with its literals tagged: every literal (and every character formatModelNumber prints as
 *  itself) becomes the tag; digit placeholders, point, commas, % / per mille, parentheses, spaces and
 *  the exponent letter with its sign stay. Standard strings, names and no format are left as they are. */
function tagged(fmt: string | null): string | null {
    if (!fmt || NAMED_FORMAT.test(fmt) || STANDARD_FORMAT.test(fmt)) return fmt;
    return numericSections(fmt).map(sec => {
        const syms = symbolsOf(sec), at = sciAt(syms);
        return serialise(syms.map((s, i) => {
            if (s.lit) return s.c === "" ? s : lit(TAG);
            if (/[0#.,%‰()]/.test(s.c) || /\s/.test(s.c)) return s;
            if (at >= 0 && (i === at || (i === at + 1 && (s.c === "+" || s.c === "-")))) return s;
            return lit(TAG);
        }));
    }).join(";");
}

/** The power of ten formatModelNumber scaled `n` by under `fmt` (its section choice, its scale). */
function scaleFor(fmt: string | null, n: number): number {
    if (!fmt || NAMED_FORMAT.test(fmt)) return 0;
    if (STANDARD_FORMAT.test(fmt)) return /^p/i.test(fmt) ? 2 : 0;
    const secs = numericSections(fmt), explicit = secs.length > 1;
    let sec = n > 0 ? secs[0] : n === 0 ? (secs.length > 2 ? secs[2] : secs[0]) : explicit ? secs[1] : secs[0];
    if (explicit && n !== 0 && sec === "") {
        if (n > 0 || !symbolsOf(secs[0]).some(isPh)) return 0;
        sec = secs[0];
    }
    const syms = symbolsOf(sec);
    return scaleOf(syms, sciAt(syms)).k;
}

/** The number formatModelNumber's text for v under (format, o) reads, as an exact decimal in v's
 *  units; null when v is not finite, the text prints no number (a literal-only section for a
 *  non-zero value) or reads no decimal number (hexadecimal). `o.unit` changes no digit: a caller that
 *  prints in an axis unit scales the result with shiftDec. */
export function shownDecimal(v: number, format: string | null | undefined | ModelFormat, o: FormatOptions = {}): Dec | null {
    const f = asModel(format);
    if (!Number.isFinite(v) || f.hex) return null;
    const key = (o.decimals === undefined ? "" : clampDec(o.decimals)) + "|" + (o.sig === undefined ? "" : clampSig(o.sig));
    let fmt = f.masked.get(key);
    if (fmt === undefined) { fmt = tagged(formatFor(f, { decimals: o.decimals, sig: o.sig })); f.masked.set(key, fmt); }
    const text = formatModelNumber(v, fmt, "en-US").split(TAG).join("");
    const em = /[Ee]([+-]?)(\d+)/.exec(text);
    const digits = (em ? text.slice(0, em.index) : text).replace(/[^0-9.]/g, "");
    const m = /^(\d*)(?:\.(\d*))?/.exec(digits) as RegExpExecArray;
    const frac = m[2] || "";
    if (!/\d/.test(m[1] + frac)) return v === 0 ? ZERO_DEC : null;
    const coef = BigInt(m[1] + frac || "0");
    if (coef === BigInt(0)) return ZERO_DEC;
    return { neg: v < 0, coef, exp: (em ? Number(em[1] + em[2]) : 0) - frac.length - scaleFor(fmt, v) };
}

/** d x 10^k. */
export function shiftDec(d: Dec, k: number): Dec {
    return d.coef === BigInt(0) ? d : { neg: d.neg, coef: d.coef, exp: d.exp + k };
}

/** The shortest decimal that reads back as v (finite v). Compared with any decimal of at most 15
 *  significant digits it orders exactly as v's binary value does. */
export function decOfNumber(v: number): Dec {
    if (v === 0) return ZERO_DEC;
    const [m, e] = Math.abs(v).toExponential().split("e");
    const [i, fr = ""] = m.split(".");
    return { neg: v < 0, coef: BigInt(i + fr), exp: Number(e) - fr.length };
}

/** Sign of a - b, exactly. */
export function cmpDec(a: Dec, b: Dec): number {
    const z = BigInt(0);
    const sa = a.coef === z ? 0 : a.neg ? -1 : 1, sb = b.coef === z ? 0 : b.neg ? -1 : 1;
    if (sa !== sb) return sa < sb ? -1 : 1;
    if (sa === 0) return 0;
    const m = Math.min(a.exp, b.exp), ten = BigInt(10);
    const A = a.coef * ten ** BigInt(a.exp - m), B = b.coef * ten ** BigInt(b.exp - m);
    const c = A === B ? 0 : A > B ? 1 : -1;
    return sa > 0 ? c : -c;
}

/** The nearest double to d (Infinity beyond the double range). */
export function decToNumber(d: Dec): number {
    return Number((d.neg ? "-" : "") + d.coef.toString() + "e" + d.exp);
}

/** Sign of v - d for a double v, exactly: doubles compare directly unless d rounds to v itself. */
export function cmpNumberDec(v: number, d: Dec): number {
    const dn = decToNumber(d);
    if (v !== dn) return v > dn ? 1 : -1;
    return cmpDec(decOfNumber(v), d);
}
