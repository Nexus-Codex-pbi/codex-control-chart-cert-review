"use strict";

// ─── Text ink for a colour that is both a mark and a text ink ─────────────────
// Owner ruling (Neil, 2026-11-24, "keep green as a lighter shade"): under a forced
// Codex Theme mode (Light or Dark) the MARK keeps the author's colour; only its TEXT
// paint is guarded. A text ink that already reads (>= 4.5:1 on the surface it sits on)
// stays as set. A hued ink (HSL saturation >= 0.25) keeps its hue and saturation and
// is lightened (on a dark surface) or darkened (on a light one) in HSL lightness until
// it reaches 4.5:1. A near-neutral ink takes `forcedInkHex`, the shared forcedInk
// result for that surface. Never call this under Mode Auto (Auto is unchanged).
// Ported unchanged from pbiForecastGap src/textInk.ts at 2a20da2 (desk round 16).

import { contrastRatio } from "./shared/colorHelpers";

export const HUE_KEEP_MIN_SATURATION = 0.25;

let hexCanvas: HTMLCanvasElement | null = null;

/** A CSS colour as #rrggbb when the browser can say so (a colour NAME from a conditional-formatting rule, "Orange",
 *  or a short hex), else the value unchanged. contrastRatio reads only #rrggbb: a name read as black (luminance 0),
 *  so "Orange" on Dark (9.7:1) failed the 4.5:1 test and lost its colour (desk round 12, measured on Now vs Then K02). */
export function cssHex(css: string): string {
    if (/^#[0-9a-f]{6}$/i.test(css ?? "") || typeof document === "undefined") return css;
    const ctx = (hexCanvas ??= document.createElement("canvas")).getContext("2d");
    if (!ctx) return css;
    ctx.fillStyle = "#000000";
    ctx.fillStyle = css;
    const out = String(ctx.fillStyle);
    return /^#[0-9a-f]{6}$/i.test(out) && (out !== "#000000" || /^(black|#000(000)?)$/i.test(css.trim())) ? out : css;
}

/** `ink` computed from cssHex(css): the author's own spelling when the ink is that colour unchanged (so a kept
 *  colour paints exactly as it did before), else the new ink. */
export function keepName(css: string, ink: string): string {
    return ink === cssHex(css) ? css : ink;
}

function hexToHsl(hex: string): [number, number, number] | null {
    const m = /^#?([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})/i.exec(hex ?? "");
    if (!m) return null;
    const r = parseInt(m[1], 16) / 255, g = parseInt(m[2], 16) / 255, b = parseInt(m[3], 16) / 255;
    const max = Math.max(r, g, b), min = Math.min(r, g, b), l = (max + min) / 2, d = max - min;
    if (d === 0) return [0, 0, l];
    const s = d / (1 - Math.abs(2 * l - 1));
    const h = max === r ? ((g - b) / d + (g < b ? 6 : 0)) : max === g ? (b - r) / d + 2 : (r - g) / d + 4;
    return [h * 60, s, l];
}

function hslToHex(h: number, s: number, l: number): string {
    const c = (1 - Math.abs(2 * l - 1)) * s, x = c * (1 - Math.abs(((h / 60) % 2) - 1)), m = l - c / 2;
    const [r, g, b] = h < 60 ? [c, x, 0] : h < 120 ? [x, c, 0] : h < 180 ? [0, c, x] : h < 240 ? [0, x, c] : h < 300 ? [x, 0, c] : [c, 0, x];
    const to = (v: number) => Math.round(Math.min(1, Math.max(0, v + m)) * 255).toString(16).padStart(2, "0");
    return `#${to(r)}${to(g)}${to(b)}`;
}

/** The text paint for `colourHex` on `surfaceHex` under a forced mode (see the ruling above). */
export function hueKeptInk(colourHex: string, forcedInkHex: string, surfaceHex: string, target = 4.5): string {
    if (contrastRatio(colourHex, surfaceHex) >= target) return colourHex;
    const hsl = hexToHsl(colourHex);
    if (!hsl || hsl[1] < HUE_KEEP_MIN_SATURATION) return forcedInkHex;
    const [h, s, l0] = hsl;
    const lighten = contrastRatio(surfaceHex, "#ffffff") >= contrastRatio(surfaceHex, "#000000");
    for (let k = 1; k <= 100; k++) {
        const l = lighten ? l0 + (1 - l0) * k / 100 : l0 * (1 - k / 100);
        const c = hslToHex(h, s, l);
        if (contrastRatio(c, surfaceHex) >= target) return c;
    }
    return forcedInkHex;
}
