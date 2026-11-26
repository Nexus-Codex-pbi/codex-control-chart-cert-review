"use strict";

import powerbi from "powerbi-visuals-api";
import { FormattingSettingsService } from "powerbi-visuals-utils-formattingmodel";
import "./../style/visual.less";

import VisualConstructorOptions = powerbi.extensibility.visual.VisualConstructorOptions;
import VisualUpdateOptions = powerbi.extensibility.visual.VisualUpdateOptions;
import IVisual = powerbi.extensibility.visual.IVisual;
import IVisualHost = powerbi.extensibility.visual.IVisualHost;
import IVisualEventService = powerbi.extensibility.IVisualEventService;
import ISelectionManager = powerbi.extensibility.ISelectionManager;
import ISelectionId = powerbi.visuals.ISelectionId;
import ITooltipService = powerbi.extensibility.ITooltipService;
import VisualTooltipDataItem = powerbi.extensibility.VisualTooltipDataItem;
import ILocalizationManager = powerbi.extensibility.ILocalizationManager;
import DataView = powerbi.DataView;
import DataViewCategoryColumn = powerbi.DataViewCategoryColumn;
import DataViewValueColumn = powerbi.DataViewValueColumn;

import {
    VisualFormattingSettingsModel, DEFAULTS, LIMITS, PADDING_DEFAULTS, PADDING_MAX, STYLE_ITEMS, FLOOR_ITEMS, ChartStyle,
    labelDensity,
} from "./settings";
import {
    parsePoints, ParseOut, Point, buildModel, Model, Limits, Flags, isSignal, niceDomain, linear, nearestIndex,
    truncateToWidth, stackLabels, detectGrain, dateLabelLong, dateTickSets, Tick, Grain, ColumnIn, MIN_VALUES, MIN_RANGES,
    stepDecimals, SIGMA_DEFAULT, unitOf, Unit, clampFinite,
} from "./spc";
import { toRgba, compositeOver, surfaceTone, contrastRatio } from "./shared/colorHelpers";
import { LicenseGate } from "./shared/licensing";
import { parseFormat, formatFor, multiplierOf, fractionOf, shownDecimal, shiftDec, cmpDec, cmpNumberDec, Dec, FormatOptions, ModelFormat, withoutOwnUnits, unitParts, hasExponent } from "./formatTokens";
import { formatModelNumber, formatModelNumberInUnits, formatModelNumberInUnitsCompact } from "./shared/numberFormat";
import { surfaceTokens, mix } from "./shared/designTokens";
import { accentToken, bandColor, Theme } from "./shared/bandEngine";
import { ResolvedCodexTheme, resolveCodexTheme, neonColorFor, neonFilter, forcedInk, forcedChrome } from "./shared/codexThemeSettings";
import { hueKeptInk, cssHex, keepName } from "./textInk";

const SVG_NS = "http://www.w3.org/2000/svg";
/** The shared Visual Title card's default title colour (src/shared/titleSettings.ts). */
const TITLE_DEFAULT = "#1a1a2e";
// Fix round 9, item 2: text anchored at the right edge ends one pixel inside it; the last glyph's ink
// overhangs its advance by a fraction of a pixel (0.2-0.3 px measured), cut off at zero padding.
const EDGE_INK = 1;
/** Below this drawing size the visual scrolls rather than shrinking further (1180.2.2). */
const MIN_DRAW = { w: 160, h: 110 };
/** I-MR (Desktop fix round 1, item 3): the shortest individuals pane drawn beside a moving-range pane,
 *  three axis rows, and the shortest moving-range pane, two. Below either the individuals chart is drawn alone. */
const MIN_PANE_I = (axisSize: number): number => 3 * (axisSize + 4);
const MIN_PANE_MR = (axisSize: number): number => 2 * (axisSize + 4);
/** Padding yields (proportionally) before the content box drops below this. */
const MIN_CONTENT = { w: 120, h: 80 };
/** Rows the categorical mapping can carry (capabilities.json dataReductionAlgorithm.top.count). */
export const ROW_LIMIT = 30000;
/** The right-hand limit labels give way when they would take more than this share of the width. */
const GUTTER_SHARE = 0.28;
/** Clear space between an in-plot label's glyph line and the panel edge it sits above (> the
 *  largest mark radius that can sit on the edge: a high-contrast signal dot, 4.5 px). */
const LABEL_CLEAR = 5;
/** Above this many signals they are drawn as one path per kind (tests/timing.py shifted case). */
const DENSE_SIGNALS = 2000;
/** Show Background off: the baseline band's fill opacity (a tint, never a solid block). */
const BARE_BAND_OPACITY = 0.45;
// Fix round 10, item 3: a pointer within a drawn marker's reach (the largest, high contrast's signal
// marker, 4.5 plus its 1.5 stroke halved, rounded up) names that point, in drawing pixels.
// Fix round 11, item 5: the fallback reaches a point's own visible footprint (Geometry.hitR) plus
// one screen pixel of event rounding; no universal radius.

interface Colours {
    theme: Theme;
    surface: string;
    text: string;
    muted: string;
    /** Axis label TEXT. Desk round 16: under a forced mode an explicit label colour goes through forcedInk. */
    axis: string;
    /** The axis colour as chrome (the hover guide line): forcedChrome under a forced mode; = axis in Auto. */
    axisLine: string;
    /** The title ink (HTML and SVG title), same plain-text rule as the axis labels. */
    title: string;
    series: string;
    signal: string;
    limit: string;
    centre: string;
    band: string;
    track: string;
    hc: boolean;
    hcFg: string;
    /** Signal and band colours as TEXT (header, run label, phase numbers): >= 4.5:1 on the surface
     *  unless the colour is the report's own and kept verbatim (Auto). */
    signalText: string;
    /** Fix round 7: the flagged data-label ink, >= 4.5:1 on the surface AND on the baseline tint a
     *  label can sit on (a default signal text read 4.41:1 on the light tint); same keep rule. */
    labelSignal: string;
    bandText: string;
    /** The band colour as B's limit lines (drawn look): >= 3:1 on the surface, same keep rule. */
    bandLine: string;
    /** Show Background off: no fill; ink and chrome derive from the page behind (host palette). */
    bare: boolean;
    /** Baseline band fill and its opacity (on the bare page a solid chrome tint >= 1.3:1). */
    baseFill: string;
    baseOpacity: number;
    seriesFilter: string;
    signalFilter: string;
}

interface Geometry {
    style: ChartStyle;
    box: { x: number; y: number; w: number; h: number };
    plot: { x: number; y: number; w: number; h: number };
    /** C only: the moving-range panel (h 0 elsewhere). */
    mrPanel: { y: number; h: number };
    xs: number[];
    ys: (number | null)[];
    /** Fix round 11, item 3: I-MR only, each moving range's bar top (null: no bar). */
    mrYs: (number | null)[];
    /** Fix round 11, item 5: each point's visible footprint radius in drawing px (marker radius plus
     *  half its stroke; with no marker, half the line's width). */
    hitR: number[];
    /** Fix round 13, item 6: 1 for a point drawn in the signal layer (painted over the others). */
    layer: number[];
    /** Fix round 14, C1: the point paints a disc (a signal marker, a point marker or an isolated
     *  point); with none, only the line passes through it and hover goes to the nearest point. */
    painted: boolean[];
}

// Every SVG coordinate passes a finiteness guard (fix round 4, items 1 and 3): a NaN or Infinity
// is written as 0 and counted; the count lands on the svg as data-nonfinite (tests assert "0").
let nonFinite = 0;
const fin = (n: number) => { if (Number.isFinite(n)) return n; nonFinite++; return 0; };
const f2 = (n: number) => (Math.round(fin(n) * 100) / 100).toString();

function lightnessOf(hex: string): number {
    const h6 = hex.length === 4 ? "#" + hex[1] + hex[1] + hex[2] + hex[2] + hex[3] + hex[3] : hex;
    const v = [1, 3, 5].map(i => parseInt(h6.slice(i, i + 2), 16) / 255);
    return (Math.max(...v) + Math.min(...v)) / 2;
}

/** Hue kept, lightness moved (F4): the colour at HSL lightness `l` (0..1). */
function withLightness(hex: string, l: number): string {
    const h6 = hex.length === 4 ? "#" + hex[1] + hex[1] + hex[2] + hex[2] + hex[3] + hex[3] : hex;
    const r = parseInt(h6.slice(1, 3), 16) / 255, g = parseInt(h6.slice(3, 5), 16) / 255, b = parseInt(h6.slice(5, 7), 16) / 255;
    const mx = Math.max(r, g, b), mn = Math.min(r, g, b), l0 = (mx + mn) / 2, d = mx - mn;
    const sat = d === 0 ? 0 : d / (1 - Math.abs(2 * l0 - 1));
    let hue = 0;
    if (d !== 0) hue = mx === r ? ((g - b) / d + 6) % 6 : mx === g ? (b - r) / d + 2 : (r - g) / d + 4;
    const C = (1 - Math.abs(2 * l - 1)) * sat, X = C * (1 - Math.abs((hue % 2) - 1)), m = l - C / 2;
    const [r1, g1, b1] = hue < 1 ? [C, X, 0] : hue < 2 ? [X, C, 0] : hue < 3 ? [0, C, X] : hue < 4 ? [0, X, C] : hue < 5 ? [X, 0, C] : [C, 0, X];
    const to = (v: number) => Math.round(Math.max(0, Math.min(1, v + m)) * 255).toString(16).padStart(2, "0");
    return "#" + to(r1) + to(g1) + to(b1);
}

function svgEl<K extends keyof SVGElementTagNameMap>(tag: K, parent: Element | null, attrs: Record<string, string | number> = {}): SVGElementTagNameMap[K] {
    const e = document.createElementNS(SVG_NS, tag);
    for (const k of Object.keys(attrs)) { const v = attrs[k]; e.setAttribute(k, String(typeof v === "number" ? fin(v) : v)); }
    if (parent) parent.appendChild(e);
    return e;
}

export class Visual implements IVisual {
    private host: IVisualHost & { allowInteractions?: boolean };
    private target: HTMLElement;
    private root: HTMLDivElement;
    private live: HTMLDivElement | null = null;
    private events: IVisualEventService;
    private selectionManager: ISelectionManager;
    private tooltipService: ITooltipService;
    private loc: ILocalizationManager;
    private fss: FormattingSettingsService;
    private licenseGate: LicenseGate;
    private settings: VisualFormattingSettingsModel = new VisualFormattingSettingsModel();
    private lastOptions: VisualUpdateOptions | null = null;
    private destroyed = false;
    private measureCtx: CanvasRenderingContext2D | null = null;

    // Per-render state used by interactions.
    private parsed: ParseOut | null = null;
    private model: Model | null = null;
    private axisCol: DataViewCategoryColumn | null = null;
    private ids = new Map<number, ISelectionId>();
    private tipFor: (i: number) => VisualTooltipDataItem[] = () => [];
    private describe: (i: number) => string = () => "";
    private geom: Geometry | null = null;
    private colours: Colours | null = null;
    private svg: SVGSVGElement | null = null;
    // Fix round 8 (owner): below the minimum drawing the chart is scaled down to fit; 1 otherwise.
    private drawScale = 1;
    /** I-MR drawn as the individuals chart alone: the card is too short for both panes (Desktop fix round 1, item 3). */
    private mrHidden = false;
    private hadFocus = false;
    private keptCursor = -1;
    private selectionLayer: SVGGElement | null = null;
    private hoverLayer: SVGGElement | null = null;
    private cursor = -1;
    /** Fix round 10, item 2: the last key on the drawing asked for the menu (Shift+F10, ContextMenu). */
    private kbMenu = false;
    private onContextMenu: ((e: MouseEvent) => void) | null = null;
    private ptr: { x: number; y: number } | null = null;
    /** The noun headers and notices use for one plotted row ({unit} / {units} in the strings). */
    private unit: Unit = "points";

    constructor(options: VisualConstructorOptions) {
        // NO FREE TIER: an unlicensed user gets the whole visual blocked (shared gate, fails open).
        // The check is async, so re-run the last update once it resolves.
        this.licenseGate = new LicenseGate(options.host, () => {
            if (this.lastOptions) this.update(this.lastOptions);
        });
        this.host = options.host;
        this.target = options.element;
        // 1180.2.5: the root fills the element edge to edge; nothing pads the target.
        this.target.style.margin = "0";
        this.target.style.padding = "0";
        this.target.style.overflow = "hidden";
        this.events = options.host.eventService;
        this.selectionManager = this.host.createSelectionManager();
        this.tooltipService = options.host.tooltipService;
        this.loc = this.host.createLocalizationManager();
        this.fss = new FormattingSettingsService(this.loc);

        this.root = document.createElement("div");
        this.root.className = "cc-root";
        this.target.appendChild(this.root);

        // 1180.2.5: ONE contextmenu listener on options.element. Over the plot the nearest point's
        // menu opens (data point identity); everywhere else the empty-space menu.
        // Fix round 4, item 8: the handler is kept so destroy() can remove it; options.element
        // outlives the visual, and a re-created visual on it must not inherit a second menu.
        this.onContextMenu = (e: MouseEvent) => {
            if (this.host.allowInteractions !== false) {
                // Fix round 10, item 2: Shift+F10 / the ContextMenu key on a focused point opens that
                // point's menu (the row Enter selects), anchored at the point.
                const kb = this.kbMenu ? this.keyboardMenu() : null;
                if (kb) this.selectionManager.showContextMenu(kb.id, { x: kb.x, y: kb.y });
                // No keyboard cursor: the keyboard asked for the visual's own (empty-space) menu.
                else if (this.kbMenu) this.selectionManager.showContextMenu({} as ISelectionId, { x: e.clientX, y: e.clientY });
                else {
                    const id = this.idFromEvent(e);
                    this.selectionManager.showContextMenu(id ?? ({} as ISelectionId), { x: e.clientX, y: e.clientY });
                }
            }
            this.kbMenu = false;
            e.preventDefault();
        };
        this.target.addEventListener("contextmenu", this.onContextMenu);
        // A pointer press ends any pending keyboard menu request: a mouse menu is never taken for one.
        this.root.addEventListener("pointerdown", (e: PointerEvent) => { this.kbMenu = false; this.ptr = { x: e.clientX, y: e.clientY }; });
        // Fix round 11, item 3: pointer events carry the fractional position that mouse events floor
        // to whole pixels; the pick uses it when it lies in the event's pixel (precise()).
        this.root.addEventListener("pointermove", (e: PointerEvent) => { this.ptr = { x: e.clientX, y: e.clientY }; });
        this.root.addEventListener("click", () => {
            if (this.host.allowInteractions !== false) this.selectionManager.clear().then(() => this.applySelection());
        });
        // A selection restored by the host (a bookmark) redraws from the ids the host hands over.
        this.selectionManager.registerOnSelectCallback((ids: ISelectionId[]) => this.applySelection(ids));
    }

    // ─── Strings ────────────────────────────────────────────────────────────────────────────

    /** A count with its noun, singular for one (item 8): "1 value", "12 values". */
    private n(k: number, one: string, many: string): string {
        return k === 1 ? this.t(one) : this.t(many, k);
    }

    /** A count or index as text: the shared formatter with no format string (digits, no grouping). */
    private num(k: number, format: string | null = null): string {
        return formatModelNumber(k, format, this.host?.locale || "en-US");
    }

    private t(key: string, ...args: (string | number)[]): string {
        let s = this.loc.getDisplayName(key) || key;
        // Fix round 15, C5: a number in a message (counts, phase numbers) prints through the shared formatter.
        args.forEach((a, i) => { s = s.split(`{${i}}`).join(typeof a === "number" ? this.num(a) : a); });
        if (s.includes("{unit")) {
            s = s.split("{units}").join(this.loc.getDisplayName("Unit_Many_" + this.unit) || this.unit)
                .split("{unit}").join(this.loc.getDisplayName("Unit_One_" + this.unit) || this.unit);
        }
        return s;
    }

    // ─── Lifecycle ──────────────────────────────────────────────────────────────────────────

    public update(options: VisualUpdateOptions): void {
        if (this.destroyed) return;
        this.events.renderingStarted(options);
        this.lastOptions = options;
        if (this.licenseGate.blockedThisFrame(options.dataViews)) {
            this.target.style.display = "none";
            this.events.renderingFinished(options); // a blocked frame still finishes
            return;
        }
        this.target.style.display = "";
        try {
            const dv: DataView | undefined = options.dataViews?.[0];
            this.settings = this.fss.populateFormattingSettingsModel(VisualFormattingSettingsModel, dv ?? ({ metadata: { columns: [] } } as unknown as DataView));
            this.settings.resetUnknownEnums();
            this.tooltipService.hide({ isTouchEvent: false, immediately: true });
            nonFinite = 0;
            this.render(dv, options.viewport.width, options.viewport.height);
            const svgOut = this.root.querySelector("svg.cc-svg");
            if (svgOut) svgOut.setAttribute("data-nonfinite", String(nonFinite));
            this.events.renderingFinished(options);
        } catch (e) {
            this.events.renderingFailed(options, String(e));
        }
    }

    public getFormattingModel(): powerbi.visuals.FormattingModel {
        const ch = this.settings.chart;
        const loc = (list: { value: string; displayName: string; key: string }[]) =>
            list.map(i => ({ value: i.value, displayName: this.loc.getDisplayName(i.key) || i.displayName }));
        const styleValue = String(ch.style.value?.value ?? "held");
        const floorValue = String(ch.lowerFloor.value?.value ?? "auto");
        ch.style.items = loc(STYLE_ITEMS);
        ch.style.value = ch.style.items.find(i => i.value === styleValue) ?? ch.style.items[0];
        ch.lowerFloor.items = loc(FLOOR_ITEMS);
        ch.lowerFloor.value = ch.lowerFloor.items.find(i => i.value === floorValue) ?? ch.lowerFloor.items[0];
        // TextInput has no placeholderKey in formattingmodel 6: localise it here.
        ch.baselinePhase.placeholder = this.t("Chart_BaselinePhase_Placeholder");
        this.settings.codexTheme.reveal();
        return this.fss.buildFormattingModel(this.settings);
    }

    public destroy(): void {
        // Drop the in-flight licence check FIRST: its redraw callback replays update().
        this.licenseGate.dispose();
        this.destroyed = true;
        this.tooltipService?.hide({ isTouchEvent: false, immediately: true });
        if (this.onContextMenu) this.target.removeEventListener("contextmenu", this.onContextMenu);
        this.onContextMenu = null;
        while (this.root && this.root.firstChild) this.root.removeChild(this.root.firstChild);
        if (this.root && this.root.parentNode) this.root.parentNode.removeChild(this.root);
        this.root = null;
        this.svg = null;
        this.geom = null;
        this.parsed = null;
        this.model = null;
        this.live = null;
        this.ids.clear();
    }

    // ─── Measurement ────────────────────────────────────────────────────────────────────────

    private measurer(font: string): (s: string) => number {
        if (!this.measureCtx) {
            const c = document.createElement("canvas");
            this.measureCtx = c.getContext ? c.getContext("2d") : null;
        }
        const ctx = this.measureCtx;
        const size = parseFloat((/(\d+(?:\.\d+)?)px/.exec(font) || ["", "11"])[1]);
        const cache = new Map<string, number>();
        return (s: string) => {
            let w = cache.get(s);
            if (w !== undefined) return w;
            if (ctx) { ctx.font = font; w = ctx.measureText(s).width; } else w = s.length * size * 0.56;
            if (!Number.isFinite(w)) w = s.length * size * 0.56;
            cache.set(s, w);
            return w;
        };
    }

    // ─── Theme ──────────────────────────────────────────────────────────────────────────────

    private resolveColours(): { c: Colours; codex: ResolvedCodexTheme; paint: string } {
        const palette = this.host.colorPalette as powerbi.extensibility.ISandboxExtendedColorPalette;
        const hc = !!palette.isHighContrast;
        const hcFg = hc ? palette.foreground.value : "";
        const hcBg = hc ? palette.background.value : "";
        const hcLink = hc ? ((palette as unknown as { hyperlink?: { value: string } }).hyperlink?.value || hcFg) : "";
        const bg = this.settings.background;
        const show = !!bg.show.value;
        const bgHex = bg.backgroundColor.value?.value || "#ffffff";
        const bgTr = show ? (bg.transparency.value ?? 0) : 100;
        const behind = palette.background?.value || "#ffffff";
        const autoSurface = hc ? hcBg : compositeOver(bgHex, bgTr, behind);
        const codex = resolveCodexTheme(this.settings.codexTheme, {
            hcActive: hc, autoTheme: surfaceTone(autoSurface), autoBgHex: bgHex, autoTransparencyPct: bgTr, behindHex: behind,
        });
        if (!show) { codex.transparencyPct = 100; codex.surfaceHex = compositeOver(codex.bgHex, 100, behind); }
        const surface = hc ? hcBg : codex.surfaceHex;
        const paint = hc ? hcBg : toRgba(codex.bgHex, codex.transparencyPct);
        const theme = codex.theme;
        // Show Background off (AMENDMENT 2026-11-17): no Codex surface or fill is painted, so ink and
        // chrome sit on the bare page and derive from the host palette background/foreground the
        // way Automatic does, in EVERY mode; a forced mode keeps only its accent and mark colours.
        const bare = !hc && !show;
        const inkTheme: Theme = bare ? surfaceTone(behind) : theme;
        const tok = surfaceTokens(inkTheme);
        const hostFg = palette.foreground?.value || tok.text;
        const readable = (ink: string, fallback: string) => contrastRatio(ink, surface) >= 4.5 ? ink : fallback;
        const text = bare ? readable(tok.text, hostFg) : tok.text;
        const muted = bare ? readable(tok.muted, text) : tok.muted;
        // Chrome on the bare page: the token when it separates from the page (>= 1.3:1), else the
        // page mixed toward the ink until it does.
        const chromeFor = (want: number, from: string): string => {
            if (contrastRatio(from, surface) >= want) return from;
            for (let t = 0.04; t <= 1; t += 0.02) { const m = mix(surface, text, t); if (contrastRatio(m, surface) >= want) return m; }
            return text;
        };
        const track = bare ? chromeFor(1.45, tok.track) : tok.track;
        // Bare page baseline band (fix round 3, item 4): a translucent tint, as normal light mode
        // draws it, so the gridlines show through. The tint moves from the page toward the ink until
        // the band composited over the page reaches 1.10:1 (normal light mode: 1.11:1; B's phase
        // bands 1.13:1); a solid 1.34:1 band hid the gridlines.
        let bareBand = text;
        for (let t = 0.02; t <= 1; t += 0.01) {
            const m = mix(surface, text, t);
            if (contrastRatio(mix(surface, m, BARE_BAND_OPACITY), surface) >= 1.10) { bareBand = m; break; }
        }
        // A default takes the theme token. Fix round 13, item 3 (owner rule, review 12 L4: Mode Dark
        // replaced series #123456 with #00d9ff): a colour set explicitly (format pane or fx rule, hex
        // or name) is drawn verbatim in every mode; a forced mode replaces defaults only.
        const pick = (user: string | undefined, def: string, token: string) => {
            const u = (user || def).trim();
            return u.toLowerCase() === def.toLowerCase() ? token : u;
        };
        const s = this.settings;
        // Bare page (F4): a mark colour that is not the report's own kept colour reads >= 3:1 on
        // the page: same hue, lightness moved away from the page (darker on a light page).
        const onPage = (col: string, user: string | undefined, def: string, want = 3): string => {
            if (!bare || hc || !/^#[0-9a-f]{3}([0-9a-f]{3})?$/i.test(col)) return col;
            const own = (user || def).trim().toLowerCase() !== def.toLowerCase();
            if (own || contrastRatio(col, surface) >= want) return col;
            const step = surfaceTone(surface) === "light" ? -0.01 : 0.01;
            for (let l = lightnessOf(col) + step; l >= 0 && l <= 1; l += step) {
                const m = withLightness(col, l);
                if (contrastRatio(m, surface) >= want) return m;
            }
            return text;
        };
        const seriesBase = pick(s.lines.seriesColor.value?.value, DEFAULTS.seriesColor, accentToken(theme));
        const series = onPage(neonColorFor(seriesBase, codex), s.lines.seriesColor.value?.value, DEFAULTS.seriesColor);
        const signal = onPage(pick(s.signals.signalColor.value?.value, DEFAULTS.signalColor, bandColor("warning", theme)), s.signals.signalColor.value?.value, DEFAULTS.signalColor);
        const band = onPage(pick(s.lines.bandColor.value?.value, DEFAULTS.bandColor, accentToken(theme)), s.lines.bandColor.value?.value, DEFAULTS.bandColor);
        // A mark colour used as text: kept verbatim when it is the report's own (every mode, fix
        // round 13); a default is toned toward the ink until it reads 4.5:1.
        // Desk round 16 (owner rule 2026-11-23): under Codex Theme Mode Dark or Light every TEXT paint,
        // an author's explicit colour included, is guarded at 4.5:1 against the surface it sits on;
        // Auto (and high contrast) unchanged. Marks keep the colour as set.
        const forced = !hc && codex.mode !== "auto";
        // Plain text (title, axis labels) under a forced mode: the ONE place that decides it. Pending
        // owner question (a hued plain text, e.g. an orange title that fails 4.5:1: keep its hue or
        // flip?): until answered it flips via the shared forcedInk. To keep the hue instead, change
        // the return to `keepName(css, hueKeptInk(hex, forcedInk(hex, modeDefault, codex, false, surface), surface))`.
        const plainTextInk = (css: string, modeDefault: string): string => {
            const hex = cssHex(css);
            return keepName(css, forcedInk(hex, modeDefault, codex, false, surface));
        };
        // A mark colour used as text under a forced mode: hue kept (lightened on a dark surface,
        // darkened on a light one) until it reads `want`:1 on `on`; the mark itself is untouched.
        const markTextInk = (css: string, on: string, want = 4.5): string => {
            const hex = cssHex(css);
            return keepName(css, hueKeptInk(hex, forcedInk(hex, text, codex, false, on), on, want));
        };
        const textOf = (col: string, user: string | undefined, def: string, want = 4.5): string => {
            const own = (user || def).trim().toLowerCase() !== def.toLowerCase();
            if (own && forced) return markTextInk(col, surface, want);
            if (own || !/^#[0-9a-f]{3}([0-9a-f]{3})?$/i.test(col)) return col;
            if (contrastRatio(col, surface) >= want) return col;
            for (let t = 0.05; t <= 1; t += 0.05) { const m = mix(col, text, t); if (contrastRatio(m, surface) >= want) return m; }
            return text;
        };
        // Fix round 7: data labels sit on the surface or on the baseline tint (the band composited
        // over the surface), so their flagged ink must read >= 4.5:1 on both.
        const baseFill = hc ? "none" : bare ? bareBand : tok.track;
        const baseOpacity = bare ? BARE_BAND_OPACITY : (inkTheme === "dark" ? 0.55 : 0.45);
        const tint = hc ? surface : mix(surface, baseFill, baseOpacity);
        const readsOn = (col: string) => contrastRatio(col, surface) >= 4.5 && contrastRatio(col, tint) >= 4.5;
        const labelInk = (col: string, user: string | undefined, def: string): string => {
            const base = textOf(col, user, def);
            const own = (user || def).trim().toLowerCase() !== def.toLowerCase();
            // Desk round 16: a forced mode guards the explicit label ink on the surface AND the tint.
            if (own && forced) {
                if (readsOn(cssHex(base))) return base;
                const k = markTextInk(base, tint);
                return readsOn(cssHex(k)) ? k : text;
            }
            if (own || !/^#[0-9a-f]{3}([0-9a-f]{3})?$/i.test(base) || readsOn(base)) return base;
            for (let t = 0.05; t <= 1; t += 0.05) { const m = mix(base, text, t); if (readsOn(m)) return m; }
            return text;
        };
        const axisPick = pick(s.axes.axisColor.value?.value, DEFAULTS.axisColor, muted);
        const axisOwn = (s.axes.axisColor.value?.value || DEFAULTS.axisColor).trim().toLowerCase() !== DEFAULTS.axisColor.toLowerCase();
        const bandOwn = (s.lines.bandColor.value?.value || DEFAULTS.bandColor).trim().toLowerCase() !== DEFAULTS.bandColor.toLowerCase();
        const titleUser = (s.titleSettings.titleColor.value?.value || TITLE_DEFAULT).toLowerCase();
        const c: Colours = {
            theme, surface, hc, hcFg,
            text: hc ? hcFg : text,
            muted: hc ? hcFg : muted,
            axis: hc ? hcFg : forced && axisOwn ? plainTextInk(axisPick, muted) : axisPick,
            axisLine: hc ? hcFg : forced && axisOwn ? keepName(axisPick, forcedChrome(cssHex(axisPick), muted, codex, false)) : axisPick,
            title: hc ? hcFg : titleUser === TITLE_DEFAULT ? text : forced ? plainTextInk(titleUser, text) : titleUser,
            series: hc ? hcFg : series,
            signal: hc ? hcLink : signal,
            limit: hc ? hcFg : pick(s.lines.limitColor.value?.value, DEFAULTS.limitColor, text),
            centre: hc ? hcFg : pick(s.lines.centreColor.value?.value, DEFAULTS.centreColor, muted),
            band: hc ? hcFg : band,
            signalText: hc ? hcLink : textOf(signal, s.signals.signalColor.value?.value, DEFAULTS.signalColor),
            labelSignal: hc ? hcLink : labelInk(signal, s.signals.signalColor.value?.value, DEFAULTS.signalColor),
            bandText: hc ? hcFg : textOf(band, s.lines.bandColor.value?.value, DEFAULTS.bandColor),
            // B's limit lines are a mark: an explicit band colour stays as set in every mode.
            bandLine: hc ? hcFg : bandOwn ? band : textOf(band, s.lines.bandColor.value?.value, DEFAULTS.bandColor, 3),
            track: hc ? hcFg : track,
            bare,
            baseFill,
            baseOpacity,
            seriesFilter: hc ? "none" : neonFilter(series, codex.glow),
            signalFilter: hc ? "none" : neonFilter(signal, codex.glow),
        };
        return { c, codex, paint };
    }

    // ─── Render ─────────────────────────────────────────────────────────────────────────────

    private clear(): void {
        while (this.root.firstChild) this.root.removeChild(this.root.firstChild);
        this.svg = null; this.geom = null; this.selectionLayer = null; this.hoverLayer = null; this.live = null;
        this.ids.clear();
        this.model = null;
    }

    private padding(vw: number, vh: number): { t: number; r: number; b: number; l: number } {
        const p = this.settings.contentPadding;
        const side = (v: number | undefined, d: number) => (typeof v === "number" && Number.isFinite(v)) ? Math.max(0, Math.min(PADDING_MAX, v)) : d;
        let t = side(p.top.value, PADDING_DEFAULTS.top), r = side(p.right.value, PADDING_DEFAULTS.right);
        let b = side(p.bottom.value, PADDING_DEFAULTS.bottom), l = side(p.left.value, PADDING_DEFAULTS.left);
        // Starvation rule: padding yields proportionally before the content box drops below MIN_CONTENT.
        const roomW = Math.max(0, vw - MIN_CONTENT.w), roomH = Math.max(0, vh - MIN_CONTENT.h);
        if (l + r > roomW) { const k = (l + r) > 0 ? roomW / (l + r) : 0; l *= k; r *= k; }
        if (t + b > roomH) { const k = (t + b) > 0 ? roomH / (t + b) : 0; t *= k; b *= k; }
        return { t, r, b, l };
    }

    private clampInt(v: unknown, def: number, lo: number, hi: number): number {
        const n = typeof v === "number" && Number.isFinite(v) ? Math.floor(v) : def;
        return Math.max(lo, Math.min(hi, n));
    }

    private render(dv: DataView | undefined, vw: number, vh: number): void {
        this.hadFocus = !!this.svg && document.activeElement === this.svg;
        this.keptCursor = this.cursor;
        this.clear();
        this.unit = "points";
        const { c, paint } = this.resolveColours();
        this.colours = c;
        // 1180.2.5 + Background: the root carries the fill edge to edge.
        this.root.style.background = paint;
        this.root.style.color = c.text;

        const cat = dv?.categorical;
        const axisCol = cat?.categories?.find(k => k.source.roles?.["axis"]) ?? null;
        const vals = (cat?.values ?? []) as DataViewValueColumn[];
        const byRole = (role: string): DataViewValueColumn | undefined => vals.find(v => v.source.roles?.[role]);
        const valueCol = byRole("values"), phaseCol = byRole("phase");
        const tipCols = vals.filter(v => v.source.roles?.["tooltips"]);
        this.axisCol = axisCol;

        // Setup states: each names exactly the field still missing.
        if (!axisCol && !valueCol) return this.renderSetup(c, this.t("Setup_NoFields"), this.t("Setup_NoFields_Short"), vw, vh);
        if (!valueCol) return this.renderSetup(c, this.t("Setup_NeedValues", axisCol.source.displayName), this.t("Setup_NeedValues_Short"), vw, vh);
        if (!axisCol) return this.renderSetup(c, this.t("Setup_NeedAxis", valueCol.source.displayName), this.t("Setup_NeedAxis_Short"), vw, vh);

        // Dynamic format strings arrive per value in objects[row].general.formatString. Static
        // formats can be stored on the source column's general object rather than its legacy
        // .format property. Desktop may repeat the metadata separately, so only fall back to the
        // uniquely identified select column, never another field with the same display name.
        const readFormat = (f: unknown): string | undefined => typeof f === "string" && f.trim() !== "" ? f : undefined;
        const objectFormat = (o: unknown): string | undefined =>
            readFormat((o as { general?: { formatString?: unknown } } | undefined)?.general?.formatString);
        const sourceFormat = (source: DataViewValueColumn["source"]): string | undefined => {
            const own = objectFormat(source.objects) ?? readFormat(source.format);
            if (own) return own;
            const matches = (dv?.metadata?.columns ?? []).filter(candidate =>
                candidate !== source
                && (source.queryName || source.index !== undefined)
                && (!source.queryName || candidate.queryName === source.queryName)
                && (source.index === undefined || candidate.index === source.index));
            return matches.length === 1
                ? objectFormat(matches[0].objects) ?? readFormat(matches[0].format)
                : undefined;
        };
        const rowFormat = (v: DataViewValueColumn, row: number): string | undefined =>
            objectFormat(v.objects?.[row]) ?? sourceFormat(v.source);
        const colFormat = (v: DataViewValueColumn): string | undefined => {
            // One format governs the series/limits; keep the existing first explicit row rule.
            const objs = v.objects;
            if (objs) for (let r = 0; r < objs.length; r++) {
                const f = objectFormat(objs[r]);
                if (f) return f;
            }
            return sourceFormat(v.source);
        };
        const col = (v: DataViewValueColumn | undefined): ColumnIn | undefined => v ? { values: v.values as unknown[], displayName: v.source.displayName, format: colFormat(v) } : undefined;
        const parsed = parsePoints(
            { values: axisCol.values as unknown[], displayName: axisCol.source.displayName, format: axisCol.source.format, isDate: !!axisCol.source.type?.dateTime },
            col(valueCol), col(phaseCol));
        this.parsed = parsed;
        if (parsed.points.length === 0) return this.renderSetup(c, this.t("Setup_NoRows"), this.t("Setup_NoRows_Short"), vw, vh);
        if (parsed.numericCount === 0) return this.renderSetup(c, this.t("Setup_NoNumbers", valueCol.source.displayName), this.t("Setup_NoNumbers_Short"), vw, vh);
        const times = parsed.dateAxis ? parsed.points.map(p => p.t as number) : [];
        const grain: Grain = parsed.dateAxis ? detectGrain(times) : "day";
        this.unit = unitOf(times, parsed.dateAxis, grain);

        const s = this.settings;
        const style = s.chartStyle();
        const firm = this.clampInt(s.chart.firmPoints.value, DEFAULTS.firmPoints, LIMITS.firmPoints.min, LIMITS.firmPoints.max);
        const baselineCount = this.clampInt(s.chart.baselinePoints.value, DEFAULTS.baselinePoints, LIMITS.baselinePoints.min, LIMITS.baselinePoints.max);
        const rules = {
            run: !!s.signals.ruleRun.value,
            runLength: this.clampInt(s.signals.runLength.value, DEFAULTS.runLength, LIMITS.runLength.min, LIMITS.runLength.max),
            twoOfThree: !!s.signals.ruleTwoOfThree.value,
            fourOfFive: !!s.signals.ruleFourOfFive.value,
        };
        const pts = parsed.points;
        const sv = Number(s.chart.sigma.value);
        const sigmaK = Number.isFinite(sv) ? Math.max(LIMITS.sigma.min, Math.min(LIMITS.sigma.max, sv)) : DEFAULTS.sigma;
        const model = buildModel(pts, {
            mode: style === "phases" ? "phases" : "held", hasPhase: parsed.hasPhase,
            baselineName: String(s.chart.baselinePhase.value || ""), baselineCount, floor: s.floorMode(), firm, rules, sigma: sigmaK,
        });
        this.model = model;

        // Notices (footer), in a fixed order.
        const notices: string[] = [];
        if ((axisCol.values?.length ?? 0) >= ROW_LIMIT || dv?.metadata?.segment) notices.push(this.t("Notice_Truncated", this.num(ROW_LIMIT, "#,0")));
        const count = (n: number, one: string, many: string) => { if (n === 1) notices.push(this.t(one)); else if (n > 1) notices.push(this.t(many, n)); };
        count(parsed.blankAxisRows, "Notice_BlankDates_One", "Notice_BlankDates_Many");
        count(parsed.blankValues, "Notice_Blank_One", "Notice_Blank_Many");
        count(parsed.textValues, "Notice_Text_One", "Notice_Text_Many");
        count(parsed.nonFiniteValues, "Notice_NonFinite_One", "Notice_NonFinite_Many");
        if (phaseCol && !parsed.hasPhase) notices.push(style === "phases" ? this.t("Notice_PhaseEmpty_Phases") : this.t("Notice_PhaseEmpty_Held", baselineCount));
        else if (!phaseCol && style === "phases") notices.push(this.t("Notice_AddPhase"));
        // Direction (L2): rows before the first named phase join the FIRST phase; the rest join the one before them.
        count(parsed.blankPhaseLeading, "Notice_BlankPhaseLead_One", "Notice_BlankPhaseLead_Many");
        count(parsed.blankPhaseRows - parsed.blankPhaseLeading, "Notice_BlankPhase_One", "Notice_BlankPhase_Many");
        if (model.baseline?.nameMissing) notices.push(this.t("Notice_BaselineMissing", String(s.chart.baselinePhase.value || "").trim()));
        // Fix round 4, item 1: limits beyond Number's range are disclosed, never drawn or judged.
        if (model.held && model.held.unrepresentable) notices.push(this.t("Notice_LimitsTooLarge"));
        else if (model.held && model.held.flat) notices.push(this.t("Notice_BaselineFlat"));
        else if (model.held && model.held.status === "none") notices.push(this.t("Notice_BaselineShort", this.n(model.held.n, "Count_Values_One", "Count_Values_Many"), this.n(model.held.nRanges, "Count_Ranges_One", "Count_Ranges_Many"), MIN_VALUES, MIN_RANGES));
        const hugePhases = model.phases.filter(p => p.limits.unrepresentable).map(p => p.seg.index + 1);
        if (hugePhases.length === 1) notices.push(this.t("Notice_PhaseTooLarge_One", hugePhases[0]));
        else if (hugePhases.length > 1) notices.push(this.t("Notice_PhaseTooLarge_Many", hugePhases.map(k => this.num(k)).join(", ")));
        const shortPhases = model.phases.filter(p => p.limits.status === "none" && !p.limits.flat && !p.limits.unrepresentable).map(p => p.seg.index + 1);
        if (shortPhases.length === 1) notices.push(this.t("Notice_PhaseShort_One", shortPhases[0], MIN_VALUES));
        else if (shortPhases.length > 1) notices.push(this.t("Notice_PhaseShort_Many", shortPhases.map(k => this.num(k)).join(", "), MIN_VALUES));
        const flatPhases = model.phases.filter(p => p.limits.flat).map(p => p.seg.index + 1);
        if (flatPhases.length === 1) notices.push(this.t("Notice_PhaseFlat_One", flatPhases[0]));
        else if (flatPhases.length > 1) notices.push(this.t("Notice_PhaseFlat_Many", flatPhases.map(k => this.num(k)).join(", ")));

        // Formatting.
        const locale = this.host.locale || "en-US";
        const fmtAxisLong = (p: Point): string => {
            if (parsed.dateAxis) return dateLabelLong(p.t as number, grain, locale);
            const raw = p.axisRaw;
            if (raw === null || raw === undefined || (typeof raw === "string" && raw.trim() === "")) return this.t("Blank_Category");
            if (typeof raw === "number") return formatModelNumber(raw, formatFor(parseFormat(sourceFormat(axisCol.source), locale)), locale);
            if (raw instanceof Date) return dateLabelLong(raw.getTime(), "day", locale);
            return String(raw);
        };
        // Beyond 15 significant digits a fixed-point number is digits nobody can read (8e307 would
        // print 308 of them): such readings, ticks and limits use significant digits (item 1, round 4).
        const BIG = 1e15;
        const sigDigitsOf = (v: number) => { const full = Number(v.toPrecision(15)); for (let sd = 3; sd < 15; sd++) if (Number(v.toPrecision(sd)) === full) return sd; return 15; };
        // Fix round 15, C5 (owner ruling 2026-11-21): every number prints through the shared
        // formatModelNumber; src/formatTokens.ts only derives the format string it is given (the
        // model's own, or the model's with another number of decimals, significant digits, or the
        // axis unit's suffix as a literal). Read for the report locale (Currency names its symbol).
        const VF = parseFormat(colFormat(valueCol) ?? s.axes.fallbackValueFormat(), locale);
        const vMult = multiplierOf(VF);
        const print = (v: number, o?: FormatOptions): string => formatModelNumber(v, formatFor(VF, o), locale);
        const fmtValue = (v: number) => Math.abs(v) * vMult >= BIG ? print(v, { sig: sigDigitsOf(v) }) : print(v);
        const fd = fractionOf(VF);
        // Limits, means and moving ranges (F1, revised in round 5 item 1): the measure's own
        // decimals, then more until, within each set of limits, no two distinct values read the
        // same and no non-zero value reads zero.
        // Near zero (fix round 3, item 3): a value under 1e-9 x its set's largest magnitude is an
        // exact zero (float residue of a mean that cancels); decimals are sized to the set's spread,
        // never pushed to the cap by such a residue; when 10 decimals would still read zero or two
        // limits alike, the limits use significant digits (scientific) instead.
        // Item 7 (fix round 3): every limit uses the measure's format string (currency symbol
        // included) in the value axis's unit (millions / billions / trillions with its suffix).
        // The axis sets the unit when it labels its ticks; limits format after that.
        let limUnit = 1, limUnitKey = "";
        let limMult = vMult;
        // The axis unit's suffix (B / M / T) is a literal after the number, inside the format's own
        // literals: "2.5B €" (fix round 15, C5 b: "{0}B" from the resources, quoted into the format).
        const unitText = () => limUnitKey ? this.t(limUnitKey, "{0}") : undefined;
        // Desktop fix round 1, item 1 (owner report 2026-11-22: `#,0,,"M"` read "1.58MM" on the axis):
        // in the axis unit a number prints through the shared formatModelNumberInUnits (tooltips,
        // accessible text) or formatModelNumberInUnitsCompact (text inside the chart: ticks, limit
        // labels, phase chips; owner rule 2026-11-22, "$8.15B", "$8B"), given the measure's format with
        // the decimals the visual chose and the axis divisor and suffix. The display unit is the only
        // unit: the format's own scaling commas and unit literals go (unitFmt, the same reading as the
        // shared printer's, so the number a text reads is taken back from the format it printed with).
        // The shared printer holds a currency value at 2 decimals under display units; where the
        // honesty rule needs another count for currency, the derived string prints it (unitFmt, the
        // decimals and the suffix as a literal), as before this round.
        const unitFmt = (): ModelFormat => limUnit > 1 ? withoutOwnUnits(VF, unitParts(unitText())[1]) : VF;
        const forcesTwo = new Map<ModelFormat, boolean>();
        // Does the shared printer hold this format at 2 decimals under display units (a currency section)?
        const holdsTwo = (UF: ModelFormat): boolean => {
            let h = forcesTwo.get(UF);
            if (h === undefined) { h = !/\d\.\d{3}(?!\d)/.test(formatModelNumberInUnits(1.2346, formatFor(UF, { decimals: 3 }), 1, "M", "en-US")); forcesTwo.set(UF, h); }
            return h;
        };
        const inUnits = (v: number, unit: number, key: string, dec: number, compact: boolean): string => {
            const tpl = key ? this.t(key, "{0}") : undefined;
            const [pre, post] = unitParts(tpl);
            const UF = unit > 1 ? withoutOwnUnits(VF, post) : VF;
            if (unit <= 1 || pre || hasExponent(UF) || (dec !== 2 && holdsTwo(UF))) return formatModelNumber(v / unit, formatFor(UF, { decimals: dec, unit: tpl }), locale);
            const f = formatFor(UF, { decimals: dec });
            return compact ? formatModelNumberInUnitsCompact(v, f, unit, post, locale) : formatModelNumberInUnits(v, f, unit, post, locale);
        };
        const fmtAt = (v: number, dec: number, compact = false): string => inUnits(v, limUnit, limUnitKey, dec, compact);
        // Significant digits keep the format's literals: "$1.23E-11", "1,23E-11 €" (item 4).
        const fmtSig = (v: number, sd: number): string => print(v, { sig: sd });
        // Fix round 5, item 1: limits, means and moving ranges print at the measure's OWN decimals
        // ("#,0.00 \€" -> "1,126.40 €", never "1,126.400 €"); more only where honesty needs them
        // (two distinct limits reading alike, a non-zero limit reading zero, a flagged reading
        // reading equal to its limit, a spread finer than the format). A General (unformatted)
        // measure declares no decimals: its limits keep one.
        // The named "General Number" declares no fixed decimals either (fix round 7, item 1).
        // Owner rule 2026-11-22 ("Currency should always be 2 decimal"): a currency value in the axis
        // unit (millions / billions / trillions) prints at least 2 decimals, as the shared
        // formatModelNumberInUnits does: "$#,0" reads "Mean $2.88B", never "Mean $3B".
        const currencyFmt = VF.named === "currency" || (VF.kind === "letter" && /^c/i.test(VF.raw)) || (VF.kind === "custom" && /[$¢-¥₠-⃏]/.test(VF.raw));
        const baseDec = (): number => VF.general || VF.named === "general number" ? 1 : currencyFmt && limUnit > 1 ? Math.max(2, fd.max) : fd.max;
        // Fix round 7, item 5: in a scientific format the decimals are the MANTISSA's, so the number
        // a limit reads is v to (dec + 1) significant digits (UCL 1006.44 at 2 reads "1.01E+03",
        // level with a flagged reading of 1010), and no non-zero value reads zero.
        const sciLim = VF.sci;
        const readsZero = (v: number, dec: number) => !sciLim && Math.round(Math.abs(v) * limMult * Math.pow(10, dec)) === 0;
        // Fix round 8, item 1: the number a string READS comes from the formatter itself
        // (shownDecimal: the same section, Intl rounding, scientific mantissa and % scale as the text),
        // as an exact decimal. A limit printed in the axis unit (millions, ...) reads x the unit.
        const unitPow = () => Math.round(Math.log10(limUnit));
        const shownAt = (v: number, o: FormatOptions, inUnit: boolean): Dec | null => {
            const d = shownDecimal(inUnit ? v / limUnit : v, inUnit ? unitFmt() : VF, o);
            return d && inUnit ? shiftDec(d, unitPow()) : d;
        };
        const limList: Limits[] = (style === "phases" ? model.phases.map(p => p.limits) : [model.held])
            .filter((L): L is Limits => !!L && L.status !== "none");
        const setVals = (L: Limits) => [L.mean, L.ucl, L.mrUcl].concat(L.floored ? [] : [L.lcl]);
        const epsOf = new Map<Limits, number>();
        let epsAll = 0;
        for (const L of limList) { const e = 1e-9 * Math.max(...setVals(L).map(Math.abs)); epsOf.set(L, e); epsAll = Math.max(epsAll, e); }
        // Fix round 7, item 5: a moving-range limit (and a moving range) is a sum of absolute
        // differences, never a cancellation residue, so it is never snapped to zero by the
        // individuals' magnitude (tiny ranges beside a 1e308 reading printed "UCL 0").
        const mrVals = new Set(limList.map(L => L.mrUcl));
        // Fix round 9, item 1: a limit is never snapped to zero past a reading flagged beyond it
        // (an LCL residue of 1e-12 printed "0.00" against a reading of 5e-13 flagged below it).
        const noSnap = new Set<number>();
        for (let i = 0; i < pts.length; i++) {
            const f = model.judged.flags[i], L = model.lim[i];
            if (!L || !f.beyond || pts[i].reading.state !== "ok") continue;
            const v = pts[i].reading.value as number;
            if (f.beyond === "above" ? !(v > 0) : !(v < 0)) noSnap.add(f.beyond === "above" ? L.ucl : L.lcl);
        }
        const snap = (v: number, L?: Limits | null, keep = false): number => keep || mrVals.has(v) || noSnap.has(v) ? v : Math.abs(v) < (L && epsOf.has(L) ? epsOf.get(L) as number : epsAll) ? 0 : v;
        const limSets: number[][] = limList.map(L => setVals(L).map(v => snap(v, L)));
        // Fix round 4, item 5: two limits within 1e-12 of each other (relative) differ by
        // floating-point noise (one ulp: 1.0099999999999998 vs 1.01), not by anything a reader can
        // act on. They are not escalated to 15 digits to look different: they print at the set's
        // precision and say "equal to display precision".
        const TIE = 1e-12;
        const tied = (a: number, b: number) => a !== b && Math.abs(a / 2 - b / 2) <= TIE / 2 * Math.max(Math.abs(a), Math.abs(b));
        const differ = (a: number, b: number) => a !== b && !tied(a, b);
        // Item 6 (fix round 3): limits of one kind in different phases are a set too, so two
        // distinct means (UCLs, LCLs, MR UCLs) in two phase chips never read alike.
        if (limList.length > 1) {
            limSets.push(limList.map(L => snap(L.mean, L)), limList.map(L => snap(L.ucl, L)), limList.map(L => snap(L.mrUcl, L)),
                limList.filter(L => !L.floored).map(L => snap(L.lcl, L)));
        }
        // The spread's first significant decimal: limits of +-0.001 need 3 whatever the format says.
        let spreadDec = 0, limExtra = 0, limSig = 0, limReady = false;
        // log10 of 2|UCL - mean| x limMult, overflow-safe (halves first: 2|a - b| = 4|a/2 - b/2|).
        const logSpread = (L: Limits) => Math.log10(Math.abs(L.ucl / 2 - L.mean / 2)) + Math.log10(4 * limMult);
        const spreadOf = () => limList.reduce((a, L) => {
            const lg = logSpread(L);
            return Number.isFinite(lg) ? Math.max(a, Math.ceil(-lg)) : a;
        }, 0);
        const decOf = (v: number, extra: number) => Math.max(baseDec(), spreadDec) + extra;
        const setOk = (vs: number[], extra: number) => {
            const seen = new Map<string, number>();
            for (const v of vs) {
                if (Math.abs(v) * limMult >= BIG) return false;
                const d = decOf(v, extra);
                if (d > 10) return false;
                const t = fmtAt(v, d);
                if (v !== 0 && readsZero(v, d)) return false;
                const prev = seen.get(t);
                if (prev !== undefined && differ(prev, v)) return false;
                seen.set(t, v);
            }
            return true;
        };
        // Every flagged reading (and moving range) lies strictly beyond its limit AS SHOWN at the
        // current precision (decimals or significant digits). Fix round 9, item 1: judged against
        // the number the printed limit reads (limShown), in both precision modes, moving ranges
        // included. Beyond is judged on the reading's shortest decimal (cmpNumberDec), the digits
        // the reading itself can print, so a clear limit always leaves the reading a string that
        // reads past it (at most 17 significant digits, where fmtFlagged's ladder ends).
        const flaggedClear = (): boolean => {
            // One shown value per limit (30,000 flagged readings share a handful of limits).
            const shownOf = new Map<Limits, { above: Dec | null; below: Dec | null; mr: Dec | null }>();
            for (let i = 0; i < pts.length; i++) {
                const f = model.judged.flags[i], L = model.lim[i];
                if (!L || pts[i].reading.state !== "ok") continue;
                const beyond = f.beyond && !(f.beyond === "below" && L.floored) ? f.beyond : null;
                const mr = model.mr[i];
                // The MR UCL prints only in I-MR (its label); elsewhere there is no printed pair to order.
                const mrFlag = style === "imr" && f.mrBeyond && mr !== null && Number.isFinite(mr);
                if (!beyond && !mrFlag) continue;
                let sh = shownOf.get(L);
                if (!sh) { sh = { above: limShown(L.ucl, L), below: L.floored ? null : limShown(L.lcl, L), mr: limShown(L.mrUcl, L) }; shownOf.set(L, sh); }
                if (beyond) {
                    const shown = sh[beyond];
                    const c = shown ? cmpNumberDec(pts[i].reading.value as number, shown) : 0;
                    if (shown && (beyond === "above" ? !(c > 0) : !(c < 0))) return false;
                }
                if (mrFlag && sh.mr && !(cmpNumberDec(mr as number, sh.mr) > 0)) return false;
            }
            return true;
        };
        const prepare = () => {
        if (limReady) return;
        limReady = true;
        spreadDec = spreadOf();
        limExtra = 0;
        limSig = 0;
        while (limExtra < 10 && !limSets.every(vs => setOk(vs, limExtra))) limExtra++;
        // Item 1 (round 5): at the format's own decimals a limit can round onto a reading flagged
        // beyond it (UCL 7.9 reads "8" against a reading of 8): the limits take more decimals
        // until every flagged reading lies strictly beyond its shown limit.
        while (limExtra < 10 && limSets.every(vs => setOk(vs, limExtra)) && !flaggedClear()) limExtra++;
        // Significant-digit mode: digits from the largest magnitude down to the spread, then more
        // until every set is distinct and non-zero. Fix round 9, item 1: also when ten more
        // decimals still leave a flagged reading level with (or inside) its shown limit.
        if (!limSets.every(vs => setOk(vs, limExtra)) || !flaggedClear()) {
            limUnit = 1; limUnitKey = ""; limMult = vMult;
            const all = limSets.reduce((a, vs) => a.concat(vs), [] as number[]).filter(v => v !== 0);
            const maxAbs = Math.max(...all.map(Math.abs));
            const lsp = limList.reduce((a, L) => { const lg = Math.log10(Math.abs(L.ucl / 2 - L.mean / 2)) + Math.log10(4); return Number.isFinite(lg) ? Math.min(a, lg) : a; }, Infinity);
            limSig = Math.max(2, Math.min(15, Math.floor(Math.log10(maxAbs)) - Math.floor(Number.isFinite(lsp) ? lsp : Math.log10(maxAbs)) + 1));
            const sigOk = (vs: number[]) => { const seen = new Map<string, number>(); for (const v of vs) { const t = v === 0 ? fmtAt(0, 0) : fmtSig(v, limSig); const prev = seen.get(t); if (prev !== undefined && differ(prev, v)) return false; seen.set(t, v); } return true; };
            while (limSig < 15 && !limSets.every(sigOk)) limSig++;
            // Fix round 9, item 1 (review 9, case A: UCL 1.00644e-11 shown "1.01E-11" against a
            // reading of 1.00645e-11): more digits until every flagged reading is clear of its
            // shown limit. 17 significant digits always are: they print a double's own shortest
            // decimal, which orders as the doubles do.
            while (limSig < 17 && !flaggedClear()) limSig++;
        }
        // Fix round 11, item 1: an in-limit reading with no pair inside both printed limits (they print
        // at different precisions) raises both limits to full round-trip precision, where every
        // reading's own 17-digit rounding orders as the doubles do.
        if (!insideClear()) { limUnit = 1; limUnitKey = ""; limMult = vMult; limSig = 17; }
        };
        // A limit's text and the options that print it (so the number it reads can be taken back).
        const limFmt = (raw: number, distinctFrom?: number, L?: Limits | null, keep = false): { t: string; o: FormatOptions; inUnit: boolean } => {
            prepare();
            const v = snap(raw, L, keep);
            if (limSig) {
                if (v === 0) { const d0 = Math.max(baseDec(), 0); return { t: fmtAt(0, d0), o: { decimals: d0 }, inUnit: true }; }
                let sd = limSig, t = fmtSig(v, sd);
                while (sd < 15 && distinctFrom !== undefined && differ(distinctFrom, v) && t === fmtSig(distinctFrom, sd)) t = fmtSig(v, ++sd);
                return { t, o: { sig: sd }, inUnit: false };
            }
            const d = limDec(v, distinctFrom);
            return d < 0 ? { t: fmtSig(v, 3), o: { sig: 3 }, inUnit: false } : { t: fmtAt(v, d), o: { decimals: d }, inUnit: true };
        };
        const fmtLimit = (raw: number, distinctFrom?: number, L?: Limits | null, keep = false): string => limFmt(raw, distinctFrom, L, keep).t;
        // The same limit as text inside the chart (limit labels, phase chips): in the axis unit the
        // compact form of the same decimals ("Mean $8B" where the tooltip reads "$8.00B"), item 1.
        const fmtLimitC = (raw: number, distinctFrom?: number, L?: Limits | null): string => {
            const r = limFmt(raw, distinctFrom, L);
            return r.inUnit && r.o.decimals !== undefined && limUnit > 1 ? fmtAt(snap(raw, L), r.o.decimals, true) : r.t;
        };
        // The decimals a limit is shown at (-1: significant digits), and the number it then reads.
        const limDec = (v: number, distinctFrom?: number): number => {
            let d = Math.min(10, decOf(v, limExtra)), t = fmtAt(v, d);
            while (d < 10 && ((v !== 0 && readsZero(v, d)) || (distinctFrom !== undefined && differ(distinctFrom, v) && t === fmtAt(distinctFrom, d)))) t = fmtAt(v, ++d);
            return v !== 0 && readsZero(v, d) ? -1 : d;
        };
        // The marker: this limit is tied (item 5) with the same kind of limit in another phase.
        const kindOf = (L: Limits, raw: number): "mean" | "ucl" | "lcl" | "mrUcl" | null =>
            raw === L.mean ? "mean" : raw === L.ucl ? "ucl" : raw === L.lcl ? "lcl" : raw === L.mrUcl ? "mrUcl" : null;
        const isTied = (raw: number, L?: Limits | null): boolean => {
            if (!L) return false;
            const k = kindOf(L, raw);
            return !!k && limList.some(o => o !== L && tied(snap(o[k], o), snap(raw, L)));
        };
        const fmtLimitT = (raw: number, L: Limits): string => isTied(raw, L) ? this.t("Limit_Tied", fmtLimit(raw, undefined, L)) : fmtLimit(raw, undefined, L);
        // The number fmtLimit(raw, undefined, L) reads (fix round 8, item 1: the formatter's own rounding).
        // Fix round 11, item 1: the precision a limit prints at (decimals in the axis unit, or
        // significant digits), so a reading can be printed as a PAIR with it at the same precision.
        const limForm = (raw: number, L?: Limits | null): { o: FormatOptions; inUnit: boolean; v: number } => {
            prepare();
            const v = snap(raw, L);
            if (limSig) return v === 0 ? { o: { decimals: Math.max(baseDec(), 0) }, inUnit: true, v: 0 } : { o: { sig: limSig }, inUnit: false, v };
            const d = limDec(v);
            if (d < 0) return { o: { sig: 3 }, inUnit: false, v };
            return { o: { decimals: d }, inUnit: true, v };
        };
        const limShown = (raw: number, L?: Limits | null): Dec | null => {
            const f = limForm(raw, L);
            return shownAt(f.v, f.o, f.inUnit);
        };
        // A value printed at a limit's precision (the same text function the limit uses).
        const pairText = (v: number, f: { o: FormatOptions; inUnit: boolean }): string =>
            f.o.decimals !== undefined && f.inUnit ? fmtAt(v, f.o.decimals) : fmtSig(v, f.o.sig as number);
        const sameForm = (a: { o: FormatOptions; inUnit: boolean }, b: { o: FormatOptions; inUnit: boolean }) =>
            a.inUnit === b.inUnit && a.o.decimals === b.o.decimals && a.o.sig === b.o.sig;
        // A value flagged against a limit (item 5) never reads equal to, or inside, that limit: its
        // format gets more decimals until the shown value is beyond the shown limit.
        // Fix round 4, item 4: one precision policy. A limit shown in significant digits is met by
        // the flagged reading in significant digits (never "$0.00" against "$1.19E-11"); decimals
        // that still read the reading zero, or not beyond, at 10 places hand over to significant
        // digits too, with the format's literals kept.
        const limIsSig = (raw: number, L: Limits): boolean => {
            prepare();
            const v = snap(raw, L);
            return v !== 0 && (limSig > 0 || limDec(v) < 0);
        };
        // Fix round 10, item 1 (review 10: 21.63 printed "22" beside "UCL 21.6" with Signal: None):
        // the converse of the flagged rule. A reading the visual does not flag beyond a limit prints
        // level with or inside every printed limit (a reading exactly on a limit is not flagged, so
        // it may print equal to it, never past it). The base format first (most renders are
        // untouched), then more decimals, then fewer, then significant digits. The limits keep their
        // precision: rounding is monotone, so a reading inside a limit rounded at the limit's own
        // precision never reads past it, and the ladder reaches that precision (the limit's decimals,
        // or its significant digits). R84 / R85 check it on every surface; a reading no candidate
        // brings inside would keep its base text.
        const insideCache = new Map<Limits, { key: string; above: Dec | null; below: Dec | null; mr: Dec | null }>();
        const shownLims = (L: Limits) => {
            const key = `${limExtra}|${limSig}|${limUnit}`;
            let sh = insideCache.get(L);
            if (!sh || sh.key !== key) { sh = { key, above: limShown(L.ucl, L), below: L.floored ? null : limShown(L.lcl, L), mr: limShown(L.mrUcl, L) }; insideCache.set(L, sh); }
            return sh;
        };
        const readsInside = (sv: Dec | null, sh: { above: Dec | null; below: Dec | null }): boolean =>
            !sv || !((sh.above && cmpDec(sv, sh.above) > 0) || (sh.below && cmpDec(sv, sh.below) < 0));
        // Fix round 11, item 1 (review 11: a reading exactly on UCL 531.9999999999999 printed "532"
        // beside "UCL 5.3E2" with Signal: None, because the limit settled on 2 significant digits and
        // the ladder only tried 3 to 17): a reading and the limit it is compared with print as a PAIR.
        // A reading exactly on a limit prints at the limit's own precision (equal prints equal);
        // otherwise the ladder below, then the limit's own precision, at which rounding (monotone)
        // can never put an inside reading past it. prepare() raises the limits to full round-trip
        // precision when no pair works (insideClear), so a text contradicting the flag is never returned.
        const fmtInside = (v: number, L: Limits): string | null => {
            prepare();
            const sh = shownLims(L);
            const fu = limForm(L.ucl, L), fl = L.floored ? null : limForm(L.lcl, L);
            if (v === L.ucl) return pairText(fu.v, fu);
            if (fl && v === L.lcl) return pairText(fl.v, fl);
            const huge = Math.abs(v) * vMult >= BIG;
            const ok = (o: FormatOptions) => readsInside(shownDecimal(v, VF, o), sh);
            const base = fmtValue(v);
            if (ok(huge ? { sig: sigDigitsOf(v) } : {})) return base;
            // Fix round 12, item 3 (fidelity): never fewer significant digits than the base text
            // while a candidate with at least as many reads inside (Scientific 12.87999999999356
            // beside UCL 1.2879999999999999E+01 printed "1E+01": fewer decimals came before the
            // significant-digit candidates). Candidates with at least the base's digits first.
            const bs = Math.max(1, (base.split(/[Ee]/)[0].replace(/\D/g, "").replace(/^0+/, "")).length);
            if (!huge) for (let d = fd.max + 1; d <= 10; d++) if (ok({ decimals: d })) return print(v, { decimals: d });
            for (let sd = Math.max(3, bs); sd <= 17; sd++) if (ok({ sig: sd })) return fmtSig(v, sd);
            if (!huge) for (let d = Math.min(fd.max, 10); d >= 0; d--) if (ok({ decimals: d })) return print(v, { decimals: d });
            for (let sd = 3; sd < Math.min(17, bs); sd++) if (ok({ sig: sd })) return fmtSig(v, sd);
            return pairInside(v, L, sh, fu, fl);
        };
        const pairInside = (v: number, L: Limits, sh: { above: Dec | null; below: Dec | null }, fu: { o: FormatOptions; inUnit: boolean }, fl: { o: FormatOptions; inUnit: boolean } | null): string | null => {
            for (const f of fl ? [fu, fl] : [fu]) if (readsInside(shownAt(v, f.o, f.inUnit), sh)) return pairText(v, f);
            return null;
        };
        // Every reading not flagged beyond its limits has a pair candidate inside both printed limits.
        // Only checked where the upper and lower limit print at different precisions: at one shared
        // precision the reading's own rounding orders it between them.
        const insideClear = (): boolean => {
            const forms = new Map<Limits, { fu: { o: FormatOptions; inUnit: boolean }; fl: { o: FormatOptions; inUnit: boolean } } | null>();
            for (let i = 0; i < pts.length; i++) {
                const f = model.judged.flags[i], L = model.lim[i];
                if (!L || L.floored || pts[i].reading.state !== "ok" || f.beyond) continue;
                let fm = forms.get(L);
                if (fm === undefined) { const fu = limForm(L.ucl, L), fl = limForm(L.lcl, L); fm = sameForm(fu, fl) ? null : { fu, fl }; forms.set(L, fm); }
                if (!fm) continue;
                const v = pts[i].reading.value as number;
                if (pairInside(v, L, shownLims(L), fm.fu, fm.fl) === null) return false;
            }
            return true;
        };
        // The same for a moving range in I-MR (the only style that prints the MR limit): never above it.
        const fmtMrInside = (mr: number, L: Limits, r: { t: string; o: FormatOptions; inUnit: boolean }): string | null => {
            const lim = shownLims(L).mr;
            if (!lim) return r.t;
            const fm = limForm(L.mrUcl, L);
            if (mr === L.mrUcl) return pairText(fm.v, fm);
            const ok = (o: FormatOptions, inUnit: boolean) => { const sv = shownAt(mr, o, inUnit); return !sv || cmpDec(sv, lim) <= 0; };
            if (ok(r.o, r.inUnit)) return r.t;
            if (r.inUnit && r.o.decimals !== undefined) {
                for (let d = r.o.decimals + 1; d <= 10; d++) if (ok({ decimals: d }, true)) return fmtAt(mr, d);
                for (let d = r.o.decimals - 1; d >= 0; d--) if (ok({ decimals: d }, true)) return fmtAt(mr, d);
            }
            for (let sd = 3; sd <= 17; sd++) if (ok({ sig: sd }, false)) return fmtSig(mr, sd);
            // Fix round 11, item 1: the MR limit's own precision (monotone rounding: never above it).
            if (ok(fm.o, fm.inUnit)) return pairText(mr, fm);
            return null;
        };
        // Fix round 8, item 1: every candidate string is judged by the number IT reads (shownDecimal),
        // never by a fixed-decimal rounding of the raw value: "1E+03" (format 0E+00) reads 1000, inside
        // UCL "1.006E+03", so the reading takes mantissa digits until it reads beyond ("1.01E+03").
        const fmtFlagged = (v: number, i: number): string => {
            const f = model.judged.flags[i], L = model.lim[i];
            const base = fmtValue(v);
            if (!L) return base;
            // Fix round 10, item 1: a reading not flagged beyond a limit prints level with or inside it.
            if (!f.beyond || (f.beyond === "below" && L.floored)) return fmtInside(v, L) ?? base;
            const limRaw = f.beyond === "above" ? L.ucl : L.lcl;
            const lim = limShown(limRaw, L);
            if (!lim) return base;
            const past = (o: FormatOptions): boolean => {
                const sv = shownDecimal(v, VF, o);
                if (!sv) return true;
                const c = cmpDec(sv, lim);
                return f.beyond === "above" ? c > 0 : c < 0;
            };
            // Fix round 8, item 4 (found by the R82 sweep): significant digits start at the limit's
            // own, so a reading is never beyond its limit only by coarser rounding (1006.4400000000002
            // printed "1.01E3" against "1006.44").
            const limDigits = lim.coef.toString().length;
            // Fix round 9, item 1: prepare() leaves every flagged reading's shortest decimal (at most
            // 17 significant digits, which 17 digits print exactly) beyond its shown limit, so the
            // ladder always ends past it.
            const bySig = (from: number): string => {
                let sd = Math.max(3, from, limDigits);
                while (sd < 17 && !past({ sig: sd })) sd++;
                return fmtSig(v, sd);
            };
            if (Math.abs(v) * vMult >= BIG) return bySig(limSig || 3);
            if (limIsSig(limRaw, L)) return bySig(limSig || 3);
            if (past({})) return base;
            for (let d = fd.max + 1; d <= 10; d++) if (past({ decimals: d })) return print(v, { decimals: d });
            return bySig(3);
        };
        // Fix round 9, item 1: a moving range flagged above its limit reads above the MR limit as
        // shown (it printed "1.047" against "MR UCL 1.05": distinct from the limit at ITS digits,
        // inside the limit's own text). Same ladder: the limit's style first, then more decimals,
        // then significant digits from the limit's own.
        const fmtMr = (mr: number, i: number): string => {
            const L = model.lim[i];
            const r = limFmt(mr, L ? L.mrUcl : undefined, L, true);
            if (!L || style !== "imr") return r.t;
            if (!model.judged.flags[i].mrBeyond) return fmtMrInside(mr, L, r) ?? r.t;
            const lim = limShown(L.mrUcl, L);
            if (!lim) return r.t;
            const past = (o: FormatOptions, inUnit: boolean): boolean => { const sv = shownAt(mr, o, inUnit); return !sv || cmpDec(sv, lim) > 0; };
            if (past(r.o, r.inUnit)) return r.t;
            if (r.inUnit && r.o.decimals !== undefined) for (let d = r.o.decimals + 1; d <= 10; d++) if (past({ decimals: d }, true)) return fmtAt(mr, d);
            let sd = Math.max(3, limSig, lim.coef.toString().length);
            while (sd < 17 && !past({ sig: sd }, false)) sd++;
            return fmtSig(mr, sd);
        };
        // Value-axis ticks: the measure's own format string at the tick step's precision, so two
        // ticks never read the same (1180.2.4; a 0.00% measure once read '0' five times). Large
        // magnitudes divide by a million / billion / trillion with a localised suffix.
        const tickLabels = (ticks: number[], step: number): string[] => {
            const pct = vMult === 100;
            const maxAbs = ticks.reduce((a, v) => Math.max(a, Math.abs(v)), 0);
            // Desktop fix round 1, coordinator ruling on R84: a format whose own commas really scale
            // ("#,0," prints thousands: multiplierOf 1e-3) keeps its own scale, with no axis unit, so the
            // axis, the limits and the readings read in one scale ("999.71" beside "1,000", never
            // "0.99971M" beside "1,000"). A comma before a literal does not scale (#,0,,"M": 1).
            const unit = pct || vMult !== 1 ? 1 : maxAbs >= 1e12 ? 1e12 : maxAbs >= 1e9 ? 1e9 : maxAbs >= 1e6 ? 1e6 : 1;
            const unitKey = unit === 1e12 ? "Unit_Trillion" : unit === 1e9 ? "Unit_Billion" : unit === 1e6 ? "Unit_Million" : "";
            // The limits follow this axis's unit (item 7).
            if (unit !== limUnit) { limUnit = unit; limUnitKey = unitKey; limMult = multiplierOf(unitFmt()) / unit; limReady = false; }
            // The scale the printed tick reads at: the format's own, less the scaling commas the axis unit replaces.
            const uMult = unit > 1 ? multiplierOf(unitFmt()) : vMult;
            // Beyond 15 digits even in the largest unit (item 1, round 4): significant digits only.
            const huge = maxAbs * uMult / unit >= BIG;
            let d = huge ? 0 : stepDecimals(ticks, step, uMult / unit);
            // Desktop fix round 1, item 2 (owner rule 2026-11-22, "Currency should always be 2 decimal";
            // Desktop's own table printed "-431.00" where the axis read "($431)"): a currency axis in
            // plain units prints the format's own decimals (2 for C, Currency and $#,0.00; an author's
            // explicit $#,0 keeps 0). In the axis unit the shared compact printer holds currency at 2
            // and drops trailing zeros ("$7.8B", "$8.15B").
            if (!huge && currencyFmt && unit <= 1) d = Math.max(d, fd.max);
            if (!huge && unit > 1 && holdsTwo(unitFmt())) d = Math.max(d, 2);
            // Ticks are text inside the chart: compact in the axis unit (one unit, item 1).
            const make = (dd: number) => ticks.map(v => inUnits(v, unit, unitKey, dd, true));
            let out = huge ? [] : make(d);
            while (!huge && new Set(out).size < out.length && d < 10) out = make(++d);
            // Ten decimals still alike (values around 1e-11, fix round 3): significant digits.
            let forceSig = huge;
            for (let sd = 2; (forceSig || new Set(out).size < out.length) && sd <= 15; sd++) {
                forceSig = false;
                out = ticks.map(v => v === 0 ? print(0, { decimals: 0 }) : print(v, { sig: sd }));
            }
            return out;
        };
        const sigmaText = sigmaK === SIGMA_DEFAULT ? "" : formatModelNumber(sigmaK, "0.##", locale);
        const valueText = (p: Point, i?: number): string => {
            const r = p.reading;
            if (r.state === "ok") return i === undefined ? fmtValue(r.value as number) : fmtFlagged(r.value as number, i);
            if (r.state === "text") return this.t("Tip_NotNumber", String(r.raw));
            if (r.state === "nonfinite") return this.t("Tip_NotFinite");
            return this.t("Tip_NoValue");
        };
        const segOf = new Array<number>(pts.length);
        model.segs.forEach(sg => { for (let i = sg.start; i < sg.end; i++) segOf[i] = sg.index; });
        const reasons = (i: number): string[] => {
            const f: Flags = model.judged.flags[i];
            const L = model.lim[i];
            const out: string[] = [];
            if (f.beyond === "above") out.push(this.t("Signal_Above"));
            if (f.beyond === "below") out.push(this.t("Signal_Below"));
            if (f.run && L) out.push(this.t((pts[i].reading.value as number) > L.mean ? "Signal_RunAbove" : "Signal_RunBelow", rules.runLength));
            if (f.twoOfThree) out.push(this.t("Signal_TwoOfThree"));
            if (f.fourOfFive) out.push(this.t("Signal_FourOfFive"));
            if (f.mrBeyond) out.push(this.t("Signal_MrAbove"));
            return out;
        };
        const limitsFrom = (i: number): string => {
            const L = model.lim[i];
            const nv = L ? this.n(L.n, "Count_Values_One", "Count_Values_Many") : "";
            if (L) return style === "phases" ? this.t(L.status === "provisional" ? "Tip_FromPhaseProvisional" : "Tip_FromPhase", nv) : this.t(L.status === "provisional" ? "Tip_FromBaselineProvisional" : "Tip_FromBaseline", nv);
            const own = style === "phases" ? model.phases[segOf[i]]?.limits : model.held;
            return this.t(own && own.unrepresentable ? "Tip_LimitsTooLarge" : own && own.flat ? "Tip_NoVariation" : "Tip_NoLimits");
        };
        this.tipFor = (i: number) => {
            const p = pts[i];
            const L = model.lim[i];
            const items: VisualTooltipDataItem[] = [
                { displayName: axisCol.source.displayName, value: fmtAxisLong(p) },
                { displayName: valueCol.source.displayName, value: valueText(p, i) },
            ];
            if (parsed.hasPhase && phaseCol) items.push({ displayName: phaseCol.source.displayName, value: p.phase as string });
            if (L) {
                items.push({ displayName: this.t("Tip_Mean"), value: fmtLimitT(L.mean, L) });
                items.push({ displayName: sigmaText ? this.t("Tip_UclSigma", sigmaText) : this.t("Tip_Ucl"), value: fmtLimitT(L.ucl, L) });
                items.push({ displayName: sigmaText ? this.t("Tip_LclSigma", sigmaText) : this.t("Tip_Lcl"), value: L.floored ? this.t("Tip_LclFloored") : fmtLimitT(L.lcl, L) });
                }
            items.push({ displayName: this.t("Tip_LimitsFrom"), value: limitsFrom(i) });
            const mr = model.mr[i];
            let mrText: string;
            // A phase start empties the moving range only in Stepped phase bands (held limits span
            // the boundary, M4); "first value of its phase" only when a Phase field is bound.
            const phaseStart = style === "phases" && parsed.hasPhase && (i === 0 || segOf[i] !== segOf[i - 1]);
            if (mr !== null) mrText = Number.isFinite(mr) ? fmtMr(mr, i) : this.t("Tip_TooLarge");
            else if (p.reading.state !== "ok") mrText = this.t("Tip_MrNoValue");
            else if (phaseStart) mrText = this.t("Tip_MrPhaseStart");
            else if (i === 0) mrText = this.t("Tip_MrFirst");
            else mrText = this.t("Tip_MrGap");
            items.push({ displayName: this.t("Tip_MovingRange"), value: mrText });
            if (this.mrHidden) items.push({ displayName: "", value: this.t("Tip_MrHidden") });
            if (L && p.reading.state === "ok") {
                const rs = reasons(i);
                items.push({ displayName: this.t("Tip_Signal"), value: rs.length ? rs.join("; ") : this.t("Tip_NoSignal") });
            }
            for (const tc of tipCols) {
                const raw = tc.values[p.row];
                let v: string;
                if (raw === null || raw === undefined || (typeof raw === "string" && raw.trim() === "")) v = this.t("Tip_NoValue");
                else if (typeof raw === "number") v = Number.isFinite(raw) ? formatModelNumber(raw, formatFor(parseFormat(rowFormat(tc, p.row), locale)), locale) : this.t("Tip_NotFinite");
                else if (raw instanceof Date) v = dateLabelLong(raw.getTime(), "day", locale);
                else v = String(raw);
                items.push({ displayName: tc.source.displayName, value: v });
            }
            return items;
        };
        this.describe = (i: number) => {
            const rs = model.lim[i] && pts[i].reading.state === "ok" ? reasons(i) : [];
            const sig = rs.length ? rs.join("; ") : this.t("Tip_NoSignal");
            // F7: with a Phase field bound the live region also names the phase and the limits source.
            if (parsed.hasPhase && phaseCol) return this.t("Aria_PointPhase", fmtAxisLong(pts[i]), valueText(pts[i], i), String(pts[i].phase ?? ""), limitsFrom(i), sig);
            return this.t("Aria_Point", fmtAxisLong(pts[i]), valueText(pts[i], i), sig);
        };

        this.renderChart(c, pts, model, parsed.dateAxis, times, grain, (v, d, L, compact) => compact ? fmtLimitC(v, d, L) : fmtLimit(v, d, L), notices, vw, vh, valueCol.source.displayName, axisCol.source.displayName, rules.run, rules.runLength, tickLabels, sigmaText, isTied, (i: number) => valueText(pts[i], i));
    }

    private renderSetup(c: Colours, message: string, short: string, vw: number, vh: number): void {
        const pad = this.padding(vw, vh);
        // Fix round 8 (owner): the title and the message share one frame the size of the root, so a
        // title never pushes the message past the bottom edge and the root never scrolls.
        const frame = document.createElement("div");
        frame.className = "cc-setup-frame";
        this.root.appendChild(frame);
        const title = this.renderTitleDom(c, pad);
        if (title) { frame.appendChild(title); this.fitSetupTitle(title, frame); }
        const wrap = document.createElement("div");
        wrap.className = "cc-setup";
        wrap.style.padding = `${pad.t}px ${pad.r}px ${pad.b}px ${pad.l}px`;
        const h = document.createElement("div");
        h.className = "cc-setup-title";
        h.textContent = this.t("Setup_Title");
        h.style.color = c.text;
        const p = document.createElement("div");
        p.className = "cc-setup-body";
        p.textContent = message;
        p.style.color = c.muted;
        wrap.appendChild(h);
        wrap.appendChild(p);
        frame.appendChild(wrap);
        this.root.style.overflow = "hidden";
        // When the message does not fit, the generic heading gives way first: the body names the field.
        // Fix round 10, item 4 (review 10: at 90x60 the instruction overran both edges of the setup
        // area, centred, so only its middle lines showed): every line is measured against the area
        // that clips it (centred overflow is cut equally at the top, so its bottom edge decides; the
        // left and right edges too). Then a short
        // complete form ("Add Values"), the full instruction kept for assistive technology; then that
        // form on one line with an ellipsis; then no visible text. Never a cut line.
        const cut = (): boolean => {
            // A scroll range is a cut too (round 8, owner: the visual never scrolls).
            if (wrap.scrollHeight > wrap.clientHeight) return true;
            // Fix round 13, item 2 (review 12 M2: under a 48 px title at padding 32 the one-line
            // instruction's box was 5 px high, a row of dots): a body box shorter than one line box
            // is a cut.
            if (p.parentNode === wrap && p.firstChild && p.clientHeight + 0.5 < (parseFloat(getComputedStyle(p).lineHeight) || 0)) return true;
            const W = wrap.getBoundingClientRect();
            const oneLine = p.classList.contains("cc-setup-one");
            for (const el of [h, p]) {
                if (el.parentNode !== wrap || !el.firstChild) continue;
                const rg = document.createRange();
                rg.selectNodeContents(el);
                const rects = rg.getClientRects();
                for (let k = 0; k < rects.length; k++) {
                    const r = rects[k];
                    if (r.bottom > W.bottom + 0.5) return true;
                    if (!(oneLine && el === p) && (r.left < W.left - 0.5 || r.right > W.right + 0.5)) return true;
                }
            }
            return false;
        };
        if (!cut()) return;
        wrap.removeChild(h);
        if (!cut()) return;
        p.textContent = short;
        p.setAttribute("aria-hidden", "true");
        const sr = document.createElement("div");
        sr.className = "cc-sr";
        sr.textContent = message;
        wrap.appendChild(sr);
        if (!cut()) return;
        p.classList.add("cc-setup-one");
        const done = (): boolean => {
            if (cut()) return false;
            // Fix round 11, item 6: an instruction shortened with an ellipsis carries the full text for
            // a pointer (native title and the host tooltip); assistive technology reads .cc-sr.
            if (p.scrollWidth > p.clientWidth) this.fullTextOnHover(p, message);
            return true;
        };
        if (done()) return;
        // Fix round 13, item 2: before the instruction leaves the view, the title steps down (1 px at
        // a time, to the same floor as fitSetupTitle) to give it one whole line.
        if (title && title.classList.contains("cc-title-dom")) {
            const fitted = title.style.fontSize;
            const floor = Math.max(8, Math.ceil((Number(this.settings.titleSettings.titleFontSize.value) || 14) / 2));
            let size = parseFloat(fitted) || 14;
            while (size > floor) {
                size = Math.max(floor, size - 1);
                title.style.fontSize = `${size}px`;
                if (done()) return;
            }
            title.style.fontSize = fitted;
        }
        p.textContent = "";
    }

    // Fix round 11, item 4 (review 11: a 48 px title was 55 px high in a 24 px setup tile, half
    // drawn): the title is fitted to the frame before the body gets any room. Its font steps down
    // 1 px at a time, bounded at half the authored size and never below 8 px; if not one whole line
    // fits even then, it is not drawn (kept for assistive technology, .cc-sr). An ellipsised title
    // line carries its full text on hover.
    private fitSetupTitle(el: HTMLDivElement, frame: HTMLDivElement): void {
        const fits = (): boolean => {
            const F = frame.getBoundingClientRect();
            const rg = document.createRange();
            rg.selectNodeContents(el);
            const rects = rg.getClientRects();
            for (let k = 0; k < rects.length; k++) if (rects[k].top < F.top - 0.5 || rects[k].bottom > F.bottom + 0.5) return false;
            return el.getBoundingClientRect().bottom <= F.bottom + 0.5;
        };
        const authored = parseFloat(el.style.fontSize) || 14;
        const floor = Math.max(8, Math.ceil(authored / 2));
        let size = authored;
        while (!fits() && size > floor) { size = Math.max(floor, size - 1); el.style.fontSize = `${size}px`; }
        if (!fits()) {
            el.style.fontSize = `${authored}px`;
            el.style.padding = "0";
            el.className = "cc-sr";
            return;
        }
        if (el.scrollWidth > el.clientWidth) this.fullTextOnHover(el, el.textContent || "");
    }

    private fullTextOnHover(el: HTMLElement, full: string): void {
        el.title = full;
        el.addEventListener("mousemove", (e: MouseEvent) => this.tooltipService.show({ coordinates: [e.clientX, e.clientY], isTouchEvent: false, dataItems: [{ displayName: "", value: full }], identities: [] }));
        el.addEventListener("mouseleave", () => this.tooltipService.hide({ isTouchEvent: false, immediately: false }));
    }

    private renderTitleDom(c: Colours, pad: { t: number; r: number; b: number; l: number }): HTMLDivElement | null {
        const ts = this.settings.titleSettings;
        if (!ts.showTitle.value || !ts.titleText.value) return null;
        const el = document.createElement("div");
        el.className = "cc-title-dom";
        el.textContent = ts.titleText.value;
        el.style.padding = `${pad.t}px ${pad.r}px 0 ${pad.l}px`;
        el.style.fontFamily = ts.titleFontFamily.value || "Segoe UI, sans-serif";
        el.style.fontSize = `${ts.titleFontSize.value || 14}px`;
        el.style.fontWeight = ts.titleBold.value ? "700" : "400";
        el.style.fontStyle = ts.titleItalic.value ? "italic" : "normal";
        el.style.textDecoration = ts.titleUnderline.value ? "underline" : "none";
        el.style.textAlign = String(ts.titleAlign.value || "left");
        el.style.color = this.titleColour(c);
        return el;
    }

    private titleColour(c: Colours): string {
        // Fix round 13, item 3: an explicit title colour is drawn verbatim in Auto. Desk round 16 (owner
        // rule 2026-11-23): under a forced mode it goes through plainTextInk (resolveColours).
        return c.title;
    }

    // ─── Chart ──────────────────────────────────────────────────────────────────────────────

    private renderChart(
        c: Colours, pts: Point[], model: Model, dateAxis: boolean, times: number[], grain: Grain,
        fmtLimit: (v: number, distinctFrom?: number, L?: Limits | null, compact?: boolean) => string, notices: string[], vw: number, vh: number, valueName: string, axisName: string,
        runRule: boolean, runLength: number, tickLabels: (ticks: number[], step: number) => string[], sigmaText: string,
        isTied: (v: number, L?: Limits | null) => boolean, pointText: (i: number) => string,
    ): void {
        const s = this.settings;
        const style = s.chartStyle();
        this.mrHidden = false;
        const W = Math.max(vw, MIN_DRAW.w), H = Math.max(vh, MIN_DRAW.h);
        // Fix round 8 (owner): the visual never produces a scrollbar (Power BI Desktop paints classic
        // ones). Below the minimum drawing the chart is drawn at the minimum and scaled down uniformly
        // to fit the viewport, instead of scrolling (1180.2.2's minimum size is still honoured).
        this.root.style.overflow = "hidden";
        const fit = Math.max(0, Math.min(1, vw / W, vh / H));
        this.drawScale = fit;
        const pad = this.padding(W, H);
        const box = { x: pad.l, y: pad.t, w: W - pad.l - pad.r, h: H - pad.t - pad.b };
        const n = pts.length;

        const axisSize = Math.max(8, Math.min(20, Number(s.axes.axisFontSize.value) || DEFAULTS.axisFontSize));
        const headSize = axisSize + 2;
        const axisFont = `500 ${axisSize}px Segoe UI, sans-serif`;
        const labelFont = `600 ${axisSize}px Segoe UI, sans-serif`;
        const headFont = `700 ${headSize}px Segoe UI, sans-serif`;
        const mAxis = this.measurer(axisFont), mLabel = this.measurer(labelFont), mHead = this.measurer(headFont);
        const ts = s.titleSettings;
        const authoredTitle = Number(ts.titleFontSize.value) || 14;
        let titleSize = authoredTitle;
        let showTitle = !!ts.showTitle.value && !!ts.titleText.value;
        const titleHOf = (size: number) => Math.ceil(size * 1.3) + 6;
        const showX = !!s.axes.showX.value, showY = !!s.axes.showY.value;
        const xAxisH = showX ? Math.ceil(axisSize + 8) : 0;
        const rowH = Math.ceil(axisSize + 6);
        const headRowH = Math.ceil(headSize * 1.5);
        const bFooter = style === "phases" ? headRowH : 0;

        // ── Header ───────────────────────────────────────────────────────────────────────────
        const header: { left: string; leftWarn: boolean; leftMuted: boolean; right: string } = { left: "", leftWarn: false, leftMuted: false, right: "" };
        const patternOnly = model.signalCount - model.beyondCount;
        const beyondText = (k: number, phaseWord: boolean) => k === 0 ? this.t(phaseWord ? "Head_NoneBeyondPhase" : "Head_NoneBeyond") : this.t(phaseWord ? (k === 1 ? "Head_BeyondPhase_One" : "Head_BeyondPhase_Many") : (k === 1 ? "Head_Beyond_One" : "Head_Beyond_Many"), k);
        if (style !== "phases") {
            const L = model.held as Limits;
            const b = model.baseline;
            if (L.status === "none") { header.left = this.t(L.unrepresentable ? "Head_LimitsTooLarge" : L.flat ? "Head_BaselineFlat" : "Head_BaselineShort"); header.leftWarn = false; header.leftMuted = true; }
            else { header.left = beyondText(model.beyondCount, false) + (patternOnly > 0 ? this.t("Head_Pattern", patternOnly) : ""); header.leftWarn = model.signalCount > 0; }
            const from = b.label !== null ? this.t(L.status === "provisional" ? "Head_FromPhaseProvisional" : "Head_FromPhase", b.label) : this.t(L.status === "provisional" ? "Head_FromPointsProvisional" : "Head_FromPoints", b.end - b.start > 0 ? 1 : 0, b.end - b.start);
            // No limits drawn (too short, or flat): the header names no source for them (item 8).
            header.right = L.status === "none" ? "" : from;
            if (style === "imr" && runRule && model.judged.runs.length) {
                const longest = model.judged.runs.reduce((a, r) => (r.len > a.len ? r : a));
                header.right = this.t(longest.side > 0 ? "Head_RunAbove" : "Head_RunBelow", longest.len);
            }
        }
        const chips: { num: string; name: string; line2: string; short: boolean }[] = [];
        if (style === "phases") {
            for (const ph of model.phases) {
                const L = ph.limits;
                const name = ph.seg.label ?? this.t("Phase_All");
                chips.push({
                    num: this.num(ph.seg.index + 1), name: this.t("Chip_Name", name, this.n(L.n, "Count_Values_One", "Count_Values_Many")),
                    // Line 2 is filled once the value axis has set the limits' unit (item 7).
                    line2: L.unrepresentable ? this.t("Chip_TooLarge") : L.flat ? this.t("Chip_Flat") : L.status === "none" ? this.t("Chip_TooShort") : "",
                    short: L.status === "none",
                });
            }
        }
        // B chips: one column per phase; line 2 only when the box is tall enough; dropped entirely
        // when a column would be narrower than CHIP_MIN (phase numbers stay on the bands).
        const CHIP_MIN = 64;
        const chipCols = chips.length;
        const chipW = chipCols ? box.w / chipCols : 0;
        // Fix round 12, item 1 (labels on only; labels off draws exactly as before): the plot never
        // shrinks when the card grows. Chrome that appears at a size threshold (the chips' second
        // line, the second footer row, the label strip) first takes its room as margin: the plot
        // keeps the size it had just below the threshold until the card has grown by what the
        // chrome takes, then the chrome is drawn in that room. Chrome that depends on the WIDTH but
        // costs height (the phase chips) keeps its room at every width.
        const LB = !!s.dataLabels.show.value;
        const ramp = (m: number, T: number, cost: number) => Math.max(0, Math.min(cost, m - T));
        const chipCost = rowH + 2;
        const showChips = style === "phases" && chipCols > 0 && chipW >= CHIP_MIN;
        // H1: in-plot labels (the BASELINE word, phase numbers, C's captions) never sit inside the
        // data area. They sit in a label strip ABOVE the panel they name, their glyphs ending
        // LABEL_CLEAR px above its top edge, so no series line, marker, signal dot or limit line
        // (all drawn inside the panel) can pass through them. No room for the strip: no label.
        const stripH = Math.ceil(axisSize * 1.2 + 6);
        const hasBaseline = style !== "phases" && !!model.baseline && model.baseline.end > model.baseline.start;
        const stripAt = style === "imr" ? 130 : 90, stripCost = style === "imr" ? 2 * stripH : stripH;
        const stripWanted = style === "imr" || style === "phases" || hasBaseline;
        // ── Vertical budget ──────────────────────────────────────────────────────────────────
        // A content box (top by, height bh) below a title area tH. The plot's height is held at
        // `cap` when more room is free (the spare room is margin above the plot).
        const budget = (by: number, bh: number, tH: number, cap: number, oneLine = false) => {
            let margin = 0;
            // Footer budget: notices take at most 2 rows (1 when short); overflow collapses into "+k more".
            const footRows = Math.min(notices.length, bh < 220 ? 1 : 2);
            const chipTwoLines = LB ? bh >= 190 + chipCost : !oneLine && bh >= 190;
            const headerH = style === "phases"
                ? (LB && chipCols > 0 ? headRowH + (chipTwoLines ? chipCost : 0) : showChips ? (chipTwoLines ? headRowH + rowH + 2 : headRowH) : 0)
                : headRowH;
            if (LB && style === "phases" && chipCols > 0 && !chipTwoLines) margin += ramp(bh, 190, chipCost);
            let footN = footRows;
            if (LB && notices.length >= 2) {
                footN = bh >= 220 + rowH ? 2 : 1;
                if (footN === 1) margin += ramp(bh, 220, rowH);
            }
            const footerTop = by + bh - footN * rowH - bFooter;
            const xAxisY = footerTop - xAxisH;
            let plotTop = by + tH + headerH + 6 + margin;
            const plotBottom = xAxisY - 2;
            let avail = Math.max(0, plotBottom - plotTop);
            const avail0 = avail;
            if (avail > cap) { plotTop += avail - cap; avail = cap; }
            const strip = LB ? stripWanted && avail >= stripAt + stripCost : style === "imr" ? avail >= 130 : (style === "phases" || hasBaseline) && avail >= 90;
            if (LB && stripWanted && !strip) {
                const m = ramp(avail, stripAt, stripCost);
                plotTop += m;
                avail -= m;
            }
            return { chipTwoLines, footN, footerTop, xAxisY, plotTop, plotBottom, avail, avail0, strip };
        };
        // Fix round 13, item 1 (review 12 M1: a 72 px title on a 116 px card left the plot 0 px high
        // with the header and axes cut at the edge): the chart outranks the title. The title is drawn
        // at its authored size only while the plot keeps at least the height it has in the minimum
        // drawing (MIN_DRAW, title off). Otherwise the title steps down 1 px at a time to
        // max(8, ceil(authored / 2)); if even that leaves the plot short, the title is not drawn
        // (kept for assistive technology, .cc-sr), and below MIN_DRAW.h the existing scale-to-fit
        // applies with no title, so the minimum drawing's height always includes the title shown.
        // While the title is held below its authored size (or out), the plot keeps the minimum
        // drawing's height and the rest is margin, so neither the plot nor the title's size falls
        // as the card grows. A title that fits at its authored size draws exactly as before.
        let cap = Infinity, chipsOneLine = false;
        if (showTitle) {
            const p0 = this.padding(W, MIN_DRAW.h);
            const pmin = budget(p0.t, MIN_DRAW.h - p0.t - p0.b, 0, Infinity).avail0;
            const fits = (size: number) => budget(box.y, box.h, titleHOf(size), Infinity, chipsOneLine).avail0 >= pmin;
            if (vh < MIN_DRAW.h) { showTitle = false; cap = pmin; }
            else if (!fits(authoredTitle)) {
                cap = pmin;
                // The title outranks the phase chips' second line (labels off): while the title is held
                // below its authored size the chips keep one line, so the title never falls at box h 190.
                chipsOneLine = !LB;
                const floor = Math.max(8, Math.ceil(authoredTitle / 2));
                let size = chipsOneLine ? authoredTitle : authoredTitle - 1;
                while (size >= floor && !fits(size)) size--;
                if (size >= floor) titleSize = size; else showTitle = false;
            }
            if (!showTitle) {
                const sr = document.createElement("div");
                sr.className = "cc-sr cc-title-sr";
                sr.textContent = ts.titleText.value;
                this.root.appendChild(sr);
            }
        }
        const titleH = showTitle ? titleHOf(titleSize) : 0;
        const titleFont = `${ts.titleItalic.value ? "italic " : ""}${ts.titleBold.value ? 700 : 400} ${titleSize}px ${ts.titleFontFamily.value || "Segoe UI, sans-serif"}`;
        const { chipTwoLines, footN, footerTop, xAxisY, plotTop, plotBottom, avail, strip } = budget(box.y, box.h, titleH, cap, chipsOneLine);
        const labelBase = (panelTop: number) => panelTop - LABEL_CLEAR - axisSize * 0.25;
        let indivTop = plotTop + (strip && style !== "imr" ? stripH : 0), indivBottom = plotBottom, mrTop = 0, mrBottom = 0;
        let captions = false, mrHidden = false;
        if (style === "imr") {
            captions = strip;
            const capH = captions ? stripH : 0;
            // The run label hangs under the individuals panel: the gap holds it clear of both panels.
            const gap = runRule ? Math.ceil(axisSize * 1.25 + 9) : 12;
            const usable = Math.max(0, avail - 2 * capH - gap);
            const mrH = Math.max(14, Math.round(usable * 0.36));
            indivTop = plotTop + capH;
            indivBottom = indivTop + Math.max(14, usable - mrH);
            mrTop = indivBottom + gap + capH;
            mrBottom = Math.min(plotBottom, mrTop + mrH);
            // Desktop fix round 1, item 3 (owner report 2026-11-22: at 160x100 the value-axis labels
            // "$8.00B" and "$7.75B" overlapped and both panes squashed into strips). Below the height
            // where both panes are readable (the individuals pane at least MIN_PANE_I, room for three
            // axis rows, so two labels never touch; the moving-range pane at least MIN_PANE_MR) the
            // individuals chart is drawn alone, full height, and the tooltip and the chart's accessible
            // name say "Moving range hidden at this size".
            if (indivBottom - indivTop < MIN_PANE_I(axisSize) || mrBottom - mrTop < MIN_PANE_MR(axisSize)) {
                mrHidden = true;
                captions = false;
                indivTop = plotTop;
                indivBottom = plotBottom;
                mrTop = 0;
                mrBottom = 0;
            }
        }
        this.mrHidden = mrHidden;
        // The moving-range pane is drawn (I-MR with room for both panes).
        const imr = style === "imr" && !mrHidden;

        // ── Domains ──────────────────────────────────────────────────────────────────────────
        let vmin = Infinity, vmax = -Infinity;
        for (const p of pts) if (p.reading.state === "ok") { const v = p.reading.value as number; if (v < vmin) vmin = v; if (v > vmax) vmax = v; }
        const limSet: Limits[] = style === "phases" ? model.phases.filter(p => p.limits.status !== "none").map(p => p.limits) : (model.held && model.held.status !== "none" ? [model.held] : []);
        for (const L of limSet) {
            vmax = Math.max(vmax, L.ucl, L.mean);
            vmin = Math.min(vmin, L.mean);
            if (!L.floored) vmin = Math.min(vmin, L.lcl);
        }
        const indivH = indivBottom - indivTop;
        // F6: a nice domain at the height's tick count can round the top up 2x on a short panel
        // (0.52% -> 1%). Try counts from that target up to as many as fit one per label row and
        // keep the first whose data + limits fill >= 80% of the span, else the fullest one.
        // Fix round 12, item 1: with data labels on the value domain and its ticks do not depend on
        // the card's size (counts fixed at 5 and 6), so the value scale only grows with the panel
        // and the y-axis labels (the left gutter) never widen as the card grows.
        const tickTarget = LB ? 5 : Math.max(2, Math.min(6, Math.floor(indivH / 34) + 1));
        const tickMax = LB ? 6 : Math.max(tickTarget, Math.floor(indivH / (axisSize + 8)) + 1);
        const fillOf = (d: { lo: number; hi: number }) => {
            const lo = d.lo === 0 ? Math.min(0, vmin) : vmin, hi = d.hi === 0 ? Math.max(0, vmax) : vmax;
            // Halves: hi - lo overflows for a set near Number's range (fix round 4, item 1).
            return d.hi > d.lo ? (hi / 2 - lo / 2) / (d.hi / 2 - d.lo / 2) : 1;
        };
        if (!(vmin <= vmax)) { vmin = 0; vmax = 1; }   // nothing to plot: the empty state's frame
        let dom = niceDomain(vmin, vmax, tickTarget);
        for (let t = tickTarget + 1; t <= tickMax && fillOf(dom) < 0.8; t++) {
            const d = niceDomain(vmin, vmax, t);
            if (fillOf(d) > fillOf(dom) + 1e-9) dom = d;
        }
        // Still wasteful (a panel too short for more ticks): the open ends stop just past the data
        // (4% of its span), not at a tick; zero stays the edge when the axis is anchored there.
        // The ticks are the finest set that fits, those inside the trimmed span (at least 2).
        if (fillOf(dom) < 0.8) {
            const fine = niceDomain(vmin, vmax, tickMax);
            const pad = (vmax * 0.04 - vmin * 0.04) || Math.abs(vmax) * 0.04 || 1;
            const lo = fine.lo === 0 ? 0 : clampFinite(vmin - pad), hi = fine.hi === 0 ? 0 : clampFinite(vmax + pad);
            // The finest nice step that leaves 2 to max(2, tickMax) ticks inside the trimmed span.
            for (let k = 2; k <= 12; k++) {
                const nd = niceDomain(lo, hi, k);
                const inside = nd.ticks.filter(t => t >= lo - nd.step * 1e-9 && t <= hi + nd.step * 1e-9);
                if (inside.length > Math.max(2, tickMax)) break;
                if (inside.length >= 2) dom = { lo, hi, step: nd.step, ticks: inside };
            }
        }
        const yText = tickLabels(dom.ticks, dom.step);
        model.phases.forEach((ph, k) => {
            const L = ph.limits;
            if (style !== "phases" || !chips[k] || L.flat || L.status === "none") return;
            const line2 = sigmaText ? this.t("Chip_LimitsSigma", fmtLimit(L.mean, undefined, L, true), fmtLimit(L.ucl, undefined, L, true), sigmaText) : this.t("Chip_Limits", fmtLimit(L.mean, undefined, L, true), fmtLimit(L.ucl, undefined, L, true));
            chips[k].line2 = isTied(L.mean, L) || isTied(L.ucl, L) ? this.t("Limit_Tied", line2) : line2;
        });
        const leftGutter = showY ? Math.ceil(Math.max(...yText.map(t => mAxis(t)))) + 6 : 0;

        // Right gutter: the limit labels (A and C). They give way when they would crowd the plot.
        const limitLabels: { text: string; y: number; kind: string; full: string; tip: string; name: string }[] = [];
        const mrWide: string[] = [];
        const yI = linear(dom.lo, dom.hi, indivBottom, indivTop);
        let mrDomHi = 1;
        if (imr) {
            let mrMax = 0;
            // A moving range beyond Number's range (|b - a| overflowed) is drawn at the panel top.
            for (const v of model.mr) if (v !== null && Number.isFinite(v) && v > mrMax) mrMax = v;
            if (model.held && model.held.status !== "none") mrMax = Math.max(mrMax, model.held.mrUcl);
            mrDomHi = niceDomain(0, mrMax || 1, 2).hi;
        }
        const yM = linear(0, mrDomHi, mrBottom, mrTop);
        const wantLabels = !!s.lines.showLimitLabels.value && style !== "phases" && model.held && model.held.status !== "none";
        if (wantLabels) {
            const L = model.held as Limits;
            // Auto labels name the multiplier when it is not the conventional 3 sigma.
            // Each label carries its name alone (the same string with the value left out) for the fold.
            // The label draws the compact text (item 1); its tooltip and the chart's description keep 2 decimals.
            const lab = (kind: string, y: number, mk: (v: string) => string, v: number) => { const full = mk(fmtLimit(v, undefined, undefined, true)); limitLabels.push({ text: full, full, tip: mk(fmtLimit(v)), name: mk("").replace(/\s+/g, " ").trim(), y, kind }); };
            const lcl = (v: string) => sigmaText ? this.t("Label_LclSigma", v, sigmaText) : this.t("Label_Lcl", v);
            const uclT = (v: string) => sigmaText ? this.t("Label_UclSigma", v, sigmaText) : this.t("Label_Ucl", v);
            lab("ucl", yI(L.ucl), uclT, L.ucl);
            lab("mean", yI(L.mean), v => this.t("Label_Mean", v), L.mean);
            if (!L.floored) lab("lcl", yI(L.lcl), lcl, L.lcl);
            // Without the "Moving range" caption (short C) the MR limit says which limit it is (F7).
            const mrT = (v: string) => captions ? uclT(v) : sigmaText ? this.t("Label_MrUclSigma", v, sigmaText) : this.t("Label_MrUcl", v);
            if (imr) lab("mrucl", yM(L.mrUcl), mrT, L.mrUcl);
            // Fix round 12: the MR limit label's caption-free form (wider), for the labels-on fold
            // thresholds, so a fold does not open (and narrow the plot) when the captions appear.
            if (imr) { const w = sigmaText ? this.t("Label_MrUclSigma", fmtLimit(L.mrUcl, undefined, undefined, true), sigmaText) : this.t("Label_MrUcl", fmtLimit(L.mrUcl, undefined, undefined, true)); const wn = (sigmaText ? this.t("Label_MrUclSigma", "", sigmaText) : this.t("Label_MrUcl", "")).replace(/\s+/g, " ").trim(); mrWide.push(w, wn); }
        }
        let rightGutter = 4;
        // Fix round 5, item 4: when the labels would crowd the plot they fold, values first (names
        // only: "UCL", "Mean"), then names (none). A folded value stays in the label's accessible
        // name and tooltip; with every label gone the values ride in the chart's description.
        let limitFold = 0;
        const limitFull = limitLabels.map(l => l.full);
        const limitLabelsTip = limitLabels.map(l => l.tip);
        if (limitLabels.length) {
            const needOf = () => Math.ceil(Math.max(...limitLabels.map(l => mLabel(l.text)))) + 10;
            const room = indivH >= 2 * rowH;
            let need = needOf();
            if (LB) {
                // Fix round 12, item 1: with data labels on, the fold follows the width alone (its room
                // is kept even where the panel is too short to draw the labels), and a fold that opens
                // takes its room as margin first: the plot keeps the width it had just below the
                // threshold until the card has grown by what the wider gutter takes.
                const wide = (t: string | undefined) => t === undefined ? 0 : Math.ceil(mLabel(t)) + 10;
                // The fold's width thresholds (t0, t1) come from the MR limit's caption-free text (the
                // wider form), so they do not move when the captions appear with the height (a fold that
                // opened there narrowed the plot by 1 px at 308x231 -> 312x234); the gutter itself is
                // sized from the text actually drawn (sizing it from the wider text too moved the plot
                // and cost 11 R73 label drops in I-MR).
                const need0 = need, t0 = Math.max(need, wide(mrWide[0])) / GUTTER_SHARE;
                limitLabels.forEach(l => { l.text = l.name; });
                const need1 = needOf(), t1 = Math.max(need1, wide(mrWide[1])) / GUTTER_SHARE;
                const gAt = (w: number) => w >= t0 ? need0 : w >= t1 ? need1 : 4;
                let keep = box.w - leftGutter - gAt(box.w);
                for (const at of [t1, t0]) if (at <= box.w) keep = Math.max(keep, at - leftGutter - gAt(at * (1 - 1e-12)));
                limitFold = box.w >= t0 && box.w - leftGutter - need0 >= keep - 1e-9 ? 0 : box.w >= t1 && box.w - leftGutter - need1 >= keep - 1e-9 ? 1 : 2;
                if (limitFold === 0) limitLabels.forEach((l, k) => { l.text = limitFull[k]; });
                rightGutter = box.w - leftGutter - keep;
                if (limitFold === 2 || !room) { limitFold = 2; limitLabels.length = 0; }
            } else {
                if (room && need > box.w * GUTTER_SHARE) { limitFold = 1; limitLabels.forEach(l => { l.text = l.name; }); need = needOf(); }
                if (room && need <= box.w * GUTTER_SHARE) rightGutter = need; else { limitFold = 2; limitLabels.length = 0; }
            }
        }
        const plot = { x: box.x + leftGutter, y: plotTop, w: Math.max(10, box.w - leftGutter - rightGutter), h: avail };
        const xOf = n > 1 ? linear(0, n - 1, plot.x + 3, plot.x + plot.w - 3) : () => plot.x + plot.w / 2;
        const xs = pts.map((_, i) => xOf(i));
        const ys = pts.map(p => p.reading.state === "ok" ? yI(p.reading.value as number) : null);
        const edge = (i: number) => i <= 0 ? plot.x : i >= n ? plot.x + plot.w : (xs[i - 1] + xs[i]) / 2;
        const mrYs = imr ? model.mr.map(v => v === null || !Number.isFinite(v) ? null : Math.max(mrTop, yM(Math.min(v, mrDomHi)))) : [];
        const g: Geometry = { style: imr || style !== "imr" ? style : "held", box, plot, mrPanel: { y: mrTop, h: Math.max(0, mrBottom - mrTop) }, xs, ys, mrYs, hitR: [], layer: [], painted: [] };
        this.geom = g;

        // ── SVG ──────────────────────────────────────────────────────────────────────────────
        const svg = svgEl("svg", this.root, { width: W * fit, height: H * fit, viewBox: `0 0 ${W} ${H}`, class: "cc-svg", tabindex: 0, role: "group", focusable: "true" });
        svg.setAttribute("aria-roledescription", this.t("Aria_Role"));
        this.svg = svg;
        const summary = style === "phases"
            ? this.t("Aria_SummaryPhases", valueName, axisName, this.n(model.phases.length, "Count_Phases_One", "Count_Phases_Many"), this.n(model.beyondCount, "Count_Units_One", "Count_Units_Many"))
            : this.t("Aria_Summary", valueName, axisName, this.n(model.beyondCount, "Count_Units_One", "Count_Units_Many"));
        svg.setAttribute("aria-label", summary + (this.mrHidden ? " " + this.t("Aria_MrHidden") : "") + " " + this.t("Aria_Keys"));

        if (showTitle) {
            const align = String(ts.titleAlign.value || "left");
            const tr = truncateToWidth(ts.titleText.value, box.w, this.measurer(titleFont)), text = tr.text;
            const x = align === "center" ? box.x + box.w / 2 : align === "right" ? box.x + box.w : box.x;
            const te = svgEl("text", svg, {
                class: "cc-title", x: f2(x), y: f2(box.y + titleSize),
                "text-anchor": align === "center" ? "middle" : align === "right" ? "end" : "start",
                fill: this.titleColour(c), "font-family": ts.titleFontFamily.value || "Segoe UI, sans-serif",
                "font-size": titleSize, "font-weight": ts.titleBold.value ? 700 : 400,
                "font-style": ts.titleItalic.value ? "italic" : "normal", "text-decoration": ts.titleUnderline.value ? "underline" : "none",
            });
            te.textContent = text;
            // Fix round 13, item 1: a title shortened with an ellipsis carries its full text.
            if (tr.truncated) this.textTip(te, ts.titleText.value);
        }

        const hy = box.y + titleH;
        const visibleHeading: SVGTextElement[] = [];
        if (style !== "phases") {
            // Left: what happened; right: where the limits come from (or C's longest run).
            const lw = mHead(header.left);
            const left = truncateToWidth(header.left, box.w, mHead);
            const lt = svgEl("text", svg, { class: "cc-head", x: f2(box.x), y: f2(hy + headSize), "font-size": headSize, "font-weight": 700, fill: header.leftWarn ? c.signalText : (header.leftMuted ? c.muted : c.text) });
            lt.textContent = left.text;
            if (style === "imr") visibleHeading.push(lt);
            const room = box.w - Math.min(lw, box.w) - 14;
            const rightIsRun = style === "imr" && runRule && model.judged.runs.length > 0;
            const mR = rightIsRun ? mHead : mAxis;
            if (room >= 48) {
                const rt = truncateToWidth(header.right, room, rightIsRun ? this.measurer(`700 ${axisSize + 1}px Segoe UI, sans-serif`) : mR);
                const re = svgEl("text", svg, {
                    class: rightIsRun ? "cc-head-run" : "cc-head-from", x: f2(box.x + box.w - EDGE_INK), y: f2(hy + headSize), "text-anchor": "end",
                    "font-size": rightIsRun ? axisSize + 1 : axisSize, "font-weight": rightIsRun ? 700 : 500, fill: rightIsRun ? c.signalText : c.muted,
                });
                re.textContent = rt.text;
                if (style === "imr") visibleHeading.push(re);
                if (rt.truncated) this.textTip(re, header.right);
            }
        } else if (showChips) {
            chips.forEach((ch, k) => {
                const cx = box.x + k * chipW;
                const nw = mHead(ch.num) + 6;
                const nt = svgEl("text", svg, { class: "cc-chip-num", x: f2(cx), y: f2(hy + headSize), "font-size": headSize, "font-weight": 700, fill: c.bandText });
                nt.textContent = ch.num;
                const name = truncateToWidth(ch.name, Math.max(0, chipW - nw - 10), this.measurer(`600 ${headSize - 1}px Segoe UI, sans-serif`));
                const ne = svgEl("text", svg, { class: "cc-chip-name", x: f2(cx + nw), y: f2(hy + headSize), "font-size": headSize - 1, "font-weight": 600, fill: c.text });
                ne.textContent = name.text;
                if (name.truncated) this.textTip(ne, ch.name);
                if (chipTwoLines) {
                    const l2 = truncateToWidth(ch.line2, Math.max(0, chipW - 10), mAxis);
                    const le = svgEl("text", svg, { class: "cc-chip-limits", x: f2(cx), y: f2(hy + headRowH + axisSize), "font-size": axisSize, fill: c.muted });
                    le.textContent = l2.text;
                    if (l2.truncated) this.textTip(le, ch.line2);
                }
            });
        }

        // Grid and value axis (drawn over the baseline band, as the drawn look A has it). High
        // contrast: SOLID thin gridlines, so no dash pattern is shared with a limit line (M3).
        // Fix round 5, item 3: value-axis labels thin the way Power BI's own axes do (automatically;
        // Microsoft Learn: "Power BI determines interval spacing automatically"): every k-th tick
        // keeps its label, k the smallest step at which consecutive labels are a glyph line plus
        // 4 px apart, preferring a k that also keeps the top tick. Gridlines stay on every tick.
        const yPitch = Math.ceil(axisSize * 1.4) + 4;
        const yIn = dom.ticks.map((tv, k) => ({ k, y: yI(tv) })).filter(t => t.y >= indivTop - 0.5 && t.y <= indivBottom + 0.5);
        const yGap = yIn.length > 1 ? Math.abs(yIn[1].y - yIn[0].y) : Infinity;
        let yStep = 1;
        while (yStep < yIn.length - 1 && yGap * yStep < yPitch) yStep++;
        // The same spacing that also lands on the last tick, when one exists within a step or two.
        for (let k2 = yStep; k2 <= yStep + 2 && k2 <= Math.max(1, yIn.length - 1); k2++) if ((yIn.length - 1) % k2 === 0) { yStep = k2; break; }
        const yLabelled = new Set(yIn.filter((_, j) => j % yStep === 0).map(t => t.k));
        const drawGrid = () => {
            const grid = svgEl("g", svg, { class: "cc-grid", "pointer-events": "none", "data-y0": f2(indivTop), "data-y1": f2(indivBottom), "data-ystep": yStep });
            dom.ticks.forEach((tv, k) => {
                const y = yI(tv);
                if (y < indivTop - 0.5 || y > indivBottom + 0.5) return;
                // High contrast (F3): every line is the one foreground colour, so a gridline a few px
                // from the mean reads as a second mean. No plot gridlines; short ticks outside the plot.
                if (!c.hc) svgEl("line", grid, { class: "cc-gridline", x1: f2(plot.x), x2: f2(plot.x + plot.w), y1: f2(y), y2: f2(y), stroke: c.track, "stroke-width": 1 });
                else if (showY) svgEl("line", grid, { class: "cc-ytick", x1: f2(plot.x - 4), x2: f2(plot.x), y1: f2(y), y2: f2(y), stroke: c.hcFg, "stroke-width": 1 });
                if (showY && yLabelled.has(k)) {
                    const lt = svgEl("text", grid, { class: "cc-ylabel", x: f2(plot.x - 6), y: f2(y + axisSize * 0.35), "text-anchor": "end", fill: c.axis, "font-size": axisSize });
                    lt.textContent = yText[k];
                }
            });
        };

        // Style backgrounds: A's baseline shading, B's phase bands.
        const bands = svgEl("g", svg, { class: "cc-bands", "pointer-events": "none" });
        if (style !== "phases" && model.baseline && model.baseline.end > model.baseline.start) {
            const b = model.baseline;
            const L = edge(b.start), R = edge(b.end);
            // High contrast: a dash-dot outline no limit, gridline or hover guide uses (M3).
            svgEl("rect", bands, { class: "cc-baseline", x: f2(L), y: f2(indivTop), width: f2(Math.max(0, R - L)), height: f2(Math.max(0, indivBottom - indivTop)), fill: c.baseFill, "fill-opacity": c.hc ? 0 : c.baseOpacity, stroke: c.hc ? c.hcFg : "none", "stroke-dasharray": c.hc ? "8 2 2 2" : "" });
            // The word sits in the label strip above its band (C: after the caption), left-aligned
            // to the band, and only when it fits inside the band's width.
            if (strip) {
                const word = this.t("Label_Baseline");
                const bw = this.measurer(`600 ${axisSize - 0.5}px Segoe UI, sans-serif`)(word) * 1.08;
                const capEnd = style === "imr" ? plot.x + Math.min(mAxis(valueName), plot.w) + 12 : -Infinity;
                const wx = Math.max(L + 4, capEnd);
                if (wx + bw <= R - 4) {
                    const bt = svgEl("text", bands, { class: "cc-baseline-label", x: f2(wx), y: f2(labelBase(indivTop)), "font-size": axisSize - 0.5, "font-weight": 600, "letter-spacing": "0.08em", fill: c.muted });
                    bt.textContent = word;
                    // At some compact I-MR sizes the strip exists, but the upper, left-aligned
                    // baseline word still shares the header line. Use the actual rendered text
                    // boxes (not a viewport threshold) and keep the band and plot unchanged.
                    if (visibleHeading.length) {
                        const bounds = bt.getBoundingClientRect();
                        if (visibleHeading.some(e => {
                            const h = e.getBoundingClientRect();
                            return Math.min(bounds.right, h.right) > Math.max(bounds.left, h.left)
                                && Math.min(bounds.bottom, h.bottom) > Math.max(bounds.top, h.top);
                        })) {
                            bt.remove();
                            const sr = document.createElement("span");
                            sr.className = "cc-sr cc-baseline-sr";
                            sr.textContent = word;
                            this.root.appendChild(sr);
                        }
                    }
                }
            }
        }
        drawGrid();
        const lines = svgEl("g", svg, { class: "cc-limits", "pointer-events": "none" });
        // B draws each band's limits in the band (accent) colour, as drawn, unless the author set a
        // limit colour explicitly.
        const limitExplicit = (s.lines.limitColor.value?.value || DEFAULTS.limitColor).toLowerCase() !== DEFAULTS.limitColor;
        const limitStroke = style === "phases" && !limitExplicit ? c.bandLine : c.limit;
        // Fix round 13, item 4 (review 12 L3: MR bars at 0.55 composited to 2.15:1 on white, phase
        // limit lines on a bare page 2.17:1): a default-coloured mark is judged as the reader sees it,
        // its colour at its opacity over the surface (and over the band tint it crosses); its opacity
        // rises in 0.05 steps until that reads >= 3:1. An explicitly set colour keeps its opacity.
        const isHex = (v: string) => /^#[0-9a-f]{3}([0-9a-f]{3})?$/i.test(v);
        const opFor = (col: string, base: number, explicit: boolean, under: string[]): number => {
            if (c.hc || explicit || !isHex(col)) return base;
            for (let o = base; o < 1 - 1e-9; o = Math.round((o + 0.05) * 100) / 100) if (under.every(u => contrastRatio(mix(u, col, o), u) >= 3)) return o;
            return 1;
        };
        const explicitOf = (v: string | undefined, def: string) => (v || def).trim().toLowerCase() !== def.toLowerCase();
        const seriesExplicit = explicitOf(s.lines.seriesColor.value?.value, DEFAULTS.seriesColor);
        const centreExplicit = explicitOf(s.lines.centreColor.value?.value, DEFAULTS.centreColor);
        const under = [c.surface];
        if (style === "phases" && isHex(c.band)) under.push(mix(c.surface, c.band, 0.1));
        else if (hasBaseline && isHex(c.baseFill)) under.push(mix(c.surface, c.baseFill, c.baseOpacity));
        const limitOp = opFor(limitStroke, 0.8, limitExplicit, under), centreOp = opFor(c.centre, 0.75, centreExplicit, under);
        const mrOp = opFor(c.series, 0.55, seriesExplicit, [c.surface]);
        const limitLine = (cls: string, x1: number, x2: number, y: number, prov: boolean) =>
            svgEl("line", lines, { class: cls, x1: f2(x1), x2: f2(x2), y1: f2(y), y2: f2(y), stroke: limitStroke, "stroke-width": 1.3, "stroke-dasharray": prov ? "2 3" : "4 3", "stroke-opacity": c.hc ? 1 : limitOp });
        if (style === "phases") {
            model.phases.forEach((ph, k) => {
                const L = ph.limits;
                const x1 = edge(ph.seg.start), x2 = edge(ph.seg.end);
                if (k > 0) svgEl("line", bands, { class: "cc-divider", x1: f2(x1), x2: f2(x1), y1: f2(indivTop - 4), y2: f2(indivBottom), stroke: c.muted, "stroke-opacity": c.hc ? 1 : 0.5 });
                if (L.status === "none") return;
                const yu = yI(L.ucl), yl = L.floored ? indivBottom : yI(L.lcl);
                svgEl("rect", bands, { class: "cc-band", x: f2(x1 + 1), y: f2(yu), width: f2(Math.max(0, x2 - x1 - 2)), height: f2(Math.max(0, yl - yu)), fill: c.hc ? "none" : c.band, "fill-opacity": c.hc ? 0 : 0.1 });
                limitLine("cc-ucl", x1 + 1, x2 - 1, yu, L.status === "provisional");
                if (!L.floored) limitLine("cc-lcl", x1 + 1, x2 - 1, yl, L.status === "provisional");
                svgEl("line", lines, { class: "cc-mean", x1: f2(x1 + 1), x2: f2(x2 - 1), y1: f2(yI(L.mean)), y2: f2(yI(L.mean)), stroke: c.centre, "stroke-width": 1.3, "stroke-opacity": c.hc ? 1 : centreOp });
            });
            // Phase numbers in the label strip, each above its own band (kept when the chips give way).
            if (strip) model.phases.forEach(ph => {
                const x1 = edge(ph.seg.start), x2 = edge(ph.seg.end);
                const num = this.num(ph.seg.index + 1);
                if (x2 - x1 >= mHead(num) + 8) {
                    const te = svgEl("text", bands, { class: "cc-phase-num", x: f2(x1 + 4), y: f2(labelBase(indivTop)), "font-size": axisSize, "font-weight": 700, fill: c.bandText });
                    te.textContent = num;
                }
            });
        } else if (model.held && model.held.status !== "none") {
            const L = model.held;
            const prov = L.status === "provisional";
            svgEl("line", lines, { class: "cc-mean", x1: f2(plot.x), x2: f2(plot.x + plot.w), y1: f2(yI(L.mean)), y2: f2(yI(L.mean)), stroke: c.centre, "stroke-width": 1.2, "stroke-opacity": c.hc ? 1 : centreOp });
            limitLine("cc-ucl", plot.x, plot.x + plot.w, yI(L.ucl), prov);
            if (!L.floored) limitLine("cc-lcl", plot.x, plot.x + plot.w, yI(L.lcl), prov);
        }

        // Limit labels in the right gutter, stacked so they never touch.
        if (limitFull.length && limitFold === 2) {
            const de = svgEl("desc", svg, { class: "cc-limits-desc" });
            de.textContent = limitLabelsTip.join(", ");
        }
        if (limitLabels.length) {
            const lg = svgEl("g", svg, { class: "cc-limit-labels", "pointer-events": "none", "data-fold": limitFold });
            const folded = (te: SVGElement, l: { text: string; full: string; tip: string }) => {
                if (l.text === l.full) return;
                te.setAttribute("pointer-events", "auto");
                this.textTip(te, l.tip);
            };
            const indivLabels = limitLabels.filter(l => l.kind !== "mrucl");
            const placed = stackLabels(indivLabels.map(l => l.y), axisSize + 3, indivTop + axisSize * 0.4, indivBottom - axisSize * 0.4);
            indivLabels.forEach((l, k) => {
                const te = svgEl("text", lg, { class: `cc-label-${l.kind}`, x: f2(plot.x + plot.w + 8), y: f2(placed[k] + axisSize * 0.35), "font-size": axisSize, "font-weight": 600, fill: l.kind === "mean" ? c.muted : c.text });
                te.textContent = l.text;
                folded(te, l);
            });
            const mrl = limitLabels.find(l => l.kind === "mrucl");
            if (mrl && mrBottom - mrTop >= axisSize + 2) {
                const y = Math.max(mrTop + axisSize * 0.4, Math.min(mrBottom - axisSize * 0.4, mrl.y));
                const te = svgEl("text", lg, { class: "cc-label-mrucl", x: f2(plot.x + plot.w + 8), y: f2(y + axisSize * 0.35), "font-size": axisSize, "font-weight": 600, fill: c.text });
                te.textContent = mrl.text;
                folded(te, mrl);
            }
        }

        // Hover overlay under the marks: owns hover, click and the point menu.
        const ovTop = Math.min(indivTop, plotTop), ovBottom = imr ? mrBottom : indivBottom;
        const overlay = svgEl("rect", svg, { class: "cc-overlay", x: f2(plot.x - 3), y: f2(ovTop), width: f2(plot.w + 6), height: f2(Math.max(0, ovBottom - ovTop)), fill: "transparent" });

        // Series: runs of consecutive numeric points; B also breaks at each phase boundary.
        const series = svgEl("g", svg, { class: "cc-series", "pointer-events": "none" });
        if (c.seriesFilter !== "none") series.style.filter = c.seriesFilter;
        const lw = Math.max(0.5, Math.min(6, Number(s.lines.lineWidth.value) || DEFAULTS.lineWidth));
        let d = "", run: number[] = [];
        const isolated: number[] = [];
        const flush = () => {
            if (run.length === 1) isolated.push(run[0]);
            else if (run.length > 1) d += run.map((i, k) => `${k ? "L" : "M"}${f2(xs[i])} ${f2(ys[i] as number)}`).join("");
            run = [];
        };
        const segOf = new Array<number>(n);
        model.segs.forEach(sg => { for (let i = sg.start; i < sg.end; i++) segOf[i] = sg.index; });
        for (let i = 0; i < n; i++) {
            if (ys[i] === null) { flush(); continue; }
            if (style === "phases" && run.length && segOf[i] !== segOf[run[run.length - 1]]) flush();
            run.push(i);
        }
        flush();
        if (d) svgEl("path", series, { class: "cc-line", d, fill: "none", stroke: c.series, "stroke-width": f2(lw), "stroke-linejoin": "round", "stroke-linecap": "round" });
        const spacing = n > 1 ? plot.w / (n - 1) : plot.w;
        const dots = !!s.lines.showPoints.value && spacing >= 4;
        const marks = svgEl("g", series, { class: "cc-points" });
        // Fix round 11, item 5: the footprint each point paints (signal markers below: radius plus
        // half the stroke), read back by the pointer fallback.
        g.hitR = pts.map((_, i) => {
            const f = model.judged.flags[i];
            if (isSignal(f)) return f.beyond ? (c.hc ? 4.5 + 0.75 : 4) : 3.6 + 0.8;
            if (isolated.includes(i)) return lw + 1;
            return dots ? 2 : lw / 2;
        });
        g.layer = pts.map((_, i) => isSignal(model.judged.flags[i]) ? 1 : 0);
        g.painted = pts.map((_, i) => ys[i] !== null && (isSignal(model.judged.flags[i]) || dots || isolated.includes(i)));
        for (let i = 0; i < n; i++) {
            if (ys[i] === null) continue;
            const f = model.judged.flags[i];
            if (isSignal(f)) continue;
            if (dots || isolated.includes(i)) svgEl("circle", marks, { class: isolated.includes(i) ? "cc-point cc-isolated" : "cc-point", cx: f2(xs[i]), cy: f2(ys[i] as number), r: isolated.includes(i) ? f2(lw + 1) : 2, fill: c.series });
        }

        // C: the moving-range panel.
        if (imr) {
            const mrG = svgEl("g", svg, { class: "cc-mr", "pointer-events": "none" });
            svgEl("line", mrG, { class: "cc-mr-base", x1: f2(plot.x), x2: f2(plot.x + plot.w), y1: f2(mrBottom), y2: f2(mrBottom), stroke: c.track });
            const bw = Math.max(1, Math.min(4.4, spacing * 0.6));
            const L = model.held && model.held.status !== "none" ? model.held : null;
            // More points than pixels: ordinary bars collapse to one bar per pixel column at the
            // column's largest range (what the eye could see anyway); signal bars stay individual.
            // 30,000 separate rects cost ~1 s per update (tests/timing.py).
            const dense = n > plot.w;
            const colMax = new Map<number, number>();
            // More than DENSE_SIGNALS signal bars (fix round 3, item 2): as the individuals panel,
            // one path at each pixel column's largest signalling range, data-count keeping the
            // number of signals it stands for (30,000 rects cost over a second per update).
            let nMrSig = 0;
            for (let i = 0; i < n; i++) if (model.mr[i] !== null && model.judged.flags[i].mrBeyond) nMrSig++;
            const denseSig = nMrSig > DENSE_SIGNALS;
            const sigMax = new Map<number, number>();
            for (let i = 0; i < n; i++) {
                const v = model.mr[i];
                if (v === null) continue;
                const hi = model.judged.flags[i].mrBeyond;
                if ((dense && !hi) || (denseSig && hi)) {
                    const col = Math.floor(xs[i]);
                    const m = hi ? sigMax : colMax;
                    if (!(m.get(col) >= v)) m.set(col, v);
                    continue;
                }
                const y = Math.max(mrTop, yM(Math.min(v, mrDomHi)));
                svgEl("rect", mrG, { class: hi ? "cc-mr-bar cc-mr-signal" : "cc-mr-bar", "data-row": pts[i].row, x: f2(xs[i] - bw / 2), y: f2(y), width: f2(bw), height: f2(Math.max(0.5, mrBottom - y)), fill: hi ? c.signal : c.series, "fill-opacity": hi || c.hc ? 1 : mrOp, rx: bw >= 3 ? 1 : 0 });
            }
            if (dense && colMax.size) {
                let d = "";
                colMax.forEach((v, col) => { d += `M${col} ${f2(mrBottom)}V${f2(yM(Math.min(v, mrDomHi)))}h1V${f2(mrBottom)}Z`; });
                svgEl("path", mrG, { class: "cc-mr-dense", d, fill: c.series, "fill-opacity": c.hc ? 1 : mrOp });
            }
            if (denseSig && sigMax.size) {
                let d = "";
                const w = Math.max(1, Math.min(bw, 2));
                sigMax.forEach((v, col) => { d += `M${col} ${f2(mrBottom)}V${f2(Math.min(mrBottom - 0.5, yM(Math.min(v, mrDomHi))))}h${w}V${f2(mrBottom)}Z`; });
                svgEl("path", mrG, { class: "cc-mr-signal-dense", "data-count": nMrSig, d, fill: c.signal, "fill-opacity": 1 });
            }
            if (L) svgEl("line", mrG, { class: "cc-mr-ucl", x1: f2(plot.x), x2: f2(plot.x + plot.w), y1: f2(yM(L.mrUcl)), y2: f2(yM(L.mrUcl)), stroke: limitStroke, "stroke-width": 1.3, "stroke-dasharray": L.status === "provisional" ? "2 3" : "4 3", "stroke-opacity": c.hc ? 1 : opFor(limitStroke, 0.8, limitExplicit, [c.surface]) });
            if (captions) {
                const c1 = svgEl("text", svg, { class: "cc-caption", x: f2(plot.x), y: f2(labelBase(indivTop)), "font-size": axisSize, fill: c.muted });
                c1.textContent = truncateToWidth(valueName, plot.w, mAxis).text;
                const c2 = svgEl("text", svg, { class: "cc-caption", x: f2(plot.x), y: f2(labelBase(mrTop)), "font-size": axisSize, fill: c.muted });
                c2.textContent = truncateToWidth(this.t("Caption_MovingRange"), plot.w, mAxis).text;
            }
            if (runRule) {
                const rg = svgEl("g", svg, { class: "cc-runs", "pointer-events": "none" });
                model.judged.runs.forEach((r, k) => {
                    svgEl("rect", rg, { class: "cc-run", x: f2(xs[r.start] - 3), y: f2(indivBottom + 5), width: f2(xs[r.end] - xs[r.start] + 6), height: 3, rx: 1.5, fill: c.signal });
                    if (k === 0) {
                        const label = this.t("Label_RunFrom", this.shortAxis(pts[r.start], dateAxis, grain));
                        const w = this.measurer(`600 ${axisSize}px Segoe UI, sans-serif`)(label);
                        if (xs[r.start] - 7 - w >= plot.x) {
                            // Glyph top LABEL_CLEAR px under the panel's bottom edge (a dot there reaches 4.5 px).
                            const te = svgEl("text", rg, { class: "cc-run-label", x: f2(xs[r.start] - 7), y: f2(indivBottom + LABEL_CLEAR + axisSize * 0.95), "text-anchor": "end", "font-size": axisSize, "font-weight": 600, fill: c.signalText });
                            te.textContent = label;
                        }
                    }
                });
            }
        }

        // Signals on top: beyond a limit = filled; a pattern rule only = ring. One colour: a signal
        // says the process changed, never whether the change is good or bad.
        const sigG = svgEl("g", svg, { class: "cc-signals", "pointer-events": "none" });
        if (c.signalFilter !== "none") sigG.style.filter = c.signalFilter;
        // More than DENSE_SIGNALS signals (F8): one path per kind instead of one circle each, and a
        // dot that would land on an already-drawn one (same half-pixel) is not drawn twice; the
        // path's data-count keeps the number it stands for. The group takes no pointer events, so
        // nothing is lost: hover, click and the menu go through the overlay by nearest point.
        let nSig = 0;
        for (let i = 0; i < n; i++) if (ys[i] !== null && isSignal(model.judged.flags[i])) nSig++;
        if (nSig > DENSE_SIGNALS) {
            const dot = (r: number) => { const seen = new Set<number>(); let d = "", k = 0; return {
                add: (x: number, y: number) => { k++; const key = Math.round(x * 2) * 100000 + Math.round(y * 2); if (seen.has(key)) return; seen.add(key); d += `M${f2(x - r)} ${f2(y)}a${r} ${r} 0 1 0 ${2 * r} 0a${r} ${r} 0 1 0 ${-2 * r} 0`; },
                d: () => d, count: () => k }; };
            const beyond = dot(c.hc ? 4.5 : 4), ring = dot(3.6);
            for (let i = 0; i < n; i++) {
                const f = model.judged.flags[i];
                if (ys[i] === null || !isSignal(f)) continue;
                (f.beyond ? beyond : ring).add(xs[i], ys[i] as number);
            }
            if (beyond.count()) svgEl("path", sigG, { class: "cc-signal-dense", "data-count": beyond.count(), d: beyond.d(), fill: c.signal, stroke: c.hc ? c.hcFg : "none", "stroke-width": c.hc ? 1.5 : 0 });
            if (ring.count()) svgEl("path", sigG, { class: "cc-signal-dense cc-signal-dense-pattern", "data-count": ring.count(), d: ring.d(), fill: c.surface, stroke: c.signal, "stroke-width": 1.6 });
        } else for (let i = 0; i < n; i++) {
            const f = model.judged.flags[i];
            if (ys[i] === null || !isSignal(f)) continue;
            if (f.beyond) svgEl("circle", sigG, { class: "cc-signal", "data-row": pts[i].row, cx: f2(xs[i]), cy: f2(ys[i] as number), r: c.hc ? 4.5 : 4, fill: c.signal, stroke: c.hc ? c.hcFg : "none", "stroke-width": c.hc ? 1.5 : 0 });
            else svgEl("circle", sigG, { class: "cc-signal-pattern", "data-row": pts[i].row, cx: f2(xs[i]), cy: f2(ys[i] as number), r: 3.6, fill: c.surface, stroke: c.signal, "stroke-width": 1.6 });
        }

        // Fix round 5, item 2: data labels (off by default) under a native-style Label density.
        if (s.dataLabels.show.value) this.drawDataLabels(svg, c, {
            pts, xs, ys, n, flags: model.judged.flags, density: labelDensity(s.dataLabels.density.value),
            panel: { x0: plot.x, x1: plot.x + plot.w, y0: indivTop, y1: indivBottom },
            size: axisSize, dots, lw, isolated: new Set(isolated), hc: c.hc,
            // The line is drawn k -> k + 1 only within a phase in Stepped phase bands (fix round 6).
            joined: (k: number) => !(style === "phases" && segOf[k] !== segOf[k + 1]),
            text: pointText,
        });

        this.selectionLayer = svgEl("g", svg, { class: "cc-selection", "pointer-events": "none" });
        this.hoverLayer = svgEl("g", svg, { class: "cc-hover", "pointer-events": "none" });

        // x axis.
        if (showX) this.drawXAxis(svg, c, pts, xs, box, xAxisY, axisSize, mAxis, dateAxis, times, grain);

        // B footer: the signal count and provisional phases.
        if (style === "phases") {
            // Fix round 9, item 2 (review 9 finding 2): the baseline leaves the font's descent
            // (about 0.24 em) and a pixel inside the footer row; headSize + 4 put the descenders of
            // "No points beyond their phase limits" one pixel past the bottom edge at zero padding.
            const fy = footerTop + bFooter - Math.ceil(headSize * 0.3);
            const total = model.beyondCount;
            const leftText = beyondText(total, true) + (patternOnly > 0 ? this.t("Head_Pattern", patternOnly) : "");
            const lt = truncateToWidth(leftText, box.w, mHead);
            const le = svgEl("text", svg, { class: "cc-head", x: f2(box.x), y: f2(fy), "font-size": headSize, "font-weight": 700, fill: model.signalCount > 0 ? c.signalText : c.text });
            le.textContent = lt.text;
            const prov = model.phases.filter(p => p.limits.status === "provisional").map(p => p.seg.index + 1);
            if (prov.length) {
                const txt = prov.length === 1 ? this.t("Foot_Provisional_One", prov[0]) : this.t("Foot_Provisional_Many", prov.map(k => this.num(k)).join(", "));
                const room = box.w - Math.min(mHead(leftText), box.w) - 14;
                if (room >= 48) {
                    const rt = truncateToWidth(txt, room, mAxis);
                    const re = svgEl("text", svg, { class: "cc-foot-prov", x: f2(box.x + box.w - EDGE_INK), y: f2(fy), "text-anchor": "end", "font-size": axisSize, fill: c.muted });
                    re.textContent = rt.text;
                    if (rt.truncated) this.textTip(re, txt);
                }
            }
        }

        // Footer notices: each truncated to the width (full text in its tooltip); beyond the budget
        // the last row collapses into a focusable "+k more" whose tooltip lists every notice.
        const foot = svgEl("g", svg, { class: "cc-footer" });
        const nTop = footerTop + bFooter;
        for (let k = 0; k < footN; k++) {
            const y = nTop + k * rowH + axisSize + 2;
            const collapse = k === footN - 1 && notices.length > footN;
            const text = collapse ? this.t("Notice_More", notices.length - k) : notices[k];
            const tr = truncateToWidth(text, box.w, mAxis);
            const te = svgEl("text", foot, { class: collapse ? "cc-notice cc-notice-more" : "cc-notice", x: f2(box.x), y: f2(y), "font-size": axisSize, fill: c.muted });
            te.textContent = tr.text;
            if (collapse) {
                te.setAttribute("tabindex", "0");
                te.setAttribute("role", "button");
                te.setAttribute("aria-label", notices.slice(k).join(" "));
                this.textTip(te, notices.slice(k).join("\n"), notices.slice(k));
            } else if (tr.truncated) this.textTip(te, text);
        }

        // Screen-reader live region for the keyboard cursor.
        const live = document.createElement("div");
        live.className = "cc-live";
        live.setAttribute("aria-live", "polite");
        this.root.appendChild(live);
        this.live = live;

        this.bindInteractions(svg, overlay, pts);
        this.applySelection();
    }

    private shortAxis(p: Point, dateAxis: boolean, grain: Grain): string {
        const locale = this.host.locale || "en-US";
        if (!dateAxis) return p.axisRaw === null || p.axisRaw === undefined ? this.t("Blank_Category") : typeof p.axisRaw === "number" ? formatModelNumber(p.axisRaw, null, locale) : String(p.axisRaw);
        const d = new Date(p.t as number);
        try {
            if (grain === "month") return new Intl.DateTimeFormat(locale, { month: "short", year: "numeric" }).format(d);
            if (grain === "year") return String(d.getFullYear());
            return new Intl.DateTimeFormat(locale, { day: "numeric", month: "short" }).format(d);
        } catch { return d.toISOString().slice(0, 10); }
    }

    /** Point value labels. Candidates in priority order: readings beyond a limit, then pattern
     *  signals, then ordinary readings, each spread first-last-midpoints (a bisection order) so any
     *  prefix covers the series evenly. Density sets how much of the ordinary list is tried (0%: none,
     *  100%: all); flagged readings are always tried. A label is placed above, else below, its point
     *  and only where its box stays inside the individuals panel and clear of every placed label,
     *  the series line, every marker and every drawn line (limits, means, dividers) and text.
     *  Greedy in a fixed order, so raising the density only appends attempts: never fewer labels.
     *  A label whose legal spots are all taken may move one placed label to another of its legal
     *  spots (fix round 6); a placed label is never removed. */
    private drawDataLabels(svg: SVGSVGElement, c: Colours, o: {
        pts: Point[]; xs: number[]; ys: (number | null)[]; n: number; flags: Flags[]; density: number;
        panel: { x0: number; x1: number; y0: number; y1: number }; size: number; dots: boolean; lw: number;
        isolated: Set<number>; hc: boolean; text: (i: number) => string; joined: (k: number) => boolean;
    }): void {
        const { xs, ys, n, flags, panel, size } = o;
        type Box = { x0: number; y0: number; x1: number; y1: number };
        const GAP = 2, CLEAR = 1.5, ON_LINE = 0.5, h = Math.ceil(size * 1.2);
        // Obstacles already drawn: lines (not gridlines) and texts inside the panel.
        const segs: [number, number, number, number, number][] = [];
        svg.querySelectorAll("line").forEach(l => {
            const cls = l.getAttribute("class") || "";
            if (/cc-gridline|cc-mr/.test(cls)) return;
            const a = +(l.getAttribute("x1") || 0), b = +(l.getAttribute("y1") || 0), cc = +(l.getAttribute("x2") || 0), d = +(l.getAttribute("y2") || 0);
            segs.push([a, b, cc, d, (+(l.getAttribute("stroke-width") || 1)) / 2 + CLEAR]);
        });
        const texts: Box[] = [];
        svg.querySelectorAll("text").forEach(t => {
            try { const bb = (t as SVGTextElement).getBBox(); if (bb.width > 0) texts.push({ x0: bb.x, y0: bb.y, x1: bb.x + bb.width, y1: bb.y + bb.height }); } catch { /* not rendered */ }
        });
        const hit = (a: Box, b: Box, g: number) => a.x0 < b.x1 + g && b.x0 < a.x1 + g && a.y0 < b.y1 + g && b.y0 < a.y1 + g;
        // Segment within distance pad of the box: clip the segment against the padded box.
        const segHit = (bx: Box, x1: number, y1: number, x2: number, y2: number, pad: number): boolean => {
            const L = bx.x0 - pad, R = bx.x1 + pad, T = bx.y0 - pad, B = bx.y1 + pad;
            let t0 = 0, t1 = 1;
            const dx = x2 - x1, dy = y2 - y1;
            const clip = (p: number, q: number): boolean => {
                if (p === 0) return q >= 0;
                const r = q / p;
                if (p < 0) { if (r > t1) return false; if (r > t0) t0 = r; } else { if (r < t0) return false; if (r < t1) t1 = r; }
                return true;
            };
            return clip(-dx, x1 - L) && clip(dx, R - x1) && clip(-dy, y1 - T) && clip(dy, B - y1) && t0 <= t1;
        };
        const lower = (x: number) => { let lo = 0, hi = n; while (lo < hi) { const m = (lo + hi) >> 1; if (xs[m] < x) lo = m + 1; else hi = m; } return lo; };
        const radius = (i: number) => {
            const f = flags[i];
            if (isSignal(f)) return f.beyond ? (o.hc ? 6 : 4) : 4.4;
            if (o.isolated.has(i)) return o.lw + 1;
            return o.dots ? 2 : o.lw / 2;
        };
        // Fix round 12 (timing): each point's clearance radius and whether its line runs on to the next
        // point, read once per call (both pure in the point for this drawing); clearOfSeries scans
        // about a thousand points per spot on a dense card and called both helpers for each.
        const radOf = new Float64Array(n), joinOf = new Uint8Array(n);
        for (let k = 0; k < n; k++) { radOf[k] = radius(k) + CLEAR; joinOf[k] = k + 1 < n && o.joined(k) ? 1 : 0; }
        const clearOfSeries = (bx: Box): boolean => {
            const pad = Math.max(o.lw / 2, 1) + CLEAR;
            for (let k = Math.max(0, lower(bx.x0 - 8) - 1); k < n && xs[k] <= bx.x1 + 8; k++) {
                const y = ys[k];
                if (y === null) continue;
                const r = radOf[k];
                const nx = Math.max(bx.x0, Math.min(bx.x1, xs[k])), ny = Math.max(bx.y0, Math.min(bx.y1, y));
                if ((nx - xs[k]) ** 2 + (ny - y) ** 2 < r * r) return false;
                const y2 = joinOf[k] ? ys[k + 1] : null;
                if (y2 !== null && segHit(bx, xs[k], y, xs[k + 1], y2, pad)) return false;
            }
            return true;
        };
        // Bisection order: first, last, then midpoints breadth-first.
        const spread = (list: number[]): number[] => {
            if (list.length <= 2) return list.slice();
            const out = [list[0], list[list.length - 1]];
            let q: [number, number][] = [[0, list.length - 1]];
            while (q.length) {
                const nq: [number, number][] = [];
                for (const [a, b] of q) { if (b - a < 2) continue; const m = (a + b) >> 1; out.push(list[m]); nq.push([a, m], [m, b]); }
                q = nq;
            }
            return out;
        };
        const beyond: number[] = [], pattern: number[] = [], plain: number[] = [];
        for (let i = 0; i < n; i++) {
            if (ys[i] === null || o.pts[i].reading.state !== "ok") continue;
            const f = flags[i];
            (f.beyond ? beyond : isSignal(f) ? pattern : plain).push(i);
        }
        const plainN = Math.round(plain.length * o.density / 100);
        // Never more attempts than could ever fit along the panel (a label is at least ~2 glyphs).
        const maxTry = Math.max(4, Math.ceil((panel.x1 - panel.x0) / Math.max(4, size)) * 4);
        const order = [...spread(beyond), ...spread(pattern), ...spread(plain).slice(0, plainN)].slice(0, maxTry);
        const mNorm = this.measurer(`${size}px Segoe UI, sans-serif`), mBold = this.measurer(`600 ${size}px Segoe UI, sans-serif`);
        // Fix round 6: a label that finds every legal spot taken may move ONE label already placed to
        // another of that label's legal spots (rows are never dropped, so a higher density still
        // only adds labels, and flagged readings, placed first, are never displaced by ordinary
        // ones). Without it, a flagged label's first spot could block the next flagged reading at
        // one size and not the next: a larger visual showing fewer labels.
        const placed: Box[] = [];
        const lab: { i: number; flagged: boolean; txt: string; spots: Box[] }[] = [];
        const missed: { i: number; flagged: boolean; txt: string; spots: Box[] }[] = [];
        const g = svgEl("g", svg, { class: "cc-dlabels", "pointer-events": "none", "aria-hidden": "true", "data-density": o.density });
        for (const i of order) {
            const flagged = isSignal(flags[i]);
            const txt = o.text(i);
            const w = Math.ceil((flagged ? mBold : mNorm)(txt)) + 2;
            const x = xs[i], y = ys[i] as number, r = radius(i) + GAP;
            // Above (below for a reading beyond the lower limit), then the other side, then beside the
            // point (right, then left) held inside the panel: a reading at the panel's top edge.
            const up = flags[i].beyond !== "below";
            const cy = Math.max(panel.y0 + h / 2, Math.min(panel.y1 - h / 2, y));
            const spots: Box[] = [
                { x0: x - w / 2, x1: x + w / 2, y0: up ? y - r - h : y + r, y1: up ? y - r : y + r + h },
                { x0: x - w / 2, x1: x + w / 2, y0: up ? y + r : y - r - h, y1: up ? y + r + h : y - r },
                { x0: x + r, x1: x + r + w, y0: cy - h / 2, y1: cy + h / 2 },
                { x0: x - r - w, x1: x - r, y0: cy - h / 2, y1: cy + h / 2 },
                // Above-right and above-left (below for a low reading), then lifted clear of a
                // shallow line: on a wide panel the line runs flat and crowds the first spots.
                { x0: x, x1: x + w, y0: up ? y - r - h : y + r, y1: up ? y - r : y + r + h },
                { x0: x - w, x1: x, y0: up ? y - r - h : y + r, y1: up ? y - r : y + r + h },
                { x0: x - w / 2, x1: x + w / 2, y0: up ? y - r - h * 1.6 : y + r + h * 0.6, y1: up ? y - r - h * 0.6 : y + r + h * 1.6 },
                { x0: x - w / 2, x1: x + w / 2, y0: up ? y + r + h * 0.6 : y - r - h * 1.6, y1: up ? y + r + h * 1.6 : y - r - h * 0.6 },
            ];
            // The spots legal against everything but the other labels, in preference order. `onLine`:
            // how close to a limit line a point may sit and still count as on it (see below).
            // Fix round 12 (timing): the checks that do not depend on `onLine` (panel edge, texts,
            // segments, the series) are pure in the spot, so each is computed at most once per spot of
            // THIS reading and shared by the strict filter and the tolerant one for a reading left out
            // (round 11 ran all of them twice). Same checks, same order: the result is unchanged. The
            // memo lives inside this reading's iteration only, never across readings or updates.
            const baseOk: (boolean | undefined)[] = [], seriesOk: (boolean | undefined)[] = [];
            const legalAt = (onLine: number) => spots.filter((bx, si) => {
                let base = baseOk[si];
                if (base === undefined) {
                    base = baseOk[si] = !(bx.x0 < panel.x0 || bx.x1 > panel.x1 || bx.y0 < panel.y0 || bx.y1 > panel.y1)
                        && !texts.some(t => hit(t, bx, GAP)) && !segs.some(sg => segHit(bx, sg[0], sg[1], sg[2], sg[3], sg[4]));
                }
                if (!base) return false;
                // Never across a limit or mean line from its point: a label past the LCL reads as a
                // value beyond it.
                const mx = (bx.x0 + bx.x1) / 2, my = (bx.y0 + bx.y1) / 2;
                const pt: Box = { x0: Math.min(x, mx), x1: Math.max(x, mx), y0: Math.min(y, my), y1: Math.max(y, my) };
                // Fix round 11, item 2: a point drawn ON the line (within ON_LINE px: a reading a hair past
                // a limit) is on both sides of it; whether its label crossed the line was decided by
                // sub-pixel rounding that changes with the card's size (445x258 lost four labels 410x237 had).
                if (segs.some(sg => sg[1] === sg[3] && sg[1] > pt.y0 && sg[1] < pt.y1 && Math.abs(sg[1] - y) > onLine && Math.max(sg[0], sg[2]) >= pt.x0 && Math.min(sg[0], sg[2]) <= pt.x1)) return false;
                let series = seriesOk[si];
                if (series === undefined) series = seriesOk[si] = clearOfSeries(bx);
                return series;
            });
            // The greedy pass keeps the round 10 rule (so every label it placed before is still placed
            // where it was); a reading drawn on the line gets its extra spots in the pass for the missed.
            const legal = legalAt(0);
            let at = legal.find(bx => !placed.some(p => hit(p, bx, GAP)));
            if (!at) {
                // Repair: a spot blocked by exactly one placed label that can move to another of its
                // own legal spots, clear of every other label and of this one.
                for (const bx of legal) {
                    const blockers: number[] = [];
                    for (let k = 0; k < placed.length && blockers.length < 2; k++) if (hit(placed[k], bx, GAP)) blockers.push(k);
                    if (blockers.length !== 1) continue;
                    const q = blockers[0];
                    const alt = lab[q].spots.find(a => a !== placed[q] && !hit(a, bx, GAP) && !placed.some((p, k) => k !== q && hit(p, a, GAP)));
                    if (!alt) continue;
                    placed[q] = alt;
                    at = bx;
                    break;
                }
            }
            if (!at) {
                // Only a reading left out pays for the second filter (the rule with the tolerance).
                // The tolerance only changes the verdict where a horizontal line lies within ON_LINE of
                // the point but not exactly on it; with none, the tolerant filter equals the strict one.
                const nearLine = segs.some(sg => sg[1] === sg[3] && sg[1] !== y && Math.abs(sg[1] - y) <= ON_LINE);
                const loose = nearLine ? legalAt(ON_LINE) : legal;
                if (loose.length) missed.push({ i, flagged, txt, spots: loose });
                continue;
            }
            placed.push(at);
            lab.push({ i, flagged, txt, spots: legal });
        }
        // Fix round 11, item 2 (review 11: 410x237 showed 9 labels, 445x258 showed 7, same data):
        // the greedy pass's choices change with the geometry, so a larger card could lose labels a
        // smaller one kept. A second pass offers every reading that found no free spot again, in the
        // same priority order, moving labels already placed along chains (each moved label to
        // another of its own legal spots, up to CHAIN deep, every blocker of a spot moved). It only
        // ever adds a label (no label is removed or loses its flagged styling), so flagged readings
        // keep their priority; the result is checked as a size ladder (R90: the count never falls).
        const CHAIN = 3;
        const greedyPlaced = placed.length;
        const before = placed.slice();
        const blockersOf = (bx: Box, skip: number, taken: Box[]): number[] | null => {
            if (taken.some(t => hit(t, bx, GAP))) return null;
            const out: number[] = [];
            for (let k = 0; k < placed.length; k++) if (k !== skip && hit(placed[k], bx, GAP)) out.push(k);
            return out;
        };
        // Move placed label q to another of its spots clear of `taken`, moving its own blockers in turn.
        const moveOff = (q: number, taken: Box[], depth: number, busy: Set<number>): boolean => {
            const old = placed[q];
            busy.add(q);
            for (const a of lab[q].spots) {
                if (a === old) continue;
                const bl = blockersOf(a, q, taken);
                if (!bl || bl.some(k => busy.has(k))) continue;
                if (!bl.length) { placed[q] = a; return true; }
                if (depth <= 0 || bl.length > 2) continue;
                const snap = placed.slice();
                placed[q] = a;
                const tk = taken.concat([a]);
                if (bl.every(k => moveOff(k, tk.concat(bl.filter(o => o !== k).map(o => placed[o])), depth - 1, busy))) return true;
                for (let k = 0; k < snap.length; k++) placed[k] = snap[k];
            }
            busy.delete(q);
            return false;
        };
        for (let pass = 0, grew = true; grew && pass < 3; pass++) {
            grew = false;
            for (let m = 0; m < missed.length; m++) {
                const u = missed[m];
                let got: Box | null = null;
                for (const bx of u.spots) {
                    const bl = blockersOf(bx, -1, []);
                    if (!bl) continue;
                    if (!bl.length) { got = bx; break; }
                    if (bl.length > 2) continue;
                    const snap = placed.slice();
                    const busy = new Set<number>();
                    if (bl.every(k => moveOff(k, [bx].concat(bl.filter(o => o !== k).map(o => placed[o])), CHAIN - 1, busy))) { got = bx; break; }
                    for (let k = 0; k < snap.length; k++) placed[k] = snap[k];
                }
                if (!got) continue;
                placed.push(got);
                lab.push(u);
                missed.splice(m--, 1);
                grew = true;
            }
        }
        // Belt and braces: the pass must leave every label clear of every other; else the greedy result.
        if (placed.some((a, k) => placed.some((b, j) => j > k && hit(a, b, GAP)))) {
            placed.length = 0; placed.push(...before); lab.length = greedyPlaced;
        }
        lab.forEach((l, k) => {
            const bx = placed[k];
            const te = svgEl("text", g, { class: l.flagged ? "cc-dlabel cc-dlabel-flagged" : "cc-dlabel", "data-row": o.pts[l.i].row, x: f2((bx.x0 + bx.x1) / 2), y: f2((bx.y0 + bx.y1) / 2 + size * 0.35), "text-anchor": "middle",
                "font-size": size, "font-weight": l.flagged ? 600 : 400, fill: l.flagged ? c.labelSignal : c.text });
            te.textContent = l.txt;
        });
        g.setAttribute("data-count", String(placed.length));
    }

    private textTip(el: SVGElement, full: string, list?: string[]): void {
        // Focusable, so a keyboard user can read the full text (the focus handler below shows it).
        if (!el.hasAttribute("tabindex")) el.setAttribute("tabindex", "0");
        if (!el.hasAttribute("aria-label")) el.setAttribute("aria-label", full);
        const items = (): VisualTooltipDataItem[] => (list ?? [full]).map(v => ({ displayName: "", value: v }));
        el.addEventListener("mousemove", (e: MouseEvent) => { e.stopPropagation(); this.tooltipService.show({ coordinates: [e.clientX, e.clientY], isTouchEvent: false, dataItems: items(), identities: [] }); });
        el.addEventListener("mouseleave", () => this.tooltipService.hide({ isTouchEvent: false, immediately: false }));
        el.addEventListener("focus", () => { const r = el.getBoundingClientRect(); this.tooltipService.show({ coordinates: [r.left, r.top], isTouchEvent: false, dataItems: items(), identities: [] }); });
        el.addEventListener("blur", () => this.tooltipService.hide({ isTouchEvent: false, immediately: true }));
    }

    private drawXAxis(svg: SVGSVGElement, c: Colours, pts: Point[], xs: number[], box: { x: number; w: number }, xAxisY: number, size: number,
        m: (s: string) => number, dateAxis: boolean, times: number[], grain: Grain): void {
        const ax = svgEl("g", svg, { class: "cc-xaxis", "pointer-events": "none" });
        const y = xAxisY + size + 4;
        const locale = this.host.locale || "en-US";
        const sets: Tick[][] = [];
        // No set with more labels than could ever fit (a label is at least ~12 px with its gap)
        // is even formatted: at 30,000 rows that work dominated the update.
        const maxTicks = Math.max(2, Math.floor(box.w / 12));
        if (dateAxis) sets.push(...dateTickSets(times, locale, grain, maxTicks));
        else {
            const label = (p: Point) => p.axisRaw === null || p.axisRaw === undefined || (typeof p.axisRaw === "string" && p.axisRaw.trim() === "") ? this.t("Blank_Category") : typeof p.axisRaw === "number" ? formatModelNumber(p.axisRaw, null, locale) : String(p.axisRaw);
            // Even steps from the first category; a step that divides n - 1 also keeps the last one
            // (fix round 5, item 3), so "first and last" is a candidate whenever no finer set fits.
            const steps = new Set([1, 2, 3, 4, 5, 10, 20, 50, 100, 200, 500, 1000, 2000, 5000]);
            const last = pts.length - 1;
            for (let dv = 1; dv * dv <= last; dv++) if (last % dv === 0) { steps.add(dv); steps.add(last / dv); }
            for (const step of Array.from(steps).sort((a, b) => a - b)) {
                if (Math.ceil(pts.length / step) > maxTicks) continue;
                const out: Tick[] = [];
                for (let i = 0; i < pts.length; i += step) out.push({ i, text: label(pts[i]) });
                sets.push(out);
            }
        }
        // The finest tick set whose labels fit without touching (8 px gap), clamped inside the box.
        const lay = (set: Tick[]) => {
            const out: { x: number; w: number; text: string }[] = [];
            for (const tk of set) {
                const w = m(tk.text);
                const left = Math.max(box.x, Math.min(box.x + box.w - EDGE_INK - w, xs[tk.i] - w / 2));
                if (out.length && left < out[out.length - 1].x + out[out.length - 1].w + 8) return null;
                out.push({ x: left, w, text: tk.text });
            }
            return out;
        };
        let chosen: { x: number; w: number; text: string }[] | null = null;
        if (dateAxis) {
            for (const set of sets) { if (!set.length) continue; const l = lay(set); if (l && l.length >= 2) { chosen = l; break; } if (l && !chosen) chosen = l; }
        } else {
            // Item 3 (round 5): the most labels that fit; at equal counts the set that ends on the
            // last category (0, 13, 26, 39 over 0, 10, 20, 30), then the finer step.
            let best = -1;
            for (const set of sets) {
                if (!set.length) continue;
                const l = lay(set);
                if (!l) continue;
                const score = l.length * 2 + (set[set.length - 1].i === pts.length - 1 ? 1 : 0);
                if (score > best) { best = score; chosen = l; }
            }
        }
        if (!chosen) {
            const first = truncateToWidth(dateAxis ? dateLabelLong(times[0], grain, locale) : (typeof pts[0].axisRaw === "number" ? formatModelNumber(pts[0].axisRaw, null, locale) : String(pts[0].axisRaw ?? "")), box.w, m);
            chosen = [{ x: box.x, w: m(first.text), text: first.text }];
        }
        for (const tk of chosen) {
            const te = svgEl("text", ax, { class: "cc-xlabel", x: f2(tk.x), y: f2(y), "font-size": size, fill: c.axis });
            te.textContent = tk.text;
        }
    }

    // ─── Interaction ────────────────────────────────────────────────────────────────────────

    private bindInteractions(svg: SVGSVGElement, overlay: SVGRectElement, pts: Point[]): void {
        const nearest = (e: MouseEvent) => this.pickAt(e.clientX, e.clientY);
        overlay.addEventListener("mousemove", (e: MouseEvent) => {
            const i = nearest(e);
            if (i < 0) return;
            this.drawHover(i);
            overlay.setAttribute("data-row", String(pts[i].row));
            this.tooltipService.show({ coordinates: [e.clientX, e.clientY], isTouchEvent: false, dataItems: this.tipFor(i), identities: [this.idOf(pts[i].row)] });
        });
        overlay.addEventListener("mouseleave", () => {
            this.clearHover();
            this.tooltipService.hide({ isTouchEvent: false, immediately: false });
        });
        overlay.addEventListener("click", (e: MouseEvent) => {
            e.stopPropagation();
            if (this.host.allowInteractions === false) return;
            const i = nearest(e);
            if (i < 0) return;
            this.selectionManager.select(this.idOf(pts[i].row), e.ctrlKey || e.metaKey || e.shiftKey).then(() => this.applySelection());
        });
        // Fix round 13, item 6: a marker painted past the overlay's edge (a signal on the panel's top
        // edge) still owns its painted disc for hover and click.
        let discHover = false;
        svg.addEventListener("mousemove", (e: MouseEvent) => {
            if (e.target === overlay) { discHover = false; return; }
            const i = this.discAt(e.clientX, e.clientY);
            if (i < 0) {
                if (discHover) { discHover = false; this.clearHover(); this.tooltipService.hide({ isTouchEvent: false, immediately: false }); }
                return;
            }
            discHover = true;
            this.drawHover(i);
            this.tooltipService.show({ coordinates: [e.clientX, e.clientY], isTouchEvent: false, dataItems: this.tipFor(i), identities: [this.idOf(pts[i].row)] });
        });
        svg.addEventListener("click", (e: MouseEvent) => {
            if (e.target === overlay) return;
            const i = this.discAt(e.clientX, e.clientY);
            if (i < 0) return;
            e.stopPropagation();
            if (this.host.allowInteractions === false) return;
            this.selectionManager.select(this.idOf(pts[i].row), e.ctrlKey || e.metaKey || e.shiftKey).then(() => this.applySelection());
        });
        // Keyboard: arrows walk the points (Home/End, PageUp/PageDown by 10), Enter/Space selects
        // (Ctrl adds), Escape dismisses the tooltip, then the selection. The live region reads each
        // point; the tooltip follows.
        svg.addEventListener("keydown", (e: KeyboardEvent) => {
            const n = pts.length;
            // Fix round 10, item 2: the keyboard's menu keys. Left to the browser (not prevented), which
            // then fires contextmenu on the focused drawing; the handler names the cursor's point.
            this.kbMenu = e.key === "ContextMenu" || (e.key === "F10" && e.shiftKey);
            if (this.kbMenu) return;
            let k = this.cursor;
            if (e.key === "ArrowRight" || e.key === "ArrowDown") k = Math.min(n - 1, k + 1);
            else if (e.key === "ArrowLeft" || e.key === "ArrowUp") k = k < 0 ? 0 : Math.max(0, k - 1);
            else if (e.key === "Home") k = 0;
            else if (e.key === "End") k = n - 1;
            else if (e.key === "PageDown") k = Math.min(n - 1, Math.max(0, k) + 10);
            else if (e.key === "PageUp") k = Math.max(0, k - 10);
            else if ((e.key === "Enter" || e.key === " ") && this.cursor >= 0) {
                e.preventDefault(); e.stopPropagation();
                if (this.host.allowInteractions === false) return;
                this.selectionManager.select(this.idOf(pts[this.cursor].row), e.ctrlKey || e.metaKey || e.shiftKey).then(() => this.applySelection());
                return;
            } else if (e.key === "Escape") {
                // Fix round 4, item 7: Escape dismisses the visual's own layer first (the keyboard
                // tooltip, the cursor and its guide), then, on a later press, the selection. With
                // nothing of its own to dismiss it is left alone (not default-prevented), so the
                // host's own Escape (focus mode, a dialog) still gets it.
                const hovering = this.cursor >= 0 || !!(this.hoverLayer && this.hoverLayer.firstChild);
                if (hovering) {
                    e.preventDefault(); e.stopPropagation();
                    this.cursor = -1;
                    this.clearHover();
                    this.tooltipService.hide({ isTouchEvent: false, immediately: true });
                } else if (this.host.allowInteractions !== false && this.selectionManager.hasSelection()) {
                    e.preventDefault(); e.stopPropagation();
                    this.selectionManager.clear().then(() => this.applySelection());
                }
                return;
            } else return;
            e.preventDefault();
            this.moveCursor(k);
        });
        svg.addEventListener("blur", () => { this.clearHover(); this.tooltipService.hide({ isTouchEvent: false, immediately: true }); });
        // Fix round 13, item 7 (review 12 L2: every update dropped the keyboard cursor and focus): the
        // cursor survives an update, clamped to the new data (nothing is drawn for it until the next
        // key), and the new drawing takes the focus when the old one had it.
        this.cursor = this.keptCursor < 0 || !pts.length ? -1 : Math.min(this.keptCursor, pts.length - 1);
        if (this.hadFocus) svg.focus({ preventScroll: true });
    }

    private moveCursor(k: number): void {
        const g = this.geom, pts = this.parsed?.points;
        if (!g || !pts || k < 0 || k >= pts.length || !this.svg) return;
        this.cursor = k;
        this.drawHover(k);
        if (this.live) this.live.textContent = this.describe(k);
        const r = this.svg.getBoundingClientRect();
        const y = g.ys[k] ?? g.plot.y + g.plot.h / 2;
        this.tooltipService.show({ coordinates: [r.left + g.xs[k] * this.drawScale, r.top + y * this.drawScale], isTouchEvent: false, dataItems: this.tipFor(k), identities: [this.idOf(pts[k].row)] });
    }

    private clearHover(): void {
        while (this.hoverLayer && this.hoverLayer.firstChild) this.hoverLayer.removeChild(this.hoverLayer.firstChild);
    }

    private drawHover(i: number): void {
        const h = this.hoverLayer, g = this.geom, c = this.colours;
        if (!h || !g || !c) return;
        this.clearHover();
        const bottom = g.style === "imr" ? g.mrPanel.y + g.mrPanel.h : g.plot.y + g.plot.h;
        // High contrast: a dotted guide, distinct from the provisional limit's "2 3" (M3).
        svgEl("line", h, { class: "cc-guide", x1: f2(g.xs[i]), x2: f2(g.xs[i]), y1: f2(g.plot.y), y2: f2(bottom), stroke: c.axisLine, "stroke-width": 1, "stroke-dasharray": c.hc ? "1 3" : "2 3", opacity: c.hc ? 1 : 0.7 });
        const y = g.ys[i];
        if (y !== null) svgEl("circle", h, { class: "cc-guide-dot", cx: f2(g.xs[i]), cy: f2(y), r: 4, fill: c.surface, stroke: c.series, "stroke-width": 1.6 });
    }

    private idOf(row: number): ISelectionId {
        let id = this.ids.get(row);
        if (!id && this.axisCol) {
            id = this.host.createSelectionIdBuilder().withCategory(this.axisCol, row).createSelectionId();
            this.ids.set(row, id);
        }
        return id;
    }

    // Fix round 10, item 2: the keyboard cursor's point, its identity (the original row, as Enter
    // selects) and its screen position through the drawing's scale (as the keyboard tooltip).
    private keyboardMenu(): { id: ISelectionId; x: number; y: number } | null {
        const g = this.geom, pts = this.parsed?.points, k = this.cursor;
        if (!g || !pts || !this.svg || !this.axisCol || k < 0 || k >= pts.length) return null;
        const r = this.svg.getBoundingClientRect();
        const y = g.ys[k] ?? g.plot.y + g.plot.h / 2;
        return { id: this.idOf(pts[k].row), x: r.left + g.xs[k] * this.drawScale, y: r.top + y * this.drawScale };
    }

    // Fix round 10, item 3: a pointer just outside the overlay still names the point drawn there. A
    // menu event carries whole-pixel coordinates, up to a pixel short of the overlay's fractional
    // edge (a compact I-MR point at y 26.93 arrived at 26, above the overlay's top at 26.18), and
    // a marker at the plot's edge pokes past it: the nearest drawn point within its marker's reach
    // (plus that pixel) names itself; anything farther is empty space.
    // Fix round 11, item 5: a point's reach is its own visible footprint (marker radius and stroke
    // through the drawing's scale; with no marker, the line's half width) plus one screen pixel.
    private pointNear(clientX: number, clientY: number): number {
        const g = this.geom;
        if (!g || !this.svg) return -1;
        const { x: px, y: py } = this.precise(clientX, clientY);
        const r = this.svg.getBoundingClientRect(), s = this.drawScale > 0 ? this.drawScale : 1;
        let best = -1, bd = Infinity;
        for (let i = 0; i < g.xs.length; i++) {
            const y = g.ys[i];
            if (y === null || y === undefined) continue;
            const d = Math.hypot(r.left + g.xs[i] * s - px, r.top + y * s - py);
            if (d <= (g.hitR[i] ?? 0) * s + 1 && d < bd) { bd = d; best = i; }
        }
        return best;
    }

    // The pointer's fractional position when the last pointer event lies in this event's pixel.
    private precise(clientX: number, clientY: number): { x: number; y: number } {
        const p = this.ptr;
        return p && Math.abs(p.x - clientX) < 1 && Math.abs(p.y - clientY) < 1 ? p : { x: clientX, y: clientY };
    }

    // Fix round 11, item 3 (review 11: at 120x80 with 300 readings the pointer on the last reading
    // named row 294, a different value in the same pixel column): the overlay names the point
    // nearest in two dimensions among those sharing the x-nearest point's screen-pixel column, in the
    // panel under the pointer (the moving-range bars in I-MR's lower panel). Hover, click, Ctrl+click
    // and the menu all use it.
    private pickAt(clientX: number, clientY: number): number {
        const g = this.geom;
        if (!g || !this.svg) return -1;
        const { x: px, y: py } = this.precise(clientX, clientY);
        const r = this.svg.getBoundingClientRect(), s = this.drawScale > 0 ? this.drawScale : 1;
        const i0 = nearestIndex(g.xs, (px - r.left) / s);
        if (i0 < 0) return i0;
        const dy = (py - r.top) / s;
        const mr = g.style === "imr" && dy >= g.mrPanel.y;
        if (!mr) { const k = this.discAt(px, py); if (k >= 0) return k; }
        const yAt = (i: number): number | null => mr ? g.mrYs[i] ?? null : g.ys[i] ?? null;
        const mrBottom = g.mrPanel.y + g.mrPanel.h;
        const dist = (i: number): number => {
            const y = yAt(i);
            if (y === null) return Infinity;
            const ddy = mr ? (dy < y ? y - dy : dy > mrBottom ? dy - mrBottom : 0) : dy - y;
            return Math.hypot((g.xs[i] - (px - r.left) / s) * s, ddy * s);
        };
        let best = i0, bd = dist(i0);
        for (const step of [-1, 1]) {
            for (let j = i0 + step; j >= 0 && j < g.xs.length && Math.abs(g.xs[j] - g.xs[i0]) * s < 1; j += step) {
                const d = dist(j);
                if (d < bd) { bd = d; best = j; }
            }
        }
        return best;
    }

    // Fix round 13, item 6 (review 12 L1: a hover 0.6 r off a signal's centre named the neighbouring
    // reading, or nothing where the marker rises above the overlay): the point whose painted marker
    // disc contains the pointer, the topmost where discs overlap (the signal layer over the points,
    // a later reading over an earlier one, as drawn); -1 when no disc contains it.
    private discAt(clientX: number, clientY: number): number {
        const g = this.geom;
        if (!g || !this.svg || !g.hitR.length) return -1;
        const { x: px, y: py } = this.precise(clientX, clientY);
        const r = this.svg.getBoundingClientRect(), s = this.drawScale > 0 ? this.drawScale : 1;
        const x = (px - r.left) / s, y = (py - r.top) / s;
        let reach = 0;
        for (const h of g.hitR) if (h > reach) reach = h;
        let lo = 0, hi = g.xs.length;
        while (lo < hi) { const m = (lo + hi) >> 1; if (g.xs[m] < x - reach) lo = m + 1; else hi = m; }
        let best = -1, rank = -1, near = -1, nd = Infinity;
        for (let i = lo; i < g.xs.length && g.xs[i] <= x + reach; i++) {
            const yi = g.ys[i];
            if (yi === null || yi === undefined || !g.painted[i]) continue;
            const hr = g.hitR[i] ?? 0;
            const d2 = (g.xs[i] - x) ** 2 + (yi - y) ** 2;
            if (d2 > hr * hr) continue;
            if (d2 < nd) { nd = d2; near = i; }
            const k = (g.layer[i] ?? 0) * g.xs.length + i;
            if (k > rank) { rank = k; best = i; }
        }
        // A pointer on a point's own centre (within 0.1 px on the page) names that point, even where a
        // later disc covers it: centres keep their identity (round 11 R92), the rest of a disc goes to
        // the topmost.
        const c = 0.1 / s;
        return near >= 0 && nd <= c * c ? near : best;
    }

    private idFromEvent(e: MouseEvent): ISelectionId | null {
        const t = e.target as Element | null;
        if (!t || !this.axisCol || !this.geom || !this.parsed || !this.svg) return null;
        const el = t.closest ? t.closest("[data-row], .cc-overlay") : null;
        if (!el) {
            if (!this.root.contains(t)) return null;
            const i = this.pointNear(e.clientX, e.clientY);
            return i >= 0 ? this.idOf(this.parsed.points[i].row) : null;
        }
        if (el.classList.contains("cc-overlay")) {
            const i = this.pickAt(e.clientX, e.clientY);
            return i >= 0 ? this.idOf(this.parsed.points[i].row) : null;
        }
        const row = Number(el.getAttribute("data-row"));
        return Number.isInteger(row) ? this.idOf(row) : null;
    }

    private applySelection(restored?: ISelectionId[]): void {
        if (!this.svg || !this.geom || !this.parsed || !this.colours) return;
        // Desktop report 2026-11-23 (certified bug): a bookmark restore hands back ids rebuilt from the saved selectors,
        // EQUAL to the readings' own ids but without their getKey() text, so matching by key ringed and dimmed nothing.
        // A reading is held when one selected id equals its id (as Power BI's own visuals compare).
        const sel = ((restored ?? this.selectionManager.getSelectionIds()) || []) as ISelectionId[];
        const held = (row: number): boolean => { const id = this.idOf(row); return !!id && sel.some(s => !!s && id.equals(s)); };
        const any = sel.length > 0;
        this.svg.classList.toggle("cc-has-selection", any);
        const layer = this.selectionLayer;
        if (!layer) return;
        while (layer.firstChild) layer.removeChild(layer.firstChild);
        if (!any) return;
        const g = this.geom, c = this.colours;
        this.parsed.points.forEach((p, i) => {
            if (!held(p.row)) return;
            const y = g.ys[i] ?? g.plot.y + g.plot.h;
            // Owner rule 2026-11-21: the selected point draws at full strength while the rest dims
            // (its signal marker copied from the dimmed layer, else a series dot).
            const mark = this.svg ? this.svg.querySelector(`.cc-signals circle[data-row="${p.row}"]`) : null;
            if (mark) { const copy = mark.cloneNode(false) as SVGCircleElement; copy.setAttribute("class", "cc-selected-mark"); copy.removeAttribute("data-row"); layer.appendChild(copy); }
            else if (g.ys[i] !== null && g.ys[i] !== undefined) svgEl("circle", layer, { class: "cc-selected-dot", cx: f2(g.xs[i]), cy: f2(y), r: 2.5, fill: c.series });
            svgEl("circle", layer, { class: "cc-selected-ring", "data-row": p.row, cx: f2(g.xs[i]), cy: f2(y), r: 6.5, fill: "none", stroke: c.hc ? c.hcFg : c.text, "stroke-width": c.hc ? 2 : 1.5 });
        });
    }
}
