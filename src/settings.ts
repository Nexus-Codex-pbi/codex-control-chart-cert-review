"use strict";

import powerbi from "powerbi-visuals-api";
import { formattingSettings } from "powerbi-visuals-utils-formattingmodel";

import { TitleSettings } from "./shared/titleSettings";
import { BackgroundSettings } from "./shared/backgroundSettings";
import { CodexThemeSettings } from "./shared/codexThemeSettings";
import { LicenceSettings } from "./shared/licenceSettings";

import FormattingSettingsCard = formattingSettings.SimpleCard;
import FormattingSettingsSlice = formattingSettings.Slice;
import FormattingSettingsModel = formattingSettings.Model;

export type ChartStyle = "held" | "phases" | "imr";
export type FloorMode = "auto" | "on" | "off";

// Pane colour defaults. A slice still holding its default takes the theme token at render time
// (light/dark/forced Codex modes); an author's explicit colour is kept (see visual.ts colours()).
export const DEFAULTS = {
    seriesColor: "#0384a3",  // light accent token
    signalColor: "#a85f00",  // light warning token: a signal is attention, never good or bad (card #1145)
    limitColor: "#14141f",   // light text token (dashed limits)
    centreColor: "#5b5b74",  // light muted token (solid centre line)
    bandColor: "#0384a3",    // B phase bands (accent tint)
    axisColor: "#5b5b74",
    axisFontSize: 10,
    lineWidth: 1.6,
    baselinePoints: 20,
    firmPoints: 12,
    runLength: 8,
    sigma: 3,
    ruleRun: true,
};

export const LIMITS = {
    baselinePoints: { min: 3, max: 1000 },
    firmPoints: { min: 3, max: 100 },
    runLength: { min: 6, max: 15 },
    sigma: { min: 1, max: 6 },
};

export const STYLE_ITEMS = [
    { value: "held", displayName: "Baseline held", key: "Style_Held" },
    { value: "phases", displayName: "Stepped phase bands", key: "Style_Phases" },
    { value: "imr", displayName: "Individuals and moving range", key: "Style_Imr" },
];
export const FLOOR_ITEMS = [
    { value: "auto", displayName: "Auto (when no value is negative)", key: "Floor_Auto" },
    { value: "on", displayName: "Always", key: "Floor_On" },
    { value: "off", displayName: "Never", key: "Floor_Off" },
];
const items = (list: { value: string; displayName: string }[]) => list.map(i => ({ value: i.value, displayName: i.displayName }));

const ConstantOrRule = powerbi.VisualEnumerationInstanceKinds.ConstantOrRule;
const num = (min: number, max: number): { minValue: { type: powerbi.visuals.ValidatorType.Min; value: number }; maxValue: { type: powerbi.visuals.ValidatorType.Max; value: number } } => ({
    minValue: { type: powerbi.visuals.ValidatorType.Min, value: min },
    maxValue: { type: powerbi.visuals.ValidatorType.Max, value: max },
});

export class ChartSettings extends FormattingSettingsCard {
    name = "chart"; displayName = "Control chart"; displayNameKey = "Chart_Card";
    style = new formattingSettings.ItemDropdown({
        name: "style", displayName: "Style", displayNameKey: "Chart_Style",
        items: items(STYLE_ITEMS), value: items(STYLE_ITEMS)[0],
    });
    baselinePhase = new formattingSettings.TextInput({
        name: "baselinePhase", displayName: "Baseline phase (blank = first phase)", displayNameKey: "Chart_BaselinePhase",
        placeholder: "First phase", value: "",
    });
    baselinePoints = new formattingSettings.NumUpDown({
        name: "baselinePoints", displayName: "Baseline points without a Phase field", displayNameKey: "Chart_BaselinePoints",
        value: DEFAULTS.baselinePoints, options: num(LIMITS.baselinePoints.min, LIMITS.baselinePoints.max),
    });
    firmPoints = new formattingSettings.NumUpDown({
        name: "firmPoints", displayName: "Values for firm limits", displayNameKey: "Chart_FirmPoints",
        value: DEFAULTS.firmPoints, options: num(LIMITS.firmPoints.min, LIMITS.firmPoints.max),
    });
    lowerFloor = new formattingSettings.ItemDropdown({
        name: "lowerFloor", displayName: "Floor the lower limit at zero", displayNameKey: "Chart_LowerFloor",
        items: items(FLOOR_ITEMS), value: items(FLOOR_ITEMS)[0],
    });
    sigma = new formattingSettings.NumUpDown({
        name: "sigma", displayName: "Sigma multiplier", displayNameKey: "Chart_Sigma",
        description: "Limits at mean ± this many sigma (3 is the convention)", descriptionKey: "Chart_Sigma_Desc",
        value: DEFAULTS.sigma, options: num(LIMITS.sigma.min, LIMITS.sigma.max),
    });
    slices: FormattingSettingsSlice[] = [this.style, this.baselinePhase, this.baselinePoints, this.firmPoints, this.lowerFloor, this.sigma];
}

export class SignalSettings extends FormattingSettingsCard {
    name = "signals"; displayName = "Signals"; displayNameKey = "Signals_Card";
    // Whole-visual colour: card-level ConstantOrRule (no selector), formatting-model.md §2.
    signalColor = new formattingSettings.ColorPicker({
        name: "signalColor", displayName: "Signal colour", displayNameKey: "Signals_Color",
        value: { value: DEFAULTS.signalColor }, instanceKind: ConstantOrRule,
    });
    ruleRun = new formattingSettings.ToggleSwitch({ name: "ruleRun", displayName: "Flag a run on one side of the mean", displayNameKey: "Signals_RuleRun", value: DEFAULTS.ruleRun });
    runLength = new formattingSettings.NumUpDown({
        name: "runLength", displayName: "Run length", displayNameKey: "Signals_RunLength",
        value: DEFAULTS.runLength, options: num(LIMITS.runLength.min, LIMITS.runLength.max),
    });
    ruleTwoOfThree = new formattingSettings.ToggleSwitch({ name: "ruleTwoOfThree", displayName: "Flag 2 of 3 beyond 2σ", displayNameKey: "Signals_RuleTwoOfThree", value: false });
    ruleFourOfFive = new formattingSettings.ToggleSwitch({ name: "ruleFourOfFive", displayName: "Flag 4 of 5 beyond 1σ", displayNameKey: "Signals_RuleFourOfFive", value: false });
    slices: FormattingSettingsSlice[] = [this.signalColor, this.ruleRun, this.runLength, this.ruleTwoOfThree, this.ruleFourOfFive];
}

export class LineSettings extends FormattingSettingsCard {
    name = "lines"; displayName = "Lines"; displayNameKey = "Lines_Card";
    seriesColor = new formattingSettings.ColorPicker({
        name: "seriesColor", displayName: "Series colour", displayNameKey: "Lines_SeriesColor",
        value: { value: DEFAULTS.seriesColor }, instanceKind: ConstantOrRule,
    });
    lineWidth = new formattingSettings.NumUpDown({ name: "lineWidth", displayName: "Line width", displayNameKey: "Lines_LineWidth", value: DEFAULTS.lineWidth, options: num(0.5, 6) });
    showPoints = new formattingSettings.ToggleSwitch({ name: "showPoints", displayName: "Point markers", displayNameKey: "Lines_ShowPoints", value: true });
    limitColor = new formattingSettings.ColorPicker({
        name: "limitColor", displayName: "Limit line colour", displayNameKey: "Lines_LimitColor",
        value: { value: DEFAULTS.limitColor }, instanceKind: ConstantOrRule,
    });
    centreColor = new formattingSettings.ColorPicker({
        name: "centreColor", displayName: "Mean line colour", displayNameKey: "Lines_CentreColor",
        value: { value: DEFAULTS.centreColor }, instanceKind: ConstantOrRule,
    });
    bandColor = new formattingSettings.ColorPicker({
        name: "bandColor", displayName: "Phase band colour", displayNameKey: "Lines_BandColor",
        value: { value: DEFAULTS.bandColor }, instanceKind: ConstantOrRule,
    });
    showLimitLabels = new formattingSettings.ToggleSwitch({ name: "showLimitLabels", displayName: "Limit values", displayNameKey: "Lines_ShowLimitLabels", value: true });
    slices: FormattingSettingsSlice[] = [this.seriesColor, this.lineWidth, this.showPoints, this.limitColor, this.centreColor, this.bandColor, this.showLimitLabels];
}

/** Fix round 5, item 2: point value labels, off by default, thinned by a native-style density. */
export const LABEL_DENSITY = { def: 50, min: 0, max: 100 };

/** A density as typed or saved: an integer 0 to 100; anything non-numeric is the default. */
export function labelDensity(v: unknown): number {
    const x = typeof v === "number" ? v : typeof v === "string" && v.trim() !== "" ? Number(v) : NaN;
    if (!Number.isFinite(x)) return LABEL_DENSITY.def;
    return Math.max(LABEL_DENSITY.min, Math.min(LABEL_DENSITY.max, Math.round(x)));
}

export class DataLabelSettings extends FormattingSettingsCard {
    name = "dataLabels"; displayName = "Data labels"; displayNameKey = "DataLabels_Card";
    show = new formattingSettings.ToggleSwitch({ name: "show", displayName: "Data labels", displayNameKey: "DataLabels_Show", value: false });
    topLevelSlice = this.show;
    density = new formattingSettings.Slider({
        name: "density", displayName: "Label density", displayNameKey: "DataLabels_Density",
        description: "How many values get a label, 0 to 100%. At 0% only flagged points are labelled; at 100% every point that has room. Flagged points are labelled first, and a label never covers another label, a line or a marker.",
        descriptionKey: "DataLabels_Density_Desc",
        value: LABEL_DENSITY.def, options: num(LABEL_DENSITY.min, LABEL_DENSITY.max),
    });
    slices: FormattingSettingsSlice[] = [this.density];
}

export class AxesSettings extends FormattingSettingsCard {
    name = "axes"; displayName = "Axes"; displayNameKey = "Axes_Card";
    showX = new formattingSettings.ToggleSwitch({ name: "showX", displayName: "Date labels", displayNameKey: "Axes_ShowX", value: true });
    showY = new formattingSettings.ToggleSwitch({ name: "showY", displayName: "Value axis", displayNameKey: "Axes_ShowY", value: true });
    axisFontSize = new formattingSettings.NumUpDown({ name: "axisFontSize", displayName: "Font size", displayNameKey: "Axes_FontSize", value: DEFAULTS.axisFontSize, options: num(8, 20) });
    axisColor = new formattingSettings.ColorPicker({
        name: "axisColor", displayName: "Label colour", displayNameKey: "Axes_Color",
        value: { value: DEFAULTS.axisColor }, instanceKind: ConstantOrRule,
    });
    fallbackDecimals = new formattingSettings.ItemDropdown({
        name: "fallbackDecimals", displayName: "Fallback value decimals", displayNameKey: "Axes_FallbackDecimals",
        description: "Used for chart values only when Power BI supplies no number format. Limits can show extra digits when needed.",
        descriptionKey: "Axes_FallbackDecimals_Desc",
        items: [{ value: "auto", displayName: "Automatic" },
            ...Array.from({ length: 7 }, (_, d) => ({ value: String(d), displayName: String(d) }))],
        value: { value: "auto", displayName: "Automatic" },
    });
    fallbackValueFormat(): string | undefined {
        const d = String(this.fallbackDecimals.value?.value ?? "auto");
        if (!/^[0-6]$/.test(d)) return undefined;
        return d === "0" ? "0" : "0." + "0".repeat(Number(d));
    }
    slices: FormattingSettingsSlice[] = [this.showX, this.showY, this.axisFontSize, this.axisColor, this.fallbackDecimals];
}

export const PADDING_DEFAULTS = { top: 12, right: 14, bottom: 10, left: 14 };
export const PADDING_MAX = 64;

export class ContentPaddingSettings extends FormattingSettingsCard {
    name = "contentPadding"; displayName = "Content padding"; displayNameKey = "ContentPadding_Card";
    top = new formattingSettings.NumUpDown({ name: "top", displayName: "Top", displayNameKey: "ContentPadding_Top", value: PADDING_DEFAULTS.top, options: num(0, PADDING_MAX) });
    right = new formattingSettings.NumUpDown({ name: "right", displayName: "Right", displayNameKey: "ContentPadding_Right", value: PADDING_DEFAULTS.right, options: num(0, PADDING_MAX) });
    bottom = new formattingSettings.NumUpDown({ name: "bottom", displayName: "Bottom", displayNameKey: "ContentPadding_Bottom", value: PADDING_DEFAULTS.bottom, options: num(0, PADDING_MAX) });
    left = new formattingSettings.NumUpDown({ name: "left", displayName: "Left", displayNameKey: "ContentPadding_Left", value: PADDING_DEFAULTS.left, options: num(0, PADDING_MAX) });
    slices: FormattingSettingsSlice[] = [this.top, this.right, this.bottom, this.left];
}

/** Shared Background card plus a top-level Show toggle (the KPI Sparkline pattern, extended here
 *  so src/shared stays untouched). Off: no fill, whatever Colour/Transparency say. */
export class ChartBackgroundSettings extends BackgroundSettings {
    show = new formattingSettings.ToggleSwitch({ name: "show", displayName: "Show background", displayNameKey: "Background_Show", value: true });
    topLevelSlice = this.show;
}

/** Shared Codex Theme card. Fix round 14, C4 (owner ruling): Keep report colours is removed; a forced
 *  mode keeps only its accent and mark colours, so the toggle no longer changed anything. A report that
 *  saved the key still loads (Power BI ignores an object property the visual no longer declares). */
export class ChartCodexThemeSettings extends CodexThemeSettings {
    slices: FormattingSettingsSlice[] = [
        this.mode, this.surfaceTransparency,
        this.neon, this.neonColor, this.neonScope, this.glowStrength,
    ];
}

export class VisualFormattingSettingsModel extends FormattingSettingsModel {
    chart = new ChartSettings();
    signals = new SignalSettings();
    lines = new LineSettings();
    dataLabels = new DataLabelSettings();
    axes = new AxesSettings();
    codexTheme = new ChartCodexThemeSettings();
    background = new ChartBackgroundSettings();
    titleSettings = new TitleSettings();
    contentPadding = new ContentPaddingSettings();
    licence = new LicenceSettings();

    // The Licence card is last (the suite rule, as pbiAnnotatedTrend carries it).
    cards = [this.chart, this.signals, this.lines, this.dataLabels, this.axes, this.codexTheme, this.background, this.titleSettings, this.contentPadding, this.licence];

    /** A saved enum value outside today's items resolves to undefined in populate: fall back to the
     *  default instead of crashing every later `.value.value` read (building.md §6). */
    resetUnknownEnums(): void {
        if (!this.chart.style.value) this.chart.style.value = this.chart.style.items[0];
        if (!this.chart.lowerFloor.value) this.chart.lowerFloor.value = this.chart.lowerFloor.items[0];
        if (!this.codexTheme.mode.value) this.codexTheme.mode.value = this.codexTheme.mode.items[0];
        if (!this.codexTheme.neonScope.value) this.codexTheme.neonScope.value = this.codexTheme.neonScope.items[0];
    }

    chartStyle(): ChartStyle {
        const v = String(this.chart.style.value?.value ?? "held");
        return (v === "phases" || v === "imr") ? v : "held";
    }

    floorMode(): FloorMode {
        const v = String(this.chart.lowerFloor.value?.value ?? "auto");
        return (v === "on" || v === "off") ? v : "auto";
    }
}
